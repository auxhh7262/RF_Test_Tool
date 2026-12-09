#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""CMW500 LTE 射频指标测试工具（信令模式，LAN Raw Socket 或 VISA/GPIB 控制）

界面: 从上到下依次为终测仪设置行（仪表/接口/板号/地址/接收模式/RF口）、
      电源设置行（电源/接口/板号/地址/通道/电压/程控）、AT 控制行（AT口/检测/
      指令/发送）+ 右侧 3 行×2 列操作按钮（参数配置、初始化仪表|开始测量、
      暂停|停止）、制式切换（LTE/GSM/WCDMA 三个按钮）、频段/带宽勾选、指标勾选；
      测完自动生成 Excel + TXT。频段数据内置在 specs/，不对外暴露入口。

连接方式: 每台设备先选【接口】LAN / GPIB：
      · LAN → 地址填 IPv4，走 Raw Socket，端口固定 5025（端口在 config.json 的
        cmw_port/psu_port 里改，界面不再显示端口框）
      · GPIB → 地址只填主地址数字（如 20），板号在【板号】下拉选 GPIB0/GPIB1
      GPIB 由 ctypes 直调厂商 VISA 运行库（NI-VISA / Keysight IO Libraries），
      不依赖 pyvisa；目标机未装 VISA 时仍可用 LAN，只是 GPIB 不可用。
      接口/板号/地址都写在 config.json 里，直接改文件界面会即时同步。

频段/带宽: 界面显示 B<n> / <数值>MHz；频段清单、各频段支持带宽、低中高信道
      全部取自本目录 specs\LTE\bands.json（RF Band Tool / 3GPP R19 的本地快照）。
      工具运行与刷新只读本目录，不依赖任何外部路径。

依据 R&S CMW500 Operating Manual 2.0.10:
  - 6.1 Remote Control (PDF p.139) / 31.1.2.2 Direct Socket (PDF p.2671): LAN socket, Data Port 5025
  - 21.5.2 Signal Routing (PDF p.1522): ROUT:LTE:MEAS:SCENario:CSPath (Combined Signal Path)
  - 21.5.3 Multi Evaluation Commands (PDF p.1528): 功率/EVM/ACLR/频偏 FETCh
  - 23 LTE Signaling (PDF p.1677~1776): 小区配置/连接控制/BLER 灵敏度测量
      23.4.1 General Configuration (p.1728) / 23.4.2 BLER Tests (p.1734)
      23.5.2 Connection Control (p.1737) / 23.5.10 BLER Commands (p.1768)
  - E36300 Series Programming Guide (E36311-90008, Ed.12 2025):
      p.17 通道 / p.69 MEASure:CURRent? / p.5 SOUR:VOLT + OUTP
  - E36300 Series User's Guide (E36311-90001): p.46 Using sockets, port 5025

运行:
  python cmw500_multirat_tool.py            # 打开 GUI（唯一维护版本，LTE/WCDMA/GSM）
  python cmw500_multirat_tool.py --selftest # 无仪表自检（解析/命令构造/导出）
  python cmw500_multirat_tool.py --demo     # 无仪表演示测量 + 生成示例报告
  python cmw500_multirat_tool.py --loss-table [2GHz损耗]  # 按 bands.json 重算推荐 FDC 损耗表

运行数据统一落在 exe/脚本同目录：config.json / logs / result / state。
单 LTE 工具已停止维护，历史文件归档在 legacy_lte/。
"""

import argparse
import atexit
import ctypes
import datetime
import hashlib
import json
import math
import os
import queue
import re
import socket
import sys
import threading
import time
import traceback
import unicodedata
import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk

try:
    import rat_drivers
except ImportError:                      # 打包场景：驱动与主脚本同目录
    rat_drivers = None

# 制式驱动：None = LTE 原路径（行为与归档的 legacy_lte 版 LTE 工具一致），
# 其余由 rat_drivers.profile_for() 返回 WcdmaProfile / GsmProfile。
RAT = None


def set_rat(name):
    """切换制式；返回当前 profile（LTE 返回 None）。

    频段清单是模块级 ALL_BANDS/FDD_BANDS/TDD_BANDS（GUI 多处直接引用），
    所以切换时同步重算；LTE 分支回到原 channel_table()，行为不变。
    """
    global RAT, ALL_BANDS, FDD_BANDS, TDD_BANDS
    RAT = rat_drivers.profile_for(name) if rat_drivers else None
    if RAT is not None:
        bands, _ = RAT.load_bands()
        ALL_BANDS = sorted(bands.keys(), key=_band_num)
        FDD_BANDS = list(ALL_BANDS)
        TDD_BANDS = []
    else:
        ALL_BANDS = sorted(channel_table().keys(), key=_band_num)
        FDD_BANDS = [b for b in ALL_BANDS if _band_num(b) < 33]
        TDD_BANDS = [b for b in ALL_BANDS if _band_num(b) >= 33]
    return RAT


def _channels_cache_clear():
    """制式切换时清掉频段表缓存（LTE 缓存仅 LTE 用，新制式直接读驱动）。"""
    global _CHANNEL_TABLE_CACHE
    _CHANNEL_TABLE_CACHE = None

try:
    import serial                    # pyserial：AT 控制（USB 串口）
    import serial.tools.list_ports
except ImportError:
    serial = None

if getattr(sys, "frozen", False):
    # PyInstaller 打包后：数据目录（config/logs/result/specs）定位到 exe 所在目录，
    # 保证 exe 拷到其它电脑也能在本目录读写（与脚本版"只读本目录"策略一致）
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))


def _ensure_specs_dir():
    """冻结版首启自释放：exe 旁没有 specs/ 时，把打包内嵌的 specs 解出来。"""
    if not getattr(sys, "frozen", False):
        return
    dst_root = os.path.join(APP_DIR, "specs", "LTE")
    src_root = os.path.join(getattr(sys, "_MEIPASS", APP_DIR), "specs", "LTE")
    try:
        if os.path.isfile(os.path.join(dst_root, "bands.json")):
            return
        os.makedirs(dst_root, exist_ok=True)
        import shutil
        for name in ("bands.json", "ul_cfg.json", "refsens.json", "lte_channels.json"):
            src = os.path.join(src_root, name)
            if os.path.isfile(src):
                shutil.copy2(src, os.path.join(dst_root, name))
    except Exception:
        pass


_ensure_specs_dir()

# ----------------------------------------------------------------------------
# 运行日志
# ----------------------------------------------------------------------------


class RunLogger:
    """每轮测试一个日志文件，统一写在 logs/ 下；线程安全、行缓冲即时落盘。

    文件名一律 <制式>_<stamp>.log：GUI 启动时按当前制式建文件（写 AT 探测/
    初始化），点开始测试时把同一个文件改名到本轮 stamp 后继续追加，不再
    另建 cmw500_*.log。第二轮起才另起新文件，避免把上一轮内容带进新一轮。
    """

    def __init__(self, base_dir=None, prefix=None, path=None):
        if path:
            self.dir = os.path.dirname(path)
            os.makedirs(self.dir, exist_ok=True)
            self.path = path
        else:
            self.dir = os.path.join(base_dir or APP_DIR, "logs")
            os.makedirs(self.dir, exist_ok=True)
            if prefix is None:
                prefix = rat_file_prefix()
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            path = os.path.join(self.dir, "%s_%s.log" % (prefix, stamp))
            n = 1
            while os.path.exists(path):
                path = os.path.join(self.dir, "%s_%s_%02d.log" % (prefix, stamp, n))
                n += 1
            self.path = path
        self._lock = threading.Lock()
        self._bound_round = False       # 首轮改名续写，第二轮起另起文件
        self._f = open(self.path, "w", encoding="utf-8", buffering=1)
        self._f.write("启动时间: %s\n" % datetime.datetime.now().isoformat(timespec="seconds"))

    def restart(self, path):
        """新一轮测试：首轮把启动日志改名续写，之后每轮另起新文件。

        一轮只留一个 <制式>_<stamp>.log：启动阶段（AT 探测/初始化）和测量
        阶段写在同一文件里；改名发生在点开始测试时，所以 stamp 与报告一致。
        """
        with self._lock:
            try:
                self._f.flush()
                self._f.close()
            except Exception:
                pass
            target = os.path.abspath(path)
            if not getattr(self, "_bound_round", False):
                # 首轮：当前文件还是启动日志 -> 改名后追加，内容一点不丢
                try:
                    os.makedirs(os.path.dirname(target), exist_ok=True)
                    if os.path.abspath(self.path) != target:
                        if os.path.exists(target):
                            base, ext = os.path.splitext(target)
                            n = 1
                            while os.path.exists("%s_%02d%s" % (base, n, ext)):
                                n += 1
                            target = "%s_%02d%s" % (base, n, ext)
                        os.rename(self.path, target)
                    self.path = target
                    self.dir = os.path.dirname(target)
                    self._bound_round = True
                    self._f = open(target, "a", encoding="utf-8", buffering=1)
                    self._f.write("\n===== 本轮测试开始 %s =====\n" %
                                  datetime.datetime.now().isoformat(timespec="seconds"))
                    return
                except Exception:
                    # 改名失败（跨盘/权限）时退回原文件追加，绝不丢日志
                    self._bound_round = True
                    self._f = open(self.path, "a", encoding="utf-8", buffering=1)
                    self._f.write("\n===== 本轮测试开始（改名失败，沿用原文件）=====\n")
                    return
            # 第二轮起：上一轮日志已定型，新建独立文件
            self.dir = os.path.dirname(target)
            os.makedirs(self.dir, exist_ok=True)
            self.path = target
            self._f = open(target, "w", encoding="utf-8", buffering=1)
            self._f.write("启动时间: %s\n" %
                          datetime.datetime.now().isoformat(timespec="seconds"))

    def _stamp(self):
        return datetime.datetime.now().strftime("%H:%M:%S")

    def _raw(self, text):
        with self._lock:
            try:
                self._f.write(text)
            except Exception:
                pass

    def write(self, text, tag=None):
        line = "[%s] %s%s\n" % (self._stamp(), ("[%s] " % tag) if tag else "", text)
        self._raw(line)

    def section(self, title):
        self._raw("\n===== %s =====\n" % title)

    def kv(self, pairs):
        for k, v in pairs:
            self.write("%s: %s" % (k, v))

    def close(self):
        with self._lock:
            try:
                self._f.write("结束时间: %s\n" % datetime.datetime.now().isoformat(timespec="seconds"))
                self._f.close()
            except Exception:
                pass


# ----------------------------------------------------------------------------
# SCPI 传输（Raw Socket）
# ----------------------------------------------------------------------------


class ScpiError(Exception):
    pass


class ScpiDisconnected(ScpiError):
    """链路已断（对端关闭 socket / 连续多次查询失败）。

    与普通的「单点查询失败」区分开：单点失败可以降级成"该点无效"继续测，
    链路断了再继续只会产出成片的空值组合、还会把只测了一半的组合当成
    "已完成"写进断点（续测时不再重测）。所以凡是判定链路已断的异常都用
    这个子类，恢复链路之外的兜底分支必须原样往上抛，让本轮正常终止、
    由断点保住已完成的部分。
    """
    pass


class LinkError(ValueError):
    """地址/接口填写错误（给用户看的业务错误，不甩堆栈）。

    继承 ValueError 以兼容原有捕获，但初始化线程会单独识别它并只回消息文本——
    真机 18:44 那次「GPIO0::20::INSTR」把一个「地址写错」的错误整段 traceback
    弹给用户看，排障价值为零。
    """


class RunStopped(Exception):
    """用户在测量中点了【暂停】/【停止】。

    不是故障：worker 收到后按「中断收尾」处理（保存断点、必要时导出 partial），
    绝不能走 except Exception 的 traceback 分支把用户吓一跳。内部长等待
    （等 UE 注册、切频段重附着）也抛它，这样点【停止】不必等满 180s。
    """

    def __init__(self, mode="stop", detail=""):
        self.mode = mode
        super().__init__(detail or ("用户%s本轮测试" %
                                    ("暂停" if mode == "pause" else "停止")))


class ScpiTransport:
    def __init__(self, host, port=5025, timeout=10.0, eol="\n"):
        self.host = host
        self.port = int(port)
        self.timeout = timeout
        self.eol = eol
        self.sock = None

    @property
    def connected(self):
        return self.sock is not None

    def connect(self):
        self.close()
        # 连接阶段的异常统一翻译成中文 ScpiError：原来 socket.gaierror 直接冒到
        # 界面上只有一句 "getaddrinfo failed"，看不出是地址写错还是网线不通。
        try:
            s = socket.create_connection((self.host, self.port), timeout=self.timeout)
        except socket.gaierror:
            raise ScpiError(_bad_address_hint(self.host))
        except socket.timeout:
            raise ScpiError("连接 %s:%d 超时（%.0f s）：仪器未开机 / 网线不通 / 不是同一网段？"
                            % (self.host, self.port, float(self.timeout or 0)))
        except OSError as exc:
            raise ScpiError("连接 %s:%d 失败：%s" % (self.host, self.port, exc))
        s.settimeout(self.timeout)
        self.sock = s
        try:
            return self.idn()
        except Exception:
            return ""

    def close(self):
        if self.sock is not None:
            try:
                self.sock.close()
            except Exception:
                pass
            self.sock = None

    def write(self, cmd):
        if self.sock is None:
            raise ScpiError("未连接")
        data = (cmd.strip() + self.eol).encode("ascii", "ignore")
        self.sock.sendall(data)

    def _readline(self):
        buf = bytearray()
        while True:
            b = self.sock.recv(1)
            if not b:
                # 对端关闭（仪表掉电 / 网线拔掉 / 对端重启）：旧实现静默返回空串，
                # 上层把「连接已断」当成「查询返回空」，于是一路判无效点继续空跑
                # ——最坏要跑完几百个组合、全是橙色空格才被发现。改为显式抛错，
                # 由 query_soft() 的连续失败计数判定通信中断并终止本轮。
                raise ScpiDisconnected(
                    "CMW500 已断开连接（socket 被对端关闭）。请检查网线/仪表电源后"
                    "重新开始测量（已完成的组合保存在断点里，可续测）。")
            if b in (b"\n", b"\r"):
                if not buf:
                    continue
                break
            buf.extend(b)
        return buf.decode("utf-8", "replace").strip()

    def _discard_inflight(self):
        """查询超时后清掉在途/残留响应，避免后续查询错位一位。

        真机 log cmw500_20261123_110012 证实：切 STYP UDCH 后 reconnect 的
        短超时(2s)查询超时，命令已发出但本端放弃读取，仪器的迟到响应残留在
        socket 中；下一次 FETC:EBlEr? 读到旧的状态串(RDY)、STAT? 读到旧的
        数值串，整体错位一位 → 大功率档所有点 tput=None 判 FAIL，结果为空。
        处理：先同步读掉在途的那一条（等它到达），再非阻塞清空可能的残留。
        """
        if self.sock is None:
            return
        # 同步读掉在途迟到响应（超时后仪器通常很快回，给略长于一次的等待）
        try:
            self.sock.settimeout(max(3.0, self.timeout))
            self._readline()
        except Exception:
            pass
        # 再非阻塞排空可能的多余残留
        try:
            self.sock.setblocking(False)
            while self.sock.recv(65536):
                pass
        except Exception:
            pass
        finally:
            try:
                self.sock.setblocking(True)
            except Exception:
                pass

    def _drain_nonblocking(self):
        """非阻塞排空 socket 里可能的残留行（语义不符时用，绝不等待）。

        语义不符 = 已经读到了一行（只是内容对不上命令），此时流里通常没有
        在途数据，不需要像超时路径那样阻塞读掉迟到响应。旧实现对语义不符也
        调 _discard_inflight()，里面按 max(3.0, self.timeout) 阻塞读一行：
        GSM 的 STATe:ALL? 返回 "RDY,ADJ,INV" 三字段，与 RE_STAT 的单 token 不
        匹配 → 每次查询白等满 10s socket 超时（2026-12-01 17:07 log 实测：
        TX 单点 11s、BER 单点 10.5s，其中约 10s 全耗在这里）。
        """
        if self.sock is None:
            return
        try:
            self.sock.setblocking(False)
            while True:
                if not self.sock.recv(65536):
                    break
        except Exception:
            pass
        finally:
            try:
                self.sock.setblocking(True)
            except Exception:
                pass

    def query(self, cmd, timeout=None, expect=None, retry=1):
        """发送查询并读一行响应。

        expect: 响应正则（re.search）。真实事故（cmw500_20261124_180539）：
        忙期一次查询超时后迟到响应残留，此后所有查询"读到上一条查询的响应"
        （STAT? 拿到 REL 的 CSV、PSW 拿到 ON,ADJ），且每次都能立刻读到不再
        超时 → _discard_inflight 永不触发，错位自我维持到运行结束，10MHz
        三个组合的灵敏度全部废掉。因此超时防护不够，必须有内容级校验：
        响应与命令语义不符 → 排空残留流 → 重发一次。

        retry: 超时后重试次数（默认 1）。真实事故（LTE_20261126_195411）：
        连续跑 13.4 小时后，一次 STAT? 用 2s 短超时查询，仪表瞬时未应答就
        抛 socket.timeout，直接终止整轮 7096 组合、13 小时数据全部作废。
        查询是幂等的（FETC 只是重读最近一次结果），排空流后放大超时重发一次
        即可救回绝大多数瞬时拥塞。
        """
        old = self.sock.gettimeout()
        tmo = timeout if timeout is not None else old
        tries = max(0, int(retry))
        try:
            for attempt in range(tries + 1):
                if timeout is not None or attempt:
                    # 重试时放大超时：瞬时拥塞往往就是几秒，原超时太紧
                    self.sock.settimeout(tmo if attempt == 0 else
                                         max(float(tmo or 10) * 2.0,
                                             float(tmo or 10) + 3.0))
                try:
                    self.write(cmd)
                    resp = self._readline()
                    if expect is not None and resp is not None \
                            and not re.search(expect, resp):
                        # 响应格式与命令不符 → 排空残留后重发一次。
                        # 只做非阻塞排空：这里是"读到了一行但对不上"，不是
                        # 超时，阻塞读会白等满 socket 超时（GSM 的 RDY,ADJ,INV
                        # 就曾因此每点吃掉 10s）。
                        try:
                            self._drain_nonblocking()
                        except Exception:
                            pass
                        self.write(cmd)
                        resp = self._readline()
                    return resp
                except socket.timeout:
                    # 本端超时但命令已发出：迟到响应会残留，必须清掉，否则后续
                    # 查询全部错位一位（FETCH 拿到状态串、STAT 拿到数值串）。
                    self._discard_inflight()
                    if attempt >= tries:
                        raise
            raise socket.timeout("query 未执行")   # 理论不可达
        finally:
            try:
                self.sock.settimeout(old)
            except Exception:
                pass

    def idn(self):
        return self.query("*IDN?")


# ----------------------------------------------------------------------------
# SCPI 传输（VISA：GPIB / USB / TCPIP::INSTR）
# ----------------------------------------------------------------------------
# 用 ctypes 直调厂商 VISA 运行库（NI-VISA 或 Keysight IO Libraries 的 visa32.dll），
# 不引入 pyvisa 依赖、不增加打包体积；GPIB 只能经由 VISA 访问，无纯 Python 通路。
# 目标机需已安装 VISA 运行库；缺失时给出明确提示而不是抛 OSError。

VI_NULL = 0
VI_TRUE = 1
VI_FALSE = 0
VI_ATTR_TERMCHAR = 0x3FFF0018       # 读终止符
VI_ATTR_TERMCHAR_EN = 0x3FFF0038    # 终止符使能
VI_ATTR_TMO_VALUE = 0x3FFF001A      # 超时（毫秒）
VI_ERROR_TMO = -1073807339          # 0xBFFF0015 有符号形式

_VISA_CACHE = {"dll": None, "rm": None, "err": None}

# 资源串形如 GPIB0::20::INSTR / USB0::2733::87::...::INSTR / TCPIP0::1.2.3.4::inst0::INSTR
# 同时认 GPIB0,20 / GPIB0:20 这类主/次地址简写（分隔符为逗号或单冒号）
_VISA_RES_RE = re.compile(r"^(GPIB|USB|TCPIP|ASRL|VXI|PXI|RSNRP)[\s\-_]*\d*\s*(::|[,:])", re.I)
# 只写了接口名+板号、没写分隔符的写法（GPIB0 / GPIB-0 / GPIB 0 20）
_VISA_LOOSE_RE = re.compile(r"^(GPIB|USB|TCPIP|ASRL|VXI|PXI|RSNRP)[\s\-_]*\d+\b", re.I)

# 中文输入法/网页粘贴最容易带进来的「看着一样其实是另一个字符」：
# 全角冒号（GPIB0：：20）、全角逗号、全角数字/句点（１０．３８．２６．１１２）、
# 零宽空格、BOM、不间断空格。真机 18:27 两次 "getaddrinfo failed" 就是这类地址
# 落到 LAN 通路（DNS 解析）后的表现。
_ADDR_TRANS = str.maketrans(dict(
    {
        "\uff1a": ":", "\uff0c": ",", "\uff0f": "/", "\uff0d": "-", "\u3000": " ",
        "\uff0e": ".", "\u3002": ".",
        "\u200b": "", "\u200c": "", "\u200d": "", "\ufeff": "", "\u00a0": " ",
    },
    **{chr(0xFF10 + i): str(i) for i in range(10)},   # 全角数字 ０-９
))


def clean_address(addr):
    """规整地址输入：全角标点→半角、去零宽/控制字符、纠 GPIB 常见手误、去空白。"""
    a = str(addr or "").translate(_ADDR_TRANS)
    a = "".join(ch for ch in a if ch >= " ")
    return fix_gpib_typo(a.strip())


# GPIB 常见手误：把 GPIB 打成 GPIO / GBIP / GIPB / GPIP / GPBI，
# 或把板号数字 0 打成字母 O（GPIBO0 / GPIBO）。
# 真机 18:44 报错就是 "GPIO0::20::INSTR"：正常应当直接救回来，
# 而不是让用户对着 ValueError 猜是哪里写错。
# 只在后面紧跟数字/空格/::/逗号冒号时纠正，避免把 gpio-server、
# gpib-lab-pc 这类主机名改坏。
_GPIB_TYPO_HEAD_RE = re.compile(
    r"^(visa://[^/]+/)?(GPIO|GBIP|GIPB|GPIP|GPBI)(?=[\s0-9]|::|[,:]|$)", re.I)
_GPIB_TYPO_O_RE = re.compile(
    r"^(visa://[^/]+/)?GPIB[Oo](?=[\s0-9]|::|[,:]|$)", re.I)


def fix_gpib_typo(addr):
    """纠正 GPIB 前缀/板号的常见手误：GPIO0::20::INSTR → GPIB0::20::INSTR。"""
    a = str(addr or "")
    if not a:
        return a
    a = _GPIB_TYPO_HEAD_RE.sub(lambda m: (m.group(1) or "") + "GPIB", a)
    a = _GPIB_TYPO_O_RE.sub(lambda m: (m.group(1) or "") + "GPIB", a)
    return a


def is_visa_address(addr):
    """地址是否应按 VISA 资源串处理（GPIB/USB/TCPIP::…::INSTR、visa://…）。"""
    a = clean_address(addr)
    if not a:
        return False
    if a.lower().startswith("visa://"):
        return True
    return bool(_VISA_RES_RE.match(a) or _VISA_LOOSE_RE.match(a))


def normalize_visa_address(addr):
    """把用户习惯写法归一成 VISA 资源串。

    支持：
      GPIB0::20::INSTR（标准）/ GPIB0::20 / GPIB::20::INSTR
      GPIB0,20 / GPIB0:20 / GPIB 0 20 / GPIB-0::20（常见简写与手误）
      visa://host/GPIB0::20::INSTR（VISA 服务器）
    其它写法原样返回（已做全角/零宽清理）。
    """
    a = clean_address(addr)
    if not a:
        return a
    perfix = ""
    m0 = re.match(r"^(visa://[^/]+/)(.+)$", a, re.I)
    if m0:
        perfix, a = m0.group(1), m0.group(2)
    m = re.match(r"^(GPIB)[\s\-_]*(\d*)\s*(?:::|[,:]|\s)\s*(\d+)\s*(::\w+)?$",
                 a, re.I)
    if not m:
        return perfix + a
    _kw, board, prim, suffix = m.groups()
    board = board or "0"
    suffix = (suffix or "::INSTR").upper()
    if not suffix.startswith("::"):
        suffix = "::" + suffix
    return "%sGPIB%s::%s%s" % (perfix, board, prim, suffix)


def split_host_port(address, port=5025):
    """LAN 地址拆主机与端口：'10.1.2.3:5025' / '10.38.26. 112' 这类混填也能救回来。

    VISA 资源串原样返回（端口框对它无效）；端口非法时回落 5025。
    """
    a = clean_address(address)
    if not a or is_visa_address(a):
        return a, port
    a = re.sub(r"\s+", "", a)          # 主机名/IP 里不允许空格，粘进去的直接去掉
    m = re.match(r"^([^:]+):(\d{1,5})$", a)
    if m:
        return m.group(1), m.group(2)
    return a, port


def _bad_address_hint(host):
    """地址解析失败时给用户看的排查提示（不是堆栈，是能照着改的步骤）。"""
    return ("地址 \"%s\" 无法解析为 IP / 主机名。\n"
            "• 走网线：地址框只填 IPv4（如 10.38.26.112），端口填右侧『端口』框\n"
            "• 走 GPIB：填 GPIB0::20::INSTR（简写 GPIB0,20 也认）\n"
            "• 用主机名：需本机能被 DNS/局域网解析，可先在 cmd 里 ping 一下\n"
            "• 注意别混入中文全角冒号/空格（GPIB0：：20 会自动纠正，其它字符不会）"
            % host)


LINK_MODES = ("LAN", "GPIB")
_IPV4_RE = re.compile(r"^\d{1,3}(\.\d{1,3}){3}$")
_HOSTNAME_RE = re.compile(r"^[A-Za-z0-9]([A-Za-z0-9\-.]*[A-Za-z0-9])?$")


def link_mode_from_address(addr):
    """由地址推断接口类型（旧配置没有 cmw_link/psu_link 时用）。"""
    a = clean_address(addr)
    if is_visa_address(a):
        return "GPIB"
    if re.fullmatch(r"\d{1,3}", a):
        return "GPIB"      # 只写了 GPIB 主地址（20），旧配置可能这样存
    return "LAN"


def look_like_host(addr):
    """像 IPv4 / 主机名（用于判断地址与接口下拉是否打架）。"""
    a = clean_address(addr)
    if not a:
        return False
    return bool(_IPV4_RE.match(a) or _HOSTNAME_RE.match(a))


def normalize_gpib_short(addr, board="0"):
    """GPIB 模式下允许只写主地址：20 → GPIB0::20::INSTR（其它写法走通用归一）。"""
    a = clean_address(addr)
    if re.fullmatch(r"\d{1,3}", a):
        return "GPIB%s::%s::INSTR" % (board, a)
    return normalize_visa_address(a)


# ----------------------------------------------------------------------------
# GPIB 地址：界面只让用户填「主地址数字」（20），板号单独下拉（GPIB0 / GPIB1）
# 一个数字能把输错概率降到最低——不必记 GPIB0::20::INSTR 这种资源串格式。
# ----------------------------------------------------------------------------
GPIB_BOARDS = ("0", "1")          # 常见单卡 / 双卡配置；更多卡在 config 里写数字即可
GPIB_PRIMARY_MAX = 30             # IEEE 488 主地址范围 0~30


def gpib_board_of(value, default=0):
    """把板号取值（0 / "1" / "GPIB1" / 空）统一成 int。"""
    s = str(value if value is not None else "").strip().upper()
    if s.startswith("GPIB"):
        s = s[4:]
    m = re.search(r"\d+", s)
    try:
        n = int(m.group()) if m else int(default)
    except (TypeError, ValueError):
        n = 0
    return max(0, n)


def gpib_board_label(board):
    """板号显示文本：0 → GPIB0。"""
    return "GPIB%d" % gpib_board_of(board)


def parse_gpib_addr(addr):
    """解析用户填的 GPIB 地址，返回 (板号或 None, 主地址字符串)；不认识则 None。

    认这些写法：  20 / " 20 " / GPIB0::20::INSTR / GPIB1,20 / GPIB0:20 / gpib-0 20
    返回的板号为 None 表示「没写板号」，由界面下拉决定。
    """
    a = clean_address(addr)
    if not a:
        return None
    if re.fullmatch(r"\d{1,3}", a):
        return None, a
    m = re.match(r"^(GPIB)[\s\-_]*(\d*)\s*(?:::|[,:]|\s)\s*(\d{1,3})\s*(::\w+)?$", a, re.I)
    if not m:
        return None
    board = int(m.group(2)) if m.group(2) else None
    return board, m.group(3)


def build_gpib_resource(board, primary):
    """板号 + 主地址 → 标准资源串（GPIB0::20::INSTR）。"""
    return "GPIB%d::%s::INSTR" % (gpib_board_of(board), str(primary).strip())


def gpib_primary_ok(primary):
    """主地址是否在 0~30 的合法范围内。"""
    s = str(primary or "").strip()
    return bool(re.fullmatch(r"\d{1,3}", s)) and 0 <= int(s) <= GPIB_PRIMARY_MAX


def gpib_primary_typing_ok(text):
    """输入过程中的校验：GPIB 主地址只允许 0~2 位数字（0~30）。"""
    s = str(text or "")
    return s == "" or (s.isdigit() and len(s) <= 2)


def split_gpib_cfg(addr, board=0):
    """把配置里的地址拆成 (主地址, 板号)。

    兼容旧配置写了完整资源串（GPIB1::20::INSTR → "20" + 1）；
    只写数字时板号沿用传入值（界面上选的那个）。
    """
    parsed = parse_gpib_addr(addr)
    if not parsed:
        return clean_address(addr), gpib_board_of(board)
    b, primary = parsed
    return primary, (gpib_board_of(board) if b is None else b)


def gpib_primary_only(value):
    """把任意 GPIB 写法归一成主地址数字（20 / GPIB1::20::INSTR → "20"）。

    无法识别时返回去空格的原值（由调用方决定是否采用）。
    """
    parsed = parse_gpib_addr(value)
    if parsed:
        return parsed[1]
    return str(value or "").strip()


def gpib_addr_mem(cfg, pre, default=""):
    """取配置里「记住的 GPIB 主地址」（纯数字）。

    新版写在 *_gpib_addr；旧配置可能把数字或资源串写在 *_ip 里，这里一并认，
    保证升级后第一次切到 GPIB 也能自动回填。非法/空值回退 default。
    """
    src = cfg if isinstance(cfg, dict) else {}
    val = str(src.get(pre + "_gpib_addr") or "").strip()
    if not val:
        cand = str(src.get(pre + "_ip") or "").strip()
        if cand and link_mode_from_address(cand) == "GPIB":
            val = cand
    prim = gpib_primary_only(val)
    return prim if re.fullmatch(r"\d{1,2}", prim) else str(default or "")


def link_addr(cfg, pre):
    """当前接口下实际使用的地址：GPIB → 主地址数字；LAN → IP/主机名。

    日志、报告、校验都用它，避免 GPIB 模式下把 LAN 的 IP 当成仪表地址打印。
    """
    src = cfg if isinstance(cfg, dict) else {}
    mode = str(src.get(pre + "_link") or "").strip().upper()
    if mode not in LINK_MODES:
        mode = link_mode_from_address(src.get(pre + "_ip", ""))
    if mode == "GPIB":
        return gpib_addr_mem(src, pre, CONFIG_DEFAULTS.get(pre + "_gpib_addr", ""))
    return str(src.get(pre + "_ip") or "").strip()


def link_tip(device, mode, extra=""):
    """地址框的悬停提示：随【接口】下拉（LAN/GPIB）实时切换口径。

    extra 只在 GPIB 模式下追加（通常是该型号的 GPIB 选件说明）。
    """
    if str(mode or "").strip().upper() == "GPIB":
        lines = ["%s 的 GPIB 主地址：只填一个数字（0~30），如 20" % device,
                 "• 板号在左侧【板号】下拉里选（GPIB0 = 1 号卡，GPIB1 = 2 号卡）",
                 "• 不用写 GPIB0::20::INSTR，填 20 即可，避免拼错",
                 "• GPIB 不需要 IP / 端口；【端口】只在 LAN 方式使用",
                 "• 需本机已装 NI-VISA + NI-488.2（或 Keysight IO Libraries）"]
        if extra:
            lines.append("· " + extra)
        return "\n".join(lines)
    lines = ["%s 的 LAN 地址：填 IP，如 192.168.1.100" % device,
             "• Raw Socket 直连，端口固定 5025（可在 config.json 的 *_port 改）",
             "• 需与本机同网段、能 ping 通；填主机名也行",
             "• 要用 GPIB 请把左侧【接口】切到 GPIB，地址改填数字"]
    return "\n".join(lines)


def link_desc(address, port=None):
    """报告/日志里的地址展示：VISA 资源串原样，LAN 显示 ip:port。"""
    a = clean_address(address)
    if not a:
        return "-"
    if is_visa_address(a):
        return normalize_visa_address(a)
    if re.fullmatch(r"\d{1,3}", a):
        # 只填了 GPIB 主地址（真机验证：地址框填 20 即可连上 CMW500），
        # 报告里若显示成 "20:5025" 会误导排障，按资源串展示
        return normalize_gpib_short(a)
    host, prt = split_host_port(a, port if port not in (None, "") else "5025")
    return "%s:%s" % (host, prt)


def _visa_status_desc(status):
    """把 ViStatus 数字转成可读文本（用于连接失败提示）。"""
    try:
        dll = _VISA_CACHE["dll"]
        buf = ctypes.create_string_buffer(256)
        if dll is not None and dll.viStatusDesc(_VISA_CACHE["rm"] or 0, status, buf) >= 0:
            text = buf.value.decode("mbcs", "replace").strip()
            if text:
                return "%s (0x%08X)" % (text, status & 0xFFFFFFFF)
    except Exception:
        pass
    return "ViStatus=0x%08X" % (status & 0xFFFFFFFF)


def _load_visa():
    """懒加载 visa32.dll 并打开默认资源管理器；失败时缓存错误文本。"""
    if _VISA_CACHE["dll"] is not None:
        return _VISA_CACHE["dll"], _VISA_CACHE["rm"]
    if _VISA_CACHE["err"]:
        raise ScpiError(_VISA_CACHE["err"])
    dll = None
    for name in ("visa32.dll", "visa64.dll"):
        try:
            dll = ctypes.WinDLL(name)
            break
        except OSError:
            continue
    if dll is None:
        _VISA_CACHE["err"] = ("未找到 VISA 运行库（visa32.dll）——GPIB/USB 连接需要先安装 "
                              "NI-VISA 或 Keysight IO Libraries，装完重启本工具即可")
        raise ScpiError(_VISA_CACHE["err"])

    ViSession = ctypes.c_uint32
    ViStatus = ctypes.c_int32
    ViUInt32 = ctypes.c_uint32
    dll.viOpenDefaultRM.argtypes = [ctypes.POINTER(ViSession)]
    dll.viOpenDefaultRM.restype = ViStatus
    dll.viOpen.argtypes = [ViSession, ctypes.c_char_p, ViUInt32, ViUInt32,
                           ctypes.POINTER(ViSession)]
    dll.viOpen.restype = ViStatus
    dll.viClose.argtypes = [ViSession]
    dll.viClose.restype = ViStatus
    dll.viSetAttribute.argtypes = [ViSession, ViUInt32, ctypes.c_uint32]
    dll.viSetAttribute.restype = ViStatus
    dll.viWrite.argtypes = [ViSession, ctypes.c_char_p, ViUInt32,
                            ctypes.POINTER(ViUInt32)]
    dll.viWrite.restype = ViStatus
    dll.viRead.argtypes = [ViSession, ctypes.c_char_p, ViUInt32,
                           ctypes.POINTER(ViUInt32)]
    dll.viRead.restype = ViStatus
    dll.viClear.argtypes = [ViSession]
    dll.viClear.restype = ViStatus
    dll.viStatusDesc.argtypes = [ViSession, ViStatus, ctypes.c_char_p]
    dll.viStatusDesc.restype = ViStatus

    rm = ViSession()
    st = dll.viOpenDefaultRM(ctypes.byref(rm))
    if st < 0:
        _VISA_CACHE["err"] = ("VISA 资源管理器打开失败：%s（VISA 安装可能损坏，建议重装 "
                              "NI-VISA / Keysight IO Libraries）" % _visa_status_desc(st))
        raise ScpiError(_VISA_CACHE["err"])
    _VISA_CACHE["dll"] = dll
    _VISA_CACHE["rm"] = rm.value
    return dll, rm.value


def visa_available():
    """系统是否具备可用的 VISA 运行库（不打开任何仪器）。"""
    try:
        _load_visa()
        return True
    except Exception:
        return False


class VisaTransport:
    """VISA 传输层：接口与 ScpiTransport 一致（write/query/idn/close/connected），
    上层测量逻辑无需改动，只换连接方式。适用于 GPIB/USB/TCPIP::INSTR 资源串。
    """

    def __init__(self, resource, timeout=10.0, eol="\n"):
        self.resource = normalize_visa_address(resource)
        self.timeout = float(timeout)
        self.eol = eol
        self.vi = None

    # ---- 生命周期 ----
    @property
    def connected(self):
        return self.vi is not None

    def connect(self):
        self.close()
        dll, rm = _load_visa()
        vi = ctypes.c_uint32()
        st = dll.viOpen(rm, self.resource.encode("ascii", "ignore"),
                        VI_NULL, VI_NULL, ctypes.byref(vi))
        if st < 0:
            hint = ""
            if self.resource.upper().startswith("GPIB"):
                hint = ("；GPIB 需先装 NI-488.2（或 Keysight GPIB 驱动）并接好 GPIB 接口卡，"
                        "地址可在 NI-MAX 的 Devices and Interfaces 里确认")
            raise ScpiError("VISA 打开 %s 失败：%s%s" % (
                self.resource, _visa_status_desc(st), hint))
        self.vi = vi.value
        # 终止符与超时先设好再读 IDN，否则默认 TMO 可能长达数秒
        dll.viSetAttribute(self.vi, VI_ATTR_TERMCHAR, 0x0A)
        dll.viSetAttribute(self.vi, VI_ATTR_TERMCHAR_EN, VI_TRUE)
        self._set_timeout(self.timeout)
        try:
            return self.idn()
        except Exception:
            return ""

    def close(self):
        if self.vi is not None:
            try:
                dll = _VISA_CACHE["dll"]
                if dll is not None:
                    dll.viClose(self.vi)
            except Exception:
                pass
            self.vi = None

    def _set_timeout(self, seconds):
        if self.vi is None:
            return
        try:
            ms = int(max(0.001, float(seconds)) * 1000)
            _VISA_CACHE["dll"].viSetAttribute(self.vi, VI_ATTR_TMO_VALUE, ms)
        except Exception:
            pass

    # ---- 读写 ----
    def write(self, cmd):
        if self.vi is None:
            raise ScpiError("未连接")
        data = (cmd.strip() + self.eol).encode("ascii", "ignore")
        ret = ctypes.c_uint32()
        st = _VISA_CACHE["dll"].viWrite(self.vi, data, len(data), ctypes.byref(ret))
        if st < 0:
            raise ScpiError("VISA 写失败：%s" % _visa_status_desc(st))

    def _readline(self):
        """读到终止符（\n）或 EOI 为止；超时转成 socket.timeout 与 LAN 通路一致。"""
        dll = _VISA_CACHE["dll"]
        out = bytearray()
        while True:
            buf = ctypes.create_string_buffer(4096)
            ret = ctypes.c_uint32()
            st = dll.viRead(self.vi, buf, 4096, ctypes.byref(ret))
            if st < 0:
                if st == VI_ERROR_TMO:
                    raise socket.timeout("VISA 读超时")
                raise ScpiError("VISA 读失败：%s" % _visa_status_desc(st))
            out.extend(buf.raw[:ret.value])
            # 收到终止符，或本次不足一个缓冲（EOI）即认为一条响应结束
            if b"\n" in out or ret.value < 4096:
                break
        return out.decode("utf-8", "replace").strip()

    def _discard_inflight(self):
        """清掉在途/残留响应：VISA 的 viClear 对 GPIB 发 Selected Device Clear。"""
        if self.vi is None:
            return
        try:
            _VISA_CACHE["dll"].viClear(self.vi)
        except Exception:
            pass

    def query(self, cmd, timeout=None, expect=None, retry=1):
        """查询并读响应；retry>0 时超时后清缓冲重发（同 LAN 通路，见 ScpiTransport）。"""
        if self.vi is None:
            raise ScpiError("未连接")
        old = self.timeout
        tries = max(0, int(retry))
        base = timeout if timeout is not None else old
        try:
            for attempt in range(tries + 1):
                if timeout is not None or attempt:
                    self._set_timeout(
                        base if attempt == 0 else
                        max(float(base or 10) * 2.0, float(base or 10) + 3.0))
                try:
                    self.write(cmd)
                    resp = self._readline()
                    if expect is not None and resp is not None \
                            and not re.search(expect, resp):
                        # 响应与命令语义不符 → 清设备缓冲后重发一次（同 LAN 通路）
                        try:
                            self._discard_inflight()
                        except Exception:
                            pass
                        self.write(cmd)
                        resp = self._readline()
                    return resp
                except socket.timeout:
                    self._discard_inflight()
                    if attempt >= tries:
                        raise
            raise socket.timeout("query 未执行")   # 理论不可达
        finally:
            try:
                # 重试时把超时放大过，无论调用方是否显式传 timeout 都要还原，
                # 否则后面所有查询都沿用被放大后的超时
                self._set_timeout(old)
            except Exception:
                pass

    def idn(self):
        return self.query("*IDN?")


def open_scpi(address, port=5025, timeout=10.0, eol="\n"):
    """按地址形态选传输层：IP/主机名 → Raw Socket；VISA 资源串 → VISA。

    返回 (transport, 描述串)，描述串用于日志（如 192.168.1.100:5025 / GPIB0::20::INSTR）。
    port 允许是界面上的原始字符串：VISA 方式下不解析，LAN 方式下非法值回落 5025。
    地址会先做全角/零宽清理，并把误写在一起的 "ip:端口" 拆开。
    """
    addr = clean_address(address)
    if is_visa_address(addr):
        res = normalize_visa_address(addr)
        return VisaTransport(res, timeout=timeout, eol=eol), res
    host, p = split_host_port(addr, port)
    try:
        port_n = int(str(p).strip() or 5025)
    except (TypeError, ValueError):
        port_n = 5025
    return (ScpiTransport(host, port_n, timeout=timeout, eol=eol),
            "%s:%d" % (host, port_n))


# ----------------------------------------------------------------------------
# 数值解析
# ----------------------------------------------------------------------------


def parse_values(resp):
    """解析逗号分隔的 SCPI 数值，遇到 NCAP/NAN/INF/空串等返回 None。"""
    out = []
    for tok in (resp or "").split(","):
        t = tok.strip()
        if not t:
            continue
        if re.match(r"^(NCAP|NAV|INV|INVALID|NAN|INF|\+INF|-INF|NA|9\.91E\+37)$", t, re.I):
            out.append(None)
            continue
        try:
            out.append(float(t))
        except ValueError:
            out.append(None)
    return out


# 手册 23.5.1.2 (PDF p.1736): FETCh...?/READ...?/CALCulate...? 返回数组的
# 第一个值是 "Reliability Indicator"。日志里 MOD:AVER? -> "4,INV,INV..."
# 的首位 4 就是它，不是测量值。含义：
#   0 OK | 1 Measurement Timeout | 3 Overdriven(输入过强)
#   4 Underdriven(输入电平过低) | 6 Trigger Timeout(无触发)
#   7 Acquisition Error(无法解码) | 8 Sync Error(无法同步)
#   15 Reference Frequency Error
RELIABILITY_TEXT = {
    0: "OK（测量值有效，无错误）",
    1: "Measurement Timeout（部分结果 INV / 未完成统计计数）",
    3: "Overdriven（输入信号电平过高，精度可能受损）",
    4: "Underdriven（输入上行信号电平过低，精度可能受损/测不出）",
    6: "Trigger Timeout（未检测到触发事件，测量未启动）",
    7: "Acquisition Error（无法正确解码 RF 输入信号）",
    8: "Sync Error（无法同步到 RF 输入信号）",
    15: "Reference Frequency Error（外部参考未锁定）",
}


def parse_reliability(resp):
    """取 FETCh 响应首位 Reliability 码，返回 (code, text)；无法解析返回 (None, text)。"""
    tok = (resp or "").split(",")[0].strip()
    try:
        code = int(float(tok))
    except (TypeError, ValueError):
        return None, "无法解析 Reliability（首段=%r）" % tok
    return code, RELIABILITY_TEXT.get(code, "Reliability=%d（未定义码）" % code)


def diagnose_reliability(code, cfg=None):
    """按 Reliability 码给针对性排查建议（手册 p.1680 排查清单）。

    Underdriven(4) 是本次实测日志的码：CMW 收到的 UE 上行信号太弱或没有，
    重点是"UE 是否真在 PUSCH 上行发射"和"期望功率/衰减/功控设置"，而非注册。
    """
    enp = (cfg or {}).get("enp", "23")
    rsrp = (cfg or {}).get("rsrp", "-80")
    if code == 4:
        return (
            "【输入上行信号电平过低 Underdriven】CMW 没收到足够强的 UE 上行信号。"
            "按手册 p.1680 逐项排查：\n"
            "  ① UE 是否真正进入 RRC 连接态并被调度在 PUSCH 持续上行发射"
            "（切换频段/带宽/信道后连接会进入 Signaling in Progress 重同步，"
            "刚注册完立即测可能还没开始发射，电流是否升到发射态可佐证）；\n"
            "  ② 期望标称功率 RFS:ENPower 当前=%s dBm，若远高于 UE 实际发射功率，"
            "CMW 输入衰减/量程会失配而判 Underdriven，建议按真实链路核对；\n"
            "  ③ 射频连线、外部衰减 EATT、RF 口是否与 DUT 实际连接一致；\n"
            "  ④ Uplink Power Control：PUSCh:LEVel / UL:PMAX / TPC MAXPower "
            "是否让 UL 信号强到能被 CMW 接收解码；\n"
            "  ⑤ 下行 RS EPRE 当前=%s dBm 是否足够 UE 稳定驻留。" % (enp, rsrp))
    if code == 3:
        return ("【输入信号过强 Overdriven】降低期望标称功率 ENPower 或"
                "增加外部衰减 EATT，避免 CMW 前端过载。")
    if code == 6:
        return ("【无触发 Trigger Timeout】测量未启动：确认 Combined Signal Path"
                "(CSPath) 场景已选中、触发源与信令应用一致（手册 p.1680 "
                "'verify that the combined signal path scenario is selected'）。")
    if code in (7, 8):
        return ("【无法解码/同步上行信号】UE 上行信号的频率、带宽、定时是否与"
                "小区配置一致；切换信道后 UE 是否已重新同步并发射。")
    if code == 1:
        return ("【测量超时】统计计数未完成：可增大测量超时或检查 UE 是否"
                "在整段测量窗口内持续发射。")
    return ("CMW 上行测量未返回有效结果。请确认 UE 已注册并被调度上行发射、"
            "CSPath 场景、射频连线与期望功率设置。")


def at(values, idx):
    if values is None or not hasattr(values, '__len__') or idx >= len(values):
        return None
    return values[idx]


def fmt(value, digits=2):
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    try:
        return ("%." + str(digits) + "f") % value
    except (TypeError, ValueError):
        return str(value)


def parse_scalar(resp):
    for v in parse_values(resp):
        if v is not None:
            return v
    return None


# ----------------------------------------------------------------------------
# 常量
# ----------------------------------------------------------------------------

# 5 项可勾选测试指标（信令模式），按 TX / RX 两个模块分组展示
# 说明：电流/电压/功率由电源默认记录，不再作为可勾选项；最大功率标签简化为 Pmax。
TX_METRIC_KEYS = ["maxpower", "aclr", "evm", "freqerr"]   # TX 指标：UE 满功率下测上行
RX_METRIC_KEYS = ["sensitivity"]                          # RX 指标：灵敏度探底
METRIC_KEYS = TX_METRIC_KEYS + RX_METRIC_KEYS
METRIC_LABELS = {
    "maxpower": "Power",
    "aclr": "ACLR",
    "evm": "EVM",
    "freqerr": "频率误差",
    "sensitivity": "灵敏度",
}


def metric_display_label(key):
    """按当前制式显示指标名（内部键保持不变，切制式只换界面文案）。"""
    _key = str(key)
    if RAT is not None:
        labels = getattr(RAT, "metric_labels", {})
        if _key in labels:
            return labels[_key]
    _base = METRIC_LABELS.get(_key, _key)
    if RAT is None:
        return _base
    # 驱动层的指标名与 LTE 版内部键不同：power/maxpower、freq/freqerr
    _alias = {"maxpower": "power", "freqerr": "freq"}
    return getattr(RAT, "metric_labels", {}).get(_alias.get(_key, _key), _base)


def tx_metric_keys_now():
    """当前制式的 TX 指标键列表（不含灵敏度；GSM 含开关谱/调制谱）。

    这些键**都出勾选框**：LTE 用 TX_METRIC_KEYS；WCDMA/GSM 用各自驱动的
    metric_keys（去掉 sensitivity）。
    其中 GSM 的 orfs_sw/orfs_mod 属于「只写报告」（REPORT_ONLY_METRIC_KEYS）：
    勾上就测、并把全量频谱写进 xlsx/txt；但仪表给的是 41 槽数组（每点还分
    左右两侧），结果表一格放不下，所以**不在界面出列**——勾选框悬停会提示
    结果在报告哪一页（见 report_only_metric_tip）。
    """
    if RAT is not None:
        return [k for k in getattr(RAT, "metric_keys", ()) if k != "sensitivity"]
    return list(TX_METRIC_KEYS)


def tx_table_metric_keys_now():
    """真正在界面结果表里占列的 TX 指标键（= 上面的列表去掉只写报告的频谱项）。"""
    return [k for k in tx_metric_keys_now() if k not in REPORT_ONLY_METRIC_KEYS]


# GSM 宽表列定义（键, 表头, 单位, 判定方向）。判定限值是 3GPP 固定值、按
# 组合动态计算（见 gsm_combo_cell_limits）：相差 = 45.005 §4.6.1 RMS 5°；
# 频差 = 45.010 §6.1 0.1 ppm × 上行载波（随 ARFCN 缩放）。超限标红。
GSM_TX_COLUMNS = {
    "power": ("power", "Power\n(dBm)", "", None),
    "freq": ("freq", "FreqErr\n(Hz)", "", None),
    "phase": ("phase", "PhaseErr\n(deg)", "", None),
    "orfs_sw": ("orfs_sw", "ORFSw\n(dBc)", "", None),
    "orfs_mod": ("orfs_mod", "ORFSm\n(dB)", "", None),
}
# GSM TX 指标的展示顺序：功率 → 频差 → 相差。
# 开关谱/调制谱**不进宽表**：仪表给的是 41 槽数组（20 负 + 载波 + 20 正，
# 真正有值的是频偏表里的点：调制谱 11 点、开关谱 4 点，每点还分 ±两侧），
# 结果表一个格子只能放一个最差值，界面放不下；
# 改为固定测量 + 全量写入报告（txt 的【开关谱/调制谱】章节、
# xlsx 的「开关谱」「调制谱」两页），界面不显示这两列。
GSM_TX_ORDER = ["power", "freq", "phase"]

# 只记录到报告、不在界面显示也不给勾选的指标（见 GSM_TX_ORDER 注释）。
# 这些键仍然留在 cfg["metrics"] 里保持 True —— measure_tx_rat 靠 enabled
# 决定要不要查这两条 SMODulation/SSWitching，去掉就不测了。
REPORT_ONLY_METRIC_KEYS = ("orfs_sw", "orfs_mod")


def report_only_metric_keys_now():
    """当前制式下「只写报告、界面不显示」的指标键（LTE/WCDMA 为空）。"""
    if RAT is None:
        return []
    return [k for k in getattr(RAT, "metric_keys", ())
            if k in REPORT_ONLY_METRIC_KEYS]


def all_metric_keys_now():
    """界面/配置要跟踪的全部指标键：可见 TX + 只写报告的频谱 + 灵敏度。

    cfg["metrics"] 必须含 report-only 键且为 True，否则 measure_tx_rat 的
    enabled 里没有它 → 压根不查 SMODulation/SSWitching → 报告里没有频谱。
    """
    return tx_metric_keys_now() + report_only_metric_keys_now() + RX_METRIC_KEYS


def is_gsm_rat():
    return RAT is not None and RAT.key == "GSM"


# 日志/结果文件名前缀：与制式一致（LTE_20261201_193000.xlsx / GSM_... / WCDMA_...）
_RAT_FILE_PREFIXES = ("LTE", "WCDMA", "GSM")


def rat_file_prefix(rat_name=None):
    """本轮日志与结果文件名前缀，跟着制式走：LTE / WCDMA / GSM。

    报告、partial 快照、恢复报告、日志共用同一个 stamp，所以统一从这里取
    前缀——否则测 GSM 也会产出 LTE_20261201_193000.xlsx，事后按文件名根本
    分不出是哪个制式的数据。rat_name 为空时取当前制式。
    """
    name = rat_name if rat_name is not None else \
        (getattr(RAT, "key", "") if RAT is not None else "LTE")
    name = str(name or "").strip().upper()
    return name if name in _RAT_FILE_PREFIXES else "LTE"


def _profile_for_key(rat_key):
    """按制式键取 profile（不切全局 RAT，仅报告导出用）；LTE/未知 → None。"""
    if rat_key is None or rat_drivers is None:
        return None
    try:
        return rat_drivers.profile_for(rat_key)
    except Exception:
        return None


def sens_metric_label(rat_key=None):
    """灵敏度明细的判据量名：LTE=Throughput，WCDMA=BLER，GSM=BER。

    rat_key 传本轮 cfg["rat"]（导出报告用）：测完 GSM 后即使用户已把界面
    切回 LTE，导出的表头也必须还是 BER。不传则按当前全局制式。
    """
    p = _profile_for_key(rat_key)
    if p is None and rat_key is None:
        p = RAT
    if p is None:
        return "Throughput"          # LTE：无 profile 对象
    return str(getattr(p, "sens_metric_label", "") or "BLER")


def sens_level_label(rat_key=None):
    """灵敏度明细的下行电平列名：LTE=RS EPRE，WCDMA=CPICH，GSM=Cell Power。"""
    p = _profile_for_key(rat_key)
    if p is None and rat_key is None:
        p = RAT
    if p is None:
        return "RS EPRE(dBm/15kHz)"  # LTE
    return str(getattr(p, "sens_level_label", "") or "DL Level(dBm)")


def sens_metric_value(rec, rat_key=None):
    """明细一行里「判据量」的数值：LTE 给 Throughput(%)，其它制式给 BER/BLER(%)。

    GSM/WCDMA 的 throughput 字段是 100-BER 的等价量（主流程拿它跟门限比），
    报告里给人看的应该是 BER/BLER 本身，不能把 97.8% 当 BER 印出去。
    """
    rec = rec or {}
    p = _profile_for_key(rat_key)
    if p is None and rat_key is None:
        p = RAT
    if p is None:
        return rec.get("throughput")
    v = rec.get("bler")
    return v if v is not None else rec.get("throughput")


def report_only_metric_tip(key):
    """「只写报告」指标勾选框的悬停说明：告诉用户结果到底在哪儿看。

    用户明确要求这两个指标仍要有勾选框（决定这轮测不测），但结果表里不显示，
    因此提示必须写清：勾选含义 + 数据落在导出报告的哪一页。
    """
    _k = str(key)
    _name = metric_display_label(_k) if RAT is not None else \
        ("开关谱" if _k == "orfs_sw" else "调制谱")
    _page = "开关谱" if _k == "orfs_sw" else "调制谱"
    _unit = ("dBm（绝对功率，限值取 3GPP TS 45.005 §4.2.2 表 4.2-4a）"
             if _k == "orfs_sw"
             else "dB（相对载波，限值取 TS 45.005 §4.2.1.3 表 a1)/b1)）")
    return ("%s（GSM TX 指标）\n"
            "勾选：本轮测量并写入报告；不勾：本轮不测，报告里也没有。\n"
            "本工具窗口的「测试结果」表**不显示**它（41 槽频谱放不进一格）。\n"
            "结果请看导出报告：\n"
            "  · xlsx →「%s」页（每组合每频偏一行，可筛选、超限标红）\n"
            "  · txt  → 文末【开关谱/调制谱】章节（频偏 | Negative | Positive）\n"
            "单位：%s" % (_name, _page, _unit))

# 灵敏度功率档（RX 模块）：UE 上行发射功率工况，影响发射机自干扰下的接收灵敏度(desense)
#   high = 大功率（TPC MAXPower，UE 升到最大功率，约 23dBm）
#   low  = 小功率（TPC CLOop + CLTPower 功率，手册示例 -10dBm）
#   both = 大+小功率都测，每信道出两个灵敏度值（结果表两列）
SENS_POWER_MODES = ["high", "low", "both"]
SENS_POWER_LABELS = {
    "high": "Pmax",
    "low": "Pmin",
    "both": "Pmax+Pmin",
}
# 测试场景复选项：Pmax / Pmin / 自定义（三者可任意复选；勾选 Pmax+Pmin 即替代
# 旧的「Pmax+Pmin」单选项）。GSM 的自定义按 PCL 范围展开成组合行；LTE/WCDMA
# 的自定义按闭环功率目标(dBm)展开成额外结果列，见 power_scenario_modes()。
POWER_SCENARIO_KEYS = ("high", "low", "custom")
POWER_SCENARIO_LABELS = {"high": "Pmax", "low": "Pmin", "custom": "自定义"}
# GSM 的场景按 PCL 档称呼（PCLmax/PCLmin），与 LTE/WCDMA 的功率档 Pmax/Pmin
# 区分开；仅用于 2G 场景复选框与状态栏文案，其它制式仍用 POWER_SCENARIO_LABELS。
GSM_POWER_SCENARIO_LABELS = {"high": "PCLmax", "low": "PCLmin", "custom": "自定义"}

# 自定义闭环功率里的"全局"频段项：频段键 '*' + 带宽键 '*' = 对所有频段、
# 所有带宽统一生效（个别频段自己设了值时优先用自己的）。
ALL_BANDS_LABEL = "所有频段(全部带宽)"


def normalize_power_scenarios(raw):
    """把配置里的复选测试场景归一成 ['high','low','custom'] 子集的列表。

    兼容老写法：'high'/'low'/'both'（both→high+low）、['high','low']、
    'high,low,custom'。空值回退 ['high']。
    """
    if isinstance(raw, str):
        parts = [p.strip().lower() for p in raw.replace("+", ",").split(",")]
    elif isinstance(raw, (list, tuple, set)):
        parts = [str(p).strip().lower() for p in raw]
    else:
        parts = []
    expanded = []
    for p in parts:
        if p == "both":
            expanded.extend(("high", "low"))
        elif p in POWER_SCENARIO_KEYS:
            expanded.append(p)
    return [k for k in POWER_SCENARIO_KEYS if k in expanded] or ["high"]


def scenario_shadow_mode(scenarios):
    """由复选列表派生旧的单值 power_scenario / sens_power_mode（兼容下游）。"""
    s = set(normalize_power_scenarios(scenarios))
    if "high" in s and "low" in s:
        return "both"
    if "low" in s:
        return "low"
    if "high" in s:
        return "high"
    return "custom"


def parse_power_mode(mode):
    """档位 token → (种类, 自定义功率 dBm)。'custom:-10' → ('custom', -10.0)。"""
    m = str(mode or "high").strip()
    if m.startswith("custom:"):
        try:
            return "custom", float(m.split(":", 1)[1])
        except (TypeError, ValueError):
            return "high", None
    return (m if m in ("high", "low") else "high"), None


def power_mode_label(mode):
    """结果表列标注：'Pmax' / 'Pmin' / '-10dBm'（自定义闭环功率目标）。"""
    kind, dbm = parse_power_mode(mode)
    if kind == "custom":
        return "%gdBm" % dbm
    return SENS_POWER_LABELS.get(kind, kind)


def normalize_power_custom_ranges(raw):
    """LTE/WCDMA 自定义闭环功率范围：{频段: {带宽: [[lo,hi], ...]}}。

    数值为闭环功率目标 dBm（整数，-50~23），同一 (频段,带宽) 可多段；
    重叠/相邻段自动合并。带宽键 '*' 表示该频段所有带宽共用。
    """
    if not isinstance(raw, dict):
        return {}
    out = {}
    for band, bwmap in raw.items():
        if not isinstance(bwmap, dict):
            continue
        b_out = {}
        for bw, groups in bwmap.items():
            segs = []
            seq = groups if isinstance(groups, (list, tuple)) else [groups]
            for g in seq:
                if isinstance(g, (list, tuple)) and len(g) >= 2:
                    lo, hi = g[0], g[1]
                else:
                    lo = hi = g
                try:
                    lo = max(-50, min(23, int(round(float(lo)))))
                    hi = max(-50, min(23, int(round(float(hi)))))
                except (TypeError, ValueError):
                    continue
                segs.append((min(lo, hi), max(lo, hi)))
            segs.sort()
            merged = []
            for lo, hi in segs:
                if merged and lo <= merged[-1][1] + 1:
                    merged[-1] = (merged[-1][0], max(merged[-1][1], hi))
                else:
                    merged.append((lo, hi))
            if merged:
                b_out[str(bw)] = [[lo, hi] for lo, hi in merged]
        if b_out:
            out[str(band)] = b_out
    return out


def custom_power_dbm_list(band, bw, cfg):
    """取某 (频段,带宽) 的自定义闭环功率值列表；未设置返回 []。

    兜底顺序（就近优先）：该 (频段,带宽) → 该频段的 '*'（所有带宽共用）
    → 全局 '*'/'*'（所有频段、所有带宽）。全局项只在该组合自己没设值时才
    生效，这样既能"一次配好全频段"，又能给个别频段单独覆盖。
    """
    raw = normalize_power_custom_ranges(cfg.get("power_custom_ranges"))
    bwmap = raw.get(str(band)) or {}
    groups = bwmap.get(str(bw)) or bwmap.get("*") or []
    if not groups and str(band) != "*":
        groups = (raw.get("*") or {}).get("*") or []
    vals = []
    for lo, hi in groups:
        try:
            vals.extend(range(int(lo), int(hi) + 1))
        except (TypeError, ValueError):
            continue
    return sorted(set(vals))


def configured_power_modes(cfg, band=None, bw=None):
    """界面/导出用的完整档位列表：未指定频段时汇入所有已设自定义功率值。"""
    scenarios = normalize_power_scenarios(
        cfg.get("power_scenarios") or cfg.get("power_scenario") or "high")
    if band is not None and bw is not None:
        return power_scenario_modes(cfg, band, bw)
    out = [k for k in scenarios if k != "custom"]
    if "custom" in scenarios and not is_gsm_rat():
        for b, bwmap in (cfg.get("power_custom_ranges") or {}).items():
            for w in bwmap:
                for v in custom_power_dbm_list(b, w, cfg):
                    tok = "custom:%g" % v
                    if tok not in out:
                        out.append(tok)
    return out or ["high"]


def power_scenario_modes(cfg, band=None, bw=None):
    """本轮要跑的档位 token 列表：['high','low','custom:-10', ...]。

    GSM 的自定义 PCL 已展开到 combos 的行里（见 gsm_pcl_list_for），这里
    只返回 high/low；LTE/WCDMA 的自定义功率值逐档展开成额外列。
    """
    modes = normalize_power_scenarios(
        cfg.get("power_scenarios") or cfg.get("power_scenario") or "high")
    out = []
    for m in modes:
        if m == "custom":
            if is_gsm_rat():
                continue
            for v in custom_power_dbm_list(band, bw, cfg):
                out.append("custom:%g" % v)
        elif m not in out:
            out.append(m)
    return out or ["high"]

BW_CHOICES = ["B014", "B030", "B050", "B100", "B150", "B200"]
BW_TO_MHZ = {"B014": 1.4, "B030": 3.0, "B050": 5.0,
             "B100": 10.0, "B150": 15.0, "B200": 20.0}
MHZ_TO_BW = {m: c for c, m in BW_TO_MHZ.items()}

# 勾选频段时的默认带宽：只勾 10MHz（用户指定），不再自动全选该频段所有支持的带宽。
# 不支持 10MHz 的频段由 default_bw_for_band() 取最接近 10MHz 的支持带宽。
DEFAULT_BW = "B100"          # 10MHz

# 界面显示名与 CMW500 SCPI 内部键分离：
#   内部键（config.json / SCPI 命令 / 信道表 key）: 频段 "OB<n>"、带宽 "B0xx"
#     —— CMW500 的 CONF:LTE:SIGN:BAND / :CELL:BAND:DL 只接受这两种写法，不能改。
#   界面显示（复选框 / 结果表 / Excel / TXT / 日志）: 频段 "B<n>"、带宽 "1.4MHz"…


def band_label(band):
    """内部键 -> 界面频段显示名: OB1 -> B1；WCDMA/GSM 由驱动命名。"""
    s = str(band or "")
    if not s:
        return ""
    if RAT is not None:
        return RAT.band_label(s, channel_table().get(s) or {})
    return "B" + s[2:] if s.upper().startswith("OB") else s


def bw_label(bw):
    """内部键 -> 界面带宽显示名: B014 -> 1.4MHz, B100 -> 10MHz。

    WCDMA/GSM 的带宽不是测试变量：band_supported_bws() 用 B050/B014 做栅格
    占位，界面要显示该制式的真实带宽（3.84MHz / 200kHz），不能照搬 LTE 的
    "5MHz/1.4MHz"，否则用户会以为带宽选错了。
    """
    s = str(bw or "")
    if not s:
        return ""
    if RAT is not None:
        if RAT.key == "WCDMA" and s == "B050":
            return "3.84MHz"
        if RAT.key == "GSM" and s == "B014":
            return "200kHz"
    m = BW_TO_MHZ.get(s)
    return ("%gMHz" % m) if m is not None else s


def bw_code(mhz):
    """带宽(MHz) -> CMW500 带宽代码: 1.4 -> B014, 10 -> B100。"""
    m = float(mhz)
    return MHZ_TO_BW.get(m) or ("B%03d" % int(round(m * 10)))


def combo_display(band, bw):
    """组合前缀显示名，如 'B1 / 10MHz'。"""
    return "%s / %s" % (band_label(band), bw_label(bw))


# ----------------------------------------------------------------------------
# LTE 频段 / 支持带宽 / 低中高信道
#   数据源: 本目录 specs\LTE\bands.json（RF Band Tool / 3GPP R19 快照，已随工具复制）
#   算法  : TS 36.101 5.7.3，信道中心须离频段边界 >= B/2（本文件 _hml_from_range）
#           lo = max(n_offs + B*5, n_min), hi = min(n_max - B*5 + 1, n_max),
#           mid = (lo + hi)//2
#   各频段支持的带宽直接取 bands.json 的 bandwidths_mhz，不再手工维护清单。
#   加载优先级: ① 本目录 specs\LTE\bands.json 现场计算
#               ② 同目录 lte_channels.json 快照 ③ 内联兜底表
#   全程只访问本工具目录，不依赖任何外部路径。
#   重要  : 信道中心须离频段边界 >= B/2，不能取 EARFCN 范围两端。
#           例如 B1 / 10MHz 的低信道是 CH50 而非 CH0；CH0 会让整条 10MHz 信道
#           有一半越出频段 → CMW 收不到上行(Reliability=4)，UE 从注册态掉到 idle。
# ----------------------------------------------------------------------------
LOCAL_BANDS_JSON = os.path.join(APP_DIR, "specs", "LTE", "bands.json")
# UL 参考信道 RB 配置（REFSENS，3GPP TS 36.521-1 表 7.3.5-2）
#   源自 E:\LTE&NR\rf_tool\specs\LTE\ul_cfg.json，已复制到本目录 specs\LTE\，
#   格式 {band: {bw MHz: "LCRB@RBstart"}}，与 bands.json 同一份 R19 快照。
#   灵敏度测试按当前 (band,bw) 取该配置，经 UDCH 精确下发 RB 数+起始 RB。
LOCAL_UL_CFG_JSON = os.path.join(APP_DIR, "specs", "LTE", "ul_cfg.json")
# 3GPP 参考灵敏度（Full Cell BW Pow, dBm）：{band: {bw MHz: dBm}}。
#   用于灵敏度首信道"理论种子"起步，省去 -85 起的强信号空扫；经真机验证
#   B1/10MHz 理论 -96.3 vs 实测 -97.2dBm，误差 <1dB。
LOCAL_REFSENS_JSON = os.path.join(APP_DIR, "specs", "LTE", "refsens.json")
LTE_CHANNELS_JSON = os.path.join(APP_DIR, "specs", "LTE", "lte_channels.json")
CHANNEL_POSITIONS = ("低", "中", "高")

# 低/中/高 DL EARFCN，按 (频段, 带宽) 组织；元组 = (低, 中, 高)
# 仅列出该频段实际支持的带宽（TS 36.101 Table 5.6.1-1），不支持的组合会被跳过。
LTE_CHANNEL_TABLE = {
    "OB1": {"B050": (25, 300, 575), "B100": (50, 300, 550), "B150": (75, 300, 525), "B200": (100, 300, 500)},
    "OB2": {"B014": (607, 900, 1193), "B030": (615, 900, 1185), "B050": (625, 900, 1175), "B100": (650, 900, 1150), "B150": (675, 900, 1125), "B200": (700, 900, 1100)},
    "OB3": {"B014": (1207, 1575, 1943), "B030": (1215, 1575, 1935), "B050": (1225, 1575, 1925), "B100": (1250, 1575, 1900), "B150": (1275, 1575, 1875), "B200": (1300, 1575, 1850)},
    "OB4": {"B014": (1957, 2175, 2393), "B030": (1965, 2175, 2385), "B050": (1975, 2175, 2375), "B100": (2000, 2175, 2350), "B150": (2025, 2175, 2325), "B200": (2050, 2175, 2300)},
    "OB5": {"B014": (2407, 2525, 2643), "B030": (2415, 2525, 2635), "B050": (2425, 2525, 2625), "B100": (2450, 2525, 2600)},
    "OB6": {"B050": (2675, 2700, 2725), "B100": (2700, 2700, 2700)},
    "OB7": {"B050": (2775, 3100, 3425), "B100": (2800, 3100, 3400), "B150": (2825, 3100, 3375), "B200": (2850, 3100, 3350)},
    "OB8": {"B014": (3457, 3625, 3793), "B030": (3465, 3625, 3785), "B050": (3475, 3625, 3775), "B100": (3500, 3625, 3750)},
    "OB9": {"B050": (3825, 3975, 4125), "B100": (3850, 3975, 4100), "B150": (3875, 3975, 4075), "B200": (3900, 3975, 4050)},
    "OB10": {"B050": (4175, 4450, 4725), "B100": (4200, 4450, 4700), "B150": (4225, 4450, 4675), "B200": (4250, 4450, 4650)},
    "OB11": {"B050": (4775, 4850, 4925), "B100": (4800, 4850, 4900)},
    "OB12": {"B014": (5017, 5095, 5173), "B030": (5025, 5095, 5165), "B050": (5035, 5095, 5155), "B100": (5060, 5095, 5130)},
    "OB13": {"B050": (5205, 5230, 5255), "B100": (5230, 5230, 5230)},
    "OB14": {"B050": (5305, 5330, 5355), "B100": (5330, 5330, 5330)},
    "OB17": {"B050": (5755, 5790, 5825), "B100": (5780, 5790, 5800)},
    "OB18": {"B050": (5875, 5925, 5975), "B100": (5900, 5925, 5950), "B150": (5925, 5925, 5925)},
    "OB19": {"B050": (6025, 6075, 6125), "B100": (6050, 6075, 6100), "B150": (6075, 6075, 6075)},
    "OB20": {"B050": (6175, 6300, 6425), "B100": (6200, 6300, 6400), "B150": (6225, 6300, 6375), "B200": (6250, 6300, 6350)},
    "OB21": {"B050": (6475, 6525, 6575), "B100": (6500, 6525, 6550), "B150": (6525, 6525, 6525)},
    "OB22": {"B050": (6625, 7000, 7375), "B100": (6650, 7000, 7350), "B150": (6675, 7000, 7325), "B200": (6700, 7000, 7300)},
    "OB33": {"B050": (36025, 36100, 36175), "B100": (36050, 36100, 36150), "B150": (36075, 36100, 36125), "B200": (36100, 36100, 36100)},
    "OB34": {"B050": (36225, 36275, 36325), "B100": (36250, 36275, 36300), "B150": (36275, 36275, 36275)},
    "OB35": {"B014": (36357, 36650, 36943), "B030": (36365, 36650, 36935), "B050": (36375, 36650, 36925), "B100": (36400, 36650, 36900), "B150": (36425, 36650, 36875), "B200": (36450, 36650, 36850)},
    "OB36": {"B014": (36957, 37250, 37543), "B030": (36965, 37250, 37535), "B050": (36975, 37250, 37525), "B100": (37000, 37250, 37500), "B150": (37025, 37250, 37475), "B200": (37050, 37250, 37450)},
    "OB37": {"B050": (37575, 37650, 37725), "B100": (37600, 37650, 37700), "B150": (37625, 37650, 37675), "B200": (37650, 37650, 37650)},
    "OB38": {"B050": (37775, 38000, 38225), "B100": (37800, 38000, 38200), "B150": (37825, 38000, 38175), "B200": (37850, 38000, 38150)},
    "OB39": {"B050": (38275, 38450, 38625), "B100": (38300, 38450, 38600), "B150": (38325, 38450, 38575), "B200": (38350, 38450, 38550)},
    "OB40": {"B050": (38675, 39150, 39625), "B100": (38700, 39150, 39600), "B150": (38725, 39150, 39575), "B200": (38750, 39150, 39550)},
}

# 频段 DL EARFCN 全范围（仅用于展示/兜底，不再用于选信道）
LTE_BAND_DL_RANGE = {
    "OB1": (0, 599), "OB2": (600, 1199), "OB3": (1200, 1949),
    "OB4": (1950, 2399), "OB5": (2400, 2649), "OB6": (2650, 2749),
    "OB7": (2750, 3449), "OB8": (3450, 3799), "OB9": (3800, 4149),
    "OB10": (4150, 4749), "OB11": (4750, 4949), "OB12": (5010, 5179),
    "OB13": (5180, 5279), "OB14": (5280, 5379), "OB17": (5730, 5849),
    "OB18": (5850, 5999), "OB19": (6000, 6149), "OB20": (6150, 6449),
    "OB21": (6450, 6599), "OB22": (6600, 7399),
    "OB33": (36000, 36199), "OB34": (36200, 36349), "OB35": (36350, 36949),
    "OB36": (36950, 37549), "OB37": (37550, 37749), "OB38": (37750, 38249),
    "OB39": (38250, 38649), "OB40": (38650, 39649),
}

_CHANNEL_TABLE_CACHE = None
_CHANNEL_TABLE_SOURCE = ""
# LTE 表的来源单独存一份：切到 GSM/WCDMA 再切回来时，_CHANNEL_TABLE_SOURCE
# 已被制式路径覆盖，缓存命中就不能再据此写日志
_LTE_TABLE_SOURCE = ""


def _hml_from_range(dl, bw_mhz):
    """按 TS 36.101 5.7.3 计算 DL 低/中/高 EARFCN（信道须整条落在频段内）。

    B*5 = (B/2)/0.1MHz，即信道中心须离频段边界至少半个带宽，
    保证整条信道落在工作频段内。
    """
    try:
        offs = int(round(float(bw_mhz) * 5))
        lo = max(int(dl["n_offs"]) + offs, int(dl["n_min"]))
        hi = min(int(dl["n_max"]) - offs + 1, int(dl["n_max"]))
    except (KeyError, TypeError, ValueError):
        return None
    if lo > hi:
        return None
    return (lo, (lo + hi) // 2, hi)


def _table_from_bands_json(path):
    """读本目录 data\\LTE\\bands.json，现场生成全量 频段×支持带宽 信道表。"""
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    table = {}
    for num, rec in data.items():
        dl = (rec.get("earfcn") or {}).get("dl")
        if not dl:
            continue
        chans = {}
        for mhz in (rec.get("bandwidths_mhz") or []):
            h = _hml_from_range(dl, mhz)
            if h:
                chans[bw_code(mhz)] = h
        if chans:
            table["OB%d" % int(num)] = chans
    return table


def _table_from_snapshot(path):
    """读同目录 lte_channels.json（refresh_lte_channels.py 生成的便携快照）。"""
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    table = {}
    for band, rec in (data.get("bands") or {}).items():
        chans = rec.get("channels") or {}
        table[band] = {bw: (int(h["low"]), int(h["mid"]), int(h["high"]))
                       for bw, h in chans.items()}
    return table


def _load_lte_channel_table():
    """按优先级加载信道表，返回 (table, 来源说明)。

    ① 本目录 data\\LTE\\bands.json：本地权威快照，改此文件即生效；
    ② lte_channels.json：便携全量快照（bands.json 缺失/损坏时回退）；
    ③ 内联兜底表：前两者都缺失/损坏时，保证单 .py 也能独立运行。
    """
    sources = (
        (LOCAL_BANDS_JSON, lambda: _table_from_bands_json(LOCAL_BANDS_JSON)),
        (LTE_CHANNELS_JSON, lambda: _table_from_snapshot(LTE_CHANNELS_JSON)),
        ("内联兜底表", lambda: dict(LTE_CHANNEL_TABLE)),
    )
    for name, loader in sources:
        try:
            t = loader()
            if t:
                return t, name
        except Exception:
            continue
    return dict(LTE_CHANNEL_TABLE), "内联兜底表"


def channel_table():
    global _CHANNEL_TABLE_CACHE, _CHANNEL_TABLE_SOURCE, _LTE_TABLE_SOURCE
    if RAT is not None:              # WCDMA/GSM：直接返回驱动的频段表
        # 来源说明也要跟着换，否则 GSM/WCDMA 的运行日志里仍写着 specs\LTE\bands.json
        _CHANNEL_TABLE_SOURCE = os.path.join(APP_DIR, "specs", RAT.key, "bands.json")
        return RAT.load_bands()[0]
    if _CHANNEL_TABLE_CACHE is None:
        _CHANNEL_TABLE_CACHE, _LTE_TABLE_SOURCE = _load_lte_channel_table()
    _CHANNEL_TABLE_SOURCE = _LTE_TABLE_SOURCE
    return _CHANNEL_TABLE_CACHE


def channel_table_source():
    """返回当前生效的信道数据来源（写进运行日志，便于核对）。"""
    channel_table()
    return _CHANNEL_TABLE_SOURCE


# ---------------------------------------------------------------- TDD 支持 ---
# 依据 R&S CMW-KM5xx/-KS5xx User Manual 1173.9628.02：
#   CONFigure:LTE:SIGN[:PCC]:DMODe FDD|TDD   （p.306，FDD 需 KS500 / TDD 需 KS550）
#   CONFigure:LTE:SIGN:CELL[:PCC]:ULDL 0..6  （p.397，仅 TDD）
#   CONFigure:LTE:SIGN:CELL[:PCC]:SSUBframe 0..9（p.397，仅 TDD）
# 实测 112703.log：FDD 模式下写 TDD band → -221 Settings conflict；
# 直连探测本仪表 DMODe TDD → -220 access permission（无 KS550 授权）。
def _bands_json():
    """读取 specs/LTE/bands.json（含每个频段的 duplex 字段），带缓存。"""
    global _BANDS_JSON_CACHE
    try:
        return _BANDS_JSON_CACHE
    except NameError:
        pass
    _BANDS_JSON_CACHE = {}
    try:
        with open(LOCAL_BANDS_JSON, "r", encoding="utf-8") as f:
            _BANDS_JSON_CACHE = json.load(f)
    except Exception:
        pass
    return _BANDS_JSON_CACHE


def band_duplex(band):
    """返回频段的双工模式 'FDD' / 'TDD'；未知按 FDD（保守）。"""
    n = str(_band_num(band))
    rec = _bands_json().get(n) or {}
    return "TDD" if str(rec.get("duplex", "")).upper() == "TDD" else "FDD"


def is_tdd_band(band):
    return band_duplex(band) == "TDD"


def tdd_cell_commands(cfg, band):
    """TDD 小区所需帧结构配置（DMODe + ULDL + SSUBframe），FDD 返回 []。

    必须在 CELL OFF 之后、BAND/CHAN 之前下发（duplex 决定 BAND 允许范围，
    手册 p.306: TDD band 仅 OB33~OB53）。ULDL/SSUB 为 3GPP TS 36.211 子帧配置，
    由 config 的 tdd_uldl / tdd_ssub 指定（默认 1 / 7，常用测例配置）。
    """
    if not is_tdd_band(band):
        return []
    p = "LTE:SIGN"

    def _ival(key, default, lo, hi):
        try:
            v = int(float((cfg or {}).get(key, default)))
        except (TypeError, ValueError):
            v = default
        return max(lo, min(hi, v))

    uldl = _ival("tdd_uldl", 1, 0, 6)
    ssub = _ival("tdd_ssub", 7, 0, 9)
    return [
        "CONF:%s:DMODe TDD" % p,
        "CONF:%s:CELL:ULDL %d" % (p, uldl),
        "CONF:%s:CELL:SSUBframe %d" % (p, ssub),
    ]


def fdd_cell_commands():
    """从 TDD 切回 FDD 时必须显式复位 duplex（否则 BAND OB1~32 被拒）。"""
    return ["CONF:LTE:SIGN:DMODe FDD"]


def detect_tdd_capability(scpi, log=None):
    """探测仪表是否支持 TDD 信令。返回 (bool, detail)。

    关键（真机实测 2026-11-25）：**CELL ON 状态下改 duplex 会被 -220
    "access permission" 拒绝**——这是状态保护，不是缺选件。探测必须先把
    小区关掉，切 TDD 验证后恢复原 duplex 与原 CELL 状态，全程不留残留。
    """
    p = "LTE:SIGN"
    def _q(cmd):
        return str(scpi.query(cmd, timeout=2.0)).strip()
    try:
        # 必须先清空错误队列：参考工具 2026-11-25-13-04-19_1756.log 实证本仪表
        # CELL OFF 后 CONF:LTE:SIGN:DMOD TDD 返回 0,"No error"。此前探测读到的
        # -220 "access permission" 是队列里此前 CELL ON 状态误操作的历史残留，
        # 不清队列会把支持 TDD 的仪表误判为不支持并剔除全部 TDD 组合。
        scpi.write("*CLS")
        orig_duplex = _q("CONF:%s:DMODe?" % p).upper()
        orig_cell = _q("SOUR:%s:CELL:STAT?" % p).upper()
    except Exception as e:
        return False, "读取 duplex/cell 状态失败: %s" % e
    was_on = not orig_cell.startswith("OFF")
    if orig_duplex.startswith("TDD"):
        return True, "当前 duplex=TDD（已启用）"
    if was_on:
        scpi.write("SOUR:%s:CELL:STAT OFF" % p)
        time.sleep(0.3)
        # 与参考工具一致：关小区后查询一次状态确认已释放，再改 duplex
        try:
            _q("SOUR:%s:CELL:STAT:ALL?" % p)
        except Exception:
            pass
    err = ""
    try:
        scpi.write("CONF:%s:DMODe TDD" % p)
        err = _q("SYST:ERR?")
    except Exception as e:
        err = str(e)
    finally:
        # 恢复原 duplex（探测总是从 FDD 起）与原 CELL 状态
        try:
            scpi.write("CONF:%s:DMODe FDD" % p)
        except Exception:
            pass
        if was_on:
            try:
                scpi.write("SOUR:%s:CELL:STAT ON" % p)
            except Exception:
                pass
        try:
            scpi.write("*CLS")   # 探测产生的错误不留给用户正常测试
        except Exception:
            pass
    if "-220" in err or "-221" in err or "permission" in err.lower():
        return False, "仪表拒绝 TDD duplex（需 CMW-KS550 选件）: %s" % err[:100]
    return True, "TDD duplex 可设置（小区关断后验证）"



_UL_CFG_CACHE = None


def ul_cfg_table():
    """加载 UL RB 配置 {band: {bwMHz: (lcrb, start_rb)}}，本地 specs/LTE/ul_cfg.json。

    键归一：频段 OB1/B1 → "1"；带宽 B100 → 10.0 → JSON 键 "10"。
    缺失/损坏返回空字典（调用方回退到满 RB@0，不影响其它指标）。
    """
    global _UL_CFG_CACHE
    if _UL_CFG_CACHE is not None:
        return _UL_CFG_CACHE
    out = {}
    try:
        with open(LOCAL_UL_CFG_JSON, encoding="utf-8") as f:
            raw = json.load(f)
        for band, bws in raw.items():
            row = {}
            for bw, spec in (bws or {}).items():
                m = re.match(r"^\s*(\d+)\s*@\s*(\d+)\s*$", str(spec))
                if m:
                    row[float(bw)] = (int(m.group(1)), int(m.group(2)))
            if row:
                out[_band_num(band)] = row
    except Exception:
        out = {}
    _UL_CFG_CACHE = out
    return out


def ul_rb_for(band, bw):
    """返回 (band,bw) 的 (LCRB, RBstart)，数据缺失返回 None。"""
    mhz = BW_TO_MHZ.get(bw)
    if mhz is None:
        try:
            mhz = float(bw)
        except (TypeError, ValueError):
            return None
    return (ul_cfg_table().get(_band_num(band)) or {}).get(mhz)


def ul_rb_display(band, bw):
    """返回 (band,bw) 的 UL RB 配置显示串 'LCRB@RBstart'（如 50@0），缺失返回 '—'。

    用于结果表固定组合列（信道之后）；数据来自本地 ul_cfg.json。
    """
    rb = ul_rb_for(band, bw)
    return ("%d@%d" % (rb[0], rb[1])) if rb else "—"


def ul_rb_display_from_combo(label):
    """从组合显示名（如 'B1 / 10MHz / 低(CH50)'）解析出 UL RB 配置显示串。

    label 拆成 band 显示名(B1) 与带宽显示名(10MHz)，反查 ul_cfg；
    解析不出返回 '—'。make_wide_row 只有 combo_label 时使用。
    """
    parts = [p.strip() for p in str(label or "").split("/")]
    if len(parts) < 2:
        return "—"
    band = parts[0]
    m = re.search(r"([\d.]+)\s*MHz", parts[1], re.I)
    if not m:
        return "—"
    return ul_rb_display(band, float(m.group(1)))


def ul_cfg_source():
    """返回 UL RB 数据来源说明（写进日志/报告）。"""
    return "本地 specs/LTE/ul_cfg.json (E:\\LTE&NR 快照, TS 36.521-1 表 7.3.5-2)"


def ul_rmc_ul_cmds(band, bw, full_rb=None, for_tx=False):
    """生成 UL RMC 的 (RMC:UL, RBP:UL) 两条命令。

    for_tx=True → TX 口径，强制满 RB（25/50/75/100 全带宽 + LOW）。
    for_tx=False → RX（灵敏度）口径，按 ul_cfg 的 LCRB@RBstart 部分分配。

    为什么要分两套：3GPP TS 36.521-1 把发射机（§6）与接收机（§7）的 RB 分配
    定义成两套。§6 各项 TX 指标一律按**满 RB** 测（表 6.2.2-1 的 NRB 就是带宽
    上限），而 ul_cfg.json 里的 20@11 / 20@16 出自 §7.3 灵敏度测试的**部分 RB**
    分配。此前把 §7 的口径套到 TX 上，B20/15MHz 只发 20/75 个 RB，功率谱密度
    比满带宽高约 5.7 dB，把原本就不多的输入余量吃掉 → CMW 前端 Overdriven
    （Reliability=3，全 INV）。真机 2026-12-04 的 8 份 log 里，B20 唯一满 RB 的
    5MHz(25@0) 从不失败，而部分分配的 15MHz(20@11) 三次里炸两次，正是这个原因。

    历史背景：ul_cfg.json 的数值来自参考工具 ASRrun（同一台 CMW500 FW3.8.10）
    每个带宽下发的 UL RMC，B20 10MHz→N20+LOW、15MHz→N20+P11、20MHz→N20+P16。
    那套配置在 RX（灵敏度）段是对的。当年"满 RB 下发后 10→15MHz 热切 UE 上行
    建不起来（NCAP 54%）"的结论，事后看是被 NCAP 误导——有效测量里同样有 54%
    的结构性 NCAP；真正的原因是 RX 口径残留（现由 TX/RX 两段式解决）。所以
    TX 段恢复满 RB 不会重现当年那个现象。

    ul_cfg 缺失时回退到 full_rb（默认 bw*5）+ LOW，保持原行为。
    """
    p = "LTE:SIGN"
    rb = ul_rb_for(band, bw)
    if (not for_tx) and rb and rb[0] > 0:
        lcrb, start = int(rb[0]), int(rb[1])
        ul = "CONF:%s:CONN:RMC:UL N%d,QPSK,KEEP" % (p, lcrb)
        rbp = "CONF:%s:CONN:RMC:RBP:UL %s" % (
            p, "LOW" if start <= 0 else "P%d" % start)
        return ul, rbp
    n = full_rb
    if n is None:
        try:
            n = 6 if bw == "B014" else int((BW_TO_MHZ.get(bw) or 10) * 5)
        except (TypeError, ValueError):
            n = 50
    return ("CONF:%s:CONN:RMC:UL N%d,QPSK,KEEP" % (p, int(n)),
            "CONF:%s:CONN:RMC:RBP:UL LOW" % p)


def _band_num(band):
    m = re.search(r"\d+", str(band))
    return int(m.group()) if m else 0


def all_bands():
    """全部可测频段（内部键 OB<n>，按频段号数值升序）。"""
    return sorted(channel_table().keys(), key=_band_num)


# 频段清单由本目录 specs\LTE\bands.json 驱动，替代原先手写的 1~14/17~22/33~40 共 30 个
ALL_BANDS = all_bands()
FDD_BANDS = [b for b in ALL_BANDS if _band_num(b) < 33]   # 兼容旧引用
TDD_BANDS = [b for b in ALL_BANDS if _band_num(b) >= 33]


def band_supported_bws(band):
    """返回该频段支持的带宽代码集合（按 BW_CHOICES 顺序）。

    LTE 取 data\\LTE\\bands.json 的 bandwidths_mhz；WCDMA 固定 3.84MHz（用
    B050 作栅格占位）、GSM 固定 200kHz（用 B014 占位）——这两个制式带宽
    不是测试变量，占位只用于复用现有勾选/组合界面。
    """
    if RAT is not None:
        return ["B050"] if RAT.key == "WCDMA" else ["B014"]
    rec = channel_table().get(band) or {}
    return [w for w in BW_CHOICES if w in rec]


def default_bw_for_band(band):
    """勾选频段时默认只勾这一个带宽：优先 10MHz。

    少数频段不支持 10MHz（B31/B51/B54/B72/B73/B87/B88/B106），
    则取与其支持带宽中频率最接近 10MHz 的那个（实际为 5MHz 或 3MHz），
    保证「默认只勾一个」，且不会下发该频段不支持的非法带宽。
    """
    sup = band_supported_bws(band)
    if not sup:
        return None
    if DEFAULT_BW in sup:
        return DEFAULT_BW
    return min(sup, key=lambda w: (abs(BW_TO_MHZ[w] - BW_TO_MHZ[DEFAULT_BW]),
                                   -BW_TO_MHZ[w]))


def ui_bw_choices():
    """当前制式要显示的带宽列：LTE 全套，WCDMA/GSM 只留各自的固定占位列。"""
    if RAT is None:
        return list(BW_CHOICES)
    return [w for w in BW_CHOICES
            if any(w in band_supported_bws(b) for b in ALL_BANDS)] or list(BW_CHOICES)


def min_bw_for_band(band):
    """该频段支持的最小带宽（「最小带宽」批量按钮用）。

    与 default_bw_for_band（默认 10MHz）不同：这里按带宽数值取最小的一个，
    例如 B1 支持 5/10/15/20MHz → 5MHz；B2 支持 1.4/3/5/10/15/20MHz → 1.4MHz。
    带宽表缺失或无合法带宽时返回 None，调用方按「全清」处理。
    """
    sup = band_supported_bws(band)
    if not sup:
        return None
    return min(sup, key=lambda w: BW_TO_MHZ[w])


def normalize_band_bws(cfg):
    """把配置规范成 {band: [bw, ...]}，每个频段只保留它支持的带宽。

    兼容旧版全局 bws：旧配置里 bands=["OB1","OB2"], bws=["B100"] 时，
    只把 B100 迁移给这两个旧频段，其余 61 个频段保持未选，
    避免旧全局带宽扩散到所有频段（那会产生大量用户没勾过的组合）。
    """
    raw = cfg.get("band_bws") or {}
    legacy_bands = set(cfg.get("bands") or [])
    legacy_bws = set(cfg.get("bws") or [])
    out = {}
    for b in all_bands():
        if b in raw:
            chosen = list(raw.get(b) or [])
        elif not raw and b in legacy_bands:
            chosen = [w for w in BW_CHOICES if w in legacy_bws]
        else:
            chosen = []
        supported = set(band_supported_bws(b))
        out[b] = [w for w in BW_CHOICES if w in chosen and w in supported]
    return out


def all_band_channels(band, bw=None):
    """返回某频段在指定带宽下【全部】合法 DL 信道（全信道扫描用）。

    LTE：与 _hml_from_range 同一 3GPP TS 36.101 5.7.3 口径——信道中心离频段
    边缘至少半个带宽，EARFCN 从 lo 到 hi 逐个枚举；低/中/高只是其中三点。
    WCDMA/GSM：展开 RAT 频段表的全部 DL UARFCN/ARFCN 分段（这两制式没有
    带宽选择概念，不做 B/2 内缩）；自定义范围/点数统计也走同一口径。
    返回 [(位置标签, 信道号), ...]，位置标签统一为「全」。
    """
    if RAT is not None:
        rec = channel_table().get(band) or {}
        try:
            return [("全", ch) for ch in RAT.all_channels(rec)]
        except Exception:
            return []
    if bw is None:
        supported = band_supported_bws(band)
        bw = supported[0] if supported else ""
    mhz = BW_TO_MHZ.get(bw)
    if mhz is None:
        return []
    rec = _bands_json().get(str(_band_num(band))) or {}
    dl = (rec.get("earfcn") or {}).get("dl") or {}
    lo = hi = None
    try:
        offs = int(round(float(mhz) * 5))   # B/2 对应的 EARFCN 数（每信道 100kHz）
        lo = max(int(dl["n_offs"]) + offs, int(dl["n_min"]))
        hi = min(int(dl["n_max"]) - offs + 1, int(dl["n_max"]))
    except (KeyError, TypeError, ValueError):
        pass
    if lo is None or hi is None or lo > hi:
        # 兜底：用低/中/高表的最小/最大 EARFCN 作全扫窗口
        pts = band_channels(band, bw)
        if not pts:
            return []
        lo = min(int(e) for _, e in pts)
        hi = max(int(e) for _, e in pts)
    return [("全", earfcn) for earfcn in range(lo, hi + 1)]


def range_channels(band, bw, start, end):
    """自定义信道范围：返回 [start, end] 内该频段带宽下的合法 DL EARFCN。

    只保留 all_band_channels() 中的合法信道，越界部分忽略；位置标签统一为
    「范围」。start > end 时自动交换，非法输入返回空列表。
    """
    try:
        lo, hi = int(start), int(end)
    except (TypeError, ValueError):
        return []
    if lo > hi:
        lo, hi = hi, lo
    return [("范围", earfcn) for _pos, earfcn in all_band_channels(band, bw)
            if lo <= earfcn <= hi]


def normalize_channel_ranges(raw):
    """规范化自定义信道范围：{band: {bw: [首,末]}}，只保留合法整数对。

    读盘/热重载可能有字符串数字或首末颠倒，这里统一成 int 且升序；
    坏条目直接丢弃，不让配置污染组合枚举。
    """
    out = {}
    for b, ws in (raw or {}).items():
        if not isinstance(ws, dict):
            continue
        inner = {}
        for w, v in ws.items():
            try:
                if len(v) != 2:
                    continue
                lo, hi = int(v[0]), int(v[1])
                if lo > hi:
                    lo, hi = hi, lo
                inner[str(w)] = [lo, hi]
            except (TypeError, ValueError):
                continue
        if inner:
            out[str(b)] = inner
    return out


def gsm_pcl_list_for(band, cfg):
    """按 GSM 测试场景配置解析某频段要测的 PCL 列表。

    max → [最大PCL]（MS 最大发射功率档，900 族 PCL5/33dBm、DCS·PCS PCL0/30dBm）；
    min → [最小PCL]（900 族 PCL19/5dBm、DCS·PCS PCL15/0dBm）；
    range → 该频段自己的自定义 PCL 范围 gsm_pcl_ranges[band]=[[首,末], ...]
            （**同一频段可设多组**，如 [[5,7],[15,19]]，取并集后排序去重），
            每组都与频段合法区间取交集（900 族 5~19、DCS1800/PCS1900 0~15）。
            **未设该频段范围时按 Pmax 测**（与信道范围未设置回退三点同思路，
            不漏测）。
    list → 旧版单串输入（"5" / "5-19" / "5,7-10"）兼容保留，界面已不提供。

    返回升序 PCL 列表（GSM 才会调用）；交集为空返回 []，由调用方跳过该频段。
    """
    cfg = cfg or {}
    # 复选场景（新）：Pmax / Pmin / 自定义 可同时勾选，取各档 PCL 的并集。
    # 旧配置只有 gsm_pcl_mode 单值时按原语义走，老断点/老脚本不失效。
    if cfg.get("power_scenarios"):
        modes = normalize_power_scenarios(cfg["power_scenarios"])
        has_custom = "custom" in modes
        groups = (cfg.get("gsm_pcl_ranges") or {}).get(band)
        picked = set()
        if "high" in modes:
            picked.add(rat_drivers.gsm_maxpower_pcl(band))
        if "low" in modes:
            picked.add(rat_drivers.gsm_minpower_pcl(band))
        if has_custom:
            if not groups:
                # 未设置范围的频段按 Pmax 测（与信道范围未设置回退三点同思路）
                picked.add(rat_drivers.gsm_maxpower_pcl(band))
            else:
                a_lo, a_hi = rat_drivers.gsm_pcl_allowed(band)
                for lo, hi in _pcl_range_groups(groups):
                    try:
                        lo, hi = int(lo), int(hi)
                    except (TypeError, ValueError):
                        continue
                    if lo > hi:
                        lo, hi = hi, lo
                    picked.update(range(max(lo, a_lo), min(hi, a_hi) + 1))
        # 只勾自定义且该频段范围全越界 → []，由调用方跳过（不静默回退 Pmax）
        return sorted(picked)

    mode = str(cfg.get("gsm_pcl_mode", "max") or "max").strip().lower()
    if mode == "min":
        return [rat_drivers.gsm_minpower_pcl(band)]
    if mode == "range":
        groups = (cfg.get("gsm_pcl_ranges") or {}).get(band)
        if not groups:
            return [rat_drivers.gsm_maxpower_pcl(band)]
        # 同一频段可设多组（如 5-7 与 15-19），全部并起来去重排序
        segs = []
        for lo, hi in _pcl_range_groups(groups):
            try:
                lo, hi = int(lo), int(hi)
            except (TypeError, ValueError):
                continue
            if lo > hi:
                lo, hi = hi, lo
            segs.append((lo, hi))
        if not segs:
            return [rat_drivers.gsm_maxpower_pcl(band)]
        a_lo, a_hi = rat_drivers.gsm_pcl_allowed(band)
        picked = set()
        for lo, hi in segs:
            picked.update(range(max(lo, a_lo), min(hi, a_hi) + 1))
        # 全部越界 → 返回 []，由调用方跳过该频段（不静默回退 Pmax）
        return sorted(picked)
    if mode == "list":
        return rat_drivers.gsm_parse_pcl_list(band, cfg.get("gsm_pcl_list"))
    return [rat_drivers.gsm_maxpower_pcl(band)]


def _pcl_span(pcls):
    """PCL 列表 → 简短显示，连续段压缩：PCL5 / PCL5-19 / PCL5-7,15-19。

    一个频段可能设了多组互不相连的 PCL（5-7 与 15-19），这时不能写成
    "PCL5-19(9点)" 那种跨度显示——看着像测了 5~19 全部，实际只测 9 档。
    """
    pcls = sorted({int(p) for p in (pcls or [])})
    if not pcls:
        return "—"
    segs = [[pcls[0], pcls[0]]]
    for p in pcls[1:]:
        if p == segs[-1][1] + 1:
            segs[-1][1] = p
        else:
            segs.append([p, p])
    parts = ["PCL%d" % lo if lo == hi else "PCL%d-%d" % (lo, hi)
             for lo, hi in segs]
    if len(parts) <= 3:
        return ",".join(parts)
    return "%s 等%d段(%d点)" % (parts[0], len(parts), len(pcls))


def _pcl_range_groups(val):
    """把「自定义 PCL 范围」的各种写法拆成 [(首, 末), ...]（未校验、未排序）。

    一个频段允许设多组（先加 5-7、再加 15-19），所以这里既要能吃单组老格式，
    也要能吃多组新格式：
      [5, 19]                单组
      [[5, 7], [15, 19]]     多组
      "5-19" / "5-7,15-19"   字符串（逗号/分号/顿号/空格分隔）
      "9" / [9, 9]           只测某一档
    """
    out = []
    if isinstance(val, (list, tuple)):
        if val and all(isinstance(x, (list, tuple)) for x in val):
            for it in val:
                if len(it) >= 2:
                    out.append((it[0], it[1]))
                elif len(it) == 1:
                    out.append((it[0], it[0]))
        elif len(val) >= 2:
            out.append((val[0], val[1]))
        elif len(val) == 1:
            out.append((val[0], val[0]))
    elif isinstance(val, str):
        for part in re.split(r"[,;、\s]+", val.strip()):
            if not part:
                continue
            nums = re.findall(r"\d+", part)
            if len(nums) >= 2:
                out.append((nums[0], nums[1]))
            elif len(nums) == 1:
                out.append((nums[0], nums[0]))
    elif isinstance(val, int):
        out.append((val, val))
    return out


# 本轮 GSM 的 PCL 展示上下文。列后缀不用绝对 PCL 号，而用「语义档」：
#   max  = 该频段配置里功率最高的档（PCL 号最小）
#   min  = 该频段配置里功率最低的档（PCL 号最大）
#   c1.. = 中间自定义档（按 PCL 升序排，跨频段按序号对齐）
# 这样 900 族的 PCL5/12 与 DCS/PCS 的 PCL0/7 都落在 @PCLmax / @PCLmin
# 两列，不再因为绝对号不同而出现 4 列、互相错列。
_GSM_PCL_TAGS = []
_GSM_PCL_TAG_MAP = {}


def gsm_pcls_for_cfg(cfg, bands=None):
    """本轮 GSM 所有选中频段会测的 PCL 全集（升序去重，绝对 PCL 号）。

    用于日志/摘要；展示层的列后缀请用 gsm_pcl_tags_for_cfg()。
    """
    cfg = cfg or {}
    picked = set()
    for b in (bands if bands is not None else (cfg.get("bands") or [])):
        try:
            for p in (gsm_pcl_list_for(b, cfg) or []):
                picked.add(int(p))
        except (TypeError, ValueError):
            continue
    return sorted(picked)


def gsm_pcl_source_for_band(band, cfg):
    """某频段每个待测 PCL 的来源场景：{pcl: 'high'|'low'|'custom'}。

    与 gsm_pcl_list_for() 同源同优先级，只是保留「这个 PCL 是 Pmax / Pmin /
    自定义里的哪一档」。标签语义档必须按来源打，不能按 PCL 数值位置猜：
    勾自定义时那个 PCL 可能恰好是该频段最小 PCL，按位置会被错标成 min。
    老配置（无 power_scenarios）返回 {}，由调用方走位置兜底。
    """
    cfg = cfg or {}
    if not cfg.get("power_scenarios"):
        return {}
    modes = normalize_power_scenarios(cfg["power_scenarios"])
    src = {}
    if "high" in modes:
        try:
            src[int(rat_drivers.gsm_maxpower_pcl(band))] = "high"
        except (TypeError, ValueError):
            pass
    if "low" in modes:
        try:
            src[int(rat_drivers.gsm_minpower_pcl(band))] = "low"
        except (TypeError, ValueError):
            pass
    if "custom" in modes:
        groups = (cfg.get("gsm_pcl_ranges") or {}).get(band)
        if not groups:
            # 与 gsm_pcl_list_for 一致：未设范围的频段按 Pmax 测
            try:
                p = int(rat_drivers.gsm_maxpower_pcl(band))
                src.setdefault(p, "custom")
            except (TypeError, ValueError):
                pass
        else:
            try:
                a_lo, a_hi = rat_drivers.gsm_pcl_allowed(band)
            except Exception:
                a_lo, a_hi = 0, 999
            for lo, hi in _pcl_range_groups(groups):
                try:
                    lo, hi = int(lo), int(hi)
                except (TypeError, ValueError):
                    continue
                if lo > hi:
                    lo, hi = hi, lo
                for p in range(max(lo, a_lo), min(hi, a_hi) + 1):
                    # high/low 与自定义重叠时，归到 high/low（显式场景优先）
                    src.setdefault(p, "custom")
    return src


def gsm_pcl_tags_for_cfg(cfg, bands=None):
    """返回 (列后缀列表, {频段: {绝对PCL: 语义档}})。

    语义档按「场景来源」打（2026-12-09 修正）：
      high = Pmax → max；low = Pmin → min；custom = 自定义 → c1..cN。
    不再按 PCL 数值位置猜首/末档——勾自定义时那档可能恰是该频段最小 PCL，
    按位置会被错标成 PCLmin（用户 2026-12-09 反馈）。cN 在所有频段间按
    档位序号对齐（900 族自定义 PCL12 与 DCS 自定义 PCL7 都落 @PCLc1）。
    老配置（无 power_scenarios）保留按位置兜底：首=max、末=min、中间=cN。
    """
    cfg = cfg or {}
    tag_map = {}
    used = set()
    new_scenarios = bool(cfg.get("power_scenarios"))
    for b in (bands if bands is not None else (cfg.get("bands") or [])):
        try:
            pcls = sorted({int(p) for p in (gsm_pcl_list_for(b, cfg) or [])})
        except (TypeError, ValueError):
            pcls = []
        m = {}
        src = gsm_pcl_source_for_band(b, cfg) if new_scenarios else {}
        if src:
            # 按来源打标签：high→max / low→min / custom→cN（PCL 升序）
            custom_sorted = [p for p in pcls if src.get(p) == "custom"]
            for p in pcls:
                kind = src.get(p)
                if kind == "high":
                    tag = "max"
                elif kind == "low":
                    tag = "min"
                elif kind == "custom":
                    tag = "c%d" % (custom_sorted.index(p) + 1)
                else:
                    # 理论上不会发生；按位置兜底避免丢档
                    tag = "max" if p == pcls[0] else "min"
                m[p] = tag
                used.add(tag)
        else:
            # 老配置/无来源信息：按位置兜底
            for i, p in enumerate(pcls):
                if len(pcls) == 1:
                    old_min = (str(cfg.get("gsm_pcl_mode", "max") or "max").lower()
                               == "min")
                    tag = "min" if old_min else "max"
                elif i == 0:
                    tag = "max"
                elif i == len(pcls) - 1:
                    tag = "min"
                else:
                    tag = "c%d" % i
                m[p] = tag
                used.add(tag)
        tag_map[b] = m
    order = [t for t in (["max", "min"] +
                         ["c%d" % i for i in range(1, len(used) + 1)])
             if t in used]
    return order, tag_map


def set_gsm_pcl_context(pcls, cfg=None):
    """刷新模块级 PCL 展示上下文（开测/导出/自检调用）。

    传 (tags, map) 可直接设语义档；传数字 PCL 列表时按 cfg（若有）推导。
    """
    global _GSM_PCL_TAGS, _GSM_PCL_TAG_MAP
    if isinstance(pcls, tuple) and len(pcls) == 2 and isinstance(pcls[1], dict):
        _GSM_PCL_TAGS, _GSM_PCL_TAG_MAP = pcls[0], pcls[1]
    else:
        tags, mapping = gsm_pcl_tags_for_cfg(cfg or {},
                                             bands=(list((cfg or {}).get("bands") or [])
                                                    if cfg else None))
        if cfg and any(str(x).isdigit() for x in (pcls or [])):
            # cfg 存在但调用方传了绝对 PCL：按 map 里的映射挑实际用到的档
            pool = set()
            for m in mapping.values():
                for p, t in m.items():
                    if p in {int(x) for x in pcls}:
                        pool.add(t)
            tags = [t for t in tags if t in pool]
        else:
            # 自检/老调用只给数字且无 cfg：退化为按号排序的语义档（字符串化）
            tags = [str(x) for x in (pcls or [])]
        _GSM_PCL_TAGS, _GSM_PCL_TAG_MAP = tags, mapping
    return list(_GSM_PCL_TAGS)


def gsm_pcls_resolve(pcls=None, cfg=None):
    """显式语义档列表优先，其次从 cfg 算，最后回退到模块级上下文。

    老调用传数字 PCL（如 [5,19]）时，优先按已登记的 band→PCL→档 映射换成
    语义档；没有登记则按位置兜底（第 1 档=max、最后=min、中间=cN）。
    """
    if pcls is None and cfg is not None:
        return gsm_pcl_tags_for_cfg(cfg)[0]
    if pcls is None:
        return list(_GSM_PCL_TAGS)
    vals = [str(x) for x in (pcls or [])]
    if vals and all(v.isdigit() for v in vals):
        mapped = []
        for v in vals:
            n = int(v)
            t = next((m[n] for m in _GSM_PCL_TAG_MAP.values() if n in m), None)
            mapped.append(t or v)
        if any(str(x).isdigit() for x in mapped):
            n = len(mapped)
            mapped = ["max" if i == 0 else "min" if i == n - 1 else "c%d" % i
                      for i in range(n)] if n > 1 else ["max"]
        vals = mapped
    return vals


def gsm_pcl_tag_for(band, pcl, cfg=None):
    """绝对 PCL → 语义档（max/min/cN）；未登记时退回数字字符串。"""
    if pcl is None:
        return None
    raw = str(band or "").strip()
    key = rat_drivers.gsm_band_key_by_label(raw)
    m = _GSM_PCL_TAG_MAP.get(raw) or _GSM_PCL_TAG_MAP.get(key)
    if m is None and cfg:
        mp = gsm_pcl_tags_for_cfg(cfg)[1]
        m = mp.get(raw) or mp.get(key)
    if m and int(pcl) in m:
        return m[int(pcl)]
    return str(int(pcl))


def gsm_pcl_tag_from_combo(combo_label, cfg=None):
    """组合名 → 语义档（从频段段 + PCL 段解析）。"""
    parts = [p.strip() for p in str(combo_label or "").split("/")]
    band = parts[0] if parts else ""
    return gsm_pcl_tag_for(band, gsm_pcl_from_combo(combo_label), cfg)


def gsm_pcl_from_combo(combo_label):
    """从组合显示名里取 PCL 号；没有就返回 None。"""
    for p in str(combo_label or "").split("/")[3:]:
        m = re.match(r"^\s*PCL\s*(\d+)\s*$", p)
        if m:
            return int(m.group(1))
    return None


def gsm_channel_key(combo_label):
    """组合 → (频段, 带宽, 信道) 展示行 key（去掉 PCL，供同信道合并）。"""
    parts = [p.strip() for p in str(combo_label or "").split("/")]
    band = parts[0] if parts else ""
    bw = parts[1] if len(parts) > 1 else ""
    chan = parts[2] if len(parts) > 2 else ""
    m = re.search(r"CH\s*(\d+)", chan)
    if m:
        chan = "CH" + m.group(1)
    return (band, bw, chan)


def gsm_channel_label(combo_label):
    """逐 PCL 组合 → 不带 PCL 的展示组合名（频段 / 带宽 / 位置(CH)）。"""
    parts = [p.strip() for p in str(combo_label or "").split("/")]
    return " / ".join([p for p in parts[:3] if p])


def gsm_merge_wide(base, add):
    """把逐 PCL 的 wide 行并入同信道展示行：空/'—' 不覆盖已有值。

    '—' 表示该 PCL 对这个频段不适用（如 DCS 没有 PCL5），不是"没测到"，
    所以既不能覆盖别的 PCL 的值，也不该被标成红色/橙色。
    """
    out = list(base or [])
    for i, v in enumerate(add or []):
        if i >= len(out):
            break
        s = str(v).strip() if v is not None else ""
        cur = str(out[i]).strip() if out[i] is not None else ""
        if s and s != "—" and (not cur or cur == "—"):
            out[i] = v
    return out


def gsm_display_items(items, cfg=None, metrics=None, psu_enable=True,
                      power_modes=None, gsm_pcls=None, sens_power_mode="high"):
    """GSM 逐 PCL items → 「同一信道一行」的展示行（供 GUI/xlsx/txt/图表共用）。

    断点里的 wide 列可能是旧版（PCL 独立列）布局，所以这里不直接复用它，
    而是从 data 重新组装成当前表头，再按 (频段,带宽,信道) 合并多 PCL。
    原始 items 仍然保留给灵敏度探底明细与开关谱/调制谱章节，续测兼容不变。
    """
    pcls = gsm_pcls_resolve(gsm_pcls, cfg)
    cfg = cfg or {}
    groups = {}
    for it in items or []:
        label = it.get("combo") or ""
        key = gsm_channel_key(label)
        d = it.get("data") or {}
        wide = make_wide_row(label, d, metrics=metrics,
                             psu_enable=psu_enable, power_modes=power_modes,
                             gsm_pcls=pcls, sens_power_mode=sens_power_mode)
        g = groups.get(key)
        if g is None:
            groups[key] = {"combo": gsm_channel_label(label),
                           "wide": list(wide), "data": d, "items": [it]}
        else:
            g["wide"] = gsm_merge_wide(g["wide"], wide)
            g["items"].append(it)
    return list(groups.values())


def normalize_gsm_pcl_ranges(raw):
    """把配置里的 GSM 自定义 PCL 范围归一成 {频段: [[首,末], ...]}。

    一个频段可以设多组（想测哪几档就加哪几段，如 GSM850 先加 5-7 再加 15-19），
    组内按升序、组间按首值排序；重叠或相邻的段合并（5-7 与 8-9 等价于 5-9，
    顺带把重复添加的同一段吃掉）。接受 {band: [5,19]}、{band: [[5,7],[15,19]]}、
    {band: "5-19"}、{band: "5-7,15-19"}；非法/残缺项直接丢弃（坏配置不该挡住
    开测）。PCL 先按 0~19 粗筛，具体到每个频段由 gsm_pcl_list_for() 再做交集
    （900 族 5~19、DCS1800/PCS1900 0~15）。
    """
    out = {}
    if not isinstance(raw, dict):
        return out
    for b, v in raw.items():
        segs = []
        for lo, hi in _pcl_range_groups(v):
            try:
                lo, hi = int(lo), int(hi)
            except (TypeError, ValueError):
                continue
            if lo > hi:
                lo, hi = hi, lo
            if not (0 <= lo <= 19 and 0 <= hi <= 19):
                continue
            segs.append([lo, hi])
        if not segs:
            continue
        segs.sort()
        merged = [segs[0]]
        for lo, hi in segs[1:]:
            if lo <= merged[-1][1] + 1:
                merged[-1][1] = max(merged[-1][1], hi)
            else:
                merged.append([lo, hi])
        out[str(b)] = merged
    return out


def band_points_count(band, bw, full_scan=False, channel_ranges=None, cfg=None):
    """某 (频段,带宽) 的测试点数：自定义范围 > 全信道 > 默认 3 点。

    界面上的「N 测试点」必须和 build_combos 实际枚举出来的组合数一致，
    否则用户没法据此预估耗时。GSM 额外乘以该频段要测的 PCL 数
    （每个 PCL 是一行结果）。
    """
    try:
        rng = ((channel_ranges or {}).get(band) or {}).get(bw)
        if rng:
            n = len(range_channels(band, bw, rng[0], rng[1]))
        elif full_scan:
            n = len(all_band_channels(band, bw))
        else:
            n = len(band_channels(band, bw))
        if is_gsm_rat():
            # 任意PCL 在该频段没有合法取值时该频段会被跳过 → 点数也是 0
            n *= len(gsm_pcl_list_for(band, cfg))
        return n
    except Exception:
        return 0


def build_combos(bands, band_bws, full_scan=False, channel_ranges=None, cfg=None):
    """测试项 = 每个已选频段 × 该频段自己勾选的带宽 × 信道集 ×（GSM）PCL。

    信道集优先级：自定义范围（channel_ranges[band][bw] = [首,末]）> 全信道
    > 默认低/中/高三点。自定义范围与全信道由界面保证互斥，这里以范围优先。
    返回 (combos, skipped)，LTE/WCDMA 元素为 (band, bw, 位置, DL 信道号)；
    GSM 元素多一个 PCL 位：(band, bw, 位置, ARFCN, PCL)。
    """
    combos, skipped = [], []
    for b in (bands or []):
        for w in (band_bws.get(b) or []):
            rng = ((channel_ranges or {}).get(b) or {}).get(w)
            if rng:
                chans = range_channels(b, w, rng[0], rng[1])
            elif full_scan:
                chans = all_band_channels(b, w)
            else:
                chans = band_channels(b, w)
            if not chans:
                skipped.append(combo_display(b, w))
                continue
            pcls = gsm_pcl_list_for(b, cfg) if is_gsm_rat() else [None]
            if not pcls:
                # GSM 任意PCL：该频段在输入里没有合法 PCL → 跳过（不静默改档）
                skipped.append(combo_display(b, w))
                continue
            for pcl in pcls:
                for pos, earfcn in chans:
                    if pcl is None:
                        combos.append((b, w, pos, earfcn))
                    else:
                        combos.append((b, w, pos, earfcn, pcl))
    return combos, skipped


def split_combo(combo):
    """把组合元组统一成 (band, bw, pos, earfcn, pcl)。

    LTE/WCDMA 是 4 元组（无 PCL），GSM 是 5 元组（末位 PCL）。旧写法
    `(list(combo) + ["", "", "默认", -1, None])[:5]` 会让 4 元组拿到
    pcl=""（不是 None），随后 `pcl is not None` 把它当成 GSM PCL 组合，
    LTE 轮就会去调 RAT.pcl_command → NoneType / ValueError。
    这里显式按长度取，空串/None 统一成 None。
    """
    c = tuple(combo or ())
    band = c[0] if len(c) > 0 else ""
    bw = c[1] if len(c) > 1 else ""
    pos = c[2] if len(c) > 2 else "默认"
    try:
        earfcn = int(c[3]) if len(c) > 3 else -1
    except (TypeError, ValueError):
        earfcn = -1
    pcl = c[4] if len(c) > 4 else None
    if isinstance(pcl, str):
        _p = pcl.strip()
        pcl = None if _p == "" or _p.lower() in ("none", "null") else _p
    return band, bw, pos, earfcn, pcl


def band_bws_summary(bands, band_bws, sep="；", limit=None):
    """人可读的「频段: 各自带宽」明细，写进日志与报告。"""
    parts = []
    for b in (bands or []):
        ws = band_bws.get(b) or []
        if ws:
            parts.append("%s: %s" %
                         (band_label(b), ",".join(bw_label(w) for w in ws)))
    if limit and len(parts) > limit:
        parts = parts[:limit] + ["…"]
    return sep.join(parts) or "无"


def band_channels(band, bw=None):
    """返回某频段在指定带宽下的低/中/高 DL EARFCN: [(位置标签, earfcn), ...]。

    数据来自本目录 data\\LTE\\bands.json（3GPP R19 本地快照），已按带宽内缩 B/2，
    保证整条信道落在频段内。
    bw 为 None 时取该频段支持的第一个带宽（兼容旧调用）。
    该频段不支持该带宽时返回空列表（调用方应跳过此组合，不下发非法信道）。
    窄频段下低/中/高可能重合，此时去重，避免同一信道重复测量。
    """
    rec = channel_table().get(band)
    if not rec:
        return []
    if RAT is not None:
        return list(RAT.channels_for(rec, 3))
    if bw is None:
        supported = band_supported_bws(band)
        bw = supported[0] if supported else ""
    h = rec.get(bw)
    if not h:
        return []
    out, seen = [], set()
    for pos, earfcn in zip(CHANNEL_POSITIONS, h):
        if earfcn in seen:
            continue
        seen.add(earfcn)
        out.append((pos, earfcn))
    return out


def build_channel_cmd(cfg, earfcn, band="", bw=""):
    """构造下行信道配置命令。

    LTE 走原路径（手册 23.4.1 RFSettings:CHANnel:DL）；WCDMA 用 UARFCN
    （RFSettings:CARRier:CHANnel:DL，UL 自动配对）；GSM 用 ARFCN。
    """
    if RAT is not None:
        return RAT.channel_cmd(earfcn, band, bw)
    return "CONF:LTE:SIGN:RFS:CHAN:DL %d" % int(earfcn)


def dl_level_cmd(cfg, level):
    """下行电平设置命令（LTE=RS EPRE / WCDMA=CPICH / GSM=TCH:CSW）。

    2026-12-01 17:07 log：GSM 轮次里仍在发 `CONF:LTE:SIGN:DL:RSEPre:LEVel`，
    仪表回 -141 Invalid character data（GSM 树里没有这个节点），"切换保护"
    等于没做——灵敏度扫到 -109 dBm 后带着弱信号直接切信道，UE 必掉。
    """
    try:
        _lv = float(level)
    except (TypeError, ValueError):
        _lv = -85.0
    if RAT is None:
        return "CONF:LTE:SIGN:DL:RSEPre:LEVel %.1f" % _lv
    fn = getattr(RAT, "bler_commands", None)
    if callable(fn):
        try:
            return fn(cfg or {}, _lv)["set_level"]
        except Exception:
            pass
    return "CONF:%s:DL:RSEPre:LEVel %.1f" % (RAT.sig_root, _lv)

RF_CONNECTORS = ["RF1C", "RF2C", "RF3C", "RF4C", "RFAC", "RFBC"]  # 手册 p.1524
RX_CONNECTORS = ["RX1", "RX2"]

# 接收路径模式（灵敏度测试的三种天线口径）——以用户提供的 CMW500 路由表为准：
#   模式       Scenario   RF Output(Connector/Converter)  RF Input(Connector/Converter)
#   PRX        1cc 1+1    RF1COM / RFTX1                  RF1COM / RFRX1
#   DRX        1cc 1+1    RF2COM / RFTX1                  RF1COM / RFRX1
#   PRX+DRX    1cc n+m2   RF1COM/RFTX1 + RF2COM/RFTX3     RF1COM / RFRX1
# 新增 RF1+RF3 台面（主集不变，分集 RF3C；注意 DRX 用 RFTX2 而非主集的 RFTX1）：
#   PRX        1cc 1+1    RF1COM / RFTX1                  RF1COM / RFRX1
#   DRX        1cc 1+1    RF3COM / RFTX2                  RF1COM / RFRX1
#   PRX+DRX    1cc n+m2   RF1COM/RFTX1 + RF3COM/RFTX2     RF1COM / RFRX1
# 新增 RF3+RF2 台面（主集 RF3C/RFRX2，分集 RF2C；DRX 用 RFTX1 而非主集的 RFTX2）：
#   PRX        1cc 1+1    RF3COM / RFTX2                  RF3COM / RFRX2
#   DRX        1cc 1+1    RF2COM / RFTX1                  RF3COM / RFRX2
#   PRX+DRX    1cc n+m2   RF3COM/RFTX2 + RF2COM/RFTX1     RF3COM / RFRX2
# 新增 RF3+RF1 台面（主集 RF3C/RFRX2，分集 RF1C；DRX 用 RFTX1 而非主集的 RFTX2）：
#   PRX        1cc 1+1    RF3COM / RFTX2                  RF3COM / RFRX2
#   DRX        1cc 1+1    RF1COM / RFTX1                  RF3COM / RFRX2
#   PRX+DRX    1cc n+m2   RF3COM/RFTX2 + RF1COM/RFTX1     RF3COM / RFRX2
# 新增 RF1+RF4 台面（主集 RF1C/RFRX1，分集 RF4C；DRX 用 RFTX2 而非主集的 RFTX1）：
#   PRX        1cc 1+1    RF1COM / RFTX1                  RF1COM / RFRX1
#   DRX        1cc 1+1    RF4COM / RFTX2                  RF1COM / RFRX1
#   PRX+DRX    1cc n+m2   RF1COM/RFTX1 + RF4COM/RFTX2     RF1COM / RFRX1
# 手册依据: 23.5.4 Signal Routing p.1741~1743（SCEL/MIMO22）；
# MIMO22 下 FETC:EBLer:REL? 返回两流合并总体 Throughput（p.1773），扫描判据无需分叉。
RX_PATH_MODES = ("prx", "drx", "prx_drx")
RX_PATH_LABELS = {
    # 不再写死 RF1C/RF2C：换到 RF3COM/RF4COM 后旧文案会误导（日志里曾出现
    # 「主集 PRX（RF1C）」而实际走 RF3C）。端口统一由【RF口】组合与映射表体现。
    "prx": "主集 PRX",
    "drx": "分集 DRX",
    "prx_drx": "主集+分集 PRX+DRX（MIMO2x2）",
}
# 路由/校准的唯一真源：端口由模式决定，界面不再提供 RF口/RX 手动选择。
RX_PATH_ROUTES = {
    "prx": "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF1C,TX1",
    "drx": "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF2C,TX1",
    "prx_drx": "ROUT:LTE:SIGN:SCEN:MIMO22 RF1C,RX1,RF1C,TX1,RF2C,TX3",
}
RX_PATH_TX_PORTS = {"prx": ("RF1C",), "drx": ("RF2C",),
                    "prx_drx": ("RF1C", "RF2C")}
RX_PATH_RX_PORT = "RF1C"       # FDC RX 校准：三种模式上行连接器均为 RF1COM
RX_PATH_RX_CONVERTER = "RX1"   # 路由命令中的上行转换器 RFRX1 / cfg["rx"]
RX_PATH_DESC = {
    "prx": "下行 RF1COM/RFTX1；上行 RF1COM/RFRX1",
    "drx": "下行 RF2COM/RFTX1；上行 RF1COM/RFRX1",
    "prx_drx": "下行 RF1COM/RFTX1 + RF2COM/RFTX3；上行 RF1COM/RFRX1",
}
# 下拉显示串（放在 RX 指标区），内部仍以 prx/drx/prx_drx 存储
# 只显示模式名：端口由【RF口】下拉体现，避免长端口串把设置行撑超窗口
RX_PATH_UI = {
    "prx": "PRX 主集",
    "drx": "DRX 分集",
    "prx_drx": "PRX+DRX 双流",
}
RX_PATH_UI_TO_MODE = {v: k for k, v in RX_PATH_UI.items()}
# 动态显示串的固定前缀（端口改了以后仍能由下拉串反查模式）
RX_PATH_UI_PREFIX = {
    "prx": "PRX 主集", "drx": "DRX 分集", "prx_drx": "PRX+DRX 双流",
}

# ===== RF 口组合（换口只选一次，三种模式自动展开）=====
# CMW500 的 4 个 RF COM 口只需按「主集 / 分集」两行描述：
#   main = (上行连接器, 该口下行转换器, 该口上行转换器)
#   div  = (分集连接器, 第二流下行转换器)
#   drx_tx = 可选的 DRX 单流下行转换器；缺省用 main.tx（主集转换器打到分集口，
#            RF1+RF2 / RF3+RF4 如此），RF1+RF3（TX2）/ RF3+RF2（TX1）/
#            RF3+RF1（TX1）/ RF1+RF4（TX2）台面则用分集口自己的转换器，需显式覆盖。
# 展开规则（与真机路由表逐条对齐，见 selftest 断言）：
#   PRX      SCEL   上行 main.rx,  下行 main.tx @ main.conn
#   DRX      SCEL   上行 main.rx,  下行 drx_tx @ div.conn
#   PRX+DRX  MIMO22 上行 main.rx,  下行 main.tx@main.conn + div.tx@div.conn
# 换口时只需在下拉里换一组，或在 config.json 里改 rf_port_combo / rf_port_main /
# rf_port_div 三行，不再手改 6 处端口容易错。
# 插入顺序 = 界面下拉顺序：RF1 主集 2/3/4，再 RF3 主集 1/2/4（selftest 锁定）
RF_PORT_COMBOS = {
    "RF1+RF2": {"desc": "RF1COM 主集 + RF2COM 分集（RFTX1/RFTX3，RFRX1）",
                "main": ("RF1C", "TX1", "RX1"), "div": ("RF2C", "TX3")},
    "RF1+RF3": {"desc": "RF1COM 主集 + RF3COM 分集（RFTX1/RFTX2，RFRX1）",
                "main": ("RF1C", "TX1", "RX1"), "div": ("RF3C", "TX2"),
                "drx_tx": "TX2"},
    "RF1+RF4": {"desc": "RF1COM 主集 + RF4COM 分集（RFTX1/RFTX2，RFRX1）",
                "main": ("RF1C", "TX1", "RX1"), "div": ("RF4C", "TX2"),
                "drx_tx": "TX2"},
    "RF3+RF1": {"desc": "RF3COM 主集 + RF1COM 分集（RFTX2/RFTX1，RFRX2）",
                "main": ("RF3C", "TX2", "RX2"), "div": ("RF1C", "TX1"),
                "drx_tx": "TX1"},
    "RF3+RF2": {"desc": "RF3COM 主集 + RF2COM 分集（RFTX2/RFTX1，RFRX2）",
                "main": ("RF3C", "TX2", "RX2"), "div": ("RF2C", "TX1"),
                "drx_tx": "TX1"},
    "RF3+RF4": {"desc": "RF3COM 主集 + RF4COM 分集（RFTX2/RFTX4，RFRX2）",
                "main": ("RF3C", "TX2", "RX2"), "div": ("RF4C", "TX4")},
}
RF_PORT_COMBO_CUSTOM = "自定义"   # 端口与六套预设都不符时下拉显示这一项
RX_PATH_MODE_SHORT = {"prx": "PRX", "drx": "DRX", "prx_drx": "PRX+DRX"}


def rf_ports_from_combo(name):
    """「主集/分集」两行 → 三种模式的 rx_path_ports 结构；未知组合返回 None。"""
    c = RF_PORT_COMBOS.get(str(name or "").strip())
    if not c:
        return None
    mc, mt, mr = c["main"]
    dc, dt = c["div"]
    # RF1+RF3/RF1+RF4（TX2）、RF3+RF1/RF3+RF2（TX1）的 DRX 单流走分集口自己的
    # 转换器，其余预设缺省仍用主集转换器 mt；PRX+DRX 第二流始终用 div.tx。
    d1t = c.get("drx_tx", mt)
    return {
        "prx": {"scenario": "SCEL", "rx": [mc, mr], "tx": [[mc, mt]]},
        "drx": {"scenario": "SCEL", "rx": [mc, mr], "tx": [[dc, d1t]]},
        "prx_drx": {"scenario": "MIMO22", "rx": [mc, mr],
                    "tx": [[mc, mt], [dc, dt]]},
    }


def combo_of_ports(ports):
    """反查当前端口表属于哪套组合；自定义返回 None。"""
    cur = normalize_rx_path_ports(ports)
    for name in RF_PORT_COMBOS:
        if normalize_rx_path_ports(rf_ports_from_combo(name)) == cur:
            return name
    return None


def rf_path_rows(cfg=None):
    """当前生效配置的 RF 路径表（下拉提示 / 日志 / 弹窗共用同一数据源）。"""
    ports = rx_ports_cfg(cfg)
    rows = []
    for m in RX_PATH_MODES:
        p = ports[m]
        down = " + ".join("%sCOM/RF%s" % (c[:-1], v) for c, v in p["tx"])
        rc, rv = p["rx"]
        rows.append({
            "mode": RX_PATH_MODE_SHORT[m],
            "scenario": p["scenario"],
            "down": down,
            "up": "%sCOM/RF%s" % (rc[:-1], rv),
            "fdc_tx": ", ".join(c for c, _v in p["tx"]),
            "fdc_rx": rc,
            "route": rx_route_from_ports(m, ports),
        })
    return rows


def rf_path_table_text(cfg=None):
    """等宽表格文本（全 ASCII，Consolas 下逐列对齐），供下拉提示与日志使用。"""
    rows = rf_path_rows(cfg)
    head = ("MODE", "SCEN", "DOWNLINK (RF Out)", "UPLINK (RF In)")
    body = [(r["mode"], r["scenario"], r["down"], r["up"]) for r in rows]
    w = [max([len(head[i])] + [len(b[i]) for b in body]) for i in range(4)]
    fmt = "  ".join("%%-%ds" % x for x in w)
    return "\n".join([fmt % head] + [fmt % b for b in body])


def rf_path_tip(cfg=None):
    """下拉悬停提示：表格 + 组合来源 + FDC 校准口（随选择实时生成）。"""
    combo = combo_of_cfg(cfg)
    if combo:
        src = "组合 %s：%s" % (combo, RF_PORT_COMBOS[combo]["desc"])
    else:
        src = "自定义端口（config.json 的 rx_path_ports）"
    ports = rx_ports_cfg(cfg)
    tx_ports = []
    for m in RX_PATH_MODES:
        for c, _v in ports[m]["tx"]:
            if c not in tx_ports:
                tx_ports.append(c)
    return "%s\n\n%s\nFDC 校准口：TX=%s / RX=%s" % (
        src, rf_path_table_text(cfg), "/".join(tx_ports), ports["prx"]["rx"][0])

# ===== 结构化 RF 口配置（config.json 的 rx_path_ports）=====
# 每种模式列出场景、上行(连接器,转换器)、下行(连接器,转换器)列表；
# 程序据此生成 SCPI 路由命令、FDC 校准口、下拉显示串与悬停描述。
# 用户只需在“参数配置”里改端口名，运行时自动检测文件变化并刷新下拉。
RX_PATH_PORTS_DEFAULT = {
    "prx":     {"scenario": "SCEL",   "rx": ["RF1C", "RX1"],
                "tx": [["RF1C", "TX1"]]},
    "drx":     {"scenario": "SCEL",   "rx": ["RF1C", "RX1"],
                "tx": [["RF2C", "TX1"]]},
    "prx_drx": {"scenario": "MIMO22", "rx": ["RF1C", "RX1"],
                "tx": [["RF1C", "TX1"], ["RF2C", "TX3"]]},
}
_TX_CONVERTER_RE = re.compile(r"^TX[1-9]\d*$")


def _valid_connector(v):
    return str(v or "").strip().upper() in RF_CONNECTORS


def normalize_rx_path_ports(value):
    """校验/归一化 rx_path_ports；非法字段回退到该模式的默认值。

    返回 {mode: {"scenario": str, "rx": (conn, conv), "tx": ((conn, conv), ...)}}。
    scenario 由模式决定（prx/drx=SCEL, prx_drx=MIMO22），配置里的值仅作备注；
    TX 路数 prx/drx=1、prx_drx=2，转换器须为 TXn，连接器须在 RF 连接器表内。
    """
    raw = value if isinstance(value, dict) else {}
    out = {}
    for mode in RX_PATH_MODES:
        dflt = RX_PATH_PORTS_DEFAULT[mode]
        item = raw.get(mode)
        item = item if isinstance(item, dict) else {}
        scenario = "MIMO22" if mode == "prx_drx" else "SCEL"

        rx = item.get("rx")
        rx_pair = None
        if isinstance(rx, (list, tuple)) and len(rx) == 2:
            conn = str(rx[0] or "").strip().upper()
            conv = str(rx[1] or "").strip().upper()
            if conn in RF_CONNECTORS and conv in RX_CONNECTORS:
                rx_pair = (conn, conv)
        if rx_pair is None:
            rx_pair = tuple(dflt["rx"])

        want_n = 2 if mode == "prx_drx" else 1
        tx_list = item.get("tx")
        tx_pairs = []
        if isinstance(tx_list, (list, tuple)) and len(tx_list) == want_n:
            for pair in tx_list:
                if not isinstance(pair, (list, tuple)) or len(pair) != 2:
                    tx_pairs = []
                    break
                conn = str(pair[0] or "").strip().upper()
                conv = str(pair[1] or "").strip().upper()
                if conn not in RF_CONNECTORS or not _TX_CONVERTER_RE.match(conv):
                    tx_pairs = []
                    break
                tx_pairs.append((conn, conv))
        if len(tx_pairs) != want_n:
            tx_pairs = [tuple(p) for p in dflt["tx"]]

        out[mode] = {"scenario": scenario, "rx": rx_pair,
                     "tx": tuple(tx_pairs)}
    return out


def rx_ports_cfg(cfg=None):
    """取 cfg 中已归一化的端口表。

    优先级：rf_port_combo（组合预设）> rx_path_ports（手写端口表）> 默认表。
    组合存在时按「主集/分集」两行展开，保证三种模式的口径永远自洽。
    """
    src = cfg if isinstance(cfg, dict) else None
    if src:
        combo = rf_ports_from_combo(src.get("rf_port_combo"))
        if combo:
            return normalize_rx_path_ports(combo)
    raw = src.get("rx_path_ports") if src else None
    return normalize_rx_path_ports(raw)


def combo_of_cfg(cfg=None):
    """当前生效配置对应的 RF 口组合名；六套预设都不符时返回 None（自定义）。"""
    if isinstance(cfg, dict):
        name = str(cfg.get("rf_port_combo") or "").strip()
        if name in RF_PORT_COMBOS:
            return name
    return combo_of_ports(rx_ports_cfg(cfg))


def rx_route_from_ports(mode, ports):
    """由结构化端口生成完整路由命令（手册 23.5.4 p.1741~1743）。"""
    m = norm_rx_path(mode)
    p = ports[m]
    rx_conn, rx_conv = p["rx"]
    tail = ",".join("%s,%s" % (c, v) for c, v in p["tx"])
    return "ROUT:LTE:SIGN:SCEN:%s %s,%s,%s" % (
        p["scenario"], rx_conn, rx_conv, tail)


def rx_display_from_ports(mode, ports):
    """下拉显示串：只显示接收模式。

    端口不再塞进本下拉（原来「PRX+DRX 双流（RF3C+RF4C）」要 33 字符，会把
    终测仪那一行撑到超出窗口），改由右侧【RF口】下拉体现当前组合，完整映射表
    放在本下拉与【RF口】的悬停提示里。
    """
    return RX_PATH_UI_PREFIX[norm_rx_path(mode)]


def rx_desc_from_ports(mode, ports):
    """悬停描述：下行/上行的连接器与转换器，随配置变化。"""
    m = norm_rx_path(mode)
    p = ports[m]
    down = " + ".join("%sCOM/RF%s" % (c[:-1], v) for c, v in p["tx"])
    rc, rv = p["rx"]
    return "下行 %s；上行 %sCOM/RF%s" % (down, rc[:-1], rv)


def norm_rx_path(value):
    """归一化接收路径模式；未知值回退 prx（保证旧 config 向后兼容）。"""
    v = str(value or "prx").strip().lower()
    return v if v in RX_PATH_MODES else "prx"


def rx_path_from_ui(value):
    """界面下拉显示串 → 内部模式；兼容动态端口显示串与旧 config 值。"""
    v = str(value or "").strip()
    if v in RX_PATH_UI_TO_MODE:
        return RX_PATH_UI_TO_MODE[v]
    for mode, prefix in RX_PATH_UI_PREFIX.items():
        if v.startswith(prefix):
            return mode
    return norm_rx_path(v)


def _has_ports_cfg(cfg):
    """cfg 是否给了端口信息（组合预设或手写端口表任一即可）。"""
    if not isinstance(cfg, dict):
        return False
    return bool(rf_ports_from_combo(cfg.get("rf_port_combo"))
                or isinstance(cfg.get("rx_path_ports"), dict))


def rx_path_display(mode, cfg=None):
    """下拉显示串：优先从 cfg 的端口配置派生，缺省用静态默认串。"""
    ports = rx_ports_cfg(cfg)
    if _has_ports_cfg(cfg):
        return rx_display_from_ports(mode, ports)
    return RX_PATH_UI.get(norm_rx_path(mode), RX_PATH_UI["prx"])


def rx_path_label(mode):
    return RX_PATH_LABELS.get(norm_rx_path(mode), RX_PATH_LABELS["prx"])


def rx_path_desc(mode, cfg=None):
    """悬停/报告描述：优先从 cfg 的端口配置动态派生。"""
    if _has_ports_cfg(cfg):
        return rx_desc_from_ports(mode, rx_ports_cfg(cfg))
    return RX_PATH_DESC.get(norm_rx_path(mode), RX_PATH_DESC["prx"])


def rx_path_ports(mode, cfg=None):
    """由模式派生 cfg 中 rf(连接器)/rx(转换器) 字段，仅用于报告/日志展示。"""
    m = norm_rx_path(mode)
    if _has_ports_cfg(cfg):
        p = rx_ports_cfg(cfg)[m]
        return p["tx"][0][0], p["rx"][1]
    return RX_PATH_TX_PORTS[m][0], RX_PATH_RX_CONVERTER


def build_rx_route_commands(cfg):
    """按接收路径模式返回信号路由命令（手册 23.5.4 p.1741~1743）。

    映射严格按用户提供的路由表（PRX/DRX = 1cc 1+1，PRX+DRX = 1cc n+m2）：
      prx     -> SCEL RF1C,RX1,RF1C,TX1
      drx     -> SCEL RF1C,RX1,RF2C,TX1
      prx_drx -> MIMO22 RF1C,RX1,RF1C,TX1,RF2C,TX3
    PRX+DRX 第二路用 RFTX3（与 RFTX1 不同 TX 模块）；此前 RF2C,TX2 被真机拒绝。
    """
    mode = norm_rx_path(cfg.get("rx_path"))
    if _has_ports_cfg(cfg):
        return [rx_route_from_ports(mode, rx_ports_cfg(cfg))]
    return [RX_PATH_ROUTES[mode]]


def is_mimo_rx(cfg):
    return norm_rx_path(cfg.get("rx_path")) == "prx_drx"


def build_transmission_mode_commands(cfg):
    """传输模式：PRX+DRX(MIMO2x2) 灵敏度按 3GPP TS 36.521-1 第7章选 TM1。

    CMW500 手册 p.1685：MIMO2x2 场景默认 Mode 3 / DCI 2A（开环空间复用，用于
    吞吐量测试）；但接收机灵敏度 REFSENS 属第 7 章接收机测试，规定用 TM1
    （单端口 port 0，两路下行发相同数据、UE 主集+分集天线接收合并）——这才是
    PRX+DRX 口径。新版 Command Reference（CMW-KM5xx）命令：
        CONFigure:LTE:SIGN:CONNection:TRANsmission TM1
    必须在路由（激活场景）之后下发；TM1 不需要 KS520 选件。
    单路 PRX/DRX 保持仪表默认（本就是 TM1），不下发，避免影响已验证流程。
    """
    if is_mimo_rx(cfg):
        return ["CONF:LTE:SIGN:CONN:TRANsmission TM1"]
    return []


def dl_stream_suffix(cfg):
    """MIMO 模式下下行 RMC/UDCH/RBP 需要 <Stream> 后缀 1|2；单路返回空串。"""
    return ("1", "2") if is_mimo_rx(cfg) else ("", "")


def build_dl_rmc_commands(cfg, rb, mod):
    """下行 RMC + RBPosition 命令；MIMO 下双流各配一条（手册 p.1763/p.1765）。

    单路：CONF:LTE:SIGN:CONN:RMC:DL <rb>,<mod>,KEEP / RBP:DL LOW
    双流：...:RMC:DL1 ... / DL2 ... / RBP:DL1 LOW / RBP:DL2 LOW
    手册要求两流的 RB 数、调制、RB 位置一致，故同值下发。
    """
    p = "LTE:SIGN"
    s1, s2 = dl_stream_suffix(cfg)
    out = ["CONF:%s:CONN:RMC:DL%s %s,%s,KEEP" % (p, s1, rb, mod)]
    if s2:
        out.append("CONF:%s:CONN:RMC:DL%s %s,%s,KEEP" % (p, s2, rb, mod))
    out.append("CONF:%s:CONN:RMC:RBP:DL%s LOW" % (p, s1))
    if s2:
        out.append("CONF:%s:CONN:RMC:RBP:DL%s LOW" % (p, s2))
    return out


def build_dl_udch_command(cfg, rb):
    """下行 UDCH 命令；MIMO 下需给两个流各配一条（手册 p.1766）。"""
    p = "LTE:SIGN"
    s1, s2 = dl_stream_suffix(cfg)
    out = ["CONF:%s:CONN:UDCH:DL%s %d,0,QPSK,KEEP" % (p, s1, rb)]
    if s2:
        out.append("CONF:%s:CONN:UDCH:DL%s %d,0,QPSK,KEEP" % (p, s2, rb))
    return out


def build_eatt_output_commands(cfg, loss):
    """下行外部衰减命令：统一用无后缀 EATT:OUTP。

    手册 p.1744 的 OUTP1/OUTP2 双流后缀在真机 CMW500 固件 3.8.10 上被拒绝
    （-138 "Suffix not allowed"），该机型只有一条输出衰减路径，故所有模式
    （含 MIMO）均下发单条无后缀 OUTP，由硬件对两路同等生效。
    """
    p = "LTE:SIGN"
    return ["CONF:%s:RFS:EATT:OUTP %s" % (p, _fmt_db(loss))]


# 电源型号：两种程控语法完全不同，必须按型号分支，不能只改 ID 蒙混。
#   E36312A（E36300 系列）：SOUR:VOLT x,(@n) / OUTP ON,(@n)，N25V 正常模式输出 +25V。
#   E3631A（老三路）：APPL <ch>,<v>,MAX / OUTP ON（无 (@n)），N25V 是真正的 -25V。
# 通道名 P6V/P25V/N25V 两代相同，MEAS:CURR?/MEAS:VOLT? 用法也相同。
# E36300 / E3631A / 66300 三代的通道与命令完全不同，按型号分别定义。
PSU_MODELS = ("E36312A", "E3631A", "66300系列")
PSU_CHANNELS = ("P6V", "P25V", "N25V")       # E363x 通道（兼容旧引用）
PSU_CHANNELS_66300 = ("OUT1", "OUT2")        # 66300 系列：主输出 / 辅助输出
PSU_VOLT_RANGES = {
    "E36312A": {
        "P6V": (0.0, 6.18, "0 ~ 6.18 V"),
        "P25V": (0.0, 25.75, "0 ~ +25.75 V"),
        "N25V": (0.0, 25.75, "0 ~ +25.75 V"),
    },
    # 66300 系列（66319/66321/66309/66311/66111，见手册 6631-900xx）：
    # 主输出 OUT1 = 0~15V/3A，辅助 OUT2 = 0~12V/1.5A（仅双路 66319/66309 有）
    "66300系列": {
        "OUT1": (0.0, 15.0, "0 ~ 15 V / 3A（主输出）"),
        "OUT2": (0.0, 12.0, "0 ~ 12 V / 1.5A（辅助输出，仅 66319/66309 双路机）"),
    },
    # E3631A 手册 E3631-90002 Table 4-1（p.91）/ 规格表（p.137）：
    #   额定 0~6V/5A、0~+25V/1A、0~-25V/1A；
    #   编程上限 MAX = 6.18 / +25.75 / -25.75 V（额定值 +3% 余量）。
    # 上限按「编程范围」而非额定值，与 E36312A 口径一致（超额定 3% 仪器仍接受）。
    # N25V 填幅值，下发取负；CH3 是真正的负电压输出（手册示例 APPL N25V,-10.0,0.8）。
    "E3631A": {
        "P6V": (0.0, 6.18, "0 ~ 6 V（编程上限 6.18 V）"),
        "P25V": (0.0, 25.75, "0 ~ +25 V（编程上限 25.75 V）"),
        "N25V": (0.0, 25.75, "0 ~ -25 V（填幅值，下发取负；编程上限 25.75 V）"),
    },
}
PSU_VOLT_RANGE = PSU_VOLT_RANGES["E36312A"]   # 兼容旧引用


def psu_channels(model):
    """按电源型号返回可选通道列表；未知型号回落 E36312A 的三通道。"""
    return PSU_CHANNELS_66300 if str(model or "").strip() == "66300系列" else PSU_CHANNELS


def psu_volt_range(model, ch):
    """按电源型号/通道返回 (下限, 上限, 提示文本)；未知型号回落 E36312A。"""
    table = PSU_VOLT_RANGES.get(str(model or "").strip()) or PSU_VOLT_RANGES["E36312A"]
    return table.get(ch, (0.0, 0.0, "未知通道"))


# 接口能力：下拉选项只显示该设备/型号真正支持的接口。
# 老电源（E3631A、66300 系列）没有 LAN，只允许 GPIB；E36312A LAN/GPIB 都可。
# 任何新仪器/型号都在这里加一行，界面下拉与启动校验会自动跟着走。
PSU_LINK_MODES = {
    "E36312A":   ("LAN", "GPIB"),
    "E3631A":    ("GPIB",),
    "66300系列": ("GPIB",),
}
# 仪表型号：下拉候选 + 每型号接口能力。后续支持其他仪器时，在这里加一行
# （型号名 + 接口能力），界面下拉与启动校验自动跟着走，不必改界面代码。
INSTRUMENT_MODELS = ("CMW500",)
INSTRUMENT_LINK_MODES = {
    "CMW500": ("LAN", "GPIB"),   # LAN 标配，GPIB 为选件 CMW-B612A/B612B
}
CMW_LINK_MODES = INSTRUMENT_LINK_MODES["CMW500"]   # 兼容旧引用


def link_modes_for(device, model=None):
    """返回设备/型号支持的接口列表；界面下拉与配置校验都调用它。

    device = "psu" 按电源型号取能力表；device = "cmw" 按仪表型号取能力表。
    未知型号保守地保留 LAN+GPIB（即 LINK_MODES），保证新型号登记前也能用。
    """
    _dev = str(device).strip().lower()
    if _dev == "psu":
        return PSU_LINK_MODES.get(str(model or "").strip(), LINK_MODES)
    if _dev == "cmw":
        return INSTRUMENT_LINK_MODES.get(str(model or "").strip(), CMW_LINK_MODES)
    return LINK_MODES


PSU_DEFAULT_SAMPLES = 3

# 运行数据目录：唯一一套，LTE/WCDMA/GSM 共用（单 LTE 工具已停止维护并归档）。
# 日志/报告按制式前缀区分（LTE_ / WCDMA_ / GSM_），不再按目录区分。
RESULT_DIR = os.path.join(APP_DIR, "result")
CONFIG_PATH = os.path.join(APP_DIR, "config.json")
LOG_DIR = os.path.join(APP_DIR, "logs")
# 断点续测：state\checkpoint.json 保存「最近一次未跑完的测量」，每测完一个
# 组合原子写一次；工具启动时若发现它且配置一致，就倒计时自动接着测。
STATE_DIR = os.path.join(APP_DIR, "state")
CHECKPOINT_PATH = os.path.join(STATE_DIR, "checkpoint.json")
CHECKPOINT_VERSION = 1

CONFIG_DEFAULTS = {
    # 制式：LTE 走原路径（默认，行为与 LTE 版完全一致）；WCDMA/GSM 由 rat_drivers
    # 提供 SCPI 命令与指标口径。切换制式后频段/带宽/信道清单与报告列同步变化。
    "rat": "LTE",
    # 仪表型号：下拉候选由 INSTRUMENT_MODELS 决定（目前 CMW500，后续可扩展新型号）；
    # 接口能力由 INSTRUMENT_LINK_MODES 按型号约束，界面下拉与校验自动同步。
    "instrument": "CMW500",
    "psu_model": "E36312A",  # 电源型号；可选 E36312A / E3631A / 66300系列
    # *_ip 只存 LAN 地址（IPv4/主机名，配合 *_port）；*_gpib_addr 只存 GPIB 主地址数字，
    # 板号放在 *_gpib_board（0 = 第 1 块 GPIB 卡）。两个槽互不覆盖：
    # 接口下拉在 LAN / GPIB 间切换时自动回填各自上次用过的地址，不用重新输入。
    # 旧的完整资源串（GPIB1::20::INSTR）仍可识别并自动拆成主地址 + 板号。
    "cmw_ip": "192.168.1.100", "cmw_port": "5025", "cmw_link": "LAN",
    "cmw_gpib_board": 0,
    "cmw_gpib_addr": "20",      # CMW500 出厂 GPIB 主地址，切到 GPIB 自动回填
    "rf": "RF1C", "rx": "RX1", "rx_path": "prx",
    # 默认 RF1+RF2（与下面的 rx_path_ports 等价）；换口只改这一行
    "rf_port_combo": "RF1+RF2",
    # 结构化 RF 口：参数配置里改端口名，程序自动生成路由/FDC/下拉显示
    "rx_path_ports": {m: {"scenario": p["scenario"],
                          "rx": list(p["rx"]),
                          "tx": [list(t) for t in p["tx"]]}
                      for m, p in RX_PATH_PORTS_DEFAULT.items()},
    "psu_enable": True, "psu_ip": "", "psu_port": "5025", "psu_link": "LAN",
    "psu_gpib_board": 0,
    "psu_gpib_addr": "5",       # E36312A / E3631A 出厂 GPIB 主地址都是 5，切到 GPIB 自动回填
    # 电源采样策略（对测试速度影响 <1%，主要影响日志量与电源口往返次数）：
    #   tx_only = 有 TX 指标（maxpower/aclr/evm/freqerr）才逐组合采，纯 RX 只在开跑前采 1 次
    #   always  = 保持旧行为（每个组合都采 Pmax/Pmin 两档电流）
    #   off     = 运行期完全不采（仍保留开跑前那一次待机快照）
    "psu_read_mode": "tx_only",
    # 断点续测（state\checkpoint.json）：每测完一个组合就落一次断点，
    # 工具启动时若发现未完成断点且配置一致 → 弹窗让用户选
    # 「继续续测 / 从头重新测 / 稍后再说」，**不再倒计时自动开跑**。
    # auto_resume=0 则连弹窗都不给，只保留点【开始测量】时的手动询问；
    # auto_resume_max_hours 限制断点最长自动续测时长（0 = 不限制）。
    # auto_resume_delay 已于 2026-12-01 从配置里删除（倒计时自动续测早已取消，
    # 断点弹窗改为必须由用户点【继续续测】/【从头重新测】/【稍后再说】）。
    "auto_resume": True,
    "auto_resume_max_hours": "72",
    # 过程中同步保存：每测完一个组合就把已完成结果刷到
    # result\LTE_<stamp>_partial.txt（<10ms），xlsx 按 partial_every 个
    # 组合或 partial_interval 秒限频重建（整表重建，跑完自动删除这两个文件）。
    # 7096 行时整表重建约 4s，故默认 50 组合/10 分钟，累计开销约 0.3%。
    # partial_save=false 可整体关掉。
    "partial_save": True,
    "partial_every": "50",      # 每 N 个组合刷一次 xlsx（1 = 每组合都刷，很慢）
    "partial_interval": "600",  # 或距上次刷新满 N 秒（与 N 个组合先到为准）
    # 快照 txt 的刷新粒度：全量重写一次约 10ms，但 7096 组合累计要写 7GB 左右。
    # 默认每 5 个组合或每 120s 写一次（最长落后 5 个组合 ≈ 2 分钟），
    # 停止/暂停/崩溃时的 *_partial 由 _export_partial 直接落盘，不受此限制。
    "partial_txt_every": "5",
    "partial_txt_interval": "120",
    # 快照 xlsx 里是否生成「灵敏度图示」：开着才能在异常关闭后立刻看曲线；
    # 关掉可省 0.3~0.5s/次（12 张图重建），不影响第一次正式导出。
    "partial_charts": True,
    "psu_channel": "P6V", "psu_voltage": "3.800", "psu_readv": True,
    "freq": "1850", "enp": "23", "eatt": "0", "umar": "3",
    # 每个频段独立选择的带宽 {band: [bw, ...]}；bws 仅作兼容/汇总字段
    "bands": [], "bws": ["B100"], "band_bws": {},
    # ASRrun V2.0.7 对比：初始建网电平 -85dBm（比原 -80dBm 更接近 UE 实际运行电平，
    # 避免强信号下 UE 自动降功率的瞬态过程）。
    "rsrp": "-85", "pmax": "23", "dl_rb": "N50", "dl_mod": "QPSK",
    # FDC 频率响应校准表（ASRrun V2.0.7 对比参考）。按频率分段补偿线缆/连接器损耗，
    # 仪器自动根据当前测试频率从表中查表插值。格式：freq_MHz:loss_dB 逗号分隔，频率严格递增。
    # 粗粒度经验值（1 位小数）：≤1 GHz 0.3 dB、1.x~2.2 GHz 0.5 dB（含 B1）、
    # 2.3 GHz 以上 0.7 dB、3.5 GHz 1.0 dB、5 GHz 段 1.5 dB；
    # 请按实际线缆长度/材质在 config.json 里微调。
    # 设为空字符串或 false 可关闭 FDC。
    "freq_loss_segments": (
        "410:0.3, 1000:0.3, 1500:0.5, 2200:0.5, 2300:0.7, "
        "2700:0.7, 3500:1.0, 3800:1.0, 5150:1.5, 5925:1.5"),
    "freq_loss_enable": True,
    # 灵敏度口径：仪器设置/扫描的是 RS EPRE (dBm/15kHz)，报告换算为 Full Cell BW Pow (dBm)
    #   FullCellBW = RS_EPRE + 10log10(12*N_RB)，N_RB=6/15/25/50/75/100 (1.4/3/5/10/15/20MHz)
    # 扫描下限按 3GPP REFSENS 留余量：10MHz 参考灵敏度约 -97dBm(FullBW) => RS EPRE 约 -125，
    #   故默认 stop=-135；起点 -85 RS EPRE（避开强信号浪费扫描时间）。
    #   三级扫描：coarse 大步进 -> near 中步 -> step 精步(0.1dBm)，兼顾速度与精度。
    "sens_start": "-85", "sens_stop": "-135", "sens_step": "0.1", "sens_near": "1",
    "sens_coarse": "5",
    # 热点续扫独立参数：已有同(band,bw)上一信道实测值时用较小 margin + 较小 coarse 步长，
    # 快速逼近拐点后直接进入二分精扫，避免原 near=1dB 步进 6-8 点空扫强信号区。
    "sens_hotspot_coarse": "2",
    "sens_hotspot_margin": "3", "sens_hotspot_span": "3",
    # 理论种子起步 margin：独立参数，未显式配置时自动沿用 sens_hotspot_margin
    # （保持向后兼容——原 sens_hotspot_margin 同时服务两种起步场景）。
    # 种子值与实际灵敏度可能差 ±4dB，需较大 margin 保证覆盖但不浪费空扫。
    "sens_seed_margin": None,
    # 灵敏度判定：Throughput(%) ≥ sens_throughput(%) 为 PASS（默认 95%）。
    # 判定量取 FETC:LTE:SIGN:EBLer:REL? 的第 2 值 Total TPut(%)（idx 1），
    # 与 ASRrun 参考工具及 3GPP TS 36.521-1 的 RefSens 判据一致
    # （2026-11-25 实测核对：参考工具数据表 TPut 与响应 idx1 完全吻合；
    # 旧取 idx4 是另一个略偏乐观的量，已修正）。
    "sens_throughput": "95",
    # 注：sens_min_total / sens_min_total_low 已于 2026-12-01 删除——REL? idx1
    # 实为吞吐量而非 TotalBlocks 百分比，按百分比判"统计不足"的机制
    # 2026-11-25 已移除，统计有效性改由 BLER 值是否存在判定；两个键从此
    # 不再参与任何逻辑，留着只会让人误以为能调。
    # UE 掉线特征门限：TPut(%) 低于该值时才触发注册态确认。注意 TPut 低
    # 本身不等于掉线（极弱信号下 UE 仍在网也收不到 PDCCH，真机 145949.log 有
    # TPut=0~0.17% 但 PSW=ATT 的点），必须再查 PSW:STAT=ON 才判掉线并停止二分。
    "sens_drop_total": "10",
    # 重附着快速升级窗口（秒）：ACT CONN 后若该时间内未进 ATT/CEST 即判定硬掉线，
    # 直接重建小区，不再死等 timeout×2。真机 144321.log：成功重附着 1 秒内 CEST，
    # 失败则 20 秒全程 ON——5 秒足够区分，可为组合 3 省约 40 秒。
    "attach_quick_timeout": "5",
    # 频段/带宽快速切换窗口（秒）：强信号下直接改 BAND/带宽/信道 + 幂等 CELL ON
    # 后，该时间内 UE 保持/恢复 ATT/CEST 即跳过完整小区重建（参考 ASRrun 工具），
    # 省约 8~10s/次；超时回退 retune_cell 重建小区，最坏情况=旧行为。
    # 快切等待窗口：真机 2026-11-24 实测 1.4M→10M 约 3.6s 恢复注册，
    # 但 10M→1.4M 方向仪表忙期更长（首次查询 ~5.8s 超时，ATT ~6.5s 才出现），
    # 5s 窗口会错过并白白回退完整重建；8s 两个方向都能命中。
    "fast_retune_timeout": "12",  # B20 10→15MHz 回网实测恰 8s（185108.log），8s 无余量易超时→AT 冷启动→TX Overdriven；12s 留余量
    # 热切后 UE 掉线且无 AT 口时的被动等待（参考工具 log 实测 UE 自主重附着
    # ~26s，30s 覆盖抖动）；有 AT 口时不等，立即分流 AT 恢复
    "fast_retune_passive_wait": "30",
    # 首窗口未确认后的忙期宽限（2026-11-25 新增）：→10MHz 实测仪表查询黑洞
    # ~10-12s 超过首窗口 8s，超时/空响应不能证明 UE 掉线；宽限期内拿到合法
    # ATT/CEST 视为 UE 自恢复成功，合法 ON/OFF/DISC 才判掉线交 AT（避免
    # CFUN=0 打断 UE 正在进行的自主重附着）
    "fast_retune_busy_wait": "25",
    # ASRrun V2.0.7 对比参考：600 子帧 ≈ 6 秒/点，比 1000 子帧省 40% 时间，
    # 拐点处 BLER 从 0→10% 跃迁远大于 600/1000 子帧统计误差。
    "bler_subframes": "600", "bler_timeout": "10",
    # 灵敏度扫描的 BLER 状态轮询间隔（秒）：STAT? 查询很轻，0.3s 会让每个测量点
    # 平均多等 0.15s（15 点/组合 ≈ 1.5s）。真机若出现查询拥塞可调回 0.3。
    "sens_poll": "0.15",
    # TPC 换挡后 UE 升/降功率需要稳定。历史：2s 时偶发 Rel=3 Overdriven 无效测量，
    # 曾加到 4s；现取 2.5s（真机实测 2.5s 已稳定），无效测量仍由 3 次重试兜底。
    # 每组合两个功率档，2.5s 比 4s 省 3s（约 11% 总时长）。
    "tpc_settle": "2.5",
    # Rel=3 输入过驱时用于诊断的闭环目标功率（dBm）。只在"确有信号但满功率
    # 打饱和"的极少数情况用到，读数仅写日志、不参与上报。
    "ovd_clt_power": "-10",
    # TX/RX 两段式（仅 LTE 生效，默认 1）：
    #   1 = 先跑完所有组合的 TX 指标，再跑完所有组合的灵敏度。RX 段（灵敏度）
    #       会把仪表与 UE 一起拖进 RX 口径（OCNG ON / 下行扫到 -128dBm / 功控
    #       在 MINPower / 上行 RMC 被换成 N20@LOW），回切 TX 时 RMC:UL/RBP:UL
    #       在连接态常被仪表静默忽略，实测连测 6 次全 Reliability=3 Overdriven
    #       （2026-12-04 101252.log 组合 7/12 B20/15MHz）。两段式下 TX 段全程
    #       不碰灵敏度，RX 段全程不碰 TX，等价于实机已验证有效的"只测 TX /
    #       只测灵敏度"两轮跑法（094204/100253/095707/100642.log 全过）。
    #   0 = 退回旧行为（同一组合内先 TX 后灵敏度，全程单遍）。
    "phase_split": "1",
    # 切信道重同步/测量重试（手册 p.1681：切信道使连接进入 Signaling in Progress，
    # UE 需重新同步才可能被调度上行发射）。仅走配置默认值，不在界面显示。
    "chan_settle": "1.5", "mev_retry": "2", "mev_retry_gap": "1.0",
    # 切频段/带宽重附着后加 2s 上行稳定等待：真机 134654.log 组合 7
    # 切到 5MHz 后 UE 刚 ATT 就被 MAXPower + MEV，上行未启动导致全 INV、
    # Reliability=3 Overdriven 中止。等待后复查注册再交 TX 测量。
    "attach_settle": "2",
    # 初始化完成提示框自动关闭时间（毫秒）：无需人工点击确认，避免阻塞后续操作
    "init_popup_ms": "3000",
    # 开测前等待 UE 注册的最长秒数（PSW:STAT? 到 ATT/CEST）。
    # 初始化只负责「把小区建起来」（ON,ADJ），UE 注册由 DUT 自己完成：板子冷启动
    # 慢时几十秒才注册上是常态，旧流程把它当初始化失败、逼用户重初始化，反而
    # 重建小区让板子重新搜网。现在注册失败不再影响初始化，只在开测前等这么久。
    "ue_reg_wait": "180",
    # AT 控制串口（USB 口接 DUT 模组 AT 口）：空/"auto" = 启动时自动识别（AT 握手探测）
    "at_port": "",
    # AT 指令输入框内容：关闭工具时保存，下次启动恢复（多条用 ; 分隔依次执行）
    "at_cmd": "",
    # TDD 小区帧结构（3GPP TS 36.211）：ULDL=上下行子帧配置 0~6，SSUB=特殊子帧 0~9
    # 仅 TDD 频段（OB33~OB53）生效；需 CMW-KS550 选件，启动时自动探测授权。
    "tdd_uldl": "1",
    "tdd_ssub": "7",
    # TDD 授权探测：默认关闭（0=按仪表支持处理，不剔除 TDD 组合）。
    # 参考工具 2026-11-25-13-04-19_1756.log 实证本仪表 CELL OFF 后
    # CONF:LTE:SIGN:DMOD TDD 无错误；探测本身会切换 duplex 有副作用，
    # 仅在用户显式设 1 时才执行（此时会先 *CLS 清错误队列避免误判）。
    "tdd_detect": "0",
    # 掉线自动恢复：AT CFUN=0→1 强制重注册（1=启用，0=禁用回退纯仪表侧恢复）
    "at_auto_recover": "1",
    # CFUN=1 后等待 UE 回网的最长秒数（超时回退重建小区；ASR cat.1 实测 5~20s）
    "at_recover_wait": "60",
    # 切到 TDD 频段前下发的模组 AT 序列（多条用 ; 分隔，留空=不下发）。
    # ASR cat.1：AT*BAND=5 表示让 UE 工作在 LTE 模式；不发时模组可能停留在
    # 上一次制式，TDD 小区 ON,ADJ 后一直 PSW=ON 注册不上（2026-11-30 17:18
    # B8→B34 实测，手动补发后才 ATT）。与 at_auto_recover 开关无关。
    "at_tdd_cmds": "AT*BAND=5",
    # 建小区前按制式锁定模组（1=启用；0=不下发）。三条指令分别对应三个制式：
    #   AT*BAND=5 → LTE，AT*BAND=1 → WCDMA，AT*BAND=0 → GSM
    # 模组停在上一次制式时会先按旧制式扫网，注册慢甚至注册不上；先锁制式
    # 再开小区能明显加快注册（与 at_auto_recover 开关无关，失败只记日志）。
    # 三条取值已于 2026-12-01 实机确认，无需再试别的值。
    "at_lock_enable": "1",
    "at_lock_lte": "AT*BAND=5",
    "at_lock_wcdma": "AT*BAND=1",
    "at_lock_gsm": "AT*BAND=0",
    # GSM 呼叫建立：dial=UE 侧 ATD112 主动拨号（默认）/ answer=ATA 接听 /
    # none=不拨号（仅当确认仪表侧 MT 呼叫可用时才选）。
    # 2026-12-01 参考工具 ASRrun V2.0.8 日志实证：**GSM 的连接只能由 UE 侧
    # ATD112 建立**（at*band=0 → atd112 → SYNC → CEST），参考工具全程只发
    # ACTion DISCONNECT 清状态，从不发 CONNECT。仪表侧 MT 呼叫需要 UE 自动
    # 接听，模组不应答时停在 CONN 并在 10~15s 后回落 ON（16:35 那轮实录）。
    "gsm_call_mode": "dial",
    "gsm_call_dial_cmd": "ATD112;",     # 拨号指令（单条下发，结尾分号自动补齐）
    "gsm_call_answer_cmd": "ATA",       # 接听指令（单条下发，备选路径）
    # GSM 信令场景 RF 连接点（ROUT:GSM:SIGN:SCEN:SCELl 的参数，参考工具实测值）。
    # 参考工具不设这条时 UE 一直 +CREG:0；换 RF 口走线时改这里。
    "gsm_rf_conn": "RF1C,RX1,RF1C,TX1",
    # GSM 灵敏度 BER 统计块数（CONF:GSM:SIGN:BER:CSW:SCO，参考工具 500）
    "gsm_ber_scope": "500",
    # GSM 业务信道下行电平（CONF:GSM:SIGN:RFS:LEV:TCH:CSW，dBm）。
    # 参考工具实测用 -80：TX 测量点定在这里，既留足链路余量又不会把 UE
    # 压到饱和。灵敏度扫描时由 sens 流程另行改电平，与本项无关。
    "gsm_level": "-80",
    "evm_lim": "17.5", "aclr_lim": "30", "freq_lim": "100", "sens_lim": "",
    # 测试场景（TX/RX 公用）：high=Pmax / low=Pmin / both=Pmax+Pmin（两档都测，双列结果）
    # 旧配置键 sens_power_mode 保留为兼容别名，load_config / _read_cfg 会双向同步。
    "power_scenario": "high",
    "sens_power_mode": "high",
    # 复选测试场景：Pmax / Pmin / 自定义 可任意组合；勾选 Pmax+Pmin 即等于旧 both。
    # 旧的单值键 power_scenario / sens_power_mode 由它派生，兼容老配置与旧调用。
    "power_scenarios": ["high"],
    # LTE/WCDMA 自定义闭环功率目标(dBm)：{频段: {带宽: [[lo,hi], ...]}}，
    # 同一 (频段,带宽) 可多段；'*' 表示该频段所有带宽共用。GSM 用 gsm_pcl_ranges。
    "power_custom_ranges": {},
    "sens_low_power": "",  # Pmin 场景的 CLOop dBm（空 → UE 最小发射功率；填值 → CLOop 功率，范围 -50~23）
    # GSM 测试场景（与 LTE 的 Pmax/Pmin 语义对齐）：
    #   max = Pmax（900 族 PCL5/33dBm，DCS·PCS PCL0/30dBm）
    #   min = Pmin（900 族 PCL19/5dBm，DCS·PCS PCL15/0dBm）
    #   range = 自定义 PCL 范围（按频段单独设置，见 gsm_pcl_ranges）
    # 每个功率档在结果表占一组 @PCLmax/@PCLmin 指标列（同一信道一行）。
    "gsm_pcl_mode": "max",
    # GSM 跨频段优先走 CMW500 连接态 handover（全程不 CFUN / 不重新注册）：
    # 任意两 band 可切；1800↔1900 必须回到 850（优先）/900 中转，在该 band
    # 上改 Band Indicator 再切目标（在 900 上改 UE 会掉回 G085、上行全 INV）。
    # 失败自动回退整小区重建。
    # 现场确认这套流程正确；若某台仪表不兼容置 "0" 强制走重建。
    "gsm_band_handover": "1",
    "gsm_handover_wait": "12",
    # 1800↔1900 两段 handover 之间的稳定等待（秒，默认 2）。手动切换时
    # 「切到中转 band」→「改 indicator」→「切目标」每步之间都有数秒间隔，
    # 让 UE 在安全 band 上稳定并重读 SI6；自动流程若在同一秒连发，UE
    # 来不及消化 indicator 变化，1900 上行会全 INV。置 0 可关掉等待。
    "gsm_handover_indicator_settle": "2",
    # handover 时是否显式把 RFS 的 BCCH/TCH 设到目标频段（默认 1）。
    # 是否在 handover 前尝试把 BCCH 频段也切到目标 band（让仪表界面跟随）。
    # 官方定义 CONF:...:BAND:BCCH 只能在小区关闭时改，连接态下发可能被拒/
    # 掉线 → CEST 判据兜底回退重建；默认 0 = 只切 TCH（快、不重新注册，
    # 界面显示原 BCCH 频段属正常现象）。置 1 前会先写 BAND 再写 RFS 信道，
    # 避免越界下发。
    "gsm_handover_bcch": "0",
    # handover 建立的连接若上行仍无效，是否改走「重建 + 中转改 indicator」
    # 重试本组合（默认 1）。这是 1900 的兜底路径。
    "gsm_tx_invalid_rebuild": "1",
    # 自定义 PCL 范围：{频段: [[首PCL, 末PCL], ...]}，仅 mode=range 时生效。
    # 同一频段可设多组（如 GSM_850: [[5,7],[15,19]] 只测这两段，中间不测），
    # 重叠/相邻的组会自动合并；也接受单组老写法 {频段: [首,末]}。
    # 未设置范围的频段按 Pmax 测（与信道范围未设置回退三点同思路）。
    "gsm_pcl_ranges": {},
    # 旧版单串输入（"5" / "5-19" / "5,7-10"），仅为兼容老配置保留，界面已不用
    "gsm_pcl_list": "",
    # Pmin 档续扫时是否跳过 EBLer warmup（1=跳过，省约 0.7s/信道；0=每次都预同步）。
    # 只有「该功率档已在本频段测过信道」时才可能跳过，切档后首次测量始终 warmup。
    "sens_skip_warmup_low": "1",
    # 全信道扫描：勾选后每个 (频段,带宽) 枚举全部合法 DL EARFCN，所有指标逐点测
    "full_scan": False,
    # 自定义信道范围：与 full_scan 互斥；channel_ranges = {band: {bw: [首,末]}}
    "range_scan": False,
    "channel_ranges": {},
    "metrics": {k: True for k in METRIC_KEYS},
}


def normalize_cfg(data):
    """把任意 dict（config.json 内容 / 外部热重载数据）归一化成完整配置。

    与读盘解耦，便于自检直接喂小字典验证 RF 口组合、场景、指标等派生逻辑。
    """
    out = dict(CONFIG_DEFAULTS)
    out["metrics"] = dict(CONFIG_DEFAULTS["metrics"])
    if isinstance(data, dict):
        for k, v in data.items():
            out[k] = v
        m = dict(CONFIG_DEFAULTS["metrics"])
        m.update(data.get("metrics") or {})
        out["metrics"] = m
    # 废弃键清理（2026-12-01）：stats 曾出现在界面配置与报告「测试配置」页，
    # 但源码里从未参与任何 SCPI 命令（改了完全不起作用）。旧 config.json 里
    # 残留的键在此丢弃，保证后续保存/写报告不再带着它。
    out.pop("stats", None)
    # instrument 保留：仪表型号下拉，INSTRUMENT_MODELS 后续会扩展新型号；
    # 非法值统一回落默认（与 psu_model 的归一化口径一致）
    if str(out.get("instrument") or "").strip() not in INSTRUMENT_MODELS:
        out["instrument"] = CONFIG_DEFAULTS["instrument"]
    # 灵敏度块数门限：2026-11-25 已改为按 REL? 是否含 BLER 值判有效，
    # 这两个键不再参与判定，旧配置残留直接丢弃
    out.pop("sens_min_total", None)
    out.pop("sens_min_total_low", None)
    # 倒计时自动续测早已取消，此键不再被读取
    out.pop("auto_resume_delay", None)
    # 2026-12-03 迁移：fast_retune_timeout 旧默认 8s 正好卡在 B20 10→15MHz
    # 回网边缘（185108.log 实测恰 8s），无余量易超时→走 AT CFUN 冷启动→UE 功控
    # 未锁定即测 MAXPower→输入 Overdriven（Rel=3）→TX 全 INV。此键不在 UI 暴露，
    # config.json 里的 "8" 只能是旧默认残留，统一迁到 12s；用户手工改过的非 "8"
    # 值（含更大值）原样保留。
    if str(out.get("fast_retune_timeout") or "").strip() == "8":
        out["fast_retune_timeout"] = "12"
    # 接收路径模式：非法/缺失值归一化为 prx（旧配置文件无此键时保持原行为）
    out["rx_path"] = norm_rx_path(rx_path_from_ui(out.get("rx_path")))
    # RF 口组合：写了 rf_port_combo 就按「主集/分集」两行展开（覆盖 rx_path_ports）；
    # 留空则沿用 rx_path_ports 手写端口，兼容旧配置与自定义接法。
    _combo = str(out.get("rf_port_combo") or "").strip()
    if _combo in RF_PORT_COMBOS:
        out["rf_port_combo"] = _combo
        out["rx_path_ports"] = normalize_rx_path_ports(rf_ports_from_combo(_combo))
    else:
        out["rf_port_combo"] = ""
        # 结构化 RF 口：缺省用默认表；用户改过的端口逐项校验，非法字段回退默认
        out["rx_path_ports"] = normalize_rx_path_ports(out.get("rx_path_ports"))
    # RF口/RX 按配置派生（兼容旧 config 里残留的 rf/rx 值）
    out["rf"], out["rx"] = rx_path_ports(out["rx_path"], out)
    # 测试场景：复选 power_scenarios 为准；未配置时从旧单值键迁移
    # （GSM 旧 gsm_pcl_mode 优先，避免老配置 range 被 power_scenario=high 吞掉）
    if "power_scenarios" not in out:
        _old_gsm = str(out.get("gsm_pcl_mode", "") or "").strip().lower()
        _legacy = ("custom" if _old_gsm == "range" else
                   "low" if _old_gsm == "min" else
                   "high" if _old_gsm == "max" else "")
        out["power_scenarios"] = normalize_power_scenarios(
            _legacy or out.get("power_scenario") or out.get("sens_power_mode") or "high")
    else:
        out["power_scenarios"] = normalize_power_scenarios(out["power_scenarios"])
    out["power_custom_ranges"] = normalize_power_custom_ranges(
        out.get("power_custom_ranges"))
    out["power_scenario"] = out["sens_power_mode"] = scenario_shadow_mode(
        out["power_scenarios"])
    # 记住的 GPIB 主地址：缺失/非法时补默认值（20 / 5），旧版写在 *_ip 的也能迁过来
    for _pre in ("cmw", "psu"):
        out[_pre + "_gpib_addr"] = gpib_addr_mem(
            out, _pre, CONFIG_DEFAULTS.get(_pre + "_gpib_addr", ""))
    # 保证 metrics 覆盖全部指标键
    for k in METRIC_KEYS:
        out["metrics"].setdefault(k, True)
    return out


def apply_ui_rf_to_cfg(cfg, combo, ports):
    """把界面当前 RF 口组合写入 cfg（从 CONFIG_DEFAULTS 起步的 cfg 必须调用）。

    _read_cfg() 用 dict(CONFIG_DEFAULTS) 起手，默认 rf_port_combo=RF1+RF2。
    若只同步 rx_path_ports 而漏掉组合名，save_settings 会把界面所选组合
    （如 RF1+RF3）覆盖回默认值；由于组合优先级高于端口表，实际下发的路由
    又退回 RF1+RF2 —— 正是「界面显示 RF1+RF3、仪器仍走 RF1+RF2」的根因。

    组合名与端口表两者同时落盘，且组合名优先时端口表也按同一组合展开，
    避免 config.json 里出现「combo=RF1+RF2 但 ports 是 RF1+RF3」的分裂状态。
    """
    name = str(combo or "").strip()
    normalized = normalize_rx_path_ports(ports)
    preset = rf_ports_from_combo(name)
    if preset:
        # 预设组合：组合名与端口表强制同源，以组合为准展开
        cfg["rf_port_combo"] = name
        cfg["rx_path_ports"] = normalize_rx_path_ports(preset)
    else:
        # 自定义：组合名留空，完全按手写端口表下发
        cfg["rf_port_combo"] = ""
        cfg["rx_path_ports"] = normalized
    return cfg


def load_config():
    """读 config.json 并归一化；读不到/解析失败时用默认配置。"""
    data = {}
    try:
        if os.path.isfile(CONFIG_PATH):
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
    except Exception:
        data = {}
    return normalize_cfg(data)


def ensure_config_rx_ports():
    """启动时检查 config.json：缺 rx_path_ports / *_gpib_addr 则只补这些字段并写回。

    这样旧配置文件（新版本之前生成的）在工具启动后就能在“参数配置”里看到
    RF 口与「记住的 GPIB 地址」字段，用户无需手工添加。已有完整字段时绝不改动文件。
    """
    try:
        if not os.path.isfile(CONFIG_PATH):
            return False
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            return False
        changed = False
        raw = data.get("rx_path_ports")
        if not (isinstance(raw, dict) and all(m in raw for m in RX_PATH_MODES)):
            data["rx_path_ports"] = {
                m: {"scenario": p["scenario"], "rx": list(p["rx"]),
                    "tx": [list(t) for t in p["tx"]]}
                for m, p in RX_PATH_PORTS_DEFAULT.items()}
            changed = True
        # GPIB 主地址：缺失时补出厂默认（CMW500 = 20，E36312A = 5），
        # 下次打开工具 / 切到 GPIB 就能直接连，不用重新输入
        for pre in ("cmw", "psu"):
            key = pre + "_gpib_addr"
            if str(data.get(key) or "").strip():
                continue
            if link_mode_from_address(data.get(pre + "_ip", "")) == "GPIB":
                continue   # 旧配置把 GPIB 地址写在 *_ip 里，交给 gpib_addr_mem 迁移
            data[key] = CONFIG_DEFAULTS[key]
            changed = True
        if not changed:
            return False   # 已有完整字段：不动文件
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False


def save_config(cfg):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False


# ----------------------------------------------------------------------------
# 断点续测（checkpoint）
# ----------------------------------------------------------------------------
def resume_fingerprint(cfg):
    """断点指纹：只覆盖「一变就必须从头测」的配置项。

    频段×带宽×信道组合表是核心；指标勾选、功率场景、接收路径 / RF 口组合、
    灵敏度窗口与判定门限、BLER 子帧数任一不同，已完成的那批数据都与新口径
    不可比 —— 宁可从头跑，也绝不把两套口径拼进同一份报告。
    """
    parts = {
        "combos": [[str(x) for x in c] for c in (cfg.get("combos") or [])],
        "band_bws": {str(b): [str(w) for w in (ws or [])]
                     for b, ws in (cfg.get("band_bws") or {}).items()},
        "metrics": sorted(k for k, v in (cfg.get("metrics") or {}).items() if v),
        "scenario": str(cfg.get("power_scenario") or ""),
        # 复选场景 + 自定义功率范围任一变化都必须从头测（档位列随之改变）
        "scenarios": normalize_power_scenarios(
            cfg.get("power_scenarios") or cfg.get("power_scenario")),
        "custom_power": normalize_power_custom_ranges(cfg.get("power_custom_ranges")),
        "low_power": str(cfg.get("sens_low_power") or ""),
        # GSM PCL 场景：mode / 自定义范围 / 旧单串 任一变化都必须从头测（PCL 维度在 combos 里）
        "gsm_pcl": [str(cfg.get("gsm_pcl_mode") or ""),
                    json.dumps(normalize_gsm_pcl_ranges(cfg.get("gsm_pcl_ranges")),
                               ensure_ascii=False, sort_keys=True),
                    str(cfg.get("gsm_pcl_list") or "")],
        "rx_path": str(cfg.get("rx_path") or ""),
        "combo": str(cfg.get("rf_port_combo") or ""),
        "throughput": str(cfg.get("sens_throughput") or ""),
        "limits": [str(cfg.get(k) or "") for k in
                   ("evm_lim", "aclr_lim", "freq_lim", "sens_lim")],
        "sens": [str(cfg.get(k) or "") for k in
                 ("sens_start", "sens_stop", "sens_step", "sens_near",
                  "sens_coarse", "sens_hotspot_margin", "sens_hotspot_span")],
        "subframes": str(cfg.get("bler_subframes") or ""),
    }
    raw = json.dumps(parts, ensure_ascii=False, sort_keys=True)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()


def checkpoint_path():
    """断点元数据路径（函数形式便于自检临时改写到 temp 目录，不碰真实断点）。"""
    return CHECKPOINT_PATH


def checkpoint_items_path():
    """断点明细（JSONL，一条组合一行）：逐条追加，写入量与组合数成正比。

    早期设计把 items 全塞进 meta 每次整写，单条含灵敏度全表 + 原始返回（数 KB~数十 KB），
    1600 组合就是 O(n²) 的重复写盘（可达几十 GB），会显著拖慢测量；改成追加写后
    每个组合只落自己那一行，meta 只存小字段。
    """
    return checkpoint_path() + ".items.jsonl"


def checkpoint_combos_path():
    """本轮组合表（静态，只在开跑时写一次）。

    为什么拆出来：combos 是整轮里唯一「全程不变」的大块数据（7096 组合约
    300KB）。旧实现每次组合都把它塞进 meta 整写一遍 → 7096 次 × ~400KB
    ≈ 2~3GB 的重复写盘，白磨 SSD 还带来周期性 IO 抖动。拆到独立文件后
    meta 只剩进度/指纹/热点等小字段（1~2KB），每次写盘量降两个数量级。
    """
    return checkpoint_path() + ".combos.json"


def _combos_key(combos):
    """组合表内容摘要：meta 用它校验「combos 文件是否还是本轮那一份」。"""
    raw = json.dumps([list(c) for c in (combos or [])], ensure_ascii=False,
                     default=str)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()


_COMBOS_CACHE = {}   # combos 文件路径 -> 本进程已确认写好的内容摘要


def write_checkpoint_combos(combos, key=None):
    """把本轮组合表落到独立文件，返回内容摘要（失败返回 ""）。

    幂等：文件已存在且摘要一致就直接返回，**不重写**——所以每组合调用一次
    也只产生一次实际写盘（内容不变时连 mtime 都不动）。

    key 由调用方缓存后传入（_save_run_checkpoint 每组合调一次）：metadata
    侧的热点路径只做一次 stat 就返回，既不重建 7096 元素的列表、不算 300KB
    的 json+sha1、也不读回整份文件——否则每组合 10~15ms 的校验开销会把
    「组合表拆出 meta」省下的写盘时间又赔进去（7096 组合约 1.5~2 分钟）。
    """
    path = checkpoint_combos_path()
    # 热点路径：本进程写过同一份内容、且文件还在 → 零解析返回
    # （文件被外部删掉时缓存不可信，退回下面完整写入流程）
    if key and _COMBOS_CACHE.get(path) == key and os.path.isfile(path):
        return key
    combos = [list(c) for c in (combos or [])]
    key = key or _combos_key(combos)
    try:
        if os.path.isfile(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    old = json.load(f)
                if isinstance(old, dict) and old.get("key") == key:
                    _COMBOS_CACHE[path] = key
                    return key
            except Exception:
                pass    # 文件坏了：下面重写一份
        d = os.path.dirname(path)
        if d:
            os.makedirs(d, exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"version": 1, "key": key, "total": len(combos),
                       "combos": combos}, f, ensure_ascii=False, default=str)
        os.replace(tmp, path)
        _COMBOS_CACHE[path] = key
        return key
    except Exception:
        return ""


def read_checkpoint_combos(expected_key=""):
    """读回组合表；文件缺失/损坏/摘要不符一律返回 None。

    expected_key 非空时做一致性校验：配置文件被改过（combos 变了）就不认这份
    断点，避免把两套组合的进度拼在一起。
    """
    path = checkpoint_combos_path()
    try:
        if not os.path.isfile(path):
            return None
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            return None
        combos = data.get("combos")
        if not isinstance(combos, list) or not combos:
            return None
        if expected_key and data.get("key") != expected_key:
            return None
        return combos
    except Exception:
        return None


def read_checkpoint():
    """读断点；不存在 / 损坏 / 版本不符 / 无有效进度一律返回 None。

    绝不能因为一个坏文件拦住工具启动：所有异常都吞掉当作"没有断点"。
    """
    try:
        path = checkpoint_path()
        if not os.path.isfile(path):
            return None
        with open(path, "r", encoding="utf-8") as f:
            st = json.load(f)
        if not isinstance(st, dict):
            return None
        if int(st.get("version") or 0) != CHECKPOINT_VERSION:
            return None
        # 组合表来源：新格式在独立 combos 文件（meta 只存 combos_key 摘要）；
        # 旧断点把 combos 内嵌在 meta 里，保持兼容直接沿用。
        combos = st.get("combos")
        if not combos:
            combos = read_checkpoint_combos(str(st.get("combos_key") or ""))
            if not combos:
                return None
            st["combos"] = combos
        st["total"] = int(st.get("total") or len(combos))
        st["done"] = int(st.get("done") or 0)
        # 两段式（phase_split）：phase="rx" 表示 TX 段已全部完成，done=total，
        # RX 段已完成 phase_done 个组合（这段的明细追加在 TX 明细之后）。
        st["phase"] = str(st.get("phase") or "tx")
        st["phase_done"] = int(st.get("phase_done") or 0)
        if st["phase"] != "rx":
            st["phase_done"] = 0
        # done=0（一个都没测完）与 done>total（文件被手改）都没有续测价值
        if st["done"] <= 0 or st["done"] > st["total"]:
            return None
        # 明细逐行读够 done(+phase_done) 条即可：
        # · 行数 > 需要数（meta 落后：上次写完明细还没写 meta 就被杀）→ 截断，多出的重测
        # · 行数 < 需要数（明细被删/截断）→ 以实际条数为准，宁可重测也不丢组合
        _need = st["done"] + (st["phase_done"] if st["phase"] == "rx" else 0)
        items = []
        ipath = checkpoint_items_path()
        if os.path.isfile(ipath):
            with open(ipath, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if not line:
                        continue
                    try:
                        items.append(json.loads(line))
                    except Exception:
                        # 断电/被杀时最后一行可能只写了半截：坏行直接停下，
                        # 已完整写入的前面所有组合照样可续测（不能整份断点作废）
                        break
                    if len(items) >= _need:
                        break
        if len(items) < _need:
            # 明细比 meta 短：RX 段进度优先回退（TX 段数据更值钱），
            # 再按实际条数截断 TX 段进度
            if st["phase"] == "rx":
                st["phase_done"] = max(0, len(items) - st["done"])
                if len(items) <= st["done"]:
                    st["phase"] = "tx"
                    st["done"] = len(items)
            else:
                st["done"] = len(items)
            if st["done"] <= 0:
                return None
        st["items"] = items
        return st
    except Exception:
        return None


def write_checkpoint_meta(st):
    """原子写 meta：先落 .tmp 再 os.replace —— 断电/杀进程也不会留下半截 JSON。

    meta 落后于明细是安全的（读的时候按 done 截断，最多重测 1 个组合）；
    meta 超出明细则会被修正为实际条数。两条都只会"多花一点时间"，绝不丢结果。
    """
    try:
        path = checkpoint_path()
        d = os.path.dirname(path)
        if d:
            os.makedirs(d, exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False, default=str)
        os.replace(tmp, path)
        return True
    except Exception:
        return False


def append_checkpoint_items(items, reset=False):
    """把新完成的组合追加到明细文件（reset=True 时重建），并 fsync 落盘。"""
    try:
        ipath = checkpoint_items_path()
        d = os.path.dirname(ipath)
        if d:
            os.makedirs(d, exist_ok=True)
        with open(ipath, "w" if reset else "a", encoding="utf-8") as f:
            for it in items:
                f.write(json.dumps(it, ensure_ascii=False, default=str) + "\n")
            f.flush()
            try:
                os.fsync(f.fileno())   # 掉电也不丢已测组合（否则缓存里的数据会蒸发）
            except Exception:
                pass
        return True
    except Exception:
        return False


def clear_checkpoint():
    """删除断点（测试完整跑完 / 用户选择从头测 / 配置已变更时调用）。"""
    try:
        _COMBOS_CACHE.pop(checkpoint_combos_path(), None)
    except Exception:
        pass
    for p in (checkpoint_path(), checkpoint_path() + ".tmp",
              checkpoint_items_path(), checkpoint_combos_path(),
              checkpoint_combos_path() + ".tmp"):
        try:
            if os.path.isfile(p):
                os.remove(p)
        except Exception:
            pass


def merge_phase_items(items, total):
    """把两段式的「TX 段 N 条 + RX 段 K 条」明细合并成每组合一条。

    两段式下 items 是「先 Append 全部 TX 结果，再 Append 灵敏度结果」，长度最多
    2×total；RX 段每条都是「TX 数据 + 灵敏度」的完整快照，所以后者直接覆盖前者。
    单遍模式（或还没进 RX 段）时长度 ≤ total，原样返回，不做任何拷贝开销。
    """
    items = list(items or [])
    n = int(total or 0)
    if n <= 0 or len(items) <= n:
        return items
    out = items[:n]
    for k, rec in enumerate(items[n:]):
        if k < n:
            out[k] = rec
    return out


def plan_phase_sequence(combos, enabled, tx_keys, split_on):
    """生成本轮的执行序列 [(段, 组合序号, 组合), ...]。

    split_on=True 且同时勾了 TX 指标与灵敏度时，切成「TX 段 + RX 段」两遍：
    先把所有组合的 TX 测完，再把所有组合的灵敏度测完，两段各自不碰另一套
    口径（实机 2026-12-04：只测 TX / 只测灵敏度都能过，交替跑必在 B20/15MHz
    撞 Reliability=3 Overdriven）。只勾一类指标或 phase_split=0 时返回单遍
    的 "both" 段，行为与旧版完全一致。
    """
    if split_on:
        phases = []
        if set(enabled or ()) & set(tx_keys or ()):
            phases.append("tx")
        if "sensitivity" in (enabled or ()):
            phases.append("rx")
        if len(phases) != 2:
            phases = ["both"]
    else:
        phases = ["both"]
    seq = [(ph, i, c) for ph in phases
           for i, c in enumerate(combos or [], 1)]
    return phases, seq


def checkpoint_pending_done(st):
    """断点里还剩多少个组合没做完（两段式下按"当前段的进度"算）。

    phase=="rx"（TX 段已全完成、正在补灵敏度）时 done 恒为 total，
    真正的进度在 phase_done，否则两个数字会互相矛盾。
    """
    total = int((st or {}).get("total") or 0)
    if str((st or {}).get("phase") or "") == "rx":
        return max(0, total - int(st.get("phase_done") or 0))
    done = int((st or {}).get("done") or 0)
    if total and done >= total:
        # TX 段刚好测完就中断：若本轮勾了灵敏度，RX 段一个都还没做（两段式下
        # 这时 done 也等于 total，只有 summary.metrics 能看出还剩一段）
        _m = ((st or {}).get("summary") or {}).get("metrics") or []
        return total if "sensitivity" in _m else 0
    return max(0, total - done)


# ----------------------------------------------------------------------------
# SCPI 命令构造（信令模式）
# ----------------------------------------------------------------------------


def build_fdc_commands(cfg):
    """构造 FDC 频率响应校准命令序列（CMW 手册 10.4.1 / ASRrun V2.0.7 对比）。

    按频率分段补偿线缆/连接器损耗，CMW 自动根据当前测试频率从表中查表插值。
    格式: "freq_MHz:loss_dB, freq_MHz:loss_dB, ..." 频率严格递增。

    返回 SCPI 列表（可能为空），不直接 query，让上层统一走 transport。
    """
    if not cfg.get("freq_loss_enable"):
        return []
    raw = str(cfg.get("freq_loss_segments", "")).strip()
    if not raw:
        return []
    # 解析 "450:0.3, 800:0.3, ..."
    segs = []
    for tok in raw.split(","):
        tok = tok.strip()
        if not tok:
            continue
        if ":" not in tok:
            continue
        fm, lm = tok.split(":", 1)
        try:
            freq_hz = float(fm) * 1e6  # MHz → Hz
            loss_db = float(lm)
        except ValueError:
            continue
        segs.append((freq_hz, loss_db))
    if len(segs) < 2:
        return []
    segs.sort(key=lambda s: s[0])  # 确保频率递增
    table = "losstable"
    cmds = []
    cmds.append("CONF:BASE:FDC:RCL")  # 先 DeACtivate 所有 FDC
    cmds.append("CONF:BASE:FDC:CTABle:DELete '%s'" % table)  # 删旧表（有则删）
    cmds.append("CONF:BASE:FDC:CTABle:CREATE '%s', %.0f, %s"
                % (table, segs[0][0], _fmt_db(segs[0][1])))
    for freq_hz, loss_db in segs[1:]:
        cmds.append("CONF:BASE:FDC:CTABle:ADD '%s', %.0f, %s"
                    % (table, freq_hz, _fmt_db(loss_db)))
    # 校准口严格按路由表：TX=下行口（PRX:RF1C / DRX:RF2C / MIMO:RF1C+RF2C），
    # RX=上行口 RF1C（三种模式的上行都走 RF1COM/RFRX1）。
    mode = norm_rx_path(cfg.get("rx_path"))
    if _has_ports_cfg(cfg):
        p = rx_ports_cfg(cfg)[mode]
        tx_ports = [c for c, _v in p["tx"]]
        rx_port = p["rx"][0]
    else:
        tx_ports = list(RX_PATH_TX_PORTS[mode])
        rx_port = RX_PATH_RX_PORT
    for _tx in tx_ports:
        cmds.append("CONFigure:FDCorrection:ACTivate %s, '%s', TX" % (_tx, table))
    cmds.append("CONFigure:FDCorrection:ACTivate %s, '%s', RX" % (rx_port, table))
    return cmds


def lookup_loss_mhz(cfg, mhz):
    """按频率从 freq_loss_segments 分段表线性插值查损耗 dB。

    分段表格式: "450:0.3, 800:0.3, 1000:0.5, ..."（freq_MHz:loss_dB，频率递增）。
    低于第一段频率 → 用第一段损耗；高于最后一段 → 用最后一段损耗；中间线性插值。
    返回 None 表示没启用或配置无效。
    """
    if not cfg.get("freq_loss_enable"):
        return None
    raw = str(cfg.get("freq_loss_segments", "")).strip()
    if not raw:
        return None
    segs = []
    for tok in raw.split(","):
        tok = tok.strip()
        if ":" not in tok:
            continue
        fm, lm = tok.split(":", 1)
        try:
            segs.append((float(fm), float(lm)))
        except ValueError:
            continue
    if len(segs) < 2:
        return None
    segs.sort(key=lambda s: s[0])
    f = float(mhz)
    if f <= segs[0][0]:
        return segs[0][1]
    if f >= segs[-1][0]:
        return segs[-1][1]
    for i in range(len(segs) - 1):
        if segs[i][0] <= f <= segs[i + 1][0]:
            f0, l0 = segs[i]
            f1, l1 = segs[i + 1]
            if f1 == f0:
                return (l0 + l1) / 2.0
            return l0 + (l1 - l0) * (f - f0) / (f1 - f0)
    return None


# ----------------------------------------------------------------------------
# FDC 线缆损耗表推荐值：断点取自 specs/LTE/bands.json 里各频段的实际上下行频率
# ----------------------------------------------------------------------------
# 损耗模型（不是实测值，是"普通测试台架"的起始参考，只保留 1 位小数）：
#   现场经验：几百 MHz 以下 0.3 dB，1.x~2.2 GHz 约 0.5 dB（含 B1 的 2.1 GHz），
#   2.3 GHz 以上（B40/B41）0.7 dB，3.5 GHz 约 1.0 dB，5 GHz 段（B46/n96）约 1.5 dB。
#   锚点之间由 CMW 线性插值；2 GHz 实测 X dB 时整表按 X / 0.5 等比缩放（--loss-table X）。
LOSS_ANCHORS_MHZ = (
    (410.0, 0.3),    # 最低支持频段（B87/B88 的 410 MHz）
    (1000.0, 0.3),   # ≤1 GHz 平台
    (1500.0, 0.5),   # 1.x GHz
    (2200.0, 0.5),   # 2.0~2.2 GHz 仍按 0.5（含 B1 的 2110~2170）
    (2300.0, 0.7),   # 2.3 GHz 起（B40）
    (2700.0, 0.7),   # B41 上边缘
    (3500.0, 1.0),   # 3.5 GHz（B42/B43/n78）
    (3800.0, 1.0),
    (5150.0, 1.5),   # 5 GHz（B46/n96）
    (5925.0, 1.5),
)
LOSS_MODEL_REF_DB = 0.5       # 2 GHz 参考损耗（--loss-table 的标定基准）
LOSS_MODEL_REF_MHZ = 2000.0   # 参考频率


def _fmt_db(value):
    """损耗值格式化：固定 1 位小数（0.3 / 0.5 / 0.7 / 1.0）。

    损耗按粗粒度锚点给值（几百 MHz 0.3、1.x GHz 0.5、2.x GHz 0.7、更高约 1），
    1 位小数足够且配置串最易读；更细的小数只会让人误以为是实测值。
    """
    try:
        return "%.1f" % float(value)
    except (TypeError, ValueError):
        return "0.0"


def _anchor_loss_mhz(mhz):
    """按 LOSS_ANCHORS_MHZ 锚点表线性插值（未缩放，MHz → dB）。"""
    f = float(mhz)
    anchors = LOSS_ANCHORS_MHZ
    if f <= anchors[0][0]:
        return anchors[0][1]
    if f >= anchors[-1][0]:
        return anchors[-1][1]
    for (f0, l0), (f1, l1) in zip(anchors, anchors[1:]):
        if f0 <= f <= f1:
            if f1 == f0:
                return l1
            return l0 + (l1 - l0) * (f - f0) / (f1 - f0)
    return anchors[-1][1]


def cable_loss_db(mhz, ref_db=LOSS_MODEL_REF_DB, ref_mhz=LOSS_MODEL_REF_MHZ):
    """按粗粒度锚点表估算电缆+接头损耗（dB，1 位小数）。

    ref_db 为 ref_mhz（默认 2 GHz）处的标定值，整表按 ref_db / 锚点值 等比缩放，
    因此实测 2 GHz 损耗后只需重算一次即可整体平移。
    """
    try:
        top = float(ref_db)
    except (TypeError, ValueError):
        top = float(LOSS_MODEL_REF_DB)
    raw = _anchor_loss_mhz(mhz)
    base = _anchor_loss_mhz(ref_mhz)
    if base <= 0:
        return round(raw, 1)
    try:
        return round(raw * top / base, 1)
    except (TypeError, ValueError, ZeroDivisionError):
        return round(raw, 1)


def supported_freq_ranges():
    """支持频段的上下行频率区间（MHz），升序；数据来自 specs/LTE/bands.json。"""
    ranges = []
    for rec in _bands_json().values():
        if not isinstance(rec, dict) or rec.get("reserved"):
            continue
        for lo_k, hi_k in (("f_dl_low", "f_dl_high"), ("f_ul_low", "f_ul_high")):
            lo, hi = rec.get(lo_k), rec.get(hi_k)
            if lo is None or hi is None:
                continue
            try:
                ranges.append((float(lo), float(hi)))
            except (TypeError, ValueError):
                continue
    ranges.sort()
    return ranges


def recommended_loss_points():
    """FDC 断点频率（MHz，整数，严格递增）= 锚点表频率。

    只保留"几百 MHz / 1.x GHz / 2.x GHz / 3.5 GHz / 5 GHz"几个台阶，
    不再按频段边缘密插断点：损耗本身是经验值，断点越密反而越像"实测"。
    """
    out = []
    for f, _loss in LOSS_ANCHORS_MHZ:
        fi = int(round(f))
        if not out or fi > out[-1]:
            out.append(fi)
    return out


def recommend_loss_segments(ref_db=LOSS_MODEL_REF_DB):
    """按锚点生成 freq_loss_segments 推荐串："freq_MHz:loss_dB, ..."（1 位小数）。"""
    pts = recommended_loss_points()
    return ", ".join("%d:%s" % (f, _fmt_db(cable_loss_db(f, ref_db=ref_db)))
                     for f in pts)


def recommend_loss_report(ref_db=LOSS_MODEL_REF_DB):
    """生成推荐损耗表的可读报告（CLI --loss-table 使用）。"""
    ranges = supported_freq_ranges()
    pts = recommended_loss_points()
    segs = recommend_loss_segments(ref_db)
    lines = []
    if not ranges:
        return "未读到 specs/LTE/bands.json，无法生成推荐损耗表"
    lo, hi = ranges[0][0], ranges[-1][1]
    lines.append("支持频段频率覆盖：%.1f ~ %.1f MHz（按 bands.json 的 UL/DL 区间）"
                 % (lo, hi))
    lines.append("断点数：%d（粗粒度台阶，损耗只保留 1 位小数）" % len(pts))
    lines.append("")
    lines.append("freq_loss_segments = \"%s\"" % segs)
    lines.append("")
    lines.append("参考值：≤1 GHz 0.3 dB / 1.x~2.2 GHz 0.5 dB（含 B1）/ "
                 "2.3 GHz 以上 0.7 dB / 3.5 GHz 1.0 dB / 5 GHz 段 1.5 dB")
    lines.append("标定方法：实测 2 GHz 损耗 X dB → --loss-table X 重算整表"
                 "（按 X / %.1f 等比缩放，仍保留 1 位小数）" % LOSS_MODEL_REF_DB)
    return "\n".join(lines)


def earfcn_to_dl_center_mhz(band, earfcn):
    """从原始 bands.json 数据 + DL EARFCN 推算下行中心频率（MHz，TS 36.101 公式）。

    f_DL = F_DL_low + 0.1 × (N_DL - N_DL_offset)

    注意：_load_lte_channel_table() 是简化表（只有 EARFCN 列表），
    这里直接读原始 specs/LTE/bands.json 取 f_dl_low 和 earfcn.dl.n_offs。
    """
    if not band or earfcn is None:
        return None
    try:
        with open(LOCAL_BANDS_JSON, encoding="utf-8") as f:
            raw = json.load(f)
    except Exception:
        return None
    # bands.json 的 key 是数字字符串 "1", "8", "41"；传入可能是 "OB1" 格式
    band_num = str(band).lstrip("OoBb")
    b = raw.get(band_num)
    if not b:
        return None
    try:
        n_offs = b["earfcn"]["dl"]["n_offs"]
        f_dl_low = b["f_dl_low"]
    except (KeyError, TypeError):
        return None
    return f_dl_low + 0.1 * (int(earfcn) - int(n_offs))


def build_signaling_init(cfg, band="", bw=""):
    """构造信令初始化命令序列，返回 (commands, meta)。

    LTE 走下方原路径；WCDMA/GSM 由制式驱动提供（12.2kbps RMC / ARFCN 等）。
    meta 的键保持一致，主流程无需分支。
    """
    if RAT is not None:
        return RAT.cell_init_commands(cfg, band, bw)
    c = []
    p = "LTE:SIGN"           # 信令实例 1 可省略 <i>
    m = "LTE:MEAS"           # Multi Evaluation 实例

    def f(key):
        try:
            return float(cfg.get(key, 0))
        except (TypeError, ValueError):
            return 0.0

    # 复位已在 _init_worker 连接后统一完成（build_reset_commands），此处不再
    # 重复 *RST/*CLS，避免二次复位把已建立的确定态又清掉。

    # 路由（手册 p.1741~1743）：按接收路径模式选 SCEL 单路或 MIMO22 双路
    c.extend(build_rx_route_commands(cfg))

    # 传输模式：PRX+DRX(MIMO2x2) 灵敏度测的是主集+分集合并接收，按 3GPP
    # TS 36.521-1 第7章 REFSENS 口径用 TM1（而非 MIMO 默认的空间复用 TM3）。
    # 必须在路由激活场景之后下发（Command Reference 要求与场景兼容）。
    c.extend(build_transmission_mode_commands(cfg))

    # FDC 频率响应校准（ASRrun V2.0.7 对比）——插在路由之后、频段配置之前
    c.extend(build_fdc_commands(cfg))

    # Duplex 模式必须先于 BAND 设置（手册 p.306：BAND 允许范围取决于 duplex；
    # FDD=OB1~32，TDD=OB33~OB53）。TDD 还需帧结构 ULDL/SSUB（p.397）。
    if is_tdd_band(band):
        c.extend(tdd_cell_commands(cfg, band))
    else:
        c.extend(fdd_cell_commands())
    # 频段 / 带宽 / 信道
    if band:
        c.append("CONF:%s:BAND %s" % (p, band))
    if bw:
        c.append("CONF:%s:CELL:BAND:DL %s" % (p, bw))
    # 期望功率模式：ULPC（闭环功率控制，对齐 ASRrun 参考工具 1756/3008.log）。
    # MANual 模式下 UE 上行不被 TPC 驱动，KEEP 型 RMC 会因缺 TBS 显式值而
    # 完全不发射 PUSCH → MEV 全 INV/NCAP（11-25 135456~141808 四次实证）。
    # 参考工具用 ULPC + TPC SET 让 UE 持续发射，TX MEV 正常出数。
    c.append("CONF:%s:RFS:ENPMode ULPC" % p)
    c.append("CONF:%s:RFS:ENPower %.1f" % (p, f("enp")))
    c.append("CONF:%s:RFS:UMARgin %.1f" % (p, f("umar")))
    c.extend(build_eatt_output_commands(cfg, f("eatt")))
    # 外接衰减器双向共用（FDD 双工同缆），UL 输入期望功率同步补偿（手册 p.1729 成对示例）
    c.append("CONF:%s:RFS:EATT:INP %.1f" % (p, f("eatt")))

    # 下行参考功率与上行最大功率（手册 p.1729~1730）
    c.append("CONF:%s:DL:RSEPre:LEVel %.1f" % (p, f("rsrp")))
    c.append("CONF:%s:UL:PMAX %.1f" % (p, f("pmax")))

    # 连接类型为 RMC，配置上下行 RMC（手册 p.1734 / p.1763）
    # UET RMC：显式把 UE 类型设为 RMC。参考工具 1756.log 每个测试阶段都发
    # （109/882 行）；KEEP 模式下缺这条会导致 UE 虽注册 ATT 却不按 RMC
    # 调度上行 → MEV 全 INV/NCAP（140933.log 实证）。
    c.append("CONF:%s:CONN:UET RMC" % p)
    c.append("CONF:%s:CONN:STYP RMC" % p)
    # TX 满 RB 必须按首个组合的带宽换算：初始化即按首组合带宽建小区，
    # 首带宽随后走快速路径（只改 BAND/BW/CHAN）不再重配 RMC，若沿用 cfg
    # 里的 dl_rb（默认 N50=10MHz）会导致 1.4MHz 实际跑 50 RB。
    # 与 retune_cell 的 ②a 逻辑一致：B014→N6，其余 bw*5。
    _init_rb = cfg["dl_rb"]
    if bw:
        _init_rb = "N%d" % (6 if bw == "B014"
                            else int(BW_TO_MHZ.get(bw, 10) * 5))
    c.extend(build_dl_rmc_commands(cfg, _init_rb, cfg["dl_mod"]))
    # UL RMC 初始化按 TX 口径（满 RB + LOW）下发：TX 指标依 36.521-1 §6
    # 一律满 RB；ul_cfg 的 20@11 / 25@25 是 §7 灵敏度口径，只在 RX 测量段
    # 单独下发。真机 17:31 log 初始化用了 B5 10MHz 的 25@25 → N25+P25，
    # 一建小区就是部分 RB，与后续 TX 满 RB 口径不一致（用户 17:50 指出）。
    _ul_cmd, _rbp_cmd = ul_rmc_ul_cmds(band, bw,
                                       full_rb=_init_rb.lstrip("N"),
                                       for_tx=True)
    c.append(_ul_cmd)
    c.append(_rbp_cmd)

    # Multi Evaluation 走 Combined Signal Path，master = 信令应用
    # 手册 p.1524: ROUT:LTE:MEAS:SCENario:CSPath <Master>
    # 参数用手册规定的信令应用实例名 'LTE Sig1'（避免 -222 Data out of range）。
    # TX 全 INV 与 CSPath 取值无关：140933.log 回退 'LTE:SIGN' 后 -222 重现，
    # MEV 同样 Reliability=3 全 INV；根因是 KEEP 模式下缺 UET RMC / 切信道后
    # 未重发 RMC:UL（见 build_signaling_init 与主循环补强）。
    c.append("ROUT:%s:SCEN:CSPath 'LTE Sig1'" % m)

    meta = {
        "p": p, "m": m,
        "cell_on": "SOUR:%s:CELL:STAT ON" % p,
        "cell_state_q": "SOUR:%s:CELL:STAT:ALL?" % p,
        "conn_cmd": "CALL:%s:PSW:ACT CONN" % p,
        "conn_state_q": "FETC:%s:PSW:STAT?" % p,
    }
    return c, meta


def build_tx_queries(cfg):
    """连接态下测 UE 上行的测量启动 + FETCh 查询（手册 21.5.3 / CSPath）。
    WCDMA/GSM 的 MEV 结果树由制式驱动提供。

    关键: *RST 后 MEV 处于 OFF，必须先 INIT 触发 single-shot，等状态 RDY
    后 FETCh 才有有效结果（手册 PDF p.1510: "After a *RST, the measurement is
    switched off. Use INIT... and retrieve the results using FETCh...?").
    """
    if RAT is not None:
        return RAT.tx_queries(cfg)
    m = "LTE:MEAS"
    return {
        "init": "INIT:%s:MEV" % m,
        "state": "FETC:%s:MEV:STAT?" % m,
        "mod_avg": "FETC:%s:MEV:MOD:AVER?" % m,
        "mod_ext": "FETC:%s:MEV:MOD:EXTR?" % m,
        "aclr": "FETC:%s:MEV:ACLR:AVER?" % m,
    }


def build_mev_config_commands(cfg, band=""):
    """显式配置 Multi Evaluation（对齐 ASRrun 参考流程，防状态残留）。

    只开启本工具真正 FETCh 的结果：TXM（功率/EVM/频偏）与按需 ACLR；
    频谱掩模 / 杂散发射关闭，避免无关测量拖慢单次 INIT。

    MSUBframes 第三参数（子帧起始偏移）必须按双工模式区分：参考工具
    2026-11-25-13-04-19_1756.log 实证 FDD=0、TDD=2。TDD 上行子帧从
    subframe 2 起（0/5 为 DL、1 为特殊子帧），偏移 0 会把测量窗口落在
    DL 子帧 → 上行结果全 INV（112703.log 的 TDD 无效数据根因之一）。
    """
    if RAT is not None:
        return RAT.meas_config_commands(cfg, band)
    m = "LTE:MEAS"
    metrics = cfg.get("metrics") or {}
    aclr_on = bool(metrics.get("aclr", False))
    _sub_off = 2 if is_tdd_band(band) else 0
    return [
        "CONF:%s:MEV:REP SING" % m,
        "CONF:%s:MEV:MSUBframes 0,10,%d" % (m, _sub_off),
        "CONF:%s:MEV:MOD:MSCHeme QPSK" % m,
        "CONF:%s:MEV:RES:TXM ON" % m,
        "CONF:%s:MEV:RES:ACLR %s" % (m, "ON" if aclr_on else "OFF"),
        "CONF:%s:MEV:RES:SEMask OFF" % m,
        "CONF:%s:MEV:RES:IEMissions OFF" % m,
    ]


def apply_mev_config(scpi, cfg, log=None, band=""):
    """下发显式 MEV 配置；每次 TX 测量前调用，保证配置不被切信道/STYP 污染。"""
    for cmd in build_mev_config_commands(cfg, band):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)


def build_force_maxpower_cmd(cfg):
    """构造强制 UE 满功率发射的命令（手册 PDF p.1711 / p.1751 23.5.6）。

    PMAX 只是"允许的最大功率上限"，不会让 UE 主动升功率；UE 上行功率由
    开环标称功率 + TPC 决定，*RST 默认闭环功率 CLTPower=-20 dBm —— 这正是
    实测只有约 -17 dBm 的原因。CONF:LTE:SIGN:UL:TPC:SET MAXPower 通过 +1 dB
    步进把 UE 命令到最大功率（受 PMAX 与 UE 功率等级限制），连接建立后自动执行。
    WCDMA 用 TPC ALL1、GSM 用 UL:PC:SET MAX，由驱动提供。
    """
    if RAT is not None:
        return RAT.maxpower_command(cfg)
    p = "LTE:SIGN"
    return {
        "set_max": "CONF:%s:UL:TPC:SET MAXPower" % p,
        "settle": max(0.0, float(cfg.get("tpc_settle", 2.5) or 2.5)),
    }


def force_max_power(scpi, cfg, log=None):
    """下发 TPC MAXPower 并等待 UE 升到最大功率、功率稳定后再测量。"""
    mp = build_force_maxpower_cmd(cfg)
    scpi.write(mp["set_max"])
    if log:
        log("[SCPI] " + mp["set_max"])
    settle = mp["settle"]
    if settle:
        if log:
            log("[功率] 已命令 UE 升至最大功率，等待 %.1fs 稳定后测量" % settle)
        time.sleep(settle)


def build_sens_power_cmd(cfg, mode, power_min, band=""):
    """构造灵敏度功率档的 UE 上行功率命令列表（手册 PDF p.1711/1752/1753）。

    high = 大功率：CONF:LTE:SIGN:UL:TPC:SET MAXPower（强制最大功率）
    low  = 小功率：
        power_min is None → CONF:LTE:SIGN:UL:TPC:SET MINPower（UE 最小发射功率）
        有值 → UPLink:TPC:CLTPower <P> + UL:TPC:SET CLOop（闭环功率 -50~23dBm）
    GSM 走 PCL（900 族 5/19、DCS·PCS 0/15），band 用于选族。
    返回 (命令列表, 描述字符串)。
    """
    if RAT is not None:
        return RAT.sens_power_commands(cfg, mode, power_min, band)
    p = "LTE:SIGN"
    if mode == "low":
        if power_min is not None:
            cmds = ["CONF:%s:UPLink:TPC:CLTPower %.1f" % (p, power_min),
                    "CONF:%s:UL:TPC:SET CLOop" % p]
            return cmds, "CLOop 功率 %.1f dBm" % power_min
        else:
            cmds = ["CONF:%s:UL:TPC:SET MINPower" % p]
            return cmds, "MINPower（UE 最小发射功率）"
    cmds = ["CONF:%s:UL:TPC:SET MAXPower" % p]
    return cmds, "MAXPower（UE 最大发射功率）"


def set_sens_power(scpi, cfg, mode, log=None, band=""):
    """设置灵敏度测量的 UE 上行功率档，并等待稳定。

    mode 可为 'high' / 'low' / 'custom:<dBm>'：自定义档按闭环功率下发，
    与 Pmin 的输入框处理方式相同（但优先级高于输入框）。
    """
    kind, custom_dbm = parse_power_mode(mode)
    if kind == "custom":
        power_min = custom_dbm
        eff_mode = "low"
    else:
        eff_mode = kind
        # sens_low_power 输入框：空 → None（最小功率）；有值 → float（CLOop 功率）
        raw = (cfg.get("sens_low_power") or "").strip()
        power_min = None  # 默认最小功率
        if raw:
            try:
                power_min = float(raw)
                if not (-50 <= power_min <= 23):
                    power_min = None  # 超出范围回退最小功率
            except ValueError:
                power_min = None
    cmds, desc = build_sens_power_cmd(cfg, eff_mode, power_min, band)
    for cmd in cmds:
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)
    if log:
        log("[灵敏度功率] UE 上行发射功率档：%s" % desc)
    try:
        settle = max(0.0, float(cfg.get("tpc_settle", 2.5) or 2.5))
    except (TypeError, ValueError):
        settle = 4.0
    if settle:
        time.sleep(settle)


def build_udch_commands(band, bw, cfg=None):
    """构造灵敏度 REFSENS 参考信道的 UDCH 配置命令（手册 p.1766~1767）。

    UL: UDCHannels:UL <NumberRB>,<StartRB>,QPSK,KEEP —— 精确 LCRB@RBstart；
    DL: UDCHannels:DL <NumberRB>,<StartRB>,QPSK,KEEP —— 满 RB@0（LTE 无独立 DL 表）。
    RB 数必须是仪表接受的枚举（1/2/3/4/5/6/8/10/12/15/16/18/20/24/25/27/
    30/36/40/48/50/75/80/100）；权威表里的 LCRB 均落在该集合内。
    """
    p = "LTE:SIGN"
    dl_rb = int(BW_TO_MHZ.get(bw, 10) * 5)  # 满 RB：1.4M→6(特判)、3→15、10→50、20→100
    if bw == "B014":
        dl_rb = 6
    # 数据缺失回退到该带宽满 RB@0（满 RB 数本身是仪表合法枚举，窄带也不会越界）
    rb = ul_rb_for(band, bw) or (dl_rb, 0)
    lcrb, start = rb
    # MIMO 双流：DL UDCH 需 DL1/DL2 各配一条（手册 p.1766）；单路保持原 DL 写法。
    _cfg = cfg or {}
    dl_cmds = build_dl_udch_command(_cfg, dl_rb)
    return {
        "set_udch": "CONF:%s:CONN:STYP UDCH" % p,
        "dl": dl_cmds[0],
        "dl_extra": dl_cmds[1:],
        "ul": "CONF:%s:CONN:UDCH:UL %d,%d,QPSK,KEEP" % (p, lcrb, start),
        "rb": rb, "dl_rb": dl_rb,
        "source": ul_cfg_source(),
    }


def restore_rmc_commands(cfg, bw="", band=""):
    """灵敏度测完切回 RMC（恢复后续 TX 组合的满功率 RMC 连接）。

    必须按当前 bw 恢复 RB：灵敏度在 1.4MHz 测完后若恢复成 cfg 的全局
    N50（10MHz），小区带宽与 RMC RB 不匹配，后续 TX 测量会异常。
    UL 侧按 ul_cfg 的 LCRB@RBstart 下发（band 提供时），与参考工具一致。
    """
    p = "LTE:SIGN"
    rb = cfg["dl_rb"]
    if bw:
        rb = "N%d" % (6 if bw == "B014"
                      else int(BW_TO_MHZ.get(bw, 10) * 5))
    out = [
        "CONF:%s:CONN:STYP RMC" % p,
    ]
    out.extend(build_dl_rmc_commands(cfg, rb, cfg["dl_mod"]))
    _ul_cmd, _rbp_cmd = ul_rmc_ul_cmds(band, bw, full_rb=rb.lstrip("N"))
    out.extend([
        _ul_cmd,
        _rbp_cmd,
        # 灵敏度段打开的 OCNG 必须关闭：残留 OCNG 噪声会抬高 UE 上行功率，
        # 导致后续 TX 测量 CMW 前端 Overdriven（Reliability=3）中止。
        "CONF:%s:DL:OCNG OFF" % p,
    ])
    return out


def apply_sens_rb(scpi, band, bw, cfg, log=None, recheck=None):
    """灵敏度前按 3GPP TS 36.521-1 表 7.3.5-2 配置参考信道 RB；返回命令 dict。

    表 7.3.5-2 的 LCRB@RBstart 分两类，仪表侧命令能力不同（CMW500 手册
    p.1763~1766 已核实）：

      * RBstart = 0（多数频段全部带宽）：RMC 即可精确表达 —— 
        RMC:UL N<LCRB>,QPSK,KEEP + RMC:RBP:UL LOW（LOW = 从第 0 个 RB 起）。
        这是参考工具 ASRrun 全部日志使用的路径。
      * RBstart > 0（表内共 48 项，分布在 27 个 band，典型如 B5/B6/B8/B11/
        B27/B30 的 10MHz 25@25）：本灵敏度段走 UDCH(User Def) —— 
        UDCH:UL <LCRB>,<RBstart>,QPSK,KEEP（需 CMW-KS510 选件）。
        注意：旧注释称"RMC 的 RBP:UL 只有 LOW|HIGH、不存在 P<start>"已被
        2026-12-03 16:53 ASRrun 参考 log 推翻 —— 同一台 CMW500 对 B20
        15MHz 发 RBP:UL P11、20MHz 发 P16，SYST:ERR? 均为 No error。
        因此 TX/RMC 路径已改为按 ul_cfg 下发 N<lcrb>+P<start>（见
        ul_rmc_ul_cmds）；此处灵敏度段保留 UDCH 仅因长期实测稳定，两条
        路径的 RB 配置语义现已一致。

    TX/RX 分离：RX 用本函数按表下发的 LCRB@RBstart；TX full RB 由
    build_signaling_init / retune_cell / restore_rmc_commands 的 RMC KEEP 命令
    独立负责，两条路径不共用同一条命令。OCNG ON 由 measure_sensitivity
    统一打开（§7.3.5 要求 one-sided dynamic OCNG）。

    切 STYP/RBP/RMC:UL 会使 UE 掉线重连，故下发后按 recheck 回调主动重新附着。
    """
    cmds = build_udch_commands(band, bw, cfg)
    def w(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)
    lcrb, start = cmds["rb"]
    p = "LTE:SIGN"
    if start > 0:
        # RBstart 非 0：RMC 无 P<start> 能力，必须 UDCH（需 KS510）
        mode = "UDCH"
        cmds["rb_applied"] = (lcrb, start)
        if log:
            log("[灵敏度RB] %s/%s: UL %d@%d, DL满RB=%d → UDCH(User Def)"
                "（表 7.3.5-2 RBstart>0，RMC 的 RBP:UL 仅 LOW|HIGH 无法表达；"
                "需 CMW-KS510）源=%s" %
                (band_label(band), bw_label(bw), lcrb, start,
                 cmds["dl_rb"], cmds["source"]))
        w("CONF:%s:CONN:UET RMC" % p)
        w(cmds["set_udch"])
        w(cmds["dl"])
        for _dl in cmds.get("dl_extra") or []:
            w(_dl)
        w(cmds["ul"])
    else:
        # RBstart=0：RMC 即可精确表达，与 ASRrun 参考流程完全一致
        mode = "RMC"
        cmds["rb_applied"] = (lcrb, 0)
        if log:
            log("[灵敏度RB] %s/%s: UL N%d@0, DL满RB=%d → RMC"
                "（表 7.3.5-2 RBstart=0，RMC:RBP:UL LOW 即可；TX full RB 独立）"
                "源=%s" %
                (band_label(band), bw_label(bw), lcrb, cmds["dl_rb"], cmds["source"]))
        w("CONF:%s:CONN:UET RMC" % p)
        w("CONF:%s:CONN:STYP RMC" % p)
        for _dl in build_dl_rmc_commands(cfg, "N%d" % cmds["dl_rb"], cfg["dl_mod"]):
            w(_dl)
        w("CONF:%s:CONN:RMC:UL N%d,QPSK,KEEP" % (p, lcrb))
        w("CONF:%s:CONN:RMC:RBP:UL LOW" % p)
    cmds["mode"] = mode
    if recheck:
        try:
            recheck(scpi, log, cfg=cfg)
        except TypeError:
            recheck(scpi, log)  # 兼容旧的两参数回调
    return cmds


# Full Cell BW Power 换算（CMW500 手册 23.3.6, PDF p.1708）：
#   "Full Cell BW Power resulting from the RS EPRE is displayed; calculated assuming
#    that the full DL cell bandwidth is used (all subcarriers) and all power offsets equal 0 dB."
#   CMW 无直接查询该值的 SCPI 命令，故软件换算：P_full = P_RS + 10log10(12*N_RB)。
#   N_RB(满) = 6/15/25/50/75/100 对应 1.4/3/5/10/15/20MHz。
BW_FULL_RB = {"B014": 6, "B030": 15, "B050": 25,
              "B100": 50, "B150": 75, "B200": 100}


def full_cell_bw_offset_db(bw):
    """RS EPRE(dBm/15kHz) -> Full Cell BW Pow(dBm) 的换算偏置 dB。"""
    rb = BW_FULL_RB.get(bw)
    if rb is None:
        mhz = BW_TO_MHZ.get(bw, 10.0)
        rb = max(1, int(round(mhz * 5)))
        if mhz <= 1.4:
            rb = 6
    return 10.0 * math.log10(12.0 * rb)


def epre_to_fullbw(level, bw):
    """把 RS EPRE 电平换算为 Full Cell BW Pow（dBm）；level 为 None 时原样返回。"""
    if level is None:
        return None
    try:
        return float(level) + full_cell_bw_offset_db(bw)
    except (TypeError, ValueError):
        return None


_REFSENS_CACHE = None


def refsens_table():
    """加载 3GPP REFSENS {band: {bwMHz: FullBW_dBm}}，本地 specs/LTE/refsens.json。

    键归一同 ul_cfg_table：频段 OB1/B1 -> "1"，带宽 10MHz -> 10.0。
    缺失/损坏返回空字典。
    """
    global _REFSENS_CACHE
    if _REFSENS_CACHE is not None:
        return _REFSENS_CACHE
    out = {}
    try:
        with open(LOCAL_REFSENS_JSON, encoding="utf-8") as f:
            raw = json.load(f)
        for band, bws in raw.items():
            row = {}
            for bw, v in (bws or {}).items():
                try:
                    row[float(bw)] = float(v)
                except (TypeError, ValueError):
                    continue
            if row:
                out[_band_num(band)] = row
    except Exception:
        out = {}
    _REFSENS_CACHE = out
    return out


def refsens_epre_for(band, bw):
    """(band,bw) 的理论 REFSENS 折算成 RS EPRE(dBm)；无数据返回 None。

    LTE：refsens.json 是 Full Cell BW Pow 口径（dBm），而仪器扫描用 RS EPRE，
    故减去 full_cell_bw_offset_db(bw)。真机验证误差 <1dB，可作首信道种子。
    WCDMA/GSM：没有带宽概念，驱动给单一限值（与扫描电平同一口径），直接返回。
    旧实现只查 LTE 的 refsens.json，GSM/WCDMA 恒返回 None → 首信道只能从 -85
    全窗扫，白扫 4 个强信号点（2026-12-01 17:07 log 组合 1 实录）。
    """
    if RAT is not None:
        fn = getattr(RAT, "refsens_for", None)
        if callable(fn):
            try:
                _bands, _refs = RAT.load_bands()
                _v = fn(band, _refs)
                if _v is not None:
                    return float(_v)
            except Exception:
                pass
        return None
    mhz = BW_TO_MHZ.get(bw)
    if mhz is None:
        return None
    fullbw = (refsens_table().get(_band_num(band)) or {}).get(mhz)
    if fullbw is None:
        return None
    return fullbw - full_cell_bw_offset_db(bw)


def refsens_limit_for(band, bw):
    """(band,bw) 的 3GPP 参考灵敏度限值 REFSENS（Full Cell BW Pow, dBm）；无数据返回 None。

    refsens.json 即 FullBW 口径，直接返回，无需换算（区别于 refsens_epre_for
    折算成 RS EPRE 作扫描种子）。bw 可为 'B100' 或 '10'/10.0。
    WCDMA/GSM 由驱动 refsens 表按频段取（与带宽无关的单一限值）。
    """
    if RAT is not None:
        _bands, _refs = RAT.load_bands()
        _key = None
        for k in _bands:
            if band_label(k) == str(band) or str(k) == str(band):
                _key = k
                break
        if _key is None:
            return None
        return RAT.refsens_for(_key, _refs)
    mhz = BW_TO_MHZ.get(bw)
    if mhz is None:
        try:
            mhz = float(bw)
        except (TypeError, ValueError):
            return None
    return (refsens_table().get(_band_num(band)) or {}).get(mhz)


def refsens_limit_display(band, bw):
    """结果表显示串：3GPP 灵敏度 limit（FullBW dBm，保留 1 位）；缺失显示 '—'。"""
    v = refsens_limit_for(band, bw)
    return ("%.1f" % v) if v is not None else "—"


def refsens_limit_from_combo(label):
    """从组合显示名（如 'B1 / 10MHz / 低(CH50)'）解析 3GPP 灵敏度 limit 显示串。

    与 ul_rb_display_from_combo 同构：make_wide_row 只有 combo_label 时用。
    GSM/WCDMA 的限值与带宽无关（按频段取），首段频段名即可定位。
    """
    parts = [p.strip() for p in str(label or "").split("/")]
    if len(parts) < 2:
        return "—"
    if RAT is not None:
        return refsens_limit_display(parts[0], 0)
    m = re.search(r"([\d.]+)\s*MHz", parts[1], re.I)
    if not m:
        return "—"
    return refsens_limit_display(parts[0], float(m.group(1)))


def build_bler_commands(cfg, level):
    """灵敏度探底：设置下行 RS EPRE 电平并触发一次 BLER 测量（手册 23.4.2 / 23.5.10）。

    判定量 = FETC:LTE:SIGN:EBLer:REL? 的第 2 值 Total Throughput(%)（idx 1）；
    Throughput ≥ sens_throughput（默认 95%）判 PASS，与 ASRrun 参考工具及
    TS 36.521-1 RefSens 判据一致（2026-11-25 实测核对修正，旧 idx4 已废弃）。

    REL 返回格式: Rel(0=OK), Total TPut(%), DTX(%), BLER(%), 副统计, 副统计
    （idx3 = 100 - idx1 恒成立；BLER 缺失 = 无统计块）。
    WCDMA/GSM 由制式驱动提供 BER 查询（键名一致，空命令由调用方跳过）。"""
    if RAT is not None:
        return RAT.bler_commands(cfg, level)
    p = "LTE:SIGN"
    return {
        "set_level": "CONF:%s:DL:RSEPre:LEVel %.1f" % (p, level),
        "subframes": "CONF:%s:EBLer:SFRames %d" % (p, int(cfg["bler_subframes"])),
        "timeout": "CONF:%s:EBLer:TOUT %.1f" % (p, float(cfg["bler_timeout"])),
        "init": "INIT:%s:EBLer" % p,
        "state_q": "FETC:%s:EBLer:STAT?" % p,
        # ASRrun V2.0.7 参考工具用 REL 格式：idx 1 为 Total Throughput(%)（判定量）
        # 返回格式: Rel(0=OK), TotalTPut(%), DTX(%), BLER(%), 副统计, 副统计
        "fetch": "FETC:%s:EBLer:REL?" % p,
    }


def check_scpi_errors(scpi, log=None, ctx="", quick=False):
    """查询 SYST:ERR? 清空仪表错误队列并记录（对齐 ASRrun 参考工具做法）。

    每次配置写入后调用，及早发现 -203 (Command protected; option missing)
    之类的静默配置失败——参考工具 2026-11-25 log 正是靠它抓到 RMC:RBP:UL
    P25/P50 被 CMW 拒绝（缺 KS510 选件）。正常响应 "0,\"No error\""。
    返回错误列表（空=无错误）。

    quick=True（忙期柔性模式）：只查一次、短超时、失败立即返回，不 sleep 不
    重试。换频段时 CMW 会做 RF 重调、远程口被占住十几秒，SYST:ERR? 注定超时；
    完整模式的双层重试（query 内 retry + 本函数 8 次循环 + 1.5s sleep）会白等
    ~25s（145658.log 15:12:40→15:13:05 实证）。跨频段热切必须走 quick。
    """
    errs = []
    if quick:
        try:
            try:
                resp = (scpi.query("SYST:ERR?", timeout=1.0, retry=0) or "").strip()
            except TypeError:
                # 假仪表 query 未定义 retry 参数（selftest 夹具兼容）
                resp = (scpi.query("SYST:ERR?", timeout=1.0) or "").strip()
        except Exception:
            return errs       # 忙期查不到，不记错误、不等待
        if resp and not (resp.startswith("0,") or resp.upper().startswith('0,"NO')):
            errs.append(resp)
            if log:
                log("[SCPI错误] %s 检测到 %d 条仪表错误：%s" %
                    (ctx, len(errs), "；".join(errs)))
        return errs
    for _ in range(8):
        try:
            resp = (scpi.query("SYST:ERR?", timeout=2.0) or "").strip()
        except Exception as e:
            # 超时 ≠ 配置出错：改频段/带宽时 CMW 会把自己的远程口占住十几秒，
            # SYST:ERR? 这时只表现为 timeout（143626.log B1 5→10MHz 实测 23s）。
            # 旧实现直接记一条 [SCPI错误] 就返回，日志看着像命令下错了；这里
            # 补一次短等待重试，仍不通就降级成"仪表忙"提示，不谎报命令错误。
            try:
                time.sleep(1.5)
                resp = (scpi.query("SYST:ERR?", timeout=5.0) or "").strip()
            except Exception:
                if log:
                    log("[SCPI忙] %s SYST:ERR? 无响应（%s）：仪表正在重配小区，"
                        "不是命令错误，继续本轮" % (ctx, type(e).__name__))
                return errs
        if not resp or resp.startswith("0,") or resp.upper().startswith('0,"NO'):
            break
        errs.append(resp)
    if errs and log:
        log("[SCPI错误] %s 检测到 %d 条仪表错误：%s" %
            (ctx, len(errs), "；".join(errs)))
    return errs


def ul_earfcn_from_dl(band, dl_earfcn):
    """由下行 EARFCN 推算上行 EARFCN（TS 36.101 5.7.4）。

    UL 与 DL 的 EARFCN 基准点（n_offs）不同，不能用"DL 加固定值"：
        UL_EARFCN = n_ul_offs + (DL_EARFCN - n_dl_offs)
    B20 即 24150 + (6225-6150) = 24225（上行 839.5 MHz）。
    TDD 频段上下行同频，直接返回原值。取不到频段参数时返回 None。

    参考工具每一步都用 RFSettings:PCC:CHANnel:UL <上行EARFCN> 显式设上行
    （2026-12-03 16:53 参考 log 第 512/516/518 行），从不依赖仪表推导；
    我们此前只用 RFS:CHAN:DL，等于把上行频率交给仪表默认推导。
    """
    if not band or dl_earfcn is None:
        return None
    try:
        with open(LOCAL_BANDS_JSON, encoding="utf-8") as f:
            raw = json.load(f)
    except Exception:
        return None
    b = raw.get(str(band).lstrip("OoBb"))
    if not isinstance(b, dict):
        return None
    try:
        _duplex = str(b.get("duplex") or "").upper()
        _n_dl = int(b["earfcn"]["dl"]["n_offs"])
        _n_ul = int(b["earfcn"]["ul"]["n_offs"])
    except (KeyError, TypeError, ValueError):
        return None
    if _duplex and _duplex != "FDD":
        return int(dl_earfcn)          # TDD：上下行同频
    return int(_n_ul) + (int(dl_earfcn) - int(_n_dl))


def build_ul_chan_cmd(band, dl_earfcn):
    """构造显式设置上行信道的命令；非 LTE/取不到频段参数时返回 ""。

    命令写法直接照搬参考工具实证可用的完整节点
    （RFSettings:PCC:CHANnel:UL），不猜缩写。
    """
    if RAT is not None:
        return ""
    _n = ul_earfcn_from_dl(band, dl_earfcn)
    if _n is None:
        return ""
    return "CONF:LTE:SIGN:RFSettings:PCC:CHANnel:UL %d" % _n


def ensure_tx_meas_ready(scpi, cfg, band, bw, earfcn, power_mode, log=None,
                         ctx=""):
    """TX 测量前把「上行可测状态」完整重建并校验（RX→TX 回切专用）。

    3GPP 把发射机（36.521-1 §6）与接收机（§7）定义为两套测试配置：TX 要
    OCNG OFF + 标称下行电平 + 满功率上行调度；RX 要 OCNG ON + 下行电平下扫 +
    低功率功控。灵敏度段结束后仪表会成片残留 RX 口径，若直接进 TX 测量，
    分析仪按 RX 的期望电平接收满功率上行 → 输入过驱（Reliability=3）→ 全 INV。
    真机 2026-12-04 09:09 log 组合 7/12（B20/15MHz/低）连测 6 次全 Rel=3，
    而"不跑灵敏度"或"直接把小区建在 15MHz"的同配置全部有效（184927/185108/
    154804），证明 RF 没问题，是 RX 残留状态没清干净。

    本函数只重建「热切可以安全重发」的四类状态，**刻意不重发 RMC:DL/STYP**
    （连接态重发 DL RMC 会打断上行调度并让 UE 掉线，2026-12-03 175046.log
    L716-717 实证），与 try_fast_retune(dl_rmc=False) 的口径保持一致。

    返回 SYST:ERR? 检出的错误列表（空 = 全部命令被接受）。
    """
    if RAT is not None:
        return []          # WCDMA/GSM 无 OCNG/RMC 概念，由驱动自理
    p = "LTE:SIGN"

    def w(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    if log:
        log("[TX就绪] %s重建上行可测状态（OCNG OFF / 下行标称 / 功控 / 上行RMC"
            " / 上行EARFCN），避免灵敏度段 RX 口径残留" % (ctx or ""))
    # ① DL 负载：RX 段开的 OCNG 必须关，否则抬高 UE 上行功率并压低解调余量
    w("CONF:%s:DL:OCNG OFF" % p)
    # ② 下行电平：RX 段扫到灵敏度附近（可低至 -128 dBm），必须拉回标称强信号
    try:
        _strong = float(cfg.get("sens_start", -85) or -85)
    except (TypeError, ValueError):
        _strong = -85.0
    w(dl_level_cmd(cfg, _strong))
    # ③ 上行 RMC 按 ul_cfg 的 LCRB@RBstart 重配（只 UL，不碰 DL RMC）
    if band and bw:
        try:
            _rb = 6 if bw == "B014" else int(BW_TO_MHZ.get(bw, 10) * 5)
        except (TypeError, ValueError):
            _rb = 50
        try:
            for _cmd in ul_rmc_ul_cmds(band, bw, full_rb=_rb, for_tx=True):
                w(_cmd)
        except Exception as _e:
            if log:
                log("[TX就绪] 上行RMC重配跳过（%s/%s：%s）"
                    % (band_label(band), bw_label(bw), type(_e).__name__))
    # ④ 上行频率：显式写 EARFCN，不依赖仪表由 DL 推导（B20 间隔仅 41 MHz）
    _ul = build_ul_chan_cmd(band, earfcn)
    if _ul:
        w(_ul)
    # ⑤ 功控：RX 段是 MINPower/CLOop，TX 必须回到本档目标功率
    try:
        set_sens_power(scpi, cfg, power_mode, log)
    except Exception as _e:
        if log:
            log("[TX就绪] 功率档下发异常（%s），继续测量" % type(_e).__name__)
    # ⑥ 逐条校验：参考工具每次切带宽后都用 SYST:ERR? 确认 No error，
    # 我们此前整轮 0 次检查，等于闭着眼睛测（090944.log SYST:ERR = 0 次）
    return check_scpi_errors(scpi, log, "TX就绪 %s" % (ctx or ""))


def build_reset_commands(kind="cmw"):
    """连接后先把设备复位到确定态（上电前原始状态未知）。

    kind="cmw"：仪表复位，*RST 清掉上一次残留的小区/路由/测量配置；
    kind="psu"：电源不再复位。2026-12-04 现场多轮实证：*RST 关输出让 UE
    断电，开机后 COM 口要重新枚举（先出下载口 COM4、几秒后才出 COM13），
    AT 探测落在这个窗口就会拿到"全无回显"，进而误跳过 CFUN/锁网。
    SYST:REM 已由 _connect_psu() 连接时下发，无需重复。
    """
    if kind == "psu":
        return []
    return ["*RST", "*CLS"]


def build_psu_voltage_commands(cfg):
    """电源输出电压并开启，按型号走两套不同的 SCPI 语法。
    - E36312A：SOUR:VOLT x,(@n) + OUTP ON,(@n)（E36300 编程指南 p.5/p.69）。
    - E3631A ：APPL <ch>,<v>,MAX + OUTP ON（手册 E3631-90002 p.84/96）。
      APPLy 一条命令同时选通道并设电压/电流，老机不支持 (@n) 通道语法；
      OUTP 无参数，打开全部三路（故 P25V/N25V 请保持 0V 或不接负载）；
      N25V 是负电压通道，配置填幅值，下发时取负。电流限用 MAX，避免 DUT
      发射峰值触发限流导致电压跌落、影响功耗读数。
    - 66300系列：VOLT <v> / CURR <n> / OUTP ON（主输出 OUT1）；辅助输出 OUT2
      用 VOLT2 / CURR2 <n> / OUTP2 ON（手册 66319/66309 User's Guide ch.6/8）。
      手册里 CURR 的设置参数只接受数字 <n>（MAX 只用于查询 CURR? MAX），故按
      手册标称最大限流下发（OUT1=3.0712A、OUT2=1.52A），避免 DUT 发射峰值
      触发限流导致电压跌落。该系列只有 GPIB（部分机型另有 RS-232），出厂地址 5。
    """
    if not cfg.get("psu_enable") or not cfg.get("psu_voltage"):
        return []
    ch = cfg.get("psu_channel", "P6V")
    v = float(cfg["psu_voltage"])
    model = str(cfg.get("psu_model") or "E36312A").strip()
    if model == "66300系列":
        if ch not in PSU_CHANNELS_66300:
            ch = PSU_CHANNELS_66300[0]
        if ch == "OUT2":
            return ["VOLT2 %.4f" % v, "CURR2 1.52", "OUTP2 ON"]
        return ["VOLT %.4f" % v, "CURR 3.0712", "OUTP ON"]
    if model == "E3631A":
        if ch not in PSU_CHANNELS:
            ch = PSU_CHANNELS[0]
        vv = -abs(v) if ch == "N25V" else v
        return ["APPL %s,%.4f,MAX" % (ch, vv), "OUTP ON"]
    n = cfg.get("psu_channel_index", {c: i + 1 for i, c in enumerate(PSU_CHANNELS)}).get(ch, 1)
    return ["SOUR:VOLT %.4f,(@%d)" % (v, n), "OUTP ON,(@%d)" % n]


def psu_measure_commands(cfg, ch):
    """按型号返回 (电流查询, 电压查询)。
    - E363x：MEAS:CURR? <ch> / MEAS:VOLT? <ch>（通道名作参数）。
    - 66300：MEAS:CURR? / MEAS:VOLT?（主输出），辅助输出用 CURR2?/VOLT2?（无通道名参数）。
    """
    if str(cfg.get("psu_model") or "").strip() == "66300系列":
        if ch == "OUT2":
            return "MEAS:CURR2?", "MEAS:VOLT2?"
        return "MEAS:CURR?", "MEAS:VOLT?"
    return "MEAS:CURR? %s" % ch, "MEAS:VOLT? %s" % ch


# --- PSU 断线自动重连（2026-12-02）------------------------------------------
# 背景：GSM 971 组合长跑（2026-12-01 19:44 轮）20:55 E36312A LAN socket 被
# 重置（MEAS:CURR? ConnectionResetError），此后每次快照都失败，旧实现直接
# self.psu=None 永久放弃 → 后 736 行 Voltage/Current 全空。
# 现在的口径：快照失败 → 尝试重建 socket（30s 节流，重连超时压到 3s，
# 电源真不在了也不会把测量循环拖慢）→ 成功则重取快照并恢复采集；
# 仍失败则保留 psu 对象，下一组合继续重试，射频指标不受影响。
_PSU_RECONNECT = {"last": 0.0, "fail": 0}


def psu_reconnect_reset():
    """清零重连节流状态（开跑前 / 自检前调用）。"""
    _PSU_RECONNECT["last"] = 0.0
    _PSU_RECONNECT["fail"] = 0


def psu_try_reconnect(psu, log=None):
    """断线后重建 PSU socket（LAN / VISA-GPIB 通用），成功返回 True。

    节流：距上次尝试不足 30s 直接放弃，避免电源长期离线时每个组合都白等。
    重连超时临时压到 3s（connect() 内部先 close 再重建），完成后恢复原超时。
    """
    now = time.time()
    if now - float(_PSU_RECONNECT["last"]) < 30.0:
        return False
    _PSU_RECONNECT["last"] = now
    old_tmo = getattr(psu, "timeout", None)
    try:
        try:
            psu.timeout = min(float(old_tmo or 10.0), 3.0)
        except Exception:
            pass
        idn = psu.connect()          # connect() 内部先 close 再重建 socket
        psu.write("SYST:REM")
        if not (idn or "").strip():
            raise ScpiError("重连后未返回 IDN（设备无响应/地址不通）")
        _PSU_RECONNECT["fail"] = 0
        if log:
            log("[PSU] ✅ 断线自动重连成功 %s，功耗采集恢复" % (idn or "").strip())
        return True
    except Exception as e:
        _PSU_RECONNECT["fail"] += 1
        if log:
            log("[PSU] ⚠️ 自动重连失败（%s），30s 后随下一组合再试：%s"
                % (type(e).__name__,
                   str(e) if isinstance(e, ScpiError) else "无 IDN"))
        return False
    finally:
        try:
            psu.timeout = old_tmo
        except Exception:
            pass


def read_psu_snapshot(psu, cfg, log=None, on_reconnect=None):
    """带断线重连的功耗快照：首次失败自动重连一次再取；仍失败返回 None。

    on_reconnect: 重连成功后回调（worker 里用来把界面电源状态点回绿色）。
    """
    for attempt in (1, 2):
        out = _read_psu_snapshot_once(psu, cfg, log)
        if out is not None:
            if attempt == 2 and on_reconnect is not None:
                try:
                    on_reconnect()
                except Exception:
                    pass
            return out
        if psu is None or attempt == 2:
            return None
        if not psu_try_reconnect(psu, log):
            return None
    return None


def _read_psu_snapshot_once(psu, cfg, log=None):
    if psu is None or not psu.connected or not cfg.get("psu_enable"):
        return None
    ch = cfg.get("psu_channel") or psu_channels(cfg.get("psu_model"))[0]
    cur_cmd, volt_cmd = psu_measure_commands(cfg, ch)
    n = max(1, int(cfg.get("psu_samples", PSU_DEFAULT_SAMPLES)))
    currents, volts = [], []
    for i in range(n):
        try:
            resp = psu.query(cur_cmd)
        except Exception as e:
            if log:
                log("[PSU] ⚠️ %s 超时：%s" % (cur_cmd, type(e).__name__))
            return None   # PSU 通信异常，本次快照放弃
        if log:
            log("[PSU] %s -> %s" % (cur_cmd, resp))
        v = parse_scalar(resp)
        if v is not None:
            currents.append(v)
        # 是否同时回读电压：统一用 psu_readv（配置/默认值都用这个键名）。
        # 旧版本读的是 psu_read_voltage —— 那个键从来没人写，等于开关永远 True；
        # 这里保留它作为兼容回退，两条老配置都能正常工作。
        if cfg.get("psu_readv", cfg.get("psu_read_voltage", True)):
            try:
                r2 = psu.query(volt_cmd)
            except Exception as e:
                if log:
                    log("[PSU] ⚠️ %s 超时：%s" % (volt_cmd, type(e).__name__))
                continue
            if log:
                log("[PSU] %s -> %s" % (volt_cmd, r2))
            v2 = parse_scalar(r2)
            if v2 is not None:
                volts.append(v2)
        if i < n - 1:
            time.sleep(0.03)
    if not currents:
        return None
    # E36312A MEAS:CURR? 默认返回 A，×1000 统一存为 mA（下游全用 mA 显示，避免处处换算）
    out = {
        "channel": ch, "current": 1000.0 * (sum(currents) / len(currents)),
        "current_min": 1000.0 * min(currents),
        "current_max": 1000.0 * max(currents),
        "samples": len(currents),
    }
    if volts:
        out["voltage"] = sum(volts) / len(volts)
        out["power"] = out["voltage"] * out["current"] / 1000.0  # V × mA / 1000 = W
    return out


# --- 单点查询容错（长跑健壮性）-----------------------------------------------
# 背景：measure_tx / measure_sensitivity 里的 FETC 查询原来是裸调用，一旦
# scpi.query 的 1 次内建重试也失败（或 socket 被对端关闭），异常会穿透到
# _measure_worker 的 except Exception → **整轮终止**。7096 组合 / 50 小时的长跑
# 里，一次仪表卡顿就前功尽弃（2026-11-26 那轮 13.4 小时的事故同源）。
# 现在的口径：单次失败 → 该点按无效处理（Excel 橙色格），继续测后面的；
# 连续 SCPI_SOFT_FAIL_LIMIT 次失败才判「通信真的断了」，抛 ScpiError 终止本轮
# （已完成组合仍在断点里，重启可续测）。
SCPI_SOFT_FAIL_LIMIT = 3
_SCPI_SOFT_FAILS = {"n": 0, "last": ""}


def scpi_soft_reset():
    """清零连续失败计数（开跑前 / 手工重连成功后调用）。"""
    _SCPI_SOFT_FAILS["n"] = 0
    _SCPI_SOFT_FAILS["last"] = ""


def scpi_soft_fails():
    """当前连续失败次数（自检与日志用）。"""
    return int(_SCPI_SOFT_FAILS["n"])


def query_soft(scpi, cmd, timeout=None, expect=None, log=None, ctx=""):
    """容错查询：失败返回 ""（该点当无效值处理），连续失败达阈值才抛 ScpiError。

    与 scpi.query 的区别只在异常处理：query 内部已对 socket.timeout 重试 1 次
    并做响应语义校验，这里再兜一层「真的拿不到」的场景，把致命错误降级成单点
    无效，避免一次抖动终止整轮长跑。
    """
    try:
        resp = scpi.query(cmd, timeout=timeout, expect=expect)
    except Exception as exc:
        _SCPI_SOFT_FAILS["n"] += 1
        _SCPI_SOFT_FAILS["last"] = "%s: %s" % (type(exc).__name__, exc)
        _n = int(_SCPI_SOFT_FAILS["n"])
        if log:
            log("[通信容错] %s%s 查询失败（连续第 %d/%d 次）：%s%s"
                % (("[%s] " % ctx) if ctx else "", cmd, _n, SCPI_SOFT_FAIL_LIMIT,
                   type(exc).__name__,
                   "（该点按无效处理，继续测量）" if _n < SCPI_SOFT_FAIL_LIMIT
                   else "（判定通信中断，终止本轮）"))
        if _n >= SCPI_SOFT_FAIL_LIMIT:
            _last = _SCPI_SOFT_FAILS["last"]
            scpi_soft_reset()
            raise ScpiDisconnected(
                "与 CMW500 的通信连续 %d 次失败（最后一次：%s）。\n"
                "单点故障本应按无效值跳过，连续失败说明链路真的断了"
                "（网线/仪表电源/对端重启）。\n"
                "已完成的组合保存在断点里，排除故障后重启工具可续测。"
                % (_n, _last))
        return ""
    if _SCPI_SOFT_FAILS["n"]:
        if log:
            log("[通信容错] 通信已恢复（此前连续失败 %d 次）"
                % int(_SCPI_SOFT_FAILS["n"]))
        scpi_soft_reset()
    return resp


def wait_for(scpi, query_cmd, predicate, timeout, interval=0.3, log=None,
             query_timeout=None, expect=None, log_repeat=False,
             stall_s=0.0, stall_states=()):
    """轮询状态查询直到 predicate 为真或超时；返回 (ok, last_resp)。

    stall_s/stall_states: 停滞提前退出（默认关闭，不影响任何既有调用）。
    UE 扫网/建链若卡在某个中间态（如 SIGN/ON/ATT）且长时间没有任何进展，
    死等满 timeout 只会拖慢初始化（19:09 实测卡 SIGN/ON 25s + ATT 15s）。
    当连续 stall_s 秒响应都落在 stall_states 内（即一直是中间态、既不前进
    也不回退）时提前返回，让调用方尽快降级/重试。传 0 或空集合即关闭。

    query_timeout: 单次查询 socket 超时。仪表切频段重建小区期间会忙数秒，
    若沿用默认 10s，一次卡住的查询就吃掉整个轮询预算；短超时可在忙期继续重试。
    expect: 响应正则，透传 scpi.query 做语义校验（防流错位，见 RE_PSW 等）。
    log_repeat: 是否逐次记录每轮响应。默认 False —— 只在响应**变化**时写一行，
    相同响应累计到本次轮询结束时写一条「连续 N 次相同，耗时」。灵敏度探底每个
    电平点要轮询几十次 `EBLer:STAT? -> RUN`，逐次记录会让日志 40% 是重复行
    （2026-12-01 实测：35 万行日志里 14.5 万行是这一行，22MB 里约 9MB 是噪音）。
    需要逐次追踪的场景（如排查模组状态跳变）可显式传 True。
    """
    deadline = time.time() + max(0.1, timeout)
    last = ""
    prev = None          # 上一次写进日志的响应值
    same = 0             # 当前这条响应连续出现了多少次
    t_prev = time.time()  # 当前这条响应第一次出现的时刻
    t_stall = time.time()  # 停滞计时：连续处于 stall_states 的起始时刻
    ok = False
    while time.time() < deadline:
        try:
            last = scpi.query(query_cmd, timeout=query_timeout, expect=expect)
        except ScpiDisconnected as exc:
            # 链路真断（socket 被对端关闭）：继续轮询只是空转到超时
            # （最长 180s），期间日志还全是"查询失败"。直接抛出，由 worker
            # 按「连接中断」统一收尾——断点已落盘，修好网线可续测。
            if log:
                log("[轮询] 连接已断开，提前结束等待：%s" % exc)
            raise
        except Exception as exc:
            if log:
                log("[轮询错误] %s" % exc)
            last = ""
        if log:
            if log_repeat:
                log("[轮询] %s -> %s" % (query_cmd, last))
            elif last == prev:
                same += 1
            else:
                if prev is not None and same > 1:
                    log("[轮询] %s -> %s（连续 %d 次相同，%.1fs）"
                        % (query_cmd, prev, same, time.time() - t_prev))
                log("[轮询] %s -> %s" % (query_cmd, last))
                prev = last
                same = 1
                t_prev = time.time()
        if predicate(last):
            ok = True
            break
        # 停滞提前退出：连续 stall_s 秒都停在中间态集合内（无进展）→ 返回。
        # 心跳式比较：只要响应落在 stall_states 就续计，跳出集合则重置，
        # 因此 SIGN↔ON 来回跳也算"卡在中间态"，不会因状态变动而一直续命。
        if stall_s > 0 and stall_states:
            _tok = (last or "").upper()
            if any(s in _tok for s in stall_states):
                if time.time() - t_stall >= stall_s:
                    if log:
                        log("[轮询] 停滞 %.1fs 处于中间态 %s，提前结束等待"
                            % (time.time() - t_stall, last or "无响应"))
                    break
            else:
                t_stall = time.time()
        time.sleep(interval)
    # 收尾：最后一段重复的响应补一条汇总，否则「一直 RUN 到超时」在日志里
    # 只留一行，看不出等了多久
    if log and not log_repeat and prev is not None and same > 1:
        log("[轮询] %s -> %s（连续 %d 次相同，%.1fs）"
            % (query_cmd, prev, same, time.time() - t_prev))
    return ok, last


# 手册 PDF p.1738~1739: FETC:LTE:SIGN:PSW:STAT? 返回值
#   OFF(Signal Off) | ON(Signal On) | ATTached | CESTablished |
#   DISConnect | CONNecting | SIGNaling
# 关键: ON 只表示"小区信号已开"（generator started），**不代表 UE 注册**。
# 真正的 UE 注册/连接态是 ATTached / CESTablished。
# 注意：仪表固件实际返回 3 字母缩写（ATT / SIGN / CEST），而非手册全称，
# 因此全称与缩写都要认，否则会把已注册的 ATT 误判为未注册。
CONN_READY_STATES = {"ATT", "ATTACHED", "CEST", "CESTABLISHED"}


def conn_ready(state_text):
    """PSW:STAT? 是否处于真正的 UE 注册/连接态（而非仅 Signal On）。

    手册全称 ATTached/CESTablished 与仪表缩写 ATT/CEST 均视为已注册；
    ON/SIGN/OFF/CONNecting/DISConnect 不算。按 token 精确匹配，避免子串误判。
    WCDMA/GSM 的状态词由驱动判定。
    """
    if RAT is not None:
        return RAT.state_connected(state_text)
    tokens = [t for t in re.split(r"[^A-Z]+", (state_text or "").upper()) if t]
    return any(t in CONN_READY_STATES for t in tokens)


def conn_cest(state_text):
    """PSW:STAT? 是否已进入 CEST 业务连接态（比 conn_ready 更严格）。

    conn_ready 把 ATT（仅注册、未建业务信道）也当成功；但 2026-12-03 17:12
    B20 10→15MHz 热切实证：PSW 停在 ATT 时 UE 上行尚未被调度，TX 测量三次
    全 INV（NCAP 54%）。参考工具 ASRrun 每次都是等到 CEST 才 INIT MEV。
    故热切/兜底重配后的开测判据改用本函数；非 LTE 制式没有 CEST 概念，
    退化为 conn_ready（状态词由驱动判定）。
    """
    if RAT is not None:
        return conn_ready(state_text)
    tokens = [t for t in re.split(r"[^A-Z]+", (state_text or "").upper()) if t]
    return any(t in {"CEST", "CESTABLISHED"} for t in tokens)


def wait_att_then_cest(scpi, log, conn_q, act_cmd, reg_ok, reg_st,
                       att_timeout=10.0, cest_timeout=8.0):
    """初始化建链：盯住 ATT，一到就重发 ACT CONN，尽快推到 CEST。

    真机 2026-12-04 17:15 那轮：注册阶段停滞在 ON 退出后发过一次 ACT CONN
    就撒手，UE 3s 后到 ATT 却无人再推，初始化只能报「尚无业务信道」。
    测量线程已有 ensure_connected() 做 ATT→CEST，初始化路径缺这一段——
    本函数补上。reg_ok 为真说明注册阶段已到 ATT/CEST，跳过等待直接确认。
    """
    if not reg_ok:
        att_ok, att_st = wait_for(
            scpi, conn_q, conn_ready, att_timeout, 0.4, log,
            query_timeout=2.0, expect=RE_PSW,
            stall_s=8.0, stall_states=("SIGN", "ON"))
        if att_ok and att_st and "CEST" not in att_st.upper():
            scpi.write(act_cmd)
            if log:
                log("[SCPI] " + act_cmd)
                log("[连接] 检测到 %s → 立即重发 ACT CONN 推进 CEST" % att_st)
    ok, st = wait_for(
        scpi, conn_q, lambda s: "CEST" in (s or "").upper(),
        cest_timeout, 0.5, log, query_timeout=2.0, expect=RE_PSW,
        stall_s=5.0, stall_states=("ATT", "SIGN", "ON"))
    return ok, st


def conn_registered(state_text):
    """UE 是否已驻留/已注册（**不要求**业务信道 CEST）。

    与 conn_ready 的区别：GSM 的 SYNC/LUPD/ATT/CONN 表示 UE 已经在该小区上，
    只是还没进入 CEST 业务信道；这些状态足以触发 ATD112 拨号，却不足以开测
    TX/灵敏度。没有驱动判定的制式退化为 conn_ready。
    """
    if RAT is not None:
        fn = getattr(RAT, "state_registered", None)
        if callable(fn):
            try:
                return bool(fn(state_text))
            except Exception:
                pass
    return conn_ready(state_text)


def cell_ready(state_text):
    """CELL:STAT:ALL? 是否 ON,ADJ（信号真正可用；ON,PEND 尚不可用）。"""
    s = (state_text or "").upper()
    return "ON" in s and ("ADJ" in s or "PEND" not in s)


# 测量阶段复查注册态用的状态查询（与初始化 conn_state_q 同源）
CONN_RECHECK_QUERY_LTE = "FETC:LTE:SIGN:PSW:STAT?"


def conn_query():
    """当前制式的注册/连接态查询命令；LTE 返回原常量，其它走驱动。

    GSM 必须用 CS 域的 `FETCh:GSM:SIGN:CSWitched:STATe?`（参考工具实测），
    PSW 那套是 GPRS/PS 域，读不到 CEST，会被误判成"UE 一直没注册"。
    """
    if RAT is not None:
        fn = getattr(RAT, "conn_state_query", None)
        if callable(fn):
            try:
                return fn()
            except Exception:
                pass
        return "FETC:%s:PSW:STAT?" % RAT.sig_root
    return CONN_RECHECK_QUERY_LTE

# --- 响应语义校验（防 SCPI 流错位，见 ScpiTransport.query 的 expect 参数）---
# PSW:STAT? / GSM 的 CSWitched:STATe? 只返回单 token 状态，必须锚定整行：
# 错位事故里 PSW 读到 CELL 的 "ON,ADJ"，前缀 ^ON 同样能匹配，必须 $ 锚定才能识别错位。
# GSM 参考工具实测的状态词：ON / SYNC / LUPD / CEST / REL / OFF（CS 域），
# 旧表只有 PSW 那套，会把 SYNC/LUPD/REL 当「语义不符」反复重发查询。
RE_PSW = r"^(OFF|ON|ATT|CEST|CONN|DISC|SIGN|SYNC|LUPD|REL|IDLE)\s*$"
# GSM BER 状态查询返回三段：RUN,PEND,QUE / RDY,ADJ,INV
RE_BERSTAT = r"^(RUN|RDY),"
# CELL:STAT:ALL? 必然是 ON,xxx（PEND/ADJ）或 OFF
RE_CELL = r"^(ON,|OFF)"
# EBLer/MEV 状态查询：RUN/RDY 开头即可。
# 2026-12-01 17:07 log 实测：GSM 的两条状态查询都是三字段
# （`RUN,PEND,QUE` / `RDY,ADJ,INV`），旧表锚定整行 `^(RUN|RDY)$` 永远不匹配，
# 每次查询都触发「语义不符 → 排空 → 重发」，白等满 10s socket 超时：
# TX 单点 11s、BER 单点 10.5s（参考工具同样动作只要 1.1s / 3s）。
RE_STAT = r"^(RUN|RDY)\b"
# EBLer:REL? / MEV 数值查询：首字符必为数字或符号
RE_VALUE = r"^[-+0-9]"

# --- 长等待里的「暂停/停止」检查 ---------------------------------------------
# 模块级测量函数（at_recover_ue / at_cfun_recover）拿不到 App 实例，却要在
# 最长 60~120s 的等待里响应【暂停】/【停止】。GUI 启动时注册一个返回
# ""/"pause"/"stop" 的探针，模块级函数轮询时调用即可立刻退出，不必等满窗口。
_RUN_STOP_PROBE = None


def set_run_stop_probe(fn):
    """注册暂停/停止探针：fn() 返回 ""（继续）/ "pause" / "stop"（立即中断）。"""
    global _RUN_STOP_PROBE
    _RUN_STOP_PROBE = fn


def run_stop_mode_now():
    """当前是否有暂停/停止请求；返回 ""（继续）/ "pause" / "stop"。"""
    fn = _RUN_STOP_PROBE
    if fn is None:
        return ""
    try:
        return str(fn() or "")
    except Exception:
        return ""


def _raise_if_stopped():
    """有暂停/停止请求就抛 RunStopped，让长等待立即退出（模块级函数用）。"""
    _m = run_stop_mode_now()
    if _m:
        raise RunStopped(_m)


# AT 自动恢复（掉线重注册加速）：与 GUI 手动 AT 发送共用同一把串口锁
_AT_SER_LOCK = threading.Lock()
AT_PORT_BAUD = 115200

# --- AT 口熔断 ---------------------------------------------------------------
# 真机 2026-11-30 18:46 那轮 AT 口被配成 COM1（17:18 / 17:44 两轮实跑都是
# COM17）：8 条 AT 指令全部 8~10s 超时零回显，6 次 AT 恢复各硬等 20s，合计
# 123s 纯浪费，且这几个脱网档指望 AT 救回来全部落空（最终仍要重建小区）。
# 故：同一次运行内连续 AT_BREAKER_MISSES 次「整次下发零回显」即判定该口不可
# 用，后续 AT 一律秒返回（直接走重建小区，不再白等），并通过回调在界面提示。
# 任何一次有回显的会话、重新检测 AT 口、手动 AT 成功都会清零。
AT_BREAKER_MISSES = 2
_AT_BREAKER = {"misses": 0, "port": "", "open": False}
_AT_BREAKER_LOCK = threading.Lock()
_AT_BREAKER_NOTIFY = None    # fn(text)：GUI 注册后用于往消息队列推提示


def set_at_breaker_notify(fn):
    """注册熔断提示回调（GUI 启动时接上，转成消息队列里的 at_breaker 消息）。"""
    global _AT_BREAKER_NOTIFY
    _AT_BREAKER_NOTIFY = fn


def at_breaker_open():
    """AT 口是否已被熔断（熔断期间所有 AT 尝试立即返回失败，不做任何等待）。"""
    with _AT_BREAKER_LOCK:
        return bool(_AT_BREAKER["open"])


def at_breaker_reset(log=None, reason=""):
    """清零熔断状态：新一轮测量、重新检测 AT 口、手动 AT 成功时调用。"""
    global _AT_BREAKER
    with _AT_BREAKER_LOCK:
        _was = bool(_AT_BREAKER["open"])
        _AT_BREAKER = {"misses": 0, "port": "", "open": False}
    if _was and log and reason:
        log("[AT熔断] %s → 重新允许尝试 AT" % reason)


def _at_note_result(port, responded, log=None):
    """记录一次 AT 会话结果：有回显 → 清零；零回显 → 累计到阈值即熔断。

    「零回显」= 整次会话所有命令都没读到任何一行（既无 OK 也无 ERROR），
    是「口不对 / 线没接 / 模组没上电」的确定特征。返回 ERROR 说明口是通的，
    不算 miss。
    """
    global _AT_BREAKER
    if responded:
        with _AT_BREAKER_LOCK:
            _AT_BREAKER = {"misses": 0, "port": port, "open": False}
        return
    _opened = False
    _n = 0
    with _AT_BREAKER_LOCK:
        if _AT_BREAKER["port"] != port:
            _AT_BREAKER = {"misses": 0, "port": port, "open": False}
        _AT_BREAKER["misses"] += 1
        _n = _AT_BREAKER["misses"]
        if _n >= AT_BREAKER_MISSES and not _AT_BREAKER["open"]:
            _AT_BREAKER["open"] = True
            _opened = True
    if not _opened:
        return
    _msg = ("AT 口 %s 连续 %d 次下发零回显，判定该口不可用：本轮不再尝试 AT，"
            "掉线直接重建小区。请检查 AT口 选择与串口线，点【检测】重选后再开测。"
            % (port, _n))
    if log:
        log("[AT熔断] " + _msg)
    _cb = _AT_BREAKER_NOTIFY
    if _cb is not None:
        try:
            _cb(_msg)
        except Exception:
            pass


def pick_at_port(ports):
    """按端口描述挑默认 AT 口：modem device 优先，排除 modem device2 等次级口。

    ports: [(device, description), ...]；返回 device 名，无端口返回 ""。
    判定顺序：含 "modem device" 且非 device2 → 含 modem/asr 等关键词 → 其余；
    同级按 COM 名排序，保证每次检测结果稳定。
    """
    if not ports:
        return ""

    def rank(item):
        dev, desc = item
        d = str(desc or "").lower()
        # "modem device2" / "modem device 2" / "modem device (2)" 视为次级口
        secondary = bool(re.search(r"device\s*[\(\[]?\s*[2-9]", d))
        if "modem device" in d and not secondary:
            return (0, dev)
        if any(k in d for k in ("modem", "asr", "at ", "at-")):
            return (1, dev)
        return (2, dev)

    return sorted(ports, key=rank)[0][0]


# --- AT 口主动探测 -----------------------------------------------------------
# 真机 2026-12-03 08:59 那轮：config 里 at_port 仍是 COM1（主板自带串口，模组根本
# 不在上面）。点【初始化仪表】后 AT+CFUN=0/1、AT*BAND=0 全部零回显，2 次即熔断，
# GSM 建链整段跳过；而 08:59:37 手点【检测】时明明枚举到 COM18（ASR Modem Device）。
# 根因：启动那次检测只枚举、不开串口，且「当前值在端口列表里就保留」——COM1 真实
# 存在，于是一直保留这个永不应答的口。
# 现在启动就主动探测（开串口发 AT 等回显），只认能应答的口；配置口不应答时自动
# 换到探测口并落盘，初始化/测量侧再用 resolved_at_port() 统一解析。
_AT_PROBE = {"port": "", "ok": False, "ts": 0.0}
_AT_PROBE_LOCK = threading.Lock()
AT_PROBE_TIMEOUT = 3.0        # 单口等回显的时间（s）。2026-12-04 现场：1.2s 太短，
# 模组被 DTR 上升沿唤醒后要几秒才回 OK，手动串口助手等得久就有 OK。
AT_PROBE_MAX_PORTS = 8        # 最多探几个口，防一堆虚拟口拖慢启动


def at_probe_result():
    """最近一次主动探测结果：(port, ok, ts)。port 空 = 没有任何口应答。"""
    with _AT_PROBE_LOCK:
        return (_AT_PROBE["port"], bool(_AT_PROBE["ok"]), float(_AT_PROBE["ts"]))


def at_probe_store(port, ok):
    """记录探测结果（GUI 探测线程与初始化前的同步补探共用）。"""
    global _AT_PROBE
    with _AT_PROBE_LOCK:
        _AT_PROBE = {"port": str(port or ""), "ok": bool(ok), "ts": time.time()}


def is_download_port(desc):
    """是不是模组下载口（bootloader/9008），不是 AT 口。

    真机 2026-12-04 17:31 log：UE 刚上电先枚举 COM4
    "ASR Serial Download Device"（无 AT 回显），几秒后下载口消失、COM13
    "ASR Modem Device" 才出现。下载口描述里同样带 "asr"，旧排序因此把它
    当成候选口探了一遍，还差点被当成「枚举到的新口」就结束等待。
    """
    d = str(desc or "").lower()
    return any(k in d for k in ("download", "qdloader", "9008", "bootloader",
                                "edl", "diag"))


def _at_rank_key(item):
    """AT 口优先级：modem device > modem/asr 关键词 > 其它 > 下载口。"""
    dev, desc = item
    d = str(desc or "").lower()
    if is_download_port(d):
        return (3, dev)          # 下载口排最后，有真 modem 口时优先真口
    secondary = bool(re.search(r"device\s*[\(\[]?\s*[2-9]", d))
    if "modem device" in d and not secondary:
        return (0, dev)
    if any(k in d for k in ("modem", "asr", "at ", "at-")):
        return (1, dev)
    return (2, dev)


def rank_at_ports(ports, prefer=""):
    """按 AT 口优先级排序；prefer（配置里的口）提到最前先探。"""
    ordered = sorted(ports or [], key=_at_rank_key)
    prefer = str(prefer or "").strip()
    if prefer:
        ordered.sort(key=lambda it: 0
                     if str(it[0]).strip().upper() == prefer.upper() else 1)
    return ordered


def _probe_one_at_port(dev, timeout=AT_PROBE_TIMEOUT):
    """打开单个串口探测 AT 回显，有 OK 即认为该口可用。

    2026-12-04 现场实证：手动串口助手打开 COM13 发 AT 有 OK，但工具探测全
    "无回显"（同一台机器、同一波特率）。差异是这类模组（ASR/域格/移远）的
    DTR 语义：DTR=0 让 UART TX 静默/睡眠，0→1 上升沿触发内部复位，复位后
    要几秒才响应 AT。旧探测只等 0.3s + 1.2s，模组还没醒就判死了。
    现在：DTR/RTS 置位后等 1s 唤醒，读超时 3s，并连发 3 条 AT（首条常被
    复位丢掉）——与串口助手"打开后等一会、连发几条"的行为一致。
    """
    if not serial:
        return False
    ser = None
    try:
        ser = serial.Serial(dev, AT_PORT_BAUD, timeout=0.3, write_timeout=0.5)
    except Exception:
        return False
    try:
        # 必须与 at_send_sequence 一致：部分模组 DTR/RTS 未置位就不响应 AT。
        ser.dtr = True
        ser.rts = True
        time.sleep(1.0)          # 给 DTR 上升沿唤醒后的模组复位留时间
        try:
            ser.reset_input_buffer()
        except Exception:
            pass
        buf = ""
        # 连发 3 条 AT：模组刚被唤醒时首条常在复位中丢失，后几条才回 OK。
        # 3 条共享一个总窗口（不每条各等满 3s）：1.5s 无回显就补发下一条，
        # 总耗时约 1s 唤醒 + timeout，避免多口探测把启动拖到半分钟。
        end = time.time() + max(1.0, float(timeout))
        for i in range(3):
            try:
                ser.write(b"AT\r\n")
                ser.flush()
            except Exception:
                break
            next_send = time.time() + 1.5
            while time.time() < min(end, next_send):
                try:
                    chunk = ser.read(64)
                except Exception:
                    break
                if chunk:
                    buf += chunk.decode("ascii", "ignore")
                    if "OK" in buf.upper():
                        return True
                time.sleep(0.05)
            if time.time() >= end:
                break
        return "OK" in buf.upper()
    finally:
        try:
            ser.close()
        except Exception:
            pass


def probe_at_port(ports=None, prefer="", timeout=AT_PROBE_TIMEOUT, log=None):
    """主动探测能应答 AT 的口，返回 (port, hits)。

    hits = [(dev, desc, "OK"/"无回显"/"打开失败"), ...]；
    prefer 排最前：它若不响应，就证明配置已过期，后面的口才有资格顶替。
    只探前 AT_PROBE_MAX_PORTS 个，避免一屏虚拟口把启动拖到几十秒。
    """
    if not serial:
        return "", []
    ordered = rank_at_ports(ports or [], prefer=prefer)[:AT_PROBE_MAX_PORTS]
    hits = []
    for dev, desc in ordered:
        ok = _probe_one_at_port(dev, timeout=timeout)
        hits.append((dev, desc, "OK" if ok else "无回显"))
        if log:
            log("[AT] 探测 %s%s → %s" % (dev, ("  " + desc) if desc else "",
                                        "有回显" if ok else "无回显"))
        if ok:
            return dev, hits
    return "", hits


def resolved_at_port(cfg, probed_port="", probed_ok=False):
    """本轮实际该用的 AT 口：探测确认过的口优先，其次配置口。

    探测把配置口排在最前先探，所以「probed_ok 且 probed != 配置口」等价于
    「配置口没有 AT 回显」→ 必须换口，否则 GSM 的 CFUN/AT*BAND/ATD 全发不出去
    （2026-12-03 08:59 那轮 COM1 就是这么把整轮 GSM 拖垮的）。
    """
    cur = _at_port_for(cfg) or ""
    if probed_ok and probed_port:
        return str(probed_port)
    return cur


def resolve_at_port_checked(cfg, probed_port="", probed_ok=False, log=None,
                            available=None):
    """在 resolved_at_port 基础上核对配置口是否还在当前串口列表里。

    探测失败时 resolved_at_port 会回退到配置口。但 UE 尚未开机 / COM 号变了 /
    线松时配置口可能根本不在枚举列表（真机 2026-12-04 17:15 的 COM13
    → FileNotFoundError），硬打只会白等两轮再熔断。available 可传枚举到的
    口集合；传 None 时现场枚举。
    """
    final = resolved_at_port(cfg, probed_port, probed_ok)
    if probed_ok or not final:
        return final
    if available is None:
        try:
            available = {p.device for p in serial.tools.list_ports.comports()}
        except Exception:
            available = set()
    if available and final not in available:
        if log:
            log("[AT] 配置口 %s 不在当前串口列表（UE 未开机/COM 号变了/线松）"
                 " → 本轮跳过 AT；请等 UE 开机后点【检测】重选" % final)
        cfg["at_port"] = ""          # 仅内存态失效，避免后续再取到无效口
        cfg["at_port_detected"] = ""
        return None
    return final


def _at_port_for(cfg):
    """解析 AT 串口（不含 at_auto_recover 开关），显式配置优先、其次探测缓存。"""
    port = str((cfg or {}).get("at_port") or "").strip()
    if not port or port.lower() == "auto":
        port = str((cfg or {}).get("at_port_detected") or "").strip()
    return port or None


def _at_recovery_port(cfg):
    """自动恢复可用的 AT 口：显式配置优先，其次 GUI 启动时探测到的口；无则 None。

    cfg["at_auto_recover"] = "0" 可整体禁用（默认 "1" 启用）。
    """
    if not serial:
        return None
    try:
        flag = str((cfg or {}).get("at_auto_recover", "1") or "1").strip().lower()
    except Exception:
        flag = "1"
    if flag in ("0", "false", "off"):
        return None
    return _at_port_for(cfg)


def _split_at_cmds(raw):
    """把配置里的 AT 序列拆成列表：支持 ';'（中英文分号）分隔，空项丢弃。"""
    txt = str(raw or "").replace("；", ";")
    return [c.strip() for c in txt.split(";") if c.strip()]


def at_send_sequence(port, cmds, log=None, tag="AT", wait_one=8.0):
    """在同一串口会话内依次下发 AT 命令，单条失败不中断。

    与 at_cfun_recover 的区别：这里命令序列完全由配置决定（切 TDD 前的
    模组选 band/制式），不内置 CFUN 语义。返回最后一条是否收到 OK。
    """
    cmds = [str(c).strip() for c in (cmds or []) if str(c).strip()]
    if not cmds:
        return False
    if not serial:
        if log:
            log("[%s] 缺少 pyserial 模块，无法下发 AT 序列" % tag)
        return False
    if at_breaker_open():
        if log:
            log("[%s] AT 口已熔断（连续零回显），跳过本次序列 %s" % (tag, "; ".join(cmds)))
        return False
    ser = None
    ok_last = False
    any_resp = False      # 整次会话是否读到过任何一行（熔断判据）
    _skip_note = False    # 用户中断（暂停/停止）不代表该口不可用，不计数
    try:
        for attempt in range(2):
            try:
                ser = serial.Serial(port, AT_PORT_BAUD, timeout=1.0)
                break
            except Exception as e:
                if log:
                    log("[%s] %s 打不开: %s" % (tag, port, e))
                if attempt == 1:
                    # 不在这里记 miss：由 finally 统一记一次。
                    # 两处都记会让「串口临时被占用打不开一次」直接凑满 2 次阈值
                    # → 整轮 AT 恢复能力被误熔断（正是 18:46 那类问题的变种）。
                    return False
                time.sleep(0.8)
        ser.dtr = True
        ser.rts = True   # 部分模组 DTR 未置位不响应 AT
        time.sleep(0.3)
        for cmd in cmds:
            ser.reset_input_buffer()
            ser.write((cmd + "\r\n").encode())
            if log:
                log("[%s] %s > %s" % (tag, port, cmd))
            t0 = time.time()
            got = ""
            while time.time() - t0 < wait_one:
                # 暂停/停止请求：长 AT 序列（切 TDD 前）也立刻中断
                _raise_if_stopped()
                data = ser.readline()
                if not data:
                    continue
                line = data.decode(errors="replace").strip()
                if not line:
                    continue
                any_resp = True
                if log:
                    log("[%s] %s < %s" % (tag, port, line))
                got += line
                if line in ("OK", "ERROR") or line.startswith("+CME ERROR"):
                    break
            ok_last = "OK" in got
            if not ok_last and log:
                log("[%s] %s 未返回 OK（继续下发后续命令）" % (tag, cmd))
        return ok_last
    except RunStopped:
        # 用户主动中断：不当成 AT 失败（下一轮开跑会 at_breaker_reset）。
        # 也不参与熔断计数：刚下发就暂停时 any_resp 还是 False，连点两次
        # 暂停就会把好口误判成"连续零回显"熔断掉。
        _skip_note = True
        raise
    except Exception as e:
        if log:
            log("[%s] 异常: %s %s" % (tag, type(e).__name__, e))
        return False
    finally:
        # 无论成功/异常都上报一次，供熔断计数（异常路径没读到回显按 miss 算）
        if not _skip_note:
            _at_note_result(port, any_resp, log)
        if ser is not None:
            try:
                ser.close()
            except Exception:
                pass


def at_tdd_prep(cfg, log=None):
    """切到 TDD 频段前，用 AT 让模组回到 LTE 模式/选好 band。

    配置 `at_tdd_cmds`（默认 "AT*BAND=5"）：ASR cat.1 上 AT*BAND=5 表示
    「LTE 模式」，不发时模组可能停在上一次的制式，切 TDD 小区后一直
    PSW=ON 注册不上（真机 2026-11-30 17:18 B34 实测，手动补发后才 ATT）。
    多条用 ';' 分隔；留空则不下发。失败只记日志，绝不打断重建流程。
    """
    cmds = _split_at_cmds((cfg or {}).get("at_tdd_cmds", "AT*BAND=5"))
    if not cmds:
        return False
    port = _at_port_for(cfg)
    if not port:
        if log:
            log("[AT-TDD] 未配置/未探测到 AT 口，跳过 AT 序列 %s"
                "（如模组需选 band，请先在 AT口 下拉选 COMx）" % "; ".join(cmds))
        return False
    if at_breaker_open():
        if log:
            log("[AT-TDD] AT 口已熔断（连续零回显），跳过切 TDD 前的 AT 序列")
        return False
    if log:
        log("[AT-TDD] 切 TDD 前下发模组 AT：%s（口 %s）" % ("; ".join(cmds), port))
    ok = False
    if _AT_SER_LOCK.acquire(timeout=8):
        try:
            ok = at_send_sequence(port, cmds, log, tag="AT-TDD")
        finally:
            _AT_SER_LOCK.release()
    elif log:
        log("[AT-TDD] AT 口被占用超过 8s，跳过本次 AT 序列")
    if log:
        log("[AT-TDD] %s" % ("已送达 OK" if ok else "未确认成功（继续重建小区，"
                             "若仍注册不上请检查该模组 AT*BAND 取值）"))
    return ok


# 制式 → 锁网配置键（可在 config.json 覆盖默认 AT*BAND 值）
RAT_AT_LOCK_KEYS = {"LTE": "at_lock_lte", "WCDMA": "at_lock_wcdma", "GSM": "at_lock_gsm"}


def rat_at_lock_cmd(cfg):
    """当前制式对应的模组锁网指令串（默认 LTE=AT*BAND=5 / WCDMA=1 / GSM=0）。

    at_lock_enable=0 时返回空串（整体关闭锁网）。
    """
    name = RAT.key if RAT is not None else "LTE"
    flag = str((cfg or {}).get("at_lock_enable", "1") or "1").strip().lower()
    if flag in ("0", "false", "off"):
        return ""
    key = RAT_AT_LOCK_KEYS.get(name, "")
    default = rat_drivers.RAT_AT_LOCK.get(name, "")
    return str((cfg or {}).get(key) or default).strip()


def at_rat_lock(cfg, log=None):
    """建小区前把模组锁到当前制式（GSM/WCDMA 走 AT*BAND=0/1，LTE 走 5）。

    模组停在上一次制式时，开小区后会先按旧制式扫网，注册慢甚至注册不上
    （LTE 切 TDD 前补发 AT*BAND=5 就是同一个问题）。这里在建小区前统一按
    当前制式锁一次，注册明显更快。失败只记日志，绝不阻断建小区。

    三条 AT*BAND 取值已于 2026-12-01 实机确认（1=WCDMA、0=GSM 均生效），
    所以失败基本只剩「AT 口打不开 / 波特率不对 / 模组未插」这几种原因。
    """
    cmds = _split_at_cmds(rat_at_lock_cmd(cfg))
    if not cmds:
        return False
    name = RAT.key if RAT is not None else "LTE"
    port = _at_port_for(cfg)
    if not port:
        if log:
            log("[AT锁网] 未配置/未探测到 AT 口，跳过 %s 锁定（不影响建小区）"
                % name)
        return False
    if at_breaker_open():
        if log:
            log("[AT锁网] AT 口已熔断（连续零回显），跳过 %s 锁定" % name)
        return False
    if log:
        log("[AT锁网] 小区就绪后把模组锁到 %s：%s（口 %s）" % (name, "; ".join(cmds), port))
    ok = False
    if _AT_SER_LOCK.acquire(timeout=8):
        try:
            ok = at_send_sequence(port, cmds, log, tag="AT锁网")
        finally:
            _AT_SER_LOCK.release()
    elif log:
        log("[AT锁网] AT 口被占用超过 8s，跳过本次锁网")
    if log:
        log("[AT锁网] %s" % ("已送达 OK" if ok else
                             "未确认成功（继续建小区；取值已实机确认，"
                             "请检查 AT 口/波特率）"))
    return ok


# GSM 呼叫建立方式（界面已不暴露：固定走 dial，UE 注册成功后再呼叫）
# 2026-12-01 参考工具日志实证：GSM 的连接只能由 UE 侧 ATD112 建立
# （at*band=0 → atd112 → SYNC → CEST），仪表侧 MT 呼叫需 UE 自动接听，
# 模组不应答就停在 CONN 并在 10~15s 后回落 ON。故 dial 为默认；
# ATA 接听 / 不拨号 仅供改配置排查时使用。
GSM_CALL_MODES = (("dial", "ATD112 拨号"), ("answer", "ATA 接听"), ("none", "不拨号"))

# 本次小区内拨号成功的时刻（同一小区不重复拨号，见 gsm_call_setup 说明）。
# 用单元素 list 存：worker 线程写、界面线程只读，不需要 global 声明。
# 窗口取 1800s：常规挂机/等注册都覆盖得住；掉线的情况靠拨号前复查 PSW 兜底。
_GSM_CALL_OK_AT = [0.0]
GSM_CALL_HOLD_S = 1800.0


def gsm_call_command(cfg):
    """GSM 建呼叫要下发的单条 AT 指令：拨号（ATD112;）/ 接听（ATA）/ 空。

    正常配置来自 CONFIG_DEFAULTS，默认 dial = UE 主动 ATD112（参考工具实测
    唯一能进 CEST 的通路）。传空 cfg 时按 none 处理，避免误拨；
    none/answer 只作为现场排查兜底。
    """
    mode = str((cfg or {}).get("gsm_call_mode", "none") or "none").strip().lower()
    if mode == "dial":
        cmd = str((cfg or {}).get("gsm_call_dial_cmd") or "ATD112;").strip()
        # 语音拨号必须以 ';' 结尾，用户漏写时自动补（ATD112 不带分号是数据呼叫）
        if cmd.upper().startswith("ATD") and ";" not in cmd:
            cmd += ";"
        return cmd
    if mode == "answer":
        return str((cfg or {}).get("gsm_call_answer_cmd") or "ATA").strip()
    return ""


def gsm_call_setup(cfg, log=None, scpi=None):
    """GSM：UE 注册成功后由 DUT 侧建立呼叫（ATD112 拨号 / ATA 接听）。

    scpi 可传当前仪表连接：拨号成功后会复查一次 PSW 状态并记日志
    （AT 回 OK 但随后 NO CARRIER 的情况很常见，不复查就看不出问题）。

    GSM 的 TX 指标（功率/相差/频差/开关谱/调制谱）要在业务信道 TCH 上测：
    只有小区/驻留（ON/SYNC）时 UE 没有持续上行，MEV/BER 会一直返回无效值。
    这里在注册成功后补一条 AT 建呼叫；**唯一验证过的通路是 UE 侧 ATD112**
    （2026-12-01 参考工具日志：at*band=0 → atd112 → SYNC → CEST，工具全程只
    发 ACTion DISCONNECT，从不发 CONNECT），仪表侧 MT 呼叫只是没有 AT 口时的
    兜底。本步骤失败只记日志，不中止测量。

    主路径 = ATD112 主动拨号（2026-12-01 实机确认可进 TCH）。同一小区内
    只拨一次：初始化时 UE 已注册会拨一次，紧接着点【开始测试】_wait_ue_ready
    还会再调一次，语音通话中重复 ATD112 往往回 ERROR 甚至把已建呼叫打掉。
    换频段重建小区时由 _retune_cell_multirat() 复位标记（呼叫必然断开）。
    """
    if RAT is None or RAT.key != "GSM":
        return False
    cmd = gsm_call_command(cfg)
    if not cmd:
        return False
    if cmd.upper().startswith("ATD"):
        held = time.time() - _GSM_CALL_OK_AT[0]
        if held < GSM_CALL_HOLD_S:
            # 有 scpi 就复查一次 PSW：仍在 CEST/CONN 说明呼叫没掉，确实不用重拨；
            # 状态回落到 ATT/ON（中途掉线）则必须重拨，否则 TX 指标一路无效值。
            alive = None                     # None = 没查/查询失败
            if scpi is not None:
                try:
                    alive = (scpi.query(conn_query(), timeout=2.0,
                                        expect=RE_PSW) or "").strip()
                except Exception:
                    alive = None
            if alive is None or conn_ready(alive):
                if log:
                    log("[GSM呼叫] 本小区内已在 %.0fs 前拨号成功（当前 %s），跳过重复 %s"
                        % (held, alive or "未查询", cmd))
                return True
            if log:
                log("[GSM呼叫] 上次拨号后连接状态已回落（%s），重新拨号 %s"
                    % (alive or "?", cmd))
    port = _at_port_for(cfg)
    if not port:
        if log:
            log("[GSM呼叫] 未配置/未探测到 AT 口，跳过 %s 建呼叫（GSM 的连接必须"
                "由 UE 侧 ATD112 建立；没有 AT 口只能退回仪表 MT 呼叫，模组不自动"
                "接听时就会停在 CONN，10~15s 后回落 ON）" % cmd)
        return False
    if at_breaker_open():
        if log:
            log("[GSM呼叫] AT 口已熔断（连续零回显），跳过 %s" % cmd)
        return False
    if log:
        log("[GSM呼叫] 下发 %s 建立业务信道（口 %s；拨号时机由调用方按小区/"
            "冷启动阶段把握）" % (cmd, port))
    ok = False
    if _AT_SER_LOCK.acquire(timeout=8):
        try:
            # ATD 会先回 OK，建呼叫结果（CONNECT/NO CARRIER）随后异步回来，
            # 这里只等第一条 OK，不阻塞测量（wait_one 给足拨号建立时间）
            ok = at_send_sequence(port, [cmd], log, tag="GSM呼叫", wait_one=15.0)
        finally:
            _AT_SER_LOCK.release()
    elif log:
        log("[GSM呼叫] AT 口被占用超过 8s，跳过本次建呼叫")
    if ok and cmd.upper().startswith("ATD"):
        # 记下拨号时刻：同小区内后续调用（初始化后紧接着开测）不再重复拨号
        _GSM_CALL_OK_AT[0] = time.time()
        if scpi is not None:
            # AT 回 OK 不等于呼叫已建立（可能随后 NO CARRIER）：复查一次 PSW，
            # 状态不对只在日志点名，不中止测量（失败仍由指标自身表现为无效值）。
            try:
                st = (scpi.query(conn_query(), timeout=2.0,
                                 expect=RE_PSW) or "").strip()
            except Exception:
                st = ""
            if log:
                # 刚拨号时 CS 还停在 ON 是正常的（参考工具实测 ON→LUPD→SYNC→
                # CONN→CEST 约 5s）。这里只记即时值，不做「没建立」的判断——
                # 否则日志里会出现吓人的告警，而 5s 后连接其实好好的
                # （17:49 那轮就打了「呼叫可能没建立」，实际 5.1s 后 CEST）。
                log("[GSM呼叫] 拨号后即时 CS=%s%s"
                    % (st or "?",
                       "" if conn_ready(st) else
                       "（刚拨号未到 CEST 属正常，建链需 3~6s，由状态跟踪确认）"))
    if log:
        log("[GSM呼叫] %s" % ("已送达 OK" if ok else
                             "未确认成功（继续测量；ATD112 已实机确认可用，"
                             "先查 AT 口/波特率，仍不行再试『ATA 接听』）"))
    return ok


# GSM 连接状态轨迹采样参数。
# 2026-12-01 16:35 事故：仪表 MT 呼叫 3s 返回 CONN（呼叫建立中），13s 后回落
# ON，旧代码只在 CONNECT 后查一次，日志只留「已注册 CONN」，看不出连接是何时、
# 怎么掉的。这里改成连续采样并记录每次状态变化。
GSM_CS_STABLE_S = 5.0     # 拿到 CEST 后继续观察多久，确认不是一闪而过


def gsm_conn_track(scpi, log=None, timeout=15.0, interval=0.5,
                   tag="[呼叫]", stable=GSM_CS_STABLE_S):
    """采样 GSM CS 状态并记录变化轨迹，到 CEST 后再观察 stable 秒确认稳定。

    返回 (ok, final_state)：
      ok=True  —— 已在 CEST 且 stable 秒内没回落（可以测 TX/BER）；
      ok=False —— 超时仍未到 CEST，或到过 CEST 又掉回 ON/REL（呼叫没保持住）。

    CONN 是「呼叫建立中」的过渡态，不等于 CEST：GSM 只有 CEST 才有业务信道，
    才能测 TX/灵敏度。
    """
    if scpi is None:
        # 没有仪表连接（自检/离线场景）：既查不到状态也等不到 CEST
        if log:
            log("%s 没有仪表连接，无法跟踪 CS 状态" % tag)
        return False, ""
    if RAT is None or RAT.key != "GSM":
        try:
            st = (scpi.query(conn_query(), timeout=2.0, expect=RE_PSW) or "").strip()
        except Exception:
            st = ""
        return conn_ready(st), st
    t0 = time.time()
    prev = None
    last = ""
    t_cest = None
    while time.time() - t0 < timeout:
        try:
            last = (scpi.query(conn_query(), timeout=2.0, expect=RE_PSW) or "").strip()
        except Exception:
            last = ""
        if last != prev:
            if log:
                log("%s %4.1fs  CS 状态: %s → %s"
                    % (tag, time.time() - t0, prev or "（起始）", last or "无响应"))
            prev = last
        if "CEST" in last.upper():
            if t_cest is None:
                t_cest = time.time()
            elif time.time() - t_cest >= stable:
                if log:
                    log("%s CEST 稳定 %.1fs，业务信道可用" % (tag, time.time() - t_cest))
                return True, last
        elif t_cest is not None:
            if log:
                log("%s CEST 只保持 %.1fs 就回落 %s —— 呼叫没保持住（GSM 侧链路或"
                    " UE 主动释放），TX/BER 会无效"
                    % (tag, time.time() - t_cest, last or "无响应"))
            return False, last
        time.sleep(max(0.1, interval))
    if t_cest is not None:
        return True, last
    if log:
        log("%s %.0fs 内未进入 CEST（当前 %s）—— 连接没建立起来"
            % (tag, timeout, last or "无响应"))
    return False, last


# --- GSM 一键建链：冷启动 → 锁 band → ATD112 → 等 CEST -----------------------
# 2026-12-01 厂商参考工具 ASRrun V2.0.8 两份日志（16:06:54 TX / 15:59:20 灵敏度）
# 实测的建链时序，每建一次 GSM 小区都完整走一遍：
#   小区 ON,ADJ（16:07:24.6）→ AT+CFUN=0（24.7）→ 4s → AT+CFUN=1（28.7）
#   → 等 +CPIN: READY / +ICCID（31.0）→ at*band=0（32.7）→ ATD112;（35.0）
#   → CS=SYNC（38.2）→ CS=CEST（41.3），小区 ON,ADJ 到 CEST 共 16.7s。
# 旧流程只发了 at_lock_gsm 的 AT*BAND=0，没有冷启动、也没有真正拨号，
# 结果模组带着上一轮制式缓存不去搜 GSM，仪表侧永远停在 ON，日志一片空白。
GSM_COLD_OFF_S = 4.0     # CFUN=0 后等多久（参考工具 4.0s）
GSM_COLD_READY_S = 8.0   # CFUN=1 后等 +CPIN: READY 的上限（参考工具 2.3s 就到）
GSM_CEST_WAIT_S = 25.0   # 拨号后等 CEST 的上限（参考工具 6s 到 CEST，留余量）


def gsm_cold_start_at(port, log=None, off_s=GSM_COLD_OFF_S,
                      ready_s=GSM_COLD_READY_S, tag="[GSM冷启]"):
    """AT+CFUN=0 → 等 off_s → AT+CFUN=1 → 等 +CPIN: READY（最多 ready_s）。

    不冷启动时模组会带着上一轮的制式/频段缓存扫网，仪表侧只看得到小区
    ON,ADJ，UE 永远不 SYNC。返回 True 表示 CFUN=1 已送达（READY 没来也继续，
    部分模组 CFUN 后不主动报 CPIN）。tag 按调用制式传，避免 LTE/WCDMA 流程
    里出现误导性的 [GSM冷启] 标签。
    """
    if not serial or not port:
        return False
    if at_breaker_open():
        if log:
            log("%s AT 口已熔断（连续零回显），跳过 CFUN 冷启动" % tag)
        return False
    ser = None
    any_resp = [False]
    _skip = False
    try:
        for attempt in range(2):
            try:
                ser = serial.Serial(port, AT_PORT_BAUD, timeout=1.0)
                break
            except Exception as e:
                if log:
                    log("%s %s 打不开: %s" % (tag, port, e))
                if attempt == 1:
                    return False
                time.sleep(0.8)
        ser.dtr = True
        ser.rts = True   # 部分模组 DTR 未置位不响应 AT
        time.sleep(0.3)

        detach_seen = [False]

        def put(cmd, wait=8.0, want_ready=False, track_detach=False):
            """下发一条并读回显；want_ready 时等到 +CPIN: READY 或超时。

            track_detach: CFUN=0 时顺带记录模组脱网 URC
            （+CGEV: ME DETACH / *RADIOPOWER: 0 / NW DEACT），仅用于日志诊断。
            注意：URC 早到不代表协议栈已清理（19:09 实证 0.8s 提前结束导致
            UE 扫网卡 SIGN/ON 25s），固定等待仍须等满 off_s。
            """
            ser.reset_input_buffer()
            ser.write((cmd + "\r\n").encode())
            if log:
                log("%s %s > %s" % (tag, port, cmd))
            deadline = time.time() + wait
            got_ready = False
            seen_ok = False
            while time.time() < deadline:
                _raise_if_stopped()
                data = ser.readline()
                if not data:
                    continue
                line = data.decode(errors="replace").strip()
                if not line:
                    continue
                any_resp[0] = True
                if log:
                    log("%s %s < %s" % (tag, port, line))
                _u = line.upper()
                if track_detach and ("ME DETACH" in _u
                                     or "RADIOPOWER: 0" in _u
                                     or "NW DEACT" in _u):
                    detach_seen[0] = True
                if "READY" in _u and ("CPIN" in _u or "SIM" in _u):
                    got_ready = True
                if line in ("OK", "ERROR") or line.startswith("+CME ERROR"):
                    seen_ok = True
                    if not want_ready:
                        # OK 先到、脱网 URC 后到的模组：再读一小段补齐证据。
                        # 常见模组 URC 在 OK 之前已上报（detach_seen 已 True），
                        # 此时循环不进入，不增加任何等待。
                        _tail = time.time() + 0.3
                        while track_detach and not detach_seen[0] and time.time() < _tail:
                            _d = ser.readline()
                            if not _d:
                                continue
                            _l = _d.decode(errors="replace").strip().upper()
                            if ("ME DETACH" in _l or "RADIOPOWER: 0" in _l
                                    or "NW DEACT" in _l):
                                detach_seen[0] = True
                        break
                    # CFUN=1 的 OK 先回来，READY 随后异步到：再给它 4s 收尾
                    deadline = min(deadline, time.time() + 4.0)
                if got_ready:
                    break
            return got_ready, seen_ok

        put("AT+CFUN=0", track_detach=True)
        _raise_if_stopped()
        # CFUN=0 后必须等满 off_s（默认 4s）让协议栈彻底清理。2026-12-03
        # 19:09 真机回退实证：模组 1s 内就上报 ME DETACH/*RADIOPOWER: 0，
        # 但只等 0.8s 就 CFUN=1，UE 扫网卡在 SIGN/ON 25s + ATT 15s（初始化
        # 51s 且只到 ATT）；18:49 旧版等满 4s，同一模组 2s 内进 CEST（10s 完成）。
        # URC 只代表模组侧脱网，不代表协议栈已清理可重新干净附着，故不再据此提前。
        _off_wait = max(0.0, float(off_s))
        if log:
            log("%s 等 %.1fs 让模组彻底脱网（CFUN=0%s）"
                % (tag, _off_wait, "，已见 DETACH，仍等满供协议栈清理"
                   if detach_seen[0] else ""))
        time.sleep(_off_wait)
        _raise_if_stopped()
        ready, seen_ok = put("AT+CFUN=1", wait=max(3.0, float(ready_s)),
                             want_ready=True)
        if log:
            log("%s %s" % (
                tag,
                "模组已回 +CPIN: READY（协议栈重启完成）" if ready else
                ("CFUN=1 已收到 OK，未见 +CPIN: READY（继续按已重启处理）"
                 if seen_ok else "CFUN=1 无回显")))
        return bool(seen_ok)
    except RunStopped:
        _skip = True
        raise
    except Exception as e:
        if log:
            log("%s 异常: %s %s" % (tag, type(e).__name__, e))
        return False
    finally:
        if not _skip:
            _at_note_result(port, any_resp[0], log)
        if ser is not None:
            try:
                ser.close()
            except Exception:
                pass


GSM_CAMP_WAIT_S = 35.0   # 拨号前等模组驻留到新小区的上限（DCS/PCS 扫网更慢）


def gsm_wait_camped(port, log=None, timeout=GSM_CAMP_WAIT_S, tag="[呼叫]",
                    poll=1.2):
    """拨号前确认模组真的驻留到仪表小区：AT+CREG? 的 stat=1/5，或 AT+CSQ 有 RSSI。

    2026-12-03 09:28 换到 DCS1800 时 ATD112; 回了 OK，但仪表侧 CS 一直 ON、
    连 LUPD 都没出现——模组 CFUN=1 后要从 850 起逐段扫网，1800 排在第 3 段，
    3s 内根本扫不到，呼叫被模组静默丢弃（12/2 同样时序能过，纯属扫网快慢的
    运气）。换频段后按"驻留/看到信号"来放行，比固定等 2s 可靠得多。
    返回 (camped, detail, rssi, csq_ok)：
      rssi   —— 全程见到的最好 RSSI（None = 一直 99/无）；
      csq_ok —— 模组是否真的答过 +CSQ（False 表示不支持，不能据此判"无信号"）。
    """
    if not port:
        return False, "未配置 AT 口", None, False
    if not serial:
        return False, "无 pyserial（AT 控制不可用）", None, False
    if at_breaker_open():
        return False, "AT 口已熔断", None, False
    ser = None
    any_resp = [False]
    _skip = False
    try:
        for attempt in range(2):
            try:
                ser = serial.Serial(port, AT_PORT_BAUD, timeout=1.0)
                break
            except Exception as e:
                if attempt == 1:
                    if log:
                        log("%s 驻留确认：%s 打不开（%s）" % (tag, port, e))
                    return False, "串口打不开", None, False
                time.sleep(0.6)
        ser.dtr = True
        ser.rts = True   # 部分模组 DTR 未置位不响应 AT
        time.sleep(0.2)

        def ask(cmd, wait):
            """下发一条查询，返回该窗口内读到的所有行。"""
            ser.reset_input_buffer()
            ser.write((cmd + "\r\n").encode())
            out, dl = [], time.time() + wait
            while time.time() < dl:
                _raise_if_stopped()
                data = ser.readline()
                if not data:
                    continue
                line = data.decode(errors="replace").strip()
                if not line:
                    continue
                any_resp[0] = True
                out.append(line)
                if line in ("OK", "ERROR") or line.startswith("+CME ERROR"):
                    break
            return out

        t0 = time.time()
        creg_line, csq_line = "", ""
        best, csq_ok = None, False
        nxt_log = t0 + 5.0
        while time.time() - t0 < timeout:
            _raise_if_stopped()
            stat = None
            for line in ask("AT+CREG?", poll):
                if line.upper().startswith("+CREG:"):
                    seg = [p.strip() for p in line.split(":", 1)[1].split(",")]
                    if seg:
                        # 查询形式 +CREG: <n>,<stat>；URC 形式 +CREG: <stat>
                        stat = seg[1] if len(seg) >= 2 else seg[0]
                    creg_line = line
            if stat in ("1", "5"):
                return True, creg_line + "（已注册）", best, True
            rssi = None
            for line in ask("AT+CSQ", poll):
                if line.upper().startswith("+CSQ:"):
                    try:
                        rssi = int(line.split(":", 1)[1].split(",")[0].strip())
                    except Exception:
                        rssi = None
                    if rssi is not None:
                        csq_ok = True
                        csq_line = line
            # 没有注册态但有可用 RSSI（0~31，99=未知）：说明已经解到 BCCH，
            # 足够发起呼叫；比一味等到 +CREG: 1 省时间，也不至于空等 35s。
            if rssi is not None and 0 <= rssi <= 31:
                best = rssi if best is None else max(best, rssi)
                return True, csq_line + "（已解到小区信号）", best, csq_ok
            if log and time.time() >= nxt_log:
                log("%s 驻留确认：等待模组驻留（%s / %s，已等 %.0fs）"
                    % (tag, creg_line or "+CREG 无回显", csq_line or "+CSQ 无回显",
                       time.time() - t0))
                nxt_log = time.time() + 8.0
        # 超时：把现场证据一次打全（RSSI/运营商/锁网），便于区分"没扫到"
        # 与"扫到了但不注册"——后者要看 SIM / 网络参数，前者查射频链路。
        _diag = []
        for _c in ("AT+CSQ", "AT+COPS?", "AT*BAND?"):
            for _ln in ask(_c, 1.2):
                if _ln in ("OK", "ERROR") or _ln.startswith("+CME ERROR"):
                    continue
                if _ln.upper().startswith("+CSQ:") or _ln.startswith("+COPS:"):
                    _diag.append(_ln)
                elif _ln not in ("OK",) and "BAND" in _ln.upper():
                    _diag.append("%s -> %s" % (_c, _ln))
        if log and _diag:
            log("%s 驻留确认诊断：%s" % (tag, "；".join(_diag)))
        return (False, "超时(%s / %s)" % (creg_line or "+CREG 无回显",
                                          csq_line or "+CSQ 无回显"), best, csq_ok)
    except RunStopped:
        _skip = True
        raise
    except Exception as e:
        if log:
            log("%s 驻留确认异常: %s %s" % (tag, type(e).__name__, e))
        return False, "异常(%s)" % type(e).__name__, None, False
    finally:
        if not _skip:
            _at_note_result(port, any_resp[0], log)
        if ser is not None:
            try:
                ser.close()
            except Exception:
                pass


def gsm_connect_flow(cfg, scpi=None, log=None, cold_start=True, tag="[呼叫]",
                     cest_wait=GSM_CEST_WAIT_S):
    """GSM 一条龙建链：冷启动 → 锁 band → ATD112 → 等 CEST。

    返回 (ok, state)：
      ok=True  —— 已到 CEST 且保持稳定，可以测 TX/BER；
      ok=False —— 某一步没成功，state 为最后看到的 CS 状态；
      state 为 None —— 根本没有可用 AT 口（走不了这条路，调用方走 MT 兜底）。

    cold_start=True 只在「新建小区」时用（约 +12s），组合内掉线重连传 False。
    """
    if RAT is None or RAT.key != "GSM":
        return True, ""
    port = _at_port_for(cfg)
    if not port:
        if log:
            log("%s 无可用 AT 口：GSM 的连接只能由 UE 侧 ATD112 建立，"
                "请在【AT 口】里选中模组串口" % tag)
        return False, None
    if at_breaker_open():
        if log:
            log("%s AT 口已熔断（连续零回显），跳过 GSM 建链" % tag)
        return False, None
    t0 = time.time()
    if cold_start:
        if log:
            log("%s ① 冷启动模组：AT+CFUN=0 → %.0fs → AT+CFUN=1 → 等 +CPIN: READY"
                "（参考工具每建一次小区都做；不做时模组带着旧制式缓存不搜 GSM）"
                % (tag, GSM_COLD_OFF_S))
        if _AT_SER_LOCK.acquire(timeout=10):
            try:
                gsm_cold_start_at(port, log)
            finally:
                _AT_SER_LOCK.release()
        else:
            if log:
                log("%s AT 口被占用超过 10s，跳过冷启动" % tag)
        _raise_if_stopped()
    # ② 冷启动会把模组复位回默认制式，band 锁必须重发一次
    _lock = _split_at_cmds(rat_at_lock_cmd(cfg))
    if _lock:
        at_send_sequence(port, _lock, log, tag="GSM锁网", wait_one=6.0)
    # 冷启动后旧呼叫必然已断：清掉「本小区已拨号」标记，否则会被跳过
    _GSM_CALL_OK_AT[0] = 0.0
    # ③ 驻留确认：原来固定等 2s 就拨号，DCS/PCS 换频段后扫网慢，ATD 会打空
    _camped, _cdetail, _rssi, _csq_ok = gsm_wait_camped(port, log, tag=tag)
    if log:
        log("%s ③ 驻留确认：%s（%s）"
            % (tag, "模组已驻留新小区" if _camped else "未确认驻留",
               _cdetail))
    if (not _camped) and _csq_ok and _rssi is None:
        # 全程 CREG 都是 0,0、CSQ 又一直 99 = 模组在这个频段上根本没解到小区。
        # 09:37 DCS1800 / 09:39 PCS1900 都是这样，再拨号只会白等一次 CEST 窗口。
        if log:
            log("%s 该频段收不到小区（+CREG 无注册、AT+CSQ 无 RSSI）——"
                "仪表侧小区已 ON,ADJ，问题在射频链路或 DUT 天线：\n"
                "  ① RF 线缆/衰减器/合路器是否只通低频（1.8/1.9GHz 被挡）；\n"
                "  ② DUT 天线口是否接在该频段可用的那一路；\n"
                "  ③ 换 GSM850/900 复测：低段正常而 1.8/1.9G 全无 ⇒ 链路/天线问题；\n"
                "  ④ 12/2 同配置同命令 DCS1800 是通的，说明变化出在最近这一两天。"
                % tag)
        return False, "无信号（该频段收不到小区）"
    time.sleep(0.4)
    _raise_if_stopped()
    cmd = gsm_call_command(cfg)
    if cmd:
        if log:
            log("%s ④ UE 侧拨号 %s（AT 口 %s）" % (tag, cmd, port))
        gsm_call_setup(cfg, log, scpi)
    elif log:
        log("%s ④ gsm_call_mode=%s，不拨号" % (tag, cfg.get("gsm_call_mode")))
    ok, st = gsm_conn_track(scpi, log, timeout=cest_wait, interval=0.5, tag=tag)
    # 首次拨号常落在「CFUN=1 刚回 +CPIN: READY、模组还没扫到新小区」的时刻：
    # ATD 照样回 OK，但呼叫被模组丢弃，于是一直停在 ON（真机 2026-12-03 09:02
    # 换到 E-GSM900 CH975 就是这样，25s 白等后 44s 判失败，接着 TX 全 INV 中止）。
    # 换频段后模组重扫网，给它一次重拨就能救回来，代价只有一个 CEST 等待窗。
    if (not ok) and cmd and not at_breaker_open() and cest_wait >= 10:
        if log:
            log("%s 首次拨号 %.0fs 未到 CEST（CS=%s）——模组换频段后可能还没扫到"
                "小区，挂断后重拨一次" % (tag, cest_wait, st or "无响应"))
        # 先挂断：上一次 ATD 虽回 OK，模组内部可能还挂着"呼叫建立中"，
        # 不清掉直接重拨同样打空（2026-12-03 09:29 DCS1800 就是这样）。
        at_send_sequence(port, ["ATH"], log, tag="GSM挂断", wait_one=5.0)
        _raise_if_stopped()
        _c2, _d2, _r2, _q2 = gsm_wait_camped(port, log, timeout=15.0,
                                             tag=tag + " 重拨")
        if log:
            log("%s 重拨前驻留确认：%s（%s）"
                % (tag, "已驻留" if _c2 else "未确认", _d2))
        gsm_call_setup(cfg, log, scpi)
        _ok2, _st2 = gsm_conn_track(scpi, log,
                                    timeout=max(15.0, cest_wait * 0.7),
                                    interval=0.5, tag=tag + " 重拨")
        if log:
            log("%s 重拨结果：%s（CS=%s）"
                % (tag, "已建立业务信道" if _ok2 else "仍未建立",
                   _st2 or "无响应"))
        ok, st = _ok2, _st2
    if log:
        log("%s %s（全程 %.1fs，最终 CS=%s）"
            % (tag, "业务信道已建立" if ok else "未建立业务信道",
               time.time() - t0, st or "无响应"))
    return ok, st


def at_cfun_recover(port, log=None, settle=2.0):
    """下发 AT+CFUN=0 → settle → AT+CFUN=1，强制模组重启协议栈重搜网。

    强信号小区已在网侧就绪，CFUN=1 后 UE 全网扫频会立即注册到仪表小区，
    比被动等自主重选快且确定。单条失败不中断（CFUN=0 失败时 CFUN=1 仍可能
    救活）。返回 True=CFUN=1 已送达（收到 OK），False=未生效。
    """
    ser = None
    any_resp = [False]    # 用 list 让内层 one() 能写（熔断判据：整次会话有无回显）
    _skip_note = False    # 用户中断不参与熔断计数
    try:
        if at_breaker_open():
            if log:
                log("[AT恢复] AT 口已熔断（连续零回显），跳过 CFUN 恢复 → 直接重建小区")
            return False
        for attempt in range(2):
            try:
                ser = serial.Serial(port, AT_PORT_BAUD, timeout=1.0)
                break
            except Exception as e:
                if log:
                    log("[AT恢复] %s 打不开: %s" % (port, e))
                if attempt == 1:
                    # 同 at_send_sequence：miss 只由 finally 记一次，否则一次
                    # 打不开就双计、直接触发熔断
                    return False
                time.sleep(0.8)
        ser.dtr = True
        ser.rts = True   # 确保唤醒（部分模组 DTR 未置位不响应 AT）
        time.sleep(0.3)

        def one(cmd, wait=8.0):
            ser.reset_input_buffer()
            ser.write((cmd + "\r\n").encode())
            t0 = time.time()
            got = ""
            while time.time() - t0 < wait:
                # 用户点了【暂停】/【停止】：立刻中断串口等待（最多省 10s），
                # RunStopped 原样往上抛，由 _measure_worker 走统一中断收尾。
                _raise_if_stopped()
                data = ser.readline()
                if not data:
                    continue
                line = data.decode(errors="replace").strip()
                if line:
                    any_resp[0] = True
                    if log:
                        log("[AT恢复] %s < %s" % (port, line))
                    got += line
                    if line in ("OK", "ERROR") or line.startswith("+CME ERROR"):
                        break
            return "OK" in got

        if log:
            log("[AT恢复] %s > AT+CFUN=0（关RF，UE 脱网）" % port)
        one("AT+CFUN=0")
        _raise_if_stopped()
        time.sleep(settle)
        _raise_if_stopped()
        if log:
            log("[AT恢复] %s > AT+CFUN=1（重启协议栈，重搜网注册仪表小区）" % port)
        return one("AT+CFUN=1", wait=10.0)
    except RunStopped:
        # 用户主动暂停/停止 ≠ AT 恢复失败：不能被下面的通用 except 吞成
        # False（否则调用方会当成"AT 没救回来"继续重建小区，白跑 20s）。
        # 同理不参与熔断计数（CFUN=0 之后、还没读到回显就暂停时 any_resp 仍是 False）
        _skip_note = True
        raise
    except Exception as e:
        if log:
            log("[AT恢复] 异常: %s %s" % (type(e).__name__, e))
        return False
    finally:
        if not _skip_note:
            _at_note_result(port, any_resp[0], log)
        if ser is not None:
            try:
                ser.close()
            except Exception:
                pass


def at_recover_ue(scpi, cfg, log=None):
    """掉线后用 AT CFUN 强制 UE 重注册；成功返回注册态字符串，失败返回 None。

    流程：CFUN=0→1 → 等待回网（cfg["at_recover_wait"]，默认 60s；SIGN→ON
    抖动 3 轮即提前判负）→
    若只到 ATT（注册未连接）补 ACT CONN 进 CEST（TX 测量需要连接态）。
    失败时调用方回退原有重建小区路径，行为不劣化。
    """
    port = _at_recovery_port(cfg)
    if not port:
        return None
    if at_breaker_open():
        if log:
            log("[AT恢复] AT 口已熔断（连续零回显），跳过 AT 恢复 → 回退重建小区")
        return None
    if log:
        log("[AT恢复] 用 AT 口 %s 强制 UE 重注册（CFUN=0→1，替代被动等待）" % port)
    ok = False
    if _AT_SER_LOCK.acquire(timeout=5):
        try:
            ok = at_cfun_recover(port, log)
        finally:
            _AT_SER_LOCK.release()
    if not ok:
        if log:
            log("[AT恢复] CFUN 序列未送达，放弃 AT 恢复（回退重建小区）")
        return None
    try:
        _w = float((cfg or {}).get("at_recover_wait", 60) or 60)
    except (TypeError, ValueError):
        _w = 60.0
    _w = max(5.0, min(120.0, _w))
    # 自定义轮询（替代 wait_for）：除超时外，检测 UE 反复附着失败（SIGN→ON
    # 抖动 ≥3 轮）提前判负回退重建——真机 180539.log 组合 3：CFUN=1 后 UE 在
    # ON/SIGN 间抖动 30s 始终没到 ATT，重建小区反而 9s 恢复，死等只是浪费。
    deadline = time.time() + _w
    st = ""
    _flaps = 0
    _seen_sign = False
    while time.time() < deadline:
        # 等回网最长 60~120s（at_recover_wait）：点【暂停】/【停止】必须能立刻
        # 退出，不必等满整个窗口——否则用户以为按钮失灵又会去强关工具。
        _raise_if_stopped()
        try:
            st = scpi.query(conn_query(), timeout=2.0, expect=RE_PSW) or ""
        except ScpiDisconnected:
            # 链路已断：再等下去只是把 60~120s 的窗口耗满，立刻上抛
            if log:
                log("[AT恢复] 连接已断开，停止等待回网")
            raise
        except Exception:
            st = ""
        if log:
            log("[轮询] %s -> %s" % (conn_query(), st))
        if conn_ready(st):
            break
        _su = (st or "").strip().upper()
        if _su == "SIGN":
            _seen_sign = True
        elif _su == "ON" and _seen_sign:
            _flaps += 1
            _seen_sign = False
            if _flaps >= 3:
                if log:
                    log("[AT恢复] UE 已 %d 次附着尝试失败（SIGN→ON 抖动），"
                        "提前放弃等待 → 回退重建小区" % _flaps)
                break
        time.sleep(0.5)
    if not conn_ready(st):
        if log:
            log("[AT恢复] CFUN=1 后未回网（PSW=%s，%.0fs 窗口）→ 回退重建小区"
                % ((st or "").strip() or "无响应", _w))
        return None
    # 只在 LTE/WCDMA 补 ATT→CEST：GSM 的 CS 连接必须由 UE 侧 ATD112 建立，
    # 由开测前的 _ensure_gsm_call() 负责；这里发仪表 MT 只会留下 CONN 假象。
    if "CEST" not in (st or "").upper() and (RAT is None or RAT.key != "GSM"):
        _act = ("CALL:LTE:SIGN:PSW:ACT CONN" if RAT is None
                else RAT.conn_action_cmd())
        scpi.write(_act)
        if log:
            log("[SCPI] %s（ATT→CEST 建立连接）" % _act)
        ok3, st = wait_for(scpi, conn_query(), conn_ready,
                           8.0, 0.5, log, query_timeout=2.0, expect=RE_PSW)
        if not ok3:
            st = "ATT"   # 已注册即可继续，测前复查仍有保护
    if log:
        log("[AT恢复] UE 已重注册（%s）" % st)
    return st


def ensure_registered(scpi, log=None, timeout=8.0, interval=0.5, cfg=None):
    """每个组合测量前复查 UE 是否仍处于注册/连接态。

    关键：测量循环里每个组合都会重新配置 BAND/带宽/CHAN:DL，这些信令小区
    参数的切换可能使已注册的 UE 掉线。若不复查就直接测，会得到一堆 INV
    无效值还跑完全部组合（"没注册就测试了"）。
      - 已注册：立即返回，零额外开销；
      - 未注册：在 timeout 内等待 UE 重新注册；
      - 超时仍未注册：抛 ScpiError 中止整个测量，不产出无效数据/空报告。
    """
    st = ""
    try:
        st = scpi.query(conn_query(), expect=RE_PSW)
    except Exception as exc:
        if log:
            log("[注册复查] 状态查询异常: %s" % exc)
        st = ""
    if conn_ready(st):
        # WCDMA 切信道后 CSW 常停在 REG/PAG（conn_ready 放行）但没建 DCH，
        # 直接测 TX 会 Reliability=4 Underdriven（CMW 看不到上行发射）。
        # 与 GSM 分支并列：REG/PAG → 补 ACT CONN 升 CEST。
        if (RAT is not None and RAT.key == "WCDMA"
                and "CEST" not in str(st).upper()
                and "CONN" not in str(st).upper()):
            if log:
                log("[注册复查] %s：WCDMA 已注册但未建链 → 补 ACT CONN 升 CEST"
                    % str(st).strip())
            # 切信道后 UE 重新搜网+RRC 建立可能需要更长时间（冷启动 7s，
            # 热切换偶发 10-15s），超时 15s 避免放行测 TX 得 Reliability=4。
            _st_up = ensure_connected(scpi, log, timeout=15.0)
            if _st_up and "CEST" in str(_st_up).upper():
                return _st_up
            # ACT CONN 超时 → UE RRC 建立失败（CSW 回到 REG/PAG）。
            # 参考工具 L161 实证：此时必须 CFUN=0→1 冷启动才能恢复。
            if log:
                log("[注册复查] ACT CONN 超时 → CFUN=0→1 冷启动兜底")
            try:
                scpi.send("AT+CFUN=0;")
                time.sleep(4.0)
                scpi.send("AT+CFUN=1;")
                # CFUN=1 后等 READY（最多 8s）
                for _ in range(16):
                    time.sleep(0.5)
                    try:
                        _cv = scpi.query("AT;")
                    except Exception:
                        break
                    if "OK" in str(_cv).upper():
                        break
                if log:
                    log("[注册复查] CFUN 重启完成，重新 ACT CONN")
                _st_up2 = ensure_connected(scpi, log, timeout=15.0)
                if _st_up2 and "CEST" in str(_st_up2).upper():
                    return _st_up2
            except Exception as _cf_e:
                if log:
                    log("[注册复查] CFUN 兜底异常: %s" % _cf_e)
        if log:
            log("[注册复查] %s：UE 已注册，允许测量" % st)
        return st
    # GSM：CEST 之外不会自己好——同小区换 TCH 会让 CS 连接被重配，必须重新
    # 建链。状态已掉到 ON（彻底脱离服务）时带冷启动，否则只锁 band + 拨号，
    # 省掉 12s。失败再走下面的短等待，仍不行由上层 _recover_wait_ue 兜底。
    if RAT is not None and RAT.key == "GSM":
        _cold = not conn_registered(st)
        if log:
            log("[注册复查] %s：GSM 无业务信道，%s推进到 CEST"
                % (st or "无响应", "冷启动+拨号" if _cold else "拨号"))
        try:
            _cs_ok, _cs_st = gsm_connect_flow(cfg, scpi, log, cold_start=_cold,
                                              tag="[注册复查]")
        except RunStopped:
            raise
        except Exception as _exc:
            _cs_ok, _cs_st = False, st
            if log:
                log("[注册复查] GSM 建链异常: %s" % _exc)
        if _cs_ok:
            if log:
                log("[注册复查] CEST：业务信道已建立，允许测量")
            return "CEST"
        st = _cs_st or st
    if log:
        log("[注册复查] %s：UE 未注册，等待重新注册（最多 %.0fs）..." % (st, timeout))
    ok, st = wait_for(scpi, conn_query(), conn_ready, timeout, interval, log,
                      expect=RE_PSW)
    if not ok:
        raise ScpiError(
            "组合测量前 UE 未注册到小区（PSW:STAT=%s）。\n"
            "切换频段/带宽/信道可能使 UE 掉线，测量已中止以避免产出无效数据。\n"
            "请确认：① DUT 在线且信号足够；② 切换参数后 UE 能自动重新注册；"
            "③ 必要时每个频点单独重新初始化。" % st)
    if log:
        log("[注册复查] %s：UE 已重新注册" % st)
    return st


def ensure_connected(scpi, log=None, timeout=8.0, level=None):
    """把已附着(ATT)的 UE 提升到连接态(CEST)，供 EBLer/灵敏度统计使用。

    背景：PSW=ATT 只代表 EPS 已附着，RRC 未必处于连接态；此时 UE 没有活动
    上行，EBLer 会返回 "19,INV,..."（整窗无块计数）。真机 2026-11-30 18:46
    那轮 B38/B39/B40/B41 共 6 档属此类 —— UE 一直在网（PSW=ATT），却在 EBLer
    拿不到块；同一信道切到 Pmin（重设 TPC 功率档）后立刻正常，说明差的只是
    「连接态 / 上行激活」这一环，而不是链路或仪表坏了。

    ATT 时补发 CALL:PSW:ACT CONN 触发 RRC 建立并等到 CEST；已是 CEST 则零
    开销返回；CONNecting/SIGNaling 属过渡态，只等不重发；未注册（ON/OFF/DISC）
    直接返回原状态由调用方另行处理。
    level 非空时先把 RS EPRE 拉到该电平：弱信号（灵敏度拐点附近）下随机接入
    容易失败，调用方需要重试用强信号时可传 sens_start。
    返回最终 PSW 状态字符串（查询失败返回 ""）。
    """
    if level is not None:
        # 非 LTE 制式由驱动构造电平命令（CPICH/Cell Power）
        cmd = ("CONF:LTE:SIGN:DL:RSEPre:LEVel %.1f" % float(level)
               if RAT is None else
               RAT.bler_commands({"rat": RAT.key}, float(level))["set_level"])
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)
            log("[连接态] 升级连接态前先把下行电平拉回 %.1f dBm（弱信号下"
                "随机接入易失败）" % float(level))
    try:
        st = scpi.query(conn_query(), timeout=2.0, expect=RE_PSW) or ""
    except Exception:
        st = ""
    _su = str(st).strip().upper()
    if "CEST" in _su:
        if log:
            log("[连接态] UE 已处于 %s，无需升级" % _su)
        return st
    if "CONN" in _su or "SIGN" in _su:
        # CONNecting / SIGNaling 是「RRC 正在建立」的过渡态，不是已就绪：
        # 旧实现把 CONN 也当成「已连接」直接返回，调用方再判 "CEST" in st 为假，
        # 就记成「仍未进入连接态」并把整档灵敏度判空（其实再等 1~2s 就是 CEST）。
        # 这里既不发多余的 ACT CONN，也不提前返回，只等它自己走到 CEST。
        if log:
            log("[连接态] UE 正在建立连接（%s），等它进入 CEST（最多 %.0fs）"
                % (_su, timeout))
        ok, st = wait_for(scpi, conn_query(),
                          lambda s: "CEST" in (s or "").upper(), timeout, 0.5, log,
                          query_timeout=2.0, expect=RE_PSW)
        if log:
            log("[连接态] %s（%s）" % ("已进入连接态 CEST" if ok else "仍未进入连接态",
                                      str(st).strip() or "无响应"))
        return st
    if not conn_ready(st):
        if log:
            log("[连接态] UE 未注册（%s），无法直接升级连接态" % (_su or "无响应"))
        return st
    if RAT is None:
        _act = "CALL:LTE:SIGN:PSW:ACT CONN"
    else:
        # GSM 必须用 CS 域动作（参考工具实测 CSWitched:ACTion CONNECT），
        # 旧写法 CALL:GSM:SIGN:PSW:ACT CONN 在 GSM 语音场景下不生效。
        _fn = getattr(RAT, "conn_action_cmd", None)
        _act = _fn() if callable(_fn) else ("CALL:%s:PSW:ACT CONN" % RAT.sig_root)
    scpi.write(_act)
    if log:
        log("[SCPI] %s（ATT→CEST 建立连接，供接收机统计）" % _act)
    ok, st = wait_for(scpi, conn_query(),
                      lambda s: "CEST" in (s or "").upper(), timeout, 0.5, log,
                      query_timeout=2.0, expect=RE_PSW)
    if log:
        log("[连接态] %s（%s）" % ("已进入连接态 CEST" if ok else "仍未进入连接态",
                                  str(st).strip() or "无响应"))
    return st


def reconnect_after_styp(scpi, log=None, timeout=20.0, cfg=None, recovery_level=None,
                         retune_ctx=None):
    """切 STYP（RMC↔UDCH）后主动触发 UE 重新附着。

    真机 log（cmw500_20261123_093433）证明：切信道后 UE 仍 ATT，但随后切
    STYP UDCH 会从 ATT 掉到 ON，且纯被动等待不会自动重注册（与换频段掉线
    同理）。按手册连接建立顺序，掉线时主动 CALL:PSW:ACT CONN 重新触发附着，
    短查询超时轮询等 ATT/CEST；已注册则零开销返回。

    掉线重附着前必须先把 DL RS EPRE 拉回强信号：灵敏度扫描后电平停在
    -110~-125 dBm，UE 在弱信号下测不到小区、无法完成随机接入，此时直接发
    CALL:PSW:ACT CONN 会一直停在 ON 直到超时（124004.log 已证实）。恢复电平
    取 cfg["rsrp"]（初始化注册电平，默认 -85），等 UE 感知强信号后再附着。
    已注册时零开销返回、不碰电平——避免破坏正在进行的灵敏度扫描。

    快速升级策略（方案 A）：真机 144321.log 显示软掉线的 ACT CONN 在 1 秒内
    就进 CEST，硬掉线则 20 秒全程 PSW:STAT=ON。因此 ACT CONN 后先用
    cfg["attach_quick_timeout"]（默认 5s）短窗口判定，未进 ATT/CEST 且提供
    了 retune_ctx（{"band":..,"bw":..,"earfcn":..}）时直接调用 retune_cell
    重建小区，不再死等 timeout×2（该场景原耗时约 50s）。未提供 retune_ctx
    的调用点（apply_sens_rb 的 recheck）继续用满 timeout，总超时不变。

    cfg / recovery_level 为可选参数：apply_sens_rb 的 recheck 回调只传
    (scpi, log)，此时按默认 -85 恢复；显式传 cfg 时用其 rsrp。
    """
    # 信令根按制式取：本函数在 GSM/WCDMA 轮次同样会被调用（灵敏度收尾、Pmin
    # 档 TX 补测前复查），旧实现固定 "LTE:SIGN" → GSM 轮次发
    # `CONF:LTE:SIGN:DL:RSEPre:LEVel` / `CALL:LTE:SIGN:PSW:ACT CONN` 全被仪表
    # 拒绝（2026-12-01 17:07 log 17:18:24~17:18:30 实录 -141/-220），
    # 既救不回 UE 又白耗时间。
    p = RAT.sig_root if RAT is not None else "LTE:SIGN"

    def w(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    # 首次查询：容忍一次超时（仪表在切换弱信号后可能忙数秒不响应）。真机
    # 152654.log 组合 3 曾因单次查询超时得到空状态、被当掉线而白耗 18s 重建。
    # 用 wait_for 短窗口轮询，恢复即零开销返回，不会误判。
    _pre_ok, st = wait_for(scpi, conn_query(), conn_ready,
                           2.0, 0.5, log, query_timeout=2.0, expect=RE_PSW)
    if _pre_ok:
        if log:
            log("[STYP重连] %s：UE 已注册，无需重附着" % st)
        return st

    # 掉线：先拉回强信号（注册电平），让 UE 能检测小区并完成随机接入
    if recovery_level is None:
        try:
            recovery_level = float((cfg or {}).get("rsrp", -85) or -85)
        except (TypeError, ValueError):
            recovery_level = -85.0
    w(dl_level_cmd(cfg, recovery_level))
    if log:
        log("[重附着] 先把下行电平拉回强信号 %.1f dBm（注册电平），"
            "避免灵敏度弱信号下 UE 无法随机接入" % recovery_level)
    time.sleep(0.8)  # 让 UE 完成强信号小区检测/测量后再触发附着

    try:
        _quick = float((cfg or {}).get("attach_quick_timeout", 5) or 5)
    except (TypeError, ValueError):
        _quick = 5.0
    _quick = max(1.0, min(_quick, timeout))
    if RAT is not None and RAT.key == "GSM":
        # GSM 的 CS 连接只能由 UE 侧 ATD112 建立（参考工具两份日志实证）：
        # 仪表 MT CONNECT 要 UE 自动接听，模组不应答就停在 CONN 后回落 ON
        # （17:07 log 17:15:11 CONN → 17:15:17 ON）。走一键建链：冷启动 →
        # 锁 band → 拨号 → 逐条记 CS 轨迹，比 MT 呼叫快且可靠。
        if log:
            log("[重附着] %s：GSM 走 UE 侧 ATD112 建链（冷启动+锁band+拨号）" % st)
        _gok, _gst = gsm_connect_flow(cfg or {}, scpi, log, cold_start=True,
                                      tag="[重附着]")
        st = _gst or st
        ok = bool(_gok)
    else:
        if log:
            log("[STYP重连] %s：UE 掉线，主动触发呼叫重新附着" % st)
        _act_fn = getattr(RAT, "conn_action_cmd", None) if RAT is not None else None
        w(_act_fn() if callable(_act_fn) else "CALL:%s:PSW:ACT CONN" % p)
        ok, st = wait_for(scpi, conn_query(), conn_ready,
                          _quick, 0.5, log, query_timeout=2.0, expect=RE_PSW)
    if not ok and retune_ctx:
        # 硬掉线：短窗口内 PSW 一直 ON，软等待无意义。
        # 先试 AT CFUN=0→1 强制重注册（强信号小区已在网侧就绪，UE 全网扫频
        # 立即回网，比重建小区快）；AT 不可用/未生效再回退重建小区。
        _st_at = at_recover_ue(scpi, cfg, log) if cfg else None
        if _st_at:
            return _st_at
        if log:
            log("[重附着] ACT CONN %.1fs 内 PSW:STAT=%s 未进 ATT/CEST，"
                "判定硬掉线 → 直接重建小区（不再死等 %.0fs×2）" % (_quick, st, timeout))
        try:
            retune_cell(scpi, cfg or {}, retune_ctx.get("band"),
                        retune_ctx.get("bw"), retune_ctx.get("earfcn"), log)
            try:
                st = scpi.query(conn_query(), timeout=2.0, expect=RE_PSW)
            except Exception:
                st = "ATT"
            if log:
                log("[重附着] 重建小区后 UE 已恢复（%s）" % st)
            return st
        except Exception as exc:
            raise ScpiError("ACT CONN 与重建小区均未能恢复 UE 附着（%s）。" % exc)
    if not ok:
        # 未提供 retune_ctx（如切 STYP 软掉线）：补满剩余超时，总时长与旧版一致
        _remain = max(0.0, timeout - _quick)
        if _remain > 0:
            ok, st = wait_for(scpi, conn_query(), conn_ready,
                              _remain, 0.5, log, query_timeout=2.0, expect=RE_PSW)
    if not ok:
        raise ScpiError("切 STYP 后 UE 未重新注册（PSW:STAT=%s）。" % st)
    if log:
        log("[STYP重连] UE 已重新附着（%s）" % st)
    return st


# ----------------------------------------------------------------------------
# 换频段/带宽：快速直切（优先） + 失败回退重建小区
# ----------------------------------------------------------------------------


def _apply_cell_params(scpi, cfg, band, bw, earfcn, w, log=None, skip_band=False,
                       order=None, park_earfcn=None, dl_rmc=True, for_tx=False):
    """下发频段/带宽/信道 + 按新带宽重配 RMC RB + 损耗补偿（快切/重建共用）。

    损耗补偿：只走 FDC 表（按频点插值，覆盖全部信道）。EATT 保持 config.eatt 的
    固定值、不随信道改写——两条路径同时用会叠加成 2× 补偿。

    关键（真机 2026-11-23 19:20）：带宽切换后 RMC 必须按新带宽重配 DL/UL RB，
    否则小区是 15MHz(B150) 而 RMC 还是 N50(10MHz)，UE attach 时 DL SCH RB 与
    小区带宽不匹配 → 反复 SIGN 后放弃，永远不到 ATT。

    skip_band: 同频段热切带宽时跳过 BAND 写（写不写不影响仪表，跳过可减少
    连接态下的多余 CONF 写入；参考工具同频段热切只写 BANDwidth/RMC）。

    order: 写入顺序，默认 ("band","bw","chan","rmc","eatt")。热切带宽时由
    try_fast_retune 按带宽增大/减小方向重排（见其 docstring）——顺序错了
    会产生非法中间态（新带宽 + 旧信道越界 / 新带宽 + 旧 RMC RB 超限），
    仪表拒绝写入导致小区坏掉、UE 掉线（真机 191624.log 三次带宽切换实测）。

    park_earfcn: "park" 步骤写入的停靠信道（带宽增大方向先用中间信道停靠，
    见 try_fast_retune；None 或步骤未用到则不写）。

    dl_rmc: 是否重发 DL RMC（默认 True=重建小区路径必须重配）。连接态热切
    必须传 False —— 参考工具 2026-12-03-16-53-51 log 实证切 B150 全程只发
    UL RMC、DL 保持 N50 从不重发；重发 RMC:DL N75 + RBP:DL LOW 会把已建立的
    连接打断，UE 掉到 ATT→AT CFUN 重注册→上行调度反复重建→MaxPower 下瞬时
    功率过冲→CMW 前端 Overdriven→TX 全 INV（日志 17:52:41~17:53:43）。
    """
    p = "LTE:SIGN"

    def _band():
        if band and not skip_band:
            w("CONF:%s:BAND %s" % (p, band))

    def _bw():
        if bw:
            w("CONF:%s:CELL:BAND:DL %s" % (p, bw))

    def _chan():
        if earfcn is not None and int(earfcn) >= 0:
            w(build_channel_cmd(cfg, earfcn))
            # 显式写上行 EARFCN（参考工具做法）：B20 收发间隔仅 41 MHz，
            # 15MHz 低信道下行 791.0–806.0、上行 832.0–847.0 两边都压频段
            # 边界，不能把上行频率交给仪表默认推导。
            _ul = build_ul_chan_cmd(band, earfcn)
            if _ul:
                w(_ul)

    def _park():
        if park_earfcn is not None and int(park_earfcn) >= 0:
            w(build_channel_cmd(cfg, park_earfcn))
            _ul = build_ul_chan_cmd(band, park_earfcn)
            if _ul:
                w(_ul)

    def _rmc():
        if bw:
            _rb = int(BW_TO_MHZ.get(bw, 10) * 5)
            if bw == "B014":
                _rb = 6
            _dl_mod = (cfg.get("dl_mod") or "QPSK")
            if dl_rmc:
                # 重建小区路径：DL RMC 必须按新带宽重配（UE 要重新 attach
                # 解析 DL SCH，RB 与带宽不匹配会永远到不了 ATT）。
                for _cmd in build_dl_rmc_commands(cfg, "N%d" % _rb, _dl_mod):
                    w(_cmd)
            elif log:
                log("[RMC] 连接态热切：DL RMC 保持现值不重发（参考工具模式，"
                    "避免打断上行调度），仅重配 UL RMC")
            # UL 按 ul_cfg 的 LCRB@RBstart 下发（参考工具模式）：RBstart>0 时
            # N 与 start 必须配套，不能沿用满 RB N%d + LOW。
            # for_tx=True（TX 段）改走满 RB：TX 指标按 36.521-1 §6 就该满 RB，
            # 部分分配只属于 §7 灵敏度口径，混用会把 15MHz 的 PSD 顶高 5.7 dB。
            _ul_cmd, _rbp_cmd = ul_rmc_ul_cmds(band, bw, full_rb=_rb,
                                               for_tx=for_tx)
            w(_ul_cmd)
            w(_rbp_cmd)

    def _eatt():
        # 损耗补偿统一由 FDC 表完成（频率相关、按频点插值、覆盖全部信道）。
        # EATT 只保留 config.eatt 的固定值（初始化时已下发），不再按信道改写，
        # 否则与 FDC 叠加成 2× 补偿（真机日志 20261126_142425 实测两处都在生效）。
        if not log:
            return
        _mhz = earfcn_to_dl_center_mhz(band, earfcn)
        _loss = lookup_loss_mhz(cfg, _mhz) if _mhz else None
        if _loss:
            log("[FDC] DL=%.1f MHz → 损耗 %s dB（由 FDC 表补偿，EATT 不再叠加）"
                % (_mhz, _fmt_db(_loss)))

    _steps = {"band": _band, "bw": _bw, "chan": _chan, "park": _park,
              "rmc": _rmc, "eatt": _eatt}
    for _name in (order or ("band", "bw", "chan", "rmc", "eatt")):
        _steps[_name]()


def _band_mid_earfcn(band, bw):
    """某频段指定带宽的中间信道 EARFCN（信道表缺失/频段未知返回 None）。

    中信道由频段范围居中内缩算出，跨带宽恒为频段中心（B5=2525、B2=900），
    故旧带宽的中信道在新带宽下同样合法（区间嵌套），可作带宽切换的停靠点。
    """
    try:
        for _pos, _e in band_channels(band, bw):
            if _pos == "中":
                return int(_e)
    except Exception:
        pass
    return None


def try_fast_retune(scpi, cfg, band, bw, earfcn, log=None, last_cell=None,
                    for_tx=False):
    """频段/带宽切换的快速路径：强信号下连接态热改参数（不重启小区）。

    参考工具 log（2026-11-24-10-14-00_18340）决定性证据：连接态（CEST）下
    热写 CELL:BANDwidth:DL + RMC:UL（B100↔B030↔B050 双向 7 次），UE 全程
    保持 CEST 不掉线，热切后测量直接出有效值——参考工具换带宽后从不重发
    CELL ON（log 里唯一一次 CELL ON 是开小区的第一次 OFF→ON）。对已 ON
    小区重发 CELL ON 会触发小区整机重启：仪表 RF 全重调（查询黑洞 ~20s）
    + UE 强制掉线 + 重新注册，整条恢复链 50~60s（真机 191624.log 三次带宽
    切换实测，其中 ~21s 忙期 + 8s 白等 + ~20s AT 恢复）。

    流程：热写参数（带宽 + 按新带宽重配 RMC + EATT；换频段才写 BAND 并保留
    CELL ON——不同频率 RF 本就要重调、UE 本就要重选，2026-11-23 有掉线实证）
    → 短窗口（cfg["fast_retune_timeout"]，默认 12s）轮询 PSW:STAT；进
    ATT/CEST 即返回 True（UE 保持注册，热切成功，~3-5s）。

    带宽增大方向的两段式（2026-11-25 用户方案，B5/B2 两轮 12+18 组合实测）：
    联合改「信道+带宽」在 →10MHz 必触发仪表 ~10-12s 查询黑洞、UE 必掉线
    （1.4→3/3→5/10→15/15→20 均忙期 3-5s 热切成功）。改为：
      1. 停靠中间信道 CH_mid（同带宽信道切换，实测干净；中信道跨带宽恒为
         频段中心，B5=2525、B2=900，旧/新带宽下均合法）；
      2. 确认窗口等 UE 回 ATT/CEST（fast_retune_timeout）；
      3. 同中心纯带宽切换 + 新 RMC + 目标信道（参考工具实证不掉线的正是
         同中心改带宽模式）。
    首窗口未确认时（可能仍在忙期）：cfg["fast_retune_busy_wait"]（默认 25s）
    宽限确认——合法 ATT/CEST 响应视为 UE 自恢复成功；合法 ON/OFF/DISC 才判
    真掉线（避免 CFUN=0 打断自主重附着）。掉线后分流：
      - AT 口可用 → 返回 False 交调用方 AT 恢复（CFUN=0→1 ~20s，确定）；
      - 无 AT 口 → 被动等 UE 自主重附着（cfg["fast_retune_passive_wait"]，
        默认 30s；参考工具实测自主重附着 ~26s）→ 仍未回 False 由调用方
        retune_cell 重建兜底。

    写入顺序（真机 191624.log + 信道表证实的关键）：带宽切换必然同时换中心
    信道（每带宽的低/中/高信道不同），若按默认顺序先带宽后信道，中间态
    「新带宽 + 旧信道」可能越界——B5 实例：1.4M 低信道 869.7 MHz < 3M 合法
    下限 870.4（越界 0.7 MHz）；5M→10M 时 871.5 < 874.0（越界 2.5 MHz）。
    仪表拒绝该写入 → 小区坏掉 → UE 掉线。故按方向重排（合法区间随带宽变宽
    而变宽，嵌套关系保证下述中间态恒合法）：
      - 带宽增大：先停靠中间信道（见上），兜底路径为 信道 → 带宽 → RMC；
      - 带宽减小：RMC → 带宽 → 信道（先降 RB 避免旧 N 超新带宽上限；旧信道
        必在变宽后的合法范围内）。
    """
    p = "LTE:SIGN"

    def w(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    if log:
        log("[频段快切] %s/%s CH%s：连接态热改参数（不重启小区，参考工具模式）"
            % (band_label(band), bw_label(bw), earfcn))

    band_changed = (not last_cell) or (not last_cell[0]) or (last_cell[0] != band)
    old_bw = (last_cell[1] if last_cell and len(last_cell) > 1 else "") or ""
    _mhz_new = BW_TO_MHZ.get(bw or "")
    _mhz_old = BW_TO_MHZ.get(old_bw)
    _increase = ((not band_changed) and bool(old_bw)
                 and _mhz_new is not None and _mhz_old is not None
                 and _mhz_new > _mhz_old)
    try:
        _target = int(earfcn)
    except (TypeError, ValueError):
        _target = -1

    try:
        _fast = float((cfg or {}).get("fast_retune_timeout", 8) or 8)
    except (TypeError, ValueError):
        _fast = 8.0
    _fast = max(1.0, min(_fast, 20.0))

    # 上一组灵敏度若按表 7.3.5-2 走了 UDCH(RBstart>0，如 B5/B8 10MHz 的 25@25)，
    # 纯灵敏度场景测完不会切回 RMC（见 measure_sensitivity 收尾），STYP 就停在
    # UDCH(User Def)。此时连接态热写 RMC:DL/RMC:UL 对仪表无效：界面上 Sched 仍
    # 是 User def、UL RB 还是上一组的 25@25，与「B34 10MHz 应为 RMC 50@0」矛盾。
    # 只查一次 STYP（查询失败当未知、不动），确认 UDCH 才切回 RMC —— 切 STYP 会
    # 让 UE 重连，不能盲目下发；切完等不回网就返回 False 交调用方重建兜底。
    try:
        _styp = str(scpi.query("CONF:%s:CONN:STYP?" % p, timeout=2.0) or "").strip().upper()
    except Exception:
        _styp = ""
    if "UDCH" in _styp:
        if log:
            log("[频段快切] 检测到连接类型残留 STYP=UDCH（上一组灵敏度所致）→"
                "先切回 RMC 再热切；UE 会重连，属预期")
        w("CONF:%s:CONN:UET RMC" % p)
        w("CONF:%s:CONN:STYP RMC" % p)
        ok_s, st_s = wait_for(scpi, "FETC:%s:PSW:STAT?" % p, conn_ready,
                              _fast, 0.5, log, query_timeout=2.0, expect=RE_PSW)
        if not ok_s:
            if log:
                log("[频段快切] 切回 RMC 后 UE 未在 %.0fs 内回网（PSW=%s）→"
                    "放弃热切，交由调用方重建小区" % (_fast, st_s or "忙"))
            return False

    # 带宽增大方向（两段式，2026-11-25 用户方案）：先停靠中间信道（同带宽
    # 信道切换，实测干净 ~3-4s），等 UE 确认回网后再做「同中心纯带宽切换」
    # ——参考工具实证不掉线的正是这种同中心改带宽模式。两轮实测（B5/B2）
    # 5→10MHz 联合改「信道+带宽」必触发仪表 ~10-12s 忙期、UE 必掉线，而
    # 1.4→3/3→5/10→15/15→20 均忙期 3-5s 热切成功；拆成两步、中间留确认
    # 窗口，让仪表把两次变更分开处理。中间信道跨带宽恒同（B5=2525、B2=900），
    # 停靠点在旧带宽合法、新带宽下亦合法（区间嵌套）。
    _parked = False
    if _increase:
        _mid = _band_mid_earfcn(band, old_bw)
        if _mid is not None and _mid != _target:
            if log:
                log("[频段快切] 带宽增大：先停靠中间信道 CH%d（同带宽信道切换），"
                    "UE 回网后再做同中心带宽切换" % _mid)
            _apply_cell_params(scpi, cfg, band, bw, earfcn, w, log,
                               skip_band=True, order=("band", "park"),
                               park_earfcn=_mid, dl_rmc=False, for_tx=for_tx)
            # 停靠确认用 conn_ready（ATT/CEST 均算 UE 在网）：停靠只是同带宽
            # 信道切换的中间步，UE 停在 ATT 属正常（已注册、待下行重配）；
            # 旧版用 conn_cest 会在 ATT 白等满 fast_retune_timeout 才继续。
            # 真开测判据在后段 _stable_ok() 里做稳定等待 + 复查保险。
            ok_park, st_park = wait_for(scpi, "FETC:%s:PSW:STAT?" % p,
                                        conn_ready, _fast, 0.5, log,
                                        query_timeout=2.0, expect=RE_PSW)
            if log:
                log("[频段快切] 停靠确认：%s"
                    % ("UE 在网（%s），开始切换带宽" % st_park
                       if ok_park else "UE 未确认（PSW=%s），继续切换带宽"
                       % (st_park or "忙")))
            _parked = True
    if _parked:
        # 第二段：同中心纯带宽切换 + UL RMC + 目标信道 + EATT
        # dl_rmc=False：连接态热切不碰 DL RMC（参考工具实证，避免打断调度）
        _apply_cell_params(scpi, cfg, band, bw, earfcn, w, log,
                           skip_band=True,
                           order=("bw", "rmc", "chan", "eatt"), dl_rmc=False,
                           for_tx=for_tx)
    elif band_changed or not old_bw or _mhz_new is None or _mhz_old is None \
            or _mhz_new == _mhz_old:
        order = ("band", "bw", "chan", "rmc", "eatt")
    elif _mhz_new > _mhz_old:
        # 带宽增大（无中信道可用时的兜底）：先对齐目标信道（必在旧带宽范围内），
        # 再扩带宽，最后升 RMC
        order = ("band", "chan", "bw", "rmc", "eatt")
        if log:
            log("[频段快切] 带宽增大：写入顺序 信道→带宽→RMC"
                "（避免中间态信道超出新带宽合法范围）")
    else:
        # 带宽减小：先降 RMC（旧带宽内容合法），再收带宽（旧信道必在变宽的
        # 合法范围内），最后对齐信道
        order = ("band", "rmc", "bw", "chan", "eatt")
        if log:
            log("[频段快切] 带宽减小：写入顺序 RMC→带宽→信道"
                "（避免中间态 RMC RB 超出带宽上限）")
    if not _parked:
        # dl_rmc=False：连接态热切（含换频段）只重配 UL RMC，DL RMC 保持现值。
        # 重建小区路径 retune_cell 仍用默认 dl_rmc=True（UE 需重新解析 DL SCH）。
        _apply_cell_params(scpi, cfg, band, bw, earfcn, w, log,
                           skip_band=not band_changed, order=order, dl_rmc=False,
                           for_tx=for_tx)

    # SYST:ERR? 校验：对齐参考工具做法，及早发现 RMC:UL P<start> 等配置被
    # 仪表静默拒绝（-203 option missing）。只记录、不中断——个别非关键错误
    # 不应让整轮中止；真正的结果判定仍在后续 MEV fetch。
    # 跨频段（band_changed）时 CMW 进入 RF 重调忙期，SYST:ERR? 查询会被占住
    # 十几秒；完整模式的双层重试会白等 ~25s（145658.log 15:12:40→15:13:05）。
    # 换频段时用 quick：单次 1s 查询，失败立即走（忙期错误率信息价值低，
    # 真正的配置校验在同频段热切时不省——那里 SYST:ERR? 秒回）。
    check_scpi_errors(scpi, log, ctx="频段快切 %s/%s CH%s" %
                      (band_label(band), bw_label(bw), earfcn),
                      quick=band_changed)

    # 换频段才重发 CELL ON（触发 RF 重调）；同频段带宽热切绝不重启小区
    if band_changed:
        w("SOUR:%s:CELL:STAT ON" % p)

    def _stable_ok(st, tag):
        """稳定等待 + 复查：与 retune_cell 尾部一致，避免刚 ATT 就 MAXPower
        开测（Overdriven）。复查仍在网返回 True，掉线返回 False。"""
        try:
            _asettle = max(0.0, float((cfg or {}).get("attach_settle", 2) or 2))
        except (TypeError, ValueError):
            _asettle = 2.0
        if _asettle:
            if log:
                log("[频段快切] %s UE 已回（%s），等待 %.1fs 让上行调度稳定后开测"
                    % (tag, st, _asettle))
            time.sleep(_asettle)
            try:
                _st_chk = scpi.query("FETC:%s:PSW:STAT?" % p,
                                     timeout=2.0, expect=RE_PSW)
            except Exception:
                _st_chk = ""
            if not conn_ready(_st_chk):
                if log:
                    log("[频段快切] %s 稳定等待后 UE 掉线（PSW=%s）→ 放弃热切"
                        % (tag, _st_chk or "忙"))
                return False
            if log:
                log("[频段快切] %s/%s CH%s 热切成功（UE %s，上行稳定），未重启小区"
                    % (band_label(band), bw_label(bw), earfcn, _st_chk))
        return True

    # 开测判据：ATT/CEST 均视为 UE 已回网可测（2026-12-04 145658.log 实证）。
    # 2026-12-03 曾因「ATT 开测全 INV」收紧到 conn_cest，但那是重发 RMC:DL
    # 打断上行调度所致（现已 dl_rmc=False 不重发）。本次 151 组合日志证明：
    # 重建路径同样停在 ATT、等 attach_settle 后测 TX，191 次全 Rel=0 有效；
    # 而热切停在 ATT 却被判「掉线」白走 16 次重建（每次约 10~15s）。
    # 因此放宽回 conn_ready，并沿用重建路径的稳定等待 + 复查保险。
    ok, st = wait_for(scpi, "FETC:%s:PSW:STAT?" % p, conn_ready,
                      _fast, 0.5, log, query_timeout=2.0, expect=RE_PSW)
    if ok and _stable_ok(st, "首窗口"):
        return True

    # 首窗口未确认（PSW=%s）：可能仍在仪表忙期内（→10MHz 实测查询黑洞
    # ~10-12s > 首窗口 8s），超时/空响应并不能证明 UE 掉线。等忙期结束后
    # 再给一次确认窗口：合法 ATT/CEST 响应 → UE 自恢复成功；合法 ON/OFF/DISC
    # → 真掉线才交 AT（避免 CFUN=0 打断 UE 正在进行的自主恢复——B5/B2 两轮
    # 实测 CFUN=0 响应慢 11s 正是"模组重附着中途被打断"）；SIGN/CONN 属
    # 注册进行中，继续等。
    try:
        _busy_wait = float((cfg or {}).get("fast_retune_busy_wait", 25) or 25)
    except (TypeError, ValueError):
        _busy_wait = 25.0
    _busy_wait = max(5.0, min(_busy_wait, 60.0))
    _busy_deadline = time.time() + _busy_wait
    _st2 = ""
    while time.time() < _busy_deadline:
        try:
            _resp = (scpi.query("FETC:%s:PSW:STAT?" % p, timeout=2.0)
                     or "").strip()
        except Exception:
            _resp = ""          # 仍在忙期（查询黑洞）
        if _resp and re.match(RE_PSW, _resp):
            if conn_ready(_resp):
                if _stable_ok(_resp, "忙期恢复"):
                    if log:
                        log("[频段快切] %s/%s CH%s 热切成功（忙期结束 UE 自恢复 %s），"
                            "未重启小区" % (band_label(band), bw_label(bw), earfcn,
                                           _resp))
                    return True
                break        # 稳定等待后复查掉线 → 交重建，不再空等
            if _resp in ("ON", "OFF", "DISC"):
                _st2 = _resp    # 真掉线的确定性证据
                break
            # SIGN/CONN：注册进行中，继续等到窗口耗尽
        time.sleep(0.5)
    st = _st2 or st

    # 热切后 UE 掉线（PSW=ON）：AT 可用立即分流给调用方 AT 恢复；
    # 无 AT 口则被动等自主重附着（参考工具实测 ~26s）。
    if _at_recovery_port(cfg):
        if log:
            log("[频段快切] 热切后 UE 掉线（PSW=%s）→ 交由 AT 恢复" % st)
        return False
    try:
        _passive = float((cfg or {}).get("fast_retune_passive_wait", 30) or 30)
    except (TypeError, ValueError):
        _passive = 30.0
    _passive = max(5.0, min(_passive, 60.0))
    if log:
        log("[频段快切] 热切后 UE 掉线（PSW=%s）且无 AT 口，被动等自主重附着"
            "（最多 %.0fs）" % (st, _passive))
    ok, st = wait_for(scpi, "FETC:%s:PSW:STAT?" % p, conn_ready,
                      _passive, 0.5, log, query_timeout=2.0, expect=RE_PSW)
    if ok and _stable_ok(st, "自主重附着"):
        if log:
            log("[频段快切] 热切后 UE 自主重附着（%s），跳过重建小区" % st)
        return True
    if log:
        log("[频段快切] %.0fs 内 UE 未回网（PSW=%s）→ 回退重建小区"
            % (_passive, st))
    return False


def _retune_cell_multirat(scpi, cfg, band, bw, earfcn, log=None):
    """WCDMA/GSM 的小区重建：关小区 → 重配频段/信道 → 开小区 → 重新附着。

    没有 LTE 的 TDD/UDCH/RMC 复位概念，只保留 CMOS 切换必需的四个步骤。
    """
    p = RAT.sig_root

    def w(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    w("SOUR:%s:CELL:STAT OFF" % p)
    time.sleep(0.3)
    if RAT.key == "WCDMA":
        w("CONF:%s:CARR:BAND OB%s" % (p, str(band).lstrip("Bb")))
        try:
            scode = int(cfg.get("wcdma_scode", 0) or 0)
        except (TypeError, ValueError):
            scode = 0
        w("CONF:%s:CELL:CARR:SCOD #H%X" % (p, scode))
    else:
        # GSM 必须下发频段代号（G09/G18/G85…），中文名 "DCS 1800" 仪表不认。
        # 注意 rat_drivers.gsm_cmw_band() 对 850/900 的**显示名**会原样返回
        # （'GSM 850' → 'GSM 850'、'P-GSM 900' → 'P-GSM 900'），只有配置键
        # （GSM_850 / P_GSM_900）和 1800/1900 的显示名才映射到 G085/G09。
        # 直接用它会在重建到 850/900 时下发 `BAND GSM 850` —— 仪表 -222、
        # 小区起不来。必须走 gsm_band_code() 归一（显示名/配置键都能解析）。
        code = (gsm_band_code(band) if RAT.key == "GSM" else str(band))
        w("CONF:%s:BAND %s" % (p, code))
        if RAT.key == "GSM":
            # BINDicator 只认 DCS1800/PCS1900（G09/G85 会被回 -141，见驱动注释）
            if code in getattr(rat_drivers, "GSM_BAND_INDICATOR_OK", ("G18", "G19")):
                w("CONF:%s:CELL:BINDicator %s" % (p, code))
            # 换频段必须**重设 BCCH**：仪表会保留上一频段的 BCCH 值，跨频段时
            # （E-GSM900 的 BCCH24 → DCS1800）直接落到非法 ARFCN；而切信道时
            # 不能动它（同一小区广播信道固定）。这里按新频段现算并先于 TCH 下发，
            # 避免出现「新频段 + 旧 BCCH」的非法中间态。
            # gsm_bcch_for() 按 band **配置键**查 ARFCN 范围，传显示名会退化成
            # 全范围 0~1023（+24 恒成立）→ 可能算出该频段外的非法 BCCH，故归一。
            try:
                _bkey = rat_drivers.gsm_band_key_by_label(band)
                _bcch = rat_drivers.gsm_bcch_for(_bkey, int(earfcn))
            except (TypeError, ValueError):
                _bcch = None
            if _bcch is not None:
                w("CONF:%s:RFS:CHAN:BCCH %d" % (p, _bcch))
    # 信道：earfcn 为空表示「原地恢复」调用（如灵敏度把 UE 探掉线后的重建，
    # 见 sensitivity_scan 的 retune_ctx={"earfcn": None}），此时**不能**写信道
    # —— GSM 的 channel_cmd(None) 会退化成 TCH 0，在 DCS1800/PCS1900 是非法
    # ARFCN，仪表回 -222 且小区可能起在错误信道上（2026-12-01 17:07 log
    # 17:19:38 `CONF:GSM:SIGN:RFS:CHAN:TCH 0;...BCCH 0` 实录）。保持仪表现值。
    if earfcn is not None and str(earfcn).strip() not in ("", "-1"):
        w(build_channel_cmd(cfg, earfcn, band, bw))
    elif log:
        log("[切换] 原地重建小区：沿用当前信道不变（未指定新信道）")
    w("SOUR:%s:CELL:STAT ON" % p)
    ok, st = wait_for(scpi, "SOUR:%s:CELL:STAT:ALL?" % p, cell_ready,
                      20.0, 0.5, log, query_timeout=2.0, expect=RE_CELL)
    if not ok:
        raise ScpiError("切换频段后小区未就绪（%s）: %s" % (RAT.label, st))
    if RAT.key == "GSM":
        # GSM 的 CS 连接只能由 UE 侧 ATD112 建立（参考工具实证）：仪表 MT
        # CONNECT 要 UE 自动接听，模组不应答就停在 CONN 后回落 ON，等 40s
        # 纯属白等。换小区后模组必然回到 ON，直接走一键建链（带冷启动）。
        _GSM_CALL_OK_AT[0] = 0.0
        _cs_ok, _cs_st = gsm_connect_flow(cfg, scpi, log, cold_start=True,
                                          tag="[切换]")
        if log:
            log("[切换] 小区已重建（CS=%s）：%s"
                % (_cs_st or "无响应",
                   "业务信道已建立" if _cs_ok else "业务信道尚未建立"))
        return _cs_ok
    _act_fn = getattr(RAT, "conn_action_cmd", None)
    w(_act_fn() if callable(_act_fn) else "CALL:%s:PSW:ACT CONN" % p)
    ok, st = wait_for(scpi, conn_query(), conn_ready, 40.0, 0.5, log,
                      query_timeout=2.0, expect=RE_PSW)
    return ok


# GSM 频段切换的正确模型（2026-12-08 现场确认 + 3GPP TS 05.05 / CMW 手册）：
#   · ARFCN 512~810 被 DCS1800 与 PCS1900 共用，归属由 BCCH 里 1 bit 的
#     Band Indicator 决定（0=1800 / 1=1900），CS 通话下 UE 可从 SI6 实时读到，
#     所以**改 indicator 不需要断链/重新注册**。
#   · 测哪个 band，BCCH 和 TCH 都要切到该 band 的合法信道，否则注册不上
#     （现场 CMW 指引）。BCCH 不能停在旧频段。
#   · 因此 1800↔1900 必须经 900（或 850）中转：先在 900 上把 BINDicator
#     改成目标值（900 的 ARFCN 1~124/975~1023 不与 512~810 重叠，改 indicator
#     不影响 UE 驻留），再从 900 切到 1900。直接从 1800 切 1900，UE 侧
#     indicator 仍是 1800，把 512~810 解析成 DCS1800 → 掉线。
#   · 其它任意两 band（含 900↔850、900↔1800、850↔1900）可直接 handover。
# 全程走 CMW500 连接态 handover，不需要 CFUN 重新注册；失败才回退重建。
GSM_HANDOVER_INDICATOR = {"G18": "G18", "G19": "G19"}
# 1800↔1900 的中转候选。现场规则（2026-12-09）：先回到与初始化 BCCH 相同的
# 850（默认按频率顺序勾选时它就是第一个 band），在那里改 indicator 再切 1900；
# 只有未勾选 850 时才退到 900。实测在 900 上改 indicator 后 UE 掉回 G085、
# 上行 Reliability=4（logs/GSM_20261209_091513.log 第 404 行回读可证）。
GSM_HANDOVER_TRANSIT_BANDS = ("G085", "G09")


def gsm_band_code(band):
    """band 名（显示名或配置键）→ CMW 代号 G085/G09/G18/G19。

    cfg["bands"] 里存的是显示名（如 "P-GSM 900"），而 gsm_cmw_band 只认
    配置键（"P_GSM_900"）；必须先经 gsm_band_key_by_label 归一化，否则
    handover/中转判定会全部落空（实测 1800→1900 因选不到中转而回退重建）。
    """
    if not band:
        return ""
    # 先把显示名/配置键统一归一成 bands.json 键，再查 CMW 代号表。**不要**
    # 依赖 gsm_cmw_band() 的「未登记则原样返回」分支来判别：那会让本函数在
    # 「表里查不到键」时把键名本身当成代号返回（如 'P_GSM 900'），中转 band
    # 判定随之失效。gsm_band_key_by_label 已能处理混合写法（P_GSM 900）。
    try:
        key = rat_drivers.gsm_band_key_by_label(band)
        code = rat_drivers.gsm_cmw_band(key)
        if code and code != str(key):
            return code
    except Exception:
        pass
    try:
        code = rat_drivers.gsm_cmw_band(band)
        if code and code != str(band):
            return code
    except Exception:
        pass
    return ""


def gsm_indicator_code(band):
    """该 band 下 CELL:BINDicator 应设的值；只有 1800/1900 有意义。

    BINDicator 是独立状态（决定重叠 ARFCN 512~810 归属），不是当前 band：
    在 G09/G085 上也能下发 G18/G19 —— 这正是 1800↔1900 中转的理论基础。
    """
    return GSM_HANDOVER_INDICATOR.get(gsm_band_code(band))


def gsm_transit_band(cfg, exclude=()):
    """挑一个可作 indicator 中转的 band（优先 850，其次 900）。

    只从本轮勾选的 band 里选：handover 目标必须是仪表认识且 UE 能驻留的
    band。返回 (band_name, cmw_code)；没有可用中转返回 (None, None)。

    为什么 850 优先：默认按频率顺序勾选时，850 是初始化建小区的 band，
    仪表 BCCH 就在 G085。1800→1900 必须回到这个 band 改 indicator
    （UE 从当前 BCCH 的 SI6 读 indicator），在 900 上改后 UE 会掉回
    G085（2026-12-09 现场 log 第 404 行回读实证），上行全 INV。
    """
    bands = (cfg or {}).get("bands") or []
    for code in GSM_HANDOVER_TRANSIT_BANDS:
        for b in bands:
            if str(b) in exclude or gsm_band_code(b) in exclude:
                continue
            if gsm_band_code(b) == code:
                return b, code
    return None, None


def gsm_handover_pair_ok(from_band, to_band):
    """两频段能否走 CMW500 连接态 handover（不重新注册）。

    除 1800↔1900 需经中转外，任意两个 GSM band 都能直接 handover；
    1800↔1900 由 gsm_band_handover 内部拆成两段（经 G09/G085）完成。
    """
    if RAT is None or RAT.key != "GSM" or not from_band or not to_band:
        return False
    return bool(gsm_band_code(from_band)) and bool(gsm_band_code(to_band))


def gsm_band_readback(scpi, log=None, tag=""):
    """回读仪表当前的 GSM 频段状态（band/BCCH/TCH/BINDicator）并写日志。

    CMW500 官方文档只说 PREP:...:HANDover:TARGet 决定 TCH/PDCH 的目标
    频段，没写 handover 之后 BCCH/BAND 是否跟随。实跑（2026-12-08 11:18
    logs/GSM_20261208_111811.log）PCS1900 handover 后 CS=CEST 成立，但
    上行连续 3 次 Reliability=4 欠载 —— 根因就卡在「仪表与 UE 到底在不在
    1900」。这个回读是现场唯一能区分「仪表没切过去」与「UE 不发射」的手段，
    故只在测量失败时调用（常态不查，避免给每段 handover 叠加查询开销）。
    """
    p = RAT.sig_root if RAT is not None else "GSM:SIGN"
    vals = {}
    for key, cmd in (("band", "CONF:%s:BAND?" % p),
                     ("bcch", "CONF:%s:RFS:CHAN:BCCH?" % p),
                     ("tch", "CONF:%s:RFS:CHAN:TCH?" % p),
                     ("tch_band", "SENSe:%s:BAND:TCH?" % p),
                     ("bind", "CONF:%s:CELL:BINDicator?" % p)):
        try:
            v = scpi.query(cmd, timeout=1.5)
        except Exception:
            v = ""
        vals[key] = str(v or "").strip()
    if log:
        log("[频段状态] 回读%s：BCCH频段=%s TCH频段(实际)=%s BCCH信道=%s "
            "TCH信道=%s BINDicator=%s"
            % (tag, vals.get("band", ""), vals.get("tch_band", ""),
               vals.get("bcch", ""), vals.get("tch", ""),
               vals.get("bind", "")))
    return vals


def gsm_rebuild_with_transit(scpi, cfg, band, bw, earfcn, pcl=None, log=None):
    """重建小区换频段；目标带 Band Indicator 时先经 900/850 中转改一次。

    handover 路径实测（2026-12-08 11:19 logs/GSM_20261208_111811.log）：
    PCS1900 handover 后 CS=CEST 成立（仪表与 UE 的 TCH 都已在 1900），但上行
    连续 3 次 Reliability=4 欠载 —— 连接态切换拿不到目标频段的 BCCH/SI6，
    UE 侧 band indicator 更新不了，仍把 512~810 按 DCS1800 解释、不在 1900
    上发射。此时唯一可靠路径是「重建小区 + UE 重新注册」。

    重建必须**带中转**：上一轮 10:28 直接从 G18 重建到 G19（未中转）同样 30s
    无驻留（+CREG:3,0 / +CSQ:99,99）；先重建到 900、在 900 上把 BINDicator
    改成 G19，再重建到 1900，UE 重新注册时读到的才是 1900 的 SI6。参考工具
    （ASRrun）切 band 顺序 DCS→…→900→…→PCS 也是这个道理。

    返回 True 表示重建并重新建链成功。
    """
    p = RAT.sig_root if RAT is not None else "GSM:SIGN"
    code = gsm_band_code(band)
    want_ind = gsm_indicator_code(band)

    def w(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    if want_ind:
        via_band, via_code = gsm_transit_band(cfg, exclude=(code,))
        _via_tch = None
        if via_band:
            try:
                _rec = rat_drivers.load_band_data(rat_drivers.RAT_GSM)[0].get(
                    rat_drivers.gsm_band_key_by_label(via_band)) or {}
                _chans = rat_drivers.gsm_channel_positions(_rec, 3)
                _via_tch = int(_chans[len(_chans) // 2][1]) if _chans else None
            except Exception:
                _via_tch = None
        if via_band and _via_tch is not None:
            if log:
                log("[频段快切] 重建路径：先重建到中转频段 %s，改 Band "
                    "Indicator 为 %s，再重建到 %s" % (via_band, want_ind, band))
            try:
                if not retune_cell(scpi, cfg, via_band, bw, _via_tch, log,
                                   for_tx=True):
                    if log:
                        log("[频段快切] 中转频段 %s 重建/建链失败 → 放弃重建兜底"
                            % via_band)
                    return False
            except Exception as exc:
                if log:
                    log("[频段快切] 中转频段 %s 重建异常（%s）→ 放弃重建兜底"
                        % (via_band, type(exc).__name__))
                return False
            w("CONF:%s:CELL:BINDicator %s" % (p, want_ind))
            if log:
                log("[频段快切] 中转频段 %s 上 Band Indicator 已设为 %s"
                    % (via_band, want_ind))
        elif log:
            log("[频段快切] 重建路径：无可用中转频段，直接重建到 %s"
                "（Band Indicator 随目标频段下发）" % band)
    try:
        ok = retune_cell(scpi, cfg, band, bw, earfcn, log, for_tx=True)
    except Exception as exc:
        if log:
            log("[频段快切] 重建到 %s 失败（%s）" % (band, type(exc).__name__))
        return False
    return bool(ok)


def gsm_band_handover(scpi, cfg, from_band, band, earfcn, pcl=None, log=None):
    """连接态 handover 到目标频段，全程不 CFUN / 不重新注册。

    CMW500 官方定义：CONF:...:BAND:BCCH 选 BCCH 频段（初始也是 TCH 频段），
    handover 只把 TCH/PDCH 切到目标 band，BCCH 频段不变（文档明确写
    "After a handover, this band can differ from the BCCH band"）。因此仪表
    主界面显示的 BCCH 频段不会随 handover 变化，这是正常现象；实际测量通道
    由 SENSe:...:BAND:TCH? 回读确认（本函数成功后会写一条日志）。UE 走切换
    流程而非重新扫网，故省掉每次换 band 的 CELL OFF/ON + CFUN=0→4s→1 +
    ATD112（约 25~30s）。若确实需要界面/BCCH 一起跟随，只能用重建路径
    （gsm_band_handover=0），代价是每次重新注册。

    Band Indicator（决定重叠 ARFCN 512~810 归 1800 还是 1900）是关键：
      · 目标 1800/1900 而当前 indicator 不同 → 必须在 G09/G085（ARFCN 不
        与 512~810 重叠，改 indicator 不影响驻留）上先设好目标 indicator。
      · 1800↔1900：先 handover 到 900（或 850）中转，改 indicator，再
        handover 到目标；直接从 1800 切 1900 会因 UE 侧 indicator 仍是
        1800、把 512~810 解析成 DCS1800 而掉线（现场实证）。
      · 900/850↔1800/1900：源端已是安全频段，直接改 indicator 再 handover。
      · 900↔850：都不占重叠 ARFCN，indicator 不影响，直接 handover。
    任一段失败返回 False，让调用方回退整小区重建。
    """
    if not gsm_handover_pair_ok(from_band, band):
        return False
    p = RAT.sig_root
    code = gsm_band_code(band)
    from_code = gsm_band_code(from_band)
    if not code or not from_code:
        return False

    def w(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    # 是否尝试把 BCCH 频段也切到目标 band（会让界面跟随，但 CMW500 的
    # CONF:...:BAND 只能在小区关闭时改，连接态下发可能被拒/掉线 → 自动回退
    # 重建）。默认 0：只走官方 handover（TCH 切频段、BCCH 留在原频段），
    # 这是「不重新注册」快路径，仪表主界面显示的 BCCH 频段不跟随是正常现象。
    try:
        _bcch_on = str((cfg or {}).get("gsm_handover_bcch", "0")) == "1"
    except Exception:
        _bcch_on = False

    def _set_rfs_band_channels(target_band, tch, tag=""):
        """把 RFS 的 BCCH/TCH 显式设到目标频段的合法信道。

        CMW500 的 PREP:...:HANDover:TARGet 只决定 TCH/PDCH 的目标频段
        （官方文档原文：destination band/network used for TCH/PDCH），不含
        BCCH；只有重建路径 CELL OFF→CONF:...:BAND→TCH→CELL ON 才会让 CMW
        自动把 BCCH 挪到新频段（参考日志 2026-12-07 18:05:49 切 G19 时只
        发了 BAND + TCH、没有 BCCH）。走 handover 时 BCCH 留在旧频段，
        UE 从旧 BCCH 的 SI6 读 band indicator —— 1800↔1900 这类重叠频段
        就会把 512~810 仍按 DCS1800 解释，UE 不在 1900 上发射（实测
        2026-12-08 11:19：PCS1900 handover 后 CS=CEST，但上行 3 次
        Reliability=4 欠载）。现场指引同样要求「测哪个 band，BCCH 就要
        调整到相应 band」。故这里显式下发，与重建路径用同一套
        gsm_bcch_for()（+24 启发式，越界反向取 -24）。
        """
        try:
            _key = rat_drivers.gsm_band_key_by_label(target_band)
        except Exception:
            _key = target_band
        _bcch = None
        try:
            _bcch = rat_drivers.gsm_bcch_for(_key, int(tch))
        except (TypeError, ValueError):
            _bcch = None
        # RFS 信道合法范围由「已选 BCCH 频段」决定（官方 Channel/Tch 文档），
        # 直接把 1900 的 512 写进仍选着 G085 的仪表会越界。要同步 BCCH
        # 就必须先改 BAND（仪表要求小区关闭，连接态可能被拒 → 由 CEST
        # 判据兜底回退重建）。
        try:
            _code = gsm_band_code(target_band)
        except Exception:
            _code = ""
        if _code:
            w("CONF:%s:BAND %s" % (p, _code))
        if _bcch is not None:
            w("CONF:%s:RFS:CHAN:BCCH %d" % (p, _bcch))
        w("CONF:%s:RFS:CHAN:TCH %d" % (p, int(tch)))
        if log:
            log("[频段快切] %s：RFS 信道已设到目标频段 BCCH=%s TCH=%d"
                % (tag, _bcch, int(tch)))

    try:
        _tch = int(earfcn)
    except (TypeError, ValueError):
        if log:
            log("[频段快切] 目标信道无效（%s），回退重建小区" % earfcn)
        return False
    try:
        _pcl = int(pcl) if pcl is not None else None
    except (TypeError, ValueError):
        _pcl = None
    try:
        _lev = float((cfg or {}).get("rsrp", -85) or -85)
    except (TypeError, ValueError):
        _lev = -85.0
    try:
        _to = float((cfg or {}).get("gsm_handover_wait", 12) or 12)
    except (TypeError, ValueError):
        _to = 12.0
    _to = max(3.0, min(_to, 60.0))

    def ho_step(target_code, tch, pcl_val, label, target_band=None):
        """单段 handover：设 RFS 目标频段信道 → TARGet/CHAN/PCL/LEV → STARt → 等 CEST。

        target_band 给出时先把 RFS 的 BCCH/TCH 显式设到该频段（handover
        不会像重建路径那样自动挪 BCCH；见 _set_rfs_band_channels 说明）。
        """
        if target_band and _bcch_on:
            _set_rfs_band_channels(target_band, tch, label)
        w("PREP:%s:HAND:TARG %s" % (p, target_code))
        w("PREP:%s:HAND:CHAN:TCH %d" % (p, tch))
        if pcl_val is not None:
            w("PREP:%s:HAND:PCL %d" % (p, pcl_val))
        w("PREP:%s:HAND:LEV:TCH %.1f" % (p, _lev))
        w("CALL:%s:HAND:STARt" % p)
        if log:
            log("[频段快切] %s：handover → %s CH%d（不重启小区/不重新注册）"
                % (label, target_code, tch))
        ok, st = wait_for(scpi, conn_query(), conn_ready, _to, 0.5, log,
                          query_timeout=2.0, expect=RE_PSW)
        if log:
            log("[频段快切] %s 后 CS=%s%s" % (label, st,
                "（已到 CEST）" if ok else "（未到 CEST）"))
        return ok

    def set_indicator(ind, where):
        if not ind:
            return
        w("CONF:%s:CELL:BINDicator %s" % (p, ind))
        if log:
            log("[频段快切] 在 %s 上把 Band Indicator 设为 %s"
                "（该 band 的 ARFCN 不与 512~810 重叠，改 indicator 不掉线）"
                % (where, ind))

    # 改 Band Indicator 后必须留稳定时间（单段/中转两条路径都要）。现场
    # 手动切换时「改 indicator」→「切目标 band」之间有数秒人为间隔，让 UE
    # 消化 indicator 变化并重读 SI6；自动流程若在同一秒连发，UE 会把
    # 512~810 仍按旧 indicator 解释，切到 1900 后掉回 850（2026-12-09
    # 09:52 现场 log：850+1900 单段 ho 无等待 → TX 全 Rel=4 → 重建兜底；
    # 09:51 四 band 中转 ho 有 2s 等待 → 1900 一次通过）。
    try:
        _settle = float((cfg or {}).get(
            "gsm_handover_indicator_settle", 2.0) or 0)
    except (TypeError, ValueError):
        _settle = 2.0
    _settle = max(0.0, min(_settle, 10.0))

    def indicator_settle(msg, *args):
        if _settle:
            if log:
                log("[频段快切] " + (msg % ((_settle,) + args)))
            time.sleep(_settle)

    want_ind = gsm_indicator_code(band)
    from_ind = gsm_indicator_code(from_band)
    # 1800↔1900：两端 indicator 不同且都非 None → 经 900/850 中转。
    if from_ind and want_ind and from_ind != want_ind:
        via_band, via_code = gsm_transit_band(cfg, exclude=(code, from_code))
        if not via_band:
            if log:
                log("[频段快切] 1800↔1900 需要中转 band，但本轮未勾选 G085/G09"
                    " → 回退重建小区")
            return False
        try:
            _rec = rat_drivers.load_band_data(rat_drivers.RAT_GSM)[0].get(
                rat_drivers.gsm_band_key_by_label(via_band)) or {}
            _chans = rat_drivers.gsm_channel_positions(_rec, 3)
            _via_tch = int(_chans[len(_chans) // 2][1]) if _chans else None
        except Exception:
            _via_tch = None
        if _via_tch is None:
            if log:
                log("[频段快切] 中转 band %s 取不到合法信道 → 回退重建小区" % via_band)
            return False
        if not ho_step(via_code, _via_tch, 5, "中转段 %s" % via_band,
                       via_band):
            if log:
                log("[频段快切] 中转 handover 失败 → 回退重建小区")
            return False
        # 两段 handover 之间必须留稳定时间（同 indicator_settle 说明）。
        indicator_settle("中转段后等待 %.1fs（UE 在 %s 上稳定，"
                         "模拟手动切换间隔）", via_band)
        set_indicator(want_ind, via_band)
        indicator_settle("改 indicator 后等待 %.1fs（UE 重读 SI6）")
        ok = ho_step(code, _tch, _pcl, "目标段 %s" % band, band)
    else:
        # 900/850 → 1800/1900：源端已是安全频段，先改 indicator 再 handover。
        if want_ind and not from_ind:
            set_indicator(want_ind, from_band)
            # 单段路径同样要等 UE 消化 indicator 变化。2026-12-09 09:52
            # 现场 log：850+1900 两频段单段 ho，改 G19 后立即切 G19，
            # UE 掉回 850、TX 全 Rel=4 → 重建兜底；而 09:51 四 band 走
            # 中转 + 2s 等待则 1900 一次通过。两条路径必须一致。
            indicator_settle("改 indicator 后等待 %.1fs（UE 重读 SI6）")
        ok = ho_step(code, _tch, _pcl, "目标段 %s" % band, band)

    if ok and log:
        log("[频段快切] handover 成功（CS=CEST），全程未 CFUN / 未重新注册")
        # 仪表主界面显示的是 BCCH 频段，handover 按官方设计只改 TCH 频段，
        # 所以界面「不跟随」是预期现象。回读 TCH 频段写日志，便于现场确认
        # 实际测量通道确实已落在目标 band（只读 1 条，开销可忽略）。
        try:
            _tch_band = str(scpi.query("SENSe:%s:BAND:TCH?" % p,
                                       timeout=1.5)).strip()
        except Exception:
            _tch_band = ""
        log("[频段快切] 实际 TCH 频段=%s（仪表主界面显示的 BCCH 频段不会随 "
            "handover 变化，属 CMW500 正常行为）" % (_tch_band or "回读失败"))
    return bool(ok)


def retune_cell(scpi, cfg, band, bw, earfcn, log=None, for_tx=False):
    """切换到新频段/带宽时重建小区并让 UE 重新附着。

    真机 log（2026-11-23）证实：连接态直接写 CONF:LTE:SIGN:BAND 换频段，
    仪表会忙约 10s 不响应 PSW:STAT? 查询，UE 从 ATT 掉到 ON 且不会自动
    重新注册，纯被动等待无效。必须按手册 p.1732/1733 的连接建立顺序重来：
      CELL OFF → 重配 BAND/带宽/信道 → CELL ON → 等 ON,ADJ
      → CALL:PSW:ACT CONN → 等 UE 重新 ATT/CEST。
    WCDMA/GSM 走 _retune_cell_multirat()（无 TDD/UDCH 概念）。
    """
    if RAT is not None:
        return _retune_cell_multirat(scpi, cfg, band, bw, earfcn, log)
    p = "LTE:SIGN"

    def w(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    if log:
        log("[频段切换] 重建小区：%s/%s CH%s"
            "（关小区→重配→开小区→等 ON,ADJ→UE 重新附着）" %
            (band_label(band), bw_label(bw), earfcn))

    # ⓪ 切 TDD 前先让模组回到 LTE 模式（配置 at_tdd_cmds，默认 AT*BAND=5）。
    # 必须在关小区前下发：真机 2026-11-30 17:18 B8→B34 实测，模组停在上一次
    # 制式时，小区 ON,ADJ 后 UE 一直 PSW=ON（2×20s + 15s 都不进 ATT），用户
    # 手动补发 AT*BAND=5 后才搜网注册。AT 失败只记日志，不阻断重建。
    if is_tdd_band(band):
        at_tdd_prep(cfg, log)

    # ① 关小区：让 UE 明确去附着，并释放旧频段硬件资源
    w("SOUR:%s:CELL:STAT OFF" % p)
    time.sleep(0.3)  # 等小区真正释放，再改频段（避免仪表忙期写配置）

    # ② 先切 duplex（TDD 需 DMODe TDD + ULDL/SSUB；切回 FDD 需 DMODe FDD）。
    # duplex 决定 BAND 允许范围，必须在写 BAND 之前下发（手册 p.306）。
    if is_tdd_band(band):
        for cmd in tdd_cell_commands(cfg, band):
            w(cmd)
    else:
        for cmd in fdd_cell_commands():
            w(cmd)

    # ②a 复位连接类型为 RMC：上一组灵敏度若按表 7.3.5-2 用了 UDCH(RBstart>0)，
    # 小区重建后 STYP 仍停在 UDCH（仪表界面 Sched=User def），随后写的
    # RMC:DL/RMC:UL 根本不生效 —— UL RB 显示的还是上一组残留的 25@25，而不是
    # 本频段该有的 N50。真机 2026-11-30 17:18 实测：B8/10MHz 灵敏度 25@25(UDCH)
    # → 切 B34/10MHz（表内 50@0，应走 RMC），仪表仍是 User def + 25 RB。
    # 此时小区刚 OFF（②），切 STYP 不会额外掉线，正好顺手复位。
    w("CONF:%s:CONN:UET RMC" % p)
    w("CONF:%s:CONN:STYP RMC" % p)
    if log:
        log("[频段切换] 复位连接类型 UET/STYP RMC（清掉上一组灵敏度遗留的 "
            "UDCH/User Def，保证新小区按 RMC 满 RB 调度）")

    # ②b 重配频段 / 带宽 / 信道 + 按新带宽重配 RMC RB（损耗由 FDC 表补偿）
    # （与 try_fast_retune 共用，避免两处带宽 RB 换算逻辑漂移）
    _apply_cell_params(scpi, cfg, band, bw, earfcn, w, log, for_tx=for_tx)

    # ③ 开小区并等 ON,ADJ（短查询超时，忙期可继续轮询）
    w("SOUR:%s:CELL:STAT ON" % p)
    ok, st = wait_for(scpi, "SOUR:%s:CELL:STAT:ALL?" % p, cell_ready,
                      20.0, 0.5, log, query_timeout=2.0, expect=RE_CELL)
    if not ok:
        raise ScpiError("切换频段后小区未就绪（需 ON,ADJ）: %s" % st)

    # ③a 附着前把下行电平拉回强信号（注册电平 rsrp）：
    # 灵敏度测完重启小区的路径（measure_sensitivity 末尾 retune_cell）电平仍停在
    # -110~-125 dBm，弱信号下 UE 测不到小区、CALL:PSW:ACT CONN 会一直超时。
    # 切信道路径虽已在调用方做过"切换保护"，这里重复拉一次无副作用。
    try:
        _recover = float((cfg or {}).get("rsrp", -85) or -85)
    except (TypeError, ValueError):
        _recover = -85.0
    w("CONF:%s:DL:RSEPre:LEVel %.1f" % (p, _recover))
    if log:
        log("[频段切换] 附着前把 RS EPRE 拉回强信号 %.1f dBm（注册电平）" % _recover)
    time.sleep(0.5)  # UE 感知强信号

    # ④ 主动触发 UE 附着，等 ATT/CEST
    # 真机 BW 切换（10→15MHz）后 UE 偶发停在 ON 不进 ATT，
    # 两次 CALL:PSW:ACT CONN 重试 + 分段等待（首次重附着仪表忙期 10~20s）
    _last_st = None
    for _attempt in range(2):
        w("CALL:%s:PSW:ACT CONN" % p)
        ok, st = wait_for(scpi, "FETC:%s:PSW:STAT?" % p, conn_ready,
                          20.0, 0.5, log, query_timeout=2.0, expect=RE_PSW)
        _last_st = st
        if ok:
            break
        if log:
            log("[重附着] 第 %d 次 CALL:PSW:ACT CONN 后 PSW:STAT=%s，"
                "未进入 ATT/CEST，重试一次。" % (_attempt + 1, st))
    if not ok:
        # 容错：如果状态是 ON（小区已 ON,ADJ 只是 UE 没跟上），
        # 再等 15s 让 UE 被动附着；仍不行才真正放弃
        if _last_st and "ON" in _last_st.upper() and "ATT" not in _last_st.upper() \
                and "CEST" not in _last_st.upper():
            if log:
                log("[重附着] 小区 ON,ADJ 但 UE 停在 %s，再等 15s 观察被动附着…" % _last_st)
            ok, st = wait_for(scpi, "FETC:%s:PSW:STAT?" % p, conn_ready,
                              15.0, 0.5, log, query_timeout=2.0, expect=RE_PSW)
            _last_st = st
        if not ok:
            # 最后一层兜底：跨双工（FDD↔TDD）重建是最容易掉线的路径，而这里
            # 原来直接抛异常终止整轮 —— 用户只看到"工具报错停止"，实际手动发
            # AT+CFUN=0→1（再 at*band 改模组频段）后十几秒 UE 就注册上了。
            # 真机 2026-11-30 17:18：B8→B34(TDD) 两次 ACT CONN + 15s 全 ON，
            # 用户 17:18:26 手动发 AT，17:18:37 UE 进 SIGN，工具 17:19:01 判死
            # → 差十几秒。改为先走与「同频段热切失败」相同的 AT 强制重注册
            # （CFUN=0→1 + 最多 at_recover_wait 秒等回网 + 补 ACT CONN）。
            _st_at = at_recover_ue(scpi, cfg, log) if cfg else None
            if _st_at:
                if log:
                    log("[频段切换] AT 强制重注册已恢复（%s），继续本组合测量"
                        "（无需重建小区/重跑整轮）" % _st_at)
                return _st_at
            raise ScpiError(
                "切换频段/带宽后 UE 未重新附着（PSW:STAT=%s）。\n"
                "已尝试：2 次 CALL:PSW:ACT CONN + 15s 被动等待%s。\n"
                "排查：DUT 是否支持该 TDD 频段（部分模组需先用 AT 选 band，"
                "如 AT*BAND=5）、DL 功率是否足够、小区帧结构 ULDL/SSUB 是否匹配。"
                % (_last_st,
                   "＋AT CFUN=0→1 强制重注册" if _at_recovery_port(cfg) else ""))

    if log:
        log("[频段切换] %s/%s 小区 ON,ADJ，UE 已重新附着（%s）" %
            (band_label(band), bw_label(bw), st))
    # ⑤ 上行稳定等待：ATT 只表示 UE 已附着，尚未必被调度上行发射。真机
    #    134654.log 组合 7 切到 5MHz 后刚 ATT 就 MAXPower + MEV，结果全 INV、
    #    Reliability=3 Overdriven 中止。等待后复查注册，确保交给 TX 的是
    #    已稳定在网、正在上行的 UE（不新增 SCPI 查询开销以外的测量）。
    try:
        _asettle = max(0.0, float(cfg.get("attach_settle", 2) or 2))
    except (TypeError, ValueError):
        _asettle = 2.0
    if _asettle:
        if log:
            log("[频段切换] UE 已 ATT，等待 %.1fs 让上行调度稳定后再测 TX" % _asettle)
        time.sleep(_asettle)
        try:
            _st_final = scpi.query(conn_query(), timeout=2.0, expect=RE_PSW)
        except Exception:
            _st_final = ""
        if not conn_ready(_st_final):
            raise ScpiError("切频段/带宽后等待 %.1fs 期间 UE 掉线（PSW:STAT=%s），"
                            "已中止以避免后续 TX 无效数据。" % (_asettle, _st_final))
        if log:
            log("[频段切换] 上行稳定等待后 UE 仍在网（%s）" % _st_final)
    return st


def retune_ul_only(scpi, cfg, band, bw, earfcn, log=None):
    """热切 TX 全 INV 后的「成功路径」重配（只读 UL RMC，不写 RMC:DL/STYP）。

    2026-12-03 15:48 冷启直接测 B20/15MHz CH6225 实证成功的序列：

        BAND → CELL:BAND:DL → CHAN:DL → 等 1.5s 重同步
        → RMC:UL N75,QPSK,KEEP + RBP:UL LOW → PSW=CEST → MAXPower → 有效值

    所有失败路径（10→15 热切、重建小区、Pmin 后 UDCH→RMC 恢复）都额外下发了
    RMC:DL N75 + RBP:DL LOW（且 STYP RMC 复位），B20 15MHz CH6225 在这套
    「DL RMC 重配」序列下上行调度建立不起来。本函数严格复刻成功序列：重发
    频段/带宽/信道后等待重同步，最后只下发 UL RMC，刻意不碰 DL RMC 与 STYP。
    换频段/换带宽的硬件重调仍由这里的大写覆盖完成，不关小区。

    成功返回 PSW 状态串；UE 未回网抛 ScpiError，由调用方降级到 retune_cell。
    """
    p = "LTE:SIGN"

    def w(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    if log:
        log("[成功路径重配] %s/%s CH%s：只重发 BAND/BW/CHAN + UL RMC，"
            "不下发 RMC:DL / RBP:DL / STYP"
            % (band_label(band), bw_label(bw), earfcn))

    # ① 与 15:48 成功轮一致：频段 → 带宽 → 信道（FDC 损耗已按频点补偿）
    if band:
        w("CONF:%s:BAND %s" % (p, band))
    if bw:
        w("CONF:%s:CELL:BAND:DL %s" % (p, bw))
    try:
        _ch = int(earfcn)
    except (TypeError, ValueError):
        _ch = -1
    if _ch >= 0:
        w(build_channel_cmd(cfg, _ch))
        _ul = build_ul_chan_cmd(band, _ch)
        if _ul:
            w(_ul)
    if log:
        _mhz = earfcn_to_dl_center_mhz(band, earfcn)
        _loss = lookup_loss_mhz(cfg, _mhz) if _mhz else None
        if _loss:
            log("[FDC] DL=%.1f MHz → 损耗 %s dB（由 FDC 表补偿，EATT 不再叠加）"
                % (_mhz, _fmt_db(_loss)))
        log("[成功路径重配] 切换参数后等待 1.5s 让 UE 在新信道重新同步")
    time.sleep(1.5)
    _raise_if_stopped()

    # ② 只下发上行 RMC（成功路径的关键：没有 RMC:DL、RBP:DL、STYP RMC）
    # 2026-12-03 17:12 log 证实此处若沿用满 RB + LOW，B20/15MHz 热切后 UE
    # 上行始终建不起来（NCAP 54%）；必须在 RBP:UL 里按 ul_cfg 下发 P11/P16，
    # N 与 start 配套（参考工具 ASRrun 同一台仪表实证）。
    try:
        _rb = int(BW_TO_MHZ.get(bw, 10) * 5)
    except (TypeError, ValueError):
        _rb = 50
    if bw == "B014":
        _rb = 6
    _ul_cmd, _rbp_cmd = ul_rmc_ul_cmds(band, bw, full_rb=_rb)
    w(_ul_cmd)
    w(_rbp_cmd)

    # ③ 等 UE 回网（CEST/ATT），复查后再交给 TX 测量
    try:
        _fast = float((cfg or {}).get("fast_retune_timeout", 8) or 8)
    except (TypeError, ValueError):
        _fast = 8.0
    _fast = max(1.0, min(_fast, 20.0))
    ok, st = wait_for(scpi, "FETC:%s:PSW:STAT?" % p, conn_cest,
                      _fast, 0.5, log, query_timeout=2.0, expect=RE_PSW)
    if not ok:
        raise ScpiError("成功路径重配后 UE 未进 CEST（PSW:STAT=%s，ATT 只表示"
                        "注册、上行未调度）" % (st or "忙"))
    if log:
        log("[成功路径重配] UE 已进 CEST（%s），重发功率后复测 TX" % st)
    return st


# ----------------------------------------------------------------------------
# 测量引擎（信令模式）
# ----------------------------------------------------------------------------


def need_hotswitch_rebuild(context, result):
    """LTE 连接态热切后 TX 全 INV，是否需要「重建小区 + 重新附着」兜底。

    142823.log 组合 91 / 160139.log 组合 4：B20 从 10MHz 原地改到 15MHz 后，
    PSW 仍显示 ATT、RMC N75 与 B150 均已正确下发，但新带宽上行从未建立，
    measure_tx 三次重试（只重发功率 + INIT）全部 INV、NCAP 54%。
    而冷启动直接建 15MHz 小区的同频点 Pmax 是成功的（154804.log），
    说明缺的是完整附着流程，不是等待时间或功率命令。故这种场景重建小区，
    让 UE 走 CELL OFF → 重配 → ON → ACT CONN，再复测一次本组合。
    仅 LTE 热切触发；rmc_restore / 冷启动 / 其它制式都不受影响。
    """
    return (context == "hotswitch" and isinstance(result, dict)
            and not result.get("valid", True))


def measure_tx(scpi, cfg, enabled, log=None, band="", power_mode="high",
               context="", bw="", earfcn=None):
    """连接态下测 UE 上行：功率 / ACLR / EVM / 频率误差（按 power_mode 档位）。

    context 只影响「等待稳定」与诊断文案，不改测量命令：
      · "rmc_restore"：灵敏度 Pmin 档之后、UDCH→RMC 恢复完才补测 TX；
        2026-12-03 154804.log 组合 1 CH6225 就是恢复后仅 1s 就 FETCh，
        PSW 虽已 CEST 但 UE 尚未被调度上行 → 三次全 INV。
      · "hotswitch"：频段/带宽连接态热切后首个组合（B20 10→15MHz）。
      · 默认：冷启动/常规换信道。

    关键（手册 PDF p.1510）: *RST 后 MEV 处于 OFF，必须先 INIT 触发一次
    single-shot，等状态进入 RDY 后再 FETCh，否则结果全是 NAV。

    手册 23.5.1.2 (p.1736): FETCh 返回数组首位是 Reliability Indicator，
    单独解析用于精确诊断（4=Underdriven 输入信号过低，本次实测日志即为此）。

    手册 23.2.3 (p.1681): 切换信道/频段/带宽后连接会进入 Signaling in
    Progress 重同步，UE 可能尚未被调度上行发射 → 首次结果全 INV。此时重新
    INIT 触发测量重试 mev_retry 次，给 UE 时间在新信道稳定并发射。
    """
    q = build_tx_queries(cfg)
    # 显式 MEV 配置：每次 TX 测量前重置，避免切信道/切 STYP 后状态残留
    # band 必须传入：TDD 的 MSUBframes 偏移为 2（FDD 为 0），见函数注释
    apply_mev_config(scpi, cfg, log, band=band)

    def query(cmd, timeout=None):
        # 按命令语义选 expect：状态查询（STAT?）回 RDY/RUN 单 token，
        # 其余为 MEV 数值/CSV——防止 SCPI 流错位后拿到错误响应当真值。
        # 走 query_soft：单点查不到只让本点判无效（随后由 mev_retry 重测），
        # 连续多次失败才判通信中断——不让一次抖动终止整轮长跑。
        exp = RE_STAT if cmd.endswith(":STAT?") else RE_VALUE
        r = query_soft(scpi, cmd, timeout=timeout, expect=exp, log=log,
                       ctx="TX测量")
        if log:
            log("%s -> %s" % (cmd, r))
        return r

    def write(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    def _num(key, default, lo, hi, cast=float):
        try:
            return cast(cfg.get(key, default))
        except (TypeError, ValueError):
            return cast(default)

    need_mod = bool(enabled & {"maxpower", "evm", "freqerr"})
    need_aclr = "aclr" in enabled
    retry = max(0, min(5, int(_num("mev_retry", 2, 0, 5))))
    gap = max(0.0, min(10.0, _num("mev_retry_gap", 1.0, 0.0, 10.0)))
    # 保险：TX 测量前强制关 OCNG（灵敏度段异常退出可能残留 ON，令 UE 上行
    # 过驱、MEV 返回 Reliability=3 Overdriven）。幂等下发，无副作用。
    write("CONF:LTE:SIGN:DL:OCNG OFF")
    # UDCH→RMC 恢复 / 带宽热切之后，PSW 显示 CEST 只代表信令注册完成，
    # UE 未必已经被调度上行发射（154804.log CH6225 Pmin 档实证）。
    # 补一段 settle 再触发 MEV，避免把"未调度"当成"无发射"空耗 3 次重试。
    # 不新增配置键：沿用已定稿的 tpc_settle（默认 2.5s）；冷启动常规组合
    # 不加等待，避免长跑每组合多花 2.5s。
    if context in ("rmc_restore", "hotswitch"):
        _settle = max(0.0, float(cfg.get("tpc_settle", 2.5) or 2.5))
        if _settle:
            if log:
                log("[TX稳定] %s 场景等待 %.1fs 让 UE 上行稳定后再触发 MEV"
                    % (context, _settle))
            time.sleep(_settle)

    def one_shot():
        # 0) 先终止上一次测量，避免重触发时状态残留（ASRrun 同样每次 ABORt）
        write("ABORt:%s:MEV" % "LTE:MEAS")
        # 1) 触发一次单次测量（不 INIT 则 FETCh 只会返回 NAV）
        write(q["init"])
        # 2) 等待测量结束进入 RDY
        ok, state = wait_for(scpi, q["state"], lambda s: "RDY" in s.upper(),
                             20.0, 0.3, log, expect=RE_STAT)
        if not ok and log:
            log("[警告] MEV 20s 内未进入 RDY（当前=%s），仍尝试读取结果。" % state)
        # 3) 读取原始结果（保留原始串以解析首位 Reliability）
        raw_ma = query(q["mod_avg"]) if need_mod else ""
        raw_me = query(q["mod_ext"]) if need_mod else ""
        raw_ac = query(q["aclr"]) if need_aclr else ""
        rel_code, rel_text = parse_reliability(raw_ma or raw_ac or raw_me)
        # NCAP 占比：大片 NCAP（未捕获）= UE 根本没有上行发射，典型原因是
        # RMC/UDCH RB 配置与小区带宽失配（如小区按 10MHz 建立、RMC 仍 N50，
        # 组合却切到 1.4MHz）——真机 180539.log Run1 曾被误报 Overdriven。
        _ncap = 0
        _ntok = 0
        for _t in (raw_ma or "").split(",")[1:]:
            _t = _t.strip().upper()
            if _t:
                _ntok += 1
                if _t == "NCAP":
                    _ncap += 1
        d = {
            "state": state,
            "mev_ready": ok,
            "reliability": rel_code,
            "reliability_text": rel_text,
            "ncap_ratio": (_ncap / _ntok) if _ntok else 0.0,
            "mod_avg": parse_values(raw_ma) if need_mod else [],
            "mod_ext": parse_values(raw_me) if need_mod else [],
            "aclr": parse_values(raw_ac) if need_aclr else [],
            "queries": q,
        }
        d["raw"] = {k: ",".join("" if v is None else "%.6g" % v for v in d[k])
                    for k in ("mod_avg", "mod_ext", "aclr")}
        # 有效性判定：功率/EVM/频偏/ACLR 关键位若全为 None（INV/NAV）→ UE 未在发射
        checks = []
        if need_mod:
            checks += [at(d["mod_avg"], 17), at(d["mod_avg"], 2), at(d["mod_avg"], 15)]
        if need_aclr:
            checks += [at(d["aclr"], 3), at(d["aclr"], 5)]
        d["valid"] = any(v is not None for v in checks) if checks else True
        return d

    d = one_shot()
    attempt = 1
    while not d["valid"] and attempt <= retry:
        if log:
            log("[重试 %d/%d] 上行测量全 INV/NAV（Reliability=%s：%s）。"
                "切换信道后 UE 可能正在重同步/尚未被调度上行发射，"
                "%.1fs 后重新触发测量。" %
                (attempt, retry, d["reliability"], d["reliability_text"], gap))
        if gap:
            time.sleep(gap)
        _rel = d.get("reliability")
        _ncap = d.get("ncap_ratio", 0.0)
        if _rel == 3 and RAT is None:
            # —— 输入过驱 ——
            # 无论 NCAP 高低都要做这一步：真机 2026-12-04 10:17 log 组合 7/12
            # （B20/15MHz/低）连续 3 次都是 Rel=3 + NCAP 54%，落在旧的
            # "NCAP≤50%" 阈值之外，诊断根本没跑，白丢了一次定位机会。
            # 把 UE 降到闭环中等功率复测：若有效 ⇒ 链路正常、仅满功率把分析仪
            # 前端打饱和（该动仪表输入衰减/上行期望电平）；若仍无效 ⇒ 根本不是
            # 电平问题，而是上行没被调度。诊断值只写日志、不参与上报。
            try:
                _clt = float(cfg.get("ovd_clt_power", -10) or -10)
            except (TypeError, ValueError):
                _clt = -10.0
            try:
                for _c in ("CONF:LTE:SIGN:UL:TPC:SET CLOop",
                           "CONF:LTE:SIGN:UL:PCC:PUSCh:TPC:CLTPower %g"
                           % _clt):
                    scpi.write(_c)
                    if log:
                        log("[SCPI] " + _c)
                _diag = one_shot()
                if log:
                    log("[Overdriven诊断] Rel=3 且 NCAP 仅 %.0f%% → 降到 "
                        "CLTPower=%s dBm 复测：%s（%s）。%s"
                        % (_ncap * 100, "%g" % _clt,
                           "有效" if _diag["valid"] else "仍无效",
                           _diag["reliability_text"],
                           "链路正常、仅满功率过驱 → 应降仪表输入衰减或抬高"
                           "上行期望电平，而不是反复重发 MAXPower。"
                           if _diag["valid"] else
                           "降功率后仍无效 → 不是电平问题，查上行调度。"))
            except Exception as _e:
                if log:
                    log("[Overdriven诊断] 降功率诊断失败：%s"
                        % type(_e).__name__)
        # 完整重建「上行可测状态」再重发本档功率。灵敏度段残留的 OCNG /
        # 下行电平 / 功控 / 上行 RMC / 上行 EARFCN 会让本来能测的组合一直全
        # INV，仅重发功率清不掉 RX 口径（090944.log 组合 7/12 B20 15MHz 连测
        # 6 次全 Rel=3 INV 即此）。ensure_tx_meas_ready 内部已按本档下发功率
        # 并逐条 SYST:ERR? 校验。
        ensure_tx_meas_ready(scpi, cfg, band, bw, earfcn, power_mode, log,
                             ctx="重试 %d/%d" % (attempt, retry))
        # 旧实现重发功率后立刻 INIT：RMC 刚恢复时 UE 还没被调度上行，重试
        # 同样全 INV。沿用 tpc_settle 等待，冷启动场景重试才会走这里，不影响
        # 正常组合耗时。
        _rsettle = max(0.0, float(cfg.get("tpc_settle", 2.5) or 2.5))
        if _rsettle:
            time.sleep(_rsettle)
        d = one_shot()
        attempt += 1

    d["attempts"] = attempt
    d["diagnosis"] = diagnose_reliability(d["reliability"], cfg)
    # NCAP 大片出现时覆盖诊断。注意 NCAP 有两层含义：既可能是"没捕获到上行"，
    # 也可能是结构性"不适用"字段——B20/15MHz 的**有效**测量同样带 54% 的 NCAP
    # （2026-12-04 134221.log 与 133751.log 同一组合对比实证）。所以 Reliability=3
    # 时不能再按"UE 没发射"提示，否则会把"输入过驱"误导成"重新初始化仪表"。
    if not d["valid"] and d.get("ncap_ratio", 0.0) > 0.5:
        _ncap_pct = d["ncap_ratio"] * 100
        if d.get("reliability") == 3:
            d["diagnosis"] = (
                "Reliability=3（Overdriven，输入信号电平过高）+ 子帧大量 INV。\n"
                "NCAP 占比 %.0f%% 属结构性不适用字段，**不能**据此判定 UE 没发射"
                "（同一组合的有效测量同样是这个比例）。\n"
                "真实原因：满功率上行把 CMW 输入端打到饱和，量程/衰减不匹配。\n"
                "方向：降低上行期望电平或加大仪表输入衰减；重新初始化仪表无效。"
                % _ncap_pct)
        else:
            _head = ("大量子帧 NCAP（未捕获，占比 %.0f%%）→ UE 根本没有上行发射。\n"
                     % _ncap_pct)
            if context == "rmc_restore":
                # 154804.log：Pmin 灵敏度后立即恢复 RMC 再补测 TX，PSW=CEST 但
                # UE 未被调度上行；RMC N75/BAND 已正确下发，不该提示"初始化带宽不匹配"
                d["diagnosis"] = _head + (
                    "场景：Pmin 灵敏度后 UDCH→RMC 恢复完补测 TX。\n"
                    "信令已注册（CEST）不等于上行已调度：请确认恢复 RMC 后 OCNG 已 OFF、\n"
                    "TPC 已切回本档，再单独复测该频点；若稳定复现，查该频点上行链路/UE\n"
                    "在该带宽低端的发射能力。此时重新初始化仪表并不能解决。")
            elif context == "hotswitch":
                # 142823.log 组合 91：10→15MHz 热切后 PSW=ATT、RMC N75 已下发，
                # 但 15MHz 上行没真正建起来，同样不是"初始化带宽不匹配"
                d["diagnosis"] = _head + (
                    "场景：频段/带宽连接态热切后的首个 TX 组合。\n"
                    "PSW 显示 ATT 但新带宽的上行未真正建立：先查 UE 对该频段/带宽的\n"
                    "支持与该频点上行链路；不要仅凭本提示重新初始化（目标 BAND/RMC 已\n"
                    "按本组合正确下发）。")
            else:
                d["diagnosis"] = _head + (
                    "最可能：RMC/UDCH 的 RB 配置与当前小区带宽失配（例如初始化按 10MHz\n"
                    "建小区、RMC 仍 N50，组合却切到 1.4MHz）。请重新点【初始化仪表】\n"
                    "（初始化带宽须与待测组合带宽一致）后再测。")
    # Reliability=3(Overdriven) 但关键字段有有效读数 → 输入临界过载，实测值
    # （功率/EVM/ACLR）仍可用。记录警告后接受结果；仅关键字段全 INV/NAV 才重试/报错。
    d["overdriven_but_usable"] = bool(d["reliability"] == 3 and d["valid"])
    if d["overdriven_but_usable"] and log:
        log("[警告] MEV Reliability=3 Overdriven（输入临界过载），但功率/关键字段有效，"
            "已接受本次结果：%s" % d["diagnosis"])
    if not d["valid"] and log:
        log("[错误] MEV 结果经 %d 次测量仍全部无效（INV/NAV）。"
            "Reliability=%s：%s\n%s" %
            (attempt, d["reliability"], d["reliability_text"], d["diagnosis"]))
    return d


def measure_tx_rat(scpi, cfg, enabled, log=None, band="", pcl=None,
                   power_mode="high"):
    """WCDMA/GSM 通用 TX 测量：按驱动 tx_queries 逐键 INIT/等待/读取/解析。

    与 LTE 版 measure_tx 的差异：
      · 无 LTE 专属的 OCNG/ABORt:LTE/MSUBframes 配置（由驱动 meas_config 提供）；
      · 结果键随制式：GSM = power/phase/freq（MEV）+ orfs_sw/orfs_mod（SPEC
        独立测量，需第二次 INIT/等待/FETCh）；WCDMA = TRACe 树各键；
      · 重试时按本组合的功率工况重发：GSM 带 PCL 则重发 PCL 命令，否则重发
        驱动的 maxpower 命令（WCDMA ALL1 / GSM MAX）。
    返回 dict：power/phase/freq/orfs_sw/orfs_mod(有才测) + valid/reliability/
    state/attempts/raw/raw_map，键与 make_wide_row 的 GSM 分支对齐。
    """
    q = build_tx_queries(cfg)
    apply_mev_config(scpi, cfg, log, band=band)
    retry = max(0, min(5, _num_cfg(cfg, "mev_retry", 2, 0, 5, int)))
    gap = max(0.0, min(10.0, _num_cfg(cfg, "mev_retry_gap", 1.0, 0.0, 10.0)))

    def write(cmd):
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    def query(cmd):
        exp = RE_STAT if cmd.endswith(":STAT?") else RE_VALUE
        r = query_soft(scpi, cmd, expect=exp, log=log, ctx="TX测量(制式)")
        if log:
            log("%s -> %s" % (cmd, r))
        return r

    def wait_rdy(state_cmd):
        ok, state = wait_for(scpi, state_cmd, lambda s: "RDY" in s.upper(),
                             20.0, 0.3, log, expect=RE_STAT)
        if not ok and log:
            log("[警告] 测量 20s 内未进入 RDY（当前=%s），仍尝试读取结果。" % state)
        return ok, state

    def reset_power():
        """重试前重发本组合的功率命令（GSM=PCL，否则按当前功率档重发）。"""
        if pcl is not None:
            cmd, desc = RAT.pcl_command(band, pcl)
            write(cmd)
            if log:
                log("[功率] 重发 %s，等待稳定" % desc)
        elif power_mode in ("low",) or str(power_mode).startswith("custom:"):
            set_sens_power(scpi, cfg, power_mode, log, band)
        else:
            mp = RAT.maxpower_command(cfg)
            write(mp["set_max"])
        settle = max(0.0, float(cfg.get("tpc_settle", 2.5) or 2.5))
        if settle:
            time.sleep(settle)

    def one_shot():
        # GSM 的调制谱/开关谱与功率/相差/频差都出自同一轮 MEV（参考工具实测），
        # 一起取；若多个键指向同一条命令（GSM 的 MOD:AVER?），只查一次再复用。
        mev_keys = [k for k in ("power", "phase", "freq", "evm", "aclr",
                                "orfs_mod", "orfs_sw")
                    if k in q and k in enabled]
        # 频偏表回读 + 开关谱载波功率：不是独立指标（不进 enabled），只跟着
        # 调制谱/开关谱一起取——前者把 41 个结果槽映射到真实频偏，后者给 dBc
        # 换算的参考功率。缺了这两条，报告会把开关谱的 4 个点标成 ±0.1~0.4MHz。
        if any(k in mev_keys for k in ("orfs_mod", "orfs_sw")):
            mev_keys += [k for k in ("orfs_mod_ofr", "orfs_sw_ofr", "orfs_sw_sum")
                         if k in q]
        write(q["init"])
        ok, state = wait_rdy(q["state"])
        cache = {}
        raw_map = {}
        for k in mev_keys:
            cmd = q[k]
            if cmd not in cache:
                cache[cmd] = query(cmd)
            raw_map[k] = cache[cmd]
        # 仍走独立 Spectrum 测量的制式（当前无）：驱动给了 spec_init 才执行
        spec_keys = [k for k in getattr(RAT, "tx_spec_keys", ())
                     if k in q and k in enabled]
        if spec_keys and q.get("spec_init"):
            write(q["spec_init"])
            ok2, state2 = wait_rdy(q["spec_state"])
            raw_map.update({k: query(q[k]) for k in spec_keys})
            state = state2 if not ok else state
        if q.get("abort"):
            try:
                scpi.write(q["abort"])
            except Exception:
                pass
        d = RAT.parse_tx(raw_map)
        # 保留原始串给下游（断点续测可能要）——parse_tx 已经给了标量，
        # _make_rows_wcdma 直接读这些标量，不再走 LTE 式 at()。
        d.update({
            "state": state, "mev_ready": ok, "raw_map": raw_map, "queries": q,
            "reliability_text": "可靠性指示 %s（0=OK, 4=欠载, 7/8=无结果）"
                                % d.get("reliability", ""),
        })
        d["raw"] = {k: str(v) for k, v in raw_map.items()}
        return d

    d = one_shot()
    attempt = 1
    while not d.get("valid") and attempt <= retry:
        if log:
            log("[重试 %d/%d] 上行测量无效（Reliability=%s），%.1fs 后重发功率并"
                "重新触发。" % (attempt, retry, d.get("reliability", ""), gap))
        if gap:
            time.sleep(gap)
        reset_power()
        d = one_shot()
        attempt += 1
    d["attempts"] = attempt
    d["diagnosis"] = ("%s TX 结果无效（Reliability=%s）：UE 未在上行发射或"
                      "上行功率档驱动待核对。"
                      % ((RAT.key.upper() if RAT else "TX"),
                         d.get("reliability", "")))
    if not d.get("valid") and log:
        log("[错误] TX 结果经 %d 次测量仍无效（Reliability=%s）。" %
            (attempt, d.get("reliability", "")))
    return d


def _num_cfg(cfg, key, default, lo, hi, cast=float):
    """配置数值兜底读取：越界/非法回退默认值（与 measure_tx 内联逻辑一致）。"""
    try:
        v = cast(cfg.get(key, default))
    except (TypeError, ValueError):
        return cast(default)
    return v if lo <= v <= hi else cast(default)


# 注：sens_min_total_for() 已于 2026-12-01 删除（连同 sens_min_total /
# sens_min_total_low 两个配置键）。它按 REL? idx1 的百分比判"统计是否足够"，
# 但 idx1 实为吞吐量而非 TotalBlocks 百分比，语义错误；2026-11-25 起
# 有效性改由「响应里有没有 BLER 值」判定，此函数只剩自检在调用。


def measure_sensitivity(scpi, cfg, enabled=None, log=None, band="", bw="", hotspot=None,
                        theory_seed=None, power_mode="high", force_warmup=False):
    """灵敏度探底：自适应步进扫描，找满足 Throughput ≥ 门限的最低下行电平。

    判定量 = FETC:LTE:SIGN:EBLer:REL? 的第 2 值 Total Throughput(%)（idx 1，
    2026-11-25 实测对齐参考工具与协议，旧 idx4 判定量偏乐观已修正）；
    Throughput ≥ sens_throughput（默认 95%）判 PASS（与 ASRrun 参考工具一致），
    找仍满足该条件的最低 RS EPRE 电平。
    单点单次 FETC 查询，不再额外查 RELative?，避免响应错位风险并加快扫描。

    仪器设置/扫描的是 RS EPRE (dBm/15kHz)；报告换算为 Full Cell BW Pow (dBm)
    （CMW 手册 23.3.6 / PDF p.1708：P_full = P_rs + 10log10(12*N_RB)）。

    扫描策略（三级）：
      - 强信号区大步进 coarse 快速下降；首次越拐点(FAIL)回退到最后 PASS 点，
        切中步 near；再越拐点回退切精步 step(默认 0.1dBm)，精度到 0.1dB。
      - hotspot = 同频段同带宽上一信道的灵敏度(RS EPRE)，则从其上方 margin 起步、
        在 ±span 窗口内以 near 起步、拐点后切 step 精扫，避免每个信道都全窗重扫。
      - theory_seed = 该 (band,bw) 的 3GPP 理论 REFSENS(RS EPRE)，仅首个信道无
        实测 hotspot 时使用：从 seed+margin 起步但走 coarse 相位、下限仍为全局
        stop（不设窄 floor），兼顾"跳过强信号空扫"与"理论偏差时仍能探到底"。

    按当前 (band,bw) 从 3GPP 表取 UL LCRB@RBstart、DL 满 RB，切 UDCH 精确配置；
    测完切回 RMC 供后续 TX 组合使用。
    返回 dict：result(FullCellBW dBm) / result_epre(RS EPRE dBm, 供热点续扫) / table 等。
    """
    if "sensitivity" not in enabled:
        return None
    cmds = build_bler_commands(cfg, float(cfg["sens_start"]))
    # BLER 轮询间隔：CMW 的 STAT? 查询很轻（一次往返 <10ms），0.3s 一轮会让每个
    # 测量点平均多等 0.15s；实测 15 点/组合可省 ~1.5s。config 的 sens_poll 可调
    # （0.05~1.0），真机若有查询拥塞可调回 0.3。
    try:
        poll_gap = float(cfg.get("sens_poll", 0.15) or 0.15)
    except (TypeError, ValueError):
        poll_gap = 0.15
    poll_gap = max(0.05, min(poll_gap, 1.0))
    def w(cmd):
        if not cmd:                      # WCDMA/GSM 可能没有 subframes/timeout 命令
            return
        scpi.write(cmd)
        if log:
            log("[SCPI] " + cmd)

    def wlevel(v):
        """设置灵敏度扫描的下行电平（LTE=RS EPRE / WCDMA=CPICH / GSM=Cell Pow）。"""
        if RAT is None:
            w("CONF:LTE:SIGN:DL:RSEPre:LEVel %.1f" % v)
        else:
            w(RAT.bler_commands(cfg, v)["set_level"])

    def parse_sens(resp):
        """返回 (throughput, bler)。LTE 取 EBLer:REL 索引；其它制式由驱动解析。"""
        if RAT is None:
            vals = parse_values(resp)
            return at(vals, 1), at(vals, 3)
        d = RAT.parse_bler(resp)
        if not d or d.get("bler") is None:
            return None, None
        return 100.0 - d["bler"], d["bler"]

    # 切 UDCH 并下发 3GPP REFSENS 的 UL/DL RB（切 STYP 会掉线重连）
    # WCDMA/GSM 没有 RB/UDCH 概念，由驱动命令直接设功率，跳过这一步。
    rb_cfg = None
    if RAT is None:
        rb_cfg = apply_sens_rb(scpi, band, bw, cfg, log, recheck=reconnect_after_styp)
    # 设置 UE 上行发射功率档（大功率 MAXPower / 小功率 CLOop+CLTPower；
    # GSM 转成 PCL，band 决定 900 族还是 DCS 族）
    set_sens_power(scpi, cfg, power_mode, log, band)
    # 静态配置（一次）
    # OCNG ON：让未使用的 RB 填噪声，使 Full Cell BW Power 恒定、DL 总功率
    # 不随调度 RB 数漂移（手册 p.1709~1710）。仅 LTE 有 OCNG 概念。
    if RAT is None:
        w("CONF:LTE:SIGN:DL:OCNG ON")
    for _k in ("scope", "subframes", "timeout"):
        if cmds.get(_k):                 # WCDMA/GSM 统计长度由 BER 测量自身决定
            w(cmds[_k])
    # 配置校验：SYST:ERR? 清错误队列（对齐参考工具）——UDCH/RB/OCNG/功率
    # 配置如被仪表拒绝（缺选件等）在此处暴露而非测出全 INV 后才排查
    check_scpi_errors(scpi, log, "灵敏度配置(%s/%s/%s)" % (band, bw, power_mode))
    # 热点值提前解析（warmup 跳过判定与扫描起点共用）
    hot = None
    if hotspot is not None:
        try:
            hot = float(hotspot)
        except (TypeError, ValueError):
            hot = None
    # === EBLer warmup ===
    # 切 UDCH + 设好 TPC 后，UE 需要在当前上行功率下稳定 HARQ ACK/NACK 反馈。
    # 真机观察：小功率档（TPC -20dBm）第一次 EBLer INIT 测量 TotalBlocks 只有 80 多
    # （UE 上行反馈太弱 / 尚未稳定），BLER 被虚高到 19%，导致首信道从种子起步到
    # 退回全窗全是 FAIL、结果为空。先在 -85dBm 强信号下 warmup 一次 EBLer（INIT
    # → RDY → FETCh 丢弃），让 CMW + UE 在当前功率档下先完成一次完整测量，
    # 第二次 INIT 就能拿到 TotalBlocks=100 的准确统计。
    # 大功率档一般不需要 warmup，但加一次也无害。
    # 时长优化：同档热点续扫 = 本功率档刚在该频段上测过一个信道，UE/CMW 已在
    # 同一功率档下稳定测量过，warmup 纯属重复。
    # 2026-11-27 修正：原来只对 high 档跳过（power_mode == "high"），Pmin 档每个
    # 信道都白做一次预同步（一次 600 子帧 INIT，约 0.7s）。
    # 现改为「有同档热点就跳过」，Pmin 是否跟随由 sens_skip_warmup_low 控制
    # （默认 1=跳过；现场若发现 Pmin 首点统计不稳，改 0 即恢复旧行为）。
    # 切到新功率档后的首次测量（无同档热点）无论如何都要 warmup：小功率档首测
    # TotalBlocks 只有 80 多、BLER 虚高会让整轮判 FAIL。
    _skip_low = str(cfg.get("sens_skip_warmup_low", "1")).strip().lower() not in (
        "0", "false", "no", "")
    if force_warmup or hot is None:
        _need_warmup = True
    elif power_mode == "high":
        _need_warmup = False
    else:
        _need_warmup = not _skip_low
    _warmup_level = float(cfg["sens_start"])  # -85dBm 强信号
    _warmup_resp = ""
    if _need_warmup:
        wlevel(_warmup_level)
        w(cmds["init"])
        # 2026-11-27 真机事故（LTE_20261126_195411，跑 13.4 小时后在组合
        # 1629/7096 处）：这里原来用裸 query(timeout=2) 轮询，仪表瞬时未应答
        # 就抛 socket.timeout 穿透到 _measure_worker，整轮作废。预同步只是"热身"，
        # 失败不该终止整轮，故改用 wait_for（内部吞异常按 poll_gap 重试）并全程兜底。
        _warm_ok, _warm_st = wait_for(scpi, cmds["state_q"],
                                      lambda s: "RDY" in s.upper(),
                                      float(cfg.get("bler_timeout", 10)) + 2,
                                      poll_gap, log, query_timeout=2,
                                      expect=RE_STAT)
        _warmup_resp = ""
        try:
            _warmup_resp = scpi.query(cmds["fetch"], timeout=5, expect=RE_VALUE)
        except Exception as exc:
            if log:
                log("[EBLer warmup] 取预同步结果失败：%s — 继续测量（扫描自带重测兜底）"
                    % exc)
        if log:
            log("[EBLer warmup] 小功率档预同步 1 次（丢弃）%s，FETC=%s"
                % ("" if _warm_ok else "[STAT 未就绪，继续]", _warmup_resp[:60]))
    elif log:
        log("[EBLer warmup] %s 档热点续扫：UE 已在该功率档稳定，跳过预同步（省 ~0.7s）"
            % SENS_POWER_LABELS.get(power_mode, power_mode))

    def fnum(key, default):
        try:
            return abs(float(cfg.get(key, default))) or default
        except (TypeError, ValueError):
            return default
    start = float(cfg["sens_start"])
    stop = float(cfg["sens_stop"])
    coarse = fnum("sens_coarse", 5.0)
    near = fnum("sens_near", 1.0)
    fine = fnum("sens_step", 0.1)
    # GSM 灵敏度判定按 TS 51.010 是 ±1dB 精度，0.5dB 二分足够；0.1dB 要在
    # 5dB 粗扫窗口里多花 2~3 个点/档。显式配 sens_step 时以配置为准。
    if (RAT is not None and RAT.key == "GSM"
            and not str(cfg.get("sens_step", "")).strip()):
        fine = 0.5
    thr = float(cfg.get("sens_throughput", 95))  # Throughput 门限(%)，PASS 条件 TPut ≥ thr
    # GSM 的判据是 BER（越小越好），换算成等价 Throughput 门限 = 100 - BER 上限：
    # TS 51.010 语音 RBER ≤ 2.439% → 97.561%，比通用 95% 更严格、也更符合标准。
    if RAT is not None:
        _ber_lim = getattr(RAT, "sens_ber_limit", None)
        if callable(_ber_lim):
            try:
                thr = 100.0 - float(_ber_lim())
            except (TypeError, ValueError):
                pass
    # 统计有效性 = REL? 响应含 BLER 值（idx3）：无块计数（"0,0,,,,"）时 TPut
    # 不可信，该点自动重测一次；仍无效则作为弱侧边界参与定界，不再往更弱
    # 方向下探（真机 124004.log 已证实下探会把 UE 探掉线）。
    # （旧 sens_min_total 按 TotalBlocks 百分比判有效——2026-11-25 核实 REL?
    # idx1 实为吞吐量而非块数百分比，该机制语义有误已移除；配置键保留兼容。）
    # UE 掉线特征门限：TPut 低于该值时再查 PSW:STAT 确认是否真脱网；
    # 仅 TPut 低不足以判掉线（真机 145949.log 证实会误杀 bisect、结果虚好）。
    try:
        drop_total = float(cfg.get("sens_drop_total", 10) or 10)
    except (TypeError, ValueError):
        drop_total = 10.0
    drop_total = max(0.0, min(drop_total, 100.0))
    # 全局参数 + 热点独立参数（向后兼容：config.json 没配 hotspot_coarse/seed_margin 时
    # 分别回退到 sens_coarse 和 sens_hotspot_margin 的旧语义）
    hs_margin = fnum("sens_hotspot_margin", 3.0)
    hs_span = fnum("sens_hotspot_span", 3.0)
    hs_coarse = fnum("sens_hotspot_coarse", 2.0) or coarse
    # seed_margin 独立参数，未显式配置时沿用 hs_margin（向后兼容：旧版本只用一个 margin
    # 同时服务种子起步和热点续扫）；用户显式配 sens_seed_margin 时才生效。
    _seed_raw = cfg.get("sens_seed_margin")
    if _seed_raw is None or str(_seed_raw).strip() == "":
        seed_margin = hs_margin
    else:
        seed_margin = fnum("sens_seed_margin", hs_margin)
    if log:
        if RAT is None:
            log("[灵敏度判定] 标准：Throughput >= %.1f%%（FETC:LTE:SIGN:EBLer:REL? "
                "第2值 Total TPut，%s 档）" % (thr, power_mode))
        else:
            # 非 LTE 制式的判据是 BER/BLER（越小越好），换算成等价 TPut 门限比较。
            _bl = getattr(RAT, "sens_ber_limit", None)
            try:
                _bl_v = float(_bl()) if callable(_bl) else (100.0 - thr)
            except (TypeError, ValueError):
                _bl_v = 100.0 - thr
            log("[灵敏度判定] 标准：BER <= %.2f%%（%s，%s 档；等价 TPut >= %.2f%%）"
                % (_bl_v, RAT.bler_commands({}, -100)["fetch"], power_mode, thr))

    ascending = stop > start
    # 扫描中是否确已把 UE 探到脱网（PSW=ON）。收尾据此决定是否在强信号下
    # 耐心等待自恢复；未脱网的组合零开销跳过（避免拖慢正常组合）。
    ue_dropped = False
    seed = None
    if theory_seed is not None:
        try:
            seed = float(theory_seed)
        except (TypeError, ValueError):
            seed = None
    # steps 字典构建：热点续扫覆盖 coarse 步长为更小的 hs_coarse，
    # 种子起步用全局 coarse，全窗扫描也用全局 coarse。
    if hot is not None and ascending is False:
        # 实测热点（同频段上一信道）：已有先验值，用 hs_coarse 步长快速逼近拐点，
        # 首次越拐点即触发二分精扫（不再走 near→fine 线性扫）。
        # 典型窗口宽度 = hs_margin + hs_span ≈ 6dB，hs_coarse=2dB 约 3-4 步到位。
        level = max(stop, min(start, hot + hs_margin))
        floor = max(stop, hot - hs_span)
        phase = "coarse"
        steps = {"coarse": hs_coarse, "near": near, "fine": fine}
        if log:
            log("[灵敏度扫描] %s/%s 热点续扫：起点 %.1f (上次 %.1f +%.0f)，"
                "续扫窗口 [%.1f, %.1f] dBm RS EPRE（粗步 %.1f → 拐点后 0.1dB 二分精扫）" %
                (band_label(band), bw_label(bw), level, hot, hs_margin,
                 floor, level, hs_coarse))
    elif seed is not None and ascending is False:
        # 理论种子（首信道）：从种子值+seed_margin 起步，走 coarse 相位、下限仍为全局
        # stop，不设窄 floor。跳过 -85 起的强信号空扫（省约 13s），理论值与实际偏差
        # 较大时 coarse 大步进仍能快速找到拐点后二分。
        level = max(stop, min(start, seed + seed_margin))
        floor = stop
        phase = "coarse"
        steps = {"coarse": coarse, "near": near, "fine": fine}
        if log:
            log("[灵敏度扫描] %s/%s 理论种子起步：起点 %.1f (3GPP REFSENS %.1f +%.0f)，"
                "粗步 %.1f → 拐点后 0.1dB 二分精扫，下限 %.1f dBm RS EPRE" %
                (band_label(band), bw_label(bw), level, seed, seed_margin,
                 coarse, floor))
    else:
        level = start
        floor = stop
        phase = "coarse"
        steps = {"coarse": coarse, "near": near, "fine": fine}
        if log:
            log("[灵敏度扫描] %s/%s 全窗扫描：起点 %.1f，粗步 %.1f → 拐点后 0.1dB 二分精扫，"
                "下限 %.1f dBm RS EPRE" %
                (band_label(band), bw_label(bw), level, coarse, floor))

    table = []
    result = None            # 最后满足门限的电平（RS EPRE）
    last_pass = None
    seen = set()             # 已探测电平（二分时避免重复点）
    lo = hi = None           # 二分窗口：lo=FAIL/无效(弱侧), hi=PASS(强侧)
    weak_floor = None        # 无效点弱边界：精扫只在 >该电平一侧进行，绝不继续下探
    bisect_ok = not ascending  # 下降扫描启用二分精扫；上升扫描沿用原线性
    _inv_recovered = False     # 首点无统计块时只尝试"恢复 UE + 重测"一次，防死循环
    guard = 0
    while guard < 200:
        guard += 1
        wlevel(level)
        w(cmds["init"])
        ok, st = wait_for(scpi, cmds["state_q"],
                          lambda s: "RDY" in s.upper(),
                          float(cfg["bler_timeout"]) + 3.0, poll_gap, log,
                          expect=RE_STAT)
        resp = query_soft(scpi, cmds["fetch"], expect=RE_VALUE, log=log,
                          ctx="灵敏度取数")
        if log:
            log("[SCPI] %s -> %s" % (cmds["fetch"], resp))
        tput, bler = parse_sens(resp)
        # FETC:EBLer:REL? 返回 6 值（2026-11-25 对齐 ASRrun 参考工具与协议实测确认）：
        #   Rel(0), TotalTPut%(1), DTX%(2), BLER%(3), 副统计(4), 副统计(5)
        # idx3 = 100 - idx1 恒成立（BLER+TPut=100）。协议判定量（TS 36.521
        # DL-SCH 总吞吐 ≥95%）= idx1：参考工具组合1 -125.3 响应 idx1=95.556
        # 与其数据表 TPut=95.56 完全吻合；旧代码取 idx4 是另一个略偏乐观的量
        # （-125.4 处 idx1=94.26 应 FAIL 而 idx4=95.22 假 PASS），本日修正。
        # 非 LTE 制式由 parse_sens() 走驱动解析（BLER → 等价 TPut）。
        # 统计无效（响应形如 "0,0,,,,"，无块计数 → TPut 不可信）自动重测一次，
        # 仍无效才判该点为无效点（弱边界）。
        if bler is None:
            if log:
                log("[灵敏度扫描] %.1f dBm 无统计块（BLER 缺失），重测一次" % level)
            w(cmds["init"])
            ok, st = wait_for(scpi, cmds["state_q"],
                              lambda s: "RDY" in s.upper(),
                              float(cfg["bler_timeout"]) + 3.0, poll_gap, log,
                              expect=RE_STAT)
            resp = query_soft(scpi, cmds["fetch"], expect=RE_VALUE, log=log,
                              ctx="灵敏度重测取数")
            if log:
                log("[SCPI] %s -> %s" % (cmds["fetch"], resp))
            tput, bler = parse_sens(resp)
        sample_ok = (bler is not None)
        passed = sample_ok and (tput is not None and tput >= thr) and ok   # ≥门限(默认 95%)
        table.append({"level": level,
                      "level_bw": epre_to_fullbw(level, bw) if RAT is None else level,
                      "throughput": tput, "bler": bler, "sample_ok": sample_ok,
                      "invalid": not sample_ok,
                      "state": st, "pass": passed,
                      "phase": "bisect" if phase == "bisect" else phase,
                      "raw": resp})
        seen.add(round(level, 3))
        # 方案 A 修正：TotalBlocks 低本身不足以判掉线——极弱信号下 UE 仍在网
        # 但收不到 PDCCH，Total 同样会掉到 0~2%（真机 145949.log 证实：4 次
        # 粗扫 FAIL 点 Total=0~0.17% 被误判掉线，bisect 全被跳过，10MHz 结果
        # 虚好 4.3dB）。必须用 PSW:STAT 确认 UE 确实脱网（ON）才标记 dropped。
        _psw = ""
        _psw_queried = False
        if tput is not None and tput < drop_total:
            try:
                _psw = scpi.query(conn_query(), timeout=2.0, expect=RE_PSW)
                _psw_queried = True
            except Exception:
                _psw = ""
            table[-1]["psw"] = _psw
        if _psw_queried and str(_psw).strip() and not conn_ready(_psw):
            # UE 确实脱网：该点 EBLer 无意义，立即停止，不当弱边界反复二分
            ue_dropped = True
            table[-1]["dropped"] = True
            if log:
                log("[灵敏度扫描] %.1f dBm TPut=%s%% < %.0f%% 且 UE 已脱网"
                    "（%s=%s），判定掉线，停止二分与下探；保留上一有效电平 %s dBm" %
                    (level, fmt(tput, 2) or "--", drop_total, conn_query(),
                     str(_psw).strip(), fmt(result, 1) or "--"))
            break
        if _psw_queried and str(_psw).strip() and conn_ready(_psw):
            # UE 仍在网：TPut 低只是信号弱（真实 FAIL），按普通 FAIL/无效点继续
            # 走下面的定界逻辑，绝不误判掉线（避免假改善）。
            if log:
                log("[灵敏度扫描] %.1f dBm TPut=%s%% < %.0f%% 但 UE 仍在网"
                    "（%s=%s），继续定界" %
                    (level, fmt(tput, 2) or "--", drop_total, conn_query(),
                     str(_psw).strip()))
        if not sample_ok:
            # 统计无效（重测后仍无块计数）：该点数据不可信，既不能当 FAIL 拐点，
            # 也不能继续往更弱方向下探（真机证明会探掉线、后续全盘失败）。
            # 真机 085027.log 组合1（1.4M/低）实证根因：coarse 5dB 大步直接跳进
            # 失步区（-122.6→-127.6）UE 瞬间失步，此后所有电平统计全空，弱边界
            # 层层收窄把结果塌缩在 coarse PASS 点（早停 2.7dB，参考工具同点
            # 1dB 步进全程有效统计、真实拐点 -125.3）。对策：非二分相位的首次
            # 无效点 → 退回上一有效 PASS 电平、改 1dB 步进重降（UE 对渐变信号
            # 始终保持跟踪）；1dB 步进仍命中无效点才作为弱边界进入二分定界。
            if phase not in ("bisect", "near") and last_pass is not None \
                    and bisect_ok:
                if log:
                    log("[灵敏度扫描] %.1f dBm 统计无效（coarse 大步跳进失步区），"
                        "退回上一有效电平 %.1f 改 %.1fdB 步进重降（保持 UE 跟踪）" %
                        (level, last_pass, near))
                level = last_pass
                phase = "near"
                continue
            if phase == "bisect" and lo is not None and hi is not None:
                if log:
                    log("[灵敏度扫描] %.1f dBm 统计无效（无块计数），"
                        "作为二分弱边界，窗口收窄 [%.1f, %.1f]，不再往更弱下探" %
                        (level, level, hi))
                lo = level
                weak_floor = level
            elif last_pass is not None and bisect_ok:
                lo, hi, phase = level, last_pass, "bisect"
                weak_floor = level
                if log:
                    log("[灵敏度扫描] %.1f dBm 统计无效（无块计数），"
                        "作为弱边界启动 0.1dB 精扫 [%.1f, %.1f]（不再往更弱下探；"
                        "上一有效电平 %s dBm）" %
                        (level, lo, hi, fmt(result, 1) or "--"))
            else:
                # 【首点无统计块兜底】没有任何强边界可退：典型场景是组合的第一档
                # （Pmax）首点 —— 切信道 + 切 TPC MAXPower 之后 UE 恰好掉网，EBLer
                # INIT 时 UE 根本没有上行，REL? 整窗无有效块（"19,INV,..."）。
                # 旧逻辑在这里直接 break，整档永久空值：真机 173610.log 组合
                # 384/1792/3540/4712/4896/5374/5610/6262/6641/7068 共 10 例 +
                # 175534.log 8 例，**全部落在 Pmax 档的第 1 个回读点**，Pmin 档
                # 7096 次零发生。而收尾阶段能把 UE 救回来（AT CFUN=0→1 → CEST），
                # 说明掉的只是 UE、仪表与走线都是好的 —— 该点本可重测。
                # 故此处先查 PSW：确认脱网就先拉回强信号重注册，再重测同一电平。
                if not _inv_recovered:
                    _inv_recovered = True
                    _psw_i = ""
                    try:
                        _psw_i = scpi.query(conn_query(), timeout=2.0,
                                            expect=RE_PSW)
                    except Exception:
                        _psw_i = ""
                    if _psw_i and not conn_ready(_psw_i):
                        if log:
                            log("[灵敏度扫描] %.1f dBm 无统计块且 UE 已脱网（%s）"
                                "→ 拉回强信号重注册后重测该点（不丢整档）" %
                                (level, str(_psw_i).strip()))
                        w(dl_level_cmd(cfg, cfg.get("sens_start", -85)))
                        _rec_ok = True
                        try:
                            ensure_registered(scpi, log, cfg=cfg)
                        except ScpiError:
                            _rec_ok = bool(at_recover_ue(scpi, cfg, log))
                        if _rec_ok:
                            # 丢弃这次无效点（重测会重新入表），电平不变继续
                            table.pop()
                            seen.discard(round(level, 3))
                            continue
                        if log:
                            log("[灵敏度扫描] UE 未能恢复注册，停止本档扫描"
                                "（该档保留空值，由上层重扫兜底）")
                    elif _psw_i and "CEST" not in str(_psw_i).upper():
                        # 【在网但未连接】PSW=ATT 只代表 EPS 附着，RRC 未必连接：
                        # 此时 UE 没有活动上行，EBLer 整窗拿不到块（19,INV）。
                        # 真机 18:46 那轮 6 例属此类（UE 一直 ATT，切到 Pmin 重设
                        # TPC 后立刻正常）→ 先 ACT CONN 升 CEST，再原电平重测该点。
                        if log:
                            log("[灵敏度扫描] %.1f dBm 无统计块且 UE 仅在网未连接"
                                "（%s）→ 触发 ACT CONN 升连接态后重测该点" %
                                (level, str(_psw_i).strip()))
                        _st_up = ensure_connected(scpi, log)
                        if _st_up and "CEST" in str(_st_up).upper():
                            table.pop()
                            seen.discard(round(level, 3))
                            continue
                        if log:
                            log("[灵敏度扫描] UE 仍未进入连接态（%s），停止本档扫描"
                                "（该档保留空值，由上层重扫兜底）"
                                % (str(_st_up).strip() or "无响应"))
                if log:
                    log("[灵敏度扫描] %.1f dBm 统计无效（无块计数），"
                        "无有效强边界可定界，停止继续下探；保留上一有效电平 %s dBm" %
                        (level, fmt(result, 1) or "--"))
                break
        elif passed:
            result = level
            last_pass = level
            if phase == "bisect":
                hi = level
        else:
            if phase != "bisect" and last_pass is not None and bisect_ok:
                # coarse 首次越拐点：锁定二分窗口 [本次FAIL, 上次PASS]，随后
                # 在 <=coarse 的窗口内二分到 0.1dB 精度（约 log2(coarse/fine)
                # 个点），取代原 near+fine 线性扫描（后者最多 near/fine+10 点）。
                lo, hi, phase = level, last_pass, "bisect"
                if log:
                    log("[灵敏度扫描] 拐点出现于 %.1f dBm，二分精扫窗口 [%.1f, %.1f] "
                        "（0.1dB 精度）" % (level, lo, hi))
            elif phase == "bisect":
                lo = level
            elif level != start and not ascending:
                # 起点即 FAIL（理论种子偏高 / UE 灵敏度远差于理论）：退回全窗起点重扫
                if log:
                    log("[灵敏度扫描] 起点 %.1f dBm 即 FAIL，退回全窗起点 %.1f 重扫" %
                        (level, start))
                level = start
                continue
            else:
                break
        if phase == "bisect":
            if lo is None or hi is None or (hi - lo) <= fine + 1e-9:
                break
            # 窗口过宽（典型 coarse=5dB 触发 bisect 时 5dB 宽）：首次 bisect 迭代
            # 不在中点，而是从 FAIL 侧往里 hs_coarse 步缩窗，避免首个 mid 直接
            # 打到 FAIL 区浪费 1 次测量（后续 bisect 自动收敛到 0.1dB）。
            _first_bisect = not any(r.get("phase") == "bisect" for r in table)
            if _first_bisect and (hi - lo) > 2 * hs_coarse:
                mid = round(lo + hs_coarse, 1)
            else:
                mid = round((lo + hi) / 2.0, 1)
            if mid in seen or mid <= lo or mid >= hi:
                # 中点已测或落到边界：在 (lo,hi) 内找最近的 0.1 网格未测点
                cand = round(lo + fine, 1)
                while cand < hi and (cand in seen or cand <= lo):
                    cand = round(cand + fine, 1)
                if cand >= hi or cand in seen:
                    break
                mid = cand
            # 弱边界硬约束：任何情况下都不再探测 <= 无效点的电平（防 UE 掉线）
            if weak_floor is not None and mid <= weak_floor:
                break
            level = mid
        else:
            nxt = level + steps[phase] if ascending else level - steps[phase]
            if (ascending and nxt > floor) or (not ascending and nxt < floor):
                # 最后一步越过 floor：若尚未测到 floor，则钳到 floor 再测一次，
                # 否则极端偏差（UE 灵敏度远差于理论）时拐点夹在最后一点与 floor
                # 之间，不测 floor 就 break 会漏探到底。
                if abs(level - floor) < 1e-6:
                    break
                nxt = floor
            level = round(nxt, 3)   # 0.1 步进避免浮点累积漂移
    # === 扫描收尾：先拉回强信号，再决定是否需要切回 RMC / 重附着 ===
    # 真机 151333.log 证实旧顺序有严重耗时问题：扫描停在 -123dBm 弱信号时
    # 先下发 STYP RMC，把仍在网 UE 搞掉线，随后 ACT CONN 5s 失败→重建小区，
    # 组合 1/3 各白耗 ~15s。用户确认的正确流程：同带宽测完一个信道后，
    # 先把 RS EPRE 恢复到初始强信号，直接切下一信道再调电平测，无需重走注册。
    try:
        _strong = float(cfg.get("sens_start", -85))
    except (TypeError, ValueError):
        _strong = -85.0
    w(dl_level_cmd(cfg, _strong))
    if log:
        log("[灵敏度收尾] 下行电平先恢复到初始强信号 %.1f dBm"
            "（供下一信道直接切换，避免弱信号下切 STYP 掉线）" % _strong)
    time.sleep(0.5)  # 让仪表电平生效、UE 测量到强信号后再判断注册态

    # 扫描把 UE 探掉线时（152654.log 组合 3 高信道）：UE 从极弱信号失步后，
    # 强信号下需要数秒重新同步（真机重建后 6s 内自行 ATT）。旧逻辑仅 sleep 0.5s
    # 就查一次 PSW，恰逢仪表忙超时 → 空状态被当掉线 → 立即 ACT CONN 5s 全 ON
    # → 白耗 18s 重建小区。此处改为在强信号下耐心轮询等 UE 自恢复，wait_for
    # 容忍单次查询超时；恢复即跳过重附着/重建，未恢复才走下面的 reconnect。
    if ue_dropped:
        try:
            _recov = max(1.0, min(15.0, float(cfg.get("attach_settle", 2) or 2) * 3))
        except (TypeError, ValueError):
            _recov = 6.0
        if log:
            log("[灵敏度收尾] 扫描中 UE 已脱网，强信号下等待最多 %.1fs 让其自行重同步"
                "（避免查询超时误判后直接重建小区）" % _recov)
        _ok_self, _st_self = wait_for(scpi, conn_query(), conn_ready,
                                      _recov, 0.5, log, query_timeout=2.0,
                                      expect=RE_PSW)
        if _ok_self:
            if log:
                log("[灵敏度收尾] UE 已在强信号下自行恢复注册（%s），跳过重附着/重建小区" %
                    _st_self)
            ue_dropped = False   # 已恢复，下面 reconnect 会零开销返回

    # 只有本轮还勾选了 TX 指标时，后续 TX 组合才需要 RMC 满 RB 连接：
    # 此时已在强信号下切 RMC，不会把 UE 搞掉线（弱信号切 STYP 才是根因）。
    # 纯灵敏度场景完全不切 RMC——下一信道的 apply_sens_rb 会自行重配，
    # 同带宽换信道 UE 本就保持注册（151333.log 组合 2/5/6 已证实）。
    # WCDMA/GSM 没有 RMC/UDCH/OCNG 这些 LTE 概念：旧代码在 GSM 轮次里照样发
    # STYP RMC + RMC:DL/UL + OCNG OFF 五条，仪表逐条报错（2026-12-01 17:07
    # log 组合 1~3 实录），纯属白花时间。
    need_rf = bool(enabled & {"maxpower", "aclr", "evm", "freqerr"})
    if need_rf and RAT is None:
        for cmd in restore_rmc_commands(cfg, bw, band=band):
            w(cmd)
        if log:
            log("[灵敏度RB] 已恢复 RMC 连接（本轮含 TX 指标，强信号下切换）")

    # 轻量注册复查：强信号下若 UE 仍在网则零开销返回（不重附着、不重建小区）；
    # 仅当扫描确已把 UE 探掉线时，才在强信号下 ACT CONN 秒级恢复。
    if reconnect_after_styp:
        try:
            reconnect_after_styp(scpi, log, cfg=cfg,
                                 retune_ctx={"band": band, "bw": bw, "earfcn": None})
        except Exception as exc:
            raise ScpiError(
                "灵敏度测完后 UE 在强信号下仍无法恢复注册（含快速重建小区）：%s。"
                "已中止以避免后续无效数据。" % exc)
    result_bw = epre_to_fullbw(result, bw) if RAT is None else result
    if RAT is None:
        _rb_desc = "%s/%s UL %d@%d DL满RB%d [%s]" % (
            band_label(band), bw_label(bw),
            rb_cfg.get("rb_applied", rb_cfg["rb"])[0],
            rb_cfg.get("rb_applied", rb_cfg["rb"])[1], rb_cfg["dl_rb"],
            rb_cfg.get("mode", "RMC"))
        _criterion = "Throughput >= %.1f%%" % thr
        _level_label = "Full Cell BW Pow (dBm)"
    else:
        # WCDMA 12.2kbps RMC / GSM：无 RB 概念，电平直接是 CPICH/小区功率
        _rb_desc = "%s / %s RMC" % (RAT.band_label(band, RAT.load_bands()[0].get(band, {})),
                                    RAT.label)
        # 判据文案必须与开始扫描时那条一致（否则日志里先「BER <= 2.44%」
        # 后「BLER <= 2.4%」，同一轮出现两种写法）。GSM 用 TS 51.010 的
        # 2.439%，其余借 100-throughput 折算。
        _bl = getattr(RAT, "sens_ber_limit", None)
        try:
            _bl_v = float(_bl()) if callable(_bl) else max(0.0, 100.0 - thr)
        except (TypeError, ValueError):
            _bl_v = max(0.0, 100.0 - thr)
        _criterion = "%s <= %.2f%%" % ("BER" if RAT.key == "GSM" else "BLER", _bl_v)
        _level_label = "CPICH Power (dBm)" if RAT.key == "WCDMA" else "Cell Power (dBm)"
    if log:
        if result is None:
            # 整档没拿到任何有效点（UE 半路掉线/无块计数）：明确写出来，
            # 不要再显示成「完成：1 点，电平=-- dBm」让人误以为测到了。
            log("[灵敏度扫描] 未测得灵敏度：%d 点全部无效，本档留空"
                "（判定标准 %s）" % (len(table), _criterion))
        else:
            log("[灵敏度扫描] 完成：%d 点，电平=%s dBm，判定标准 %s" %
                (len(table), fmt(result, 1), _criterion))
    if RAT is None:
        # LTE：仪器扫的是 RS EPRE，报告换算 Full Cell BW，判据量 TPut
        _raw = "\n".join("RS %s / FullBW %s dBm | TPut=%s%% | %s" %
                         (fmt(r["level"], 1), fmt(r["level_bw"], 2),
                          fmt(r["throughput"]), "PASS" if r["pass"] else "FAIL")
                         for r in table)
    else:
        _raw = "\n".join("%s %s dBm | %s=%s%% | %s" %
                         (_level_label, fmt(r["level"], 1),
                          "BER" if RAT.key == "GSM" else "BLER",
                          fmt(r.get("bler")),
                          "PASS" if r["pass"] else "FAIL")
                         for r in table)
    return {"result": result_bw, "result_epre": result, "threshold": thr,
            "criterion": _criterion,
            "level_label": _level_label, "table": table,
            "power_mode": power_mode,
            "rb_config": _rb_desc,
            "raw": _raw}


# ----------------------------------------------------------------------------
# 结果整理：把测量数据变成表格行
# ----------------------------------------------------------------------------


def _make_rows_gsm(data, limits=None):
    """GSM 长表行：功率/相差/频差/开关谱/调制谱/电流/灵敏度。"""
    limits = limits or {}
    rows = []

    def judge_max(v, lim):
        if v is None or lim in (None, ""):
            return ""
        try:
            return "PASS" if abs(v) <= float(lim) else "FAIL"
        except (TypeError, ValueError):
            return ""

    def _orfs_label(base, off):
        """把最差点频偏拼进名称：ORFSw (Switching) @+1.4MHz。

        开关谱/调制谱仪表给的是 41 槽数组（真正有值的是频偏表里的点：调制谱
        11 个、开关谱 7 个），表里只放最差值一个数；把最差点位置带上，排查时
        才知道是近端还是远端超限。
        """
        if off is None or off == "":
            return base
        try:
            return "%s @%+.1fMHz" % (base, float(off))
        except (TypeError, ValueError):
            return base

    rows.append(["功率", "Power (TX)", fmt(data.get("power")), "dBm", ""])
    rows.append(["相差", "相位误差 RMS", fmt(data.get("phase")), "deg", ""])
    rows.append(["频差", "载波频率误差", fmt(data.get("freq")), "Hz",
                 judge_max(data.get("freq"), limits.get("freq_lim"))])
    # 开关谱：仪表给 dBm（绝对），换 dBc 后与 -60dBc 掩模同口径；括号里附绝对值
    _sw_db = data.get("orfs_sw_dbm")
    _sw_txt = fmt(data.get("orfs_sw"))
    if _sw_txt and _sw_db is not None:
        _sw_txt = "%s (%s dBm)" % (_sw_txt, fmt(_sw_db, 1))
    rows.append(["开关谱", _orfs_label("ORFSw (Switching)",
                                    data.get("orfs_sw_offset_mhz")),
                 _sw_txt, "dBc", ""])
    rows.append(["调制谱", _orfs_label("ORFSm (Modulation)",
                                    data.get("orfs_mod_offset_mhz")),
                 fmt(data.get("orfs_mod")), "dB", ""])
    psu = data.get("psu_high") or data.get("psu") or {}
    if psu:
        rows.append(["电流", "对应电流 (发射)", fmt(psu.get("current"), 1), "mA", ""])
        if psu.get("voltage") is not None:
            rows.append(["电流", "电源电压", fmt(psu.get("voltage"), 3), "V", ""])
    sens = data.get("sensitivity") or {}
    if sens:
        rows.append(["灵敏度", "灵敏度 (BER 探底)", fmt(sens.get("result"), 2), "dBm",
                     judge_max(sens.get("result"), limits.get("sens_lim"))])
    return rows


def _make_rows_wcdma(data, limits=None):
    """WCDMA 长表行：直接用 parse_tx 标量（对齐 CMW500 手册）。

    parse_tx 返回 power/evm/freq/phase（MOD:AVER?）和 aclr_*（SPEC:AVER? dBc）。
    不再走 LTE 式 at(ma, idx) 硬编码——MOD:AVER? 和 SPEC:AVER? 结构完全不同。
    """
    limits = limits or {}
    rows = []

    def judge_max(v, lim):
        if v is None or lim in (None, ""):
            return ""
        try:
            return "PASS" if abs(v) <= float(lim) else "FAIL"
        except (TypeError, ValueError):
            return ""

    def judge_min(v, lim):
        if v is None or lim in (None, ""):
            return ""
        try:
            return "PASS" if v >= float(lim) else "FAIL"
        except (TypeError, ValueError):
            return ""

    rows.append(["功率", "Power (TX)", fmt(data.get("power")), "dBm", ""])
    rows.append(["EVM", "EVM RMS", fmt(data.get("evm")), "%",
                 judge_max(data.get("evm"), limits.get("evm_lim"))])
    rows.append(["相差", "相位误差 RMS", fmt(data.get("phase")), "deg", ""])
    rows.append(["频差", "载波频率误差", fmt(data.get("freq")), "Hz",
                 judge_max(data.get("freq"), limits.get("freq_lim"))])
    rows.append(["ACLR", "UTRA1 下邻道 (-5MHz)", fmt(data.get("aclr_utra1_lo")), "dBc",
                 judge_min(data.get("aclr_utra1_lo"), limits.get("aclr_lim"))])
    rows.append(["ACLR", "UTRA1 上邻道 (+5MHz)", fmt(data.get("aclr_utra1_hi")), "dBc",
                 judge_min(data.get("aclr_utra1_hi"), limits.get("aclr_lim"))])
    rows.append(["ACLR", "UTRA2 下邻道 (-10MHz)", fmt(data.get("aclr_utra2_lo")), "dBc",
                 judge_min(data.get("aclr_utra2_lo"), limits.get("aclr_lim"))])
    rows.append(["ACLR", "UTRA2 上邻道 (+10MHz)", fmt(data.get("aclr_utra2_hi")), "dBc",
                 judge_min(data.get("aclr_utra2_hi"), limits.get("aclr_lim"))])
    psu = data.get("psu_high") or data.get("psu") or {}
    if psu:
        rows.append(["电流", "对应电流 (发射)", fmt(psu.get("current"), 1), "mA", ""])
        if psu.get("voltage") is not None:
            rows.append(["电流", "电源电压", fmt(psu.get("voltage"), 3), "V", ""])
    sens = data.get("sensitivity") or {}
    if sens:
        rows.append(["灵敏度", "灵敏度 (BER 探底)", fmt(sens.get("result"), 2), "dBm",
                     judge_max(sens.get("result"), limits.get("sens_lim"))])
    return rows


def make_rows(data, limits=None):
    """把单次组合的测量 dict 整理为 [(类别, 指标值, 单位, 判定), ...]。"""
    limits = limits or {}
    if is_gsm_rat():
        return _make_rows_gsm(data, limits)
    if RAT is not None and RAT.key == "WCDMA":
        return _make_rows_wcdma(data, limits)
    rows = []
    ma = data.get("mod_avg") or []
    mx = data.get("mod_ext") or []
    ac = data.get("aclr") or []

    def judge_max(v, lim):
        if v is None or lim in (None, ""):
            return ""
        try:
            return "PASS" if v <= float(lim) else "FAIL"
        except (TypeError, ValueError):
            return ""

    def judge_min(v, lim):
        if v is None or lim in (None, ""):
            return ""
        try:
            return "PASS" if v >= float(lim) else "FAIL"
        except (TypeError, ValueError):
            return ""

    # 索引沿用手册 21.5.3.26 调制单值返回结构
    tx_power = at(ma, 17)
    ac_uttra2_lo = at(ac, 1)
    ac_utra1_lo = at(ac, 2)
    ac_eutra_lo = at(ac, 3)
    ac_eutra_hi = at(ac, 5)
    ac_utra1_hi = at(ac, 6)
    ac_utra2_hi = at(ac, 7)
    evm_rms = at(ma, 2)
    evm_peak = at(ma, 4)
    freq_err = at(ma, 15)

    rows.append(["功率", "Power (TX)", fmt(tx_power), "dBm",
                 judge_max(tx_power, limits.get("evm_lim")) if False else ""])
    rows.append(["ACLR", "E-UTRA 下邻道", fmt(ac_eutra_lo), "dB",
                 judge_min(ac_eutra_lo, limits.get("aclr_lim"))])
    rows.append(["ACLR", "E-UTRA 上邻道", fmt(ac_eutra_hi), "dB",
                 judge_min(ac_eutra_hi, limits.get("aclr_lim"))])
    rows.append(["ACLR", "UTRA1 下邻道", fmt(ac_utra1_lo), "dB", ""])
    rows.append(["ACLR", "UTRA1 上邻道", fmt(ac_utra1_hi), "dB", ""])
    rows.append(["ACLR", "UTRA2 下邻道", fmt(ac_uttra2_lo), "dB", ""])
    rows.append(["ACLR", "UTRA2 上邻道", fmt(ac_utra2_hi), "dB", ""])
    rows.append(["EVM", "EVM RMS (low)", fmt(evm_rms), "%",
                 judge_max(evm_rms, limits.get("evm_lim"))])
    rows.append(["EVM", "EVM Peak (low)", fmt(evm_peak), "%", ""])
    rows.append(["频率误差", "载波频率误差", fmt(freq_err), "Hz",
                 judge_max(abs(freq_err) if freq_err is not None else None,
                           limits.get("freq_lim"))])

    psu = data.get("psu") or {}
    if psu:
        rows.append(["电流", "对应电流 (发射)", fmt(psu.get("current"), 1), "mA", ""])
        if psu.get("voltage") is not None:
            rows.append(["电流", "电源电压", fmt(psu.get("voltage"), 3), "V", ""])
        if psu.get("power") is not None:
            rows.append(["电流", "电源功率", fmt(psu.get("power"), 3), "W", ""])

    sens = data.get("sensitivity") or {}
    if sens:
        rows.append(["灵敏度", "灵敏度 (Full Cell BW)", fmt(sens.get("result"), 2), "dBm",
                     judge_max(sens.get("result"), limits.get("sens_lim"))])
    return rows


# ----------------------------------------------------------------------------
# 宽表：一行 = 一个测试组合（频段/带宽/信道），一列 = 一个指标
# ----------------------------------------------------------------------------

# (键, 表头, 单位, 判定方向)  判定方向: max=越大越好/不超过, min=不低于, none=不判定
# 完整列顺序：Band/BW/Channel → Voltage → Current(拆分@Pmax/@Pmin) → Pmax → ACLR → EVM → FreqErr → LCRB @ RBstart → Sens → Desense
# 列名已统一英文；纯 TX 测试（无 RX 灵敏度）时 LCRB @ RBstart/Sens limit/Sens@Pmax/Sens@Pmin/Desense 自动隐藏。
WIDE_COLUMNS = [
    ("voltage", "Voltage\n(V)", "", None),
    ("current", "Current\n(A)", "", None),
    ("maxpower", "Power\n(dBm)", "", None),
    ("aclr_eutra_lo", "E-UTRA1-L\n(dB)", "", "min"),
    ("aclr_eutra_hi", "E-UTRA1-R\n(dB)", "", "min"),
    ("aclr_utra1_lo", "UTRA1-L\n(dB)", "", None),
    ("aclr_utra1_hi", "UTRA1-R\n(dB)", "", None),
    ("aclr_utra2_lo", "UTRA2-L\n(dB)", "", None),
    ("aclr_utra2_hi", "UTRA2-R\n(dB)", "", None),
    ("evm_rms", "EVM RMS\n(%)", "", "max"),
    ("freqerr", "Freq Error\n(Hz)", "", "max"),
    ("sensitivity", "Sens\n(dBm)", "", None),
]
# 判定相关列已按需求去掉：结果表只保留数值列（宽表），不再显示 PASS/FAIL 判定列。
# 置空后 wide_headers / make_wide_row / export / GUI 表格均自动退化为"无判定列"，
# 相关 len() 计算仍自洽（无需改动其它函数）。
VERDICT_COLUMNS = []


def _col_metric(key):
    """宽表列 key → 所属可勾选指标键；电源/组合列返回 None（始终显示）。"""
    if key in ("voltage", "current_pmax", "current_pmin", "current_pa",
               "ul_rb", "sens_limit", "desense"):
        return None
    if key == "maxpower":
        return "maxpower"
    if key.startswith("aclr"):
        return "aclr"
    if key == "evm_rms":
        return "evm"
    if key == "freqerr":
        return "freqerr"
    if key.startswith("sensitivity"):
        return "sensitivity"
    return None


def _build_fail_flags(wide_values, combo_label, cfg, headers=None,
                      power_modes=None, gsm_pcls=None):
    """返回一个与 wide_values 等长的 bool 列表：True=该单元格需标红，False=正常。

    用每列独立 FAIL flag 代替 Treeview 的行级 tag，实现单元格级标红。
    组合列（频段/带宽/信道）永远 False；
    指标列两种情形标红：① 数值超限；② 无有效数据（空白/None）。
    空白常见于灵敏度扫描时 BLER 统计无效（FETC=19,INV），此时该功率档
    结果为空，必须一眼可见，否则用户会误以为该信道没测。
    """
    try:
        cols = active_columns(
            cfg.get("metrics"),
            cfg.get("sens_power_mode", "high"),
            bool(cfg.get("psu_enable", True)),
            power_modes=power_modes,
            gsm_pcls=gsm_pcls,
        )
    except Exception:
        return [False] * len(wide_values)
    try:
        lims = {
            "evm_lim": cfg.get("evm_lim", ""),
            "aclr_lim": cfg.get("aclr_lim", ""),
            "freq_lim": cfg.get("freq_lim", ""),
            "sens_lim": cfg.get("sens_lim", ""),
        }
    except Exception:
        lims = {}
    # combo 列数 = wide_headers() 的组合列数，指标列从这之后开始。
    # 2026-12-04 截图 bug：这里曾写 GSM=4 / 其它=3，漏了 Frequency 列
    # （表头是 Band/BW/Channel/Frequency[+PCL] 共 4/5 列），导致所有指标
    # flag 错位一格——Power(20.67) 被当 ACLR(20.67<30) 标红、UTRA2-R(49.33)
    # 被当 EVM(49.33>17.5) 标红。必须与 wide_headers 的组合列严格一致。
    # GSM 的 PCL 已改成指标列后缀（Power@PCL5 等），组合列与 LTE 一样是 4 列。
    prefix = 4
    # GSM 频差/相差走 3GPP 固定限值（45.010 0.1ppm 随 ARFCN 缩放 / 45.005
    # 相位 RMS 5°），不用 LTE 的 freq_lim 配置（那是给 LTE FreqError 的）
    _gsm_lims = gsm_combo_cell_limits(combo_label) if is_gsm_rat() else None
    flags = [False] * len(wide_values)
    for i, col_def in enumerate(cols):
        idx = prefix + i
        if idx >= len(wide_values):
            break
        col_key = col_def[0]
        val = wide_values[idx]
        if val is None or (isinstance(val, str) and not val.strip()):
            # 空值 = 无有效数据：同样标红（比超限值更需要在表格里被看见）
            flags[idx] = True
            continue
        if isinstance(val, str) and val.startswith("无效"):
            # TX 失败档显式标注（如「无效(Rel3)」）同样醒目，不能当合格值
            flags[idx] = True
            continue
        try:
            fv = float(val)
        except (TypeError, ValueError):
            continue
        fail = False
        if col_key.startswith("evm"):
            lim = lims.get("evm_lim", "")
            if lim:
                try: fail = abs(fv) > float(lim)
                except ValueError: pass
        elif col_key.startswith("freq") and _gsm_lims is not None:
            # GSM FreqErr：TS 45.010 §6.1 0.1 ppm × 上行载波（随组合 ARFCN 缩放）
            lim_f = _gsm_lims.get("freq")
            if lim_f is not None:
                fail = abs(fv) > float(lim_f)
        elif col_key.startswith("phase") and _gsm_lims is not None:
            # GSM PhaseErr(RMS)：TS 45.005 §4.6.1 ≤ 5°
            fail = abs(fv) > float(_gsm_lims.get("phase") or 0.0)
        elif col_key.startswith("freqerr") or col_key == "freq":
            lim = lims.get("freq_lim", "")
            if lim:
                try: fail = abs(fv) > float(lim)
                except ValueError: pass
        elif col_key.startswith("aclr"):
            lim = lims.get("aclr_lim", "")
            if lim:
                try: fail = fv < float(lim)
                except ValueError: pass
        elif col_key.startswith("sensitivity"):
            lim = lims.get("sens_lim", "")
            if lim:
                try: fail = fv > float(lim)
                except ValueError: pass
        flags[idx] = fail
    return flags


def _wide_row_tag(wide_values, combo_label, cfg):
    """兼容旧调用：整行任一 FAIL → 'fail'，否则 ''。已弃用，用 _build_fail_flags。"""
    flags = _build_fail_flags(wide_values, combo_label, cfg)
    return "fail" if any(flags) else ""


def _scenario_tag(mode):
    """测试场景 → 列名后缀（TX/RX 公用场景）；自定义用 '@-10dBm' 这类标注。"""
    kind, dbm = parse_power_mode(mode)
    if kind == "custom":
        return "@%gdBm" % dbm
    return {"high": "@Pmax", "low": "@Pmin"}.get(kind, "")


def _tx_col_label(label, mode):
    """给 TX 指标表头加场景标注：'Power\\n(dBm)' → 'Power@Pmax\\n(dBm)'。"""
    tag = _scenario_tag(mode)
    if not tag:
        return label
    if "\n" in label:
        head, unit = label.split("\n", 1)
        return head + tag + "\n" + unit
    return label + tag


def _pcl_col_label(label, tag):
    """GSM 指标列标注：'Power\\n(dBm)' + max → 'Power@PCLmax\\n(dBm)'。"""
    tag = "@PCL%s" % tag
    if "\n" in label:
        head, unit = label.split("\n", 1)
        return head + tag + "\n" + unit
    return label + tag


# 形如 "Power@Pmax" / "Sens@Pmin" 的场景后缀（只认 Pmax/Pmin，
# 避免误伤 "LCRB @ RBstart" 这类本身含 @ 的正常列名）
# GSM 的 PCL 走语义后缀（Power@PCLmax / Sens@PCLmin），让表头换行、
# Limit 列识别、GUI 显示与 LTE 的 @Pmax/@Pmin 完全一致。
_SCEN_SUFFIX_RE = re.compile(
    r"^(.*[^@\s])@(Pmax|Pmin|PCL(?:max|min|c\d+|\d+)|max|min|c\d+|"
    r"-?[0-9]+(?:\.[0-9]+)?dBm)$")


def header_display(label):
    """界面表头显示用：名称占第一行，场景标注 + 单位占第二行（共 2 行）。

    只影响 GUI 渲染，内部列名/导出表头/自检断言仍用原字符串，
    避免 txt 按行拼接时的换行污染。
      'Power@Pmax\\n(dBm)'   → 'Power\\n@Pmax (dBm)'
      'Current@Pmin\\n(mA)'  → 'Current\\n@Pmin (mA)'
      'Sens@Pmax\\n(dBm)'    → 'Sens\\n@Pmax (dBm)'
      'Power@Pmax'           → 'Power\\n@Pmax'
      'LCRB @ RBstart'       → 原样返回
    """
    if not label or "@" not in label:
        return label
    head, _, unit = label.partition("\n")
    m = _SCEN_SUFFIX_RE.match(head)
    if not m:
        return label
    out = m.group(1) + "\n" + "@" + m.group(2)
    if unit:
        out += " " + unit
    return out


def active_columns(metrics=None, sens_power_mode="high", psu_enable=True,
                   power_modes=None, gsm_pcls=None):
    """按当前勾选指标 + 灵敏度功率档，返回应显示的宽表列定义。

    - 未勾选的指标列不显示（电压/电流随电源，不属于勾选项）。
    - 电压/电流是 TX 测量时随电源记录的功耗：只勾 RX 灵敏度（无任何 TX 指标）时不显示。
    - UL RB + sens Limit 仅在勾选 sensitivity 时显示，排在 TX 指标之后、灵敏度列之前。
    - 灵敏度：both 显示「sens大/sens小」两列 + Desense；low 显示单列；high 显示单列。
    - 电流：both 模式下拆成「电流(大)」+「电流(小)」两列；其他模式保持单列。
    - GSM：走 _gsm_active_columns（无 @Pmax/@Pmin 双列概念，PCL 即功率场景）。
    """
    if is_gsm_rat():
        return _gsm_active_columns(metrics, psu_enable, gsm_pcls)
    # WCDMA：没有 E-UTRA 邻道（只有 UTRA1/UTRA2），且 TX 只有 @Pmax 档
    _is_wcdma = (RAT is not None and RAT.key == "WCDMA")
    if metrics is None:
        metrics = {k: True for k in METRIC_KEYS}
    if _is_wcdma:
        # WCDMA 的勾选键是 power/freq，而宽表列沿用 LTE 键名 maxpower/freqerr。
        # 不映射的话 metrics.get("maxpower") 永远取不到 → Power/Freq Error 两列
        # 被当成"未勾选"过滤掉：界面上勾【功率】【频偏】首行毫无变化，测量值
        # （_make_wide_row_wcdma 早已备好 maxpower/freqerr）也没地方显示。
        # 映射放在 has_tx 之前，电压/电流列的"是否有 TX 指标"判断一并修正。
        metrics = dict(metrics)
        metrics["maxpower"] = bool(metrics.get("power"))
        metrics["freqerr"] = bool(metrics.get("freq"))
    has_tx = any(metrics.get(k) for k in TX_METRIC_KEYS)
    has_sens = bool(metrics.get("sensitivity"))
    if power_modes:
        modes = [str(p) for p in power_modes]
    else:
        mode = sens_power_mode or "high"
        modes = ["high", "low"] if mode == "both" else [mode]
    cols = []
    _aclr_done = False
    for c in WIDE_COLUMNS:
        key = c[0]
        # WCDMA 过滤掉 LTE 特有的 E-UTRA 邻道列
        if _is_wcdma and key in ("aclr_eutra_lo", "aclr_eutra_hi"):
            continue
        if key in ("voltage", "current") and (not psu_enable or not has_tx):
            continue
        m = _col_metric(key)
        if m is not None and not metrics.get(m, False):
            continue
        if key == "voltage":
            cols.append(("voltage", "Voltage\n(V)", "", None))
            continue
        if key == "current":
            # 每个选中档位一列电流（Pmax/Pmin/自定义功率），Pmax+Pmin 同选时
            # 额外给一列 Current of PA（两者之差）。
            for pm in modes:
                kind, _dbm = parse_power_mode(pm)
                ckey = ("current_" + pm) if kind == "custom" else \
                    ("current_pmax" if kind == "high" else "current_pmin")
                cols.append((ckey, _tx_col_label("Current\n(mA)", pm), "", None))
            if "high" in modes and "low" in modes:
                cols.append(("current_pa", "Current of PA\n(mA)", "", None))
            continue
        if m in TX_METRIC_KEYS:
            if m == "aclr":
                # ACLR 一族（E-UTRA1-L/R、UTRA1-L/R、UTRA2-L/R 共 6 列）必须整组
                # 跟一个功率档走：先把 Pmax 的 6 列排完，再排 Pmin / 自定义的各 6 列。
                # 旧实现按列外扩功率档，得到的是 E-UTRA1-L@Pmax、E-UTRA1-L@Pmin、
                # E-UTRA1-R@Pmax… 交替排列，同档指标被切成碎片不好读。
                if _aclr_done:
                    continue
                _aclr_done = True
                _fam = [x for x in WIDE_COLUMNS
                        if _col_metric(x[0]) == "aclr"
                        and not (_is_wcdma and x[0] in ("aclr_eutra_lo",
                                                        "aclr_eutra_hi"))]
                if len(modes) > 1:
                    for pm in modes:
                        for x in _fam:
                            cols.append((x[0] + "_" + pm,
                                         _tx_col_label(x[1], pm), x[2], x[3]))
                else:
                    for x in _fam:
                        cols.append((x[0], _tx_col_label(x[1], modes[0]), x[2], x[3]))
                continue
            # TX 指标按复选档位出列；单档保留原列名（老报告口径不变）。
            if len(modes) > 1:
                for pm in modes:
                    cols.append((key + "_" + pm,
                                 _tx_col_label(c[1], pm), c[2], c[3]))
            else:
                cols.append((key, _tx_col_label(c[1], modes[0]), c[2], c[3]))
            continue
        if key == "sensitivity":
            # UL RB (LTE only) + sens Limit 插到灵敏度列之前（仅当勾选灵敏度）
            if has_sens:
                # WCDMA/GSM 没有 LTE 的 LCRB@RBstart 概念，跳过
                if not _is_wcdma and not (RAT is not None and RAT.key == "GSM"):
                    cols.append(("ul_rb", "LCRB @ RBstart", "", None))
                cols.append(("sens_limit", "Sens limit\n(dBm)", "", None))
            if has_sens:
                if len(modes) > 1:
                    for pm in modes:
                        kind, _dbm = parse_power_mode(pm)
                        skey = ("sensitivity_" + pm) if kind == "custom" else \
                            ("sensitivity_high" if kind == "high" else "sensitivity_low")
                        cols.append((skey, _tx_col_label("Sens\n(dBm)", pm), "", None))
                    if "high" in modes and "low" in modes:
                        cols.append(("desense", "Desense\n(dB)", "", None))
                else:
                    cols.append(("sensitivity", _tx_col_label("Sens\n(dBm)", modes[0]),
                                 "", None))
            continue
        cols.append(c)
    return cols


def _gsm_active_columns(metrics, psu_enable, gsm_pcls=None):
    """GSM 宽表列：与 LTE 同构，PCL 做语义列后缀（不单列、不单行）。

    Pmax/Pmin/自定义档展开成 @PCLmax / @PCLmin / @PCLc1 后缀，
    900 族与 1800 族按"配置里的功率高低"对齐，不再按绝对 PCL 号错列：
      Voltage | Current@PCLmax | Current@PCLmin | Power@PCLmax ...
      | FreqErr@PCLmax ... | Sens limit | Sens@PCLmax | Sens@PCLmin
    同一信道只占一行，多个档位的指标横向铺开。开关谱/调制谱不出列（41 槽
    频谱放不进一格），全量写 xlsx「开关谱」「调制谱」两页 + txt 章节。
    """
    if metrics is None:
        # METRIC_KEYS 是 LTE 键集；GSM 未指定指标时按当前制式全勾选展开，
        # 否则 wide_headers(gsm_pcls=[...]) 只会出灵敏度列、丢掉 TX 指标。
        metrics = {k: True for k in all_metric_keys_now()}
    has_tx = any(metrics.get(k) for k in tx_metric_keys_now())
    has_sens = bool(metrics.get("sensitivity"))
    tags = gsm_pcls_resolve(gsm_pcls)
    cols = []
    if psu_enable and has_tx:
        cols.append(("voltage", "Voltage\n(V)", "", None))
        for t in tags:
            cols.append(("current_pcl%s" % t,
                         _pcl_col_label("Current\n(mA)", t), "", None))
    for k in GSM_TX_ORDER:
        if not metrics.get(k):
            continue
        base = GSM_TX_COLUMNS[k]
        if tags:
            for t in tags:
                cols.append(("pcl%s_%s" % (t, k),
                             _pcl_col_label(base[1], t), "", None))
        else:
            cols.append(base)
    if has_sens:
        cols.append(("sens_limit", "Sens limit\n(dBm)", "", None))
        if tags:
            for t in tags:
                cols.append(("sensitivity_pcl%s" % t,
                             _pcl_col_label("Sens\n(dBm)", t), "", None))
        else:
            cols.append(("sensitivity", "Sens\n(dBm)", "", None))
    return cols


def channel_header(metrics=None):
    """结果表信道列标题：LTE EARFCN / WCDMA UARFCN / GSM ARFCN。

    LTE 按勾选的指标体系自适应（3GPP 里 TX 测的是上行发射 §6、RX 灵敏度
    测的是下行接收 §7，两者看的不是同一个信道）：
      · 只勾 TX（功率/ACLR/EVM/频偏）→ "UL Channel"
      · 只勾 RX（灵敏度）           → "DL Channel"
      · 两者都勾                    → "UL/DL Channel"（一格内 UL / DL 并列）
    metrics 为 None 时保持旧口径 "DL Channel"（"全信道（逐 DL Channel）"
    等摘要文案不受影响）。
    """
    if RAT is None:
        if metrics is None:
            return "DL Channel"
        _tx = any(metrics.get(k) for k in TX_METRIC_KEYS)
        _rx = bool(metrics.get("sensitivity"))
        if _tx and _rx:
            return "UL/DL Channel"
        return "UL Channel" if _tx else "DL Channel"
    if RAT.key == "GSM":
        # GSM ARFCN 上下行共用同一个信道号，但按勾选区分看的是 UL 还是 DL，
        # 表头与 LTE 保持一致（UL / DL / UL/DL Channel）。
        if metrics is None:
            return "ARFCN"
        _tx = any(metrics.get(k) for k in tx_metric_keys_now())
        _rx = bool(metrics.get("sensitivity"))
        if _tx and _rx:
            return "UL/DL Channel"
        return "UL Channel" if _tx else "DL Channel"
    return "UARFCN" if RAT.key == "WCDMA" else "ARFCN"


def channel_freq_header(metrics=None):
    """频率列标题：口径与 channel_header 一致（UL / DL / UL/DL）。"""
    if RAT is None:
        if metrics is None:
            return "UL/DL Frequency\n(MHz)"
        _tx = any(metrics.get(k) for k in TX_METRIC_KEYS)
        _rx = bool(metrics.get("sensitivity"))
        if _tx and _rx:
            return "UL/DL Frequency\n(MHz)"
        return "UL Frequency\n(MHz)" if _tx else "DL Frequency\n(MHz)"
    if RAT.key == "GSM":
        if metrics is None:
            return "Frequency\n(MHz)"
        _tx = any(metrics.get(k) for k in tx_metric_keys_now())
        _rx = bool(metrics.get("sensitivity"))
        if _tx and _rx:
            return "UL/DL Frequency\n(MHz)"
        return ("UL Frequency\n(MHz)" if _tx else "DL Frequency\n(MHz)")
    return "Frequency\n(MHz)"


def earfcn_to_ul_center_mhz(band, ul_earfcn):
    """上行 EARFCN → 中心频率（MHz，TS 36.101 5.7.4）。

    f_UL = F_UL_low + 0.1 × (N_UL - N_UL_offset)。TDD 频段上下行同频，
    直接按下行公式算。
    """
    if not band or ul_earfcn is None:
        return None
    try:
        with open(LOCAL_BANDS_JSON, encoding="utf-8") as f:
            raw = json.load(f)
    except Exception:
        return None
    b = raw.get(str(band).lstrip("OoBb"))
    if not isinstance(b, dict):
        return None
    try:
        _duplex = str(b.get("duplex") or "").upper()
        _n_ul = int(b["earfcn"]["ul"]["n_offs"])
        _ful = float(b["f_ul_low"])
    except (KeyError, TypeError, ValueError):
        return None
    if _duplex and _duplex != "FDD":
        return earfcn_to_dl_center_mhz(band, ul_earfcn)
    return _ful + 0.1 * (int(ul_earfcn) - _n_ul)


def _lte_chan_freq_display(band, dl_earfcn, metrics, pos_txt=""):
    """按勾选指标决定信道列/频率列显示 DL 还是 UL。

    返回 (信道文本, 频率文本)：
      只勾 TX → UL；只勾 RX → DL；两者都勾 → "UL / DL" 并列（顺序与
      "UL/DL Channel" 表头一致）。取不到上行参数时退回 DL。
    """
    _tx = bool(metrics) and any(metrics.get(k) for k in TX_METRIC_KEYS)
    _rx = bool(metrics) and bool(metrics.get("sensitivity"))
    _ul_n = ul_earfcn_from_dl(band, dl_earfcn)
    if _ul_n is None:
        _tx = False
    _dl_f = earfcn_to_dl_center_mhz(band, dl_earfcn)
    _ul_f = earfcn_to_ul_center_mhz(band, _ul_n)
    if _ul_f is None:
        _tx = False
    # TDD 上下行同信道：不做 "CH38950 / CH38950" 这种重复显示
    _same = (_ul_n is not None and dl_earfcn is not None
             and int(_ul_n) == int(dl_earfcn))

    def _ch(n):
        return ("CH%d" % n) if n is not None else ""

    def _fr(f):
        return ("%.1f" % f) if f is not None else ""

    # 信道列只显示 "CH607"：低/中/高 这个信道位置标签不再拼进单元格（用户反馈
    # 结果表里 CHxxxx (低) 的括号是噪声，位置信息在界面上勾选时已经很清楚）。
    pos = ""
    if _tx and not (_rx and not _same):
        # 只勾 TX，或两种都勾但上下行同信道（TDD）→ 只显示上行
        return _ch(_ul_n) + pos, _fr(_ul_f)
    if _tx and _rx:
        return ("%s / %s" % (_ch(_ul_n), _ch(dl_earfcn))) + pos, \
               ("%s / %s" % (_fr(_ul_f), _fr(_dl_f)))
    return _ch(dl_earfcn) + pos, _fr(_dl_f)


def wide_headers(metrics=None, sens_power_mode="high", psu_enable=True,
                 power_modes=None, gsm_pcls=None):
    """宽表表头：[Band, BW, Channel, Frequency] + 按场景展开的指标列。

    GSM 的 PCL 与 LTE 的 Pmax/Pmin 一样做指标列后缀（Power@PCL5 等），不再
    单独占一列——同一信道只出现一行，四个组合列与其它制式完全对齐。
    """
    cols = active_columns(metrics, sens_power_mode, psu_enable, power_modes,
                          gsm_pcls)
    # 本工具实际写入的是下行信道号：LTE EARFCN，WCDMA UARFCN，GSM ARFCN；
    # TDD 频段 UL/DL 同频，仍按 DL 口径标记。信道列之后紧跟一列频率，
    # UL/DL 由勾选的指标决定（只勾 TX→UL、只勾 RX→DL、都勾→并列）。
    combo_cols = ["Band", "BW", channel_header(metrics),
                  channel_freq_header(metrics)]
    return combo_cols + [c[1] for c in cols] + [c[1] for c in VERDICT_COLUMNS]


def _gsm_chan_freq_display(band, arfcn, metrics):
    """GSM 信道/频率列文本：只勾 TX→UL、只勾 RX→DL、都勾→UL/DL 并列。

    GSM 的 ARFCN 上下行共用同一个信道号，所以信道格写 "CH128" 不重复；
    频率格按勾选写 UL 频率、DL 频率或 "UL / DL"。
    """
    if metrics is None:
        _tx = _rx = True          # 与 wide_headers() 的"未指定=全勾选"一致
    else:
        _tx = any(metrics.get(k) for k in tx_metric_keys_now())
        _rx = bool(metrics.get("sensitivity"))
    try:
        _ul = rat_drivers.gsm_arfcn_ul_freq_mhz(band, arfcn)
        _dl = rat_drivers.gsm_arfcn_dl_freq_mhz(band, arfcn)
    except (TypeError, ValueError):
        _ul = _dl = None
    if _ul is None and _dl is None:
        _tx = _rx = False
    ch = ("CH%d" % int(arfcn)) if arfcn is not None else ""

    def _fr(f):
        return ("%.1f" % f) if f is not None else ""

    if _tx and not _rx:
        return ch, _fr(_ul if _ul is not None else _dl)
    if _rx and not _tx:
        return ch, _fr(_dl if _dl is not None else _ul)
    if _tx and _rx:
        parts = [x for x in (_fr(_ul), _fr(_dl)) if x]
        return ch, " / ".join(dict.fromkeys(parts))
    return ch, _fr(_dl if _dl is not None else _ul)


def _make_wide_row_gsm(combo_label, data, metrics=None, psu_enable=True,
                       gsm_pcls=None):
    """GSM 宽表一行：Band/BW/CH/Frequency + 按功率档展开的指标列。

    与 LTE 同形：PCL 只作为语义列后缀（Power@PCLmax / Sens@PCLmin…），
    不再单独占列。本函数只填本组合自身档位的那些列；其它档位列写 '—' 表示
    "该频段未配置该档"，聚合时再由同信道的其它 PCL 组合补上。
    """
    psu_hi = data.get("psu_high") or {}
    psu = data.get("psu") or {}
    sens = data.get("sensitivity") or {}
    parts = [p.strip() for p in str(combo_label or "").split("/")]
    band = parts[0] if parts else str(combo_label or "")
    bw = parts[1] if len(parts) > 1 else ""
    _m = re.search(r"CH\s*(\d+)", parts[2] if len(parts) > 2 else "")
    arfcn = int(_m.group(1)) if _m else None
    tag = gsm_pcl_tag_from_combo(combo_label)
    chan, freq_txt = _gsm_chan_freq_display(band, arfcn, metrics)
    tags = gsm_pcls_resolve(gsm_pcls)
    # 老数据/自检只给数字 PCL 且没有登记映射时，单档直接归到唯一列；
    # 多档由调用方用 set_gsm_pcl_context 登记 band→PCL→语义档。
    if (tag is None or str(tag).isdigit()) and len(tags) == 1:
        tag = tags[0]
    na = "—"
    vals = {
        "voltage": fmt(psu_hi.get("voltage") or psu.get("voltage"), 3),
        "sens_limit": data.get("sens_limit") or refsens_limit_from_combo(combo_label),
    }
    for t in tags:
        hit = (tag == t)
        vals["current_pcl%s" % t] = (
            fmt(psu_hi.get("current") or psu.get("current"), 1) if hit else na)
        vals["pcl%s_power" % t] = fmt(data.get("power"), 1) if hit else na
        vals["pcl%s_freq" % t] = fmt(data.get("freq"), 1) if hit else na
        vals["pcl%s_phase" % t] = fmt(data.get("phase"), 1) if hit else na
        vals["sensitivity_pcl%s" % t] = fmt(sens.get("result"), 1) if hit else na
    cols = _gsm_active_columns(metrics, psu_enable, gsm_pcls)
    row = [band, bw, chan, freq_txt] + [vals.get(c[0], "") for c in cols]
    for _key, _label in VERDICT_COLUMNS:
        row.append("")
    return row


def _make_wide_row_wcdma(combo_label, data, metrics=None, psu_enable=True):
    """WCDMA 宽表一行：直接读 parse_tx 标量（和 GSM 同构）。

    WCDMA MOD:AVER? 只有 15 元素（LTE 18+），SPEC:AVER? 只有 UTRA1/UTRA2
    邻道（没有 E-UTRA）。硬编码 LTE index 全部错配——这里直接用 parse_tx
    给的 power/evm/freq/phase（MOD:AVER? 手册 0-based）和 aclr_*（SPEC:AVER?
    dBm→dBc 已在 parse_tx 里算好）。
    """
    psu_hi = data.get("psu_high") or {}
    psu = data.get("psu") or {}
    sens = data.get("sensitivity") or {}
    parts = [p.strip() for p in combo_label.split("/")]
    band = parts[0] if len(parts) > 0 else combo_label
    bw = parts[1] if len(parts) > 1 else ""
    chan = parts[2] if len(parts) > 2 else ""
    _m = re.search(r"CH\s*(\d+)", chan)
    if _m:
        # 只留信道号：低/中/高 的位置标签不进结果表（与 LTE 保持一致）
        chan = "CH" + _m.group(1)
    # parse_tx 返回的就是 Pmax 档标量（WCDMA 没有 Pmin 档 TX）
    vals = {
        "voltage": fmt(psu_hi.get("voltage") or psu.get("voltage"), 3),
        "current_pmax": fmt(psu_hi.get("current") or psu.get("current"), 1),
        # parse_tx 标量（MOD_IDX 手册实锤）
        "power": fmt(data.get("power"), 1),           # MOD:AVER index 11
        "maxpower": fmt(data.get("power"), 1),        # 简表也有 maxpower key
        "evm_rms": fmt(data.get("evm"), 2),           # MOD:AVER index 1 (EVMrms %)
        "freqerr": fmt(data.get("freq"), 1),           # MOD:AVER index 9 (CarrFreqErr Hz)
        "phase_rms": fmt(data.get("phase"), 2),        # MOD:AVER index 5 (PhErrorRMS deg)
        # SPEC_IDX 手册实锤（dBm→dBc 已在 parse_tx 里算好）
        "aclr_utra1_lo": fmt(data.get("aclr_utra1_lo"), 1),   # -5MHz
        "aclr_utra1_hi": fmt(data.get("aclr_utra1_hi"), 1),   # +5MHz
        "aclr_utra2_lo": fmt(data.get("aclr_utra2_lo"), 1),   # -10MHz
        "aclr_utra2_hi": fmt(data.get("aclr_utra2_hi"), 1),   # +10MHz
        # sensitivity
        "sens_limit": data.get("sens_limit") or refsens_limit_from_combo(combo_label),
        "sensitivity": fmt(sens.get("result"), 1),
    }
    # 去掉 LTE 特有的 e-utra 邻道列（WCDMA 没这列，active_columns 也不会选到）
    cols = active_columns(metrics, "high", psu_enable, ["high"])
    # 频率列：WCDMA 上下行同频，UARFCN/5 即中心频率（MHz，TS 25.101）
    _freq_txt = ""
    _mm = re.search(r"(\d+)", chan)
    if _mm:
        try:
            _freq_txt = "%.1f" % (int(_mm.group(1)) / 5.0)
        except (TypeError, ValueError):
            _freq_txt = ""
    row = [band, bw, chan, _freq_txt] + [vals.get(c[0], "") for c in cols]
    for _key, _label in VERDICT_COLUMNS:
        row.append("")
    return row


def make_wide_row(combo_label, data, limits=None, metrics=None,
                  sens_power_mode="high", psu_enable=True, power_modes=None,
                  gsm_pcls=None):
    """把一个组合的测量数据整理成宽表一行（与 wide_headers 对齐）。

    combo_label 形如 "B1 / 10MHz / 低(CH50)"，拆成 频段/带宽/信道 三列。
    只输出当前勾选指标对应的列；判定列已去掉，limits 仅为兼容旧调用保留。
    data["sensitivity"] 为大功率结果，data["sensitivity_low"] 为小功率结果。
    GSM 走 _make_wide_row_gsm（PCL 做指标后缀，TX 数值为解析好的标量）。
    """
    if is_gsm_rat():
        return _make_wide_row_gsm(combo_label, data, metrics, psu_enable,
                                  gsm_pcls)
    if RAT is not None and RAT.key == "WCDMA":
        return _make_wide_row_wcdma(combo_label, data, metrics, psu_enable)
    ma = data.get("mod_avg") or []
    ac = data.get("aclr") or []
    psu = data.get("psu") or {}
    psu_hi = data.get("psu_high") or {}
    psu_lo = data.get("psu_low") or {}
    sens_hi = data.get("sensitivity") or {}
    sens_lo = data.get("sensitivity_low") or {}

    parts = [p.strip() for p in combo_label.split("/")]
    band = parts[0] if len(parts) > 0 else combo_label
    bw = parts[1] if len(parts) > 1 else ""
    _chan_raw = parts[2] if len(parts) > 2 else ""
    # 信道列显示 "CH607 (低)"；按勾选指标决定显示 UL 还是 DL（TX 测的是上行
    # 发射、RX 灵敏度测的是下行接收），并紧随其后输出对应频率。两者都勾时
    # 并列 "UL / DL"。位置标签（低/中/高）只保留在方括号外一次。
    _m = re.search(r"CH\s*(\d+)", _chan_raw)
    _pos_m = re.match(r"\s*([^()]+?)\s*\((.*)\)\s*$", _chan_raw)
    _pos_txt = (_pos_m.group(1).strip()
                if (_pos_m and _pos_m.group(1).strip()) else "")
    chan, freq_txt = _chan_raw, ""
    if _m:
        chan, freq_txt = _lte_chan_freq_display(
            band, int(_m.group(1)), metrics, _pos_txt)

    if power_modes:
        modes = [str(p) for p in power_modes]
    else:
        mode = sens_power_mode or "high"
        modes = ["high", "low"] if mode == "both" else [mode]
    # TX 指标按公用测试场景取值：both 同时输出 @Pmax/@Pmin 两套；
    # 单场景只输出该档一套（缺该档数据时兜底用另一档，兼容旧报告数据）。
    def _tx_vals(_ma, _ac, invalid=None):
        vals = {
            "maxpower": fmt(at(_ma, 17)),
            "aclr_eutra_lo": fmt(at(_ac, 3)),
            "aclr_eutra_hi": fmt(at(_ac, 5)),
            "aclr_utra1_lo": fmt(at(_ac, 2)),
            "aclr_utra1_hi": fmt(at(_ac, 6)),
            "aclr_utra2_lo": fmt(at(_ac, 1)),
            "aclr_utra2_hi": fmt(at(_ac, 7)),
            "evm_rms": fmt(at(_ma, 2)),
            "freqerr": fmt(at(_ma, 15)),
        }
        # 测过但结果无效（Reliability=3 + 大量 NCAP）必须显式标注：旧实现
        # 直接留空，CH6225 的 Pmin 档在报告里看着像"没测"，容易被当合格值。
        # 只有 entry 带 valid=False 才标；从未测过的档仍留空（兼容旧断点）。
        if invalid:
            return {k: invalid for k in vals}
        return vals
    # 各档 TX 必须用「真的在该档测过」的数据（_tx_by_mode / mod_avg_low）。
    # 多档缺某档数据时留空——绝不回退复制 Pmax 的值，否则 @Pmin 列看起来
    # 有数、实际是 Pmax 的重复（171835.log 暴露的问题）。单档 low 保留回退。
    tx_by_mode = {}
    for pm in modes:
        entry = (data.get("_tx_by_mode") or {}).get(pm)
        if entry is None and pm == "high":
            entry = {"mod_avg": ma, "aclr": ac}
        elif entry is None and pm == "low":
            entry = {"mod_avg": data.get("mod_avg_low") if len(modes) > 1
                     else (data.get("mod_avg_low") or ma),
                     "aclr": data.get("aclr_low") if len(modes) > 1
                     else (data.get("aclr_low") or ac)}
        entry = entry or {}
        _invalid = ""
        if entry.get("valid") is False:
            _rel = entry.get("reliability")
            _invalid = ("无效(Rel%s)" % _rel) if _rel not in (None, "") else "无效"
        tx_by_mode[pm] = _tx_vals(entry.get("mod_avg") or [],
                                  entry.get("aclr") or [], _invalid)
    vals = {"voltage": fmt((psu_hi or psu_lo or psu).get("voltage"), 3)}
    for pm in modes:
        kind, _dbm = parse_power_mode(pm)
        psu_m = (data.get("_psu_by_mode") or {}).get(pm) or {}
        if kind == "high":
            src = psu_hi or psu
        elif kind == "low":
            src = psu_m or psu_lo or (psu if len(modes) == 1 else {})
        else:
            # custom（闭环功率）档：多档场景由补测块写入 _psu_by_mode[pm]；
            # 单档 custom 没有补测块（run_modes[1:] 为空），_psu_by_mode 始终为空，
            # 但该档电流已随循环前快照存进 psu/psu_high（采集端 else 分支），
            # 此时回退取它，否则 CLOOP 场景报告电流列空白（142529/135410 log 实证）。
            src = psu_m or (psu_hi or psu if len(modes) == 1 else {})
        ckey = ("current_" + pm) if kind == "custom" else \
            ("current_pmax" if kind == "high" else "current_pmin")
        vals[ckey] = fmt(src.get("current"), 1)
    if "high" in modes and "low" in modes:
        # Current of PA = Current@Pmax - Current@Pmin（PA 自身静态工作电流，mA）
        vals["current_pa"] = fmt(
            ((psu_hi or psu).get("current") - (psu_lo or psu).get("current"))
            if ((psu_hi or psu).get("current") is not None and
                (psu_lo or psu).get("current") is not None) else None, 1)
    if len(modes) > 1:
        for pm in modes:
            for k, v in tx_by_mode[pm].items():
                vals[k + "_" + pm] = v
    else:
        vals.update(tx_by_mode[modes[0]])
    sens_by_mode = data.get("_sens_by_mode") or {}
    for pm in modes:
        kind, _dbm = parse_power_mode(pm)
        s = sens_by_mode.get(pm) or {}
        if pm == "high":
            s = s or sens_hi
        elif pm == "low":
            s = s or sens_lo
        if len(modes) == 1:
            vals["sensitivity"] = fmt(s.get("result"), 1)
        else:
            skey = ("sensitivity_" + pm) if kind == "custom" else \
                ("sensitivity_high" if kind == "high" else "sensitivity_low")
            vals[skey] = fmt(s.get("result"), 1)
    if "high" in modes and "low" in modes:
        # desense = 大功率灵敏度 - 小功率灵敏度（两者均为 FullBW dBm，差值即 dB）
        vals["desense"] = fmt((sens_hi.get("result") - sens_lo.get("result"))
                              if (sens_hi.get("result") is not None and
                                  sens_lo.get("result") is not None) else None, 1)
    cols = active_columns(metrics, sens_power_mode, psu_enable, power_modes,
                          gsm_pcls)
    # combo 列固定 [band, bw, chan] 三列；UL RB + sens Limit 已移入 active_columns，
    # 其值在 vals dict 里提供（下面补齐 ul_rb / sens_limit key）
    vals["ul_rb"] = data.get("ul_rb") or ul_rb_display_from_combo(combo_label)
    vals["sens_limit"] = data.get("sens_limit") or refsens_limit_from_combo(combo_label)
    row = [band, bw, chan, freq_txt] + [vals.get(c[0], "") for c in cols]
    # 判定列已置空：不再追加 PASS/FAIL 列
    for key, _label in VERDICT_COLUMNS:
        row.append("")
    return row


# ----------------------------------------------------------------------------
# 结果导出：Excel (xlsx) + TXT
# ----------------------------------------------------------------------------

# 「测试结果」页单元格高亮配色（主导出与旧报告增强共用，避免两处不一致）
#   - 红：数值比 limit 差（EVM/频率误差超上限、ACLR 低于下限、灵敏度低于 refsens）
#   - 橙：该单元格没有测到数据（灵敏度整档为空、both 模式缺 Pmin 档数据等）
XLSX_FAIL_COLOR = "FFFF5252"      # 红
XLSX_EMPTY_COLOR = "FFFFA000"     # 橙
XLSX_COLOR_LEGEND = "红=数值比 limit 差；橙=未测到数据或该档 TX 结果无效（单元格标「无效(Rel…)」，不可当合格值）"


def xlsx_highlight_kind(header, val, limits=None, sens_limit=None,
                        combo_limits=None):
    """判定结果表某个单元格的高亮类型：'fail'（红）/ 'empty'（橙）/ None。

    主导出（export_results）与旧报告增强（enhance_existing_xlsx）共用，保证
    两份代码的判定口径与配色永远一致。

    表头是导出用的两行表头、并带 @Pmax/@Pmin 场景后缀（如
    "E-UTRA1-L@Pmax\\n(dB)"），这里统一去掉换行/空格后再匹配：
      - EVM RMS / Freq Error：越小越好，绝对值超上限即 fail（evm_lim/freq_lim）
      - FreqErr / PhaseErr（GSM 专属表头）：3GPP 固定限值，由 combo_limits
        传入（freq=0.1ppm×上行载波随 ARFCN 缩放，phase=RMS 5°）；没有
        combo_limits 就不判（旧报告增强没有组合上下文）
      - E-UTRA1-L / E-UTRA1-R：邻道泄漏比，越大越好，低于下限即 fail（aclr_lim）
      - Sens@Pmax / Sens@Pmin：越小越好，高于该组合的 3GPP REFSENS 即 fail
        （限值取「Sens limit」列；没有限值就不判）
      - 其余列（功率/电压/电流/UTRA ACLR/Desense 等）没有配置限值，只判空值
    """
    h = str(header or "").replace("\n", "").replace(" ", "")
    if val is None or (isinstance(val, str) and not val.strip()):
        return "empty"
    if isinstance(val, str) and val.startswith("无效"):
        # 测过但 Reliability 判无效（报告里写「无效(Rel3)」）：与未测到同样
        # 橙色高亮，提醒不能当合格值，又不与超 limit 的红色混淆。
        return "empty"
    try:
        v = float(val)
    except (TypeError, ValueError):
        return None
    _limits = limits or {}

    def _lim(key):
        raw = _limits.get(key)
        try:
            return float(raw) if str(raw).strip() not in ("", "None") else None
        except (TypeError, ValueError):
            return None

    if h.startswith("EVM") or h.startswith("FreqError") or h.startswith("频率误差"):
        lim = _lim("evm_lim") if "EVM" in h else _lim("freq_lim")
        if lim is not None and abs(v) > lim:
            return "fail"
    elif h.startswith("FreqErr"):
        # GSM 频差：3GPP 限值随组合 ARFCN 缩放，由调用方按组合算好传入
        lim = (combo_limits or {}).get("freq")
        if lim is not None and abs(v) > float(lim):
            return "fail"
    elif h.startswith("PhaseErr"):
        # GSM 相位误差 RMS：TS 45.005 §4.6.1 ≤ 5°
        lim = (combo_limits or {}).get("phase")
        if lim is not None and abs(v) > float(lim):
            return "fail"
    elif h.startswith("E-UTRA1-"):
        lim = _lim("aclr_lim")
        if lim is not None and v < lim:
            return "fail"
    elif (h.startswith("Sens@") or h.startswith("灵敏度FullBW") or
          h.startswith("大功率灵敏度") or h.startswith("小功率灵敏度")):
        try:
            lim = float(sens_limit) if sens_limit not in (None, "") else None
        except (TypeError, ValueError):
            lim = None
        if lim is not None and v > lim:
            return "fail"
    return None


def _fmt_elapsed(secs):
    """秒数 → 人可读耗时字符串：'5m39s' / '2h15m' / '45s'。"""
    try:
        s = int(round(float(secs)))
    except (TypeError, ValueError):
        return ""
    if s < 60:
        return "%ds" % s
    h, rem = divmod(s, 3600)
    m, rem2 = divmod(rem, 60)
    if h > 0:
        return "%dh%02dm%02ds" % (h, m, rem2) if rem2 else "%dh%02dm" % (h, m)
    return "%dm%02ds" % (m, rem2) if rem2 else "%dm" % m


_NUM_RE = re.compile(r"[+-]?\d+(?:\.\d+)?")


def xlsx_cell_value(v):
    """导出 xlsx 用：把「看着是数字」的字符串转成真正的数字单元格。

    Excel 对「文本型数字」会在左上角画绿色三角（还会让排序/求和失效），
    根本原因是单元格类型是文本。表格里的 -96.3 / 0.4 / 12.5 都是测量值，
    写成数字才正常；50@0、CH50、B1、10MHz、— 这类非纯数字仍保持文本。
    空串写成真正的空单元格，避免留下带格式的空字符串。
    """
    if v is None or isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v
    s = str(v).strip()
    if not s:
        return None
    if not _NUM_RE.fullmatch(s):
        return s
    try:
        if "." not in s:
            return int(s)
        return float(s)
    except ValueError:
        return s


def xlsx_number_format(v):
    """沿用原字符串的小数位（-96.30 仍显示 -96.30，-96.3 仍显示 -96.3）。"""
    if not isinstance(v, str):
        return None
    s = v.strip()
    m = re.fullmatch(r"[+-]?\d+\.(\d+)", s)
    if not m:
        return None
    return "0." + "0" * len(m.group(1))


# 「灵敏度探底」页「原始返回」列的宽度上限：内容多长就开多宽，超过这个值才换行。
# 不设上限时一条几百字符的 SCPI 应答会把整张表撑到没法看；设太小（原 60）则
# 内容被截断，需要点单元格才能看到全貌。
RAW_COL_MAX_W = 120


def xlsx_text_width(v):
    """按显示宽度估算（CJK/全角算 2 个字符宽），多行取最长一行。"""
    best = 0
    for line in str(v).split("\n"):
        w = 0
        for ch in line:
            w += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
        if w > best:
            best = w
    return best


def xlsx_polish(ws, center=True, min_width=6, max_width=40):
    """统一版式：内容居中 + 按内容自适应列宽 + 表头固定两行高。

    列宽按显示宽度 + 2 留白估算并夹在 [min_width, max_width]，但**表头列必须
    放得下最长一行的整行文字**：宽度不够时 Excel 会把「两行表头」再折成三行
    （Sens@Pmax / (dBm) 这种），用户看到的就是「首行信息变成 3 行」。
    实测 Calibri 11 粗体每字符约需 1.3 个列宽单位。
    """
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter
    widths = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is None:
                continue
            w = xlsx_text_width(c.value)
            if w > widths.get(c.column, 0):
                widths[c.column] = w
    hdr_need = {}
    for c in (ws[1] if ws.max_row >= 1 else []):
        if c.value is None:
            continue
        longest = max([xlsx_text_width(x) for x in str(c.value).split("\n")] or [0])
        hdr_need[c.column] = int(math.ceil(longest * 1.3)) + 2
    for col, w in widths.items():
        need = max(w + 2, hdr_need.get(col, 0))
        ws.column_dimensions[get_column_letter(col)].width = \
            max(min_width, min(max_width, need))
    # center=False 用于「项目 / 值」这类键值对表。这里必须显式设左对齐：
    # 不设 alignment 时 Excel 按默认 general 处理——文本靠左、数字靠右，
    # 同一列的值会参差不齐（psu_voltage 3.800 靠右、band 列表靠左）。
    align = Alignment(horizontal="center" if center else "left",
                      vertical="center")
    lines = 1
    for c in (ws[1] if ws.max_row >= 1 else []):
        if isinstance(c.value, str):
            lines = max(lines, c.value.count("\n") + 1)
            if "\n" in c.value:
                # 表头带换行（"Power@Pmax\n(dBm)"）必须开自动换行，否则只显示半截
                c.alignment = Alignment(horizontal="center", vertical="center",
                                        wrap_text=True)
                continue
        if align is not None:
            c.alignment = align
    if align is not None:
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = align
    if lines > 1:
        ws.row_dimensions[1].height = 15 * lines + 2


RESULT_SHEET_ORDER = ("测试配置", "灵敏度探底", "测试结果", "灵敏度图示")


def combo_label_parts(label):
    """'E-GSM 900 / 200kHz / 低(CH0) / PCL5' → [频段, 带宽, 信道, PCL]。

    报告里开关谱/调制谱要按维度筛选，组合这一列必须拆开；PCL 写成数字
    （文本型数字会被 Excel 画绿三角，筛选也变成文本序）。
    """
    parts = [p.strip() for p in str(label or "").split("/")]
    band = parts[0] if parts else ""
    bw = parts[1] if len(parts) > 1 else ""
    chan = parts[2] if len(parts) > 2 else ""
    _m = re.search(r"CH\s*(\d+)", chan)
    if _m:
        chan = "CH" + _m.group(1)
    pcl = ""
    for p in parts[3:]:
        _mp = re.match(r"^PCL\s*(\d+)$", p)
        if _mp:
            pcl = int(_mp.group(1))
            break
    return [band, bw, chan, pcl]


def gsm_combo_cell_limits(combo_label):
    """GSM 组合 → 结果表频差/相差两列的 3GPP 判定限值。

    相差：TS 45.005 §4.6.1，GMSK RMS ≤ 5°（宽表列显示的就是 RMS）；
    频差：TS 45.010 §6.1，0.1 ppm × 上行载波频率（随 ARFCN 缩放，
    900 族 ≈ ±90 Hz、DCS ≈ ±177 Hz、PCS ≈ ±188 Hz）。
    频段/信道解析失败时 freq 给 None（不判定）；供 UI 标红与 xlsx 共用，
    保证两处口径一致。peak 20° 不在宽表展示，写进「测试配置」页说明。
    """
    lim_f = None
    try:
        _b, _bw, _ch = combo_label_parts(combo_label)[:3]
        _m = re.search(r"(\d+)", str(_ch))
        lim_f = rat_drivers.gsm_freq_err_limit_hz(
            _b, _m.group(1) if _m else None)
    except Exception:
        lim_f = None
    return {"freq": lim_f, "phase": float(rat_drivers.GSM_PHASE_RMS_LIMIT)}


def xlsx_limit_columns(headers, cfg=None, rat_key="LTE"):
    """给结果表每个有判定口径的指标插入一列独立 Limit（灵敏度已有 Sens limit）。

    返回 (新表头, 描述符列表)；描述符与列一一对应，None 表示原数据列，
    (kind, key) 表示新插入的 limit 列。配置型 limit 取 cfg；GSM 频差/相差
    按组合（频段+ARFCN）现算，故在写每行时求值。
    """
    cfg = cfg or {}
    out, desc = [], []
    for h in headers:
        out.append(h)
        desc.append(None)
        base = str(h or "").replace("\n", "").replace(" ", "")
        m = _SCEN_SUFFIX_RE.match(base)
        core = m.group(1) if m else base
        if core.startswith("EVM"):
            out.append("EVM Limit\n(%)")
            desc.append(("cfg", "evm_lim"))
        elif core.startswith("FreqError") or core.startswith("FreqErr"):
            out.append("FreqErr Limit\n(Hz)")
            desc.append(("cfg" if rat_key != "GSM" else "gsm_freq",
                         "freq_lim" if rat_key != "GSM" else None))
        elif core.startswith("E-UTRA1-"):
            out.append("ACLR Limit\n(dB)")
            desc.append(("cfg", "aclr_lim"))
        elif core.startswith("PhaseErr"):
            out.append("PhaseErr Limit\n(deg)")
            desc.append(("gsm_phase", None))
    return out, desc


def xlsx_limit_cell_value(descriptor, cfg, combo_label):
    """按 xlsx_limit_columns() 的描述符取该组合的 limit 文本。"""
    if not descriptor:
        return None
    kind, key = descriptor
    cfg = cfg or {}
    try:
        if kind == "cfg":
            v = cfg.get(key, "")
            return "" if v is None else str(v)
        if kind == "gsm_freq":
            v = gsm_combo_cell_limits(combo_label).get("freq")
            return "" if v is None else round(float(v), 2)
        if kind == "gsm_phase":
            v = gsm_combo_cell_limits(combo_label).get("phase")
            return "" if v is None else float(v)
    except Exception:
        return ""
    return ""


def combo_nominal_dbm(band, pcl):
    """组合的**标称**发射功率 dBm（限值按标称功率等级查表，不按实测功率）。

    3GPP 的 ORFS 限值表是按 MS 功率等级分行的；实测功率有个体差异（±2 dB
    容差），拿它去查行会因 0.1 dB 的差别跳到相邻行，同一台机不同次跑出不同
    限值。取不到 PCL 时退回该频段最大发射功率。
    """
    try:
        v = rat_drivers.gsm_pcl_dbm(band, pcl)
    except Exception:
        v = None
    if v is None:
        try:
            v = rat_drivers.gsm_pcl_dbm(
                band, rat_drivers.gsm_maxpower_pcl(band))
        except Exception:
            v = None
    return v


def write_orfs_sheets(wb, spec_items):
    """GSM 开关谱 / 调制谱 各铺一页长表，返回 [开关谱页, 调制谱页]。

    spec_items: [(combo_label, data_dict), ...]（data 里带 orfs_*_rows）。

    版式（用户要求，与 LTE 结果页同风格）：
      · 组合列拆成「频段 / 带宽 / 信道 / PCL」四列，便于按维度筛选；
      · 首行冻结 + 表头自动筛选；
      · 增加 Limit 列，实测值比 Limit 差就把该数据格标红（XLSX_FAIL_COLOR），
        备注列同时写「超限」——颜色不能筛选，文字能；
      · 开关谱只出 dBm 两列（dBc 换算只在 txt 里给）。
    限值全部按 3GPP 原表（rat_drivers.GSM_MOD_LIMIT_TABLE / GSM_SW_LIMIT_TABLE）：
    行按该组合的**标称**功率等级选（PCL 换算，不用实测功率，避免同样的机器每次
    跑跳到相邻行），调制谱列按频偏落列，开关谱限值是绝对 dBm —— 实测 dBm 直接比。
    """
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    fail_fill = PatternFill(start_color=XLSX_FAIL_COLOR,
                            end_color=XLSX_FAIL_COLOR,
                            fill_type="solid")

    def _num(v, nd=2):
        """None（NCAP/未测到）留空，其余按 nd 位小数的数值写单元格。"""
        if v is None or v == "":
            return ""
        try:
            return round(float(v), nd)
        except (TypeError, ValueError):
            return ""

    def _limit(kind, off, band, power):
        """频偏 → 限值：sw 返回 dBm（绝对），mod 返回 dB。

        开关谱只有 400/600/1200/1800 kHz 在 3GPP 里有规定值，其余频偏
        驱动返回 None → 该行 Limit 留空、不标红、不判定（不插值）。
        """
        try:
            if kind == "sw":
                return rat_drivers.gsm_sw_spectrum_limit(off, power)
            return rat_drivers.gsm_mod_spectrum_limit(off, band, power)
        except Exception:
            return None

    _combo4 = combo_label_parts

    def _finish(ws, ncol):
        xlsx_polish(ws, center=True, max_width=26)
        ws.freeze_panes = "A2"                      # 固定首行
        if ws.max_row > 1:                          # 表头自动筛选
            ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(ncol), ws.max_row)

    # ① 开关谱：只保留 dBm 两列；备注列已删（2026-12-07 用户要求）
    # 频偏只测 §4.2-4a 有限值的 400/600/1200/1800k 四点，超限仍按单元格标红。
    ws_sw = wb.create_sheet("开关谱")
    ws_sw.append(["频段", "带宽", "信道", "PCL", "频偏(MHz)",
                  "Limit(dBm)", "开关谱Neg(dBm)", "开关谱Pos(dBm)"])
    for c in ws_sw[1]:
        c.font = Font(bold=True)
    _r = 1
    for combo, d in spec_items:
        _band, _bw, _chan, _pcl = _combo4(combo)
        _nom = combo_nominal_dbm(_band, _pcl)
        for o, neg, pos in (d.get("orfs_sw_rows") or []):
            _lim = _limit("sw", o, _band, _nom)     # 绝对 dBm，直接和实测比
            _fail_n = (_lim is not None and neg is not None and neg > _lim)
            _fail_p = (_lim is not None and pos is not None and pos > _lim)
            _r += 1
            ws_sw.append([_band, _bw, _chan, _pcl, round(o, 2),
                          _num(_lim), _num(neg), _num(pos)])
            if _fail_n:
                ws_sw.cell(row=_r, column=7).fill = fail_fill
            if _fail_p:
                ws_sw.cell(row=_r, column=8).fill = fail_fill
    _finish(ws_sw, 8)

    # ② 调制谱：单位 dB（相对载波），限值逐频偏不同；备注列已删
    ws_mod = wb.create_sheet("调制谱")
    ws_mod.append(["频段", "带宽", "信道", "PCL", "频偏(MHz)",
                   "Limit(dB)", "调制谱Neg(dB)", "调制谱Pos(dB)"])
    for c in ws_mod[1]:
        c.font = Font(bold=True)
    _r = 1
    for combo, d in spec_items:
        _band, _bw, _chan, _pcl = _combo4(combo)
        _nom = combo_nominal_dbm(_band, _pcl)
        for o, neg, pos in (d.get("orfs_mod_rows") or []):
            # 限值 = 表 a1)/b1) 相对限值与 §4.2.1.4.1 表 4.2-1 绝对例外中较
            # 宽松的一条；例外生效与否不再写备注（备注列已删），Limit 数值本身
            # 已经反映了最终采用的限值，超限仍按单元格标红。
            _det = rat_drivers.gsm_mod_limit_detail(o, _band, _nom)
            _lim = _det["limit"]
            _fail_n = (_lim is not None and neg is not None and neg > _lim)
            _fail_p = (_lim is not None and pos is not None and pos > _lim)
            _r += 1
            ws_mod.append([_band, _bw, _chan, _pcl, round(o, 2),
                           _num(_lim), _num(neg), _num(pos)])
            if _fail_n:
                ws_mod.cell(row=_r, column=7).fill = fail_fill
            if _fail_p:
                ws_mod.cell(row=_r, column=8).fill = fail_fill
    _finish(ws_mod, 8)
    return [ws_sw, ws_mod]


def _apply_sheet_order(wb, band_sheets=None):
    """页签顺序：测试配置 / 灵敏度探底 / 测试结果 / <频段> / 灵敏度图示。

    按频段拆出的结果页紧跟总表，其余页签（含隐藏的图示标签）排在后面。

    分 band 页直接用 band 名做页签名（不再带"结果_"前缀），所以这里不能再靠
    前缀识别，改为「不属于已知固定页」即视为分 band 页；调用方也可显式传入
    band_sheets 精确指定。
    """
    by_name = {ws.title: ws for ws in wb.worksheets}
    if band_sheets is None:
        _known = set(RESULT_SHEET_ORDER) | {"图示标签", "开关谱", "调制谱"}
        band_sheets = [ws.title for ws in wb.worksheets if ws.title not in _known]
    head = []
    for n in RESULT_SHEET_ORDER:
        if n in by_name:
            head.append(by_name[n])
        if n == "测试结果":
            head.extend(by_name[t] for t in band_sheets if t in by_name)
    rest = [ws for ws in wb.worksheets if ws not in head]
    wb._sheets = head + rest
    if wb.worksheets:
        # 打开文件默认停在「测试结果」：这张表才是用户真正要看的，
        # 「测试配置」只是留档。找不到该页（如快照只出两页）时退回第一页。
        try:
            wb.active = wb.sheetnames.index("测试结果")
        except ValueError:
            wb.active = 0


CHART_LABEL_SHEET = "图示标签"      # 隐藏辅助页：只存「要显示的横轴标签」


def _chart_label_positions(n, intervals=12):
    """返回横轴上要显示标签的位置（0 基下标）：首尾必含，中间等分。

    Excel 的类别轴只能按固定步长抽稀（tickLblSkip），步长又被 (n-1) 的
    因数卡死——587 个信道只有 1/2/293/586 四种选法，不是密成黑条就是只剩
    3 个；237 个信道步长只能取 4 → 60 个标签糊在一起。所以干脆不用
    tickLblSkip：改成自己排 13 个位置（首、尾 + 11 个等分点），写进隐藏
    辅助页，其余格子填空格 → Excel 只在这些位置画标签。
    """
    n = max(1, int(n))
    if n == 1:
        return [0]
    k = min(max(1, int(intervals)), n - 1)
    pos = sorted({0, n - 1} | {int(round(i * (n - 1) / float(k)))
                               for i in range(1, k)})
    # 信道少（间隔平均不到 1.5 个类别）时，四舍五入会造出「相邻两个标签」，
    # 文字直接粘在一起（CH37CH38）。这里强制最小间隔，宁可少一个标签。
    gap = 2 if (n - 1) / float(k) >= 1.5 else 1
    if gap > 1:
        keep = [pos[0]]
        for p in pos[1:-1]:
            if p - keep[-1] >= gap and (n - 1) - p >= gap:
                keep.append(p)
        keep.append(n - 1)
        return keep
    return pos


def _add_sensitivity_charts(wb, ws=None, exp_headers=None):
    """新增「灵敏度图示」页：一行 2 张图，每个频段（GSM）/(Band,BW)（LTE/WCDMA）一张。

    数据来自「测试结果」页；构建一个隐藏辅助数据页，把每张图的 x（信道）与
    各条 y 曲线（limit + 各 PCL/各功率档）重排成连续块，图表引用这些块。
    之所以不再直接引用结果表的连续行区间：GSM 同一频段会有多个 PCL，每个 PCL
    又各有低/中/高信道（组合顺序 = for pcl: for channel），旧逻辑把整个区间
    画成一条 "Sens" 线，x 轴上 CH128 重复出现、不同功率档混在一起看不出差别。
    现在每个 PCL 单独一条曲线，x 轴是该频段的信道集，直观对比各功率档。

    辅助页每张图占一个「列块」：第 1 行是块标题，第 2 行是各 series 名，
    第 3 行起每行一个 x 点（A 列=信道标签，其后每列一条 y 曲线）。
    """
    from openpyxl.chart import LineChart, Reference, Series
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.line import LineProperties
    from openpyxl.drawing.text import (Paragraph, ParagraphProperties,
                                       CharacterProperties, RichTextProperties)
    from openpyxl.utils import get_column_letter
    import math

    for _old in ("灵敏度图示", "结果图示", "灵敏度图表", "灵敏度图表数据",
                 CHART_LABEL_SHEET):
        if _old in wb.sheetnames:   # 旧版增强文件重新增强时先清掉旧图表页
            del wb[_old]
    if ws is None:
        ws = wb["测试结果"] if "测试结果" in wb.sheetnames else None
    if ws is None or ws.max_row < 2:
        return
    headers = exp_headers or [c.value for c in ws[1]]

    def header_idx(*names):
        for i, h in enumerate(headers, 1):
            n = str(h or "").replace("\n", "").replace(" ", "")
            for name in names:
                if n.startswith(name):
                    return i
        return None

    lim_i = header_idx("Senslimit", "灵敏度FullBW", "大功率灵敏度")
    # 灵敏度列按场景后缀动态识别：LTE 的 @Pmax/@Pmin、GSM 的 @PCLmax/@PCLmin、
    # 老版无后缀的 Sens。每条列就是一根独立曲线。
    sens_cols = []
    for i, h in enumerate(headers, 1):
        n = str(h or "").replace("\n", "").replace(" ", "")
        core = re.sub(r"\(.*\)$", "", n)
        m = _SCEN_SUFFIX_RE.match(core)
        # GSM 表头是 Sens@PCLmax，正则 group(1)="Sens"、group(2)="PCLmax"，
        # 图例直接用 PCLmax，不再额外补 "@"。
        if m and m.group(1).split("@")[0] == "Sens":
            sens_cols.append((i, m.group(2)))
        elif core == "Sens":
            sens_cols.append((i, "Sens"))
    # 信道列表头随勾选变化（UL Channel / DL Channel / UL/DL Channel），
    # 逐个匹配；频率列是第 4 列，这里必须优先命中信道列。
    ch_i = header_idx("UL/DLChannel", "ULChannel", "DLChannel", "信道") or 3
    pcl_i = header_idx("PCL") if _is_gsm_sheet(headers) else None
    if not (lim_i or sens_cols):
        return

    # 结果表按 combo 顺序写入。分组 key：GSM 只看频段（带宽固定 200kHz），
    # 其余制式看 (Band,BW)。组内按行顺序保留，后面再按 PCL/功率档拆曲线。
    groups = []          # [(key, first, last)]
    cur_key, first = None, None
    for r in range(2, ws.max_row + 1):
        band = str(ws.cell(row=r, column=1).value or "").strip()
        bw = str(ws.cell(row=r, column=2).value or "").strip()
        key = band if pcl_i else (band, bw)
        if key != cur_key:
            if cur_key is not None:
                groups.append((cur_key, first, r - 1))
            cur_key, first = key, r
    if cur_key is not None:
        groups.append((cur_key, first, ws.max_row))

    ws_chart = wb.create_sheet("灵敏度图示")
    ws_lab = wb.create_sheet(CHART_LABEL_SHEET)
    ws_lab.sheet_state = "hidden"

    chart_w, chart_h = 15, 10
    for key, first, last in groups:
        if last < first:
            continue
        # 收集每条曲线的 (分段名, 值) 与 x（信道）。分段名 = PCL 号（GSM）
        # 或功率档列名（LTE/WCDMA）；无分段信息时统一归到 "Sens"。
        xs = []
        series_data = []     # [(name, color, {x: value})]
        colors = ("C00000", "1F77B4", "2CA02C", "9467BD", "E377C2", "8C564B")
        seen = {}
        for r in range(first, last + 1):
            x = ws.cell(row=r, column=ch_i).value
            x = "" if x is None else str(x).strip()
            if x and x not in xs:
                xs.append(x)
            if pcl_i:
                seg = "PCL%s" % str(ws.cell(row=r, column=pcl_i).value or "").strip()
            else:
                seg = None
            for j, (col, sname) in enumerate(sens_cols):
                v = ws.cell(row=r, column=col).value
                if v in (None, ""):
                    continue
                try:
                    v = float(v)
                except (TypeError, ValueError):
                    continue
                name = seg if seg else sname
                if name not in seen:
                    seen[name] = (colors[len(seen) % len(colors)], {})
                seen[name][1][x] = v
        # limit：GSM 结果表有 Sens limit 列，取每个 x 上非空的第一个值；
        # 若不同 PCL limit 不同则各 PCL 自己那条线会带 limit——这里按 x 取首个。
        if lim_i:
            lim_by_x = {}
            for r in range(first, last + 1):
                x = ws.cell(row=r, column=ch_i).value
                x = "" if x is None else str(x).strip()
                v = ws.cell(row=r, column=lim_i).value
                if v not in (None, ""):
                    try:
                        lim_by_x.setdefault(x, float(v))
                    except (TypeError, ValueError):
                        pass
            if lim_by_x:
                seen["limit"] = ("00B050", lim_by_x)
        if not xs or not seen:
            continue

        # 统一 x 顺序：优先保持出现顺序（低/中/高），limit/各曲线缺的点留空。
        for name, (color, by_x) in seen.items():
            series_data.append((name, color, [by_x.get(x) for x in xs]))
        _show = set(_chart_label_positions(len(xs)))
        _maxlen = max([len(x) for x in xs] or [0])
        vals = [v for _n, _c, col in series_data for v in col if v is not None]
        if not vals:
            continue
        pad = max(1.0, (max(vals) - min(vals)) * 0.10)
        ymin = math.floor(min(vals) - pad)
        ymax = math.ceil(max(vals) + pad)

        # 辅助页块：列块序号 = 已加图表数。每块占 1 + len(series) 列。
        _n = len(ws_chart._charts)
        _base = 1 + _n * 12          # 每图最多 10 条曲线 + 标签列，留 12 列间隔
        _lab_col = _base
        ws_lab.cell(row=1, column=_lab_col, value=" ".join(
            str(t) for t in (key if isinstance(key, tuple) else (key,))))
        ws_lab.cell(row=2, column=_lab_col, value="信道")
        for i, x in enumerate(xs):
            ws_lab.cell(row=3 + i, column=_lab_col,
                        value=x if i in _show else " ")
        for j, (name, _color, colvals) in enumerate(series_data, 1):
            ws_lab.cell(row=2, column=_lab_col + j, value=name)
            for i, v in enumerate(colvals):
                if v is not None:
                    ws_lab.cell(row=3 + i, column=_lab_col + j, value=v)
        ws_lab.column_dimensions[get_column_letter(_lab_col)].width = 14

        chart = LineChart()
        chart.title = " ".join(str(t) for t in
                               (key if isinstance(key, tuple) else (key,)))
        chart.style = 13
        chart.visible_cells_only = False
        chart.legend.position = "b"
        chart.legend.overlay = False
        chart.x_axis.title = None
        chart.y_axis.title = None
        chart.y_axis.scaling.min = ymin
        chart.y_axis.scaling.max = ymax
        chart.y_axis.majorUnit = 1 if (ymax - ymin) <= 12 else 2
        chart.width, chart.height = chart_w, chart_h
        chart.x_axis.majorGridlines = None
        chart.y_axis.majorGridlines = None
        chart.x_axis.axPos = "b"
        chart.y_axis.axPos = "l"
        chart.x_axis.crosses = "min"
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.x_axis.tickLblPos = "nextTo"
        chart.y_axis.tickLblPos = "nextTo"
        chart.x_axis.majorTickMark = "out"
        chart.y_axis.majorTickMark = "out"
        chart.x_axis.tickLblSkip = 1
        _small = CharacterProperties(sz=800)
        chart.y_axis.txPr = RichText(
            p=[Paragraph(pPr=ParagraphProperties(defRPr=_small),
                         endParaRPr=_small)])
        _tiny = CharacterProperties(sz=700)
        _rot = len(_show) * _maxlen > 55
        _body = RichTextProperties(rot=-2700000) if _rot else None
        chart.x_axis.txPr = RichText(
            bodyPr=_body,
            p=[Paragraph(pPr=ParagraphProperties(defRPr=_tiny),
                         endParaRPr=_tiny)])
        axis_line = GraphicalProperties(ln=LineProperties(solidFill="808080",
                                                          w=6350))
        chart.x_axis.spPr = axis_line
        chart.y_axis.spPr = axis_line
        chart.x_axis.majorTickMark = "none"
        for j, (name, color, _colvals) in enumerate(series_data, 1):
            # 数值必须只引用第 3 行起的数据区：第 2 行是 series 名称（文本）。
            # 若从 min_row=2 开始，val 范围比 cat（A3:A{2+n}）多一格，Excel
            # 渲染时数据整体错位一格 → 曲线从 CH190 才开始、CH128 处出现
            # 竖直陡降，且图例名字被当成 0 值（2026-12-09 截图实证）。
            # 图例名已由 title=name 显式给出，辅助页第 2 行仅作人工核对。
            s = Series(Reference(ws_lab, min_col=_lab_col + j, min_row=3,
                                 max_row=2 + len(xs)), title=name)
            s.marker.symbol = "none"
            s.graphicalProperties.line.solidFill = color
            s.graphicalProperties.line.width = 13000
            s.smooth = False
            chart.series.append(s)
        chart.set_categories(Reference(ws_lab, min_col=_lab_col, min_row=3,
                                       max_row=2 + len(xs)))
        if not chart.series:
            continue
        # 一行 2 张图：15cm 宽约 9 列 + 1 列空白 → 间隔 10 列；
        # 10cm 高 ≈ 19 行，行间隔留 21 行。
        anchor = "%s%d" % (get_column_letter(1 + (_n % 2) * 10),
                           1 + (_n // 2) * 21)
        ws_chart.add_chart(chart, anchor)


def _is_gsm_sheet(headers):
    """结果表是否 GSM：老版 PCL 独立列，或新版 @PCL 指标列后缀。"""
    for h in headers or []:
        n = str(h or "").replace("\n", "").replace(" ", "")
        if n.startswith("PCL") or "@PCL" in n:
            return True
    return False


def export_results(result, path_xlsx, path_txt, detail=True, charts=None):
    """把完整测量结果导出为 xlsx 与 txt。返回 (ok, err)。

    result = {"time", "cfg", "items":[{"combo","data","rows"}], "limits"}
    detail=False 时跳过「灵敏度探底明细」页与其文本段——测试过程中的同步快照
    用它：明细页行数 = 组合数 × 扫描点数（7096 组合可达 10 万行），每次全量
    重写要好几秒，不适合每隔几十秒落一次盘。
    charts=None 时跟随 detail；过程中的 _partial 快照显式传 charts=True，
    这样异常关闭时最后一份快照里已经有「灵敏度图示」，不必等正式导出。
    """
    items = result.get("items") or []
    cfg = result.get("cfg") or {}
    if charts is None:
        charts = detail
    # 结果表按本次勾选的指标 + 灵敏度功率档动态生成列
    _metrics = cfg.get("metrics")
    _mode = cfg.get("sens_power_mode", "high")
    _psu_on = bool(cfg.get("psu_enable", True))
    _pmodes = configured_power_modes(cfg)
    _rat_key = (str(cfg.get("rat") or "").strip().upper() or
                ("GSM" if is_gsm_rat() else "LTE"))
    # GSM：PCL 展开成语义后缀（@PCLmax / @PCLmin / @PCLc1…），逐 PCL
    # items 合并成「同一信道一行」；原始 items 仍用于探底明细与 ORFS 章节。
    _pcls = (gsm_pcl_tags_for_cfg(cfg)[0] if _rat_key == "GSM" else None)
    if _rat_key == "GSM":
        set_gsm_pcl_context(gsm_pcl_tags_for_cfg(cfg))
    exp_headers = wide_headers(_metrics, _mode, _psu_on, _pmodes,
                               gsm_pcls=_pcls)
    _disp_items = (gsm_display_items(items, cfg, metrics=_metrics,
                                     psu_enable=_psu_on, power_modes=_pmodes,
                                     gsm_pcls=_pcls, sens_power_mode=_mode)
                   if _rat_key == "GSM" else items)
    # TXT 与 XLSX 的结果表都给有判定口径的指标各留一列 Limit（灵敏度已有 Sens limit）
    exp_headers_full, exp_desc = xlsx_limit_columns(exp_headers, cfg, _rat_key)

    def _expand_row(wide, combo_label):
        out, wi = [], 0
        for dsc in exp_desc:
            if dsc:
                out.append(xlsx_limit_cell_value(dsc, cfg, combo_label))
            else:
                out.append(wide[wi] if wi < len(wide) else "")
                wi += 1
        return out

    # ---- TXT ----
    try:
        lines = []
        lines.append("CMW500 %s 射频指标测试报告（信令模式）" %
                     (RAT.label if RAT else "LTE"))
        lines.append("=" * 60)
        if result.get("snapshot"):
            # 过程中快照：必须写明还没跑完，否则会被当成最终报告
            lines.append("【过程中快照·尚未跑完】已完成 %d/%d 个组合（%.1f%%），"
                         "正式报告在整轮跑完后生成" %
                         (int(result.get("progress") or len(items)),
                          int(result.get("total") or len(items)),
                          100.0 * (result.get("progress") or len(items)) /
                          max(int(result.get("total") or len(items)), 1)))
            lines.append("")
        _st = result.get("start_time") or result.get("time", "")
        _et = result.get("end_time") or result.get("time", "")
        _el = result.get("elapsed_str") or ""
        lines.append("开始时间: %s" % _st)
        lines.append("结束时间: %s" % _et)
        if _el:
            lines.append("总耗时: %s（%.1f 秒）" % (_el, result.get("elapsed_sec", 0)))
        lines.append("CMW500: %s  %s" %
                     (link_desc(link_addr(cfg, "cmw"), cfg.get("cmw_port")),
                      rx_path_desc(cfg.get("rx_path"), cfg)))
        lines.append("接收路径模式: %s" % rx_path_label(cfg.get("rx_path")))
        lines.append("频段 / 各自带宽: %s" %
                     band_bws_summary(cfg.get("bands") or [],
                                      cfg.get("band_bws") or {}))
        _ch_desc = ("每段各低/中/高 3 点（多段按频率低→高）"
                    if is_gsm_rat() else "低/中/高")
        lines.append("带宽并集: %s   每频段每带宽信道: %s" %
                     (",".join(bw_label(w) for w in (cfg.get("bws") or [])) or "默认",
                      _ch_desc))
        lines.append("频段/带宽/信道数据源: %s" % channel_table_source())
        psu_on = cfg.get("psu_enable")
        lines.append("电源: %s  通道=%s  电压=%sV" %
                     ("启用" if psu_on else "未启用",
                      cfg.get("psu_channel", ""), cfg.get("psu_voltage", "")))
        lines.append("")
        lines.append("【测试结果（指标按列，一行一个频段/带宽/信道）】")
        lines.append(" | ".join(exp_headers_full))
        for it in _disp_items:
            _wr = _expand_row(it.get("wide") or [], it.get("combo", ""))
            lines.append(" | ".join(str(x) for x in _wr))
        if is_gsm_rat() and any((it.get("data") or {}).get("orfs_mod_rows")
                               or (it.get("data") or {}).get("orfs_sw_rows")
                               for it in items):
            # 开关谱/调制谱按仪表频偏表逐点给（每点还分左右两侧），汇总表一格放不下，
            # 表里不再列；全量在本文末尾章节 + xlsx 的「开关谱」「调制谱」两页。
            lines.append("注：开关谱/调制谱按仪表频偏表逐点记录（调制谱 11 点、"
                         "开关谱 4 点，各分左右两侧），不列入上表；全量数据见文末"
                         "【开关谱/调制谱】章节（xlsx 另见「开关谱」「调制谱」两页）。")
        lines.append("")
        # 只有勾选灵敏度时才输出探底明细 section（纯 TX 测试此 section 完全无内容）
        if detail and _metrics and _metrics.get("sensitivity"):
            lines.append("【灵敏度探底明细】")
            # 制式按本轮 cfg["rat"] 取（与明细页列名同口径）：测完 GSM 再导出，
            # 判定标准也必须是 BER，不能因为界面已切回 LTE 而串制式
            _rat_key = str(cfg.get("rat") or "").strip().upper() or "LTE"
            _prof = _profile_for_key(_rat_key)
            if _prof is not None:
                # 与日志同口径：GSM 用 TS 51.010 的 BER ≤ 2.44%，其余按
                # 100-throughput 折算并按 WCDMA 叫 BLER
                _bl = getattr(_prof, "sens_ber_limit", None)
                try:
                    _bl_v = float(_bl()) if callable(_bl) else \
                        (100.0 - float(cfg.get("sens_throughput", 95)))
                except (TypeError, ValueError):
                    _bl_v = 100.0 - float(cfg.get("sens_throughput", 95))
                _crit = "%s <= %.2f%%（%s）" % (
                    "BER" if _prof.key == "GSM" else "BLER", _bl_v,
                    _prof.bler_commands(cfg, -100)["fetch"])
            else:
                _crit = ("Throughput >= %s%%（FETC:LTE:SIGN:EBLer:REL? "
                         "第2值 Total TPut）" % cfg.get("sens_throughput", 95))
            lines.append("判定标准: " + _crit)
            for it in items:
                d = it.get("data") or {}
                for tag, sens in (("大功率", d.get("sensitivity")),
                                  ("小功率", d.get("sensitivity_low"))):
                    if sens and sens.get("table"):
                        lines.append("组合: %s [%s]" % (it["combo"], tag))
                        for rec in sens["table"]:
                            if _rat_key == "LTE":
                                bwv = rec.get("level_bw")
                                if bwv is None:
                                    bwv = epre_to_fullbw(rec["level"], "")
                                lines.append("  RS EPRE %7.1f / FullBW %8s dBm  TPut=%7s%%  %s  [%s]" %
                                             (rec["level"], fmt(bwv, 2), fmt(rec.get("throughput")),
                                              "PASS" if rec["pass"] else "FAIL",
                                              rec.get("phase", "")))
                            else:
                                # GSM/WCDMA：电平就是小区/CPICH 功率本身，判据量
                                # 直接印 BER/BLER（不能把 100-BER 的等价 TPut 冒充）
                                lines.append("  %s %7.1f dBm  %s=%7s%%  %s  [%s]" %
                                             (sens_level_label(_rat_key), rec["level"],
                                              sens_metric_label(_rat_key),
                                              fmt(sens_metric_value(rec, _rat_key)),
                                              "PASS" if rec["pass"] else "FAIL",
                                              rec.get("phase", "")))
        # --- 开关谱/调制谱：照抄仪表 Table View 的版面 ---
        # 仪表 GSM Measurement → Spectrum Modulation / Switching 页面就是这张表：
        #   频偏 | Negative | Positive，调制谱单位 dB（相对载波），开关谱单位 dBm。
        # 参考工具把整段数组写进两份 txt；我们原来只留一个 max，超限时看不出是
        # 哪个频偏、差多少。这里按仪表口径逐点列出，并按频偏折成两侧对照。
        _spec_rows = []
        for it in items:
            d = it.get("data") or {}
            if d.get("orfs_mod_rows") or d.get("orfs_sw_rows"):
                _spec_rows.append((it.get("combo"), d))
        if detail and _spec_rows:
            lines.append("")
            lines.append("【开关谱/调制谱（限值取 3GPP TS 45.005 原表）】")
            lines.append("  调制谱：§4.2.1.3 表 a1)（900 族）/ 表 b1)（DCS1800），Case 1=GMSK，")
            lines.append("          单位 dB（30 kHz 带宽相对载波），按 MS 功率等级分行的原表值")
            lines.append("  开关谱：§4.2.2 表 4.2-4a（MS），单位 dBm（绝对功率），规范只给")
            lines.append("          400/600/1200/1800 kHz 四点，只测这四点；800/1000/1400 kHz")
            lines.append("          3GPP 无限值，已从测试项中去掉，不做插值")

            def _pv(v):
                return "  --  " if v is None else "%7.2f" % v

            for combo, d in _spec_rows:
                _cband, _cbw, _cchan, _cpcl = combo_label_parts(combo)
                _cnom = combo_nominal_dbm(_cband, _cpcl)
                lines.append("")
                lines.append("组合: %s（标称功率 %s dBm → 限值取该等级行）"
                             % (combo, fmt(_cnom, 0)))
                _ref = d.get("orfs_sw_ref_dbm")
                for tag, key, unit in (
                        ("调制谱 Spectrum Modulation", "orfs_mod", "dB"),
                        ("开关谱 Spectrum Switching", "orfs_sw", "dBm")):
                    _rows = d.get(key + "_rows") or []
                    if not _rows:
                        continue
                    _extra = ""
                    if key == "orfs_sw" and _ref is not None:
                        _extra = "，Ref %.2f dBm（突发功率）" % _ref
                    lines.append("  %s（单位 %s%s）" % (tag, unit, _extra))
                    lines.append("    频偏 MHz      Limit    Negative   Positive  判定")
                    _nfail = 0
                    _margins = []
                    for _o, _neg, _pos in _rows:
                        if key == "orfs_sw":
                            _lim = rat_drivers.gsm_sw_spectrum_limit(_o, _cnom)
                        else:
                            _lim = rat_drivers.gsm_mod_spectrum_limit(
                                _o, _cband, _cnom)
                        _vals = [v for v in (_neg, _pos) if v is not None]
                        if _lim is None:
                            # 3GPP 只在 400/600/1200/1800 kHz 给限值，其余只记录
                            lines.append("    %7.2f  %9s    %s    %s  %s"
                                         % (_o, "   --", _pv(_neg), _pv(_pos),
                                            "仅记录"))
                            continue
                        _bad = [_v for _v in _vals if _v > _lim]
                        if _bad:
                            _nfail += 1
                        if _vals:
                            _margins.append(_lim - max(_vals))
                        lines.append("    %7.2f  %9.2f    %s    %s  %s"
                                     % (_o, _lim, _pv(_neg), _pv(_pos),
                                        "FAIL" if _bad else "PASS"))
                    _w = d.get(key + "_offset_mhz")
                    _ms = ("，最小余量 %+.2f dB" % min(_margins)) if _margins else ""
                    if key == "orfs_sw":
                        lines.append("    最差 %s dBc (%s dBm) @ %+.1f MHz%s%s"
                                     % (fmt(d.get("orfs_sw"), 2),
                                        fmt(d.get("orfs_sw_dbm"), 2),
                                        _w or 0.0, _ms,
                                        "，%d 点超限" % _nfail if _nfail else ""))
                    else:
                        lines.append("    最差 %s dB @ %+.1f MHz%s%s"
                                     % (fmt(d.get("orfs_mod"), 2), _w or 0.0,
                                        _ms,
                                        "，%d 点超限" % _nfail if _nfail else ""))
        lines.append("")
        _combo_cnt = len(items)
        _el = result.get("elapsed_str") or ""
        _el_sec = result.get("elapsed_sec", 0)
        lines.append("=" * 60)
        lines.append("完成组合: %d" % _combo_cnt)
        if _el:
            lines.append("总耗时: %s（%.1f 秒）  平均每组合: %.1f 秒" %
                         (_el, _el_sec, (_el_sec / _combo_cnt) if _combo_cnt else 0))
        with open(path_txt, "w", encoding="utf-8-sig") as f:
            f.write("\n".join(lines))
    except Exception as exc:
        return False, "TXT 写入失败: %s" % exc

    if path_xlsx is None:
        # 只要 txt（测试过程中的逐组合同步保存）：跳过整表重建
        return True, ""

    # ---- XLSX（openpyxl，缺失时降级为 CSV）----
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        wb = Workbook()
        ws = wb.active
        ws.title = "测试结果"
        # 除灵敏度 limit 已在界面显示外，其它有判定口径的指标各插入一列 Limit
        xlsx_headers, limit_desc = exp_headers_full, exp_desc

        # --- 高亮判定辅助 ---
        _FAIL_FILL = PatternFill(start_color=XLSX_FAIL_COLOR,
                                 end_color=XLSX_FAIL_COLOR,
                                 fill_type="solid")   # 红：数值比 limit 差
        _EMPTY_FILL = PatternFill(start_color=XLSX_EMPTY_COLOR,
                                  end_color=XLSX_EMPTY_COLOR,
                                  fill_type="solid")  # 橙：没有测到数据（空值）
        limits_dict = {}
        # 优先从 result["cfg"] 拿用户配置的 limit（evm_lim/aclr_lim/freq_lim/sens_lim）
        try:
            limits_dict["evm_lim"] = result["cfg"].get("evm_lim", "")
            limits_dict["aclr_lim"] = result["cfg"].get("aclr_lim", "")
            limits_dict["freq_lim"] = result["cfg"].get("freq_lim", "")
        except (TypeError, KeyError):
            pass
        # 组合列统一 4 列：Band/BW/Channel/Frequency。GSM 的 PCL 已做指标列后缀。
        _prefix_n = 4

        def _cell_fill(col_idx, header, val, combo_label):
            """单元格（1-based）是否需要彩色高亮：红=超限、橙=未测到数据。

            判定口径统一在 xlsx_highlight_kind()（与旧报告增强共用）：红=数值
            比 limit 差（EVM/频率误差超上限、E-UTRA ACLR 低于下限、灵敏度高于
            该组合 3GPP REFSENS）；橙=该格没有测到数据。Limit 列本身不判定。
            """
            if col_idx <= _prefix_n:
                return None
            kind = xlsx_highlight_kind(header, val, limits_dict,
                                       refsens_limit_from_combo(combo_label),
                                       combo_limits=(
                                           gsm_combo_cell_limits(combo_label)
                                           if _rat_key == "GSM" else None))
            if kind == "fail":
                return _FAIL_FILL
            if kind == "empty":
                return _EMPTY_FILL
            return None

        def _write_result_sheet(sheet, subset):
            """写一张结果表（总表或单频段页）：表头 + Limit 列 + 数值 + 高亮。"""
            from openpyxl.utils import get_column_letter as _gcl
            sheet.append(xlsx_headers)
            for c in sheet[1]:
                c.font = Font(bold=True)
            for row_idx, it in enumerate(subset, 2):
                wide = it.get("wide") or []
                combo_label = it.get("combo", "")
                wi = 0  # 原数据列下标（Limit 列不占 wide）
                for col_idx, (header, dsc) in enumerate(
                        zip(xlsx_headers, limit_desc), 1):
                    if dsc:
                        val = xlsx_limit_cell_value(dsc, cfg, combo_label)
                    else:
                        val = wide[wi] if wi < len(wide) else ""
                        wi += 1
                    c = sheet.cell(row=row_idx, column=col_idx,
                                   value=xlsx_cell_value(val))
                    nf = xlsx_number_format(val)
                    if nf:
                        c.number_format = nf
                    fill = None if dsc else _cell_fill(col_idx, header, val, combo_label)
                    if fill is not None:
                        c.fill = fill
            xlsx_polish(sheet, center=True, max_width=30)
            # 冻结首行 + 4 个组合列（GSM 的 PCL 已并入指标列）
            sheet.freeze_panes = "%s2" % _gcl(_prefix_n + 1)
            if sheet.max_row > 1:
                sheet.auto_filter.ref = "A1:%s%d" % (
                    _gcl(len(xlsx_headers)), sheet.max_row)

        _write_result_sheet(ws, _disp_items)
        # 按频段拆 sheet：一个频段的所有指标（含 Limit）在同一页；
        # 总表「测试结果」保留，便于跨频段筛选和给「灵敏度图示」供数。
        _band_items = {}
        for _it in _disp_items:
            _b = combo_label_parts(_it.get("combo", ""))[0]
            _band_items.setdefault(_b, []).append(_it)
        for _b, _sub in _band_items.items():
            _safe = re.sub(r'[\\/*?:\[\]]', "_", str(_b))[:31]
            # 分 band 页直接以 band 命名（不再加"结果_"前缀），便于定位与排序
            _sheet = wb.create_sheet(_safe)
            _write_result_sheet(_sheet, _sub)
        if detail:
            # 灵敏度明细页（大功率 / 小功率两套）
            # 列名跟制式走（按本轮 cfg["rat"]，不是界面当前制式）：
            #   LTE  → RS EPRE(dBm/15kHz) | Full Cell BW(dBm) | Throughput(%)
            #   GSM  → Cell Power(dBm) | BER(%)，FullBW 与电平同值不重复出列
            #   WCDMA→ CPICH Power(dBm) | BLER(%)
            _rat_key = str(cfg.get("rat") or "").strip().upper() or "LTE"
            _is_lte = _rat_key == "LTE"
            ws2 = wb.create_sheet("灵敏度探底")
            ws2.append(["频段", "带宽", "信道", "功率档",
                        sens_level_label(_rat_key)]
                       + (["Full Cell BW(dBm)"] if _is_lte else [])
                       + ["%s(%%)" % sens_metric_label(_rat_key),
                          "是否满足门限", "扫描阶段", "原始返回"])
            for c in ws2[1]:
                c.font = Font(bold=True)
            for it in items:
                d = it.get("data") or {}
                by_mode = d.get("_sens_by_mode") or {}
                sens_pairs = []
                for pm in _pmodes:
                    s = by_mode.get(pm)
                    if s is None and pm == "high":
                        s = d.get("sensitivity")
                    elif s is None and pm == "low":
                        s = d.get("sensitivity_low")
                    if s:
                        sens_pairs.append((power_mode_label(pm), s))
                if not sens_pairs:
                    sens_pairs = [(power_mode_label(pm), s) for pm, s in
                                  (("high", d.get("sensitivity")),
                                   ("low", d.get("sensitivity_low"))) if s]
                for tag, sens in sens_pairs:
                    if sens:
                        # 组合拆成 频段/带宽/信道 三列：明细动辄上千行，按频段或
                        # 带宽筛选是刚需（与开关谱/调制谱页同一口径）
                        _cb, _cw, _cc = combo_label_parts(it["combo"])[:3]
                        for rec in sens.get("table", []):
                            ws2.append([xlsx_cell_value(x) for x in
                                        [_cb, _cw, _cc, tag, rec["level"]]
                                        + ([rec.get("level_bw")] if _is_lte else [])
                                        + [sens_metric_value(rec, _rat_key),
                                           "PASS" if rec["pass"] else "FAIL",
                                           rec.get("phase", ""), rec["raw"]]])
            # 原始返回列可能很长：整表列宽上限先夹到 60，再单独把这一列按实际内容
            # 展开（上限 RAW_COL_MAX_W），长串自动换行，保证内容完整可见而不是被截断
            xlsx_polish(ws2, center=True, max_width=60)
            from openpyxl.styles import Alignment as _Al
            from openpyxl.utils import get_column_letter as _cl
            _raw_col = _cl(ws2.max_column)
            _raw_vals = [str(_c.value) for _c in ws2[_raw_col][1:] if _c.value is not None]
            _raw_w = max([xlsx_text_width(v) for v in _raw_vals] or [0])
            ws2.column_dimensions[_raw_col].width = max(26, min(RAW_COL_MAX_W, _raw_w + 2))
            for _c in ws2[_raw_col][1:]:
                # 原始返回是自由文本，左对齐比居中好读；开自动换行保证长串不被截断
                _c.alignment = _Al(horizontal="left", vertical="center", wrap_text=True)
            ws2.freeze_panes = "A2"
            # 明细动辄几百行（逐点扫描），表头筛选是刚需：按组合/功率档/阶段筛
            if ws2.max_row > 1:
                ws2.auto_filter.ref = "A1:%s%d" % (_cl(ws2.max_column),
                                                   ws2.max_row)
        # --- 开关谱 / 调制谱：各一页长表 ---
        # 仪表数组是「20 负 + 载波 + 20 正」41 个槽，真正有值的只有频偏表里的
        # 那几个点（调制谱 11 点、开关谱 4 点）。按「组合 × 频偏」铺成一行一点，
        # 组合拆成 频段/带宽/信道/PCL 四列 + 首行冻结 + 自动筛选，
        # 想只看「DCS 1800 的 0.4MHz」直接筛三列即可。
        # 限值全部取 3GPP 原表（见 rat_drivers.GSM_MOD_LIMIT_TABLE / GSM_SW_LIMIT_TABLE）：
        #   调制谱 TS 45.005 §4.2.1.3 表 a1)/b1)，单位 dB，100k +0.5 / 200k -30 /
        #   250k -33 / ≥400k -60（900 族到 1.8M；功率等级不同行会不同）；
        #   开关谱 §4.2.2 表 4.2-4a，单位**绝对 dBm**（≤37 dBm 行 400/600/1200/1800
        #   = -23/-26/-32/-36），实测 dBm 直接比，不再折算 dBc。
        # 实测值超过 Limit 就把该格标红（与 LTE 结果页同一套红），备注列同时写
        # 「超限」便于筛选。
        _spec_items = []
        for it in items:
            _d = it.get("data") or {}
            if _d.get("orfs_mod_rows") or _d.get("orfs_sw_rows"):
                _spec_items.append((it.get("combo", ""), _d))
        if detail and _spec_items:
            write_orfs_sheets(wb, _spec_items)
        # 配置页
        ws3 = wb.create_sheet("测试配置")
        ws3.append(["项目", "值"])
        for c in ws3[1]:
            c.font = Font(bold=True)
        _st = result.get("start_time") or result.get("time", "")
        _et = result.get("end_time") or result.get("time", "")
        _el = result.get("elapsed_str") or ""
        ws3.append(["开始时间", _st])
        ws3.append(["结束时间", _et])
        if _el:
            ws3.append(["总耗时", "%s (%.1f 秒)" % (_el, result.get("elapsed_sec", 0))])
        for k in ("cmw_ip", "cmw_port", "rf", "rx", "enp", "eatt", "rsrp",
                  "pmax", "freq", "psu_enable", "psu_channel",
                  "psu_voltage", "sens_start", "sens_stop", "sens_step",
                  "sens_near", "sens_coarse", "sens_throughput",
                  # 判定限值必须进报告：否则事后（或旧报告增强）无法按 limit
                  # 复核哪些点超限，同一份数据在不同机器上可能标出不同颜色
                  "evm_lim", "aclr_lim", "freq_lim", "sens_lim"):
            # 配置值也走数值转换：'3.800' / '23' 这类以文本写进去同样会被
            # Excel 画上「文本型数字」绿三角，每个 sheet 都要干净
            _raw = cfg.get(k, "")
            ws3.append([k, xlsx_cell_value(_raw)])
            _nf = xlsx_number_format(_raw)
            if _nf:
                ws3.cell(row=ws3.max_row, column=2).number_format = _nf
        ws3.append(["bands", ",".join(band_label(b) for b in (cfg.get("bands") or []))])
        ws3.append(["bws", ",".join(bw_label(w) for w in (cfg.get("bws") or []))])
        _bb = cfg.get("band_bws") or {}
        for _b in (cfg.get("bands") or []):
            ws3.append(["band %s" % band_label(_b),
                        ",".join(bw_label(_w) for _w in (_bb.get(_b) or []))])
        ws3.append(["channel_source", channel_table_source()])
        if is_gsm_rat():
            # 开关谱/调制谱的限值来源必须进报告：按本次实际频段 + 标称功率等级，
            # 把用到的 3GPP 表行原文写下来，事后复核/换机器复跑都对得上口径。
            for _b in (cfg.get("bands") or []):
                try:
                    _pm = rat_drivers.gsm_pcl_dbm(
                        _b, rat_drivers.gsm_maxpower_pcl(_b))
                    _lm, _ls = rat_drivers.gsm_orfs_limit_summary(_b, _pm)
                except Exception:
                    continue
                ws3.append(["orfs_limit %s (调制谱)" % band_label(_b), _lm])
                ws3.append(["orfs_limit %s (开关谱)" % band_label(_b), _ls])
            # 频差/相差的 3GPP 判定口径：相差 RMS 5°（峰值 20° 不在宽表展示，
            # 仅记录）；频差 0.1 ppm 随 ARFCN 缩放，逐频段写实际限值范围
            ws3.append(["gsm_phase_limit",
                        "TS 45.005 §4.6.1：GMSK 相位误差 RMS≤%.0f°、"
                        "峰值≤%.0f°（宽表 PhaseErr 列按 RMS 判）"
                        % (rat_drivers.GSM_PHASE_RMS_LIMIT,
                           rat_drivers.GSM_PHASE_PEAK_LIMIT)])
            for _b in (cfg.get("bands") or []):
                try:
                    _f_lo = rat_drivers.gsm_freq_err_limit_hz(
                        _b, rat_drivers.gsm_all_channels(
                            rat_drivers.load_band_data(rat_drivers.RAT_GSM)[0]
                            .get(_b) or {})[0])
                    _f_hi = rat_drivers.gsm_freq_err_limit_hz(
                        _b, rat_drivers.gsm_all_channels(
                            rat_drivers.load_band_data(rat_drivers.RAT_GSM)[0]
                            .get(_b) or {})[-1])
                except Exception:
                    continue
                ws3.append(["gsm_freq_limit %s" % band_label(_b),
                            "TS 45.010 §6.1：0.1ppm×上行载波，限值 %.1f~%.1f Hz"
                            "（随 ARFCN 缩放，宽表 FreqErr 列逐组合判定）"
                            % (min(_f_lo, _f_hi), max(_f_lo, _f_hi))])
        ws3.append(["cell_color_legend", XLSX_COLOR_LEGEND])
        # 配置页是「项目 / 值」两列：两列都靠左（center=False → 显式左对齐），
        # 只做列宽自适应。不显式设的话数字值会靠右，"3.800" 与文字混排很乱。
        xlsx_polish(ws3, center=False, max_width=72)
        if charts:
            # 图表页：正式导出与「带图的同步快照」都生成；纯 txt 快照不进来
            try:
                _add_sensitivity_charts(wb, ws, xlsx_headers)
            except Exception:
                # 图表是增值页，任何 openpyxl 图表 API 差异都不能让主结果丢掉
                pass
        _apply_sheet_order(wb)   # 固定页签：测试配置/灵敏度探底/测试结果/灵敏度图示
        wb.save(path_xlsx)
    except ImportError:
        # 降级：用 CSV 内容写入 .csv（同名），并提示
        import csv as _csv
        alt = os.path.splitext(path_xlsx)[0] + ".csv"
        with open(alt, "w", newline="", encoding="utf-8-sig") as f:
            w = _csv.writer(f)
            w.writerow(exp_headers)
            for it in _disp_items:
                w.writerow(it.get("wide") or [])
        return True, "openpyxl 未安装，已改为 CSV: %s" % alt
    except Exception as exc:
        return False, "XLSX 写入失败: %s" % exc

    return True, ""


def enhance_existing_xlsx(path, out_path=None):
    """给旧版导出的结果 xlsx 补上「空值标橙 + 超限标红 + 分频段灵敏度图表」。

    不重新测量、不重建「灵敏度探底」明细：只改「测试结果」页的填充色，
    在「测试配置」页补一条颜色图例，并追加两个图表页。默认另存为
    ``*_enhanced.xlsx``，原报告保持不动。返回 (ok, message)。
    """
    import openpyxl
    from openpyxl.styles import PatternFill
    if not os.path.isfile(path):
        return False, "文件不存在: %s" % path
    if out_path is None:
        root, ext = os.path.splitext(path)
        out_path = root + "_enhanced" + (ext or ".xlsx")
    try:
        wb = openpyxl.load_workbook(path)
        if "测试结果" not in wb.sheetnames:
            return False, "缺少「测试结果」页: %s" % path
        ws = wb["测试结果"]
        headers = [c.value for c in ws[1]]
        if not headers:
            return False, "「测试结果」页没有表头: %s" % path

        empty_fill = PatternFill(start_color=XLSX_EMPTY_COLOR,
                                 end_color=XLSX_EMPTY_COLOR,
                                 fill_type="solid")   # 橙：没有测到数据
        fail_fill = PatternFill(start_color=XLSX_FAIL_COLOR,
                                end_color=XLSX_FAIL_COLOR,
                                fill_type="solid")    # 红：数值比 limit 差

        def _plain(h):
            return str(h or "").replace("\n", "").replace(" ", "")

        limit_col = None
        for i, h in enumerate(headers, 1):
            if i > 3 and _plain(h).startswith("Senslimit"):
                limit_col = i
        # 旧报告里没有 cfg 快照：EVM/ACLR/频率三个限值从「测试配置」页回读
        # （导出时 cfg 的 evm_lim/aclr_lim/freq_lim 就写在这页）
        _limits = {}
        if "测试配置" in wb.sheetnames:
            for _r in wb["测试配置"].iter_rows(min_row=2):
                _k = str(_r[0].value or "").strip()
                if _k in ("evm_lim", "aclr_lim", "freq_lim") and len(_r) > 1:
                    _limits[_k] = _r[1].value
        # 旧版报告没把限值写进配置页：退回工具默认限值（与导出时用的是同一套
        # 默认值），否则这些报告只能标出空值，永远标不出「超限」红
        for _k in ("evm_lim", "aclr_lim", "freq_lim"):
            if str(_limits.get(_k) or "").strip() in ("", "None"):
                _limits[_k] = CONFIG_DEFAULTS.get(_k, "")

        items = []
        empty_n = fail_n = 0
        for row in ws.iter_rows(min_row=2):
            vals = [c.value for c in row]
            items.append({"wide": vals, "combo": ""})
            # 该行的灵敏度限值 = 「Sens limit」列（没有该列/为空则不判灵敏度）
            lim = row[limit_col - 1].value if limit_col else None
            for i, c in enumerate(row, 1):
                if i <= 3:
                    continue
                kind = xlsx_highlight_kind(headers[i - 1], c.value, _limits, lim)
                if kind == "fail":
                    c.fill = fail_fill
                    fail_n += 1
                elif kind == "empty":
                    c.fill = empty_fill
                    empty_n += 1

        # 图表页可能已存在（旧版增强文件再次增强）：先删旧的再重建
        for name in ("灵敏度图示", "结果图示", "灵敏度图表", "灵敏度图表数据"):
            if name in wb.sheetnames:
                del wb[name]
        if "测试配置" in wb.sheetnames:
            _cfg = wb["测试配置"]
            # 图例可能来自旧版（浅红/深红口径）：有就改成当前口径，没有就追加
            _lg = None
            for r in _cfg.iter_rows(min_row=2):
                if r and str(r[0].value or "").strip() == "cell_color_legend":
                    _lg = r[0]
                    break
            if _lg is None:
                _cfg.append(["cell_color_legend", XLSX_COLOR_LEGEND])
            else:
                _lg.offset(column=1).value = XLSX_COLOR_LEGEND

        _add_sensitivity_charts(wb, ws, headers)
        _apply_sheet_order(wb)   # 固定页签：测试配置/灵敏度探底/测试结果/灵敏度图示
        wb.save(out_path)
        _charts = len(wb["灵敏度图示"]._charts) if "灵敏度图示" in wb.sheetnames else 0
        return True, "%s：%d 个空值标橙、%d 个超限标红、%d 张图表" % (
            out_path, empty_n, fail_n, _charts)
    except Exception as exc:
        return False, "增强失败 %s: %s" % (path, exc)


def export_checkpoint_report(reason="异常退出恢复", log=None, out_dir=None):
    """把未完成的断点重建成一份带图表的标准 xlsx（掉电/强杀后的兜底）。

    断点本身是工具内部格式（meta + jsonl），人不方便直接看；这里用 meta 里的
    cfg_slim 还原配置，配合已完成组合重新走一遍正式导出，产出
    `result/<制式>_<stamp>_recovered.xlsx`（含结果表、配置页、灵敏度图示）。
    前缀取断点里的 rat（LTE_/WCDMA_/GSM_），与正式报告、日志同名同前缀。
    没有断点、或旧版断点缺 cfg_slim 时返回 None（不影响续测）。
    """
    st = read_checkpoint()
    if not st or not st.get("items"):
        return None
    cfg = st.get("cfg_slim")
    if not isinstance(cfg, dict) or not cfg:
        if log:
            log("[恢复] 断点缺少配置快照（旧版本遗留），无法重建报告；续测不受影响")
        return None
    cfg = dict(cfg)
    cfg["combos"] = [tuple(c) for c in (st.get("combos") or [])]
    now = datetime.datetime.now()
    stamp = st.get("stamp") or now.strftime("%Y%m%d_%H%M%S")
    result = {
        "time": now.isoformat(timespec="seconds"),
        "start_time": st.get("created_at") or now.isoformat(timespec="seconds"),
        "end_time": now.isoformat(timespec="seconds"),
        "cfg": cfg, "items": list(st["items"]), "all_invalid": False,
        "interrupted": True, "interrupt_reason": reason,
        "progress": st.get("done"), "total": st.get("total"),
    }
    os.makedirs(out_dir or RESULT_DIR, exist_ok=True)
    _out = out_dir or RESULT_DIR
    # 恢复报告的前缀也跟断点里的制式走（断点 cfg_slim 带 rat）
    _pfx = rat_file_prefix(cfg.get("rat"))
    xlsx = os.path.join(_out, "%s_%s_recovered.xlsx" % (_pfx, stamp))
    txt = os.path.join(_out, "%s_%s_recovered.txt" % (_pfx, stamp))
    ok, err = export_results(result, xlsx, txt)
    if log:
        log("[恢复] %s：断点中 %d/%d 个组合已重建为 %s%s"
            % (reason, len(result["items"]), int(st.get("total") or 0),
               os.path.basename(xlsx), "" if ok else "（失败：%s）" % err))
    return xlsx if ok else None


# ----------------------------------------------------------------------------
# 自检 / 演示（无仪表）
# ----------------------------------------------------------------------------


def demo_measurement(cfg):
    """生成演示测量结果（与真机结构一致），用于无仪表验证界面与导出。"""
    # 首位 0 = Reliability Indicator OK（手册 p.1736，与真机 FETCh 结构一致）
    ma = [0, 0, 2.31, 2.55, 4.10, 4.52, 1.92, 2.14, 3.01, 3.28,
          1.21, 1.33, 2.02, 2.19, -32.5, -12.3, 0.42, 22.80, 23.10,
          -61.30, 1.80, 2.02, 1.70, 1.83, 0.91, 1.02]
    mx = [0, 0, 3.90, 4.21, 5.62, 5.91, 3.11, 3.44, 4.52, 4.78,
          2.10, 2.31, 3.12, 3.40, -29.8, -25.4, 0.78, 22.6, 23.2,
          7.80, 8.42, -62.10, -60.30, 2.91, 3.12, 1.61, 1.80, 1.55, 1.74]
    ac = [0, 42.1, 45.3, 42.5, 8.02, 43.1, 45.0, 42.8]
    data = {
        "state": "RDY", "mod_avg": ma, "mod_ext": mx, "aclr": ac,
        "raw": {"mod_avg": ",".join("%.6g" % v for v in ma),
                "aclr": ",".join("%.6g" % v for v in ac)},
    }
    if cfg.get("psu_enable", True):
        # 源头已存 mA，demo 数据同步
        data["psu"] = {"channel": cfg.get("psu_channel", "P6V"),
                       "current": 482.0, "current_min": 470.0, "current_max": 495.0,
                       "idle_current": 31.0, "voltage": 3.800, "power": 1.832,
                       "samples": 3}
    if cfg.get("metrics", {}).get("sensitivity", True):
        data["sensitivity"] = {
            # RS EPRE -124.8 @10MHz -> Full Cell BW ≈ -97.0 dBm
            "result": round(-124.8 + full_cell_bw_offset_db("B100"), 2),
            "result_epre": -124.8,
            "threshold": float(cfg.get("sens_throughput", 95)),
            "criterion": "Throughput >= %s%%" % cfg.get("sens_throughput", 95),
            "level_label": "Full Cell BW Pow (dBm)",
            "table": [
                {"level": -117.8, "level_bw": round(-117.8 + full_cell_bw_offset_db("B100"), 2), "throughput": 100.0, "state": "RDY", "pass": True, "phase": "coarse", "raw": "0,100,0,0,100,..."},
                {"level": -122.8, "level_bw": round(-122.8 + full_cell_bw_offset_db("B100"), 2), "throughput": 97.5, "state": "RDY", "pass": True, "phase": "fine", "raw": "0,97,3,0,97.5,..."},
                {"level": -124.8, "level_bw": round(-124.8 + full_cell_bw_offset_db("B100"), 2), "throughput": 96.0, "state": "RDY", "pass": True, "phase": "fine", "raw": "0,96,4,0,96,..."},
                {"level": -125.8, "level_bw": round(-125.8 + full_cell_bw_offset_db("B100"), 2), "throughput": 86.0, "state": "RDY", "pass": False, "phase": "fine", "raw": "0,86,14,0,86,..."},
            ],
        }
    return data


def run_selftest():
    # 解析
    assert parse_values("1,2.5,-3.1E+1,NCAP,0.5") == [1.0, 2.5, -31.0, None, 0.5]
    assert parse_scalar("NCAP,3.8") == 3.8
    # 地址识别：IP/主机名 → Raw Socket；VISA 资源串 → VISA（GPIB/USB/TCPIP::INSTR）
    assert not is_visa_address("192.168.1.100")
    assert not is_visa_address("cmw500.local")
    assert not is_visa_address("")
    assert is_visa_address("GPIB0::20::INSTR")
    assert is_visa_address("gpib0,20")
    assert is_visa_address("USB0::2733::87::123456::INSTR")
    assert is_visa_address("TCPIP0::10.0.0.5::inst0::INSTR")
    assert is_visa_address("visa://pc1/GPIB0::20::INSTR")
    # 简写归一：GPIB0,20 / GPIB0:20 / GPIB::20 / GPIB0::20 都要补成标准资源串
    assert normalize_visa_address("GPIB0,20") == "GPIB0::20::INSTR"
    assert normalize_visa_address("gpib0:20") == "GPIB0::20::INSTR"
    assert normalize_visa_address("GPIB::20::INSTR") == "GPIB0::20::INSTR"
    assert normalize_visa_address("GPIB0::20") == "GPIB0::20::INSTR"
    assert normalize_visa_address("GPIB1::1::INSTR") == "GPIB1::1::INSTR"
    assert normalize_visa_address("visa://pc1/GPIB0::20::INSTR") \
        == "visa://pc1/GPIB0::20::INSTR"
    assert normalize_visa_address("192.168.1.100") == "192.168.1.100"
    # 中文输入法/粘贴污染：全角冒号、全角空格、零宽字符、GPIB-0 写法都要能救回来
    assert clean_address("　GPIB0：：20：：INSTR ") == "GPIB0::20::INSTR"
    assert clean_address("GPIB0\u200b::20") == "GPIB0::20"
    assert clean_address("１０．３８．２６．１１２") == "10.38.26.112"   # 全角数字/句点
    assert is_visa_address("GPIB0：：20：：INSTR")
    assert normalize_visa_address("GPIB0：：20：：INSTR") == "GPIB0::20::INSTR"
    assert normalize_visa_address("gpib-0::20") == "GPIB0::20::INSTR"
    assert normalize_visa_address("GPIB 0 20") == "GPIB0::20::INSTR"
    # 主机名不能被误判成 USB 资源（usb-server 之类）
    assert not is_visa_address("usb-server")
    assert not is_visa_address("gpib-lab-pc")
    # 地址框里连端口一起填：以地址框为准；主机名里的空格直接去掉
    assert split_host_port("10.38.26.112:5125", "5025") == ("10.38.26.112", "5125")
    assert split_host_port("10.38.26. 112", "5025") == ("10.38.26.112", "5025")
    assert split_host_port("GPIB0,20", "5025") == ("GPIB0,20", "5025")   # VISA 串不动
    assert split_host_port("cmw500.local", "5025") == ("cmw500.local", "5025")
    # 地址解析失败必须给可照做的中文提示，而不是裸 getaddrinfo failed
    assert "GPIB0::20::INSTR" in _bad_address_hint("bad-host")
    # 【接口】下拉（LAN/GPIB）与地址写法的一致性
    assert link_mode_from_address("10.38.26.112") == "LAN"
    assert link_mode_from_address("GPIB0,20") == "GPIB"
    assert link_mode_from_address("20") == "GPIB"       # 只写地址号也算 GPIB
    assert normalize_gpib_short("20") == "GPIB0::20::INSTR"
    assert normalize_gpib_short("GPIB0,20") == "GPIB0::20::INSTR"
    assert look_like_host("192.168.1.100") and look_like_host("cmw500.local")
    assert not look_like_host("GPIB0::20")
    assert "如 20" in link_tip("CMW500", "GPIB")          # GPIB：只填数字
    assert "192.168.1.100" in link_tip("CMW500", "LAN")   # LAN：填 IP
    assert "192.168.1.100" not in link_tip("CMW500", "GPIB")
    # GPIB 地址只填数字 + 板号单独选：解析/组装/范围校验
    assert parse_gpib_addr("20") == (None, "20")
    assert parse_gpib_addr("GPIB1::20::INSTR") == (1, "20")
    assert parse_gpib_addr("GPIB0,5") == (0, "5")
    assert parse_gpib_addr("10.38.26.112") is None
    assert build_gpib_resource(0, "20") == "GPIB0::20::INSTR"
    assert build_gpib_resource("GPIB1", "5") == "GPIB1::5::INSTR"
    assert gpib_board_of("GPIB1") == 1 and gpib_board_of("") == 0
    assert gpib_board_label(1) == "GPIB1"
    assert gpib_primary_ok("20") and gpib_primary_ok("0")
    assert not gpib_primary_ok("31") and not gpib_primary_ok("2a")
    assert gpib_primary_typing_ok("") and gpib_primary_typing_ok("20")
    assert not gpib_primary_typing_ok("192") and not gpib_primary_typing_ok("2a")
    # 配置里的地址拆除：完整资源串 → (主地址, 板号)；纯数字沿用界面板号
    assert split_gpib_cfg("GPIB1::20::INSTR", 0) == ("20", 1)
    assert split_gpib_cfg(" 20 ", 1) == ("20", 1)
    assert split_gpib_cfg("10.38.26.112", 0) == ("10.38.26.112", 0)
    # 报告/日志里的地址展示：LAN 带端口，VISA 串不带端口
    assert link_desc("192.168.1.100", "5025") == "192.168.1.100:5025"
    assert link_desc("GPIB0,20", "5025") == "GPIB0::20::INSTR"
    assert link_desc("20", "5025") == "GPIB0::20::INSTR"    # 只填地址号不能显示成 20:5025
    assert link_desc("", "5025") == "-"
    # 记住的 GPIB 地址：默认 20 / 5，旧配置写在 *_ip 里也能迁移
    assert CONFIG_DEFAULTS["cmw_gpib_addr"] == "20"
    assert CONFIG_DEFAULTS["psu_gpib_addr"] == "5"
    assert gpib_primary_only("GPIB0,5") == "5"
    assert gpib_primary_only(" 20 ") == "20"
    assert gpib_addr_mem({}, "cmw", "20") == "20"
    assert gpib_addr_mem({"cmw_gpib_addr": " 21 "}, "cmw") == "21"
    assert gpib_addr_mem({"cmw_ip": "GPIB1::20::INSTR"}, "cmw") == "20"
    assert gpib_addr_mem({"cmw_ip": "10.38.26.112"}, "cmw", "20") == "20"
    assert gpib_addr_mem({"cmw_gpib_addr": "abc"}, "cmw", "20") == "20"
    # 当前接口实际使用的地址（日志/校验用）：GPIB 取 gpib_addr，LAN 取 ip
    assert link_addr({"cmw_link": "GPIB", "cmw_gpib_addr": "20",
                      "cmw_ip": "10.38.26.112"}, "cmw") == "20"
    assert link_addr({"cmw_link": "LAN", "cmw_gpib_addr": "20",
                      "cmw_ip": "10.38.26.112"}, "cmw") == "10.38.26.112"
    assert link_addr({"cmw_ip": "20"}, "cmw") == "20"      # 旧配置只写了数字
    assert normalize_cfg({})["cmw_gpib_addr"] == "20"
    assert normalize_cfg({})["psu_gpib_addr"] == "5"
    # 手误纠正：GPIB 打成 GPIO/GBIP、板号 0 打成字母 O 都要救回来（真机 18:44 事故）
    assert clean_address("GPIO0::20::INSTR") == "GPIB0::20::INSTR"
    assert clean_address("GPIO0,20") == "GPIB0,20"
    assert clean_address("GBIP0::20") == "GPIB0::20"
    assert clean_address("GPIBO0::20::INSTR") == "GPIB0::20::INSTR"
    assert clean_address("GPIBO::20") == "GPIB::20"
    assert fix_gpib_typo("gpio0:20") == "GPIB0:20"
    # 但不能把主机名改坏（gpio-server 之类要原样保留）
    assert clean_address("gpio-server") == "gpio-server"
    assert clean_address("gpib-lab-pc") == "gpib-lab-pc"
    assert normalize_visa_address("GPIO0::20::INSTR") == "GPIB0::20::INSTR"
    # 传输层选择
    _t, _d = open_scpi("192.168.1.100", 5025)
    assert isinstance(_t, ScpiTransport) and _d == "192.168.1.100:5025", _d
    _t2, _d2 = open_scpi("GPIB0,20", 5025)
    assert isinstance(_t2, VisaTransport) and _d2 == "GPIB0::20::INSTR", _d2
    # 地址框混填 ip:端口 → 端口以地址框为准
    _t3, _d3 = open_scpi("10.38.26.112:5125", "5025")
    assert isinstance(_t3, ScpiTransport) and _t3.port == 5125, _d3
    assert _d3 == "10.38.26.112:5125", _d3
    # 未连接时必须报 ScpiError，而不是 AttributeError/None 崩溃
    try:
        VisaTransport("GPIB0,20").write("SYST?")
        assert False, "未连接的 VISA 传输应抛 ScpiError"
    except ScpiError:
        pass
    # INV/NAV 无效值解析（UE 未注册时 FETCH 返回 4,INV,INV,...）
    assert parse_values("4,INV,INV,NCAP") == [4.0, None, None, None]
    # Reliability 指示码（手册 p.1736）：首位单独解析用于精确诊断
    assert parse_reliability("4,INV,INV,INV")[0] == 4
    assert "Underdriven" in parse_reliability("4,INV,INV")[1]
    assert parse_reliability("0,0,10.4,-17.5")[0] == 0
    assert "OK" in parse_reliability("0,0,10.4")[1]
    assert parse_reliability("6,INV")[0] == 6
    assert parse_reliability("bogus,1")[0] is None
    # 诊断文案：Underdriven(4) 要给出上行信号/期望功率/PUSCH 等针对性排查
    diag4 = diagnose_reliability(4, {"enp": "23", "rsrp": "-80"})
    assert "ENPower" in diag4 and "PUSCH" in diag4 and "23" in diag4
    assert "CSPath" in diagnose_reliability(6)
    # 连接状态判定：ON/SIGN/OFF 不算注册；ATTached/ATT、CESTablished/CEST 都算
    assert not conn_ready("ON")
    assert not conn_ready("OFF")
    assert not conn_ready("SIGN")
    assert not conn_ready("CONNecting, signaling in progress")
    assert conn_ready("ATTached")
    assert conn_ready("ATT")          # 仪表固件实际返回的缩写
    assert conn_ready("CESTablished")
    assert conn_ready("CEST")
    # 测量前注册复查：已注册立即通过；未注册且等待超时 -> 抛 ScpiError 中止
    class _RegScpi:
        def __init__(self, state):
            self.state = state
        def query(self, cmd, timeout=None, expect=None):
            return self.state
    assert ensure_registered(_RegScpi("ATT")) == "ATT"
    try:
        ensure_registered(_RegScpi("ON"), timeout=0.15, interval=0.05)
        assert False, "未注册应抛 ScpiError 中止"
    except ScpiError:
        pass
    # 小区判定：ON,PEND 未就绪；ON,ADJ 就绪
    assert not cell_ready("ON,PEND")
    assert cell_ready("ON,ADJ")
    # 判定列已去掉：宽表/表头不再含任何"判定"列
    assert len(VERDICT_COLUMNS) == 0
    assert all("判定" not in h for h in wide_headers())
    # 信令初始化命令
    cfg = dict(CONFIG_DEFAULTS)
    # 自检用 0 稳定时间，避免 4s×N 次假仪表测量拖慢自检（真机仍用 4s 默认值）
    cfg.update({"band": "OB2", "eatt": 2.0, "tpc_settle": "0"})
    cmds, meta = build_signaling_init(cfg, band="OB2", bw="B100")
    joined = "\n".join(cmds)
    for token in ("ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF1C,TX1",
                  "CONF:LTE:SIGN:BAND OB2", "CONF:LTE:SIGN:CELL:BAND:DL B100",
                  "CONF:LTE:SIGN:UL:PMAX 23.0", "CONF:LTE:SIGN:CONN:UET RMC",
                  "CONF:LTE:SIGN:CONN:STYP RMC", "CONF:LTE:SIGN:RFS:ENPMode ULPC",
                  "ROUT:LTE:MEAS:SCEN:CSPath 'LTE Sig1'"):
        assert token in joined, token
    # 外部衰减成对补偿（手册 p.1729：OUTP 与 INP 成对，FDD 双工共用衰减器）
    assert "CONF:LTE:SIGN:RFS:EATT:OUTP 2.0" in joined, joined
    assert "CONF:LTE:SIGN:RFS:EATT:INP 2.0" in joined, joined
    # FDC 频率响应校准：RCL + DELete + CREATE + (N-1)×ADD + ACTivate TX + ACTivate RX
    # 逐点内容由 cfg 的 freq_loss_segments 决定，这里按当前默认表反推期望值，
    # 避免改推荐表后断言失效
    _segs = [s.strip() for s in str(cfg["freq_loss_segments"]).split(",") if ":" in s]
    assert "CONF:BASE:FDC:RCL" in joined, "FDC RCL"
    _f0, _l0 = _segs[0].split(":")
    assert ("CONF:BASE:FDC:CTABle:CREATE 'losstable', %.0f, %s"
            % (float(_f0) * 1e6, _fmt_db(float(_l0)))) in joined, "FDC CREATE"
    _fN, _lN = _segs[-1].split(":")
    assert ("CONF:BASE:FDC:CTABle:ADD 'losstable', %.0f, %s"
            % (float(_fN) * 1e6, _fmt_db(float(_lN)))) in joined, "FDC ADD 末点"
    assert joined.count("CONF:BASE:FDC:CTABle:ADD") == len(_segs) - 1, \
        "FDC ADD 条数应为断点数-1（%d）" % (len(_segs) - 1)
    assert "CONFigure:FDCorrection:ACTivate RF1C, 'losstable', TX" in joined, "FDC ACT TX"
    assert "CONFigure:FDCorrection:ACTivate RF1C, 'losstable', RX" in joined, "FDC ACT RX"
    # 推荐损耗表：粗粒度锚点（几百 MHz/1.x/2.x/3.5G/5G 几个台阶），覆盖全部支持频段
    # （含 B46/B47 的 5.9GHz、B87/B88 的 410MHz），频率严格递增、损耗单调不降、
    # 且只保留 1 位小数（经验值，不伪装成实测）
    _pts = []
    for _tok in str(CONFIG_DEFAULTS["freq_loss_segments"]).split(","):
        if ":" not in _tok:
            continue
        _fq, _ls = _tok.split(":", 1)
        _pts.append((float(_fq), float(_ls)))
    _rng = supported_freq_ranges()
    assert 5 <= len(_pts) <= 12, "粗粒度损耗表断点数应为 5~12: %d" % len(_pts)
    assert _rng, "bands.json 未读到任何频段"
    assert _pts[0][0] <= _rng[0][0] and _pts[-1][0] >= _rng[-1][1], \
        "损耗表未覆盖支持频段 %s~%s" % (_rng[0][0], _rng[-1][1])
    for _a, _b in zip(_pts, _pts[1:]):
        assert _b[0] > _a[0], "损耗表频率未严格递增: %s → %s" % (_a[0], _b[0])
        assert _b[1] >= _a[1], "损耗应随频率单调不降: %s → %s" % (_a, _b)
    for _fq, _ls in _pts:
        assert abs(_ls * 10 - round(_ls * 10)) < 1e-9, "损耗应为 1 位小数: %s:%s" % (_fq, _ls)
    assert _pts[0][1] <= 0.5 and _pts[-1][1] <= 2.0, "损耗量级异常: %s" % (_pts,)
    _lcfg = dict(CONFIG_DEFAULTS, freq_loss_enable=True)
    for _lo, _hi in _rng:
        _mid = (_lo + _hi) / 2.0
        _v = lookup_loss_mhz(_lcfg, _mid)
        assert _v is not None and 0.2 <= _v <= 2.0, \
            "%.1f MHz 损耗异常: %s" % (_mid, _v)
    # 损耗补偿只走 FDC：一次信道切换不应再出现任何 EATT 写入（否则 2× 补偿）
    class _NullScpi:
        def write(self, *_a, **_k):
            pass

        def query(self, *_a, **_k):
            return "RDY"

    _cmds = []
    _apply_cell_params(_NullScpi(), _lcfg, "OB1", "B100", 300, _cmds.append)
    assert not [c for c in _cmds if "EATT" in c], \
        "FDC 生效时不应再下发 EATT: %s" % [c for c in _cmds if "EATT" in c]
    assert build_fdc_commands(_lcfg), "FDC 表应能建成（%d 点）" % len(_pts)
    # RBP 固定 LOW（ASRrun 参考流程），避免切带宽/STYP 后位置残留
    assert "CONF:LTE:SIGN:CONN:RMC:RBP:DL LOW" in joined, "RBP DL"
    assert "CONF:LTE:SIGN:CONN:RMC:RBP:UL LOW" in joined, "RBP UL"
    # 初始化 UL 一律 TX 口径满 RB：B5 10MHz 的 ul_cfg 是 25@25（RX 灵敏度口径），
    # 初始化不能用它，否则 N25+P25 与后续 TX 满 RB 不一致（真机 17:31 log）
    _c5, _ = build_signaling_init(dict(cfg), band="OB5", bw="B100")
    _c5j = "\n".join(_c5)
    assert "CONF:LTE:SIGN:CONN:RMC:UL N50,QPSK,KEEP" in _c5j, _c5j
    assert "CONF:LTE:SIGN:CONN:RMC:RBP:UL LOW" in _c5j, _c5j
    assert "RMC:RBP:UL P25" not in _c5j, _c5j
    # 首组合带宽决定初始化满 RB：1.4MHz→N6（不能沿用 cfg 默认 N50）
    _c14, _ = build_signaling_init(dict(cfg), band="OB5", bw="B014")
    assert "CONF:LTE:SIGN:CONN:RMC:DL N6,QPSK,KEEP" in "\n".join(_c14), "RB B014"
    assert "CONF:LTE:SIGN:CONN:RMC:UL N6,QPSK,KEEP" in "\n".join(_c14), "RB B014 UL"
    _c30, _ = build_signaling_init(dict(cfg), band="OB5", bw="B030")
    assert "CONF:LTE:SIGN:CONN:RMC:DL N15,QPSK,KEEP" in "\n".join(_c30), "RB B030"
    # ---- 接收路径模式（PRX / DRX / PRX+DRX）----
    assert norm_rx_path(None) == "prx" and norm_rx_path("bogus") == "prx"
    assert rx_path_label("drx") == RX_PATH_LABELS["drx"]
    # 端口严格按用户路由表，由模式派生；界面已无 RF口/RX 选择，cfg 里旧值应被忽略
    assert rx_path_from_ui(RX_PATH_UI["drx"]) == "drx"
    assert rx_path_ports("prx") == ("RF1C", "RX1")
    assert rx_path_ports("drx") == ("RF2C", "RX1")
    assert rx_path_ports("prx_drx") == ("RF1C", "RX1")
    # PRX: SCEL RF1C,RX1,RF1C,TX1
    _prx = "\n".join(build_signaling_init(dict(cfg, rx_path="prx"), band="OB2", bw="B100")[0])
    assert "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF1C,TX1" in _prx, "PRX 路由"
    assert "CONFigure:FDCorrection:ACTivate RF1C, 'losstable', TX" in _prx
    assert "CONFigure:FDCorrection:ACTivate RF1C, 'losstable', RX" in _prx
    # DRX: SCEL RF1C,RX1,RF2C,TX1（上行仍 RF1COM）
    _drx_cfg = dict(cfg, rx_path="drx", rf="RF9C")  # 旧 rf 值应被忽略
    _drx = "\n".join(build_signaling_init(_drx_cfg, band="OB2", bw="B100")[0])
    assert "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF2C,TX1" in _drx, "DRX 路由"
    assert "ROUT:LTE:SIGN:SCEN:MIMO22" not in _drx, "DRX 不应是 MIMO"
    assert "CONFigure:FDCorrection:ACTivate RF2C, 'losstable', TX" in _drx, "DRX TX 校准口"
    assert "CONFigure:FDCorrection:ACTivate RF1C, 'losstable', RX" in _drx, "DRX RX 校准口"
    # PRX+DRX: MIMO22 RF1C,RX1,RF1C,TX1,RF2C,TX3（第二路 RFTX3）
    _mimo_cfg = dict(cfg, rx_path="prx_drx", rf="RF9C")
    _mimo = "\n".join(build_signaling_init(_mimo_cfg, band="OB2", bw="B100")[0])
    assert "ROUT:LTE:SIGN:SCEN:MIMO22 RF1C,RX1,RF1C,TX1,RF2C,TX3" in _mimo, "MIMO 路由(RFTX3)"
    for _tok in ("CONF:LTE:SIGN:RFS:EATT:OUTP 2.0",
                 "CONF:LTE:SIGN:CONN:RMC:DL1 N50,QPSK,KEEP",
                 "CONF:LTE:SIGN:CONN:RMC:DL2 N50,QPSK,KEEP",
                 "CONF:LTE:SIGN:CONN:RMC:RBP:DL1 LOW",
                 "CONF:LTE:SIGN:CONN:RMC:RBP:DL2 LOW",
                 "CONFigure:FDCorrection:ACTivate RF1C, 'losstable', TX",
                 "CONFigure:FDCorrection:ACTivate RF2C, 'losstable', TX",
                 "CONFigure:FDCorrection:ACTivate RF1C, 'losstable', RX"):
        assert _tok in _mimo, "MIMO 缺: " + _tok
    assert "EATT:OUTP1" not in _mimo and "EATT:OUTP2" not in _mimo, "真机拒绝 EATT 后缀"
    # 传输模式：MIMO22 灵敏度按 REFSENS 口径用 TM1（3GPP 36.521-1 第7章），
    # 单路 PRX/DRX 保持仪表默认、不下发。
    assert "CONF:LTE:SIGN:CONN:TRANsmission TM1" in _mimo, "MIMO 必须用 TM1"
    assert "TRANsmission" not in _prx and "TRANsmission" not in _drx, "单路不下发 TM 命令"
    assert "CONF:LTE:SIGN:CONN:TRANsmission TM1" in "\n".join(
        build_transmission_mode_commands(_mimo_cfg)), "TM1 命令构造"
    assert build_transmission_mode_commands(dict(cfg, rx_path="prx")) == [], "PRX 无 TM 命令"
    # ---- 结构化 RF 口配置（rx_path_ports）----
    assert rx_path_display("drx", None) == RX_PATH_UI["drx"], "默认显示串不变"
    assert rx_path_display("prx_drx", None) == RX_PATH_UI["prx_drx"], "默认 MIMO 显示串"
    _pcfg = dict(cfg, rx_path="drx")
    # 本用例测的是手写端口表：默认已有 RF1+RF2 预设，必须先清空预设才不会被覆盖
    _pcfg["rf_port_combo"] = ""
    _pcfg["rx_path_ports"] = {m: {"scenario": p["scenario"], "rx": list(p["rx"]),
                                  "tx": [list(t) for t in p["tx"]]}
                              for m, p in cfg["rx_path_ports"].items()}
    _pcfg["rx_path_ports"]["drx"]["tx"] = [["RF3C", "TX2"]]
    assert rx_path_display("drx", _pcfg) == "DRX 分集", "模式串只显示模式（端口在【RF口】）"
    assert rx_path_from_ui(rx_path_display("drx", _pcfg)) == "drx", "动态显示串可反查模式"
    assert build_rx_route_commands(_pcfg) == [
        "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF3C,TX2"], "改端口后路由命令"
    assert rx_path_ports("drx", _pcfg) == ("RF3C", "RX1"), "改端口后派生 rf/rx"
    assert "ACTivate RF3C, 'losstable', TX" in "\n".join(
        build_fdc_commands(dict(_pcfg, freq_loss_segments="450:0.3, 800:0.5"))), "改端口后 FDC"
    _bad = dict(_pcfg)
    _bad["rx_path_ports"] = dict(_pcfg["rx_path_ports"])
    _bad["rx_path_ports"]["drx"] = {"rx": ["ZZ9C", "RX1"], "tx": [["RF2C", "TX1"]]}
    assert normalize_rx_path_ports(_bad["rx_path_ports"])["drx"]["rx"] == (
        "RF1C", "RX1"), "非法连接器回退默认"

    # ---- RF 口组合：六套预设必须逐条还原路由表/真机日志里的命令 ----
    # 旧台面 RF1COM/RF2COM（17:36~17:44 三份日志）与 RF3COM/RF4COM（19:10~19:14）
    # 各三条路由，全部由「主集/分集」两行展开，换口不再手改 6 处
    _p1 = normalize_rx_path_ports(rf_ports_from_combo("RF1+RF2"))
    assert [rx_route_from_ports(m, _p1) for m in RX_PATH_MODES] == [
        "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF1C,TX1",
        "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF2C,TX1",
        "ROUT:LTE:SIGN:SCEN:MIMO22 RF1C,RX1,RF1C,TX1,RF2C,TX3"], "RF1+RF2 三模式路由"
    _p3 = normalize_rx_path_ports(rf_ports_from_combo("RF3+RF4"))
    assert [rx_route_from_ports(m, _p3) for m in RX_PATH_MODES] == [
        "ROUT:LTE:SIGN:SCEN:SCEL RF3C,RX2,RF3C,TX2",
        "ROUT:LTE:SIGN:SCEN:SCEL RF3C,RX2,RF4C,TX2",
        "ROUT:LTE:SIGN:SCEN:MIMO22 RF3C,RX2,RF3C,TX2,RF4C,TX4"], "RF3+RF4 三模式路由"
    # RF1+RF3（新台面）：DRX 走 RF3C/RFTX2，双流第二流也是 RF3C/RFTX2
    _p13 = normalize_rx_path_ports(rf_ports_from_combo("RF1+RF3"))
    assert [rx_route_from_ports(m, _p13) for m in RX_PATH_MODES] == [
        "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF1C,TX1",
        "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF3C,TX2",
        "ROUT:LTE:SIGN:SCEN:MIMO22 RF1C,RX1,RF1C,TX1,RF3C,TX2"], "RF1+RF3 三模式路由"
    # RF3+RF2（新台面）：DRX 走 RF2C/RFTX1，双流第二流也是 RF2C/RFTX1，
    # 上行固定 RF3C/RFRX2（与 RF3+RF4 的 RX2 同，但分集是 RF2C 且 DRX 用 TX1）
    _p32 = normalize_rx_path_ports(rf_ports_from_combo("RF3+RF2"))
    assert [rx_route_from_ports(m, _p32) for m in RX_PATH_MODES] == [
        "ROUT:LTE:SIGN:SCEN:SCEL RF3C,RX2,RF3C,TX2",
        "ROUT:LTE:SIGN:SCEN:SCEL RF3C,RX2,RF2C,TX1",
        "ROUT:LTE:SIGN:SCEN:MIMO22 RF3C,RX2,RF3C,TX2,RF2C,TX1"], "RF3+RF2 三模式路由"
    # RF3+RF1（新台面）：DRX 走 RF1C/RFTX1，双流第二流也是 RF1C/RFTX1，
    # 上行固定 RF3C/RFRX2（与 RF3+RF2 同上游，但分集连接器是 RF1C）
    _p31 = normalize_rx_path_ports(rf_ports_from_combo("RF3+RF1"))
    assert [rx_route_from_ports(m, _p31) for m in RX_PATH_MODES] == [
        "ROUT:LTE:SIGN:SCEN:SCEL RF3C,RX2,RF3C,TX2",
        "ROUT:LTE:SIGN:SCEN:SCEL RF3C,RX2,RF1C,TX1",
        "ROUT:LTE:SIGN:SCEN:MIMO22 RF3C,RX2,RF3C,TX2,RF1C,TX1"], "RF3+RF1 三模式路由"
    # RF1+RF4（新台面）：DRX 走 RF4C/RFTX2，双流第二流也是 RF4C/RFTX2，
    # 上行固定 RF1C/RFRX1（与 RF1+RF3 同上游，但分集连接器是 RF4C）
    _p14 = normalize_rx_path_ports(rf_ports_from_combo("RF1+RF4"))
    assert [rx_route_from_ports(m, _p14) for m in RX_PATH_MODES] == [
        "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF1C,TX1",
        "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF4C,TX2",
        "ROUT:LTE:SIGN:SCEN:MIMO22 RF1C,RX1,RF1C,TX1,RF4C,TX2"], "RF1+RF4 三模式路由"
    # 下拉顺序：RF1 主集 2/3/4，再 RF3 主集 1/2/4（dict 插入顺序即下拉顺序）
    assert list(RF_PORT_COMBOS) == ["RF1+RF2", "RF1+RF3", "RF1+RF4",
                                     "RF3+RF1", "RF3+RF2", "RF3+RF4"], "RF口下拉顺序"
    # 组合反查：六套预设都能反查回名字，手改的单口识别为自定义
    assert combo_of_ports(_p1) == "RF1+RF2" and combo_of_ports(_p3) == "RF3+RF4"
    assert combo_of_ports(_p13) == "RF1+RF3", "RF1+RF3 反查"
    assert combo_of_ports(_p32) == "RF3+RF2", "RF3+RF2 反查"
    assert combo_of_ports(_p31) == "RF3+RF1", "RF3+RF1 反查"
    assert combo_of_ports(_p14) == "RF1+RF4", "RF1+RF4 反查"
    assert combo_of_ports(_pcfg["rx_path_ports"]) is None, "手改端口应为自定义"
    # 组合优先级高于 rx_path_ports（config 里同时存在时以组合为准）
    assert rx_route_from_ports("prx", rx_ports_cfg(
        {"rf_port_combo": "RF3+RF4", "rx_path_ports": _p1})) == \
        "ROUT:LTE:SIGN:SCEN:SCEL RF3C,RX2,RF3C,TX2", "组合覆盖手写端口"
    # FDC 校准口随组合走：RF3C 收 / RF3C+RF4C 发
    _fdc3 = "\n".join(build_fdc_commands(
        {"rx_path": "prx_drx", "rf_port_combo": "RF3+RF4", "freq_loss_enable": True,
         "freq_loss_segments": "450:0.3, 800:0.5"}))
    assert "ACTivate RF3C, 'losstable', TX" in _fdc3
    assert "ACTivate RF4C, 'losstable', TX" in _fdc3
    assert "ACTivate RF3C, 'losstable', RX" in _fdc3 and "RF1C" not in _fdc3
    # 映射表：三行 + 表头，且每行的下行/上行都带 COM/转换器
    _tbl = rf_path_table_text({"rf_port_combo": "RF3+RF4"})
    assert _tbl.splitlines()[0].startswith("MODE") and len(_tbl.splitlines()) == 4
    assert "RF3COM/RFTX2" in _tbl and "RF4COM/RFTX4" in _tbl
    assert "RF3COM/RFRX2" in _tbl
    assert "RF3+RF4" in rf_path_tip({"rf_port_combo": "RF3+RF4"}), "提示带组合名"
    # RF1+RF3 的表格 / 悬停提示 / 归一化 / FDC 校准口
    _tbl13 = rf_path_table_text({"rf_port_combo": "RF1+RF3"})
    assert "RF3COM/RFTX2" in _tbl13 and "RF1COM/RFRX1" in _tbl13
    assert "RF2COM" not in _tbl13, "RF1+RF3 不应出现 RF2COM"
    assert "RF1+RF3" in rf_path_tip({"rf_port_combo": "RF1+RF3"}), "提示带组合名"
    assert normalize_cfg({"rf_port_combo": "RF1+RF3"})["rx_path_ports"] == _p13
    _fdc13 = "\n".join(build_fdc_commands(
        {"rx_path": "prx_drx", "rf_port_combo": "RF1+RF3", "freq_loss_enable": True,
         "freq_loss_segments": "450:0.3, 800:0.5"}))
    assert "ACTivate RF1C, 'losstable', TX" in _fdc13
    assert "ACTivate RF3C, 'losstable', TX" in _fdc13
    assert "ACTivate RF1C, 'losstable', RX" in _fdc13 and "RF2C" not in _fdc13
    # RF3+RF2 的表格 / 悬停提示 / 归一化 / FDC 校准口
    _tbl32 = rf_path_table_text({"rf_port_combo": "RF3+RF2"})
    assert "RF3COM/RFTX2" in _tbl32 and "RF2COM/RFTX1" in _tbl32
    assert "RF3COM/RFRX2" in _tbl32 and "RF4COM" not in _tbl32
    assert "RF3+RF2" in rf_path_tip({"rf_port_combo": "RF3+RF2"}), "提示带组合名"
    assert normalize_cfg({"rf_port_combo": "RF3+RF2"})["rx_path_ports"] == _p32
    _fdc32 = "\n".join(build_fdc_commands(
        {"rx_path": "prx_drx", "rf_port_combo": "RF3+RF2", "freq_loss_enable": True,
         "freq_loss_segments": "450:0.3, 800:0.5"}))
    assert "ACTivate RF3C, 'losstable', TX" in _fdc32
    assert "ACTivate RF2C, 'losstable', TX" in _fdc32
    assert "ACTivate RF3C, 'losstable', RX" in _fdc32 and "RF1C" not in _fdc32
    # 界面保存回归：RF3+RF2 写回后下发也必须是本组合（不退回默认 RF1+RF2）
    _ui32 = apply_ui_rf_to_cfg(dict(CONFIG_DEFAULTS), "RF3+RF2", _p32)
    assert _ui32["rf_port_combo"] == "RF3+RF2", "界面组合必须写回 cfg"
    assert rx_route_from_ports("drx", rx_ports_cfg(normalize_cfg(_ui32))) == \
        "ROUT:LTE:SIGN:SCEN:SCEL RF3C,RX2,RF2C,TX1", "保存后 DRX 应为 RF3+RF2 路由"
    # RF3+RF1 的表格 / 悬停提示 / 归一化 / FDC 校准口 / 界面写回
    _tbl31 = rf_path_table_text({"rf_port_combo": "RF3+RF1"})
    assert "RF3COM/RFTX2" in _tbl31 and "RF1COM/RFTX1" in _tbl31
    assert "RF3COM/RFRX2" in _tbl31 and "RF4COM" not in _tbl31
    assert "RF3+RF1" in rf_path_tip({"rf_port_combo": "RF3+RF1"}), "提示带组合名"
    assert normalize_cfg({"rf_port_combo": "RF3+RF1"})["rx_path_ports"] == _p31
    _fdc31 = "\n".join(build_fdc_commands(
        {"rx_path": "prx_drx", "rf_port_combo": "RF3+RF1", "freq_loss_enable": True,
         "freq_loss_segments": "450:0.3, 800:0.5"}))
    assert "ACTivate RF3C, 'losstable', TX" in _fdc31
    assert "ACTivate RF1C, 'losstable', TX" in _fdc31
    assert "ACTivate RF3C, 'losstable', RX" in _fdc31 and "RF4C" not in _fdc31
    _ui31 = apply_ui_rf_to_cfg(dict(CONFIG_DEFAULTS), "RF3+RF1", _p31)
    assert _ui31["rf_port_combo"] == "RF3+RF1", "界面组合必须写回 cfg"
    assert rx_route_from_ports("drx", rx_ports_cfg(normalize_cfg(_ui31))) == \
        "ROUT:LTE:SIGN:SCEN:SCEL RF3C,RX2,RF1C,TX1", "保存后 DRX 应为 RF3+RF1 路由"
    # RF1+RF4 的表格 / 悬停提示 / 归一化 / FDC 校准口 / 界面写回
    _tbl14 = rf_path_table_text({"rf_port_combo": "RF1+RF4"})
    assert "RF1COM/RFTX1" in _tbl14 and "RF4COM/RFTX2" in _tbl14
    assert "RF1COM/RFRX1" in _tbl14 and "RF3COM" not in _tbl14
    assert "RF1+RF4" in rf_path_tip({"rf_port_combo": "RF1+RF4"}), "提示带组合名"
    assert normalize_cfg({"rf_port_combo": "RF1+RF4"})["rx_path_ports"] == _p14
    _fdc14 = "\n".join(build_fdc_commands(
        {"rx_path": "prx_drx", "rf_port_combo": "RF1+RF4", "freq_loss_enable": True,
         "freq_loss_segments": "450:0.3, 800:0.5"}))
    assert "ACTivate RF1C, 'losstable', TX" in _fdc14
    assert "ACTivate RF4C, 'losstable', TX" in _fdc14
    assert "ACTivate RF1C, 'losstable', RX" in _fdc14 and "RF3C" not in _fdc14
    _ui14 = apply_ui_rf_to_cfg(dict(CONFIG_DEFAULTS), "RF1+RF4", _p14)
    assert _ui14["rf_port_combo"] == "RF1+RF4", "界面组合必须写回 cfg"
    assert rx_route_from_ports("drx", rx_ports_cfg(normalize_cfg(_ui14))) == \
        "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF4C,TX2", "保存后 DRX 应为 RF1+RF4 路由"
    # 归一化：非法组合名 → 退回 rx_path_ports（不报错、不改端口）
    assert normalize_cfg({"rf_port_combo": "RF9+RF10"})["rf_port_combo"] == ""
    assert normalize_cfg({"rf_port_combo": "RF1+RF2"})["rx_path_ports"] == _p1
    # 界面保存回归：_read_cfg 从 CONFIG_DEFAULTS(默认 RF1+RF2) 起步，界面选
    # RF1+RF3 后必须把组合名一起写回，否则 save_settings 写盘后组合退回默认，
    # 实际下发 RF1+RF2 路由（界面显示与实际路由不一致）。
    _ui_cfg = apply_ui_rf_to_cfg(dict(CONFIG_DEFAULTS), "RF1+RF3", _p13)
    assert _ui_cfg["rf_port_combo"] == "RF1+RF3", "界面组合必须写回 cfg"
    assert rx_route_from_ports("drx", rx_ports_cfg(normalize_cfg(_ui_cfg))) == \
        "ROUT:LTE:SIGN:SCEN:SCEL RF1C,RX1,RF3C,TX2", "保存后下发应为 RF1+RF3 路由"
    assert rx_route_from_ports("prx_drx", rx_ports_cfg(normalize_cfg(_ui_cfg))) == \
        "ROUT:LTE:SIGN:SCEN:MIMO22 RF1C,RX1,RF1C,TX1,RF3C,TX2", "双流路由"
    # 自定义（组合名空）：按手写端口表，不被默认组合覆盖
    _ui_custom = apply_ui_rf_to_cfg(dict(CONFIG_DEFAULTS), "", _pcfg["rx_path_ports"])
    assert _ui_custom["rf_port_combo"] == ""
    assert rx_ports_cfg(normalize_cfg(_ui_custom)) == \
        normalize_rx_path_ports(_pcfg["rx_path_ports"]), "自定义端口不被默认组合覆盖"

    # UDCH 双流 DL（灵敏度的 UDCH 分支）
    _ud = build_udch_commands("OB2", "B100", _mimo_cfg)
    assert _ud["dl"] == "CONF:LTE:SIGN:CONN:UDCH:DL1 50,0,QPSK,KEEP"
    assert "CONF:LTE:SIGN:CONN:UDCH:DL2 50,0,QPSK,KEEP" in _ud["dl_extra"]
    assert build_udch_commands("OB2", "B100")["dl"] == \
           "CONF:LTE:SIGN:CONN:UDCH:DL 50,0,QPSK,KEEP", "单路 UDCH 兼容"
    # RMC 恢复（灵敏度测完切回）同样按模式出双流命令
    _rst = "\n".join(restore_rmc_commands(_mimo_cfg, bw="B100"))
    assert "CONF:LTE:SIGN:CONN:RMC:DL1 N50,QPSK,KEEP" in _rst
    assert "CONF:LTE:SIGN:CONN:RMC:DL2 N50,QPSK,KEEP" in _rst
    # ---- TDD 支持 ----
    assert band_duplex("OB2") == "FDD" and band_duplex("OB5") == "FDD"
    assert band_duplex("OB34") == "TDD" and band_duplex("OB38") == "TDD"
    assert band_duplex("OB41") == "TDD" and is_tdd_band("OB39")
    assert not tdd_cell_commands(cfg, "OB2"), "FDD 不应写 TDD 帧结构"
    _tdd_cmds = tdd_cell_commands(dict(cfg, tdd_uldl="2", tdd_ssub="1"), "OB38")
    assert _tdd_cmds == ["CONF:LTE:SIGN:DMODe TDD",
                         "CONF:LTE:SIGN:CELL:ULDL 2",
                         "CONF:LTE:SIGN:CELL:SSUBframe 1"], _tdd_cmds
    assert fdd_cell_commands() == ["CONF:LTE:SIGN:DMODe FDD"]
    # 边界钳制：ULDL 0~6、SSUB 0~9
    assert tdd_cell_commands(dict(cfg, tdd_uldl="99", tdd_ssub="-5"), "OB38") == [
        "CONF:LTE:SIGN:DMODe TDD", "CONF:LTE:SIGN:CELL:ULDL 6",
        "CONF:LTE:SIGN:CELL:SSUBframe 0"]
    # FDD 首建显式 DMODe FDD；TDD 首建 DMODe TDD + 帧结构，且 BAND 在其后
    _cfdd, _ = build_signaling_init(dict(cfg), band="OB2", bw="B100")
    assert "CONF:LTE:SIGN:DMODe FDD" in _cfdd
    assert _cfdd.index("CONF:LTE:SIGN:DMODe FDD") < \
        _cfdd.index("CONF:LTE:SIGN:BAND OB2")
    _ctdd, _ = build_signaling_init(dict(cfg), band="OB38", bw="B100")
    assert "CONF:LTE:SIGN:DMODe TDD" in _ctdd
    assert "CONF:LTE:SIGN:CELL:ULDL 1" in _ctdd
    assert "CONF:LTE:SIGN:CELL:SSUBframe 7" in _ctdd
    assert _ctdd.index("CONF:LTE:SIGN:DMODe TDD") < \
        _ctdd.index("CONF:LTE:SIGN:BAND OB38")
    # retune_cell 重建：duplex 命令必须在 CELL OFF 之后、BAND 之前
    class _TddScpi:
        def __init__(self):
            self.writes = []
        def write(self, cmd):
            self.writes.append(cmd)
        def query(self, cmd, timeout=None, expect=None):
            if "CELL:STAT:ALL" in cmd: return "ON,ADJ"
            if "PSW:STAT" in cmd: return "ATT"
            return ""
    _td = _TddScpi()
    retune_cell(_td, dict(cfg), "OB38", "B100", 37800)
    w = _td.writes
    assert w.index("SOUR:LTE:SIGN:CELL:STAT OFF") < \
        w.index("CONF:LTE:SIGN:DMODe TDD") < \
        w.index("CONF:LTE:SIGN:BAND OB38"), w[:12]
    # 重建小区必须复位 STYP=RMC（上一组灵敏度可能遗留 UDCH/User Def，
    # 否则随后写的 RMC:DL/UL 不生效，界面 Sched 停在 User def、RB 残留）
    assert w.index("CONF:LTE:SIGN:CONN:STYP RMC") > \
        w.index("SOUR:LTE:SIGN:CELL:STAT OFF"), "STYP RMC 必须在小区关断后"
    assert w.index("CONF:LTE:SIGN:CONN:STYP RMC") < \
        w.index("CONF:LTE:SIGN:CONN:RMC:UL N50,QPSK,KEEP"), \
        "STYP RMC 必须先于 RMC:UL 下发，否则 RB 配置不生效"
    # 授权探测：mock -220 → 判不支持；无错误 → 支持且恢复 FDD
    class _CapScpi:
        def __init__(self, err, cell="OFF"):
            self.err = err; self.cell = cell; self.writes = []; self.q = 0
        def write(self, cmd):
            self.writes.append(cmd)
            if "CELL:STAT ON" in cmd: self.cell = "ON"
            if "CELL:STAT OFF" in cmd: self.cell = "OFF"
        def query(self, cmd, timeout=None, expect=None):
            if "DMODe?" in cmd: return "FDD"
            if "CELL:STAT?" in cmd: return self.cell
            if "SYST:ERR?" in cmd:
                self.q += 1
                return self.err if self.q == 1 else '0,"No error"'
            return ""
    _no = _CapScpi('-220,"Parameter error;access permission"')
    ok, detail = detect_tdd_capability(_no)
    assert not ok and "-220" in detail, (ok, detail)
    assert "CONF:LTE:SIGN:DMODe FDD" in _no.writes
    _yes = _CapScpi('0,"No error"')
    ok, detail = detect_tdd_capability(_yes)
    assert ok and "可设置" in detail, (ok, detail)
    assert "CONF:LTE:SIGN:DMODe FDD" in _yes.writes  # 恢复原 duplex
    # CELL ON 时探测必须先关小区、结束恢复 ON
    _on = _CapScpi('0,"No error"', cell="ON")
    assert detect_tdd_capability(_on)[0] is True
    assert "SOUR:LTE:SIGN:CELL:STAT OFF" in _on.writes
    assert "SOUR:LTE:SIGN:CELL:STAT ON" in _on.writes
    # 显式 MEV 配置：只开 TXM + 按需 ACLR，关 SEMask/IEMissions
    _mev = build_mev_config_commands(dict(cfg, metrics={"maxpower": True, "aclr": True}))
    assert "CONF:LTE:MEAS:MEV:REP SING" in _mev
    assert "CONF:LTE:MEAS:MEV:RES:TXM ON" in _mev
    assert "CONF:LTE:MEAS:MEV:RES:ACLR ON" in _mev
    assert "CONF:LTE:MEAS:MEV:RES:SEMask OFF" in _mev
    # MSUBframes 偏移按双工区分（参考工具 1756.log）：FDD=0，TDD=2
    assert "CONF:LTE:MEAS:MEV:MSUBframes 0,10,0" in _mev
    _mev_tdd = build_mev_config_commands(
        dict(cfg, metrics={"maxpower": True, "aclr": True}), "OB38")
    assert "CONF:LTE:MEAS:MEV:MSUBframes 0,10,2" in _mev_tdd
    assert "CONF:LTE:MEAS:MEV:MSUBframes 0,10,0" not in _mev_tdd
    assert meta["cell_on"].startswith("SOUR:LTE:SIGN:CELL:STAT ON")
    assert meta["conn_cmd"].startswith("CALL:LTE:SIGN:PSW:ACT CONN")
    # 满功率命令（PMAX 只是上限，必须 TPC MAXPower 才推到满功率）
    mp = build_force_maxpower_cmd(dict(cfg, tpc_settle="2.5"))
    assert mp["set_max"] == "CONF:LTE:SIGN:UL:TPC:SET MAXPower", mp["set_max"]
    assert mp["settle"] == 2.5, mp["settle"]
    # 稳定时间默认 2.5s（真机实测 2.5s 已稳定，比 4s 每组合省 3s）；配置缺失时
    # 同样回退 2.5s，保持与 CONFIG_DEFAULTS 一致，避免两处口径不同
    assert CONFIG_DEFAULTS["tpc_settle"] == "2.5"
    assert build_force_maxpower_cmd({})["settle"] == 2.5
    # 已删除的死配置：按 TotalBlocks 百分比判统计是否足够的旧门限
    assert "sens_min_total" not in CONFIG_DEFAULTS
    assert "sens_min_total_low" not in CONFIG_DEFAULTS
    # instrument 是可扩展仪表型号下拉（后续支持其他仪器），必须保留；
    # 非法型号回落默认，已删的 sens_min_total 仍不复活
    assert CONFIG_DEFAULTS["instrument"] == "CMW500"
    assert list(INSTRUMENT_MODELS) == ["CMW500"]
    assert link_modes_for("cmw", "CMW500") == ("LAN", "GPIB")
    assert link_modes_for("cmw", "未知型号") == ("LAN", "GPIB")  # 未知保守回落
    _nc = normalize_cfg({"instrument": "CMW500", "sens_min_total": "50",
                         "sens_min_total_low": "20"})
    assert _nc["instrument"] == "CMW500", _nc.keys()
    assert normalize_cfg({"instrument": "乱填"})["instrument"] == "CMW500"
    assert "sens_min_total" not in _nc, _nc.keys()
    # 快照 txt 限频 + 消息队列批量上限（2026-12-01）
    assert CONFIG_DEFAULTS["partial_txt_every"] == "5"
    assert CONFIG_DEFAULTS["partial_txt_interval"] == "120"
    assert 50 <= POLL_BATCH_MAX <= 1000, POLL_BATCH_MAX
    assert "auto_resume_delay" not in CONFIG_DEFAULTS
    assert CONFIG_DEFAULTS["attach_settle"] == "2"
    # 方案 A：掉线特征门限 + 重附着快速升级窗口
    assert CONFIG_DEFAULTS["sens_drop_total"] == "10"
    assert CONFIG_DEFAULTS["attach_quick_timeout"] == "5"
    assert CONFIG_DEFAULTS["fast_retune_timeout"] == "12"
    assert CONFIG_DEFAULTS["fast_retune_passive_wait"] == "30"  # 热切掉线无AT口被动等
    assert CONFIG_DEFAULTS["tdd_uldl"] == "1" and CONFIG_DEFAULTS["tdd_ssub"] == "7"
    assert CONFIG_DEFAULTS["tdd_detect"] == "0"
    assert CONFIG_DEFAULTS["fast_retune_busy_wait"] == "25"     # 首窗口未确认的忙期宽限确认
    assert CONFIG_DEFAULTS["init_popup_ms"] == "3000"
    # 初始化不再要求 UE 已注册：注册只在开测前等（ue_reg_wait 秒）
    assert CONFIG_DEFAULTS["ue_reg_wait"] == "180"
    assert CONFIG_DEFAULTS["at_port"] == ""   # AT 口默认空，下拉手动选择
    assert CONFIG_DEFAULTS["at_cmd"] == ""    # AT 指令输入框默认空，关闭/发送时持久化
    assert CONFIG_DEFAULTS["at_auto_recover"] == "1"   # 掉线 AT CFUN 自动恢复默认启用
    assert CONFIG_DEFAULTS["at_recover_wait"] == "60"  # CFUN=1 后回网等待（SIGN 抖动 3 轮提前判负）
    # _at_recovery_port 解析优先级：显式 at_port > 探测口 at_port_detected > None
    assert _at_recovery_port({"at_port": "COM4"}) == "COM4"
    assert _at_recovery_port({"at_port": "auto", "at_port_detected": "COM4"}) == "COM4"
    assert _at_recovery_port({"at_port": "auto"}) is None
    assert _at_recovery_port({"at_port": "COM4", "at_auto_recover": "0"}) is None
    assert _at_recovery_port({}) is None
    # 切 TDD 前的模组 AT 序列：默认 AT*BAND=5（LTE 模式），可多命令/留空关闭
    assert CONFIG_DEFAULTS["at_tdd_cmds"] == "AT*BAND=5"
    assert _split_at_cmds("AT*BAND=5") == ["AT*BAND=5"]
    assert _split_at_cmds("AT*BAND=5; AT+CFUN=1；AT+CEREG?") == \
        ["AT*BAND=5", "AT+CFUN=1", "AT+CEREG?"]
    assert _split_at_cmds("  ") == [] and _split_at_cmds(None) == []
    # 无 AT 口时只记日志、返回 False，绝不抛异常打断重建
    _tdd_logs = []
    assert at_tdd_prep({"at_port": ""}, _tdd_logs.append) is False
    assert _tdd_logs and "未配置/未探测到 AT 口" in _tdd_logs[-1], _tdd_logs
    assert at_tdd_prep({"at_port": "", "at_tdd_cmds": ""}, None) is False
    # _at_port_for 不受 at_auto_recover 开关影响（TDD 前置序列独立于自动恢复）
    assert _at_port_for({"at_port": "COM6", "at_auto_recover": "0"}) == "COM6"
    # --- AT 口熔断（2026-11-30 真机 18:46 那轮 AT 口配成 COM1：8 条指令全部
    #     零回显，6 次 AT 恢复各硬等 20s，合计 123s 纯浪费）---
    # 连续 2 次「整次会话零回显」即熔断 → 之后所有 AT 立即失败、不再等待；
    # 有回显 / 重新检测 AT 口 / 新一轮测量都会清零。
    at_breaker_reset()
    assert not at_breaker_open()
    _at_note_result("COM_TEST", False)          # 第 1 次零回显：先不熔断
    assert not at_breaker_open(), "第 1 次零回显不应熔断"
    _at_note_result("COM_TEST", False)          # 第 2 次：熔断
    assert at_breaker_open(), "连续 2 次零回显应熔断"
    assert AT_BREAKER_MISSES == 2
    # 熔断期间 AT 尝试必须秒返回（不再白等 8~10s）
    _t_br = time.time()
    assert at_send_sequence("COM_TEST", ["AT"], wait_one=0.1) is False
    assert at_recover_ue(None, {"at_port": "COM_TEST"}, None) is None
    assert time.time() - _t_br < 1.0, "熔断后 AT 仍在等待"
    at_breaker_reset()
    assert not at_breaker_open(), "重置后应恢复尝试"
    # 换了口之后计数独立；有回显则清零
    _at_note_result("COM_A", False)
    _at_note_result("COM_B", False)
    assert not at_breaker_open(), "不同口的零回显不应累计"
    _at_note_result("COM_B", True)
    _at_note_result("COM_B", False)
    assert not at_breaker_open(), "有回显应把计数清零"
    at_breaker_reset()
    # --- AT 口「打不开」只计一次 miss ---------------------------------------
    # 旧实现：except 分支里记一次 + finally 再记一次 → 一次「串口被别的程序
    # 占用」就凑满 2 次阈值、整轮 AT 恢复被误熔断（18:46 那类问题的变种）。
    # 现在只由 finally 记一次：打不开 1 次不熔断，连续 2 次才熔断。
    if serial is not None:
        _orig_ser_cls = getattr(serial, "Serial", None)

        class _BoomSerial(object):
            def __init__(self, *a, **kw):
                raise IOError("模拟串口被其它程序占用")

        try:
            serial.Serial = _BoomSerial
            at_breaker_reset()
            assert at_send_sequence("COM_TEST", ["AT"]) is False
            assert not at_breaker_open(), \
                "打不开 1 次不得直接熔断（旧实现双计会把可用口误判成不可用）"
            assert at_send_sequence("COM_TEST", ["AT"]) is False
            assert at_breaker_open(), "打不开 2 次才应熔断（AT_BREAKER_MISSES=2）"
        finally:
            if _orig_ser_cls is not None:
                serial.Serial = _orig_ser_cls
            at_breaker_reset()
    # 默认 AT 口：modem device 优先，排除 modem device2 等次级口
    assert pick_at_port([("COM9", "ASR Modem Device2"), ("COM5", "ASR Modem Device")]) == "COM5"
    assert pick_at_port([("COM3", "ASR Modem Device 2"), ("COM7", "ASR Modem Device")]) == "COM7"
    assert pick_at_port([("COM4", "USB Serial Port"), ("COM2", "ASR Modem Device2")]) == "COM2"
    assert pick_at_port([("COM2", "ASR Modem Device2")]) == "COM2"   # 仅次级口时仍可用
    assert pick_at_port([]) == ""
    # --- AT 口启动主动探测（2026-12-03）：配置口 COM1 能枚举到但没 AT 回显时
    #     必须换成探测口，否则初始化整段 AT 白等 + 熔断（真机 08:59 那轮）---
    _ports = [("COM1", "通信端口 (COM1)"), ("COM18", "ASR Modem Device (COM18)"),
              ("COM25", "Silicon Labs CP210x USB to UART Bridge (COM25)")]
    assert rank_at_ports(_ports)[0][0] == "COM18", rank_at_ports(_ports)
    assert rank_at_ports(_ports, prefer="COM1")[0][0] == "COM1", \
        "配置口要排最前先探（否则永远不知道该换掉它）"
    assert rank_at_ports(_ports, prefer="com1")[0][0] == "COM1", "prefer 大小写不敏感"
    # 下载口即使带 asr 关键词也必须排最后（真机 17:31 COM4 抢在 COM13 前面）
    _dl_ports = [("COM4", "ASR Serial Download Device (COM4)"),
                 ("COM1", "通信端口 (COM1)"),
                 ("COM13", "ASR Modem Device (COM13)")]
    assert is_download_port("ASR Serial Download Device (COM4)") is True
    assert is_download_port("ASR Modem Device (COM13)") is False
    assert rank_at_ports(_dl_ports)[0][0] == "COM13", rank_at_ports(_dl_ports)
    assert rank_at_ports(_dl_ports)[-1][0] == "COM4", rank_at_ports(_dl_ports)
    # 探测结果 → 实际用哪个口
    assert resolved_at_port({"at_port": "COM1"}, "COM18", True) == "COM18"
    assert resolved_at_port({"at_port": "COM1"}, "COM1", True) == "COM1"
    assert resolved_at_port({"at_port": "COM1"}, "", False) == "COM1"
    assert resolved_at_port({"at_port": ""}, "COM18", True) == "COM18"
    assert resolved_at_port({"at_port": "auto", "at_port_detected": "COM7"},
                            "COM7", True) == "COM7"
    assert resolved_at_port({}, "", False) == ""
    # 上电后重探：配置口已不在枚举列表时必须跳过，不再硬打（真机 17:15 COM13）
    _cfg_gone = {"at_port": "COM13"}
    _gone_log = []
    assert resolve_at_port_checked(_cfg_gone, "", False, _gone_log.append,
                                   {"COM18"}) is None
    assert _cfg_gone["at_port"] == ""
    assert any("不在当前串口列表" in s for s in _gone_log), _gone_log
    # 配置口仍在列表里时照常回退（探测无回显，但模组可能再过几秒就起来）
    assert resolve_at_port_checked({"at_port": "COM18"}, "", False, None,
                                   {"COM18"}) == "COM18"
    # 探测确认的口优先（即使配置口不在列表里）
    assert resolve_at_port_checked({"at_port": "COM13"}, "COM18", True, None,
                                   {"COM18"}) == "COM18"
    # 探测缓存读写（GUI 探测线程写、初始化线程读）
    at_probe_store("COM18", True)
    assert at_probe_result()[0] == "COM18" and at_probe_result()[1] is True
    at_probe_store("", False)
    assert at_probe_result() == ("", False, at_probe_result()[2])
    # 探测全无回显 → 初始化段跳过 CFUN/锁网的判据（17:57/17:59 实证）
    _pp, _pok, _pts = at_probe_result()
    assert not (_pok and _pp), "全无回显时不应进入 CFUN/锁网分支"
    at_probe_store("COM13", True)
    _pp, _pok, _pts = at_probe_result()
    assert _pok and _pp, "探测有回显时应进入 CFUN/锁网分支"
    at_probe_store("", False)
    # 冷启动日志标签按制式传，LTE 流程不再出现 [GSM冷启]
    import inspect as _inspect
    assert "tag=" in str(_inspect.signature(gsm_cold_start_at)), \
        "gsm_cold_start_at 应支持 tag 参数"
    if serial is not None:
        # 不存在的口：探测必须立刻返回 False，不能抛异常/不能卡住
        assert _probe_one_at_port("COM_NOT_EXIST", timeout=0.4) is False
        # 探测必须置 DTR/RTS（与 at_send_sequence 一致）：缺这两行会把有回显的口
        # 误判成死口（2026-12-04 18:31 那轮 COM13 一直在设备里却全无回显）。
        _real_serial_cls = serial.Serial
        _dtr_seen = {}
        class _DtrProbeSerial(object):
            def __init__(self, *a, **kw):
                _dtr_seen.clear()
            def __setattr__(self, k, v):
                _dtr_seen[k] = v
            def reset_input_buffer(self):
                pass
            def write(self, b):
                pass
            def flush(self):
                pass
            def read(self, n):
                return b"AT OK\r\n"
            def close(self):
                pass
        try:
            serial.Serial = _DtrProbeSerial
            assert _probe_one_at_port("COM_MOCK_DTR", timeout=0.4) is True
            assert _dtr_seen.get("dtr") is True and _dtr_seen.get("rts") is True, \
                "AT 探测必须置 DTR/RTS，与实际发命令一致"
        finally:
            serial.Serial = _real_serial_cls
        assert probe_at_port([], prefer="") == ("", [])    # --- wait_for 轮询日志降噪（2026-12-01：35 万行日志里 14.5 万行是重复的
    #     `EBLer:STAT? -> RUN`，22MB 里约 9MB 纯噪音）---
    # 驻留确认：无 AT 口必须立刻返回，不能抛异常也不能卡住
    assert gsm_wait_camped("")[0] is False
    assert gsm_wait_camped("")[1] == "未配置 AT 口"
    assert gsm_wait_camped("", timeout=0.2)[0] is False
    class _PollScpi(object):
        def __init__(self, seq):
            self.seq = list(seq)
            self.n = 0

        def query(self, cmd, timeout=None, expect=None):
            v = self.seq[min(self.n, len(self.seq) - 1)]
            self.n += 1
            return v

    _pl1 = []
    _okp, _lp = wait_for(_PollScpi(["RUN"] * 5 + ["RDY"]), "Q",
                         lambda s: s == "RDY", timeout=5, interval=0.01,
                         log=_pl1.append)
    assert _okp and _lp == "RDY"
    assert len(_pl1) <= 3, _pl1                       # 5 次 RUN 压成 1 行汇总
    assert any("连续 5 次相同" in x for x in _pl1), _pl1
    # log_repeat=True 时保持逐次记录（排查状态跳变用）
    _pl2 = []
    wait_for(_PollScpi(["RUN"] * 5 + ["RDY"]), "Q", lambda s: s == "RDY",
             timeout=5, interval=0.01, log=_pl2.append, log_repeat=True)
    assert len(_pl2) == 6, _pl2
    # 链路真断（对端关闭 socket）：wait_for 必须立刻上抛，不能把 180s 窗口耗满
    class _DeadScpi(object):
        def query(self, cmd, timeout=None, expect=None):
            raise ScpiDisconnected("模拟对端关闭")

    _pg = []
    _tg0 = time.time()
    _raised = False
    try:
        wait_for(_DeadScpi(), "Q", lambda s: False, timeout=5, interval=0.01,
                 log=_pg.append)
    except ScpiDisconnected:
        _raised = True
    assert _raised, "wait_for 遇到 ScpiDisconnected 必须立刻上抛（不能当普通超时空转）"
    assert time.time() - _tg0 < 1.0, "断线后必须立刻返回，不能耗满 5s 窗口"
    assert any("连接已断开" in x for x in _pg), _pg
    # --- 单点查询容错（query_soft）：单次失败降级为"该点无效"，连续失败才判通信中断 ---
    class _FlakyScpi(object):
        """前 fail_n 次查询抛超时，之后正常返回（模拟仪表瞬时拥塞）。"""

        def __init__(self, fail_n=1):
            self.fail_n = fail_n
            self.calls = 0

        def query(self, cmd, timeout=None, expect=None):
            self.calls += 1
            if self.calls <= self.fail_n:
                raise socket.timeout("模拟超时")
            return "OK"

    scpi_soft_reset()
    _fl = []
    _fs1 = _FlakyScpi(1)
    assert query_soft(_fs1, "Q1", log=_fl.append) == "", "单次失败必须返回空串而不是抛异常"
    assert scpi_soft_fails() == 1
    assert query_soft(_fs1, "Q2", log=_fl.append) == "OK"
    assert scpi_soft_fails() == 0, "成功一次后连续失败计数必须清零"
    assert any("通信容错" in x for x in _fl), _fl
    assert any("该点按无效处理" in x for x in _fl), _fl
    # 连续 SCPI_SOFT_FAIL_LIMIT 次失败 → 抛 ScpiDisconnected（判链路真断，终止本轮）
    # 用子类而不是裸 ScpiError：调用方要能区分「单点没测到」和「链路断了」，
    # 否则恢复分支会把断线当普通失败吞掉、把半套数据记成"已完成"。
    _fdead = _FlakyScpi(99)
    _hit = _n_ok = 0
    for _i in range(SCPI_SOFT_FAIL_LIMIT):
        try:
            query_soft(_fdead, "Q", log=_fl.append)
            _n_ok += 1
        except ScpiDisconnected:
            _hit = 1
    assert _hit == 1, "连续 %d 次查询失败必须抛 ScpiDisconnected" % SCPI_SOFT_FAIL_LIMIT
    assert issubclass(ScpiDisconnected, ScpiError), "断线异常必须是 ScpiError 子类（旧捕获点不破）"
    assert _n_ok == SCPI_SOFT_FAIL_LIMIT - 1, "阈值之前必须继续（只降级不中断）"
    assert scpi_soft_fails() == 0, "抛错后计数必须复位"
    # 对端关闭（仪表掉电/网线拔掉）：_readline 必须抛错，不能静默返回空串
    # ——旧行为会让上层把"连接已断"当成"查询返回空"，一路判无效点空跑到底
    class _DeadSock(object):
        def recv(self, n):
            return b""

        def settimeout(self, t):
            pass

        def setblocking(self, flag):
            pass

    _tr_dead = ScpiTransport("127.0.0.1")
    _tr_dead.sock = _DeadSock()
    _dead_hit = False
    try:
        _tr_dead._readline()
    except ScpiDisconnected:
        _dead_hit = True
    assert _dead_hit, "对端关闭 socket 时 _readline 必须抛 ScpiDisconnected"
    _tr_dead.sock = None
    # ensure_connected：CONN(ecting)/SIGN(aling) 是「正在建连接」的过渡态，
    # 必须等 CEST；旧实现把 CONN 当成已连接直接返回，调用方再判 CEST 为假，
    # 就把整档灵敏度误判成"未进入连接态"（本可再等 1~2s 拿到数据）。
    class _ConnScpi(object):
        def __init__(self, seq):
            self.seq = list(seq)
            self.n = 0
            self.writes = []

        def query(self, cmd, timeout=None, expect=None):
            v = self.seq[min(self.n, len(self.seq) - 1)]
            self.n += 1
            return v

        def write(self, cmd):
            self.writes.append(cmd)

    _cs = _ConnScpi(["CONN", "CONN", "CEST"])
    _cl = []
    assert ensure_connected(_cs, log=_cl.append, timeout=2) == "CEST", "过渡态必须等到 CEST"
    assert not any("ACT CONN" in w for w in _cs.writes), \
        "已在建连接（CONN）时不该再补发 ACT CONN"
    _cs2 = _ConnScpi(["CEST"])
    assert ensure_connected(_cs2, log=_cl.append, timeout=1) == "CEST"
    assert _cs2.writes == [], "已是 CEST 时不得下发任何命令（零开销）"
    # ATT：补发 ACT CONN 并等到 CEST
    _cs3 = _ConnScpi(["ATT", "ATT", "CEST"])
    _cl3 = []
    assert ensure_connected(_cs3, log=_cl3.append, timeout=2) == "CEST"
    assert any("CALL:LTE:SIGN:PSW:ACT CONN" in w for w in _cs3.writes), _cs3.writes
    # 未注册（ON）：直接返回原状态，不写任何命令（由调用方走 AT/重建兜底）
    _cs4 = _ConnScpi(["ON"])
    _cl4 = []
    assert ensure_connected(_cs4, log=_cl4.append, timeout=1) == "ON"
    assert _cs4.writes == [], _cs4.writes
    # 初始化建链：注册停滞在 ON → ATT 一到就重发 ACT CONN → CEST
    # （真机 2026-12-04 17:15 那轮旧逻辑只发一次，UE 后来到 ATT 无人再推）
    _cs5 = _ConnScpi(["ON", "ON", "ATT", "ATT", "CEST", "CEST"])
    _cl5 = []
    _ok5, _st5 = wait_att_then_cest(_cs5, _cl5.append, "Q", "ACT CONN",
                                    False, "ON", att_timeout=3, cest_timeout=3)
    assert _ok5 and _st5 == "CEST", (_ok5, _st5, _cl5)
    assert _cs5.writes == ["ACT CONN"], _cs5.writes
    assert any("立即重发 ACT CONN" in s for s in _cl5), _cl5
    # 注册阶段已成功（ATT）时不重复等 ATT、也不重发 ACT CONN
    _cs6 = _ConnScpi(["CEST"])
    _ok6, _st6 = wait_att_then_cest(_cs6, None, "Q", "ACT CONN",
                                    True, "ATT", att_timeout=1, cest_timeout=1)
    assert _ok6 and _st6 == "CEST" and _cs6.writes == [], (_ok6, _st6, _cs6.writes)
    # --- 暂停/停止探针：模块级长等待（AT 恢复 CFUN、切 TDD 前 AT 序列）靠它中断 ---
    set_run_stop_probe(None)
    assert run_stop_mode_now() == ""
    _raise_if_stopped()          # 无请求时不得抛
    set_run_stop_probe(lambda: "pause")
    assert run_stop_mode_now() == "pause"
    _rs_hit = ""
    try:
        _raise_if_stopped()
    except RunStopped as _rse:
        _rs_hit = _rse.mode
    assert _rs_hit == "pause", "探针返回 pause 时必须抛 RunStopped(mode=pause)"
    set_run_stop_probe(lambda: 1 / 0)      # 探针自身异常不能影响测量
    assert run_stop_mode_now() == ""
    set_run_stop_probe(None)
    # 盲扫命令
    b = build_bler_commands(cfg, -80.0)
    assert b["set_level"] == "CONF:LTE:SIGN:DL:RSEPre:LEVel -80.0"  # set_level 是扫描时动态传入的
    assert b["subframes"] == "CONF:LTE:SIGN:EBLer:SFRames 600"  # ASRrun V2.0.7 对比优化：1000→600
    assert b["fetch"] == "FETC:LTE:SIGN:EBLer:REL?"  # ASRrun V2.0.7 用 REL 格式直接返回 %BLER
    # UL RB 配置（3GPP 表 7.3.5-2）
    assert ul_rb_for("OB1", "B100") == (50, 0)
    assert ul_rb_for("OB2", "B150") == (50, 25)
    assert ul_rb_for("OB20", "B200") == (20, 16)   # 中段起始 RB，RMC 表示不了，UDCH 精确
    ud = build_udch_commands("OB2", "B150")
    assert ud["ul"] == "CONF:LTE:SIGN:CONN:UDCH:UL 50,25,QPSK,KEEP", ud["ul"]
    assert ud["dl"] == "CONF:LTE:SIGN:CONN:UDCH:DL 75,0,QPSK,KEEP", ud["dl"]
    assert ud["set_udch"] == "CONF:LTE:SIGN:CONN:STYP UDCH"
    assert restore_rmc_commands(cfg)[0] == "CONF:LTE:SIGN:CONN:STYP RMC"
    # 灵敏度测完按当前 bw 恢复满 RB（不能沿用全局 N50）
    assert "CONF:LTE:SIGN:CONN:RMC:UL N6,QPSK,KEEP" in restore_rmc_commands(cfg, "B014")
    assert "CONF:LTE:SIGN:CONN:RMC:UL N15,QPSK,KEEP" in restore_rmc_commands(cfg, "B030")
    # 恢复 RMC 时必须关 OCNG，否则后续 TX 会 Overdriven(Rel=3)
    assert "CONF:LTE:SIGN:DL:OCNG OFF" in restore_rmc_commands(cfg, "B014")
    # RX 灵敏度在 RMC 下配置（3GPP §7.3.5 + ASRrun 参考）；TX full RB 独立由恢复命令负责
    class _SensRbScpi:
        def __init__(self, err=""):
            self.w = []
            self.err = err
        def write(self, cmd):
            self.w.append(cmd)
        def query(self, cmd, timeout=None, expect=None):
            return self.err
    # 表 7.3.5-2：B5 1.4/3/5MHz RBstart=0 → RMC；10MHz 25@25 → UDCH
    _rb14 = _SensRbScpi()
    _b14 = apply_sens_rb(_rb14, "OB5", "B014", cfg)
    assert _b14["mode"] == "RMC" and _b14["rb_applied"] == (6, 0), _b14
    assert "CONF:LTE:SIGN:CONN:UET RMC" in _rb14.w
    assert "CONF:LTE:SIGN:CONN:STYP RMC" in _rb14.w
    assert "CONF:LTE:SIGN:CONN:RMC:UL N6,QPSK,KEEP" in _rb14.w
    assert "CONF:LTE:SIGN:CONN:RMC:RBP:UL LOW" in _rb14.w
    assert "CONF:LTE:SIGN:CONN:STYP UDCH" not in _rb14.w
    assert "CONF:LTE:SIGN:CONN:UDCH:UL" not in _rb14.w
    _rb50 = _SensRbScpi()
    _b50 = apply_sens_rb(_rb50, "OB5", "B050", cfg)
    assert _b50["mode"] == "RMC" and _b50["rb_applied"] == (25, 0), _b50
    assert "CONF:LTE:SIGN:CONN:RMC:UL N25,QPSK,KEEP" in _rb50.w
    # 10MHz 25@25：RBstart>0 必须 UDCH，不得再发 RMC RBP P25
    _rb10 = _SensRbScpi()
    _b10 = apply_sens_rb(_rb10, "OB5", "B100", cfg)
    assert _b10["mode"] == "UDCH" and _b10["rb_applied"] == (25, 25), _b10
    assert "CONF:LTE:SIGN:CONN:STYP UDCH" in _rb10.w
    assert "CONF:LTE:SIGN:CONN:UDCH:UL 25,25,QPSK,KEEP" in _rb10.w
    assert "CONF:LTE:SIGN:CONN:RMC:RBP:UL P25" not in _rb10.w
    # start=0 的其它频段（B74 10MHz 25@0）仍在 RMC
    _rb74 = _SensRbScpi()
    _b74 = apply_sens_rb(_rb74, "OB74", "B100", cfg)
    assert _b74["mode"] == "RMC" and _b74["rb_applied"] == (25, 0), _b74
    # OCNG ON：灵敏度段使 Full Cell BW Power 恒定（ASRrun 参考流程）
    _mev_sens = build_bler_commands(cfg, -85.0)
    assert _mev_sens["fetch"] == "FETC:LTE:SIGN:EBLer:REL?"
    # 灵敏度三级扫描：0.1dBm 精度 + 起始 -85 + 中步
    assert CONFIG_DEFAULTS["sens_start"] == "-85"
    assert CONFIG_DEFAULTS["sens_step"] == "0.1"
    assert CONFIG_DEFAULTS["sens_near"] == "1"
    # 灵敏度判定：Throughput >= 95%，判定量 FETC:EBLer:REL? 第5值(idx 4)
    assert CONFIG_DEFAULTS["sens_throughput"] == "95"
    assert "sens_bler" not in CONFIG_DEFAULTS
    # 废弃键 stats（2026-12-01 删除）：源码里从未参与任何 SCPI 命令，
    # 默认配置不再有它；旧 config.json 里残留的键在 normalize_cfg 中被丢弃，
    # 保证保存与报告「测试配置」页都不再出现这个不起作用的参数
    assert "stats" not in CONFIG_DEFAULTS
    assert "stats" not in normalize_cfg({"stats": "20"})
    # 热点窗口收窄（A+B 加速）：margin/span 默认 6/4 -> 3/3
    assert CONFIG_DEFAULTS["sens_hotspot_margin"] == "3"
    assert CONFIG_DEFAULTS["sens_hotspot_span"] == "3"
    # 3GPP 理论 REFSENS 种子：B1/10MHz 理论 -96.3dBm FullBW -> RS EPRE ≈ -124.08
    assert abs(refsens_epre_for("OB1", "B100") - (-96.3 - 27.78)) < 0.02
    assert refsens_epre_for("OB1", "B014") is None  # B1 不支持 1.4MHz
    assert refsens_epre_for("OB99", "B100") is None  # 无数据
    # 3GPP 灵敏度 Limit 结果列：FullBW 口径、从组合显示名反查、缺失回退
    assert refsens_limit_for("OB1", "B100") == -96.3
    assert refsens_limit_for("OB5", "B014") == -102.5
    assert refsens_limit_display("OB1", "B100") == "-96.3"
    assert refsens_limit_from_combo("B1 / 10MHz / 低(CH50)") == "-96.3"
    assert refsens_limit_from_combo("B5 / 1.4MHz / 低(CH2407)") == "-102.5"
    assert refsens_limit_from_combo("B99 / 10MHz / 低(CH50)") == "—"
    # reconnect_after_styp 主动重连：已注册零开销；掉线发 ACT CONN
    class _StypScpi:
        """初始状态 init_st；仅当收到 ACT CONN 后才转 act_st（模拟真实时序）。"""
        def __init__(self, init_st, act_st="ATT"):
            self.st = init_st
            self.act_st = act_st
            self.writes = []
        def query(self, cmd, timeout=None, expect=None):
            return self.st
        def write(self, cmd):
            self.writes.append(cmd)
            if "PSW:ACT CONN" in cmd:
                self.st = self.act_st
    _s = _StypScpi("ATT")
    assert reconnect_after_styp(_s) == "ATT" and not _s.writes  # 已注册：不碰电平、零写入
    _s = _StypScpi("ON")
    assert reconnect_after_styp(_s, cfg={"rsrp": "-80"}) == "ATT"
    assert "CALL:LTE:SIGN:PSW:ACT CONN" in _s.writes
    # 掉线重附着：必须先拉回强信号（cfg.rsrp），且电平命令先于 ACT CONN
    _lvl_cmd = "CONF:LTE:SIGN:DL:RSEPre:LEVel -80.0"
    assert _lvl_cmd in _s.writes, _s.writes
    assert _s.writes.index(_lvl_cmd) < _s.writes.index("CALL:LTE:SIGN:PSW:ACT CONN")
    # 未传 cfg 时回退默认 -85
    _s2 = _StypScpi("ON")
    reconnect_after_styp(_s2)
    assert "CONF:LTE:SIGN:DL:RSEPre:LEVel -85.0" in _s2.writes
    # 方案 A：硬掉线（ACT CONN 快速窗口内持续 ON）→ 自动重建小区，不再死等 timeout×2
    class _HardDropScpi:
        def __init__(self):
            self.states = ["ON"]
            self.writes = []
            self.cell_rebuilt = False
        def query(self, cmd, timeout=None, expect=None):
            if "CELL:STAT:ALL" in cmd:
                return "ON,ADJ"
            if "PSW:STAT" in cmd:
                if self.cell_rebuilt:
                    return "ATT"
                return self.states.pop(0) if self.states else "ON"
            return "ON"
        def write(self, cmd):
            self.writes.append(cmd)
            if cmd == "SOUR:LTE:SIGN:CELL:STAT ON":
                self.cell_rebuilt = True
    _hd = _HardDropScpi()
    _fast_cfg = dict(CONFIG_DEFAULTS, attach_quick_timeout="1", attach_settle="0")
    _hd_st = reconnect_after_styp(_hd, cfg=_fast_cfg,
                                  retune_ctx={"band": "OB5", "bw": "B014", "earfcn": 25250})
    assert _hd_st == "ATT", _hd_st
    assert "CALL:LTE:SIGN:PSW:ACT CONN" in _hd.writes
    assert _hd.writes.count("SOUR:LTE:SIGN:CELL:STAT OFF") == 1, _hd.writes
    assert "SOUR:LTE:SIGN:CELL:STAT ON" in _hd.writes
    # 重建小区路径必须重发 DL RMC（UE 重新解析 DL SCH）——与热切路径相反
    assert any("RMC:DL" in c for c in _hd.writes), \
        "重建小区必须重发 DL RMC: %s" % _hd.writes
    # 频段/带宽快切自检（连接态热切模式，参考工具 18340.log 实证）：
    # 同频段热切带宽 → UE 保持注册即 True；不写 BAND、不重发 CELL ON、不关小区；
    # UE 掉线（PSW=ON）→ 有 AT 口立即 False（交 AT 恢复）/无 AT 口被动等后 False。
    class _FastScpi:
        def __init__(self, st="ATT"):
            self.st = st
            self.writes = []
        def write(self, cmd):
            self.writes.append(cmd)
        def query(self, cmd, timeout=None, expect=None):
            if "PSW:STAT" in cmd:
                return self.st
            return ""
    _fcfg = dict(CONFIG_DEFAULTS, fast_retune_timeout="1",
                 fast_retune_passive_wait="1", fast_retune_busy_wait="1",
                 attach_settle="0")   # 热切稳定等待测试里置 0，避免 selftest 白等
    # 热切成功（同频段换带宽，UE 进 CEST）：不重启小区
    # 2026-12-03 起开测判据为 CEST（ATT 只注册、上行未调度，开测会全 INV）
    _f_on = _FastScpi("CEST")
    assert try_fast_retune(_f_on, _fcfg, "OB5", "B100", 25250,
                           last_cell=("OB5", "B014")) is True
    assert "CONF:LTE:SIGN:BAND OB5" not in _f_on.writes        # 同频段跳过 BAND 写
    assert "SOUR:LTE:SIGN:CELL:STAT ON" not in _f_on.writes    # 关键：不重启小区
    assert "CONF:LTE:SIGN:CELL:BAND:DL B100" in _f_on.writes
    # 2026-12-03 起连接态热切只重配 UL RMC，DL RMC 保持现值不重发（参考工具
    # 实证：重发 RMC:DL N75 打断上行调度→AT 重注册→Overdriven→TX 全 INV）。
    assert "CONF:LTE:SIGN:CONN:RMC:DL N50,QPSK,KEEP" not in _f_on.writes, _f_on.writes
    assert "CONF:LTE:SIGN:CONN:RMC:UL N25,QPSK,KEEP" in _f_on.writes, _f_on.writes
    assert "CONF:LTE:SIGN:CONN:RMC:RBP:UL P25" in _f_on.writes, _f_on.writes
    assert "SOUR:LTE:SIGN:CELL:STAT OFF" not in _f_on.writes   # 关键：不关小区
    assert "CALL:LTE:SIGN:PSW:ACT CONN" not in _f_on.writes    # 关键：不主动附着
    assert not any("RMC:DL" in c or "RBP:DL" in c for c in _f_on.writes), \
        "连接态热切不得重发 DL RMC/RBP:DL（会打断上行调度）: %s" % _f_on.writes
    # 2026-12-04 145658.log 实证：热切后 UE 停在 ATT 属正常，可直接测 TX
    # （重建路径同样 ATT 测 TX，191 次全 Rel=0）。旧版 conn_cest 判 ATT 掉线
    # → 白走 16 次重建。此处钉死「ATT 热切成功、不重建」。
    _f_att = _FastScpi("ATT")
    assert try_fast_retune(_f_att, _fcfg, "OB5", "B100", 25250,
                           last_cell=("OB5", "B014")) is True, \
        "UE 停在 ATT 应判热切成功（不再误判掉线重建）"
    assert "SOUR:LTE:SIGN:CELL:STAT OFF" not in _f_att.writes, _f_att.writes
    # 带宽增大方向两段式（2026-11-25 用户方案）：先停靠中间信道 CH2525（跨带宽
    # 恒为频段中心，旧/新带宽下均合法），UE 确认回网后再做同中心带宽切换
    # （参考工具实证不掉线的模式）→ 新 RMC → 目标信道
    assert _f_on.writes[0] == "CONF:LTE:SIGN:RFS:CHAN:DL 2525", _f_on.writes
    _i_bw = _f_on.writes.index("CONF:LTE:SIGN:CELL:BAND:DL B100")
    _i_rmc = next(i for i, c in enumerate(_f_on.writes) if "RMC:UL N25" in c)
    _i_tchan = _f_on.writes.index("CONF:LTE:SIGN:RFS:CHAN:DL 25250")
    assert 0 < _i_bw < _i_rmc < _i_tchan, _f_on.writes
    # 换频段（无 last_cell）：仍写 BAND + 重发 CELL ON（RF 重调场景）
    _f_band = _FastScpi("CEST")
    assert try_fast_retune(_f_band, _fcfg, "OB5", "B100", 25250) is True
    assert "CONF:LTE:SIGN:BAND OB5" in _f_band.writes
    assert "SOUR:LTE:SIGN:CELL:STAT ON" in _f_band.writes
    # 热切后 UE 掉线（PSW=ON）→ 无 AT 口被动等 1s 仍 ON → False（回退重建）
    # 10M→1.4M 减小方向：写入顺序 RMC → 带宽 → 信道（先降 RB 避免中间态超限）
    _f_off = _FastScpi("ON")
    assert try_fast_retune(_f_off, _fcfg, "OB5", "B014", 25250,
                           last_cell=("OB5", "B100")) is False
    assert "CONF:LTE:SIGN:CONN:RMC:UL N6,QPSK,KEEP" in _f_off.writes  # 1.4M RB 重配
    _i_bw2 = _f_off.writes.index("CONF:LTE:SIGN:CELL:BAND:DL B014")
    _i_rmc2 = next(i for i, c in enumerate(_f_off.writes) if "RMC:UL N6" in c)
    _i_chan2 = next(i for i, c in enumerate(_f_off.writes) if "CHAN:DL" in c)
    assert _i_rmc2 < _i_bw2 < _i_chan2, _f_off.writes
    # 热切后 UE 掉线 + 有 AT 口 → 立即 False 交调用方 AT 恢复（不做被动等待）
    _f_at = _FastScpi("ON")
    _fcfg_at = dict(_fcfg, at_port="COM4")
    assert try_fast_retune(_f_at, _fcfg_at, "OB5", "B050", 25250,
                           last_cell=("OB5", "B014")) is False
    # 无 AT 口：UE 短暂掉线后自主重附着（PSW 前 2 次 ON，第 3 次起 CEST）
    # → 停靠/首窗口未确认、宽限确认期内拿到 CEST → True（参考工具实测自恢复 ~26s）
    class _FastBusy(_FastScpi):
        def __init__(self):
            _FastScpi.__init__(self, "ON")
            self.psw_polls = 0
        def query(self, cmd, timeout=None, expect=None):
            if "PSW:STAT" in cmd:
                self.psw_polls += 1
                return "CEST" if self.psw_polls >= 3 else "ON"
            return ""
    _f_busy = _FastBusy()
    assert try_fast_retune(_f_busy, _fcfg, "OB5", "B100", 25250,
                           last_cell=("OB5", "B014")) is True, "UE 自主回网应成功"
    assert "SOUR:LTE:SIGN:CELL:STAT OFF" not in _f_busy.writes  # 未回退重建
    # check_scpi_errors 忙期柔性模式（2026-12-04 消除换频段 ~25s 空等）：
    # SYST:ERR? 一直超时（忙期黑洞）时，quick=True 只查 1 次即返回、不 sleep；
    # quick=False 完整模式会重试多次。钉死此差异，防止忙期空等回退。
    class _BusyErrScpi:
        def __init__(self, raise_timeout=True):
            self.raise_timeout = raise_timeout
            self.n = 0
            self.timeouts = []
        def query(self, cmd, timeout=None, expect=None, retry=None):
            if "SYST:ERR?" in cmd:
                self.n += 1
                self.timeouts.append(timeout)
                if self.raise_timeout:
                    raise socket.timeout("busy")
                return '0,"No error"'
            return ""
    _be = _BusyErrScpi(True)
    check_scpi_errors(_be, None, ctx="quick", quick=True)
    assert _be.n == 1, "quick 忙期应只查 1 次，实际 %d" % _be.n
    assert _be.timeouts[0] == 1.0, _be.timeouts
    _bf = _BusyErrScpi(False)
    check_scpi_errors(_bf, None, ctx="full", quick=False)
    assert _bf.n == 1 and _bf.timeouts[0] == 2.0, (_bf.n, _bf.timeouts)
    # 理论种子扫描（假仪表）：Throughput 在 knee 处由 100% 跌到 0%；理论种子
    # -124.08，应从 seed+margin(-121.08) 起步（而非 -85），二分精扫探到 knee。
    class _SensScpi:
        """模拟 CMW500 FETCh:EBLer:REL? 单点查询（6 值，2026-11-25 实测格式）。

        响应: Rel(0), TotalTPut%(1), DTX%(2), BLER%(3), 副统计(4), 副统计(5)
        idx3 = 100 - idx1。tp_pass/tp_fail 可设边界值，验证「Throughput >= 门限」
        语义：恰为 95.0% 时应判 PASS，94.9% 应判 FAIL。
        invalid_below：电平低于该值时返回 "0,0,,,,"（无统计块，BLER 缺失）；
        None = 永远有统计。flaky_q：第 N 次 REL? 查询返回无统计块（重测恢复场景）。
        """
        def __init__(self, knee, tp_pass=100.0, tp_fail=0.0, invalid_below=None,
                     psw_on_at=None, flaky_q=None, inv_rels=None,
                     allow_act_conn=False):
            self.knee = knee
            self.levels = []
            self.inits = 0
            self.tp_pass = tp_pass
            self.tp_fail = tp_fail
            self.invalid_below = invalid_below
            self.flaky_q = flaky_q
            # 第 N 次 REL? 返回 "19,INV,..."（真机首点无统计块的原始响应，
            # idx1 非数值 → tput=None，走不到 PSW 检查，专测首点兜底分支）
            self.inv_rels = tuple(inv_rels or ())
            # 第 N 次 PSW:STAT? 查询返回 ON（模拟扫描中掉线）；None=始终 ATT。
            # 初始 recheck 和末尾恢复都返回 ATT，避免误触发重附着流程。
            self.psw_on_at = psw_on_at
            self.psw_q = 0
            self._rel_q = 0
            # allow_act_conn：只有显式打开「连接态升级」的用例才让 ACT CONN 把
            # ATT 抬到 CEST（默认关，其余用例的 PSW 序列保持原样，行为零变化）
            self.allow_act_conn = allow_act_conn
            self.act_conn_cmds = 0
            self.act_conn = False
        def write(self, cmd):
            if "RSEPre:LEVel" in cmd:
                self.levels.append(float(cmd.rsplit(" ", 1)[1]))
            if "INIT:LTE:SIGN:EBLer" in cmd:
                self.inits += 1
            if self.allow_act_conn and "PSW:ACT CONN" in cmd:
                self.act_conn = True
                self.act_conn_cmds += 1
        def query(self, cmd, timeout=None, expect=None):
            if "EBLer:STAT?" in cmd:
                return "RDY"
            if "EBLer:REL?" in cmd:
                self._rel_q += 1
                cur = self.levels[-1] if self.levels else -85.0
                if self._rel_q in self.inv_rels:
                    return "19,INV,INV,INV,INV,INV"
                if self.flaky_q is not None and self._rel_q == self.flaky_q:
                    return "0,0,,,,"   # 无统计块（BLER 缺失 → TPut 不可信）
                if self.invalid_below is not None and cur < self.invalid_below:
                    return "0,0,,,,"   # 无统计块
                tput = self.tp_pass if cur >= self.knee else self.tp_fail
                ber = 100.0 - tput
                # idx1=TotalTPut, idx2=DTX, idx3=BLER, idx4/5 副统计
                return "0,%s,0.000000E+000,%s,0.000000E+000,0.000000E+000" % (
                    "%E" % tput, "%E" % ber)
            if "PSW:STAT?" in cmd:
                self.psw_q += 1
                if self.psw_on_at and self.psw_q == self.psw_on_at:
                    return "ON"
                if self.allow_act_conn and self.act_conn:
                    return "CEST"      # ACT CONN 后进入连接态
                return "ATT"
            if "SYST:ERR?" in cmd:
                return '0,"No error"'
            return ""
    seed12 = refsens_epre_for("OB1", "B100")   # ≈ -124.08
    sens_scpi = _SensScpi(knee=-124.0)
    sres = measure_sensitivity(sens_scpi, dict(cfg, sensitivity="x"),
                               {"sensitivity"}, band="OB1", bw="B100",
                               theory_seed=seed12)
    # 首个扫描电平应为 seed+seed_margin（-121.08）；注意 warmup 阶段先设了 -85
    _scan_levels = [lv for lv in sens_scpi.levels if lv != -85.0]
    assert _scan_levels and abs(_scan_levels[0] - (seed12 + float(cfg.get("sens_seed_margin") or cfg["sens_hotspot_margin"]))) < 0.05, \
        (_scan_levels[:3], sens_scpi.levels[:5])
    assert sres and sres["result_epre"] is not None
    assert abs(sres["result_epre"] - (-124.0)) <= 0.11, sres["result_epre"]
    # 判定标准 = Throughput >= 95%；明细记录 TPut 且与 pass 一致
    assert sres["criterion"] == "Throughput >= 95.0%", sres.get("criterion")
    assert sres["threshold"] == 95.0
    for _rec in sres["table"]:
        assert "raw_rel" not in _rec and "total" not in _rec, _rec
        assert _rec["pass"] == (_rec["throughput"] >= 95.0), _rec
    # >= 边界语义：Throughput 恰为 95.0% 判 PASS；94.9% 判 FAIL
    _edge = _SensScpi(knee=-124.0, tp_pass=95.0)
    _re = measure_sensitivity(_edge, dict(cfg, bler_timeout="3"),
                              {"sensitivity"}, band="OB1", bw="B100",
                              theory_seed=seed12)
    assert _re["result_epre"] is not None, _re["result_epre"]
    _edge_fail = _SensScpi(knee=-124.0, tp_pass=94.9)
    _ref = measure_sensitivity(_edge_fail, dict(cfg, bler_timeout="3"),
                               {"sensitivity"}, band="OB1", bw="B100",
                               theory_seed=seed12)
    assert _ref["result_epre"] is None, _ref["result_epre"]
    # 门限可配置：sens_throughput=90 时 TPut=92% 的点应判 PASS
    _cfg90 = dict(cfg, sens_throughput="90", bler_timeout="3")
    _s90 = _SensScpi(knee=-124.0, tp_pass=92.0)
    _r90 = measure_sensitivity(_s90, _cfg90, {"sensitivity"},
                               band="OB1", bw="B100", theory_seed=seed12)
    assert abs(_r90["result_epre"] - (-124.0)) <= 0.11, _r90["result_epre"]
    assert _r90["criterion"] == "Throughput >= 90.0%", _r90["criterion"]
    # 统计无效（响应 "0,0,,,," 无块计数）：全程无效 + UE 真掉线（PSW=ON）→
    # 首点重测一次仍无效 → 判掉线停止，全程只 1 点（防把 UE 探掉线）。
    _low = _SensScpi(knee=-124.0, invalid_below=1e9, psw_on_at=2)
    _rl = measure_sensitivity(_low, dict(cfg, bler_timeout="3"), {"sensitivity"},
                              band="OB1", bw="B100", theory_seed=seed12)
    assert _rl["result_epre"] is None, _rl["result_epre"]
    assert len(_rl["table"]) == 1, _rl["table"][:3]
    assert _rl["table"][0]["invalid"] is True and _rl["table"][0]["sample_ok"] is False, \
        _rl["table"][0]
    assert _low.inits > len(_rl["table"]), (_low.inits, len(_rl["table"]))
    assert _rl["table"][0].get("dropped") is True, _rl["table"][0]
    # 首点整窗无有效块（真机原始响应 "19,INV,INV,..." → idx1 非数值、tput=None，
    # 走不到 TPut<门限 的 PSW 检查）+ UE 真脱网：真机 173610.log 组合
    # 384/1792/3540… 共 10 例（175534.log 8 例）全部因此整档丢空。
    # 新逻辑：先查 PSW，确认脱网就拉回强信号重注册，然后重测同一电平。
    _iv_logs = []
    _iv = _SensScpi(knee=-124.0, inv_rels=(2, 3), psw_on_at=2)
    _ri = measure_sensitivity(_iv, dict(cfg, bler_timeout="3"), {"sensitivity"},
                              band="OB1", bw="B100", theory_seed=seed12,
                              log=_iv_logs.append)
    assert _ri["result_epre"] is not None, ("首点兜底失效，该档仍为空",
                                            _ri["result_epre"])
    assert abs(_ri["result_epre"] + 124.0) <= 0.11, _ri["result_epre"]
    assert any("无统计块且 UE 已脱网" in x and "不丢整档" in x for x in _iv_logs), \
        _iv_logs[-8:]
    # 恢复后必须从强信号重新接入再重测，不能在失步电平上硬测
    _lv_after = [lv for lv in _iv.levels]
    assert -85.0 in _lv_after[2:6], _lv_after[:8]
    # 【在网但未连接】首点 INV 且 PSW=ATT（EPS 已附着、RRC 未连接）：真机
    # 2026-11-30 18:46 那轮 B38/B39/B40/B41 共 6 档属此类（同一信道切 Pmin、
    # 重设 TPC 后立刻正常）。旧逻辑只处理「脱网」，ATT 直接 break → 整档永久
    # 空值；新逻辑补发 CALL:PSW:ACT CONN 升 CEST，然后原电平重测该点。
    _att_logs = []
    _att = _SensScpi(knee=-124.0, inv_rels=(2, 3), allow_act_conn=True)
    _ratt = measure_sensitivity(_att, dict(cfg, bler_timeout="3"), {"sensitivity"},
                                band="OB1", bw="B100", theory_seed=seed12,
                                log=_att_logs.append)
    assert _att.act_conn_cmds >= 1, ("ATT 未升级连接态", _att_logs[-6:])
    assert any("仅在网未连接" in x and "升连接态" in x for x in _att_logs), _att_logs[-6:]
    assert _ratt["result_epre"] is not None and \
        abs(_ratt["result_epre"] + 124.0) <= 0.11, _ratt["result_epre"]
    # 1dB 退回重降（2026-11-25 真机 085027.log 组合1 早停 2.7dB 根因修复）：
    # coarse 5dB 首个 FAIL 点无统计（UE 被大步跳进失步区）→ 退回上一有效 PASS
    # 改 1dB 步进重降 → UE 始终保持有效统计 → 在 knee 处有效 FAIL 后二分，
    # 探准真实拐点 -124.0（不再塌缩在粗扫点）。
    _iw = _SensScpi(knee=-124.0, invalid_below=-125.5)
    _iw_logs = []
    _rw = measure_sensitivity(_iw, dict(cfg, bler_timeout="3"), {"sensitivity"},
                              band="OB1", bw="B100", theory_seed=seed12,
                              log=_iw_logs.append)
    assert _rw["result_epre"] is not None and abs(_rw["result_epre"] + 124.0) <= 0.11, \
        _rw["result_epre"]
    assert any(r["invalid"] for r in _rw["table"]), _rw["table"][-3:]
    assert min(r["level"] for r in _rw["table"]) >= -126.09, _rw["table"][:3]
    assert any("退回上一有效电平" in x and "1.0dB 步进重降" in x for x in _iw_logs), \
        _iw_logs[-6:]
    # 有效 FAIL 点 + PSW=ON（UE 真掉线）：立即停止二分并标记 dropped，不把
    # 它当弱边界反复探测；结果保留上一有效 PASS 点（-121.08）。
    _dw = _SensScpi(knee=-124.0, psw_on_at=2)
    _rd_logs = []
    _rd = measure_sensitivity(_dw, dict(cfg, bler_timeout="3"), {"sensitivity"},
                              band="OB1", bw="B100", theory_seed=seed12,
                              log=_rd_logs.append)  # 带 log：验证掉线日志格式化不崩
    assert any("UE 已脱网" in x and "判定掉线" in x for x in _rd_logs), _rd_logs[-5:]
    assert _rd["table"][-1].get("dropped") is True, _rd["table"][-3:]
    assert _rd["result_epre"] is not None and abs(_rd["result_epre"] + 121.08) <= 0.2, \
        _rd["result_epre"]
    assert len(_rd["table"]) < len(_rw["table"]), (len(_rd["table"]), len(_rw["table"]))
    # 修正回归（真机 145949.log）：深 FAIL（TPut=0%）但 PSW=ATT（UE 仍在网，
    # 极弱信号收不到 PDCCH）→ 绝不判掉线，继续二分探准拐点 -124.0。
    _wo_logs = []
    _ro = measure_sensitivity(_SensScpi(knee=-124.0),
                              dict(cfg, bler_timeout="3"), {"sensitivity"},
                              band="OB1", bw="B100", theory_seed=seed12,
                              log=_wo_logs.append)
    assert not any(r.get("dropped") for r in _ro["table"]), _ro["table"][-3:]
    assert any("但 UE 仍在网" in x for x in _wo_logs), _wo_logs[-6:]
    assert _ro["result_epre"] is not None and abs(_ro["result_epre"] + 124.0) <= 0.11, \
        _ro["result_epre"]
    # 单点无统计块但重测恢复 → 该点判 PASS，结果仍探到 knee。
    _fl = _SensScpi(knee=-124.0, flaky_q=2)  # 第2次 REL?=首个扫描点首测
    _rf = measure_sensitivity(_fl, dict(cfg, bler_timeout="3"), {"sensitivity"},
                              band="OB1", bw="B100", theory_seed=seed12)
    assert _rf["result_epre"] is not None and abs(_rf["result_epre"] + 124.0) <= 0.11, \
        _rf["result_epre"]
    # 重测后该点恢复有效统计（INIT 次数比扫描点数多 1 次重测）
    assert _fl.inits > len(_rf["table"]), (_fl.inits, len(_rf["table"]))
    assert all(r["sample_ok"] for r in _rf["table"]), _rf["table"][:2]
    # 扫描收尾流程（用户确认 + 真机 151333.log）：先拉回强信号，纯灵敏度不切 RMC，
    # 含 TX 指标才切 RMC；杜绝在弱信号下切 STYP 把在网 UE 搞掉线→重建小区白耗 15s。
    class _TailCmd(_SensScpi):
        def __init__(self, *a, **kw):
            super().__init__(*a, **kw)
            self.cmds = []
        def write(self, cmd):
            self.cmds.append(cmd)
            super().write(cmd)
    _tl = _TailCmd(knee=-124.0)
    measure_sensitivity(_tl, dict(cfg, bler_timeout="3"), {"sensitivity"},
                        band="OB5", bw="B014", theory_seed=seed12)
    _idx_tail = max(i for i, c in enumerate(_tl.cmds) if "RSEPre:LEVel -85.0" in c)
    # 收尾拉强信号后不得再有 STYP/RMC 配置（纯灵敏度场景）
    assert not any("STYP RMC" in c or "RMC:UL" in c
                   for c in _tl.cmds[_idx_tail + 1:]), _tl.cmds[_idx_tail + 1:]
    assert _tl.levels[-1] == -85.0, _tl.levels[-3:]
    _tltx = _TailCmd(knee=-124.0)
    measure_sensitivity(_tltx, dict(cfg, bler_timeout="3"),
                        {"sensitivity", "maxpower"},
                        band="OB5", bw="B014", theory_seed=seed12)
    _idx_tailtx = max(i for i, c in enumerate(_tltx.cmds) if "RSEPre:LEVel -85.0" in c)
    assert any("STYP RMC" in c for c in _tltx.cmds[_idx_tailtx + 1:]), \
        "含 TX 指标时收尾应切回 RMC"
    # 二分精扫精度 + 极端偏差兜底：理论种子 -124，实测 knee 偏离 ±8dB 仍要探准
    for _knee in (-116.0, -132.0, -134.5):
        _s2 = _SensScpi(knee=_knee)
        _r2 = measure_sensitivity(_s2, dict(cfg, bler_timeout="3"), {"sensitivity"},
                                  band="OB1", bw="B100", theory_seed=seed12)
        assert abs(_r2["result_epre"] - _knee) <= 0.11, (_knee, _r2["result_epre"])
    # warmup 策略（2026-11-27）：同档热点续扫跳过预同步，省一次 600 子帧 INIT；
    # Pmin 是否跟随由 sens_skip_warmup_low 控制；切档后首次测量始终 warmup。
    _w_low = _SensScpi(knee=-125.0)
    measure_sensitivity(_w_low, dict(cfg, bler_timeout="3"), {"sensitivity"},
                        band="OB1", bw="B100", hotspot=-124.8, power_mode="low")
    _w_off = _SensScpi(knee=-125.0)
    measure_sensitivity(_w_off, dict(cfg, bler_timeout="3", sens_skip_warmup_low="0"),
                        {"sensitivity"}, band="OB1", bw="B100",
                        hotspot=-124.8, power_mode="low")
    _w_first = _SensScpi(knee=-125.0)
    measure_sensitivity(_w_first, dict(cfg, bler_timeout="3"), {"sensitivity"},
                        band="OB1", bw="B100", hotspot=-124.8, power_mode="low",
                        force_warmup=True)
    assert _w_low.inits == _w_off.inits - 1, \
        "sens_skip_warmup_low=0 时 Pmin 应多做一次 warmup（%d vs %d）" % (
            _w_low.inits, _w_off.inits)
    assert _w_first.inits == _w_off.inits, "force_warmup=True 应始终 warmup"
    assert _w_low.levels and _w_low.levels[0] > -123.0, \
        "同档热点续扫应从热点+margin 起步（不是 -85 全窗）"
    # --- TX/RX 分模块 + 灵敏度功率档 + 动态列 ---
    assert TX_METRIC_KEYS == ["maxpower", "aclr", "evm", "freqerr"]
    assert RX_METRIC_KEYS == ["sensitivity"]
    # 功率档命令：high=MAXPower；low 有值=CLOop+CLTPower；low 空=MINPower
    hi_cmd, hi_desc = build_sens_power_cmd(cfg, "high", -10.0)
    lo_cmd, lo_desc = build_sens_power_cmd(cfg, "low", -10.0)
    lo_min_cmd, lo_min_desc = build_sens_power_cmd(cfg, "low", None)
    assert hi_cmd == ["CONF:LTE:SIGN:UL:TPC:SET MAXPower"], hi_cmd
    assert any("CLTPower -10.0" in c for c in lo_cmd) and \
        any("SET CLOop" in c for c in lo_cmd), lo_cmd
    assert lo_min_cmd == ["CONF:LTE:SIGN:UL:TPC:SET MINPower"], lo_min_cmd
    assert "MAXPower" in hi_desc and "CLOop" in lo_desc and "MINPower" in lo_min_desc
    # 动态列：只勾灵敏度（无 TX 指标）→ 电压/电流列隐藏，UL RB+sens Limit 在灵敏度之前；
    # both → Sens@Pmax/Sens@Pmin + Desense
    only_sens = {"maxpower": False, "aclr": False, "evm": False,
                 "freqerr": False, "sensitivity": True}
    h_sens = wide_headers(only_sens, "high", True)
    # 只勾 RX → 信道列显示 DL，其后紧跟 DL 频率列
    assert h_sens == ["Band", "BW", "DL Channel", "DL Frequency\n(MHz)",
                      "LCRB @ RBstart",
                      "Sens limit\n(dBm)", "Sens@Pmax\n(dBm)"], h_sens
    h_both = wide_headers(only_sens, "both", True)
    assert h_both[-5:] == ["LCRB @ RBstart", "Sens limit\n(dBm)",
                           "Sens@Pmax\n(dBm)", "Sens@Pmin\n(dBm)", "Desense\n(dB)"], h_both
    h_low = wide_headers(only_sens, "low", True)
    assert h_low[-1] == "Sens@Pmin\n(dBm)" and len(h_low) == len(h_sens), h_low
    # 电源关闭时 Voltage/Current 列消失；勾了 TX 指标时仍显示
    h_nopower = wide_headers(only_sens, "high", False)
    assert "Voltage\n(V)" not in h_nopower and "Current@Pmax\n(mA)" not in h_nopower
    h_tx = wide_headers(dict(only_sens, maxpower=True), "high", True)
    assert "Voltage\n(V)" in h_tx and "Current@Pmax\n(mA)" in h_tx
    # 行与动态表头对齐 + 双灵敏度列 + Desense 取值
    d2 = dict(demo_measurement(dict(cfg, metrics=only_sens)))
    d2["sensitivity_low"] = {"result": round(-125.8 + full_cell_bw_offset_db("B100"), 2)}
    wide_both = make_wide_row("B1 / 10MHz / 低(CH50)", d2, metrics=only_sens,
                              sens_power_mode="both", psu_enable=True)
    assert len(wide_both) == len(h_both), (len(wide_both), len(h_both))
    assert wide_both[-3] != wide_both[-2]  # 大/小功率两值不同
    # Desense = 大功率灵敏度 - 小功率灵敏度
    assert abs(float(wide_both[-1]) -
               (float(wide_both[-3]) - float(wide_both[-2]))) <= 0.11, wide_both
    # 连接后复位命令：仪表 *RST/*CLS；电源不再复位（避免 UE 断电重新枚举 COM 口）
    assert build_reset_commands("cmw") == ["*RST", "*CLS"]
    assert build_reset_commands("psu") == []
    assert build_reset_commands("other") == ["*RST", "*CLS"]
    # 电源命令：E36312A 用 (@n)，E3631A 用 APPL/OUTP，不能混用
    pv = build_psu_voltage_commands(dict(cfg, psu_enable=True, psu_voltage="3.8", psu_channel="P6V"))
    assert "SOUR:VOLT 3.8000,(@1)" in pv and "OUTP ON,(@1)" in pv
    pv31 = build_psu_voltage_commands(
        dict(cfg, psu_model="E3631A", psu_enable=True, psu_voltage="3.8", psu_channel="P6V"))
    assert pv31 == ["APPL P6V,3.8000,MAX", "OUTP ON"], pv31
    pv31n = build_psu_voltage_commands(
        dict(cfg, psu_model="E3631A", psu_enable=True, psu_voltage="12", psu_channel="N25V"))
    assert pv31n == ["APPL N25V,-12.0000,MAX", "OUTP ON"], pv31n
    # 电压上限按手册「编程范围」（额定 +3% 余量），两代口径一致
    assert psu_volt_range("E3631A", "P6V")[1] == 6.18
    assert psu_volt_range("E3631A", "P25V")[1] == 25.75
    assert psu_volt_range("E3631A", "N25V")[1] == 25.75
    assert psu_volt_range("E36312A", "P6V")[1] == 6.18
    assert psu_volt_range("E36312A", "N25V")[1] == 25.75
    assert psu_volt_range("66300系列", "OUT1")[1] == 15.0
    assert psu_volt_range("66300系列", "OUT2")[1] == 12.0
    assert psu_volt_range("未知型号", "P6V")[1] == 6.18, "未知型号回落 E36312A"
    # 66300 系列：VOLT/CURR/OUTP，辅助输出加 2 后缀；读回 MEAS:CURR?(2) 无通道名
    pv66 = build_psu_voltage_commands(
        dict(cfg, psu_model="66300系列", psu_enable=True, psu_voltage="3.8", psu_channel="OUT1"))
    assert pv66 == ["VOLT 3.8000", "CURR 3.0712", "OUTP ON"], pv66
    pv662 = build_psu_voltage_commands(
        dict(cfg, psu_model="66300系列", psu_enable=True, psu_voltage="3.8", psu_channel="OUT2"))
    assert pv662 == ["VOLT2 3.8000", "CURR2 1.52", "OUTP2 ON"], pv662
    assert psu_channels("66300系列") == ("OUT1", "OUT2")
    assert psu_channels("E36312A") == ("P6V", "P25V", "N25V")
    assert psu_volt_range("66300系列", "OUT1")[1] == 15.0
    assert psu_volt_range("66300系列", "OUT2")[1] == 12.0
    assert psu_measure_commands({"psu_model": "66300系列"}, "OUT1") == ("MEAS:CURR?", "MEAS:VOLT?")
    assert psu_measure_commands({"psu_model": "66300系列"}, "OUT2") == ("MEAS:CURR2?", "MEAS:VOLT2?")
    assert psu_measure_commands({"psu_model": "E36312A"}, "P6V") == (
        "MEAS:CURR? P6V", "MEAS:VOLT? P6V")
    assert PSU_MODELS == ("E36312A", "E3631A", "66300系列")
    # 接口能力：只支持 GPIB 的型号，下拉里不能有 LAN（E3631A / 66300系列含 66311B）
    assert link_modes_for("psu", "E36312A") == ("LAN", "GPIB")
    assert link_modes_for("psu", "E3631A") == ("GPIB",)
    assert link_modes_for("psu", "66300系列") == ("GPIB",)
    assert link_modes_for("psu", "未知型号") == LINK_MODES
    assert link_modes_for("cmw") == ("LAN", "GPIB"), "仪表下拉维持 LAN/GPIB"
    # PSU 断线自动重连：快照失败 → 自动重建 socket → 恢复采集（30s 节流）
    class _FakePsu:
        def __init__(self):
            self.connected = True
            self.timeout = 10.0
            self.n_conn = 0
            self.broken = True      # True = query 抛 ConnectionResetError

        def connect(self):
            self.n_conn += 1
            self.connected = True
            self.broken = False     # 重连后恢复
            return "FAKE PSU,SN001"

        def write(self, cmd):
            assert cmd == "SYST:REM"

        def query(self, cmd):
            if self.broken:
                raise ConnectionResetError("socket closed")
            return "+0.512"         # A → ×1000 = 512 mA
    _cfg_psu = {"psu_enable": True, "psu_model": "E36312A",
                "psu_channel": "P6V", "psu_samples": 1, "psu_readv": False}
    psu_reconnect_reset()
    _f = _FakePsu()
    _rc = []
    # ① 断线状态：首查失败 → 自动重连成功 → 快照恢复，返回有效电流
    _snap = read_psu_snapshot(_f, _cfg_psu, on_reconnect=lambda: _rc.append(1))
    assert _snap is not None and abs(_snap["current"] - 512.0) < 1e-6
    assert _f.n_conn == 1 and len(_rc) == 1, "断线后应重连一次并触发回调"
    # ② 重连成功后再次快照：不再触发重连（socket 已恢复，直接出数）
    _snap2 = read_psu_snapshot(_f, _cfg_psu)
    assert _snap2 is not None and _f.n_conn == 1
    # ③ 节流：30s 内第二次断线重连被跳过 → 快照返回 None，但不丢弃对象
    _f.broken = True
    assert read_psu_snapshot(_f, _cfg_psu) is None
    assert _f.n_conn == 1, "30s 节流内不得重复重连"
    # ④ 节流窗口放过（模拟时间流逝）后可再次重连
    _PSU_RECONNECT["last"] = 0.0
    _snap3 = read_psu_snapshot(_f, _cfg_psu)
    assert _snap3 is not None and _f.n_conn == 2 and not _f.broken
    # ⑤ 电源对象为 None（初始就没连上）：直接 None，不抛异常
    psu_reconnect_reset()
    assert read_psu_snapshot(None, _cfg_psu) is None
    psu_reconnect_reset()
    # 结果行
    d = demo_measurement(dict(cfg, metrics={k: True for k in METRIC_KEYS}))
    rows = make_rows(d, {"evm_lim": "17.5", "aclr_lim": "30", "freq_lim": "100"})
    assert len(rows) >= 12
    assert any(r[1] == "Power (TX)" for r in rows)
    assert "current" not in METRIC_KEYS  # 电流改为默认记录，不再是勾选项
    assert any(r[1] == "灵敏度 (Full Cell BW)" for r in rows)
    # Full Cell BW 换算：10MHz 偏置 10log10(600)=27.78dB；-110 RS EPRE -> -82.22dBm
    assert abs(full_cell_bw_offset_db("B100") - 27.78) < 0.02
    assert abs(epre_to_fullbw(-110.0, "B100") - (-82.22)) < 0.02
    assert abs(epre_to_fullbw(-124.8, "B100") - (-97.02)) < 0.02
    assert abs(full_cell_bw_offset_db("B014") - 18.57) < 0.02  # 12*6=72
    # 界面显示名 / 内部 SCPI 键映射
    assert band_label("OB1") == "B1" and band_label("OB111") == "B111"
    assert bw_label("B014") == "1.4MHz" and bw_label("B100") == "10MHz"
    assert bw_label("B030") == "3MHz" and bw_label("B200") == "20MHz"
    assert bw_code(1.4) == "B014" and bw_code(10) == "B100"
    assert combo_display("OB1", "B100") == "B1 / 10MHz"
    # 上行 EARFCN 显式推算（B20 收发间隔 41 MHz，上下行基准点不同）
    assert ul_earfcn_from_dl("OB20", 6225) == 24225     # DL 798.5 → UL 839.5
    assert ul_earfcn_from_dl("OB20", 6300) == 24300     # 停靠信道
    assert ul_earfcn_from_dl("OB1", 75) == 18075        # DL 2117.5 → UL 1927.5
    assert ul_earfcn_from_dl("OB20", None) is None
    assert (build_ul_chan_cmd("OB20", 6225)
            == "CONF:LTE:SIGN:RFSettings:PCC:CHANnel:UL 24225")
    # 数据全部来自本目录 specs\LTE\bands.json（不再依赖任何外部路径）
    assert len(ALL_BANDS) >= 60, len(ALL_BANDS)
    assert sum(len(v) for v in channel_table().values()) >= 200
    _src = channel_table_source()
    assert ("bands.json" in _src or "lte_channels" in _src), _src
    assert ("LTE" + "&NR") not in _src, _src
    assert os.path.isfile(LOCAL_BANDS_JSON), LOCAL_BANDS_JSON
    assert band_supported_bws("OB1") == ["B050", "B100", "B150", "B200"]
    # 勾选频段的默认带宽：只勾 10MHz；不支持 10MHz 的频段取最接近的支持带宽
    assert default_bw_for_band("OB1") == "B100"
    assert default_bw_for_band("OB2") == "B100"
    assert default_bw_for_band("OB31") == "B050"    # 1.4/3/5MHz → 5MHz
    assert default_bw_for_band("OB106") == "B030"   # 1.4/3MHz → 3MHz
    assert all(default_bw_for_band(b) in band_supported_bws(b)
               for b in ALL_BANDS if band_supported_bws(b))
    # 频段×带宽低/中/高信道（本地 R19 快照，按带宽内缩 B/2）
    ch = band_channels("OB1", "B100")
    assert ch == [("低", 50), ("中", 300), ("高", 550)], ch
    assert band_channels("OB1", "B014") == []          # B1 不支持 1.4MHz → 跳过
    assert band_channels("OB12", "B100")[0][1] == 5060
    assert band_channels("OB22", "B200")[-1][1] == 7300
    assert band_channels("OB6", "B100") == [("低", 2700)]  # 窄频段三点重合 → 去重
    assert "CONF:LTE:SIGN:RFS:CHAN:DL 300" == build_channel_cmd(cfg, 300)
    # 每个频段独立带宽：旧全局 bws 只迁移给旧 bands，不扩散到其它频段
    nb = normalize_band_bws({"bands": ["OB1", "OB2"], "bws": ["B100"],
                             "band_bws": {}})
    assert nb["OB1"] == ["B100"] and nb["OB2"] == ["B100"], nb
    assert nb["OB6"] == [], nb
    # 不支持的带宽在规范化时被过滤（B1 不支持 1.4MHz）
    nb2 = normalize_band_bws({"band_bws": {"OB1": ["B014", "B100"]}})
    assert nb2["OB1"] == ["B100"], nb2
    # 测试项 = 各频段自己的带宽，B1 只测 10MHz、B2 测 1.4/20MHz，无笛卡尔积
    sel = {"OB1": ["B100"], "OB2": ["B014", "B200"]}
    cmb, _skp = build_combos(["OB1", "OB2"], sel)
    assert len(cmb) == 9, cmb
    assert ("OB1", "B100", "低", 50) in cmb
    assert all(c[1] == "B100" for c in cmb if c[0] == "OB1")
    assert all(c[1] in ("B014", "B200") for c in cmb if c[0] == "OB2")
    assert not any(c[0] == "OB1" and c[1] == "B014" for c in cmb)
    assert "B1: 10MHz" in band_bws_summary(["OB1", "OB2"], sel), \
        band_bws_summary(["OB1", "OB2"], sel)
    # 「最小带宽」批量按钮：按带宽数值取最小，不是默认 10MHz
    assert min_bw_for_band("OB1") == "B050", min_bw_for_band("OB1")
    assert min_bw_for_band("OB2") == "B014", min_bw_for_band("OB2")
    assert min_bw_for_band("OB999") is None

    class _FakeVar(object):
        def __init__(self, v=False):
            self.v = v
        def get(self):
            return self.v
        def set(self, v):
            self.v = v

    _fake = App.__new__(App)
    _picked = ("OB1", "OB2")
    _fake.band_vars = {b: _FakeVar(b in _picked) for b in ALL_BANDS}
    _fake.band_bw_vars = {b: {w: _FakeVar(w == "B100") for w in BW_CHOICES}
                          for b in ALL_BANDS}
    _fake._refresh_band_bw_summary = lambda: None
    _fake._set_status = lambda msg: None
    _fake._on_metrics_change = lambda: None
    App._bulk_band_bws_min(_fake)
    for _b in _picked:
        _m = min_bw_for_band(_b)
        assert _fake.band_bw_vars[_b][_m].get(), (_b, _m)
        assert sum(v.get() for v in _fake.band_bw_vars[_b].values()) == 1
    assert _fake.band_bw_vars["OB6"]["B100"].get()  # 未勾选频段保持原样
    # 全信道扫描：B1/10MHz 合法 DL EARFCN = 50..550（501 个），首尾与三点表一致
    _all = all_band_channels("OB1", "B100")
    assert len(_all) == 501 and _all[0] == ("全", 50) and _all[-1] == ("全", 550), \
        (_all[:3], _all[-3:], len(_all))
    _cmb_full, _skp_full = build_combos(["OB1"], {"OB1": ["B100"]}, full_scan=True)
    assert len(_cmb_full) == 501 and _cmb_full[0][3] == 50 and _cmb_full[-1][3] == 550
    # 自定义信道范围：按首末取合法 EARFCN，优先级高于全信道
    assert METRIC_LABELS["sensitivity"] == "灵敏度"
    assert len(range_channels("OB1", "B100", 100, 200)) == 101
    assert range_channels("OB1", "B100", 100, 200)[0] == ("范围", 100)
    assert range_channels("OB1", "B100", 200, 100)[-1][1] == 200  # 首末颠倒自动交换
    assert all(50 <= ch <= 550 for _p, ch in range_channels("OB1", "B100", 0, 999))
    _nr = normalize_channel_ranges(
        {"OB1": {"B100": ["100", "200"]}, "OB2": {"B014": [300, 100]}})
    assert _nr == {"OB1": {"B100": [100, 200]}, "OB2": {"B014": [100, 300]}}, _nr
    assert normalize_channel_ranges({"OB1": {"B100": [1, 2, 3]}}) == {}
    _rr = {"OB1": {"B100": [100, 120]}}
    _cmb_range, _ = build_combos(["OB1"], {"OB1": ["B100"]},
                                 full_scan=True, channel_ranges=_rr)
    assert len(_cmb_range) == 21 and _cmb_range[0][2] == "范围", _cmb_range[:3]
    assert band_points_count("OB1", "B100", True, _rr) == 21
    # 界面「N 测试点」必须与 build_combos 同口径：全信道开启后不能仍按 3 点算
    assert band_points_count("OB1", "B100") == 3
    assert band_points_count("OB1", "B100", True) == 501
    assert band_points_count("OB1", "B100", True) == len(_cmb_full)
    assert CONFIG_DEFAULTS["full_scan"] is False
    # 测试信道（TX/RX 公共）三选一：三个界面变量恰有一个为真；
    # 灵敏度是 RX 独立指标，切换信道集不得改动它
    _fake.metric_vars = {"sensitivity": _FakeVar(False)}
    _fake.three_scan_var, _fake.full_scan_var, _fake.range_scan_var = (
        _FakeVar(False), _FakeVar(False), _FakeVar(False))
    for _m in ("three", "full", "range"):
        App._set_channel_mode(_fake, _m)
        _on = {"three": _fake.three_scan_var, "full": _fake.full_scan_var,
               "range": _fake.range_scan_var}
        assert sum(v.get() for v in _on.values()) == 1 and _on[_m].get(), _m
        assert not _fake.metric_vars["sensitivity"].get(), _m  # 灵敏度不受影响
    _fake.metric_vars["sensitivity"].set(True)
    App._set_channel_mode(_fake, "three")
    assert _fake.metric_vars["sensitivity"].get()  # 已勾选灵敏度保持原样
    # 宽表：一行一个组合，指标按列（UL RB+sens_limit 已移到 TX 指标后、灵敏度前）
    _metrics_all = {"sensitivity": True, "maxpower": True, "aclr": True, "evm": True,
                   "freqerr": True, "psu_enable": True}
    wide = make_wide_row("B1 / 10MHz / 中(CH300)", d,
                         {"evm_lim": "17.5", "aclr_lim": "30", "freq_lim": "100"},
                         metrics=_metrics_all)
    hdr_all = wide_headers(_metrics_all)
    assert len(wide) == len(hdr_all)
    # 单元格标红列对齐：prefix 必须与 wide_headers 组合列数严格一致。
    # 2026-12-04 bug：少算 Frequency 列 → Power(20.67<30) 和
    # UTRA2-R(49.33>17.5) 被误标红。用真实档位的合成行回归。
    _fail_cfg = {"metrics": dict(_metrics_all), "evm_lim": "17.5",
                 "aclr_lim": "30", "freq_lim": "100", "psu_enable": True}
    _fh = wide_headers(_metrics_all, "high", True, ["high"])
    _fi = {h.replace("\n", " "): i for i, h in enumerate(_fh)}
    _fw = [""] * len(_fh)
    for _name, _val in (("Band", "B5"), ("BW", "1.4MHz"),
                        ("UL Channel", "CH20407"), ("UL Frequency (MHz)", 824.7),
                        ("Voltage (V)", 3.8), ("Current@Pmax (mA)", 341.6),
                        ("Power@Pmax (dBm)", 20.67),
                        ("E-UTRA1-L@Pmax (dB)", 44.55),
                        ("E-UTRA1-R@Pmax (dB)", 45.25),
                        ("UTRA1-L@Pmax (dB)", 45.32),
                        ("UTRA1-R@Pmax (dB)", 45.65),
                        ("UTRA2-L@Pmax (dB)", 49.66),
                        ("UTRA2-R@Pmax (dB)", 49.33),
                        ("EVM RMS@Pmax (%)", 1.3),
                        ("Freq Error@Pmax (Hz)", 12)):
        if _name in _fi:
            _fw[_fi[_name]] = _val
    _ff = _build_fail_flags(_fw, "B5", _fail_cfg, power_modes=["high"])
    assert not _ff[_fi["Power@Pmax (dBm)"]], "Power 不该被 ACLR 限值误标红"
    assert not _ff[_fi["UTRA2-R@Pmax (dB)"]], "UTRA2-R 不该被 EVM 限值误标红"
    assert not _ff[_fi["EVM RMS@Pmax (%)"]], "合格 EVM 不该标红"
    # 真超限仍须标红：把 UTRA2-L 压到 25(<30) 与 EVM 抬到 20(>17.5)
    _fw[_fi["UTRA2-L@Pmax (dB)"]] = 25.0
    _fw[_fi["EVM RMS@Pmax (%)"]] = 20.0
    _ff2 = _build_fail_flags(_fw, "B5", _fail_cfg, power_modes=["high"])
    assert _ff2[_fi["UTRA2-L@Pmax (dB)"]], "ACLR 真超限必须标红"
    assert _ff2[_fi["EVM RMS@Pmax (%)"]], "EVM 真超限必须标红"
    # TX+RX 都勾 → 信道列并列 "UL / DL"（B1 中信道 DL 300 → UL 18300），
    # 频率列紧随其后并列 UL / DL 频率（1927.5 / 2120.0 MHz）
    assert wide[0] == "B1" and wide[1] == "10MHz"
    assert wide[2] == "CH18300 / CH300", wide[:4]
    assert wide[3] == "1950.0 / 2140.0", wide[:4]
    # 只勾 TX → 信道/频率列都显示上行（TX 测的是上行发射）
    _only_tx = {"maxpower": True, "aclr": True, "evm": True,
                "freqerr": True, "sensitivity": False}
    assert channel_header(_only_tx) == "UL Channel"
    assert channel_freq_header(_only_tx) == "UL Frequency\n(MHz)"
    _w_tx = make_wide_row("B20 / 15MHz / 低(CH6225)", d, None, metrics=_only_tx)
    assert _w_tx[2] == "CH24225", _w_tx[:4]           # DL 6225 → UL 24225，无 (低)
    assert _w_tx[3] == "839.5", _w_tx[:4]             # 上行 839.5 MHz
    # 只勾 RX → 信道/频率列都显示下行
    _only_rx = {"maxpower": False, "aclr": False, "evm": False,
                "freqerr": False, "sensitivity": True}
    assert channel_header(_only_rx) == "DL Channel"
    assert channel_freq_header(_only_rx) == "DL Frequency\n(MHz)"
    _w_rx = make_wide_row("B20 / 15MHz / 低(CH6225)", d, None, metrics=_only_rx)
    assert _w_rx[2] == "CH6225", _w_rx[:4]
    assert "低" not in _w_rx[2] and "(" not in _w_rx[2], "信道列不再带低/中/高"
    # ACLR 必须"一组一档"：Pmax 的 6 个邻道列全部排完，才轮到 Pmin 的 6 个。
    # 旧实现按列外扩档位（E-UTRA1-L@Pmax, E-UTRA1-L@Pmin, E-UTRA1-R@Pmax…），
    # 同档指标被切碎。
    _acl = [c[0] for c in active_columns({"aclr": True}, "high", True,
                                         ["high", "low"])
            if c[0].startswith("aclr")]
    assert len(_acl) == 12, _acl
    assert _acl == ([k for k in _acl if k.endswith("_high")] +
                    [k for k in _acl if k.endswith("_low")]), \
        "ACLR 必须按功率档成组排列：%s" % _acl
    assert _w_rx[3] == "798.5", _w_rx[:4]             # 下行 798.5 MHz
    # UL RB + sens_limit 已移到 TX 指标之后，按表头名称定位
    assert wide[hdr_all.index("LCRB @ RBstart")] == "50@0"
    assert wide[hdr_all.index("Sens limit\n(dBm)")] == "-96.3"
    # 界面表头：场景标注与单位同行（共 2 行）；内部列名/导出不受影响
    assert header_display("Power@Pmax\n(dBm)") == "Power\n@Pmax (dBm)"
    assert header_display("Current@Pmin\n(mA)") == "Current\n@Pmin (mA)"
    assert header_display("Sens@Pmax\n(dBm)") == "Sens\n@Pmax (dBm)"
    assert header_display("Power@Pmax") == "Power\n@Pmax"
    # 本身含 @ 的普通列名不误伤
    assert header_display("LCRB @ RBstart") == "LCRB @ RBstart"
    assert header_display("Sens limit\n(dBm)") == "Sens limit\n(dBm)"
    assert all(header_display(h) == h for h in ("Band", "BW", "DL Channel"))
    hdr = wide_headers(_metrics_all)
    # TX+RX 都勾 → 信道列 "UL/DL Channel"，频率列 "UL/DL Frequency"
    assert hdr[:6] == ["Band", "BW", "UL/DL Channel", "UL/DL Frequency\n(MHz)",
                       "Voltage\n(V)", "Current@Pmax\n(mA)"], hdr[:6]
    assert "LCRB @ RBstart" in hdr and "Sens limit\n(dBm)" in hdr and "Sens@Pmax\n(dBm)" in hdr
    assert "Power(W)" not in hdr and "EVM Peak(%)" not in hdr
    assert "22.8" in wide[hdr.index("Power@Pmax\n(dBm)")]  # 按表头定位，不写死列号
    # 公用测试场景：Pmin 单档 TX 列名带 @Pmin；both 双档 TX 列成对出现且行对齐
    h_pmin = wide_headers(_metrics_all, "low", True)
    assert "Power@Pmin\n(dBm)" in h_pmin and "Power@Pmax\n(dBm)" not in h_pmin, h_pmin
    h_both_tx = wide_headers(_metrics_all, "both", True)
    assert "Power@Pmax\n(dBm)" in h_both_tx and "Power@Pmin\n(dBm)" in h_both_tx
    assert "EVM RMS@Pmax\n(%)" in h_both_tx and "EVM RMS@Pmin\n(%)" in h_both_tx
    wide_both_tx = make_wide_row("B1 / 10MHz / 中(CH300)", d,
                                 {"evm_lim": "17.5", "aclr_lim": "30", "freq_lim": "100"},
                                 metrics=_metrics_all, sens_power_mode="both")
    assert len(wide_both_tx) == len(h_both_tx), (len(wide_both_tx), len(h_both_tx))
    assert wide_both_tx[h_both_tx.index("Power@Pmax\n(dBm)")] == \
           wide[hdr.index("Power@Pmax\n(dBm)")], "Pmax 档 TX 值应与单档一致"
    # both 场景若缺 Pmin 档实测数据（mod_avg_low），@Pmin 列必须留空，
    # 不得回退复制 Pmax 的数值冒充（否则两列看起来一样，实际只测了一档）
    assert wide_both_tx[h_both_tx.index("Power@Pmin\n(dBm)")] == "", \
        wide_both_tx[h_both_tx.index("Power@Pmin\n(dBm)")]
    assert wide_both_tx[h_both_tx.index("EVM RMS@Pmin\n(%)")] == ""
    # 真有 Pmin 档数据时两列各自独立取值
    _d_lo = dict(d)
    _d_lo["mod_avg_low"] = list(d["mod_avg"])
    _d_lo["aclr_low"] = list(d["aclr"])
    _d_lo["mod_avg_low"][17] = 5.1
    _w_lo = make_wide_row("B1 / 10MHz / 中(CH300)", _d_lo, None,
                          metrics=_metrics_all, sens_power_mode="both")
    assert _w_lo[h_both_tx.index("Power@Pmax\n(dBm)")] == "22.80", _w_lo
    assert _w_lo[h_both_tx.index("Power@Pmin\n(dBm)")] == "5.10", _w_lo
    # 测过但 TX 无效（Reliability=3 + NCAP）必须在报告里显式标「无效」，
    # 不能像旧实现那样留空让人误当合格值；未测过的档仍留空（上面已断言）
    _d_bad = dict(d)
    _d_bad["_tx_by_mode"] = {
        "low": {"mod_avg": [], "aclr": [], "valid": False,
                "reliability": "3", "ncap_ratio": 0.54},
    }
    _w_bad = make_wide_row("B1 / 10MHz / 中(CH300)", _d_bad, None,
                           metrics=_metrics_all, sens_power_mode="both")
    assert _w_bad[h_both_tx.index("Power@Pmin\n(dBm)")] == "无效(Rel3)", _w_bad
    assert _w_bad[h_both_tx.index("EVM RMS@Pmin\n(%)")] == "无效(Rel3)", _w_bad
    assert _w_bad[h_both_tx.index("Power@Pmax\n(dBm)")] == "22.80", _w_bad
    assert xlsx_highlight_kind("Power@Pmin", "无效(Rel3)") == "empty"
    # CLOOP（custom 单档闭环功率）电流：采集端把该档电流存在 psu/psu_high，
    # 但没有补测块 → _psu_by_mode 为空。make_wide_row 必须回退取 psu 的电流，
    # 否则报告 Current 列空白（2026-12-07 142529/135410 两份 log 实证 12/12 全空）。
    _d_cl = dict(d)
    _d_cl["psu"] = {"current": 95.5, "voltage": 5.0}
    _d_cl.pop("psu_high", None)
    _d_cl.pop("_psu_by_mode", None)
    _h_cl = wide_headers(_metrics_all, "custom:-20", True, ["custom:-20"])
    _w_cl = make_wide_row("B20 / 5MHz / 低(CH24175)", _d_cl, None,
                          metrics=_metrics_all, power_modes=["custom:-20"])
    assert len(_w_cl) == len(_h_cl)
    assert _w_cl[_h_cl.index("Current@-20dBm\n(mA)")] == "95.5", \
        (_w_cl, _h_cl)
    # 多档场景 custom 有专属快照时优先用它，不回退到 psu（那是首档电流）
    _d_cl2 = dict(_d_cl)
    _d_cl2["psu"] = {"current": 350.0, "voltage": 5.0}
    _d_cl2["_psu_by_mode"] = {"custom:-20": {"current": 95.2, "voltage": 5.0}}
    _h_cl2 = wide_headers(_metrics_all, "high", True, ["high", "custom:-20"])
    _w_cl2 = make_wide_row("B20 / 5MHz / 低(CH24175)", _d_cl2, None,
                           metrics=_metrics_all,
                           power_modes=["high", "custom:-20"])
    assert _w_cl2[_h_cl2.index("Current@-20dBm\n(mA)")] == "95.2", \
        (_w_cl2, _h_cl2)
    # MEV 结果有效性：全 INV 应判 valid=False（UE 未注册场景）
    class _FakeScpi:
        def __init__(self, resp):
            self.resp = resp
            self.writes = []
        def write(self, _cmd):
            self.writes.append(_cmd)
        def query(self, cmd, timeout=None, expect=None):
            if cmd.endswith("MEV:STAT?"):
                return "RDY"
            if "MOD:AVER?" in cmd:
                return self.resp[0]
            if "MOD:EXTR?" in cmd:
                return self.resp[0]
            if "ACLR?" in cmd:
                return self.resp[1]
            return ""
    # 自检时用 0 间隔、0 稳定、2 次重试，避免真实 sleep（真机默认 gap=1.0s / tpc_settle=4s）
    cfg_fast = dict(cfg, mev_retry="2", mev_retry_gap="0", tpc_settle="0")
    bad_scpi = _FakeScpi(("4," + ",".join(["INV"] * 29),
                          "4," + ",".join(["INV"] * 8)))
    bad = measure_tx(bad_scpi, cfg_fast, {"maxpower", "evm", "aclr"})
    assert bad["valid"] is False, bad["valid"]
    assert bad["reliability"] == 4, bad["reliability"]        # 首位 Reliability=Underdriven
    assert "Underdriven" in bad["reliability_text"]
    assert bad["diagnosis"] and "PUSCH" in bad["diagnosis"]
    assert bad["attempts"] == 3, bad["attempts"]              # 首次 + 2 次重试
    good_scpi = _FakeScpi((d["raw"]["mod_avg"], d["raw"]["aclr"]))
    good = measure_tx(good_scpi, cfg_fast, {"maxpower", "evm", "aclr"})
    assert good["valid"] is True, good["valid"]
    assert good["reliability"] == 0, good["reliability"]
    assert good["attempts"] == 1, good["attempts"]            # 有效即返回，不重试
    # 重试时重发 TPC MAXPower（2 次重试 → 2 条），而非仅重新 INIT
    assert bad_scpi.writes.count("CONF:LTE:SIGN:UL:TPC:SET MAXPower") == 2, \
        bad_scpi.writes
    # Pmin 场景重试必须重发 low 档功率命令（CLOop + CLTPower），不能回 Pmax
    low_bad_scpi = _FakeScpi((("4," + ",".join(["INV"] * 29)),
                              ("4," + ",".join(["INV"] * 8))))
    low_bad = measure_tx(low_bad_scpi, dict(cfg_fast, sens_low_power="-20"),
                         {"maxpower"}, power_mode="low")
    assert low_bad["valid"] is False
    assert low_bad_scpi.writes.count("CONF:LTE:SIGN:UPLink:TPC:CLTPower -20.0") == 2, \
        low_bad_scpi.writes
    assert "CONF:LTE:SIGN:UL:TPC:SET CLOop" in low_bad_scpi.writes
    assert "CONF:LTE:SIGN:UL:TPC:SET MAXPower" not in low_bad_scpi.writes
    # Rel=3 Overdriven 但关键字段有效 → 接受结果并标记，不重试/中止
    ov_scpi = _FakeScpi(("3," + d["raw"]["mod_avg"].split(",", 1)[1], d["raw"]["aclr"]))
    ov = measure_tx(ov_scpi, cfg_fast, {"maxpower", "evm", "aclr"})
    assert ov["valid"] is True and ov["reliability"] == 3, ov
    assert ov["overdriven_but_usable"] is True and ov["attempts"] == 1, ov
    # NCAP 大片无上行：诊断文案按场景区分，别再一律提示"初始化带宽不匹配"
    _ncap_resp = ("0," + ",".join(["NCAP"] * 20 + ["INV"] * 10),
                  "0," + ",".join(["NCAP"] * 8))
    _mislead = "请重新点【初始化仪表】"
    _ncap_def = measure_tx(_FakeScpi(_ncap_resp), cfg_fast, {"maxpower", "evm"})
    assert _mislead in _ncap_def["diagnosis"], _ncap_def["diagnosis"]
    _ncap_rmc = measure_tx(_FakeScpi(_ncap_resp), cfg_fast,
                           {"maxpower", "evm"}, context="rmc_restore")
    assert "UDCH→RMC" in _ncap_rmc["diagnosis"] and \
        _mislead not in _ncap_rmc["diagnosis"], _ncap_rmc["diagnosis"]
    _ncap_hot = measure_tx(_FakeScpi(_ncap_resp), cfg_fast,
                           {"maxpower", "evm"}, context="hotswitch")
    assert "热切" in _ncap_hot["diagnosis"] and \
        _mislead not in _ncap_hot["diagnosis"], _ncap_hot["diagnosis"]
    # Rel=3（Overdriven）+ NCAP：NCAP 占比在有效测量里同样是 54%（133751 对比
    # 134221 实证），绝不能据此提示"UE 没发射 / 重新初始化仪表"——真实原因是
    # 满功率上行打饱和，提示必须指向量程/衰减。
    _ncap_ov = ("3," + ",".join(["NCAP"] * 20 + ["INV"] * 10),
                "3," + ",".join(["NCAP"] * 8))
    _ov_diag = measure_tx(_FakeScpi(_ncap_ov), cfg_fast,
                          {"maxpower", "evm"})["diagnosis"]
    assert "Overdriven" in _ov_diag and _mislead not in _ov_diag, _ov_diag
    assert "UE 根本没有上行发射" not in _ov_diag, _ov_diag
    assert "衰减" in _ov_diag, _ov_diag
    # 热切+全 INV 才触发重建小区兜底；rmc_restore / 冷启动 / 有效结果不触发
    assert need_hotswitch_rebuild("hotswitch", _ncap_hot) is True
    assert need_hotswitch_rebuild("hotswitch", {"valid": True}) is False
    assert need_hotswitch_rebuild("hotswitch", None) is False
    assert need_hotswitch_rebuild("rmc_restore", _ncap_rmc) is False
    assert need_hotswitch_rebuild("", _ncap_def) is False
    # 成功路径重配：精确复刻 15:48 实证序列——有 RMC:UL/RBP:UL，
    # 绝不能有 RMC:DL / RBP:DL / STYP RMC（B20 15MHz 在这套 DL 重配下上行建不起来）
    class _UlOnlyScpi(_FakeScpi):
        def __init__(self):
            _FakeScpi.__init__(self, ("", ""))
        def query(self, cmd, timeout=None, expect=None):
            if "PSW:STAT?" in cmd:
                return "CEST"
            return ""
    _ul_scpi = _UlOnlyScpi()
    retune_ul_only(_ul_scpi, cfg_fast, "OB20", "B150", 6225, None)
    _ul_w = _ul_scpi.writes
    # 2026-12-03 16:53 ASRrun 参考 log：B20 15MHz 必须 N20+P11（N 与 start 配套），
    # 不能沿用满 RB N75 + LOW（17:12 log 实测 UE 上行建不起来）
    assert any("CONN:RMC:UL N20" in c for c in _ul_w), _ul_w
    assert any("CONN:RMC:RBP:UL P11" in c for c in _ul_w), _ul_w
    assert not any("RMC:UL N75" in c for c in _ul_w), _ul_w
    assert not any("RMC:DL" in c or "RBP:DL" in c or "STYP" in c or "UET" in c
                   for c in _ul_w), _ul_w
    # UL RMC 按 ul_cfg 的 LCRB@RBstart：B20 三带宽 + start=0 回退
    assert ul_rmc_ul_cmds("OB20", "B100") == (
        "CONF:LTE:SIGN:CONN:RMC:UL N20,QPSK,KEEP",
        "CONF:LTE:SIGN:CONN:RMC:RBP:UL LOW"), ul_rmc_ul_cmds("OB20", "B100")
    assert ul_rmc_ul_cmds("OB20", "B150") == (
        "CONF:LTE:SIGN:CONN:RMC:UL N20,QPSK,KEEP",
        "CONF:LTE:SIGN:CONN:RMC:RBP:UL P11"), ul_rmc_ul_cmds("OB20", "B150")
    assert ul_rmc_ul_cmds("OB20", "B200") == (
        "CONF:LTE:SIGN:CONN:RMC:UL N20,QPSK,KEEP",
        "CONF:LTE:SIGN:CONN:RMC:RBP:UL P16"), ul_rmc_ul_cmds("OB20", "B200")
    # ul_cfg 缺失时回退到满 RB + LOW
    assert ul_rmc_ul_cmds("OB99", "B100", full_rb=50)[1] == \
        "CONF:LTE:SIGN:CONN:RMC:RBP:UL LOW"
    # TX 口径（36.521-1 §6）必须满 RB＋LOW：B20 15MHz 满 RB 是 75，绝不是 20@P11
    for _bw, _n in (("B050", 25), ("B100", 50), ("B150", 75), ("B200", 100)):
        _c = ul_rmc_ul_cmds("OB20", _bw, for_tx=True)
        assert _c[0] == "CONF:LTE:SIGN:CONN:RMC:UL N%d,QPSK,KEEP" % _n, (_bw, _c)
        assert _c[1] == "CONF:LTE:SIGN:CONN:RMC:RBP:UL LOW", (_bw, _c)
    # RX（灵敏度）口径不变：仍按 ul_cfg 的部分 RB 分配
    assert ul_rmc_ul_cmds("OB20", "B150", for_tx=False)[0].endswith("N20,QPSK,KEEP")
    assert ul_rmc_ul_cmds("OB20", "B150", for_tx=False)[1].endswith("P11")
    # conn_cest 比 conn_ready 严格：ATT 不算、CEST 才算
    assert conn_cest("ATT") is False and conn_cest("CEST") is True
    assert conn_ready("ATT") is True
    # 运行日志：首轮改名续写（启动+测量一个文件），第二轮另起新文件
    import tempfile, shutil
    td_log = tempfile.mkdtemp(prefix="cmw_log_")
    lg = RunLogger(base_dir=td_log)
    _orig_lp = lg.path
    _lp = os.path.join(td_log, "logs", "LTE_20260101_000000.log")
    lg.restart(_lp)
    lg.write("round-check")
    assert not os.path.exists(_orig_lp), "首轮必须改名续写，不留旧前缀日志"
    _lp2 = os.path.join(td_log, "logs", "LTE_20260102_000000.log")
    lg.restart(_lp2)
    lg.write("second-round")
    lg.close()
    _lt = open(_lp, encoding="utf-8").read()
    _lt2 = open(_lp2, encoding="utf-8").read()
    assert os.path.basename(lg.path) == "LTE_20260102_000000.log"
    assert "round-check" in _lt and "启动时间" in _lt and "本轮测试开始" in _lt
    assert os.path.isfile(_lp) and os.path.isfile(_lp2)
    assert "second-round" in _lt2 and "round-check" not in _lt2
    shutil.rmtree(td_log, ignore_errors=True)
    # 导出
    td = tempfile.mkdtemp(prefix="cmw_self_")
    result = {"time": "2026-01-01T00:00:00", "cfg": cfg,
              "items": [{"combo": "B2 / 10MHz / 低(CH650)", "data": d,
                         "rows": rows, "wide": wide}]}
    ok, err = export_results(result, os.path.join(td, "r.xlsx"), os.path.join(td, "r.txt"))
    assert ok, err
    # xlsx 版式：数值必须是数字单元格（文本型数字会带绿色三角）+ 全表居中 + 列宽自适应
    assert xlsx_cell_value("-96.30") == -96.3 and xlsx_cell_value("12") == 12
    assert xlsx_cell_value("50@0") == "50@0" and xlsx_cell_value("CH50") == "CH50"
    assert xlsx_cell_value("—") == "—" and xlsx_cell_value("") is None
    assert xlsx_number_format("-96.30") == "0.00" and xlsx_number_format("4") is None
    try:
        from openpyxl import load_workbook
        _wb = load_workbook(os.path.join(td, "r.xlsx"))
        _ws = _wb["测试结果"]
        _vals = [c.value for c in _ws[2]]
        for _i, _v in enumerate(wide):
            if _i >= len(_vals):
                break
            if isinstance(_v, str) and _NUM_RE.fullmatch(_v.strip() or "x"):
                assert not isinstance(_vals[_i], str), \
                    "列 %s 的数值 %r 被写成了文本（Excel 会画绿色三角）" % (_i, _v)
        for _row in _ws.iter_rows():
            for _c in _row:
                assert str(_c.alignment.horizontal) == "center", \
                    "单元格 %s 未居中" % _c.coordinate
        assert _ws.row_dimensions[1].height in (None,) or _ws.row_dimensions[1].height >= 15
        for _c in _ws[1]:
            _w = _ws.column_dimensions[_c.column_letter].width
            assert _w and _w >= 6, "列 %s 宽度未自适应" % _c.column_letter
        # 分频段图表页：每个 Band+带宽一张图，含 limit 参考线；页签顺序固定
        assert "灵敏度图示" in _wb.sheetnames
        assert "灵敏度图表" not in _wb.sheetnames, "图表页应改名为「灵敏度图示」"
        assert "灵敏度图表数据" not in _wb.sheetnames, "不应再生成辅助数据页"
        # 分 band 页直接用 band 名命名（不再带"结果_"前缀），紧跟总表
        assert _wb.sheetnames == ["测试配置", "灵敏度探底", "测试结果", "B2",
                                  "灵敏度图示", "图示标签"], _wb.sheetnames
        # 隐藏辅助页：只存横轴标签，不能是可见页
        assert _wb["图示标签"].sheet_state == "hidden", "标签辅助页必须隐藏"
        # 打开文件默认停在「测试结果」页
        assert _wb.active.title == "测试结果", "默认页应为测试结果，实际 %r" % _wb.active.title
        _charts = _wb["灵敏度图示"]._charts
        assert len(_charts) == 1, len(_charts)
        _chart_title = "".join((_r.t or "")
                               for _p in _charts[0].title.tx.rich.p
                               for _r in (_p.r or []))
        assert "B1" in _chart_title and "10MHz" in _chart_title, _chart_title
        assert len(_charts[0].series) >= 2  # limit + 至少一条灵敏度曲线
        # 2026-12-09 图示错位修复：series 数值区必须从第 3 行起（第 2 行是
        # 名称），类别区也是第 3 行起，二者行数必须相等；旧版 val 从 2 起
        # 比 cat 多一格 → Excel 曲线整体错位一格、CH128 处竖线。
        for _s in _charts[0].series:
            _vf = _s.val.numRef.f or ""
            _cf = _s.cat.numRef.f or ""
            import re as _re
            # 单数据点时 openpyxl 写单格($X$3)，多点时写范围($X$3:$X$5)。
            # 数值列随 series 序号变化（B/C/D…），类别列固定为标签列，
            # 所以只比较行号跨度，不比较列字母。
            def _span(f):
                _mm = _re.findall(r"\$[A-Z]+\$(\d+)", f)
                return (int(_mm[0]), int(_mm[-1])) if _mm else None
            _vs, _cs = _span(_vf), _span(_cf)
            assert _vs and _cs, (_vf, _cf)
            assert _vs[0] >= 3, _vf       # 不能含第 2 行名称
            assert _vs == _cs, (_vf, _cf)  # 数值与类别行数必须相等
        assert _charts[0].x_axis.majorGridlines is None
        assert _charts[0].y_axis.majorGridlines is None
        assert _charts[0].y_axis.majorUnit in (1, 2)
        assert _charts[0].y_axis.scaling.min is not None
        # 2026-12-08 图示：一行 2 张图；GSM 同一频段不同 PCL 档各一条曲线。
        # PCL 已改为语义后缀，Sens@PCLmax / Sens@PCLmin 各是一条曲线。
        # 构造两个频段 × 2 档 × 3 信道 → 2 张图、每图 3 条曲线
        # （max + min + limit），锚点第 2 张从第 11 列起（间隔 10 列）。
        _prev_rat = RAT
        _prev_tags = list(_GSM_PCL_TAGS)
        _prev_map = dict(_GSM_PCL_TAG_MAP)
        try:
            from openpyxl import Workbook as _WB2
            set_rat("GSM")
            set_gsm_pcl_context((["max", "min"],
                                 {"GSM 850": {5: "max", 12: "min"},
                                  "E-GSM 900": {5: "max", 12: "min"}}))
            _gm = {"power": True, "freq": True, "phase": True,
                   "sensitivity": True, "orfs_sw": True, "orfs_mod": True}
            _gh = wide_headers(_gm, "high", True)
            _gwb = _WB2()
            _gwb.remove(_gwb.active)
            _gws = _gwb.create_sheet("测试结果")
            _gws.append(_gh)
            for _b in ("GSM 850", "E-GSM 900"):
                for _pcl, _s in ((5, -109.0), (12, -106.0)):
                    for _pos, _ch in (("低", 128), ("中", 190), ("高", 251)):
                        _lb = "%s / 200kHz / %s(CH%d) / PCL%d" % (_b, _pos, _ch, _pcl)
                        _dd = {"sensitivity": {"result": _s}, "sens_limit": -102.0,
                               "power": 33.0, "freq": 10.0, "phase": 2.0}
                        _gws.append([xlsx_cell_value(v)
                                     for v in make_wide_row(_lb, _dd, metrics=_gm,
                                                            gsm_pcls=["max", "min"])])
            _add_sensitivity_charts(_gwb, _gws, _gh)
            _gcharts = _gwb["灵敏度图示"]._charts
            assert len(_gcharts) == 2, len(_gcharts)   # 两个频段各一张
            assert len(_gcharts[0].series) == 3, len(_gcharts[0].series)
            _glab = _gwb[CHART_LABEL_SHEET]
            assert [_glab.cell(row=2, column=c).value for c in (2, 3, 4)] == \
                ["PCLmax", "PCLmin", "limit"]
            # 第二张图锚点从第 11 列 K 起（一行 2 张，间隔 10 列）；
            # openpyxl 各版本 anchor 可能是 "K1" 字符串或带 _from.col 的对象。
            _anc1 = _gcharts[1].anchor
            _col1 = (ord(str(_anc1)[0].upper()) - ord("A")
                     if isinstance(_anc1, str) and str(_anc1)[0].isalpha()
                     else getattr(getattr(_anc1, "_from", None), "col", None))
            assert _col1 == 10, (str(_anc1), _col1)
            _gwb.close()
        finally:
            set_gsm_pcl_context((_prev_tags, _prev_map))
            set_rat(_prev_rat)
        assert _charts[0].series[0].cat is not None, "横轴缺少信道类别引用"
        assert _charts[0].x_axis.axPos == "b" and _charts[0].y_axis.axPos == "l"
        assert _charts[0].x_axis.crosses == "min", "横轴没钉在底部"
        assert _charts[0].y_axis.title is None
        assert _charts[0].x_axis.tickLblPos == "nextTo"
        assert _charts[0].y_axis.tickLblPos == "nextTo"
        assert _charts[0].x_axis.tickLblSkip == 1, "标签由辅助页排位，不再靠步长抽稀"
        # 横轴类别引用指向隐藏页「图示标签」：每张图一列，只有选中的位置是频道号
        _cat = _charts[0].series[0].cat
        _cat_ref = ""
        if _cat is not None:
            if getattr(_cat, "numRef", None) is not None:
                _cat_ref = _cat.numRef.f or ""
            elif getattr(_cat, "strRef", None) is not None:
                _cat_ref = _cat.strRef.f or ""
        assert "图示标签" in _cat_ref, "横轴类别应引用隐藏标签页，实际 %r" % _cat_ref
        _m = re.search(r"\$([A-Z]+)\$(\d+)(?::\$[A-Z]+\$(\d+))?$", _cat_ref)
        assert _m, "横轴类别引用异常: %r" % _cat_ref
        _lab_ws = _wb["图示标签"]
        _col_lab = _m.group(1)
        _r1 = int(_m.group(2))
        _r2 = int(_m.group(3)) if _m.group(3) else _r1
        _rows = list(range(_r1, _r2 + 1))
        _txts = [str(_lab_ws["%s%d" % (_col_lab, _r)].value or "").strip()
                 for _r in _rows]
        assert _txts[0] and _txts[-1], "首/末信道标签丢失: %r" % (_txts[:2] + _txts[-2:])
        _shown = sum(1 for _t in _txts if _t)
        assert _shown == len(_chart_label_positions(len(_rows))), \
            "标签个数与排位算法不一致：%d vs %d" % (
                _shown, len(_chart_label_positions(len(_rows))))
        assert 1 <= _shown <= 15, "横轴标签数量应约 13 个，实际 %d" % _shown
        # 位置算法：首尾必含、不重复、数量固定
        for _c in (2, 7, 24, 100, 237, 551, 587, 1891):
            _pos = _chart_label_positions(_c)
            assert _pos[0] == 0 and _pos[-1] == _c - 1, ("首末标签缺失", _c, _pos[:3])
            assert _pos == sorted(set(_pos)) and len(_pos) <= 13, (_c, len(_pos))
        assert len(_chart_label_positions(587)) == 13
        assert len(_chart_label_positions(2)) == 2
        # 信道少的图不许出现「相邻标签」（CH37CH38 会粘在一起）
        _p24 = _chart_label_positions(24)
        assert all(_b - _a >= 2 for _a, _b in zip(_p24, _p24[1:])), _p24
        assert _charts[0].legend.position == "b", "图例应在底部"
        assert _charts[0].legend.overlay is False, "图例必须预留空间，否则压住横轴标签"
        assert _charts[0].x_axis.spPr is not None and _charts[0].y_axis.spPr is not None
        # 旧报告增强入口：空值标橙 + 超限标红 + 图表页重建（不覆盖原文件）
        _src_e = os.path.join(td, "r_for_enhance.xlsx")
        _wb2 = load_workbook(os.path.join(td, "r.xlsx"))
        _wb2["测试结果"].cell(row=2, column=8).value = None
        _wb2.save(_src_e)
        _wb2.close()
        _ok_e, _err_e = enhance_existing_xlsx(_src_e)
        assert _ok_e, _err_e
        _dst_e = os.path.join(td, "r_for_enhance_enhanced.xlsx")
        assert os.path.isfile(_dst_e), _dst_e
        _wb_e = load_workbook(_dst_e)
        assert len(_wb_e["灵敏度图示"]._charts) == 1
        assert _wb_e.sheetnames == ["测试配置", "灵敏度探底", "测试结果", "B2",
                                    "灵敏度图示", "图示标签"], _wb_e.sheetnames
        # 空值单元格必须是「橙色」（XLSX_EMPTY_COLOR），超限才是红色
        assert XLSX_EMPTY_COLOR[-6:] in str(
            _wb_e["测试结果"].cell(row=2, column=8).fill.start_color.rgb), \
            _wb_e["测试结果"].cell(row=2, column=8).fill.start_color.rgb
        # 高亮口径（主导出与旧报告增强共用同一函数）：
        #   红 = 比 limit 差；橙 = 没测到数据；无 limit 的列只判空值
        assert XLSX_FAIL_COLOR != XLSX_EMPTY_COLOR
        assert xlsx_highlight_kind("EVM RMS@Pmax\n(%)", "20.4",
                                   {"evm_lim": "17.5"}) == "fail"
        assert xlsx_highlight_kind("EVM RMS@Pmax\n(%)", "3.8",
                                   {"evm_lim": "17.5"}) is None
        assert xlsx_highlight_kind("Freq Error@Pmax\n(Hz)", "130",
                                   {"freq_lim": "100"}) == "fail"
        assert xlsx_highlight_kind("E-UTRA1-L@Pmax\n(dB)", "26",
                                   {"aclr_lim": "30"}) == "fail"
        assert xlsx_highlight_kind("E-UTRA1-R@Pmin\n(dB)", "40",
                                   {"aclr_lim": "30"}) is None
        # 灵敏度：高于该组合 3GPP REFSENS 才算差；Sens limit 列本身不判
        assert xlsx_highlight_kind("Sens@Pmax\n(dBm)", "-95.5", None, "-96.3") == "fail"
        assert xlsx_highlight_kind("Sens@Pmin\n(dBm)", "-97.0", None, "-96.3") is None
        assert xlsx_highlight_kind("Sens limit\n(dBm)", "-96.3", None, "-96.3") is None
        # 空值（None / 空串）→ 橙；有值但无 limit 的列（功率/电压/电流）不着色
        assert xlsx_highlight_kind("Power@Pmax\n(dBm)", "", {"evm_lim": "17.5"}) == "empty"
        assert xlsx_highlight_kind("Desense\n(dB)", None, {}) == "empty"
        assert xlsx_highlight_kind("Power@Pmax\n(dBm)", "22.1",
                                   {"evm_lim": "17.5"}) is None
        _wb_e.close()
        # 多张图必须错开锚点：按各 (Band,BW) 自身计数会让所有图都锚到 A1
        _src2_e = os.path.join(td, "r_two_bands.xlsx")
        _wb3 = load_workbook(os.path.join(td, "r.xlsx"))
        _ws3 = _wb3["测试结果"]
        _ws3.append([c.value for c in _ws3[2]])   # 复制整行，保证各指标列对齐
        _ws3.cell(row=_ws3.max_row, column=1).value = "B9"
        _wb3.save(_src2_e)
        _wb3.close()
        _ok2, _err2 = enhance_existing_xlsx(_src2_e)
        assert _ok2, _err2
        import zipfile as _zf
        _z = _zf.ZipFile(os.path.join(td, "r_two_bands_enhanced.xlsx"))
        _dr = _z.read("xl/drawings/drawing1.xml").decode()
        _z.close()
        _cols = re.findall(r"<col>(\d+)</col>", _dr)
        assert len(_cols) >= 2 and len(set(_cols[:2])) == 2, \
            "图表锚点重叠: %s" % _cols[:6]
        # 图表必须画全部数据：结果页带筛选，若「只画可见单元格」就会一筛就缺段
        _z2 = _zf.ZipFile(os.path.join(td, "r_two_bands_enhanced.xlsx"))
        _cn = [n for n in _z2.namelist() if n.startswith("xl/charts/chart")]
        _cx = _z2.read(_cn[0]).decode()
        _z2.close()
        assert 'plotVisOnly val="0"' in _cx, \
            "图表没关「只画可见单元格」，结果页筛选后会缺数据"
        # 每个 sheet 都不许留文本型数字（Excel 会画绿三角）
        _bad = []
        for _sh in _wb.worksheets:
            for _row in _sh.iter_rows():
                for _c in _row:
                    if isinstance(_c.value, str) and _NUM_RE.fullmatch(_c.value.strip()):
                        _bad.append((_sh.title, _c.coordinate, _c.value))
        assert not _bad, "仍有文本型数字（Excel 绿三角）: %s" % _bad[:5]
        # 表头只能 2 行：每列宽度必须放得下最长一行，否则 Excel 会再折成第 3 行
        for _sh in _wb.worksheets:
            for _c in _sh[1]:
                if not isinstance(_c.value, str):
                    continue
                assert _c.value.count("\n") <= 1, "表头本身超过 2 行: %r" % _c.value
                _long = max(xlsx_text_width(x) for x in _c.value.split("\n"))
                _w = _sh.column_dimensions[_c.column_letter].width
                assert _w >= _long * 1.2 or _w >= 26, \
                    "表头 %r 列宽 %.1f 不够（最长行 %.0f 字符），会被折成 3 行" % (
                        _c.value, _w, _long)
        # 结果页冻结首行 + 左 4 列（Band / BW / Channel / Frequency）：横滚时不能丢参照
        assert _ws.freeze_panes == "E2", "结果页 freeze_panes 应为 E2，实际 %r" % _ws.freeze_panes
        # 结果页表头也要能筛选（一行一个组合，现场常按频段/带宽过滤）
        assert _ws.auto_filter.ref and _ws.auto_filter.ref.startswith("A1:"), \
            "结果页没开表头筛选: %r" % _ws.auto_filter.ref
        assert _ws.auto_filter.ref.endswith(str(_ws.max_row)), \
            "结果页筛选区间没覆盖到末行: %r / max_row=%d" % (
                _ws.auto_filter.ref, _ws.max_row)
        # 配置页「值」列必须显式靠左（不设 alignment 时数字会靠右，同列参差）
        _ws_cfg = _wb["测试配置"]
        for _row in _ws_cfg.iter_rows():
            for _c in _row:
                assert str(_c.alignment.horizontal) == "left", \
                    "配置页 %s 未靠左（%s）" % (_c.coordinate, _c.alignment.horizontal)
        assert _ws_cfg["B2"].value is not None
        # 灵敏度探底页「原始返回」列：宽度按内容展开（上限 RAW_COL_MAX_W）且自动换行
        _ws_sens = _wb["灵敏度探底"]
        _rawL = _ws_sens.cell(row=1, column=_ws_sens.max_column).column_letter
        _rv = [str(_c.value) for _c in _ws_sens[_rawL][1:] if _c.value is not None]
        _need = min(RAW_COL_MAX_W, max([xlsx_text_width(x) for x in _rv] or [0]) + 2)
        _got = _ws_sens.column_dimensions[_rawL].width
        assert _got >= max(26, _need) - 0.01, \
            "原始返回列宽 %.1f 不足（需 %d）" % (_got, _need)
        for _c in _ws_sens[_rawL][1:]:
            assert _c.alignment.wrap_text and \
                str(_c.alignment.horizontal) == "left", \
                "原始返回列 %s 应左对齐 + 自动换行" % _c.coordinate
        _wb.close()
        # GSM 轮：明细页表头必须跟制式（按本轮 cfg["rat"]，不是界面当前制式）
        #   → Cell Power(dBm) + BER(%)，且不出 Full Cell BW 列（GSM 无此概念，
        #     level_bw 与电平同值）；判据量印 BER 本身（等价 TPut 不能冒充）
        _d_g = {"sensitivity": {"result": -104.2, "table": [
            {"level": -102.0, "throughput": 97.56, "bler": 2.44, "state": "RDY",
             "pass": True, "phase": "coarse", "raw": "0,97.56,0,0,97.56,..."},
            {"level": -103.5, "throughput": 96.9, "bler": 3.1, "state": "RDY",
             "pass": True, "phase": "fine", "raw": "0,96.9,0,0,96.9,..."},
        ]}}
        _res_g = {"time": "2026-01-01T00:00:00", "cfg": dict(cfg, rat="GSM"),
                  "items": [{"combo": "E-GSM 900 / 200kHz / 低(CH0) / PCL5",
                             "data": _d_g, "rows": [], "wide": []}]}
        _okg, _errg = export_results(_res_g, os.path.join(td, "g.xlsx"),
                                     os.path.join(td, "g.txt"))
        assert _okg, _errg
        _wbg = load_workbook(os.path.join(td, "g.xlsx"))
        _wsg = _wbg["灵敏度探底"]
        _hdr_g = [c.value for c in _wsg[1]]
        # 灵敏度探底页首列已拆成 频段/带宽/信道 三列（便于筛选），指标列后移
        assert _hdr_g[:4] == ["频段", "带宽", "信道", "功率档"], _hdr_g
        assert _hdr_g[4] == "Cell Power(dBm)", _hdr_g
        assert "Full Cell BW(dBm)" not in _hdr_g, _hdr_g
        assert "BER(%)" in _hdr_g and "Throughput(%)" not in _hdr_g, _hdr_g
        assert abs(_wsg.cell(row=2, column=6).value - 2.44) < 1e-9, \
            _wsg.cell(row=2, column=6).value    # 判据量必须是 BER，不是等价 TPut
        _gtxt = open(os.path.join(td, "g.txt"), encoding="utf-8-sig").read()
        assert "BER=" in _gtxt and "Cell Power" in _gtxt, \
            "GSM 轮 txt 明细必须按 BER/Cell Power 口径"
        assert "TPut=" not in _gtxt.split("【灵敏度探底明细】")[-1], \
            "GSM 明细行不应出现 TPut"
        _wbg.close()
        # 过程中同步保存：detail=False 只出结果页/配置页（明细页 10 万行太重），
        # path_xlsx=None 只写 txt —— 两者都必须在测量循环里可用而不抛异常
        _snap_x = os.path.join(td, "snap.xlsx")
        _snap_t = os.path.join(td, "snap.txt")
        _snap_res = dict(result)
        _snap_res.update({"snapshot": True, "progress": 1, "total": 7096})
        _ok, _err = export_results(_snap_res, _snap_x, _snap_t, detail=False)
        assert _ok, _err
        _wb_s = load_workbook(_snap_x)
        assert "测试结果" in _wb_s.sheetnames and "灵敏度探底" not in _wb_s.sheetnames, \
            "detail=False 不应生成明细页，实际 %s" % _wb_s.sheetnames
        _wb_s.close()
        # 带图快照：异常关闭时最后一份 _partial.xlsx 里就应该有「灵敏度图示」
        _ok, _err = export_results(_snap_res, _snap_x, _snap_t, detail=False,
                                   charts=True)
        assert _ok, _err
        _wb_sc = load_workbook(_snap_x)
        assert "灵敏度图示" in _wb_sc.sheetnames, _wb_sc.sheetnames
        assert "灵敏度探底" not in _wb_sc.sheetnames, _wb_sc.sheetnames
        assert _wb_sc["灵敏度图示"]._charts, "快照里的图表页必须有图"
        _wb_sc.close()
        _st_txt = open(_snap_t, encoding="utf-8-sig").read()
        assert "过程中快照" in _st_txt and "灵敏度探底明细" not in _st_txt, \
            "快照 txt 必须标明未跑完且不含明细"
        # 只写 txt（每组合都刷的那条路径）
        os.remove(_snap_t)
        _ok, _err = export_results(_snap_res, None, _snap_t, detail=False)
        assert _ok and os.path.isfile(_snap_t), _err
        assert os.path.getsize(_snap_t) > 200
    except ImportError:
        pass
    print("[selftest] xlsx 版式 OK | 数值非文本 + 全表居中 + 列宽自适应")
    # 断点续测：指纹稳定性 + 原子写读往返 + 坏文件/无进度容错
    global CHECKPOINT_PATH
    _td_ck = tempfile.mkdtemp(prefix="cmw_ck_")
    _old_ck = CHECKPOINT_PATH
    try:
        CHECKPOINT_PATH = os.path.join(_td_ck, "state", "checkpoint.json")
        _cfg_a = {"combos": [["OB5", "B014", "低", 2407], ["OB5", "B014", "中", 2525]],
                  "band_bws": {"OB5": ["B014"]},
                  "metrics": {"sensitivity": True, "evm": False},
                  "power_scenario": "low", "rx_path": "prx",
                  "rf_port_combo": "RF3+RF4", "sens_throughput": "95"}
        _fp = resume_fingerprint(_cfg_a)
        assert _fp == resume_fingerprint(dict(_cfg_a)), "同样配置的断点指纹必须稳定"
        # 任何会换口径的改动都必须换指纹，否则会把两套口径拼进同一份报告
        for _k, _v in (("metrics", {"sensitivity": True, "evm": True}),
                       ("power_scenario", "high"),
                       ("rf_port_combo", "RF1+RF2"),
                       ("sens_throughput", "90")):
            _c = dict(_cfg_a)
            _c[_k] = _v
            assert resume_fingerprint(_c) != _fp, "改 %s 后断点指纹应变化" % _k
        assert read_checkpoint() is None, "没有断点文件时必须返回 None"
        _st = {"version": CHECKPOINT_VERSION, "stamp": "20260101_000000",
               "created_at": "2026-01-01T00:00:00",
               "updated_at": "2026-01-01T01:00:00", "cfg_key": _fp,
               "combos": _cfg_a["combos"], "total": 2, "done": 2,
               "cfg_slim": {k: v for k, v in _cfg_a.items() if k != "combos"},
               "hotspots": [[["OB5", "B014", "low", "prx"], -104.5]]}
        _ck_items = [{"combo": "x", "data": {"a": 1}, "rows": [], "wide": ["1"]},
                     {"combo": "y", "data": {"a": 2}, "rows": [], "wide": ["2"]}]
        assert write_checkpoint_meta(_st)
        assert append_checkpoint_items(_ck_items)
        _back = read_checkpoint()
        assert _back and _back["done"] == 2 and len(_back["items"]) == 2
        assert _back["cfg_key"] == _fp and _back["hotspots"][0][1] == -104.5
        assert _back.get("cfg_slim", {}).get("metrics"), "断点应带 cfg_slim 供恢复导出"
        # 断电/被杀可能只写了半行 JSON：坏行之前的组合仍必须可读（不能整份作废）
        with open(checkpoint_items_path(), "a", encoding="utf-8") as _f:
            _f.write('{"combo": "torn", "data": {')
        _back = read_checkpoint()
        assert _back and _back["done"] == 2 and len(_back["items"]) == 2, \
            "明细末行损坏时前面的组合仍应可读"
        # 恢复损坏行，后续用例继续用干净文件
        with open(checkpoint_items_path(), "r", encoding="utf-8") as _f:
            _lines = [ln for ln in _f if ln.strip() and ln.strip().endswith("}")]
        with open(checkpoint_items_path(), "w", encoding="utf-8") as _f:
            _f.writelines(_lines)
        # 明细比 meta 少（meta 超前进度）→ done 以实际条数为准，不把没落盘的当已完成
        _st_more = dict(_st)
        _st_more["done"] = 3
        _st_more["total"] = 3
        assert write_checkpoint_meta(_st_more)
        _back = read_checkpoint()
        assert _back and _back["done"] == 2 and len(_back["items"]) == 2
        # 明细比 meta 多（meta 落后）→ 截断到 done，多出的组合重测但不会错位
        _st_less = dict(_st)
        _st_less["done"] = 1
        assert write_checkpoint_meta(_st_less)
        _back = read_checkpoint()
        assert _back and _back["done"] == 1 and len(_back["items"]) == 1
        # 两段式断点：TX 段 2 条 + RX 段（灵敏度）1 条，done 恒等于 total，
        # 真实进度在 phase_done；RX 段明细追加在 TX 明细之后，读回按组合合并
        assert append_checkpoint_items(_ck_items[:1])
        _st_rx = dict(_st)
        _st_rx.update({"phase": "rx", "phase_done": 1})
        assert write_checkpoint_meta(_st_rx)
        _back = read_checkpoint()
        assert _back and _back["phase"] == "rx" and _back["phase_done"] == 1
        assert _back["done"] == 2 and len(_back["items"]) == 3, \
            "RX 段明细应追加在 TX 明细之后（2+1 条）"
        assert checkpoint_pending_done(_back) == 1, "RX 段还剩 1 个组合"
        _mg = merge_phase_items(_back["items"], 2)
        assert len(_mg) == 2 and _mg[0].get("combo") == "x", \
            "RX 段记录必须覆盖同组合的 TX 段记录"
        # RX 段明细比 meta 短（只写了 0 条）→ 退回 TX 段进度，不能把没测的当已完成
        _st_rx0 = dict(_st)
        _st_rx0.update({"phase": "rx", "phase_done": 1})
        assert write_checkpoint_meta(_st_rx0)
        with open(checkpoint_items_path(), "r", encoding="utf-8") as _f:
            _keep = [ln for ln in _f if ln.strip()][:2]
        with open(checkpoint_items_path(), "w", encoding="utf-8") as _f:
            _f.writelines(_keep)
        _back = read_checkpoint()
        assert _back and _back["phase"] == "tx" and _back["phase_done"] == 0
        assert _back["done"] == 2 and checkpoint_pending_done(_back) == 0
        # done=0（一个都没测完）与损坏 JSON 都必须当作"无断点"，绝不能拦住启动
        _st0 = dict(_st)
        _st0["done"] = 0
        assert write_checkpoint_meta(_st0) and read_checkpoint() is None
        with open(CHECKPOINT_PATH, "w", encoding="utf-8") as _f:
            _f.write('{"version": 1, "combos": [')
        assert read_checkpoint() is None
        clear_checkpoint()
        assert read_checkpoint() is None and not os.path.isfile(checkpoint_items_path())
        # 新格式：组合表拆到独立文件（meta 只存 combos_key 摘要），
        # 目的就是把每组合 ~400KB 的重复写盘降成一次
        _wlist = [list(c) for c in _cfg_a["combos"]]
        _ck2 = write_checkpoint_combos(_wlist)
        assert _ck2 and os.path.isfile(checkpoint_combos_path()), "组合表必须落到独立文件"
        _mt1 = os.path.getmtime(checkpoint_combos_path())
        assert write_checkpoint_combos(_wlist) == _ck2, "同内容重复调用必须返回同一摘要"
        assert os.path.getmtime(checkpoint_combos_path()) == _mt1, \
            "同内容重复调用不得重写文件（否则等于没优化）"
        # 调用方缓存摘要后传回来（_save_run_checkpoint 每组合调一次）：必须连
        # 解析都省掉——不重建组合列表、不算 300KB 的 json+sha1、不读回文件
        class _NoReadList(list):
            """一旦被重新构造/遍历就报错，证明热点路径真的没碰它。"""

            def __iter__(self):
                raise AssertionError("命中缓存时不得再遍历组合表")

        assert write_checkpoint_combos(_NoReadList(), key=_ck2) == _ck2, \
            "传入缓存摘要时应零解析直接返回"
        assert os.path.getmtime(checkpoint_combos_path()) == _mt1
        # 文件被外部删掉后缓存不可信：必须退回完整写入，而不是返回一个
        # 指向不存在文件的摘要（那样断点会整份作废）
        os.remove(checkpoint_combos_path())
        assert write_checkpoint_combos(_wlist, key=_ck2) == _ck2
        assert os.path.isfile(checkpoint_combos_path()), "文件丢失后必须重新落盘"
        assert read_checkpoint_combos(_ck2) == _wlist
        assert read_checkpoint_combos("deadbeef") is None, "摘要不符必须不认（配置已改）"
        # 孤儿快照清理：续测换新 stamp 后旧 *_partial 再没人认领，必须清掉，
        # 但要放过「本轮自己的文件」和「刚写过（可能另一实例正在写）」的文件
        _old_rd = globals().get("RESULT_DIR")
        globals()["RESULT_DIR"] = _td_ck

        def _mk_snap(name, age_h):
            _p = os.path.join(_td_ck, name)
            with open(_p, "w", encoding="utf-8") as _f:
                _f.write("x")
            _ts = time.time() - age_h * 3600
            os.utime(_p, (_ts, _ts))
            return _p

        try:
            _mk_snap("LTE_20251231_235900_partial.txt", 5)
            _mk_snap("LTE_20251231_235900_partial.xlsx", 5)
            _mk_snap("LTE_20251231_235900_partial.xlsx.tmp", 5)
            _mk_snap("LTE_20260101_120000_partial.txt", 5)   # 本轮 → 必须保留
            _mk_snap("LTE_20251231_120000_partial.txt", 0.1)  # 太新 → 必须保留
            _mk_snap("LTE_20251231_120000.xlsx", 5)           # 正式报告 → 必须保留

            class _SnapStub(object):
                ORPHAN_PARTIAL_HOURS = 2
                run_stamp = "20260101_120000"

                def __init__(self):
                    self.msgs = []

                def log(self, m):
                    self.msgs.append(m)

            _stub = _SnapStub()
            _nod = App._cleanup_orphan_snapshots(_stub)
            assert _nod == 3, "应删 3 个过期孤儿快照，实际 %s" % _nod
            _left = set(os.listdir(_td_ck))
            assert "LTE_20260101_120000_partial.txt" in _left, "本轮快照不能被删"
            assert "LTE_20251231_120000_partial.txt" in _left, "刚写过的（可能另一实例）不能删"
            assert "LTE_20251231_120000.xlsx" in _left, "正式报告不能被删"
            assert not any(n.startswith("LTE_20251231_235900_partial") for n in _left), _left
            assert any("清理 3 个" in m for m in _stub.msgs), _stub.msgs
            # 没有孤儿时再调一次：返回 0、不报错
            assert App._cleanup_orphan_snapshots(_stub) == 0
        finally:
            globals()["RESULT_DIR"] = _old_rd
        _st_new = {"version": CHECKPOINT_VERSION, "stamp": "20260101_000003",
                   "created_at": "2026-01-01T00:00:00",
                   "updated_at": "2026-01-01T03:00:00", "cfg_key": _fp,
                   "combos_key": _ck2, "total": 2, "done": 1,
                   "cfg_slim": {}, "hotspots": []}
        assert write_checkpoint_meta(_st_new)
        assert append_checkpoint_items(_ck_items[:1], reset=True)
        _bn = read_checkpoint()
        assert _bn and _bn["done"] == 1, _bn
        assert _bn["combos"] == _wlist, "新格式断点必须能从 combos 文件还原组合表"
        # combos 文件丢了就必须整份作废：宁可从头测，也不能拿错的组合表续测
        os.remove(checkpoint_combos_path())
        assert read_checkpoint() is None
        clear_checkpoint()
        assert not os.path.isfile(checkpoint_combos_path()), "清断点必须连组合表一起删"
        # 异常退出恢复：断点带 cfg_slim 时必须能重建一份带图的正常 xlsx
        _rep_cfg = dict(result["cfg"])
        _rep_items = list(result["items"])
        _st_rep = {"version": CHECKPOINT_VERSION, "stamp": "20260101_000002",
                   "created_at": "2026-01-01T00:00:00",
                   "updated_at": "2026-01-01T02:00:00", "cfg_key": _fp,
                   "combos": [list(c) for c in _cfg_a["combos"]],
                   "total": len(_rep_items), "done": len(_rep_items),
                   "cfg_slim": {k: v for k, v in _rep_cfg.items()
                                if k != "combos"},
                   "hotspots": []}
        assert write_checkpoint_meta(_st_rep)
        assert append_checkpoint_items(_rep_items, reset=True)
        _rep = export_checkpoint_report("selftest", out_dir=_td_ck)
        assert _rep and os.path.isfile(_rep), _rep
        _wb_rep = load_workbook(_rep)
        assert _wb_rep.sheetnames == ["测试配置", "灵敏度探底", "测试结果", "B2",
                                      "灵敏度图示", "图示标签"], _wb_rep.sheetnames
        assert _wb_rep["灵敏度图示"]._charts, "恢复报告必须带图表"
        assert _wb_rep["测试结果"].max_row == len(_rep_items) + 1
        _wb_rep.close()
        clear_checkpoint()
        print("[selftest] 断点续测 OK | 指纹校验 + 明细追加/meta 原子写 + 坏文件容错")
    finally:
        CHECKPOINT_PATH = _old_ck
        shutil.rmtree(_td_ck, ignore_errors=True)
    # ---- 多制式驱动（LTE 原路径不得受切换影响）----
    if rat_drivers is not None:
        assert set_rat("LTE") is None
        _lte_bands = list(ALL_BANDS)
        _wp = set_rat("WCDMA")
        assert _wp is not None and len(ALL_BANDS) >= 20, len(ALL_BANDS)
        assert rat_at_lock_cmd({"at_lock_enable": "1"}) == "AT*BAND=1"
        assert band_channels("1", "B050") == [("低", 10562), ("中", 10700),
                                              ("高", 10838)]
        # 全信道：WCDMA 按频段表展开全部 UARFCN（B1 = 10562..10838，277 点）
        _wc_all = all_band_channels("1")
        assert len(_wc_all) == 277 and _wc_all[0] == ("全", 10562) \
            and _wc_all[-1] == ("全", 10838), (len(_wc_all), _wc_all[:1])
        assert build_channel_cmd({}, 10562, "1", "B050") == \
            "CONF:WCDMa:SIGN:RFSettings:CARRier1:CHANnel:DL 10562"
        _wc, _wm = build_signaling_init({"metrics": {}}, "1", "B050")
        assert any("CONN:RMC:DRAT R12K2,R12K2" in c for c in _wc), _wc  # 参考工具 L65
        assert any("CONN:RMC:KTLR OFF" in c for c in _wc), _wc          # 参考工具 L63
        assert any("CELL:PSD ON" in c for c in _wc), _wc                # 参考工具 L53
        assert any("DL:CARR1:LEV:PCP -3.3" in c for c in _wc), _wc      # 参考工具 L55
        assert _wm["conn_state_q"] == "FETC:WCDMa:SIGN:CSW:STAT?"
        assert conn_query() == _wm["conn_state_q"]
        assert conn_ready("CEST") and not conn_ready("ON")
        _bc = build_bler_commands({"bler_subframes": 600, "bler_timeout": 10}, -100)
        assert set(("set_level", "init", "state_q", "fetch")) <= set(_bc)
        assert _bc["subframes"] == ""      # 空命令调用方会跳过
        assert _wp.parse_bler("0,5.2,4.8,4.8,100,0")["bler"] == 4.8
        assert _wp.parse_bler("INV") is None
        # 界面随制式切换：单带宽列 + 真实带宽文案 + 指标名 + 信道列标题
        assert ui_bw_choices() == ["B050"] and bw_label("B050") == "3.84MHz"
        assert channel_header() == "UARFCN"
        # 悬停提示：单段频段一行给全；B2 这类带 additional 段的逐段列出（步长也标出来）
        _b1_tip = band_tip_text("1")
        assert "10562 ~ 10838" in _b1_tip and "全 277 点" in _b1_tip, _b1_tip
        _b2_tip = band_tip_text("2")
        assert "2 段" in _b2_tip and "412 ~ 687" in _b2_tip and "步长 25" in _b2_tip, _b2_tip
        assert metric_display_label("sensitivity") == "灵敏度(BLER)"
        # WCDMA 勾选键 power/freq 必须映射到宽表列 maxpower/freqerr：
        # 否则勾【功率】【频偏】首行不出列、测量值也无处显示（2026-12-04 冒烟发现）
        _wm_all = {"power": True, "evm": True, "aclr": True, "freq": True,
                   "sensitivity": True}
        _wh = wide_headers(_wm_all, "high", True, ["high"])
        assert any(h.startswith("Power") for h in _wh), _wh
        assert any(h.startswith("Freq Error") for h in _wh), _wh
        assert not any(h.startswith("E-UTRA") for h in _wh), "WCDMA 无 E-UTRA 邻道列"
        _wh_np = wide_headers(dict(_wm_all, power=False), "high", True, ["high"])
        assert not any(h.startswith("Power") for h in _wh_np), _wh_np
        _wh_nf = wide_headers(dict(_wm_all, freq=False), "high", True, ["high"])
        assert not any(h.startswith("Freq Error") for h in _wh_nf), _wh_nf
        # 只勾功率（不勾 aclr/evm）也算有 TX：电压/电流列不能跟着消失
        _wh_p = wide_headers({"power": True}, "high", True, ["high"])
        assert any(h.startswith("Current") for h in _wh_p), _wh_p
        # ACLR 按功率档成组：WCDMA 只有 4 个邻道列（UTRA1/UTRA2 各左右）
        _acw = [c[0] for c in active_columns({"aclr": True}, "high", True,
                                             ["high", "low"])
                if c[0].startswith("aclr")]
        assert len(_acw) == 8 and _acw == [k for k in _acw if k.endswith("_high")] + \
            [k for k in _acw if k.endswith("_low")], _acw
        # 行数据与表头对齐：功率/频偏列能取到 parse_tx 的标量
        _wr = _make_wide_row_wcdma("1 / 3.84MHz / 中(CH10700)",
                                   {"power": 23.4, "freq": -120.0, "evm": 3.2},
                                   _wm_all, True)
        assert len(_wr) == len(_wh), (len(_wr), len(_wh))
        assert "23.4" in _wr and "-120.0" in _wr, _wr
        _gp = set_rat("GSM")
        assert _gp is not None and len(ALL_BANDS) >= 8
        # GSM 连接判定：只有 CEST 是业务信道；CONN 是「呼叫建立中」，不算连接。
        # 2026-12-01 16:35 真机：仪表 MT 呼叫 3s 就返回 CONN，13s 后回落 ON，
        # 全程没进过 CEST —— 旧判定把 CONN 当已连接，日志显示"已注册"却不掉线。
        assert conn_ready("CEST") and not conn_ready("CONN") \
            and not conn_ready("ON") and not conn_ready("SYNC")
        # 已驻留（可拨号）比已连接宽：CONN/SYNC/LUPD/ATT 都算，ON 不算
        assert conn_registered("CONN") and conn_registered("SYNC") \
            and conn_registered("ATT") and not conn_registered("ON")
        assert band_channels("GSM_850", "B014")[0][1] == 128
        # 悬停提示：E-GSM900 是 0~124 + 975~1023 两段，必须逐段列出（不能只给 0~1023）
        _eg_tip = band_tip_text("E_GSM_900")
        assert "2 段" in _eg_tip and "0 ~ 124" in _eg_tip \
            and "975 ~ 1023" in _eg_tip and "174" in _eg_tip, _eg_tip
        _g850_tip = band_tip_text("GSM_850")
        assert "128 ~ 251" in _g850_tip and "全 124 点" in _g850_tip, _g850_tip
        # 三信道（双段频段）：每段各 3 点，段按 **频率** 由低到高（不是 ARFCN 数字）。
        # E-GSM900 的 975~1023 段起点 925.2MHz < 0~124 段 935.0MHz，故它排段1。
        _eg3 = band_channels("E_GSM_900", "B014")
        assert _eg3 == [("段1低", 975), ("段1中", 999), ("段1高", 1023),
                        ("段2低", 0), ("段2中", 62), ("段2高", 124)], _eg3
        assert band_points_count("E_GSM_900", "B014") == 6
        _egc, _ = build_combos(["E_GSM_900"], {"E_GSM_900": ["B014"]},
                                cfg={"gsm_pcl_mode": "max"})
        assert len(_egc) == 6 and [c[3] for c in _egc] == [975, 999, 1023, 0, 62, 124]
        # 组合解包：4 元组（LTE/WCDMA）必须得到 pcl=None，不能被补成空串
        # 误判为 GSM PCL 组合（13:40 LTE 轮 ValueError 的根因）。
        assert split_combo(("B1", "B100", "低", 50))[4] is None
        assert split_combo(("B1", "B100", "低", 50, ""))[4] is None
        assert split_combo(("B1", "B100", "低", 50, None))[4] is None
        assert split_combo(("E_GSM_900", "B014", "低", 975, 5))[4] == 5
        assert split_combo(("E_GSM_900", "B014", "低", 975, "5"))[4] == "5"
        assert split_combo(("B1", "B100", "低", 50))[:4] == ("B1", "B100", "低", 50)
        assert "段1低 CH975" in _eg_tip and "段2高 CH124" in _eg_tip \
            and "每段各 3 点" in _eg_tip, _eg_tip
        _three_tip = _three_scan_tip_text()
        assert "每段" in _three_tip and "频率由低到高" in _three_tip, _three_tip
        # 悬停提示必须显示**实际生效**的信道集：三信道 6 点、自定义范围只列
        # 范围内的点、全信道列全量程；与 build_combos 的口径逐点一致。
        _eff3 = "\n".join(effective_channels_text(
            "E_GSM_900", "three", band_bws={"E_GSM_900": ["B014"]}))
        assert "实际生效信道（三信道）" in _eff3 and "段1低(CH975)" in _eff3 \
            and "段2高(CH124)" in _eff3 and "6 点" in _eff3, _eff3
        _effr = "\n".join(effective_channels_text(
            "E_GSM_900", "range",
            {"E_GSM_900": {"B014": [975, 1023]}},
            {"E_GSM_900": ["B014"]}))
        assert "实际生效信道（自定义）" in _effr \
            and "范围 975~1023" in _effr and "范围(CH975)" in _effr \
            and "段1低" not in _effr and "49 点" in _effr, _effr
        _efff = "\n".join(effective_channels_text(
            "GSM_850", "full", band_bws={"GSM_850": ["B014"]}))
        assert "实际生效信道（全信道）" in _efff and "124 点" in _efff, _efff
        _eff_tip = band_tip_text("E_GSM_900", "range",
                                 {"E_GSM_900": {"B014": [975, 1023]}},
                                 {"E_GSM_900": ["B014"]})
        assert "实际生效信道（自定义）" in _eff_tip, _eff_tip
        # 单段频段仍维持原三点标签（老断点/报告口径不变）
        assert band_channels("GSM_850", "B014") == \
            [("低", 128), ("中", 190), ("高", 251)]
        # 全信道：GSM 展开 segments 全部 ARFCN（GSM850 = 128..251，124 点），
        # 且 build_combos(full_scan) 与该计数同口径（此前误用 LTE EARFCN 表）
        _gs_all = all_band_channels("GSM_850")
        assert len(_gs_all) == 124 and _gs_all[0] == ("全", 128) \
            and _gs_all[-1] == ("全", 251), (len(_gs_all), _gs_all[:1])
        _gc, _gsk = build_combos(["GSM_850"], {"GSM_850": ["B014"]},
                                 full_scan=True)
        # 默认场景（最大PCL）：每个信道 1 个 PCL → 5 元组 (band,bw,pos,arfcn,pcl)
        assert len(_gc) == 124 and _gc[0][3] == 128 and not _gsk, \
            (len(_gc), _gc[:1], _gsk)
        assert len(_gc[0]) == 5 and _gc[0][4] == rat_drivers.gsm_maxpower_pcl("GSM_850"), _gc[0]
        # PCL 场景：TS 45.005 表 + 任意 PCL 解析 + 最小/最大场景组合
        assert rat_drivers.gsm_pcl_dbm("GSM_850", 5) == 33
        assert rat_drivers.gsm_pcl_dbm("GSM_850", 15) == 13
        assert rat_drivers.gsm_pcl_dbm("GSM_850", 19) == 5    # 900 族最小功率档
        assert rat_drivers.gsm_pcl_dbm("DCS 1800", 0) == 30
        assert rat_drivers.gsm_pcl_dbm("DCS 1800", 15) == 0
        assert rat_drivers.gsm_pcl_dbm("GSM_850", 0) is None   # 900 族 0~4 保留
        # 范围：900 族 5~19（不是 5~15），DCS/PCS 0~15
        assert rat_drivers.gsm_pcl_allowed("GSM_850") == (5, 19)
        assert rat_drivers.gsm_pcl_allowed("DCS 1800") == (0, 15)
        assert rat_drivers.gsm_maxpower_pcl("GSM_850") == 5
        assert rat_drivers.gsm_minpower_pcl("GSM_850") == 19
        assert rat_drivers.gsm_minpower_pcl("DCS 1800") == 15
        assert rat_drivers.gsm_parse_pcl_list("GSM_850", "5, 7-10") == \
            [5, 7, 8, 9, 10]
        assert rat_drivers.gsm_parse_pcl_list("GSM_850", "0-20") == \
            list(range(5, 20))          # 0~4 与 20 越界被丢弃
        assert rat_drivers.gsm_parse_pcl_list("DCS 1800", "0-20") == \
            list(range(0, 16))
        # 多频段混选：同一条输入对每个频段各取交集（900 族 5~19 / DCS 0~15）
        assert rat_drivers.gsm_parse_pcl_list("DCS 1800", "15-19") == [15]
        assert rat_drivers.gsm_parse_pcl_list("GSM_850", "0-4") == []   # 该频段无合法值
        assert rat_drivers.gsm_parse_pcl_list("GSM_850", "abc") == []
        _pcmd, _pdesc = _gp.pcl_command("GSM_850", 5)
        # 参考工具实测命令：CONF:GSM:SIGN:RFS:PCL:TCH:CSW <n>
        assert _pcmd == "CONF:GSM:SIGN:RFS:PCL:TCH:CSW 5", _pcmd
        assert "PCL5" in _pdesc and "33" in _pdesc, _pdesc
        # --- GSM 命令树（依据 2026-12-01 厂商参考工具 ASRrun V2.0.8 实测日志）---
        # ① 频段代号：DCS1800=G18、GSM900=G09（旧代码下发中文名，仪表不认）
        assert rat_drivers.gsm_cmw_band("DCS 1800") == "G18"
        assert rat_drivers.gsm_cmw_band("E_GSM_900") == "G09"
        _gc0, _gm0 = _gp.cell_init_commands({}, "DCS 1800")
        assert "CONF:GSM:SIGN:BAND G18" in _gc0, _gc0
        assert "CONF:GSM:SIGN:CELL:BINDicator G18" in _gc0, _gc0
        # ①-b BINDicator 只对 DCS/PCS 下发：G09 仪表回 -141（17:39 log 组合 1）
        _gc9, _ = _gp.cell_init_commands({}, "E_GSM_900")
        assert "CONF:GSM:SIGN:BAND G09" in _gc9, _gc9
        assert not any("BINDicator" in c for c in _gc9), _gc9
        # ② 信令 RF 连接点（旧代码完全没有）
        assert any("ROUT:GSM:SIGN:SCEN:SCELl" in c for c in _gc0), _gc0
        # ②-b 建小区前清残留呼叫（参考工具每轮都发 ACTion DISCONNECT）
        assert "CALL:GSM:SIGN:CSWitched:ACTion DISCONNECT" in _gc0, _gc0
        # ②-c 业务信道电平默认 -80（参考工具实测值；旧默认 -60 偏强）
        assert "CONF:GSM:SIGN:RFS:LEV:TCH:CSW -80.0" in _gc0, _gc0
        # ③ CS 域状态查询（旧代码用 PSW = GPRS 域，永远读不到 CEST）
        assert _gm0["conn_state_q"] == "FETCh:GSM:SIGN:CSWitched:STATe?", _gm0
        assert _gm0["conn_cmd"] == "CALL:GSM:SIGN:CSWitched:ACTion CONNECT", _gm0
        # ④ 切信道只改 TCH（参考工具 16:07:45 实测：BCCH 建小区定一次，
        #    之后不随业务信道变）。旧实现带 BCCH=TCH+24，E-GSM900 TCH1023 时
        #    算出 1047 越界，仪表 -222 报错（2026-12-01 17:07 log 组合 3）。
        assert _gp.channel_cmd(711, "DCS 1800") == "CONF:GSM:SIGN:RFS:CHAN:TCH 711"
        assert "BCCH" not in _gp.channel_cmd(1023, "E_GSM_900"), "切信道不得重发 BCCH"
        # ④-b 状态查询的语义校验必须认三字段响应（否则每次查询白等 10s socket 超时）
        import re as _re
        assert _re.search(RE_STAT, "RDY,ADJ,INV")
        assert _re.search(RE_STAT, "RUN,PEND,QUE")
        assert _re.search(RE_STAT, "RDY") and not _re.search(RE_STAT, "-8.5")
        # ④-c 下行电平命令按制式：GSM 走 TCH:CSW（旧代码发 LTE 的 RSEPre 被回 -141）
        assert dl_level_cmd({}, -85.0) == "CONF:GSM:SIGN:RFS:LEV:TCH:CSW -85.0"
        # ④-d 首信道灵敏度种子：GSM 无 refsens 字段时回退 -102（TS 51.010）
        assert refsens_epre_for("E_GSM_900", "B014") == -102.0
        # ⑤ 一轮 MEV 出全部 TX 指标（旧代码的 SPEC 子树不存在）
        _q0 = _gp.tx_queries({})
        assert _q0["init"] == "INIT:GSM:MEAS:MEValuation", _q0["init"]
        assert _q0["power"] == "FETC:GSM:MEAS:MEV:MOD:AVER?", _q0["power"]
        assert _q0["orfs_mod"].startswith("FETCh:GSM:MEAS:MEValuation:SMODulation"), _q0
        assert _q0["orfs_sw"].startswith("FETCh:GSM:MEAS:MEValuation:SSWitching"), _q0
        assert not _gp.tx_spec_keys
        _mcc = _gp.meas_config_commands({"metrics": {}})
        assert "MSC ON" in _mcc[0]
        # ⑤-b TX 前把 MEV 锁到小区帧触发（参考工具每轮都发；[VERIFY] 信号名）
        assert any("TRIG:GSM:MEAS:MEV:SOUR 'GSM Sig1: FrameTrigger'" in c
                   for c in _mcc), _mcc
        # ⑥ MOD:AVER? 下标：功率12 / 相差6 / 频差10 / 定时11（实测值反推）
        _mod_raw = ("0,0,1.932772,4.282649,NCAP,NCAP,0.9170011,2.381737,"
                    "-56.96163,-61.38612,-10.39605,0.1026712,32.4035,NCAP")
        _dmod = _gp.parse_tx({"power": _mod_raw})
        assert abs(_dmod["power"] - 32.4035) < 1e-6, _dmod
        assert abs(_dmod["phase"] - 0.9170011) < 1e-6, _dmod
        assert abs(_dmod["freq"] + 10.39605) < 1e-3, _dmod
        assert abs(_dmod["timing"] - 0.1026712) < 1e-6, _dmod
        assert _dmod["valid"] and _dmod["reliability"] == "0", _dmod
        # ⑦ 调制谱/开关谱：41 个值槽 = 20 负 + 载波 + 20 正，两侧**由内向外**
        #    依次对应频偏表（100/200/250/400/600/800/1000/1200/1400/1600/1800
        #    kHz，开关谱 400/600/800/1000/1200/1400/1800 kHz）。
        #    单位按 2026-12-01 实机截图确认：调制谱 dB、开关谱 dBm（中心=突发
        #    功率），故开关谱最差必须先减突发功率换成 dBc。
        #    _mi/_si 的槽位：19=±0.1MHz 内侧、21=+0.1、22=+0.2、17=-0.25、
        #    16=-1.0（开关谱 k=4 → 1000kHz）。
        _mi = {17: -41.32296, 19: -8.279279, 20: 0.0, 21: -8.415199,
               22: -36.36596}
        _mod41 = "0," + ",".join(("%.6E" % _mi[i]) if i in _mi else "NCAP"
                                 for i in range(41))
        _si = {16: -46.94005, 19: -30.94652, 20: 32.26106, 21: -31.93118,
               22: -40.52322, 24: -47.38209, 26: -46.5}
        _sw41 = "0," + ",".join(("%.6E" % _si[i]) if i in _si else "NCAP"
                                for i in range(41))
        _dsp = _gp.parse_tx({"orfs_mod": _mod41, "orfs_sw": _sw41,
                             "orfs_sw_sum": "0,0,32.26106"})
        # 2026-12-07：开关谱频偏表从 7 点（含无限值 800/1000/1400k）改为
        # §4.2-4a 有限值的 4 点，故 orfs_sw_points 应为 4。
        assert _dsp["orfs_mod_points"] == 11 and _dsp["orfs_sw_points"] == 4, _dsp
        # 调制谱：最差 = -8.28 dB @ -0.1MHz（近端归一底，远端都在 -36dB 以下）
        assert abs(_dsp["orfs_mod"] + 8.279279) < 1e-6, _dsp
        assert abs(_dsp["orfs_mod_offset_mhz"] + 0.1) < 1e-9, _dsp
        # 开关谱：-30.95dBm - 32.26dBm = -63.21dBc @ -0.4MHz（内侧 400kHz），
        assert abs(_dsp["orfs_sw"] + 63.2076) < 1e-3, _dsp
        assert abs(_dsp["orfs_sw_dbm"] + 30.94652) < 1e-6, _dsp
        assert abs(_dsp["orfs_sw_ref_dbm"] - 32.26106) < 1e-6, _dsp
        assert abs(_dsp["orfs_sw_offset_mhz"] + 0.4) < 1e-9, _dsp
        # 折成仪表 Table View：0.1MHz 行 = (-8.28, -8.42)，两侧都要在
        _row01 = [r for r in _dsp["orfs_mod_rows"] if abs(r[0] - 0.1) < 1e-9][0]
        assert abs(_row01[1] + 8.279279) < 1e-6, _row01
        assert abs(_row01[2] + 8.415199) < 1e-6, _row01
        # 单侧 NCAP 的行也要保留（仪表就是这样只显示一侧），两侧全空才跳过；
        # 频偏必须是频偏表里的真实值；2026-12-07 起开关谱只测 §4.2-4a 有限值的
        # 400/600/1200/1800k 四点（800/1000/1400k 无限值已去掉），不是等距网格。
        assert [r[0] for r in _dsp["orfs_sw_rows"]] == [0.4, 0.6, 1.8], \
            _dsp["orfs_sw_rows"]
        assert _dsp["orfs_sw_rows"][1][1] is None and \
            abs(_dsp["orfs_sw_rows"][1][2] + 40.52322) < 1e-6, _dsp["orfs_sw_rows"]
        # ⑦-b 频偏表：20 个位置参数，前 n 个数值、其余 OFF（成对 ON 会 -103）
        _pl = rat_drivers.gsm_spec_offset_payload(
            rat_drivers.GSM_SW_OFFSETS_HZ).split(",")
        # 2026-12-07：开关谱只测 §4.2-4a 有限值的四点（800/1000/1400k 已去掉）
        assert len(_pl) == 20 and _pl[0] == "400000" and _pl[3] == "1800000" \
            and _pl[4] == "OFF", _pl
        assert rat_drivers.gsm_offset_list(
            "4.000000E+005,6.000000E+005,OFF,OFF") == [400000, 600000]
        # ⑦-c 报告：开关谱/调制谱各一页 + 首行冻结 + 表头筛选 + Limit 超限标红
        from openpyxl import Workbook as _WB
        _wbx = _WB()
        _wbx.remove(_wbx.active)
        _fake = ("E-GSM 900 / 200kHz / 低(CH0) / PCL5",
                 {"orfs_sw_ref_dbm": 32.0,
                  # 开关谱限值是绝对 dBm（≤37 dBm 行：400k -23 / 600k -26）：
                  # 400k 两侧 -30/-31 合格；600k 正侧 -24.0 > -26 超限。
                  # 800/1000/1400k 无限值已不测，报告不再有这些行。
                  "orfs_sw_rows": [(0.4, -30.0, -31.0), (0.6, -35.0, -24.0)],
                  "orfs_sw_offset_mhz": -0.4,
                  "orfs_mod_rows": [(0.1, -8.5, -7.9), (0.4, -66.0, -59.4)],
                  "orfs_mod_offset_mhz": -0.1})
        _wsw, _wmd = write_orfs_sheets(_wbx, [_fake])
        assert _wsw.title == "开关谱" and _wmd.title == "调制谱", _wbx.sheetnames
        assert _wsw.freeze_panes == "A2" and _wmd.freeze_panes == "A2"
        assert _wsw.auto_filter.ref == "A1:H3", _wsw.auto_filter.ref
        assert _wmd.auto_filter.ref == "A1:H3", _wmd.auto_filter.ref
        # 组合列拆开：频段/带宽/信道/PCL 各一列
        assert [c.value for c in _wsw[1]][:4] == ["频段", "带宽", "信道", "PCL"]
        assert [_wsw.cell(row=2, column=i).value for i in (1, 2, 3, 4)] == \
            ["E-GSM 900", "200kHz", "CH0", 5], \
            [_wsw.cell(row=2, column=i).value for i in (1, 2, 3, 4)]
        # 开关谱 Limit 是 3GPP 表 4.2-4a 的**绝对 dBm**（PCL5=33dBm → ≤37 dBm 行，
        # 400 kHz 限值 -23 dBm），不再拿载波功率折算 dBc
        assert abs(_wsw.cell(row=2, column=6).value + 23.0) < 1e-6, \
            _wsw.cell(row=2, column=6).value
        assert "FF5252" not in str(
            _wsw.cell(row=2, column=8).fill.start_color.rgb), "合格点不该标红"
        assert "FF5252" in str(
            _wsw.cell(row=3, column=8).fill.start_color.rgb), "超限点必须标红"
        # 备注列已删：表头只有 8 列（A~H），第 9 列无值；无限值的 800k 行已不测
        assert all(c.value is None for c in _wsw[1][8:]), \
            [c.value for c in _wsw[1][8:]]
        # 调制谱 Limit 逐频偏：0.1MHz +0.5、0.4MHz -60；-59.4 > -60 超限
        assert abs(_wmd.cell(row=2, column=6).value - 0.5) < 1e-6
        assert abs(_wmd.cell(row=3, column=6).value + 60.0) < 1e-6
        assert "FF5252" in str(
            _wmd.cell(row=3, column=8).fill.start_color.rgb), "调制谱超限必须标红"
        assert "FF5252" not in str(
            _wmd.cell(row=2, column=7).fill.start_color.rgb), "调制谱合格点不该标红"
        _wbx.close()
        # ⑦-d 限值表必须是 3GPP 原表的值（TS 45.005 §4.2.1.3 表 a1)/b1)、§4.2.2 表 4.2-4a）
        #      开关谱是绝对 dBm：≤37 dBm 行 400/600/1200/1800 = -23/-26/-32/-36
        assert rat_drivers.gsm_sw_spectrum_limit(0.4) == -23.0
        assert rat_drivers.gsm_sw_spectrum_limit(0.6) == -26.0
        assert rat_drivers.gsm_sw_spectrum_limit(1.2) == -32.0
        assert rat_drivers.gsm_sw_spectrum_limit(1.8) == -36.0
        assert rat_drivers.gsm_sw_spectrum_limit(0.4, 39) == -21.0   # 39 dBm 行
        # 800/1000/1400 kHz：表 4.2-4a 没有这些列 → 必须返回 None（不判定）。
        # 曾经按相邻点插值出 -28 / -30 / -33.33 dBm，那是自造限值，已纠。
        for _o in (0.8, 1.0, 1.4):
            assert rat_drivers.gsm_sw_spectrum_limit(_o) is None, _o
        # 两行是功率**类别**不是连续函数：38 dBm 仍属 ≤37 dBm 行，不插值
        assert rat_drivers.gsm_sw_spectrum_limit(0.4, 38) == -23.0
        assert rat_drivers.gsm_sw_spectrum_limit(0.4, 40) == -21.0
        # 调制谱：900 族 ≤33 dBm 行 100/200/250/400 = +0.5/-30/-33/-60，
        # 600k~1.8M = -60，1.8M 起 -63；≥39 dBm 行 600k~1.8M 放宽到 -66
        assert rat_drivers.gsm_mod_spectrum_limit(0.1, "E-GSM 900", 33) == 0.5
        assert rat_drivers.gsm_mod_spectrum_limit(0.2, "E-GSM 900", 33) == -30.0
        assert rat_drivers.gsm_mod_spectrum_limit(0.25, "E-GSM 900", 33) == -33.0
        assert rat_drivers.gsm_mod_spectrum_limit(0.4, "E-GSM 900", 33) == -60.0
        assert rat_drivers.gsm_mod_spectrum_limit(1.0, "E-GSM 900", 33) == -60.0
        assert rat_drivers.gsm_mod_spectrum_limit(1.0, "E-GSM 900", 39) == -66.0
        assert rat_drivers.gsm_mod_spectrum_limit(1.8, "E-GSM 900", 33) == -63.0
        # DCS 表只有 7 列（1.8M 起是 -65，不是 900 族的 -63）
        assert rat_drivers.gsm_mod_spectrum_limit(0.6, "DCS 1800", 30) == -60.0
        assert rat_drivers.gsm_mod_spectrum_limit(1.8, "DCS 1800", 30) == -65.0
        # 每个 GSM 频段的标称功率必须**正好落在表里某一行**（33 / 30 dBm）：
        # 一旦以后加频段用到表里没有的等级，_gsm_mod_row 会退到邻行给限值，
        # 那就不再是 3GPP 对该等级的要求 → 这里逐频段钉死
        for _b in rat_drivers.load_band_data(rat_drivers.RAT_GSM)[0]:
            _pw = rat_drivers.gsm_pcl_dbm(_b, rat_drivers.gsm_maxpower_pcl(_b))
            _fam = "dcs" if _b in rat_drivers.GSM_DCS_BANDS else "900"
            _rowp = [r[0] for r in rat_drivers.GSM_MOD_LIMIT_TABLE[_fam]]
            assert any(abs(_pw - _x) < 1e-6 for _x in _rowp), \
                "频段 %s 标称 %s dBm 不是表 %s 的行（%s）" % (_b, _pw, _fam, _rowp)
        # 调制谱绝对例外（TS 45.005 §4.2.1.4.1 iii) 表 4.2-1）：相对限值更严时
        # 改用绝对下限。高功率档（33/30 dBm）例外不生效，上面的断言已覆盖；
        # 低功率档必须生效：900族 PCL19=5dBm → 400k(-36-5=-41)、600k(-51-5=-56)、
        # 1.8M(-46-5=-51)；DCS PCL15=0dBm → 400k -36、600k -56、1.8M -51。
        # 折算必须用组合实际标称功率（不是钳行后的 33 dBm），否则例外永不生效。
        assert rat_drivers.gsm_mod_spectrum_limit(0.4, "E-GSM 900", 5) == -41.0
        assert rat_drivers.gsm_mod_spectrum_limit(0.6, "E-GSM 900", 5) == -56.0
        assert rat_drivers.gsm_mod_spectrum_limit(1.8, "E-GSM 900", 5) == -51.0
        assert rat_drivers.gsm_mod_spectrum_limit(0.4, "DCS 1800", 0) == -36.0
        assert rat_drivers.gsm_mod_spectrum_limit(0.6, "DCS 1800", 0) == -56.0
        assert rat_drivers.gsm_mod_spectrum_limit(1.8, "DCS 1800", 0) == -51.0
        _det = rat_drivers.gsm_mod_limit_detail(1.8, "E-GSM 900", 5)
        assert _det["floor_applied"] and _det["floor_abs"] == -46.0
        assert rat_drivers.gsm_mod_limit_detail(
            0.4, "E-GSM 900", 33)["floor_applied"] is False
        # 相位误差（TS 45.005 §4.6.1）：GMSK RMS ≤ 5°、峰值 ≤ 20°，全局常量
        assert rat_drivers.GSM_PHASE_RMS_LIMIT == 5.0
        assert rat_drivers.GSM_PHASE_PEAK_LIMIT == 20.0
        # 频率误差（TS 45.010 §6.1）：0.1 ppm × 上行载波，随 ARFCN 缩放
        # E-GSM 975→UL 880.2MHz→88.02Hz；P-GSM 37→897.4→89.74；
        # DCS 512→1710.2→171.02；PCS 512→1850.2→185.02；850 128→824.2→82.42
        assert abs(rat_drivers.gsm_arfcn_ul_freq_mhz("E_GSM_900", 975) - 880.2) < 1e-6
        # GSM 频率列按 TX/RX 勾选切换 UL/DL（显示名 'GSM 850' 与 JSON 键都要能解析）
        _gm_tx = {"power": True}
        _gm_rx = {"sensitivity": True}
        _pc5 = [5]
        assert _make_wide_row_gsm("GSM 850 / 200kHz / 低(CH128) / PCL5",
                                  {"power": 33.0}, _gm_tx,
                                  gsm_pcls=_pc5)[3] == "824.2"
        assert _make_wide_row_gsm("GSM 850 / 200kHz / 低(CH128) / PCL5",
                                  {}, _gm_rx, gsm_pcls=_pc5)[3] == "869.2"
        _gsm_row = _make_wide_row_gsm("GSM 850 / 200kHz / 低(CH128) / PCL5",
                                      {"power": 33.0}, None, gsm_pcls=_pc5)
        assert _gsm_row[3] == "824.2 / 869.2", _gsm_row
        _gh_pcl5 = wide_headers({"power": True}, "high", True, gsm_pcls=_pc5)
        assert "PCL" not in _gh_pcl5
        assert "Power@PCLmax\n(dBm)" in _gh_pcl5, _gh_pcl5
        _gsm_row2 = _make_wide_row_gsm("DCS 1800 / 200kHz / 低(CH512) / PCL0",
                                       {"power": 30.0}, None, gsm_pcls=[0])
        assert _gsm_row2[3] == "1710.2 / 1805.2", _gsm_row2
        # 同一信道多 PCL 聚合成一行：各 PCL 指标各占自己的 @PCL 列
        _gitems190 = [
            {"combo": "GSM 850 / 200kHz / 低(CH128) / PCL5",
             "data": {"power": 33.0, "sensitivity": {"result": -109.0}}},
            {"combo": "GSM 850 / 200kHz / 低(CH128) / PCL19",
             "data": {"power": 5.0, "sensitivity": {"result": -102.0}}},
        ]
        set_gsm_pcl_context((["max", "min"], {"GSM 850": {5: "max", 19: "min"}}))
        _gd = gsm_display_items(_gitems190, metrics=None, gsm_pcls=["max", "min"])
        assert len(_gd) == 1 and "PCL" not in _gd[0]["combo"], _gd
        _gwide = _gd[0]["wide"]
        _gidx = {h: i for i, h in enumerate(wide_headers(gsm_pcls=["max", "min"]))}
        assert _gwide[_gidx["Power@PCLmax\n(dBm)"]] == "33.0", _gwide
        assert _gwide[_gidx["Power@PCLmin\n(dBm)"]] == "5.0", _gwide
        assert _gwide[_gidx["Sens@PCLmin\n(dBm)"]] == "-102.0", _gwide
        # 端到端：GSM 双 PCL 导出 → 主表同信道一行、图示每 PCL 一根曲线
        _gcfg = {"rat": "GSM", "bands": ["GSM 850"],
                 "power_scenarios": ["high", "low"], "gsm_pcl_ranges": {},
                 "psu_enable": False,
                 "metrics": {k: True for k in all_metric_keys_now()}}
        _gits = []
        for _pos, _ch, _sv in (("低", 128, -109.0), ("中", 190, -107.0)):
            for _p, _pw, _s in ((5, 33.0, _sv), (19, 5.0, _sv + 3.0)):
                _gits.append({"combo": "GSM 850 / 200kHz / %s(CH%d) / PCL%d"
                                       % (_pos, _ch, _p),
                              "data": {"power": _pw, "freq": 12.0, "phase": 2.0,
                                       "sensitivity": {"result": _s},
                                       "sens_limit": -102.0}})
        _gtd = tempfile.mkdtemp(prefix="cmw_gsm_export_")
        _gok, _gerr = export_results(
            {"time": "2026-01-01T00:00:00", "cfg": _gcfg, "items": _gits},
            os.path.join(_gtd, "g.xlsx"), os.path.join(_gtd, "g.txt"))
        assert _gok, _gerr
        from openpyxl import load_workbook as _LWB
        _gwb2 = _LWB(os.path.join(_gtd, "g.xlsx"))
        _gws2 = _gwb2["测试结果"]
        assert _gws2.max_row == 3, _gws2.max_row      # 表头 + 2 个信道
        _gh2 = [c.value for c in _gws2[1]]
        assert "PCL" not in _gh2 and "Power@PCLmax\n(dBm)" in _gh2, _gh2
        assert "Sens@PCLmin\n(dBm)" in _gh2, _gh2
        _gc2 = _gwb2["灵敏度图示"]._charts
        assert len(_gc2) == 1 and len(_gc2[0].series) == 3, \
            (len(_gc2), [len(c.series) for c in _gc2])
        _gwb2.close()
        shutil.rmtree(_gtd, ignore_errors=True)
        assert abs(rat_drivers.gsm_freq_err_limit_hz("E_GSM_900", 975) - 88.02) < 0.01
        assert abs(rat_drivers.gsm_freq_err_limit_hz("P_GSM_900", 37) - 89.74) < 0.01
        assert abs(rat_drivers.gsm_freq_err_limit_hz("DCS 1800", 512) - 171.02) < 0.01
        assert abs(rat_drivers.gsm_freq_err_limit_hz("PCS 1900", 512) - 185.02) < 0.01
        assert abs(rat_drivers.gsm_freq_err_limit_hz("GSM_850", 128) - 82.42) < 0.01
        assert rat_drivers.gsm_freq_err_limit_hz("GSM_450", 259) is not None
        # 组合标签里是**显示名**（'E-GSM 900'），必须解析回 JSON 键 'E_GSM_900'
        assert abs(rat_drivers.gsm_freq_err_limit_hz("E-GSM 900", 975) - 88.02) < 0.01
        # 组合 → 结果表判定限值：频差随 ARFCN、相差固定 5°
        _gl = gsm_combo_cell_limits("E-GSM 900 / 200kHz / 低(CH975) / PCL5")
        assert abs(_gl["freq"] - 88.02) < 0.01 and _gl["phase"] == 5.0
        # 标称功率换算：PCL5(900)=33、PCL0(DCS)=30；组合标签拆分
        assert combo_nominal_dbm("E-GSM 900", 5) == 33
        assert combo_nominal_dbm("DCS 1800", 0) == 30
        assert combo_label_parts("DCS 1800 / 200kHz / 高(CH885) / PCL0") == \
            ["DCS 1800", "200kHz", "CH885", 0]
        # ⑧ 灵敏度走 CS 域 BER：可靠,帧数,BER%(取 idx2)
        _b0 = _gp.bler_commands({}, -102)
        assert _b0["init"] == "INIT:GSM:SIGN:BER:CSW", _b0
        assert _b0["fetch"] == "FETC:GSM:SIGN:BER:CSWitched?", _b0
        assert _b0["set_level"] == "CONF:GSM:SIGN:RFS:LEV:TCH:CSW -102.0", _b0
        # ⑧-b 每轮 BER 前重发统计块数（参考工具 500；不下发会沿用残留值）
        assert _b0["scope"] == "CONFigure:GSM:SIGN:BLER:SCOunt 500", _b0
        assert abs(_gp.parse_bler("0,274,3.681649E-001,NCAP")["ber_pct"]
                   - 0.3681649) < 1e-9
        # ⑨ BCCH 跟随 TCH：+24 越界时反向，避免落到频段外
        assert rat_drivers.gsm_bcch_for("DCS 1800", 711) == 735
        assert rat_drivers.gsm_bcch_for("GSM_850", 251) == 227
        # ⑨-b 一键建链：没有 AT 口必须明确返回「走不了这条路」(state=None)，
        #     而不是假装成功让上层继续空等；没有仪表连接时状态跟踪立即返回
        _cf_ok, _cf_st = gsm_connect_flow({"gsm_call_mode": "dial"}, None, None)
        assert _cf_ok is False and _cf_st is None, (_cf_ok, _cf_st)
        # ⑨-b2 原地重建小区（earfcn=None）不得写信道：GSM 的 channel_cmd(None)
        #    会退化成 TCH 0，DCS1800/PCS1900 非法（2026-12-01 17:07 log
        #    17:19:38 `CHAN:TCH 0;...BCCH 0` 被仪表回 -222 实录）
        class _CellFake(object):
            def __init__(self):
                self.writes = []
            def write(self, c):
                self.writes.append(c)
            def query(self, c, timeout=None, expect=None):
                return "ON,ADJ" if "CELL:STAT:ALL?" in c else ""

        _cxf = _CellFake()
        _retune_cell_multirat(_cxf, {}, "DCS 1800", "B014", None)
        assert not any("CHAN:TCH" in c for c in _cxf.writes), _cxf.writes
        assert not any("CHAN:BCCH" in c for c in _cxf.writes), _cxf.writes
        assert any("CONF:GSM:SIGN:BAND G18" in c for c in _cxf.writes), _cxf.writes
        # 指定了信道时必须写，且 BCCH 先于 TCH（避免「新频段+旧 BCCH」非法中间态）
        _cxf2 = _CellFake()
        _retune_cell_multirat(_cxf2, {}, "DCS 1800", "B014", 699)
        _jtch = [i for i, c in enumerate(_cxf2.writes) if "CHAN:TCH 699" in c]
        _jbcch = [i for i, c in enumerate(_cxf2.writes) if "CHAN:BCCH 723" in c]
        assert _jtch and _jbcch and _jbcch[0] < _jtch[0], _cxf2.writes
        assert gsm_conn_track(None, None) == (False, ""), "无仪表连接必须快速返回"
        # ⑨-c 冷启动时序常量对齐参考工具实测（CFUN=0 停 4s，拨号后 25s 内到 CEST）
        assert GSM_COLD_OFF_S == 4.0 and GSM_CEST_WAIT_S == 25.0, \
            (GSM_COLD_OFF_S, GSM_CEST_WAIT_S)
        _cfg_min = {"gsm_pcl_mode": "min"}
        _gc_min, _ = build_combos(["GSM_850"], {"GSM_850": ["B014"]}, cfg=_cfg_min)
        assert len(_gc_min) == 3 and all(c[4] == 19 for c in _gc_min), _gc_min[:2]
        # 旧版单串输入（界面已不提供，仅为老配置兼容保留）
        _cfg_list = {"gsm_pcl_mode": "list", "gsm_pcl_list": "5, 19"}
        _gc_list, _ = build_combos(["GSM_850"], {"GSM_850": ["B014"]},
                                   cfg=_cfg_list)
        assert len(_gc_list) == 6, len(_gc_list)   # 低/中/高 3 信道 × 2 PCL
        assert sorted({c[4] for c in _gc_list}) == [5, 19], _gc_list[:2]
        # 自定义PCL范围（按频段）：{band: [首,末]}
        _cfg_rng = {"gsm_pcl_mode": "range", "gsm_pcl_ranges": {"GSM_850": [5, 7]}}
        _gc_rng, _ = build_combos(["GSM_850"], {"GSM_850": ["B014"]}, cfg=_cfg_rng)
        assert len(_gc_rng) == 9, len(_gc_rng)     # 低/中/高 3 信道 × PCL5-7
        assert sorted({c[4] for c in _gc_rng}) == [5, 6, 7], _gc_rng[:2]
        # 该频段没设范围 → 按 Pmax 测（不漏测出报告）
        _gc_unset, _ = build_combos(["GSM_850"], {"GSM_850": ["B014"]},
                                    cfg={"gsm_pcl_mode": "range",
                                         "gsm_pcl_ranges": {}})
        assert len(_gc_unset) == 3 and all(c[4] == 5 for c in _gc_unset), _gc_unset
        # 多频段各设各的范围：900 族 5~19、DCS 0~15 互不影响
        _mix, _ = build_combos(["GSM_850", "DCS 1800"],
                               {"GSM_850": ["B014"], "DCS 1800": ["B014"]},
                               cfg={"gsm_pcl_mode": "range",
                                    "gsm_pcl_ranges": {"GSM_850": [5, 19],
                                                       "DCS 1800": [0, 15]}})
        _mix900 = sorted({c[4] for c in _mix if c[0] == "GSM_850"})
        _mixdcs = sorted({c[4] for c in _mix if c[0] == "DCS 1800"})
        assert _mix900 == list(range(5, 20)) and _mixdcs == list(range(0, 16)), \
            (_mix900[:3], _mixdcs[:3])
        # 范围与合法区间无交集 → 该频段跳过（不静默回退 Pmax）
        _cfg_e, _ = build_combos(["GSM_850", "DCS 1800"],
                                 {"GSM_850": ["B014"], "DCS 1800": ["B014"]},
                                 cfg={"gsm_pcl_mode": "range",
                                      "gsm_pcl_ranges": {"GSM_850": [0, 2]}})
        assert all(c[0] != "GSM_850" for c in _cfg_e) and _cfg_e, _cfg_e[:2]
        # 同一频段多组 PCL 范围（如 GSM850 只测 5-7 与 15-19 两段）
        _gc_multi, _ = build_combos(
            ["GSM_850"], {"GSM_850": ["B014"]},
            cfg={"gsm_pcl_mode": "range",
                 "gsm_pcl_ranges": {"GSM_850": [[5, 7], [15, 19]]}})
        assert sorted({c[4] for c in _gc_multi}) == [5, 6, 7, 15, 16, 17, 18, 19], \
            sorted({c[4] for c in _gc_multi})
        assert len(_gc_multi) == 24, len(_gc_multi)   # 3 信道 × 8 档
        assert _pcl_span([5, 6, 7, 15, 16, 17, 18, 19]) == "PCL5-7,PCL15-19", \
            _pcl_span([5, 6, 7, 15, 16, 17, 18, 19])
        # 归一化：单组/多组/字符串/逆序/越界丢弃
        assert normalize_gsm_pcl_ranges({"GSM_850": "5-19"}) == {"GSM_850": [[5, 19]]}
        assert normalize_gsm_pcl_ranges({"GSM_850": [19, 5]}) == {"GSM_850": [[5, 19]]}
        assert normalize_gsm_pcl_ranges({"GSM_850": [30, 40]}) == {}
        assert normalize_gsm_pcl_ranges(None) == {}
        # 多组：组间按首值排序；字符串多段同义；重叠/相邻合并成一段
        assert normalize_gsm_pcl_ranges({"GSM_850": [[15, 19], [5, 7]]}) == \
            {"GSM_850": [[5, 7], [15, 19]]}
        assert normalize_gsm_pcl_ranges({"GSM_850": "5-7,15-19"}) == \
            {"GSM_850": [[5, 7], [15, 19]]}
        assert normalize_gsm_pcl_ranges({"GSM_850": [[5, 7], [8, 9]]}) == \
            {"GSM_850": [[5, 9]]}
        assert normalize_gsm_pcl_ranges({"GSM_850": [[5, 7], [6, 9]]}) == \
            {"GSM_850": [[5, 9]]}
        # AT 锁网：每个制式的 AT*BAND 取值（LTE=5 / WCDMA=1 / GSM=0）
        assert rat_at_lock_cmd({"at_lock_enable": "1"}) == "AT*BAND=0"
        assert rat_at_lock_cmd({"at_lock_enable": "0"}) == ""
        assert rat_at_lock_cmd({"at_lock_enable": "1",
                                "at_lock_gsm": "AT*BAND=0;AT+CFUN=1"}) == \
            "AT*BAND=0;AT+CFUN=1"
        assert gsm_call_command({"gsm_call_mode": "dial"}) == "ATD112;"
        assert gsm_call_command({"gsm_call_mode": "dial",
                                 "gsm_call_dial_cmd": "ATD10086"}) == "ATD10086;"
        assert gsm_call_command({"gsm_call_mode": "answer"}) == "ATA"
        assert gsm_call_command({"gsm_call_mode": "none"}) == ""
        # 默认呼叫方式 = ATD112（UE 主动拨号）：参考工具日志实证 GSM 的 CS
        # 连接只能由 UE 侧建（at*band=0 → atd112 → SYNC → CEST），仪表 MT 呼叫
        # 需 UE 自动接听，模组不应答就停在 CONN、10~15s 后回落 ON。
        assert GSM_CALL_MODES[0][0] == "dial", GSM_CALL_MODES
        assert CONFIG_DEFAULTS["gsm_call_mode"] == "dial", CONFIG_DEFAULTS["gsm_call_mode"]
        assert gsm_call_command({}) == "", gsm_call_command({})
        # 同小区内不重复拨号：标记新鲜时 gsm_call_setup 直接返回 True、不碰 AT 口
        _GSM_CALL_OK_AT[0] = time.time()
        assert gsm_call_setup({"gsm_call_mode": "dial"}, None) is True
        _GSM_CALL_OK_AT[0] = 0.0
        # 连接轨迹采样：CONN→ON 必须判失败（"建立后就掉"），SYNC→CEST 判成功
        class _TrackScpi:
            def __init__(self, seq):
                self.seq = list(seq)
                self.i = 0
            def query(self, cmd, timeout=None, expect=None):
                s = self.seq[min(self.i, len(self.seq) - 1)]
                self.i += 1
                return s
        _tl = []
        _tok, _tst = gsm_conn_track(_TrackScpi(["CONN", "ON"]), _tl.append,
                                    timeout=0.3, interval=0.02)
        assert _tok is False and _tst == "ON", (_tok, _tst, _tl)
        assert any("未进入 CEST" in x for x in _tl), _tl
        _tl2 = []
        _okc, _cs = gsm_conn_track(_TrackScpi(["SYNC", "CEST"]), _tl2.append,
                                   timeout=1.0, interval=0.02, stable=0.05)
        assert _okc is True and _cs == "CEST", (_okc, _cs, _tl2)
        assert any("CEST 稳定" in x for x in _tl2), _tl2
        # GSM 语义档必须按「场景来源」打，不能按 PCL 数值位置猜：
        # 勾自定义时那档可能恰是该频段最小 PCL，按位置会被错标成 PCLmin
        # （用户 2026-12-09 反馈「勾自定义结果还是显示 PCLmin」）。
        _tagcfg1 = {"bands": ["DCS 1800"], "power_scenarios": ["custom"],
                    "gsm_pcl_ranges": {"DCS 1800": [[7, 7]]}}
        assert gsm_pcl_tags_for_cfg(_tagcfg1) == (["c1"], {"DCS 1800": {7: "c1"}})
        _tagcfg2 = {"bands": ["DCS 1800"],
                    "power_scenarios": ["high", "custom"],
                    "gsm_pcl_ranges": {"DCS 1800": [[7, 7]]}}
        assert gsm_pcl_tags_for_cfg(_tagcfg2) == (
            ["max", "c1"], {"DCS 1800": {0: "max", 7: "c1"}})
        _tagcfg3 = {"bands": ["DCS 1800"],
                    "power_scenarios": ["high", "low", "custom"],
                    "gsm_pcl_ranges": {"DCS 1800": [[7, 7]]}}
        assert gsm_pcl_tags_for_cfg(_tagcfg3) == (
            ["max", "min", "c1"], {"DCS 1800": {0: "max", 15: "min", 7: "c1"}})
        # 跨频段按档位序号对齐：900 自定义 PCL12 与 DCS 自定义 PCL7 都落 c1
        _tagcfg4 = {"bands": ["P_GSM_900", "DCS 1800"],
                    "power_scenarios": ["high", "custom"],
                    "gsm_pcl_ranges": {"P_GSM_900": [[12, 12]],
                                       "DCS 1800": [[7, 7]]}}
        _t4 = gsm_pcl_tags_for_cfg(_tagcfg4)
        assert _t4[0] == ["max", "c1"], _t4
        assert _t4[1]["P_GSM_900"] == {5: "max", 12: "c1"}, _t4
        assert _t4[1]["DCS 1800"] == {0: "max", 7: "c1"}, _t4
        # 老配置（无 power_scenarios）保持按位置兜底
        _tagcfg5 = {"bands": ["DCS 1800"], "gsm_pcl_mode": "range",
                    "gsm_pcl_ranges": {"DCS 1800": [[0, 15]]}}
        _t5 = gsm_pcl_tags_for_cfg(_tagcfg5)
        assert _t5[1]["DCS 1800"][0] == "max" and \
            _t5[1]["DCS 1800"][15] == "min", _t5
        # GSM 场景复选框文案用 PCLmax/PCLmin，LTE/WCDMA 仍用 Pmax/Pmin
        assert GSM_POWER_SCENARIO_LABELS == {"high": "PCLmax", "low": "PCLmin",
                                             "custom": "自定义"}
        assert POWER_SCENARIO_LABELS == {"high": "Pmax", "low": "Pmin",
                                         "custom": "自定义"}
        assert rat_drivers.RAT_AT_LOCK == {"LTE": "AT*BAND=5",
                                          "WCDMA": "AT*BAND=1",
                                          "GSM": "AT*BAND=0"}
        # GSM 宽表：与 LTE 同形四组合列，PCL 走语义后缀（Power@PCLmax 等）。
        # 开关谱/调制谱是 41 点数组，界面放不下 → 即使 metrics 里为 True
        # 也不出列（数据走报告：txt 章节 + xlsx「开关谱」「调制谱」两页）。
        _gh = wide_headers({"power": True, "freq": True, "orfs_sw": True,
                            "sensitivity": True}, gsm_pcls=[5])
        assert _gh[:4] == ["Band", "BW", "UL/DL Channel",
                            "UL/DL Frequency\n(MHz)"], _gh
        assert "PCL" not in _gh[:4], _gh
        assert "Power@PCLmax\n(dBm)" in _gh, _gh
        assert "Sens@PCLmax\n(dBm)" in _gh, _gh
        assert not any(h.startswith("ORFS") for h in _gh), _gh
        assert any(h.startswith("Sens") for h in _gh), _gh
        # GSM 跨频段 handover：任意两 band 都能切；1800↔1900 内部经
        # 850（优先）/900 中转改 Band Indicator，全程不 CFUN / 不重新注册。
        assert gsm_handover_pair_ok("P_GSM_900", "DCS 1800")
        assert gsm_handover_pair_ok("GSM_850", "PCS 1900")
        assert gsm_handover_pair_ok("DCS 1800", "PCS 1900")   # 经中转
        assert gsm_handover_pair_ok("P_GSM_900", "GSM_850")
        assert gsm_indicator_code("DCS 1800") == "G18"
        assert gsm_indicator_code("PCS 1900") == "G19"
        assert gsm_indicator_code("P_GSM_900") is None
        # 规则 3：四 band 场景必须回到 850 改 indicator，不是 900。
        assert gsm_transit_band({"bands": ["GSM_850", "P_GSM_900"]})[1] == "G085"
        # 只勾 900/1800（无 850）时才退到 900。
        assert gsm_transit_band({"bands": ["P_GSM_900"]})[1] == "G09"
        class _HoScpi:
            def __init__(self):
                self.cmds = []
            def write(self, cmd):
                self.cmds.append(cmd)
            def query(self, cmd, timeout=None, expect=None):
                return "CEST" if "CSWitched:STATe" in cmd else ""
        _ho_scpi = _HoScpi()
        _ho_log = []
        # 900→1800：源是安全频段，先改 indicator=G18 再 handover。
        assert gsm_band_handover(_ho_scpi, {"gsm_handover_indicator_settle": "0"},
                                 "P_GSM_900", "DCS 1800",
                                 698, pcl=5, log=_ho_log.append) is True
        assert "CONF:GSM:SIGN:CELL:BINDicator G18" in _ho_scpi.cmds, _ho_scpi.cmds
        assert "PREP:GSM:SIGN:HAND:TARG G18" in _ho_scpi.cmds, _ho_scpi.cmds
        assert "PREP:GSM:SIGN:HAND:CHAN:TCH 698" in _ho_scpi.cmds, _ho_scpi.cmds
        assert "PREP:GSM:SIGN:HAND:PCL 5" in _ho_scpi.cmds, _ho_scpi.cmds
        assert "CALL:GSM:SIGN:HAND:STARt" in _ho_scpi.cmds, _ho_scpi.cmds
        assert not any("CELL:STAT OFF" in c for c in _ho_scpi.cmds), _ho_scpi.cmds
        # 默认只切 TCH：BCCH 频段/信道不下发（界面不跟随属官方正常行为）。
        assert not any("RFS:CHAN:BCCH" in c or ":BAND " in c
                       for c in _ho_scpi.cmds), _ho_scpi.cmds
        # 规则 3：1800→1900 经 850 中转：先 handover 到 G085，在 850 上改
        # indicator=G19，再 handover 到 G19；不会出现 CELL OFF/CFUN。
        _ho_scpi2 = _HoScpi()
        _ho_log2 = []
        assert gsm_band_handover(
            _ho_scpi2, {"bands": ["GSM_850", "P_GSM_900", "DCS 1800", "PCS 1900"],
                        "gsm_handover_indicator_settle": "0"},
            "DCS 1800", "PCS 1900", 512, log=_ho_log2.append) is True
        assert _ho_scpi2.cmds.count("CALL:GSM:SIGN:HAND:STARt") == 2, _ho_scpi2.cmds
        assert _ho_scpi2.cmds.index("PREP:GSM:SIGN:HAND:TARG G085") < \
            _ho_scpi2.cmds.index("CONF:GSM:SIGN:CELL:BINDicator G19") < \
            _ho_scpi2.cmds.index("PREP:GSM:SIGN:HAND:TARG G19"), _ho_scpi2.cmds
        assert not any("CFUN" in c or "CELL:STAT OFF" in c
                       for c in _ho_scpi2.cmds), _ho_scpi2.cmds
        # 两段 ho 之间必须留稳定等待（模拟手动切换的数秒间隔）：中转后与
        # 改 indicator 后各一次，否则 UE 来不及消化 indicator 变化，切到
        # 1900 后掉回 850（2026-12-09 09:30 日志实证）。
        _settle_sleeps = []
        _orig_sleep = globals()["time"].sleep
        try:
            globals()["time"].sleep = lambda s: _settle_sleeps.append(s)
            _ho_scpi7 = _HoScpi()
            assert gsm_band_handover(
                _ho_scpi7,
                {"bands": ["GSM_850", "P_GSM_900", "DCS 1800", "PCS 1900"],
                 "gsm_handover_indicator_settle": "2"},
                "DCS 1800", "PCS 1900", 512, log=_ho_log.append) is True
        finally:
            globals()["time"].sleep = _orig_sleep
        assert sum(1 for s in _settle_sleeps if abs(float(s) - 2.0) < 1e-6) == 2, \
            _settle_sleeps
        # 单段路径（850→1900 两频段）改 indicator 后也必须等待一次：
        # 2026-12-09 09:52 现场 log 单段无等待 → UE 掉回 850、TX 全 Rel=4。
        _settle_sleeps2 = []
        try:
            globals()["time"].sleep = lambda s: _settle_sleeps2.append(s)
            _ho_scpi8 = _HoScpi()
            assert gsm_band_handover(
                _ho_scpi8,
                {"bands": ["GSM_850", "PCS 1900"],
                 "gsm_handover_indicator_settle": "3"},
                "GSM_850", "PCS 1900", 512, log=_ho_log.append) is True
        finally:
            globals()["time"].sleep = _orig_sleep
        assert sum(1 for s in _settle_sleeps2 if abs(float(s) - 3.0) < 1e-6) == 1, \
            _settle_sleeps2
        # 未勾选任何中转 band → 1800↔1900 回退重建。
        _ho_scpi3 = _HoScpi()
        assert gsm_band_handover(_ho_scpi3, {"bands": ["DCS 1800", "PCS 1900"]},
                                 "DCS 1800", "PCS 1900", 512,
                                 log=_ho_log.append) is False
        # --- band 名归一：显示名与配置键都要能落到 CMW 代号 ---
        # rat_drivers.gsm_cmw_band() 对 850/900 的显示名会原样返回
        # （'GSM 850'→'GSM 850'），重建路径若直接用它会下发非法的
        # `BAND GSM 850`（仪表 -222、小区起不来）。gsm_band_code() 负责归一。
        assert gsm_band_code("GSM 850") == "G085", gsm_band_code("GSM 850")
        assert gsm_band_code("P-GSM 900") == "G09", gsm_band_code("P-GSM 900")
        assert gsm_band_code("GSM_850") == "G085"
        assert gsm_band_code("P_GSM_900") == "G09"
        # 混合写法（下划线+空格，现场/自检曾出现）也必须归一到 G09，
        # 否则 1800→1900 中转选到 850，甚至查不到代号直接回退重建。
        assert gsm_band_code("P_GSM 900") == "G09", gsm_band_code("P_GSM 900")
        assert gsm_band_code("P-GSM_900") == "G09"
        assert gsm_band_code("DCS 1800") == "G18"
        assert gsm_band_code("PCS 1900") == "G19"
        # --- handover 必须把 RFS 的 BCCH/TCH 显式设到目标频段 ---
        # CMW 的 HAND:TARGet 只决定 TCH/PDCH 的目标频段、不含 BCCH；只有重建
        # 路径才会让仪表自动挪 BCCH。不补这条，UE 读的仍是旧频段 SI6 →
        # 1900 上行欠载（2026-12-08 11:19 实测 Reliability=4）。
        _ho_scpi4 = _HoScpi()
        assert gsm_band_handover(_ho_scpi4, {"gsm_handover_bcch": "1"},
                                 "P_GSM_900", "DCS 1800", 698, pcl=5,
                                 log=_ho_log.append) is True
        assert "CONF:GSM:SIGN:BAND G18" in _ho_scpi4.cmds, _ho_scpi4.cmds
        assert "CONF:GSM:SIGN:RFS:CHAN:TCH 698" in _ho_scpi4.cmds, _ho_scpi4.cmds
        assert "CONF:GSM:SIGN:RFS:CHAN:BCCH 722" in _ho_scpi4.cmds, _ho_scpi4.cmds
        # 1800→1900 两段各自都要设本段频段的 BCCH（TCH 512 → BCCH 536）
        _ho_scpi5 = _HoScpi()
        # 中转 band 必须是 850（优先）而非 900：gsm_band_code() 若把键名本身
        # 当代号返回，中转判定会失效（旧实现曾在同一输入下时而 G085 时而
        # P_GSM_900）。先归一后查表的实现必须稳定给出 G085。
        assert gsm_transit_band(
            {"bands": ["GSM_850", "P_GSM_900", "DCS 1800", "PCS 1900"]},
            exclude=("G19", "G18"))[1] == "G085"
        assert gsm_transit_band(
            {"bands": ["GSM 850", "P-GSM 900", "DCS 1800", "PCS 1900"]},
            exclude=("G19", "G18"))[1] == "G085"
        assert gsm_band_handover(
            _ho_scpi5, {"bands": ["GSM 850", "P_GSM 900", "DCS 1800", "PCS 1900"],
                        "gsm_handover_bcch": "1",
                        "gsm_handover_indicator_settle": "0"},
            "DCS 1800", "PCS 1900", 512, log=_ho_log.append) is True
        assert _ho_scpi5.cmds.count("CALL:GSM:SIGN:HAND:STARt") == 2, _ho_scpi5.cmds
        # 目标段 BCCH 必须落在 1900 的合法信道（TCH 512 → BCCH 536）；
        # 中转段则设 900/850 自己的 BCCH（不与 512~810 重叠）。
        assert "CONF:GSM:SIGN:RFS:CHAN:BCCH 536" in _ho_scpi5.cmds, _ho_scpi5.cmds
        _bcchs = set(c for c in _ho_scpi5.cmds if "RFS:CHAN:BCCH" in c)
        assert len(_bcchs) == 2, _ho_scpi5.cmds
        # 中转段必须真的走 850（G085）：改 indicator 要在 ARFCN 不与 512~810
        # 重叠、且与初始化 BCCH 相同的频段上做，850 优先、900 次之。
        assert "PREP:GSM:SIGN:HAND:TARG G085" in _ho_scpi5.cmds, _ho_scpi5.cmds
        # 关掉开关后不再下发 BCCH（现场 A/B 对照用）
        _ho_scpi6 = _HoScpi()
        assert gsm_band_handover(_ho_scpi6, {"gsm_handover_bcch": "0"},
                                 "P_GSM_900", "DCS 1800", 698, pcl=5,
                                 log=_ho_log.append) is True
        assert not any("RFS:CHAN:BCCH" in c for c in _ho_scpi6.cmds), _ho_scpi6.cmds
        # --- 重建兜底：1800→1900 必须先经 850 中转改 indicator，再重建到 1900 ---
        _orig_retune = globals().get("retune_cell")
        _rec_calls = []

        def _fake_retune(_scpi, _cfg, _band, _bw, _earfcn, log=None,
                         for_tx=False):
            _rec_calls.append((_band, _bw, _earfcn))
            return True
        try:
            globals()["retune_cell"] = _fake_retune
            _rb_scpi = _HoScpi()
            _rb_ok = gsm_rebuild_with_transit(
                _rb_scpi,
                {"bands": ["GSM 850", "P-GSM 900", "DCS 1800", "PCS 1900"]},
                "PCS 1900", "200kHz", 512, log=_ho_log.append)
        finally:
            globals()["retune_cell"] = _orig_retune
        assert _rb_ok is True, _rb_ok
        assert len(_rec_calls) == 2, _rec_calls
        assert gsm_band_code(_rec_calls[0][0]) == "G085", _rec_calls
        assert gsm_band_code(_rec_calls[1][0]) == "G19", _rec_calls
        assert "CONF:GSM:SIGN:CELL:BINDicator G19" in _rb_scpi.cmds, _rb_scpi.cmds
        # 频谱项仍是「只写报告」：但**要有勾选框**（决定这轮测不测），
        # 只是不在结果表占列 → 占列键列表里必须没有它们。
        assert report_only_metric_keys_now() == ["orfs_sw", "orfs_mod"], \
            report_only_metric_keys_now()
        assert "orfs_sw" in all_metric_keys_now() and \
            "orfs_sw" in tx_metric_keys_now(), all_metric_keys_now()
        assert "orfs_sw" not in tx_table_metric_keys_now() and \
            "orfs_mod" not in tx_table_metric_keys_now(), tx_table_metric_keys_now()
        _tip = report_only_metric_tip("orfs_sw")
        assert ("开关谱" in _tip and "xlsx" in _tip and "txt" in _tip
                and "不显示" in _tip and "勾选" in _tip), _tip
        _tipm = report_only_metric_tip("orfs_mod")
        assert "调制谱" in _tipm and "dB" in _tipm, _tipm
        # 灵敏度判据量名与电平列名随制式：GSM=BER / Cell Power
        assert sens_metric_label() == "BER", sens_metric_label()
        assert sens_level_label() == "Cell Power(dBm)", sens_level_label()
        # 结果/日志文件名前缀必须跟制式一致
        assert rat_file_prefix() == "GSM", rat_file_prefix()
        assert rat_file_prefix("WCDMA") == "WCDMA" and rat_file_prefix("xx") == "LTE"
        assert rat_drivers.verify_commands(_wp), "WCDMA 命令自检清单不能为空"
        assert ui_bw_choices() == ["B014"] and bw_label("B014") == "200kHz"
        assert channel_header() == "ARFCN"
        assert metric_display_label("maxpower") == "功率"
        assert metric_display_label("orfs_sw") == "开关谱"
        assert tx_metric_keys_now() == ["power", "freq", "phase",
                                        "orfs_sw", "orfs_mod"]
        set_rat("LTE")
        assert RAT is None and ALL_BANDS == _lte_bands, "切回 LTE 必须完全恢复"
        assert conn_query() == CONN_RECHECK_QUERY_LTE
        assert ui_bw_choices() == BW_CHOICES and bw_label("B050") == "5MHz"
        assert channel_header() == "DL Channel"
        assert tx_metric_keys_now() == ["maxpower", "aclr", "evm", "freqerr"]
        assert tx_table_metric_keys_now() == tx_metric_keys_now()
        assert sens_metric_label() == "Throughput", sens_metric_label()
        assert sens_level_label() == "RS EPRE(dBm/15kHz)", sens_level_label()
        assert rat_file_prefix() == "LTE" and report_only_metric_keys_now() == []
        # 回切 LTE 后 AT 锁网指令恢复为 AT*BAND=5（WCDMA 期间应是 AT*BAND=1）
        assert rat_at_lock_cmd({"at_lock_enable": "1"}) == "AT*BAND=5"
        # --- 测试场景复选（Pmax/Pmin/自定义）与自定义功率范围 ---
        assert normalize_power_scenarios("both") == ["high", "low"]
        assert normalize_power_scenarios(["low", "custom", "high"]) == \
            ["high", "low", "custom"], "复选场景必须按固定顺序归一"
        assert scenario_shadow_mode(["high", "low"]) == "both"
        assert scenario_shadow_mode(["custom"]) == "custom"
        assert parse_power_mode("custom:-10") == ("custom", -10.0)
        assert power_mode_label("custom:-10") == "-10dBm"
        assert _scenario_tag("custom:-10") == "@-10dBm"
        _cr = normalize_power_custom_ranges(
            {"B2": {"B100": [[-20, -18], [-19, -15]], "*": [[0, 0]]}})
        assert _cr["B2"]["B100"] == [[-20, -15]], "相邻段应合并"
        assert custom_power_dbm_list("B2", "B100", {"power_custom_ranges": _cr}) == \
            list(range(-20, -14)), "闭环功率逐整数 dBm 展开"
        assert power_scenario_modes(
            {"power_scenarios": ["high", "custom"], "power_custom_ranges": _cr},
            "B2", "B100") == ["high"] + ["custom:%d" % v for v in range(-20, -14)]
        # 全局项 '*'/'*' = 所有频段所有带宽共用；个别频段自己有设置时优先
        _cr_all = normalize_power_custom_ranges({"*": {"*": [[-5, -5]]},
                                                 "B2": {"B100": [[3, 3]]}})
        _c = {"power_scenarios": ["high", "custom"], "power_custom_ranges": _cr_all}
        assert custom_power_dbm_list("B2", "B100", _c) == [3], "个别频段优先于全局"
        assert custom_power_dbm_list("B2", "B200", _c) == [-5], "同频段未设的带宽走全局"
        assert custom_power_dbm_list("OB20", "B150", _c) == [-5], "没设过的频段走全局"
        assert custom_power_dbm_list("B3", "B050", _c) == [-5], "没设过的频段走全局"
        assert "custom:-5" in configured_power_modes(_c), "全局档位必须进表头"
        assert "custom:3" in configured_power_modes(_c), "个别频段档位也在"
        # --- TX/RX 两段式执行序列 ---
        _cb = [("OB20", "B150", "低", 6225), ("OB20", "B150", "中", 6300)]
        _txk = {"maxpower", "evm", "aclr", "freqerr"}
        _ph, _sq = plan_phase_sequence(_cb, _txk | {"sensitivity"}, _txk, True)
        assert _ph == ["tx", "rx"], _ph
        assert [s[0] for s in _sq] == ["tx", "tx", "rx", "rx"], "先跑完全部 TX 再跑灵敏度"
        assert [s[1] for s in _sq] == [1, 2, 1, 2], "两段各自从组合 1 开始"
        # 只勾一类指标 / phase_split=0 → 单遍执行，行为与旧版一致
        assert plan_phase_sequence(_cb, _txk, _txk, True)[0] == ["both"]
        assert plan_phase_sequence(_cb, {"sensitivity"}, _txk, True)[0] == ["both"]
        assert plan_phase_sequence(_cb, _txk | {"sensitivity"}, _txk, False)[0] == ["both"]
        # RX 段明细追加在 TX 段之后，合并时按组合覆盖（灵敏度那条更完整）
        _it = [{"combo": "a", "data": {"s": 1}},
               {"combo": "b", "data": {"s": 2}},
               {"combo": "a", "data": {"s": 1, "sens": -100.5}}]
        _mg = merge_phase_items(_it, 2)
        assert len(_mg) == 2 and _mg[0]["data"].get("sens") == -100.5
        assert _mg[1]["data"]["s"] == 2, "没补灵敏度的组合保留 TX 段记录"
        assert len(merge_phase_items(_it[:2], 2)) == 2, "单遍模式不得改变条数"
        set_rat("GSM")
        assert gsm_pcl_list_for("GSM_850", {
            "power_scenarios": ["high", "low", "custom"],
            "gsm_pcl_ranges": {"GSM_850": [[7, 8]]}}) == [5, 7, 8, 19], \
            "GSM 复选场景应取各档 PCL 并集"
        set_rat("LTE")
        # --- xlsx/txt 的独立 Limit 列 ---
        _allm = {k: True for k in METRIC_KEYS}
        _lh, _ld = xlsx_limit_columns(wide_headers(_allm, "high", True),
                                      {"evm_lim": "17.5", "aclr_lim": "30",
                                       "freq_lim": "100"}, "LTE")
        for _hn in ("EVM Limit\n(%)", "FreqErr Limit\n(Hz)", "ACLR Limit\n(dB)"):
            assert _hn in _lh, (_hn, _lh)
        assert xlsx_limit_cell_value(
            _ld[_lh.index("EVM Limit\n(%)")], {"evm_lim": "17.5"}, "") == "17.5"
        set_rat("GSM")
        _gh, _gd = xlsx_limit_columns(
            wide_headers({k: True for k in all_metric_keys_now()}, "high", True),
            {}, "GSM")
        assert "FreqErr Limit\n(Hz)" in _gh and "PhaseErr Limit\n(deg)" in _gh, _gh
        _fv = xlsx_limit_cell_value(
            _gd[_gh.index("FreqErr Limit\n(Hz)")], {},
            "GSM 850 / 200kHz / 低(CH128) / PCL5")
        assert isinstance(_fv, float) and 0 < _fv < 200, _fv
        set_rat("LTE")
        print("[selftest] 多制式 OK | LTE 基线/WCDMA/GSM/PCL 场景/AT锁网/命令树/回切恢复")
    print("selftest OK | 命令校验通过 | 结果行=%d | 导出=%s" % (len(rows), "OK" if ok else err))
    # VISA 只是可选项：本机没装运行库时 LAN 通路照常可用，仅 GPIB/USB 不可用
    print("[selftest] 地址识别 OK | VISA 运行库：%s"
          % ("可用（支持 GPIB/USB 资源串）" if visa_available()
             else "未安装（仅 LAN Raw Socket 可用）"))


def run_demo():
    cfg = dict(CONFIG_DEFAULTS)
    cfg["metrics"] = {k: True for k in METRIC_KEYS}
    cfg["bands"] = ["OB2"]
    cfg["band_bws"] = {"OB2": ["B100"]}
    cfg["bws"] = ["B100"]
    data = demo_measurement(cfg)
    limits = {"evm_lim": "17.5", "aclr_lim": "30", "freq_lim": "100"}
    print("演示结果（B2 / 10MHz，低/中/高三信道，指标按列）")
    headers = wide_headers()
    print(" | ".join(headers))
    td = os.path.join(RESULT_DIR, "demo")
    os.makedirs(td, exist_ok=True)
    items = []
    for label, _ch in [(("B2 / 10MHz / %s(CH%d)" % (p, e)), e)
                       for p, e in band_channels("OB2", "B100")]:
        wide = make_wide_row(label, data, limits)
        print(" | ".join(wide))
        rows = make_rows(data, limits)
        items.append({"combo": label, "data": data, "rows": rows, "wide": wide})
    result = {"time": datetime.datetime.now().isoformat(timespec="seconds"),
              "cfg": cfg, "items": items}
    ok, err = export_results(
        result, os.path.join(td, "demo.xlsx"), os.path.join(td, "demo.txt"))
    print("\n示例报告已生成: %s (%s)" % (td, err or "xlsx+txt"))


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------

HELP_TEXT = r"""使用要点（依据 CMW500 Operating Manual 2.0.10 / E36300 编程指南）

1. 连接
   - 网线接 CMW500 后面板 LAN(REMOTE) 口，Data Port 默认 5025。
   - 电源 E36312A 走 LAN socket 5025、LF 结尾，复用同一套传输。
   - 电源 E3631A 没有 LAN，只有 GPIB / RS-232；本工具走 GPIB：电源型号选
     E3631A、接口选 GPIB、地址填主地址数字（出厂 5），需 GPIB 卡 + NI-488.2
     或 Keysight GPIB 驱动。程控语法自动切换为 APPL/OUTP（老机不认 (@n)）。
   - 电源 66300 系列（66319/66321/66309/66311/66111）同样只有 GPIB（部分机型
     另有 RS-232），出厂地址 5；型号选「66300系列」后接口自动切到 GPIB。
     主输出 OUT1=0~15V/3A，辅助 OUT2=0~12V/1.5A（仅 66319/66309 有），
     命令用 VOLT/CURR/OUTP（OUT2 用 VOLT2/CURR2/OUTP2），CURR 按手册最大限流
     下发（3.0712A/1.52A），读回用 MEAS:CURR?（OUT2 用 MEAS:CURR2?）。
   - IP/端口/RF口/电压等全部自动保存到 config.json，下次启动自动恢复。

1a. AT 控制（USB 串口 / 手动 debug）
   - 位置：CMW500 配置行右侧「AT 控制」框。点【检测】枚举全部 COM 口并填入
     下拉框，默认选中描述为 modem device 的口（排除 modem device2 等次级口）；
     每次点【检测】都会重新按该规则选择，之后手动选的口同样写入 config.json，
     下次启动沿用；启动静默枚举不覆盖已保存选择，USB 换口导致 COM 号变化时
     自动回落默认口。
   - 用法：指令框输入 AT 指令（如 AT+CFUN?、AT+CFUN=0、AT+CFUN=1）后点
     【发送】或回车。支持多条指令依次执行，用 ; 分隔（如
     AT+CFUN=0; AT+CFUN=1），同一串口会话内逐条下发，单条失败不中断后续。
     后台线程执行，日志实时回显（[AT] COMx > 指令 / [AT] COMx < 响应），
     读到 OK/ERROR 或 8s 超时为止，不阻塞测量。
   - 输入框内容自动保存（关闭工具/每次发送后写入 config.json），下次启动恢复。
   - 自动恢复：RX 测试掉线重注册时（硬掉线/快切未回网），若 AT 口可用会自动
     下发 CFUN=0→1 强制 UE 重注册（强信号下秒级回网），未生效再回退重建小区；
     config.json 的 at_auto_recover=0 可禁用，at_recover_wait 控制回网等待。
   - 典型 debug：CFUN=0（关 RF）→ CFUN=1（重新搜网注册仪表），强制 UE
     主动重注册，替代被动等自恢复；CEREG?/CSQ 查看 UE 侧注册状态与信号。
   - 串口按次打开关闭（115200），指令执行期间【发送】按钮禁用防重入。

2. 测试流程（信令模式）
   ① 填好 CMW500 与电源两行配置；在「频段与带宽」表里勾选多个频段，
      再逐行勾选各频段要测的带宽，或直接点表头带宽复选框整列一次生效
      （灰色 — = 该频段不支持此带宽）；最后勾选要测的指标；
   ② 点【初始化仪表】：连接两台仪器 → 复位 → 配置 LTE 信令小区
      (BAND/带宽/DL功率/UL PMAX/RMC) → 开小区 → 让 DUT 附着建连接
      → 电源下发电压并开启输出；
   ③ 先选【测试场景】：Pmax / Pmin / Pmax+Pmin（TX/RX 公用），再勾选
      TX 指标（功率/ACLR/EVM/频率误差）与 RX 指标（灵敏度）；
   ④ 点【开始测量】：按「每个已选频段各自勾选的带宽」从 R19 信道表取
      低/中/高三个 DL EARFCN
      （已按带宽内缩 B/2，见对照表），逐组合按所选场景设置 UE 上行
      功率档，再用 CSPath 测该场景的 TX 指标；灵敏度探底（下行功率从高到低
      扫描，找 Throughput≥95% 的最低电平）也在同一场景下进行；
   ⑤ 测完弹窗提示，并自动在 result/ 目录生成 时间戳.xlsx 和 .txt。
      报告为宽表：一行一个频段/带宽/信道，只列勾选的指标；
      「Pmax+Pmin」时 TX 指标拆成 @Pmax/@Pmin 双列，灵敏度两列 + Desense。
   ★ 暂停/继续：测量中点【暂停】，线程在当前组合测完后停下（已测数据全部
     保留、界面保持不动），按钮变成【继续】；点【继续】直接从断点接着测。
     暂停粒度为一个完整组合，不打断单个指标/灵敏度的 SCPI 测量序列。
   ★ 停止：测量中点【停止】（会二次确认），同样在当前组合测完后收尾 ——
     保存断点 + 额外导出一份带明细的 *_partial 报告，仪表/电源保持连接。
     以前只能强关工具才能中止，重开还要重新初始化，现在不用了。
   ★ 断点续测：每测完一个组合立即把结果写进 state\checkpoint.json
     （明细 checkpoint.items.jsonl 逐条追加 + 进度原子写），关窗口/掉电/崩溃/
     暂停/停止都不丢已完成的数据。下次启动工具时若发现未完成断点，且频段/
     带宽/指标/场景/RF口/门限与断点完全一致，弹窗给出三个选择：
     【继续续测】/【从头重新测】/【稍后再说】——**不再倒计时自动开跑**，
     选【继续续测】才按待测的第一个组合建网初始化并接着测，已完成的行会回填
     到结果表，跑完后合并导出成一份完整报告，断点自动清除。
     配置不一致时不会续测（避免两套口径拼进同一份报告）；点【开始测量】
     会提示「续测 / 从头测」。配置项：auto_resume / auto_resume_max_hours
     （auto_resume_delay 已废弃）。
   ★ 过程中同步保存：测试还在跑的时候，已完成的结果就会实时落到
     result\LTE_<stamp>_partial.txt（每个组合结束即刷新，<10ms）和
     _partial.xlsx（每 50 个组合或 10 分钟重建一次，7096 行一次约 4s）。
     文件头标明「过程中快照·尚未跑完」和完成百分比，中途随时可以打开看进度，
     不含「灵敏度探底」明细页（10 万行太重）。整轮跑完导出正式报告后这两个
     文件自动删除。配置项：partial_save / partial_every / partial_interval。

3. 指标说明
   - 功率 / ACLR / EVM / 频率误差：连接态下 Multi Evaluation
     测 DUT 上行（FETC:LTE:MEAS:MEV，手册 21.5.3），在所选测试场景的
     功率档下测得（Pmax 场景即 TPC MAXPower 满功率）。
   - 电压 / 电流：电源启用且勾选了 TX 指标时默认同步记录，无需勾选；两款电源都读
     MEAS:CURR? <通道>/MEAS:VOLT? <通道>（测量前读待机、测量时读发射），返回
     单位 A，工具统一 ×1000 存 mA。只测 RX 灵敏度（未勾任何 TX 指标）时，
     电压/电流列不显示。
   - E3631A 注意：OUTP ON 会打开全部三路输出，P25V/N25V 请保持 0V 或不接负载；
     两路 ±25V 不要开 TRACk 跟踪。N25V 填幅值，工具自动按下发负电压。
     结果表组合列 = 频段 / 带宽 / DL Channel（工具实际下发的是 DL EARFCN，
     即 CONF:LTE:SIGN:RFS:CHAN:DL；TDD 频段 UL/DL 同频，仍按 DL 口径）/
     UL RB配置（LCRB@RBstart，取自本地
     ul_cfg.json，3GPP TS 36.521-1 表 7.3.5-2；无数据显 '—'）/
     3GPP灵敏度Limit(dBm)（本地 refsens.json 的 REFSENS，FullBW 口径），固定显示；
     其后只列勾选的指标（TX：电压 → 电流 → 功率 → ACLR → EVM RMS → 频率误差；
     RX：灵敏度），未勾选的指标列不显示；TX 列名带 @Pmax/@Pmin 场景标注，
     「Pmax+Pmin」时 TX 拆双列，末尾为大功率灵敏度 / 小功率灵敏度 /
     Desense(=大功率-小功率) 三列。
     电源功率(W) 与 EVM Peak 不再显示（原始值仍在内部明细里备查）。
   - 灵敏度：CONF:LTE:SIGN:DL:RSEPre:LEVel 扫描 + INIT/FETC:EBLer
     （手册 23.4.2 / 23.5.10）。判定量 = FETC:LTE:SIGN:EBLer:REL? 第 5 值
     Throughput(%)（idx 4），Throughput ≥ 95%（config 的 sens_throughput 可改）
     判 PASS，与 ASRrun 参考工具/3GPP 36.521-1 判据一致。
     单点单次查询，不再查 RELative?（减少 SCPI 往返、避免响应错位）；
     明细页记录每点 Throughput 供核对。
     ★ 功率口径：仪器设置的是 RS EPRE(dBm/15kHz)，报告的灵敏度是
       Full Cell BW Pow(dBm)，按手册 23.3.6 换算 FullBW=RS+10log10(12*N_RB)
       （10MHz 即 +27.78dB；-110 RS EPRE 仅 -82.2dBm，远非灵敏度）。
     ★ 扫描策略：三级扫描 粗步(5dB)→中步(1dB)→精步(0.1dBm)，越拐点逐级回退
       精扫，精度 0.1dBm，兼顾速度与精度。首个信道用该频段/带宽的 3GPP 理论
       REFSENS(实测误差<1dB)作种子，从理论值+3dB 起步，跳过 -85 起的强信号
       空扫（省约 13s）；理论偏差大时仍能粗扫到全局下限，不会探不到底。
       同频段同带宽后续信道从上一信道灵敏度上方(默认+3dB)窄窗口续扫，
       不重复全窗（三信道实测差异通常 <1dB）。
     ★ 扫描下限默认 -135dBm RS EPRE（10MHz REFSENS 约 -97dBm FullBW，
       对应 RS EPRE 约 -125），高级参数可改 coarse/near/margin/span。
     ★ 低带宽灵敏度受 CMW 低电平输出底噪限制（真机 2026-11-23 B5 实证：
       1.4MHz 与 3MHz 的 FullBW 灵敏度几乎相同——拐点总功率恒定约 -101dBm，
       1.4MHz 比理论差约 4dB，均为 CMW 输出底噪钳位，非 UE 真实灵敏度）。
       需测 1.4/3MHz 真实灵敏度时：CMW 输出口串接固定衰减器（建议 30~40dB），
       并在 RX 指标框填「外部衰减(dB)」——初始化时经 EATT:OUTP/EATT:INP 成对
       补偿（手册 p.1729），DL/UL 电平自动换算，报告仍为 UE 天线口电平。
     灵敏度前按 3GPP TS 36.521-1 表 7.3.5-2 切 UDCH 精确配置参考信道 RB：
     UL = LCRB@RBstart（逐 band/带宽查 specs/LTE/ul_cfg.json），DL = 满 RB@0；
     测完自动切回 RMC。切 STYP 会使 UE 掉线，工具会主动发 CALL:PSW:ACT CONN
     触发重新附着（被动等待无效，真机已验证）。
     ★ 测试场景（TX/RX 公用，UE 上行发射功率；小功率会影响灵敏度 desense）：
       大功率 = TPC:SET MAXPower（UE 升到最大功率，约 23dBm）；
       小功率 = UPLink:TPC:CLTPower <P> + UL:TPC:SET CLOop（闭环功率，
                 默认 -10dBm，范围 -50~23dBm，见手册 p.1711/1752/1753）；
       大+小功率 = 每信道按两档各测一遍，分别缓存热点，结果表出两列灵敏度
                   （大功率灵敏度FullBW / 小功率灵敏度FullBW），并在末尾加一列
                   Desense(dB) = 大功率灵敏度 - 小功率灵敏度。
       切功率档前同样把电平拉回强信号，避免弱信号切换掉线。
     注意：UDCH 需 CMW-KS510 选件；无此选件时仪表会拒绝 STYP UDCH。
   - 频段界面显示 B1/B2/…，带宽显示 1.4MHz/3MHz/5MHz/10MHz/15MHz/20MHz；
     下发给仪表的 SCPI 仍用 CONF:LTE:SIGN:BAND OB<n> 与
     CONF:LTE:SIGN:CELL:BAND:DL B0xx（CMW500 固定语法，不能改）。
   - 频段清单、各频段支持的带宽、低/中/高信道全部取自本目录
     specs\LTE\bands.json（RF Band Tool / 3GPP R19 的本地快照，随工具一同复制）。
     工具运行与刷新只读本目录，不访问任何外部路径；该文件缺失时回退
     lte_channels.json 全量快照，再回退内置兜底表。
   - 【测试信道】是 TX/RX 公共设置，三种信道集互斥，一次只能选一个：
     • 【三信道】每个 (频段,带宽) 只测低/中/高三点（默认快速模式）；
     • 【全信道】按 TS 36.101 口径枚举该带宽下全部合法 DL EARFCN
       （离频段边缘 ≥ B/2）。例如 B1/10MHz = CH50~550 共 501 点，
       耗时约为三信道的 167 倍，仅用于全面摸底；
     • 【自定义范围】勾选后点【设置范围】，为每个已勾选的
       频段×带宽填首末 DL EARFCN，范围内的合法信道全部测；未设置的组合
       回退到默认三信道；
     信道集对所有已勾选指标生效——TX 的功率/ACLR/EVM/频率误差与 RX 的
     灵敏度都在同一批信道点上测；即使只勾 TX，也能指定全信道/自定义范围。
     与【RX 指标 → 灵敏度】完全独立：后者只决定测不测灵敏度。
     运行 python refresh_lte_channels.py 可刷新快照与对照表。
     鼠标悬停频段复选框可查看该频段支持的带宽与三个信道。
   - 每个频段可独立选择不同带宽（例如 B1 只测 10MHz，B2 测 1.4/5/20MHz），
     测试项 = 各频段自己勾选的带宽，不再做全局 频段×带宽 笛卡尔积。
     FDD+TDD 全部列出；按 频段×该频段带宽×低/中/高三信道 依次测量，
     报告一行一个组合、指标按列。
   - 【批量】先勾选多个频段，再点表头某个带宽的复选框，即可让这些频段
     一次性全部选上（或全部取消）该带宽，无需逐行点选；只作用于已勾选
     且支持该带宽的频段，灰色表头表示当前没有可作用的频段。
     三个按钮可批量「最小带宽 / 全部带宽 / 清空选择」；
     「最小带宽」把已勾选频段各自改为最小支持带宽（如 B1 取 5MHz、B2 取 1.4MHz），
     清掉这些频段原先勾选的其它带宽；未勾选频段不受影响。
     「清空选择」会同时取消已勾选的频段与全部带宽，一键恢复空白选择状态。
   - 勾选某频段时默认【只勾 10MHz】（不再是自动全选所有支持带宽）；
     不支持 10MHz 的频段（B31/B51/B54/B72/B73/B87/B88/B106）默认勾
     最接近的支持带宽（5MHz 或 3MHz）并在状态栏提示。
     已手动勾过带宽的频段保持原样；想恢复默认可先点「清空选择」再重勾，
     「最小带宽」/「全部带宽」按钮可一次批量改写已勾选频段。
     表格可滚动，鼠标悬停频段名可查看支持的带宽与三个信道；
     顶部汇总实时显示 已选频段数 / 频段-带宽组合数 / 实际测试点数。
   - 低/中/高信道按当前带宽内缩 B/2（TS 36.101 5.7.3），保证整条
     信道落在频段内，不能取频段范围两端：
       例 B1 / 10MHz = CH50 / CH300 / CH550，而非 CH0 / CH299 / CH599。
     仅测该频段实际支持的带宽，不支持的组合自动跳过并在日志注明；
     窄频段下三点重合时去重（只测一次）。UL 信道由仪表自动换算。
     完整对照表见《LTE频段_带宽_高中低信道对照表.txt》。
   - 高级参数不再显示在界面上，沿用 config.json / 默认值。

3.1 上行测量无有效结果时（弹窗/日志会给出 Reliability 诊断）
   - FETC 返回数组首位是 Reliability Indicator（手册 p.1736）：
       0=OK | 1=测量超时 | 3=输入过强 | 4=输入上行信号过低(Underdriven)
       6=无触发 | 7=无法解码 | 8=无法同步 | 15=参考频率错误。
   - 若为 4(Underdriven)：CMW 没收到足够强的 UE 上行信号，重点查
       ① UE 是否在 PUSCH 持续发射（电流是否升到发射态）；
       ② 期望标称功率 RFS:ENPower 是否远高于 UE 实际功率（默认 23dBm，
          过高会使输入量程失配而判 Underdriven）；
       ③ 射频连线 / 外部衰减 EATT / RF 口是否与 DUT 一致；
       ④ Uplink Power Control：PUSCh:LEVel / PMAX / TPC MAXPower；
       ⑤ 下行 RS EPRE 是否足够（默认 -80dBm）。
   - 切换信道（同频段同带宽）后连接进入 Signaling in Progress 重同步
     （手册 p.1681）：工具等待 chan_settle，并对首个全 INV 组合重新触发
     测量重试 mev_retry 次。
   - 切换频段/带宽则不同：连接态直接改 BAND 会让 UE 掉线且仪表忙 ~10s
     不响应查询（真机 log 已复现）。工具先尝试快切：改参数+幂等 CELL ON，
     事件驱动等待（小区 ON,ADJ → UE 回网窗口）——UE 跟上即省去重建；
     未跟上则 AT CFUN=0→1 强制重注册（更快更确定），AT 也无效才走
     「关小区→重配→开小区→等 ON,ADJ→CALL:PSW:ACT CONN→等 UE 重新
     ATTACHED」完整重建（手册 p.1732/1733）。
   - 仍全部无效即中止，不生成误导性空报告（手册 p.1680 排查清单）。

4. 手册章节
   - PDF p.139/2671       远程控制 / Direct Socket
   - PDF p.1522~1524      信号路由（CSPath 联合信号路径）
   - PDF p.1528           21.5.3 Multi Evaluation 命令
   - PDF p.1728/1734      23.4.1 小区配置 / 23.4.2 BLER 测试
   - PDF p.1737/1768      23.5.2 连接控制 / 23.5.10 BLER 命令
   - E36311-90008 p.5/17/69  SOUR:VOLT / 通道 / MEAS:CURR?
   - E3631-90002 p.84/96/97  APPLy / INST:SEL / OUTP / MEAS / CURR（老机命令）
   - 66319/66309 User's Guide ch.6/8  VOLT/CURR/OUTP(1|2)、MEAS:CURR?(2)（66300 系列）
"""


def rat_channel_segments(rec):
    """列出频段 DL 信道的**原始分段** [(lo, hi, step, count), ...]。

    GSM 的 E-GSM900 是 0~124 + 975~1023 两段、ER/R-GSM900 同理；WCDMA 的
    B2/B3 等还有一个 step=25 的 additional 段。悬停提示必须按段列出，
    否则展开成列表后写成 "0 ~ 1023（174 点）" 会让人以为中间也全测。
    数据源：GSM 读 rec["segments"]，WCDMA 读 rec["uarfcn"]["dl"]["segments"]，
    段内若带 values 则用其个数（如 WCDMA B2 的 412~687 步长 25 共 12 点）。
    """
    if not isinstance(rec, dict):
        return []
    segs = rec.get("segments")
    if not segs:
        segs = ((rec.get("uarfcn") or {}).get("dl") or {}).get("segments")
    out = []
    for seg in (segs or []):
        try:
            lo, hi = int(seg.get("n_min")), int(seg.get("n_max"))
        except (TypeError, ValueError):
            continue
        if hi < lo:
            continue
        try:
            step = int(seg.get("step") or 1)
        except (TypeError, ValueError):
            step = 1
        if step <= 0:
            step = 1
        vals = seg.get("values")
        cnt = len(vals) if vals else (hi - lo) // step + 1
        out.append((lo, hi, step, cnt))
    return out


def effective_channels_text(band, scan_mode="three", channel_ranges=None,
                            band_bws=None):
    """按当前信道模式列出该频段**实际会测**的信道集（提示与 build_combos 同源）。

    scan_mode = three / full / range；ranges 为 {band:{bw:[首,末]}}，与
    build_combos 收到的 channel_ranges 完全同口径。GSM 双段频段因此也会列出
    按频率排序的 6 点（段1低…段2高），不会只写"低/中/高"或理论全量程。
    """
    lines = []
    if not channel_table().get(band):
        return ["  （该频段无信道表）"]
    bws = list((band_bws or {}).get(band) or [])
    if not bws:
        bws = list(band_supported_bws(band)) or [""]
    label = {"three": "三信道", "full": "全信道",
             "range": "自定义"}.get(str(scan_mode), str(scan_mode))
    lines.append("  实际生效信道（%s）:" % label)
    n_total = 0
    for w in bws:
        rng = ((channel_ranges or {}).get(band) or {}).get(w)
        try:
            if rng:
                chans = range_channels(band, w, rng[0], rng[1])
                tag = "范围 %s~%s" % (rng[0], rng[1])
            elif scan_mode == "full":
                chans = all_band_channels(band, w)
                tag = "全部合法信道"
            else:
                chans = band_channels(band, w)
                tag = "低/中/高"
        except Exception:
            chans, tag = [], "无法计算"
        n_total += len(chans)
        prefix = ("%s " % bw_label(w)) if w else ""
        if len(chans) <= 14:
            body = " / ".join("%s(CH%s)" % (p, c) for p, c in chans) or "—"
        elif chans:
            body = "%s(CH%s) … %s(CH%s)" % (
                chans[0][0], chans[0][1], chans[-1][0], chans[-1][1])
        else:
            body = "—"
        lines.append("    %s%s（%d 点，%s）" % (prefix, body, len(chans), tag))
    if not bws:
        lines.append("    （该频段未勾选带宽）")
    return lines


def band_tip_text(band, scan_mode=None, channel_ranges=None, band_bws=None):
    """频段悬停提示正文：LTE 显示各带宽低/中/高 EARFCN；
    WCDMA/GSM 显示频率范围、双工间隔与 DL 信道（多段频段逐段列出）。
    传 scan_mode 时改用当前**实际生效**的信道集（与 build_combos 同源）。"""
    rec = channel_table().get(band) or {}
    if RAT is not None:
        lines = ["频段 %s" % band_label(band)]
        try:
            fdl_lo = float(rec.get("f_dl_low"))
            fdl_hi = float(rec.get("f_dl_high"))
            lines.append("  DL 频率: %.1f ~ %.1f MHz" % (fdl_lo, fdl_hi))
            ful_lo = float(rec.get("f_ul_low"))
            lines.append("  双工: %s，间隔 %g MHz" %
                         (str(rec.get("duplex") or "FDD"), fdl_lo - ful_lo))
        except (TypeError, ValueError):
            pass
        try:
            chs = RAT.all_channels(rec)
        except Exception:
            chs = []
        segs = rat_channel_segments(rec)
        if segs:
            total = sum(s[3] for s in segs)
            if len(segs) == 1:
                lo, hi, step, cnt = segs[0]
                lines.append("  DL %s: %d ~ %d（全 %d 点%s）" %
                             (channel_header(), lo, hi, cnt,
                              "，步长 %d" % step if step > 1 else ""))
            else:
                # 分段频段（E-GSM900 0~124 + 975~1023 等）：逐段列出来，
                # 不能只写首末（0 ~ 1023）让人以为中间也全测
                lines.append("  DL %s: %d 段 / 全 %d 点" %
                             (channel_header(), len(segs), total))
                for lo, hi, step, cnt in segs:
                    lines.append("    %d ~ %d（%d 点%s）" %
                                 (lo, hi, cnt,
                                  "，步长 %d" % step if step > 1 else ""))
        elif chs:
            lines.append("  DL %s: %d ~ %d（全 %d 点）" %
                         (channel_header(), chs[0], chs[-1], len(chs)))
        else:
            lines.append("  （该频段无可用信道）")
        if scan_mode is not None:
            # 界面悬停：显示当前勾选模式 + 已设范围下真正会下发的信道，
            # 与 build_combos 用同一套函数（自定义范围时不再显示固定 6 点）。
            lines.extend(effective_channels_text(
                band, scan_mode, channel_ranges, band_bws))
        elif is_gsm_rat():
            # 无上下文时（自检/日志用）保留原有三信道示例：每段各 3 点，
            # 双段频段按频率低→高，直接给出 6 个 ARFCN。
            try:
                _pts = RAT.channels_for(rec, 3)
            except Exception:
                _pts = []
            if _pts:
                lines.append("  三信道（每段各 3 点，按频率低→高）:")
                lines.append("    " + " / ".join(
                    "%s CH%d" % (p, ch) for p, ch in _pts))
        lines.append("数据源: 本目录 specs\\%s\\bands.json  3GPP 本地快照" % RAT.key)
        return "\n".join(lines)
    lines = ["频段 %s  支持带宽 / 低·中·高 DL EARFCN:" % band_label(band)]
    for w in BW_CHOICES:
        h = rec.get(w)
        if h:
            lines.append("  %-7s 低 CH%-6d 中 CH%-6d 高 CH%-6d" %
                         (bw_label(w), h[0], h[1], h[2]))
    if len(lines) == 1:
        lines.append("  （该频段无可用带宽）")
    if scan_mode is not None:
        lines.extend(effective_channels_text(
            band, scan_mode, channel_ranges, band_bws))
    lines.append("数据源: 本目录 data\\LTE\\bands.json  3GPP R19 本地快照")
    return "\n".join(lines)


def _attach_band_tip(widget, band, provider=None):
    """频段勾选框/矩阵格子的悬停提示。

    默认静态正文（band_tip_text）；界面传入 provider 时每次弹出都重新求值，
    保证显示的是勾选模式/自定义范围变化后的实际信道集。
    """
    text = provider if provider is not None else (lambda: band_tip_text(band))
    state = {"win": None}

    def show(_e=None):
        if state["win"]:
            return
        win = tk.Toplevel(widget)
        win.wm_overrideredirect(True)
        win.wm_geometry("+%d+%d" % (widget.winfo_rootx() + 16,
                                    widget.winfo_rooty() + widget.winfo_height() + 2))
        ttk.Label(win, text=text() if callable(text) else str(text),
                  background="#ffffe0", relief="solid",
                  borderwidth=1, padding=(8, 5), justify="left").pack()
        state["win"] = win

    def hide(_e=None):
        if state["win"]:
            state["win"].destroy()
            state["win"] = None

    widget.bind("<Enter>", show)
    widget.bind("<Leave>", hide)


def _attach_tip(widget, text, mono=False):
    """通用鼠标悬停提示：鼠标移到 widget 上弹出浅黄说明框，移开即消失。

    text 可以是字符串，也可以是可调用对象（每次弹出时求值，用于随下拉选择变化的提示）。
    mono=True 时用等宽字体渲染，用于贴表格（RF 路径映射表逐列对齐）。
    """
    state = {"win": None}

    def show(_e=None):
        if state["win"]:
            return
        win = tk.Toplevel(widget)
        win.wm_overrideredirect(True)
        win.wm_geometry("+%d+%d" % (widget.winfo_rootx() + 16,
                                    widget.winfo_rooty() + widget.winfo_height() + 2))
        ttk.Label(win, text=text() if callable(text) else text,
                  background="#ffffe0", relief="solid", borderwidth=1,
                  padding=(8, 5), justify="left",
                  font=("Consolas", 9) if mono else None).pack()
        state["win"] = win

    def hide(_e=None):
        if state["win"]:
            state["win"].destroy()
            state["win"] = None

    widget.bind("<Enter>", show)
    widget.bind("<Leave>", hide)


def _attach_hint(entry, var, provider, color="#9aa0a6"):
    """在输入框内显示灰色示例文字（placeholder），空值且未聚焦时可见。

    不写进 textvariable，所以不会被当成配置值保存；提示内容由 provider 动态给出
    （例如接口选 GPIB 时显示「主地址，如 20」，选 LAN 时显示「如 192.168.1.100」）。
    返回一个刷新函数，供接口切换时调用。
    """
    lbl = tk.Label(entry.master, bg="#ffffff", fg=color, bd=0, padx=0, pady=0)

    def refresh(*_args):
        text = provider() if callable(provider) else str(provider or "")
        try:
            focused = entry.focus_get() is entry
        except Exception:
            focused = False
        try:
            disabled = str(entry.cget("state")) == "disabled"
        except Exception:
            disabled = False
        if text and not str(var.get()).strip() and not focused and not disabled:
            lbl.configure(text=text)
            lbl.place(in_=entry, x=4, rely=0.5, anchor="w")
            lbl.lift()
        else:
            lbl.place_forget()

    var.trace_add("write", refresh)
    entry.bind("<FocusIn>", refresh, add="+")
    entry.bind("<FocusOut>", refresh, add="+")
    entry.bind("<KeyRelease>", refresh, add="+")
    lbl.bind("<Button-1>", lambda _e: entry.focus_set())
    refresh()
    return refresh


def _fit_combo_width(combo, values, min_width=10, pad_chars=3):
    """按候选项里最长的显示串自适应下拉框宽度，避免中文/括号被截断。

    ttk 的 width 以「0」字符宽为单位，而中文、全角括号约占 2 个单位，
    按字符数估算必然偏窄；这里用字体实际像素宽度折算，并留出下拉箭头的位置。
    """
    try:
        font = tkfont.nametofont(str(combo.cget("font") or "TkTextFont"))
    except Exception:
        font = tkfont.nametofont("TkTextFont")
    unit = max(1, font.measure("0"))
    widest = max([font.measure(str(v)) for v in values] or [0])
    chars = int(math.ceil(widest / float(unit))) + int(pad_chars)
    return max(int(min_width), chars)


def _three_scan_tip_text():
    """三信道复选框悬停提示正文（每次弹出时按当前制式求值）。"""
    base = "三信道（测试信道，TX/RX 通用）\n"
    if is_gsm_rat():
        return base + (
            "GSM：每段各测低/中/高 3 点（双段频段共 6 点）。\n"
            "多段按频率由低到高排列，位置标签带「段1/段2」前缀：\n"
            "  E-GSM900：段1 CH975/999/1023（925.2MHz 起）、\n"
            "            段2 CH0/62/124（935.0MHz 起）。\n"
            "单段频段仍只测低/中/高 3 点。与【全信道】【自定义】互斥。")
    return base + (
        "每个已勾选频段×带宽只测低/中/高 3 个信道（默认）。\n"
        "与【全信道】【自定义】互斥。")


def _with_effective_tip(base, extra=None):
    """悬停提示正文 = 固定说明 + 当前实际生效信道集（动态求值）。"""
    if extra is None:
        return base
    return lambda: (base() if callable(base) else str(base)) + "\n" + extra()


def _attach_three_scan_tip(widget, extra=None):
    """三信道复选框悬停提示：GSM 双段逐段 3 点，其它制式维持三点。"""
    _attach_tip(widget, _with_effective_tip(_three_scan_tip_text, extra))


def _attach_full_scan_tip(widget, extra=None):
    """全信道复选框悬停提示：说明范围与耗时（与灵敏度开关无关）。"""
    _attach_tip(widget, _with_effective_tip(
        "全信道（测试信道，TX/RX 通用）\n"
        "该频段全部合法 DL 信道逐点测（LTE=EARFCN、WCDMA=UARFCN、\n"
        "GSM=ARFCN），点数多、耗时长。\n"
        "与另两项互斥；取消勾选回退三信道。", extra))


def _attach_range_scan_tip(widget, extra=None):
    """自定义复选框悬停提示。"""
    _attach_tip(widget, _with_effective_tip(
                "自定义（测试信道，TX/RX 通用）\n"
                "点【设置信道范围】为每个频段×带宽填首/末 DL 信道号\n"
                "（LTE=EARFCN、WCDMA=UARFCN、GSM=ARFCN），范围内全测；\n"
                "未设置的组合保持三信道。与另两项互斥。", extra))


def _attach_sensitivity_tip(widget):
    """灵敏度复选框悬停提示：只控制是否测灵敏度，信道集由公共设置决定。"""
    _attach_tip(widget,
                "灵敏度（RX 指标）\n"
                "只控制是否测灵敏度；在哪些信道测，由【测试信道】决定。\n"
                "判据：逐级降 RS EPRE，取 Throughput ≥ 95%（可配）的最低电平。\n"
                "每信道多轮 BLER 测量，耗时较长。")


LOG_BOX_LINES = 15    # 底部运行日志区可见行数（右侧带滚动条可回看历史）
RESULT_VISIBLE_ROWS = 6   # 测试结果区只显示 6 条数据行（表头另计，超出可滚动）
RESULT_HEADER_H = 40      # 结果表表头最小高度（px）；表头行数更多时按行数自动加高
RESULT_HEADER_LINE_H = 17  # 表头单行文本高度（px），用于按行数估算表头高度
RESULT_ROW_H = 23         # 结果表单行实测高度（px）
# 消息队列单轮最多处理多少条：日志爆量（一个组合几百行）时若无上限，
# 主线程会被 _poll_queue 长时间占住 → 窗口假死、按钮点不动。
# 剩余消息在 10ms 后的下一轮继续（队列空时回到 80ms 常规节奏）。
POLL_BATCH_MAX = 300


def wheel_scroll_steps(widget, event, unit=120):
    """把鼠标滚轮事件折算成「滚几格」（正数 = 向下）。

    Windows 上普通滚轮一格是 120，但触摸板 / 高精度滚轮（以及部分罗技驱动）
    单次 delta 可能只有 40、80 甚至 1~7；老写法 `int(-delta / 120)` 对这类设备
    恒等于 0，表现就是「滚轮怎么划都不动」。这里按控件缓存余量，累加够一格才滚，
    余数留给下一次，小 delta 也能顺滑滚动。
    """
    d = int(getattr(event, "delta", 0) or 0)
    if not d:
        return 0
    res = getattr(widget, "_wheel_residue", 0) + d
    steps = int(res / unit)
    widget._wheel_residue = res - steps * unit
    return steps


def _close_tk_window(win):
    """安全关闭 Tk 窗口（重复/已销毁均忽略），供自动消失提示框定时回调使用。"""
    try:
        if win.winfo_exists():
            win.destroy()
    except Exception:
        pass


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("CMW500 LTE 射频指标测试工具（信令模式）")
        # 结果表固定 6 行 + 日志 15 行，窗口按内容高度收紧（不再留大片空白）
        # 右侧按钮改成 3 行 × 2 列后比原来宽了一个按钮（约 110px），
        # 窗口宽度同步 1240 → 1300；批量按钮改四字（最小带宽/全部带宽/清空选择）
        # 后频段区标题行又宽了约 24px，实测 reqwidth=1311，故留到 1320。
        # 制式按钮移到频段区上方新增一行后实测 reqheight=1002，高度 940 → 1010；
        # WCDMA/GSM 简化面板更矮，由 _fit_window_height() 按内容动态收紧。
        self.geometry("1320x1010")
        self.minsize(1180, 860)

        self.scpi = None
        self.psu = None
        self.initialized = False
        self.last_result = None
        self.msg_queue = queue.Queue()
        # AT 口熔断提示：测量线程里判定 AT 口连续零回显后，把提示推进消息队列，
        # 由主线程弹非模态提示 + 红字状态栏（不阻塞测量，也不弹模态框打断）。
        try:
            set_at_breaker_notify(lambda text: self.msg_queue.put(("at_breaker", text)))
        except Exception:
            pass
        # 暂停/停止探针：模块级长等待（AT 恢复 CFUN 等待、切 TDD 前 AT 序列）
        # 靠它立刻响应【暂停】/【停止】，不必等满 60~120s 的窗口。
        try:
            set_run_stop_probe(
                lambda: (self._run_stop_mode or "stop") if self._run_stopped() else "")
        except Exception:
            pass
        self.busy = False
        self._at_busy = False
        self._at_port_detected = ""
        self._at_probing = False      # 启动探测线程是否还在跑（初始化前要等它）
        # AT 串口全局互斥：探测/发送/测量掉线自动恢复共用模块级锁，
        # 避免手动发送与测量恢复同时开同一 COM 口报"资源在使用中"
        self._at_lock = _AT_SER_LOCK

        # 断点续测：_resume_pending = 已确认要续的断点（初始化完成即自动开跑），
        # _resume_start_idx = 初始化小区该按哪个组合建网（续测时不是第 1 个）
        self._resume_pending = None
        self._resume_start_idx = 0
        self._run_created_at = ""
        self._ckpt_warned = False
        # 已写入断点明细的组合数：续测时 = 断点 done（明细已含这些行，不再重复追加）
        self._ckpt_items_written = 0
        # 过程中同步保存的限频状态（每轮重置，保证新一轮第一个组合就落一份）
        self._snap_xlsx_ts = None
        self._snap_warned_txt = False
        self._snap_warned_xlsx = False
        # 异常关闭兜底：worker 把本轮 cfg/items 挂在这里，close 时据此导带图报告
        self._live_run = None
        self._recovery_written = False
        # 暂停/停止：_run_stop 是本轮的停止信号（每轮新建），_run_stop_mode 记录
        # 用户按的是【暂停】还是【停止】，收尾时区别处理（暂停不导出、停止导 partial）
        self._run_stop = None
        self._run_stop_mode = ""
        self._paused = False
        # 「从头重新测」：初始化完成后自动开测（不弹续测询问）
        self._autostart_after_init = False

        # 旧配置文件补写 rx_path_ports（只加字段，不动用户其它参数）
        ensure_config_rx_ports()
        self.cfg_loaded = load_config()
        # 制式必须在建频段勾选框之前确定：ALL_BANDS / channel_table 都按 profile 取
        set_rat(self.cfg_loaded.get("rat", "LTE"))
        try:
            self._cfg_mtime = (os.path.getmtime(CONFIG_PATH)
                               if os.path.isfile(CONFIG_PATH) else 0)
        except OSError:
            self._cfg_mtime = 0
        self._init_vars()
        try:
            self.run_log = RunLogger()
        except Exception as exc:
            self.run_log = None
            print("运行日志初始化失败:", exc)

        self._build_ui()
        self.after(80, self._poll_queue)
        # 启动时静默探测 AT 口（后台线程，结果经队列回填下拉框）
        self.after(200, lambda: self._detect_at_ports(False))
        # 断点续测：界面建好后检查 state\checkpoint.json，配置一致则倒计时自动续测
        # （放在 2.5s 之后，等 AT 口探测与配置热同步先完成，避免抢跑改配置）
        self.after(2500, self._auto_resume_check)
        # 上次掉电/强杀留下的断点：后台重建一份带图 xlsx（早于自动续测，避免抢文件）
        self.after(1200, self._recover_leftover_checkpoint)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        # 界面回调异常兜底：PyInstaller 无控制台版里，Tk 默认把 traceback 写到
        # 不存在的 stderr -> 用户只看到「点了按钮没反应」，日志里一条都没有
        # （2026-12-01 16:25 那次就是这样：初始化成功后再点开始测量毫无动静，
        # 既没有测量日志也没有任何报错）。改成写进运行日志 + 弹框。
        self.report_callback_exception = self._on_gui_exception
        # 主循环心跳：watchdog 线程发现 Tk 主循环停摆就写日志——这是区分
        # 「界面卡死」和「压根没收到点击」的唯一可靠证据。
        self._hb_ts = time.time()
        self._hb_warn_ts = 0.0
        threading.Thread(target=self._gui_watchdog, daemon=True).start()

    # ---------------- 变量 ----------------
    def _init_vars(self):
        c = self.cfg_loaded
        def V(key):
            return tk.StringVar(value=str(c.get(key, CONFIG_DEFAULTS.get(key, ""))))
        def B(key):
            return tk.BooleanVar(value=bool(c.get(key, CONFIG_DEFAULTS.get(key, False))))

        # 终测仪行（仪表型号下拉可扩展；RF口/RX 由接收模式下拉自动决定）
        self.rat_var = V("rat")                 # 制式：LTE / WCDMA / GSM
        self.instrument_var = V("instrument")   # 下拉候选 = INSTRUMENT_MODELS
        # 接口下拉：候选按当前仪表型号取能力表；旧配置没有 cmw_link 时按地址推断，
        # 避免升级后地址是 GPIB 串而接口显示 LAN
        _cmw_link = str(c.get("cmw_link") or "").strip().upper()
        _cmw_modes = link_modes_for("cmw", self.instrument_var.get())
        _cmw_mode = (_cmw_link if _cmw_link in _cmw_modes
                     else link_mode_from_address(c.get("cmw_ip", "")))
        self.cmw_iface_var = tk.StringVar(value=_cmw_mode)
        # GPIB 地址只填数字、板号单独选；旧配置里的 GPIB1::20::INSTR 自动拆开
        _cmw_prim, _cmw_board = split_gpib_cfg(c.get("cmw_ip", ""),
                                               c.get("cmw_gpib_board", 0))
        # 记住的 GPIB 主地址（config 的 cmw_gpib_addr，默认 20）：切回 GPIB 自动回填
        _cmw_gpib_mem = gpib_addr_mem(c, "cmw", CONFIG_DEFAULTS["cmw_gpib_addr"])
        self.ip_var = tk.StringVar(
            value=(_cmw_gpib_mem or _cmw_prim) if _cmw_mode == "GPIB"
            else str(c.get("cmw_ip", "")))
        self.port_var = V("cmw_port")
        self.cmw_board_var = tk.StringVar(value=gpib_board_label(_cmw_board))
        _mode0 = norm_rx_path(rx_path_from_ui(c.get("rx_path", "prx")))
        self.rx_path_var = tk.StringVar(value=rx_path_display(_mode0, c))
        # RF 口组合：六套预设（RF1+RF2/RF1+RF3/RF1+RF4/RF3+RF1/RF3+RF2/RF3+RF4）
        #           +「自定义（按 config）」
        self.rf_combo_var = tk.StringVar(
            value=combo_of_cfg(c) or RF_PORT_COMBO_CUSTOM)

        # 电源行：型号下拉预留扩展；"程控"复选框控制是否初始化/测量电源
        self.psu_model_var = V("psu_model")     # 默认 E36312A，后续可扩展其它电源
        self.psu_enable_var = B("psu_enable")   # 勾选才程控电源（读 config，默认 True）
        _psu_link = str(c.get("psu_link") or "").strip().upper()
        _psu_modes = link_modes_for("psu", c.get("psu_model"))
        _psu_mode = (_psu_link if _psu_link in _psu_modes
                     else link_mode_from_address(c.get("psu_ip", "")))
        if _psu_mode not in _psu_modes:   # 型号不支持的接口一律退回其首选接口
            _psu_mode = _psu_modes[0]
        self.psu_iface_var = tk.StringVar(value=_psu_mode)
        _psu_prim, _psu_board = split_gpib_cfg(c.get("psu_ip", ""),
                                               c.get("psu_gpib_board", 0))
        _psu_gpib_mem = gpib_addr_mem(c, "psu", CONFIG_DEFAULTS["psu_gpib_addr"])
        self.psu_host_var = tk.StringVar(
            value=(_psu_gpib_mem or _psu_prim) if _psu_mode == "GPIB"
            else str(c.get("psu_ip", "")))
        # 地址记忆：{设备: {"LAN": IP, "GPIB": 主地址}}，切换接口时互相回填
        self._addr_mem_store = {
            "cmw": {"LAN": str(c.get("cmw_ip") or ""), "GPIB": _cmw_gpib_mem},
            "psu": {"LAN": str(c.get("psu_ip") or ""), "GPIB": _psu_gpib_mem},
        }
        self.psu_port_var = V("psu_port")
        self.psu_board_var = tk.StringVar(value=gpib_board_label(_psu_board))
        _psu_model = str(self.psu_model_var.get()).strip()
        _psu_chans = list(psu_channels(_psu_model))
        _psu_ch = str(c.get("psu_channel", CONFIG_DEFAULTS.get("psu_channel", "")))
        self.psu_channel_var = tk.StringVar(
            value=_psu_ch if _psu_ch in _psu_chans else _psu_chans[0])
        self.psu_voltage_var = V("psu_voltage")
        # psu_readv 不再有勾选框：电压/电流默认记录，下发给 True

        # 测试参数（高级）
        self.freq_var = V("freq")
        self.enp_var = V("enp")
        self.eatt_var = V("eatt")
        self.umar_var = V("umar")
        self.rsrp_var = V("rsrp")
        self.pmax_var = V("pmax")
        self.dl_rb_var = V("dl_rb")
        self.dl_mod_var = V("dl_mod")
        self.sens_start_var = V("sens_start")
        self.sens_stop_var = V("sens_stop")
        self.sens_step_var = V("sens_step")
        self.sens_near_var = V("sens_near")
        self.sens_coarse_var = V("sens_coarse")
        self.sens_hotspot_margin_var = V("sens_hotspot_margin")
        self.sens_hotspot_span_var = V("sens_hotspot_span")
        self.sens_throughput_var = V("sens_throughput")
        self.bler_subframes_var = V("bler_subframes")
        self.bler_timeout_var = V("bler_timeout")
        self.tpc_settle_var = V("tpc_settle")

        self.evm_lim_var = V("evm_lim")
        self.aclr_lim_var = V("aclr_lim")
        self.freq_lim_var = V("freq_lim")
        self.sens_lim_var = V("sens_lim")

        self.metric_vars = {}
        # 指标键随制式：LTE 用 TX_METRIC_KEYS；WCDMA/GSM 用驱动 metric_keys。
        # set_rat 已在 _init_vars 之前按配置完成（9749 行），这里直接取当前制式。
        # all_metric_keys_now() 含 GSM 的 orfs_sw/orfs_mod（有勾选框但结果表不出列），
        # 为的是让 cfg["metrics"] 带上它们，测量阶段才会去查频谱。
        for k in all_metric_keys_now():
            self.metric_vars[k] = tk.BooleanVar(value=bool(c["metrics"].get(k, True)))
        # 测试场景（TX/RX 公用）：Pmax / Pmin / 自定义，三者可复选。
        # 保留旧 StringVar 作影子（很多旧函数读它），实际勾选状态在 BooleanVar。
        _modes = normalize_power_scenarios(
            c.get("power_scenarios") or c.get("power_scenario") or "high")
        self.power_scenario_vars = {k: tk.BooleanVar(value=(k in _modes))
                                    for k in POWER_SCENARIO_KEYS}
        self.sens_power_mode_var = tk.StringVar(value=scenario_shadow_mode(_modes))
        self.sens_low_power_var = V("sens_low_power")
        self.power_custom_ranges = normalize_power_custom_ranges(
            c.get("power_custom_ranges"))
        self.power_custom_hint_var = tk.StringVar(value="")
        # GSM 测试场景：Pmax / Pmin / 自定义PCL范围（按频段单独设置，同测试信道做法）
        _pcl_mode = str(c.get("gsm_pcl_mode", CONFIG_DEFAULTS.get("gsm_pcl_mode", "max"))
                        or "max").strip().lower()
        if _pcl_mode == "list":
            # 旧配置的「任意PCL」单串 → 归到自定义范围（范围表为空时按 Pmax 测）
            _pcl_mode = "range"
        if _pcl_mode not in ("max", "min", "range"):
            _pcl_mode = "max"
        self.gsm_pcl_mode_var = tk.StringVar(value=_pcl_mode)
        self.gsm_pcl_list_var = V("gsm_pcl_list")   # 旧字段：仅原样保存，界面不再使用
        self.gsm_pcl_ranges = normalize_gsm_pcl_ranges(c.get("gsm_pcl_ranges"))
        # GSM 呼叫建立：底层默认不拨号（参考工具实测靠小区参数即可进 CEST），
        # 界面不暴露；gsm_call_mode（none/dial/answer）仅供改配置排查时使用。
        _call_mode = str(c.get("gsm_call_mode", CONFIG_DEFAULTS.get("gsm_call_mode", "none"))
                         or "none").strip().lower()
        if _call_mode not in ("none", "dial", "answer"):
            _call_mode = "none"
        self.gsm_call_mode_var = tk.StringVar(value=_call_mode)
        # 自定义PCL范围提示（随勾选频段与范围表实时刷新）
        self.gsm_pcl_hint_var = tk.StringVar(value="")
        # 各制式的指标勾选缓存（键集合随制式不同，切换时按制式恢复）
        self._rat_metric_cache = {str(self.rat_var.get()).strip().upper() or "LTE":
                                  {k: bool(v.get()) for k, v in self.metric_vars.items()}}
        # 测试信道（TX/RX 公共设置）：三信道 / 全信道 / 自定义范围三选一。
        # 与「是否测灵敏度」完全解耦：信道集对所有已勾选指标生效，
        # 灵敏度是 RX 指标框里独立的复选框（metric_vars["sensitivity"]）。
        # 旧配置可能同时勾多项，按 自定义 > 全信道 > 三信道 归一化。
        _ch_init = ("range" if c.get("range_scan") else
                    "full" if c.get("full_scan") else "three")
        self.three_scan_var = tk.BooleanVar(value=(_ch_init == "three"))
        self.full_scan_var = tk.BooleanVar(value=(_ch_init == "full"))
        self.range_scan_var = tk.BooleanVar(value=(_ch_init == "range"))
        self.channel_ranges = normalize_channel_ranges(c.get("channel_ranges"))

        # AT 控制行：串口选择（空/auto=自动识别）+ 手动 debug 指令输入
        self.at_port_var = V("at_port")
        self.at_cmd_var = V("at_cmd")

        # 频段勾选：初始取配置里当前制式的选择；切换制式时按制式缓存/恢复，
        # 不再要求重启工具。band_vars/band_bw_vars 由 _apply_band_selection 统一重建。
        saved_bands = set((c.get("bands") or []))
        saved_band_bws = normalize_band_bws(c)   # 兼容旧版全局 bws
        self._rat_band_cache = {}
        self._apply_band_selection({"bands": saved_bands,
                                    "band_bws": saved_band_bws})
        self.band_bw_summary_var = tk.StringVar(value="")
        self._rat_band_cache[str(self.rat_var.get()).strip().upper() or "LTE"] = \
            self._current_band_selection()

        self.status_var = tk.StringVar(value="就绪")
        self.conn_label = None
        self.psu_label = None

    # ---------------- UI ----------------
    def _build_ui(self):
        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")
        self._install_checkmark_style(style)
        # 行内小按钮（检测/发送）：压缩内边距使按钮高度与 Combobox/Entry 一致（23px），
        # 避免 AT 行被按钮撑高，三个设置框才能同高
        style.configure("Inline.TButton", padding=(6, 0))
        # 标准操作按钮（参数配置/初始化仪表/开始测量/暂停/停止/最小带宽/
        # 全部带宽/清空选择）：
        # clam 下默认 TButton padding=(8,5) 高度 33px；这里竖向加到 6 → 恰好 35px，
        # 7 个按钮统一 35px 高（用户指定），底端与同行设置框底端齐平
        style.configure("Bar.TButton", padding=(8, 6))
        # 制式切换按钮：常态与当前制式高亮两态，放在频段与带宽上方一行
        style.configure("Rat.TButton", padding=(8, 5))
        style.configure("RatActive.TButton", padding=(8, 5),
                        background="#2e7d32", foreground="#ffffff")
        style.map("RatActive.TButton",
                  background=[("active", "#276a2b"), ("disabled", "#2e7d32")],
                  foreground=[("active", "#ffffff"), ("disabled", "#ffffff")])
        # 下拉框统一白底：clam 主题下 readonly 状态的 fieldbackground 是 #dcdad5（灰），
        # 看起来像被禁用，与可编辑下拉/输入框（白底）不一致。仪表、接收模式、电源、
        # 通道、AT 口全部是只读下拉，这里统一成白底黑字（含获得焦点时，避免整格变深蓝）。
        # disabled 单独给浅灰底 + 灰字：否则（clam 下 disabled 无独立底色）置灰的
        # 【板号】看起来和可选的只读下拉一模一样，用户分不清能不能点。
        style.map("TCombobox",
                  fieldbackground=[("readonly", "#ffffff"),
                                   ("readonly", "focus", "#ffffff"),
                                   ("disabled", "#f0f0f0")],
                  foreground=[("readonly", "#000000"),
                              ("readonly", "focus", "#000000"),
                              ("disabled", "#9aa0a6")])
        style.map("TEntry",
                  fieldbackground=[("disabled", "#f0f0f0")],
                  foreground=[("disabled", "#9aa0a6")])

        root = ttk.Frame(self, padding=(10, 2))
        root.pack(fill="both", expand=True)
        # GPIB 地址框的按键校验：只允许 0~2 位数字（主地址 0~30）
        self._gpib_vcmd = (self.register(gpib_primary_typing_ok), "%P")

        # ===== 第1/2/3行：终测仪 / 电源 / AT 三个设置框 =====
        # 三者同处一列（col0, weight=1）→ 宽度完全一致；右侧为操作按钮列（col1）。
        # 三行同属 uniform 分组 → 行高统一，三个外框大小完全相同。
        set_row = ttk.Frame(root)
        set_row.pack(fill="x", pady=(0, 6))
        set_row.columnconfigure(0, weight=1)
        for _r in (0, 1, 2):
            set_row.rowconfigure(_r, weight=1, uniform="setframe")
        f1 = ttk.LabelFrame(set_row, text="终测仪设置", padding=(8, 5))
        f1.grid(row=0, column=0, sticky="nsew", pady=(0, 4))
        # 列 0/1 仪表、2/3 接口(LAN|GPIB)、4/5 板号、6/7 地址、8/9 接收模式，
        # 与下方电源设置行逐列对齐（两行插同样的列，原有对齐关系不变）
        ttk.Label(f1, text="仪表:").grid(row=0, column=0, sticky="w", padx=(2, 4))
        # 仪表型号下拉：候选由 INSTRUMENT_MODELS 决定，后续支持其他仪器只需
        # 在能力表加一行（型号 + 接口能力），界面与校验自动同步。
        self.instrument_cb = ttk.Combobox(f1, textvariable=self.instrument_var,
                                          values=list(INSTRUMENT_MODELS),
                                          width=10, state="readonly")
        self.instrument_cb.grid(row=0, column=1, sticky="w")
        self.instrument_cb.bind("<<ComboboxSelected>>", self._on_instrument_change)
        _attach_tip(self.instrument_cb, lambda: (
            "仪表型号（当前支持的仪器）：\n" +
            "".join("• %s\n" % m for m in INSTRUMENT_MODELS) +
            "• 切换型号后【接口】下拉候选按该型号能力自动更新"))
        ttk.Label(f1, text="接口:").grid(row=0, column=2, sticky="w", padx=(8, 4))
        self.cmw_iface_cb = ttk.Combobox(f1, textvariable=self.cmw_iface_var,
                                         values=list(link_modes_for("cmw", self.instrument_var.get())),
                                         width=5, state="readonly")
        self.cmw_iface_cb.grid(row=0, column=3, sticky="w")
        self.cmw_iface_cb.bind("<<ComboboxSelected>>",
                               lambda _e: self._on_link_mode_change("cmw"))
        _attach_tip(self.cmw_iface_cb,
                    "终测仪的连接接口：\n"
                    "• LAN = 网线直连，地址填 IP（Raw Socket，端口固定 5025）\n"
                    "• GPIB = IEEE 488，地址只填一个数字（主地址 0~30，出厂 20）\n"
                    "  · 板号在右侧【板号】下拉选（GPIB0 = 1 号卡，GPIB1 = 2 号卡）\n"
                    "  · CMW500 的 GPIB 是选件 CMW-B612A/B612B\n"
                    "  · 需本机已装 NI-VISA + NI-488.2（或 Keysight IO Libraries）\n"
                    "• 切换后地址框的提示文字会跟着变")
        ttk.Label(f1, text="板号:").grid(row=0, column=4, sticky="w", padx=(8, 4))
        self.cmw_board_cb = ttk.Combobox(f1, textvariable=self.cmw_board_var,
                                         values=[gpib_board_label(b) for b in GPIB_BOARDS],
                                         width=6, state="readonly")
        self.cmw_board_cb.grid(row=0, column=5, sticky="w")
        _attach_tip(self.cmw_board_cb,
                    "GPIB 接口卡的板号（仅 GPIB 方式有效）：\n"
                    "• GPIB0 = 本机第 1 块 GPIB 卡（CMW500 后面板 CH1）\n"
                    "• GPIB1 = 第 2 块卡（接 CH2 时才选）\n"
                    "• 在 NI-MAX 的 Devices and Interfaces 里能看到实际板号\n"
                    "• LAN 方式下本框置灰不参与")
        self.cmw_addr_lbl_var = tk.StringVar(value="IP 地址:")
        ttk.Label(f1, textvariable=self.cmw_addr_lbl_var, width=10,
                  anchor="w").grid(row=0, column=6, sticky="w", padx=(8, 4))
        self.cmw_addr_entry = ttk.Entry(f1, textvariable=self.ip_var, width=14)
        self.cmw_addr_entry.grid(row=0, column=7, sticky="w")
        _attach_tip(self.cmw_addr_entry,
                    lambda: link_tip("CMW500", self.cmw_iface_var.get(),
                                     "CMW500 的 GPIB 为选件 CMW-B612A/B612B，出厂主地址 20"))
        self._cmw_hint = _attach_hint(self.cmw_addr_entry, self.ip_var,
                                      lambda: self._addr_hint("cmw"))
        # 接收模式：PRX / DRX / PRX+DRX，端口由参数配置的 rx_path_ports 派生
        ttk.Label(f1, text="接收模式:").grid(row=0, column=8, sticky="w", padx=(10, 4))
        _rx_vals = self._rx_path_ui_values()
        # 宽度按最长显示串实测（如「PRX+DRX 双流（RF1C+RF2C）」，
        # 若在参数配置里把上行口改成 RF3C 还会更长），固定 width 会截断
        self.rx_path_cb = ttk.Combobox(
            f1, textvariable=self.rx_path_var,
            values=_rx_vals, width=14, state="readonly")
        self.rx_path_cb.configure(width=_fit_combo_width(self.rx_path_cb, _rx_vals,
                                                        min_width=14))
        self.rx_path_cb.grid(row=0, column=9, sticky="w")
        # 端口映射改为悬停提示，保持本行紧凑；提示内容随下拉选择实时生成
        _attach_tip(self.rx_path_cb,
                    lambda: "接收模式：%s\n端口路由：%s\n"
                            "（RF 口在右侧【RF口】下拉切换，或参数配置 rx_path_ports）" % (
                        self.rx_path_var.get(),
                        rx_path_desc(rx_path_from_ui(self.rx_path_var.get()),
                                     self.cfg_loaded)))
        # RF 口组合：六套预设下拉（顺序 RF1+2/3/4、RF3+1/2/4），选完三种模式的路由/校准口自动展开；
        # 悬停提示里直接给映射表（等宽字体逐列对齐），换口不用再翻日志推
        ttk.Label(f1, text="RF口:").grid(row=0, column=10, sticky="w", padx=(10, 4))
        _rf_vals = list(RF_PORT_COMBOS) + [RF_PORT_COMBO_CUSTOM]
        self.rf_combo_cb = ttk.Combobox(f1, textvariable=self.rf_combo_var,
                                        values=_rf_vals, width=10, state="readonly")
        self.rf_combo_cb.grid(row=0, column=11, sticky="w")
        self.rf_combo_cb.bind("<<ComboboxSelected>>", self._on_rf_combo_change)
        _attach_tip(self.rf_combo_cb, lambda: rf_path_tip(self.cfg_loaded), mono=True)
        self.conn_label = ttk.Label(f1, text="● 未连接", foreground="#888888")
        self.conn_label.grid(row=0, column=12, sticky="w", padx=(12, 2))
        # 制式选择已移到【频段与带宽】上方的一行按钮（见下方 rat_bar）
        self._apply_link_mode("cmw")    # 按初始接口刷新板号/地址框状态与提示

        # ===== 第2行：电源设置（与终测仪设置逐列对齐；程控在电压输入框之后） =====
        f2 = ttk.LabelFrame(set_row, text="电源设置", padding=(8, 5))
        self.psu_frame = f2
        f2.grid(row=1, column=0, sticky="nsew", pady=(0, 4))
        ttk.Label(f2, text="电源:").grid(row=0, column=0, sticky="w", padx=(2, 4))
        self.psu_model_cb = ttk.Combobox(f2, textvariable=self.psu_model_var,
                                         values=list(PSU_MODELS), width=10, state="readonly")
        self.psu_model_cb.grid(row=0, column=1, sticky="w")
        self.psu_model_cb.bind("<<ComboboxSelected>>", self._on_psu_model_change)
        ttk.Label(f2, text="接口:").grid(row=0, column=2, sticky="w", padx=(8, 4))
        self.psu_iface_cb = ttk.Combobox(
            f2, textvariable=self.psu_iface_var,
            values=list(link_modes_for("psu", self.psu_model_var.get())),
            width=5, state="readonly")
        self.psu_iface_cb.grid(row=0, column=3, sticky="w")
        self.psu_iface_cb.bind("<<ComboboxSelected>>",
                               lambda _e: self._on_link_mode_change("psu"))
        _attach_tip(self.psu_iface_cb,
                    "电源的连接接口：\n"
                    "• LAN = 网线直连，地址填 IP（Raw Socket，端口固定 5025）\n"
                    "• GPIB = IEEE 488，地址只填一个数字（如 5，范围 0~30）\n"
                    "  · E36312A 的 GPIB 为选件 GPB（可后装 E363GPBU）\n"
                    "  · 需本机已装 NI-VISA + NI-488.2；实际地址以面板 I/O 配置为准\n"
                    "• 仅勾选【程控】时才会连接；切换后地址框提示会跟着变")
        ttk.Label(f2, text="板号:").grid(row=0, column=4, sticky="w", padx=(8, 4))
        self.psu_board_cb = ttk.Combobox(f2, textvariable=self.psu_board_var,
                                         values=[gpib_board_label(b) for b in GPIB_BOARDS],
                                         width=6, state="readonly")
        self.psu_board_cb.grid(row=0, column=5, sticky="w")
        _attach_tip(self.psu_board_cb,
                    "GPIB 接口卡的板号（仅 GPIB 方式有效）：\n"
                    "• GPIB0 = 本机第 1 块 GPIB 卡（通常电源接在这条总线上）\n"
                    "• GPIB1 = 第 2 块卡\n"
                    "• 在 NI-MAX 的 Devices and Interfaces 里可确认\n"
                    "• LAN 方式下本框置灰不参与")
        self.psu_addr_lbl_var = tk.StringVar(value="IP 地址:")
        ttk.Label(f2, textvariable=self.psu_addr_lbl_var, width=10,
                  anchor="w").grid(row=0, column=6, sticky="w", padx=(8, 4))
        self.psu_addr_entry = ttk.Entry(f2, textvariable=self.psu_host_var, width=14)
        self.psu_addr_entry.grid(row=0, column=7, sticky="w")
        _attach_tip(self.psu_addr_entry,
                    lambda: link_tip("E36312A", self.psu_iface_var.get(),
                                     "E36312A 的 GPIB 为选件 GPB（可后装 E363GPBU），"
                                     "主地址以面板 I/O 配置为准") +
                    "\n• 仅勾选【程控】时才会连接；不程控时可留空")
        self._psu_hint = _attach_hint(self.psu_addr_entry, self.psu_host_var,
                                      lambda: self._addr_hint("psu"))
        ttk.Label(f2, text="通道:").grid(row=0, column=8, sticky="w", padx=(10, 4))
        self.psu_channel_cb = ttk.Combobox(f2, textvariable=self.psu_channel_var,
                                           values=list(psu_channels(self.psu_model_var.get())),
                                           width=8, state="readonly")
        self.psu_channel_cb.grid(row=0, column=9, sticky="w")
        _attach_tip(self.psu_channel_cb, lambda: (
            "电源输出通道（%s）：\n" % self.psu_model_var.get() +
            ("• OUT1 = 主输出，0 ~ 15 V / 3A\n• OUT2 = 辅助输出，0 ~ 12 V / 1.5A\n"
             "   （OUT2 仅 66319/66309 双路机有；66321/66311/66111 单路机只有 OUT1）\n"
             "• 66300 系列无 LAN：只支持 GPIB（部分机型另有 RS-232），本工具走 GPIB，"
             "出厂地址 5\n• 命令：VOLT/CURR/OUTP（OUT2 用 VOLT2/CURR2/OUTP2）"
             if self.psu_model_var.get() == "66300系列" else
             ("• P6V = CH1，额定 0 ~ 6 V（可设到 6.18 V）\n"
              "• P25V = CH2，额定 0 ~ +25 V（可设到 25.75 V）\n"
              "• N25V = CH3，额定 0 ~ -25 V（可设到 25.75 V，负电压填幅值即可）\n"
              "• 老机无 LAN：只支持 GPIB / RS-232，本工具走 GPIB（出厂地址 5）\n"
              if self.psu_model_var.get() == "E3631A" else
              "• P6V = CH1，0 ~ 6.18 V\n• P25V = CH2，0 ~ +25.75 V\n"
              "• N25V = CH3，0 ~ +25.75 V（正电压）\n"
              "• N25V 是 SCPI 通道标识符，E36312A 正常模式下输出正电压"))))
        ttk.Label(f2, text="电压(V):").grid(row=0, column=10, sticky="w", padx=(8, 4))
        psu_volt_entry = ttk.Entry(f2, textvariable=self.psu_voltage_var, width=9)
        psu_volt_entry.grid(row=0, column=11, sticky="w")
        _attach_tip(psu_volt_entry, lambda: (
            "输出电压（V），范围随电源型号/通道变化：\n" +
            "".join("• %s: %s\n" % (c, psu_volt_range(self.psu_model_var.get(), c)[2])
                    for c in psu_channels(self.psu_model_var.get())) +
            "• 当前 %s / %s，超限会被拒绝" % (
                self.psu_model_var.get(), self.psu_channel_var.get())))
        # 程控复选框：勾选才初始化/测量电源；放在电压输入框之后
        self.psu_enable_cb = ttk.Checkbutton(f2, text="程控", variable=self.psu_enable_var,
                                            command=self._on_psu_enable_change)
        self.psu_enable_cb.grid(row=0, column=12, sticky="w", padx=(10, 2))
        self.psu_label = ttk.Label(f2, text="● 未连接", foreground="#888888")
        self.psu_label.grid(row=0, column=13, sticky="w", padx=(10, 2))
        self._on_psu_enable_change()  # 按勾选状态刷新电源控件可用状态
        self._apply_link_mode("psu")  # 按初始接口刷新板号/地址框状态与提示
        # 右侧操作按钮：3 行 × 2 列，与左侧三个设置框逐行对齐
        #   第1行 参数配置（频段参数已内置，不再开放入口）
        #   第2行 初始化仪表 | 开始测量
        #   第3行 暂停 | 停止
        # sticky="se" 只贴本行右下角，保持按钮自身常规高度（不拉伸填满行高），
        # 底端与同行设置框底端齐平
        self.btn_open_cfg = ttk.Button(set_row, text="参数配置", command=self._open_config,
                                       width=12, style="Bar.TButton")
        self.btn_open_cfg.grid(row=0, column=1, sticky="se", padx=(10, 2), pady=(0, 4))
        _attach_tip(self.btn_open_cfg,
                    "打开 config.json（系统默认编辑器），保存后界面自动同步：\n"
                    "• cmw_link / psu_link：接口下拉 LAN | GPIB\n"
                    "• cmw_ip / psu_ip：只存 LAN 地址（IP / 主机名）\n"
                    "• cmw_gpib_addr / psu_gpib_addr：只存 GPIB 主地址数字（默认 20 / 5），"
                    "切到 GPIB 时自动回填，不用重敲\n"
                    "• cmw_gpib_board / psu_gpib_board：GPIB 板号 0 | 1\n"
                    "• cmw_port / psu_port：LAN 端口（默认 5025，界面已隐藏）\n"
                    "• rf_port_combo：RF 口组合，换口只改这一行\n"
                    "  RF1+RF2 = RF1COM主集/RF2COM分集（TX1/TX3，RX1）\n"
                    "  RF1+RF3 = RF1COM主集/RF3COM分集（TX1/TX2，RX1；DRX 用 TX2）\n"
                    "  RF1+RF4 = RF1COM主集/RF4COM分集（TX1/TX2，RX1；DRX 用 TX2）\n"
                    "  RF3+RF1 = RF3COM主集/RF1COM分集（TX2/TX1，RX2；DRX 用 TX1）\n"
                    "  RF3+RF2 = RF3COM主集/RF2COM分集（TX2/TX1，RX2；DRX 用 TX1）\n"
                    "  RF3+RF4 = RF3COM主集/RF4COM分集（TX2/TX4，RX2）\n"
                    "  选中后 PRX/DRX/PRX+DRX 的路由与 FDC 校准口自动展开\n"
                    "• rx_path_ports：手写端口表（组合留空时生效，自定义接法用）\n"
                    "  改完界面下拉与悬停映射表自动刷新",
                    "• freq_loss_segments / freq_loss_enable：FDC 线缆损耗分段校准表\n"
                    "  粗粒度经验值（1 位小数）：≤1 GHz 0.3、1.x~2.2 GHz 0.5、\n"
                    "  2.3 GHz 以上 0.7、3.5 GHz 1.0、5 GHz 段 1.5 dB\n"
                    "  实测 2 GHz 损耗 X dB → 用 --loss-table X 重算整表后替换本行\n"
                    "• eatt：外部衰减（dB）；init_popup_ms：提示框停留时长\n"
                    "• 测量进行中不刷新配置，结束或下次初始化时生效")
        # 频段参数入口已取消：频段/带宽/参考灵敏度全部内置在 specs/，界面不再暴露目录。

        # ===== 第3行：AT 控制（与上面两个框同列同高，右侧放操作按钮） =====
        f_at = ttk.LabelFrame(set_row, text="AT 控制", padding=(8, 5))
        f_at.grid(row=2, column=0, sticky="nsew", pady=(0, 4))
        ttk.Label(f_at, text="AT口:").grid(row=0, column=0, sticky="w", padx=(2, 4))
        # 旧配置残留的 auto 过渡为空；下拉只列实际 COM 口，由用户手动选择
        if str(self.at_port_var.get()).strip().lower() == "auto":
            self.at_port_var.set("")
        try:
            _ports0 = [p.device for p in serial.tools.list_ports.comports()] if serial else []
        except Exception:
            _ports0 = []
        self.at_port_cb = ttk.Combobox(f_at, textvariable=self.at_port_var,
                                       values=_ports0, width=10, state="readonly")
        self.at_port_cb.grid(row=0, column=1, sticky="w")
        # 选择即落盘：下次启动沿用该口（不依赖关闭时的完整配置校验）
        self.at_port_cb.bind("<<ComboboxSelected>>",
                             lambda _e: self._save_at_port_only())
        self.at_port_cb.bind("<Return>", lambda _e: self._save_at_port_only())
        self.btn_at_detect = ttk.Button(f_at, text="检测", width=4, style="Inline.TButton",
                                        command=lambda: self._detect_at_ports(True))
        self.btn_at_detect.grid(row=0, column=2, sticky="w", padx=(4, 0))
        _attach_tip(self.btn_at_detect,
                    "检测 AT 口（打开工具时已自动做过一次）\n"
                    "• 枚举全部 COM 口并逐个发 AT 实测，只有真有回显的口才会被选中\n"
                    "• 配置里残留的主板 COM1（能枚举到、但模组不在上面）不会再被误用\n"
                    "• 手动点：重新探测并切到可用口，同时清掉 AT 熔断")
        ttk.Label(f_at, text="指令:").grid(row=0, column=3, sticky="w", padx=(10, 4))
        self.at_cmd_entry = ttk.Entry(f_at, textvariable=self.at_cmd_var, width=48)
        self.at_cmd_entry.grid(row=0, column=4, sticky="w")
        _attach_tip(self.at_cmd_entry,
                    "AT 指令输入（回车或点【发送】执行）\n"
                    "• 单条：AT+CFUN?\n"
                    "• 多条：用 ; 或中文 ； 分隔，依次下发\n"
                    "  例：AT+CFUN=0; AT+CFUN=1\n"
                    "• 每条读到 OK/ERROR 或 8s 超时，单条失败不中断后续\n"
                    "• 点【检测】枚举 COM 口并填入下拉，重选 modem device（排除 device2）\n"
                    "• 检测后手动改选的口会自动保存，下次启动沿用")
        self.at_cmd_entry.bind("<Return>", lambda _e: self._send_at_cmd())
        self.btn_at_send = ttk.Button(f_at, text="发送", width=5, style="Inline.TButton",
                                      command=self._send_at_cmd)
        self.btn_at_send.grid(row=0, column=5, sticky="w", padx=(4, 2))
        # 第2行：初始化仪表 | 开始测量
        self.btn_init = ttk.Button(set_row, text="初始化仪表", command=self.initialize,
                                   width=12, style="Bar.TButton")
        self.btn_init.grid(row=1, column=1, sticky="se", padx=(10, 2), pady=(0, 4))
        self.btn_measure = ttk.Button(set_row, text="开始测量", command=self.start_measurement,
                                      width=12, style="Bar.TButton")
        self.btn_measure.grid(row=1, column=2, sticky="se", padx=(2, 2), pady=(0, 4))
        # 第3行：暂停 / 停止（测量中才有意义，平时置灰）。以前只能强关工具才能中止，
        # 关窗口期间仪表/电源仍是连接态，重开还得重新初始化；
        # 现在【暂停】停在当前组合之后、保留断点，【停止】存好数据后结束本轮。
        self.btn_pause = ttk.Button(set_row, text="暂停", command=self.pause_measurement,
                                    width=12, style="Bar.TButton", state="disabled")
        self.btn_pause.grid(row=2, column=1, sticky="se", padx=(10, 2), pady=(0, 4))
        self.btn_stop = ttk.Button(set_row, text="停止", command=self.stop_measurement,
                                   width=12, style="Bar.TButton", state="disabled")
        self.btn_stop.grid(row=2, column=2, sticky="se", padx=(2, 2), pady=(0, 4))

        # ===== 制式选择：LTE / WCDMA / GSM 三个按钮，放在频段与带宽上方一行 =====
        # 点击即切换全局制式并原地重建下方频段/带宽/指标界面，无需重启工具。
        rat_bar = ttk.Frame(root)
        rat_bar.pack(fill="x", pady=(0, 2))
        ttk.Label(rat_bar, text="测试制式:",
                  font=("TkDefaultFont", 10, "bold")).pack(
                      side="left", padx=(2, 10))
        self.rat_btns = {}
        for _name in (list(rat_drivers.RAT_CHOICES) if rat_drivers else ["LTE"]):
            _btn = ttk.Button(rat_bar, text=_name, width=11,
                              style="Rat.TButton",
                              command=lambda n=_name: self._on_rat_change(n))
            _btn.pack(side="left", padx=(0, 6))
            _attach_tip(_btn, lambda n=_name: (
                "%s 制式（切换后立即刷新下方界面，无需重启工具）：\n" % n +
                ("• LTE      — 原工具口径，E-UTRA EARFCN + 带宽 + Pmax/Pmin 灵敏度\n"
                 if n == "LTE" else
                 "• WCDMA    — 12.2kbps RMC，UARFCN，BLER 灵敏度（TS 34.121）\n"
                 if n == "WCDMA" else
                 "• GSM      — ARFCN，功率/相位误差/BER（TS 45.005，实验中）\n") +
                "  频段/带宽、指标文案、信道列标题会随制式同步；\n"
                "  传输/电源/断点/导出流程不变"))
            self.rat_btns[_name] = _btn

        # ===== 中间：频段 → 带宽 → 指标，自上而下依次分布 =====
        mid = ttk.Frame(root)
        mid.pack(fill="x", pady=(0, 6))

        # 频段与带宽：每个频段一行，只列出该频段支持的带宽
        #    频段/带宽清单内置在 specs/<制式>/bands.json；换制式时整块重建
        self.band_host = ttk.Frame(mid)
        self.band_host.pack(fill="x")
        self._build_band_bw_matrix()

        # ②③ TX / RX 指标放在同一行，各用一个 LabelFrame 包装，节约上下空间
        metrics_row = ttk.Frame(mid)
        metrics_row.pack(fill="x")

        # ① 测试信道（TX/RX 公用）：三种信道集互斥，对所有已勾选指标生效
        # padding 竖向取 2：勾选框比上方设置行的 Combobox 高 8px，配合 pady=2
        # 让本框外框高度 58 与「终测仪/电源/AT」三个设置框完全一致
        bf_ch = ttk.LabelFrame(metrics_row, text="① 测试信道",
                               padding=(8, 2))
        bf_ch.pack(side="left", fill="y", padx=(0, 8))
        cframe = ttk.Frame(bf_ch)
        cframe.pack(fill="x", expand=True)
        self.three_scan_cb = ttk.Checkbutton(
            cframe, text="三信道", variable=self.three_scan_var,
            command=self._on_three_scan_toggle)
        self.three_scan_cb.grid(row=0, column=0, sticky="w", padx=(2, 10), pady=3)
        _attach_three_scan_tip(self.three_scan_cb, self._effective_channel_tip)
        self.full_scan_cb = ttk.Checkbutton(
            cframe, text="全信道", variable=self.full_scan_var,
            command=self._on_full_scan_toggle)
        self.full_scan_cb.grid(row=0, column=1, sticky="w", padx=(2, 10), pady=3)
        _attach_full_scan_tip(self.full_scan_cb, self._effective_channel_tip)
        self.range_scan_cb = ttk.Checkbutton(
            cframe, text="自定义", variable=self.range_scan_var,
            command=self._on_range_scan_toggle)
        self.range_scan_cb.grid(row=0, column=2, sticky="w", padx=(2, 10), pady=3)
        _attach_range_scan_tip(self.range_scan_cb, self._effective_channel_tip)
        # 用 Inline.TButton（padding=(6,0)）：与上方设置行的【检测/发送】同款，
        # 高度与勾选框一致；默认 TButton 会把这一行撑到 39px，整框比上面高出一截
        self.channel_range_btn = ttk.Button(cframe, text="设置信道范围", width=11,
                                            style="Inline.TButton",
                                            command=self._open_channel_range_dialog)
        self.channel_range_btn.grid(row=0, column=3, sticky="w", padx=(2, 6), pady=3)

        # ② 测试场景：Pmax / Pmin / 自定义 三个复选，任意组合（勾 Pmax+Pmin
        # 即替代旧的单选项「Pmax+Pmin」）。自定义的含义随制式不同，走悬停提示。
        bf_scenario = ttk.LabelFrame(metrics_row, text="② 测试场景", padding=(8, 2))
        bf_scenario.pack(side="left", fill="y", padx=(0, 8))
        # --- LTE/WCDMA 组：Pmax / Pmin / 自定义闭环功率 ---
        self.scen_lte_frame = ttk.Frame(bf_scenario)
        self.scen_lte_frame.pack(fill="x", expand=True)
        for j, key in enumerate(POWER_SCENARIO_KEYS):
            cb = ttk.Checkbutton(self.scen_lte_frame, text=POWER_SCENARIO_LABELS[key],
                                 variable=self.power_scenario_vars[key],
                                 command=self._on_sens_mode_change)
            cb.grid(row=0, column=j, sticky="w", padx=(0, 10), pady=3)
            _attach_tip(cb, self._power_scenario_tip(key))
        # Pmin 档不再暴露输入框：直接走仪表 MINPower
        self.power_custom_btn = ttk.Button(self.scen_lte_frame, text="设置Closed Loop功率",
                                           width=14, style="Inline.TButton",
                                           command=self._open_power_custom_range_dialog)
        self.power_custom_btn.grid(row=0, column=3, sticky="w", padx=(4, 6), pady=3)
        _attach_tip(self.power_custom_btn,
                    "自定义闭环功率目标（LTE/WCDMA 的 UE 上行发射功率，单位 dBm）\n"
                    "• LTE：CONF:LTE:SIGN:UL:TPC:CLTPower + TPC:SET CLOop\n"
                    "• WCDMA：TPC:SET CLOsed + TPC:CLT:SET（同口径）\n"
                    "按【频段 + 带宽】分别设置，可填多段（每段按整数 dBm 逐点测），\n"
                    "带宽选 '*' 表示该频段所有带宽共用；\n"
                    "频段选 '%s' 表示所有频段所有带宽共用（一次配全，个别频段\n"
                    "单独设值时优先用自己的）；未设置的频段/带宽不测自定义档。\n"
                    "每个自定义功率值在结果表多一列（与 Pmax/Pmin 列并列）。"
                    % ALL_BANDS_LABEL)
        # --- GSM 组：同样的三个复选框，自定义 = PCL 范围（按频段多段）---
        self.scen_gsm_frame = ttk.Frame(bf_scenario)
        for j, key in enumerate(POWER_SCENARIO_KEYS):
            cb = ttk.Checkbutton(self.scen_gsm_frame, text=GSM_POWER_SCENARIO_LABELS[key],
                                 variable=self.power_scenario_vars[key],
                                 command=self._on_sens_mode_change)
            cb.grid(row=0, column=j, sticky="w", padx=(0, 10), pady=3)
            _attach_tip(cb, self._power_scenario_tip(key))
        self.gsm_pcl_btn = ttk.Button(self.scen_gsm_frame, text="设置PCL范围", width=11,
                                      style="Inline.TButton",
                                      command=self._open_gsm_pcl_range_dialog)
        self.gsm_pcl_btn.grid(row=0, column=3, sticky="w", padx=(4, 6), pady=3)
        _attach_tip(self.gsm_pcl_btn, self._gsm_pcl_tip_text)
        self._update_scenario_frame_visibility()

        # ③ TX 指标（按测试场景的功率档测上行）—— 勾选哪些就测哪些
        #    键集合随制式不同（LTE=maxpower/aclr/evm/freqerr；GSM=功率/频差/
        #    相差/开关谱/调制谱），切制式时由 _rebuild_tx_metric_cbs 重建。
        bf_tx = ttk.LabelFrame(metrics_row, text="③ TX 指标", padding=(8, 2))
        bf_tx.pack(side="left", fill="y", padx=(0, 8))
        self.tx_metric_frame = ttk.Frame(bf_tx)
        self.tx_metric_frame.pack(fill="x", expand=True)
        self._rebuild_tx_metric_cbs()

        # ④ RX 指标：只保留独立的灵敏度开关；信道集由上面的公共设置决定
        bf_rx = ttk.LabelFrame(metrics_row, text="④ RX 指标", padding=(8, 2))
        bf_rx.pack(side="left", fill="y")
        rframe = ttk.Frame(bf_rx)
        rframe.pack(fill="x", expand=True)
        self.sensitivity_cb = ttk.Checkbutton(
            rframe, text=metric_display_label("sensitivity"),
            variable=self.metric_vars["sensitivity"],
            command=self._on_metrics_change)
        self.sensitivity_cb.grid(row=0, column=0, sticky="w", padx=(2, 6), pady=3)
        _attach_sensitivity_tip(self.sensitivity_cb)
        # 外部衰减（旧版手动输入框已移除，改用 freq_loss_segments 按频段/信道
        # 自动插值补偿 EATT:OUTP/EATT:INP，见 retune_cell + else 快速路径）

        # ①②③④ 四个框不再显示（高度靠自身 padding 与上方设置框对齐）

        # 高级参数不再显示，使用 config.json / 默认值

        # idn_label 仅保留对象供连接逻辑写入（界面不再显示仪器信息，节省空间）
        self.idn_label = ttk.Label(root, text="")

        # ===== 结果区（Frame+Label 网格：每个单元格独立 Label，FAIL 单元格单独标红） =====
        # 用 Frame+Label 代替 Treeview：Treeview 只支持行级 tag 无法实现单元格级标红。
        self.res_frame = ttk.LabelFrame(root, text="测试结果",
                             padding=(6, 2))
        # 不再 expand：结果表高度固定为 6 行，窗口高度随之收紧
        self.res_frame.pack(fill="x")
        # 耗时统计原本单独占一行（空文本时留下红框所示空白），现改为写入状态栏，
        # 结果区不再预留该行。保留对象以兼容 _show_result 的 config 调用。
        self.elapsed_label = ttk.Label(self.res_frame, text="",
                                       foreground="#4a9eda")
        self._build_result_grid(self.cfg_loaded)
        # 初始化功率工况输入框可用状态
        self.after(0, self._on_sens_mode_change)

        # 底部状态栏：先 pack side="bottom"，切最底部空间
        # 保留控件引用：AT 熔断等告警要把状态栏切成红字（Alert.TLabel），
        # ttk.Label 换色必须走 style，直接 config(foreground=) 在 vista 主题无效。
        try:
            ttk.Style().configure("Alert.TLabel", foreground="#c0392b")
        except Exception:
            pass
        self.status_label = ttk.Label(self, textvariable=self.status_var, anchor="w",
                                      relief="sunken", padding=(6, 2))
        self.status_label.pack(fill="x", side="bottom")
        # 日志区：固定 15 行高，右侧垂直滚动条可回看历史
        log_frame = ttk.Frame(self)
        log_frame.pack(fill="x", pady=(1, 0))
        self.log_box = tk.Text(log_frame, height=LOG_BOX_LINES, wrap="word",
                               bg="#1e1e1e", fg="#d4d4d4",
                               insertbackground="#d4d4d4")
        log_sb = ttk.Scrollbar(log_frame, orient="vertical",
                               command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=log_sb.set)
        self.log_box.pack(side="left", fill="both", expand=True)
        log_sb.pack(side="right", fill="y")
        # 日志区滚轮：Text 的类绑定按像素滚（%D/3），这里统一成「每格 3 行」，
        # 并把滚动条与外框留白一并覆盖（指针停在哪都能滚）；小 delta（触摸板）
        # 交给 wheel_scroll_steps 累加余量，不会出现划半天不动
        def _log_wheel(e):
            steps = wheel_scroll_steps(self.log_box, e)
            if steps:
                try:
                    self.log_box.yview_scroll(-steps * 3, "units")
                except tk.TclError:
                    pass
            return "break"
        for _w in (log_frame, self.log_box, log_sb):
            _w.bind("<MouseWheel>", _log_wheel)
        # 标题与制式按钮高亮按启动时配置的制式初始化；窗口高度按内容收紧
        self._refresh_rat_ui_state()
        self._fit_window_height()

    # ---------------- 辅助 UI ----------------
    def _current_band_selection(self):
        """导出当前制式的频段/带宽勾选（切制式前缓存，切回来原样恢复）。"""
        return {
            "bands": [b for b in ALL_BANDS if self.band_vars[b].get()],
            "band_bws": {b: [w for w in BW_CHOICES if self.band_bw_vars[b][w].get()]
                         for b in ALL_BANDS},
        }

    def _apply_band_selection(self, sel):
        """按给定选择重建频段变量字典（制式切换时 ALL_BANDS 已变，必须整体重建）。"""
        bands = set(sel.get("bands") or ())
        bws = sel.get("band_bws") or {}
        self.band_vars = {b: tk.BooleanVar(value=(b in bands)) for b in ALL_BANDS}
        # 每个频段独立带宽：{band: {bw: BooleanVar}}；不支持的带宽恒 False
        self.band_bw_vars = {
            b: {w: tk.BooleanVar(value=(w in set(bws.get(b) or ())))
                for w in BW_CHOICES}
            for b in ALL_BANDS}
        # 表头带宽总控：点选某个带宽 → 对所有「已勾选且支持该带宽」的频段一次生效
        self.head_bw_vars = {w: tk.BooleanVar(value=False) for w in BW_CHOICES}
        self.head_bw_cbs = {}
        self.band_row_cbs = {}

    def _default_band_selection_for(self, name):
        """新制式的内置默认频段（无需用户再打开频段参数文件）。

        WCDMA 常用 Band I，GSM 优先 E-GSM 900；带宽是制式固定值，
        只勾各自唯一的占位列，避免切过去是空表导致无从下手。
        """
        if name == "LTE":
            return {"bands": [], "band_bws": {}}
        bands, _ = (RAT.load_bands() if RAT is not None else ({}, {}))
        if name == "WCDMA":
            preferred = [b for b in ("1", "8") if b in bands]
            bw = "B050"
        else:
            preferred = [b for b in ("E_GSM_900", "R_GSM_900", "GSM_850")
                         if b in bands]
            bw = "B014"
        if not preferred and bands:
            preferred = [next(iter(bands))]
        return {"bands": preferred,
                "band_bws": {b: [bw] for b in preferred}}

    def _refresh_metric_labels(self):
        """指标名随制式切换（内部键不变，报告/判定口径也不受影响）。"""
        for key, cb in (getattr(self, "tx_metric_cbs", None) or {}).items():
            try:
                cb.configure(text=metric_display_label(key))
            except tk.TclError:
                pass
        cb = getattr(self, "sensitivity_cb", None)
        if cb is not None:
            try:
                cb.configure(text=metric_display_label("sensitivity"))
            except tk.TclError:
                pass

    # ---------------- 制式相关的场景/指标切换 ----------------
    def _update_scenario_frame_visibility(self):
        """测试场景框随制式切换：GSM 显示 PCL 场景组，LTE/WCDMA 显示功率档组。

        两个子框都用 pack 管理，用 pack_forget/pack 切换（grid_remove 对
        pack 管理的控件无效）。
        """
        gsm = is_gsm_rat()
        lte_f = getattr(self, "scen_lte_frame", None)
        gsm_f = getattr(self, "scen_gsm_frame", None)
        if lte_f is not None:
            lte_f.pack_forget()
            if not gsm:
                lte_f.pack(fill="x", expand=True)
        if gsm_f is not None:
            gsm_f.pack_forget()
            if gsm:
                gsm_f.pack(fill="x", expand=True)
        # 自定义复选框未勾选时把对应的范围设置按钮置灰（复选场景）
        btn = getattr(self, "power_custom_btn", None)
        if btn is not None:
            btn.configure(state=("normal" if self.power_scenario_vars["custom"].get()
                                 else "disabled"))
        btn = getattr(self, "gsm_pcl_btn", None)
        if btn is not None:
            btn.configure(state=("normal" if self.power_scenario_vars["custom"].get()
                                 else "disabled"))
        # 测试信道「设置信道范围」按钮：只有勾选「自定义」后才可点击
        btn = getattr(self, "channel_range_btn", None)
        if btn is not None:
            btn.configure(state=("normal" if self.range_scan_var.get()
                                 else "disabled"))
        self._refresh_power_custom_hint()
        if gsm:
            self._refresh_gsm_pcl_hint()

    def _rebuild_tx_metric_cbs(self):
        """重建 ③ TX 指标勾选框（键集合随制式变化，切换后原地重建）。"""
        frame = getattr(self, "tx_metric_frame", None)
        if frame is None:
            return
        for _w in frame.winfo_children():
            _w.destroy()
        self.tx_metric_cbs = {}
        for i, k in enumerate(tx_metric_keys_now()):
            var = self.metric_vars.get(k)
            if var is None:
                var = tk.BooleanVar(value=False)
                self.metric_vars[k] = var
            cb = ttk.Checkbutton(frame, text=metric_display_label(k),
                                 variable=var, command=self._on_metrics_change)
            cb.grid(row=0, column=i, sticky="w", padx=(2, 14), pady=3)
            self.tx_metric_cbs[k] = cb
            # 只写报告的指标（GSM 开关谱/调制谱）：结果表里不出列，用户会以为
            # 没测到——悬停必须说清勾选含义和数据落在报告哪一页
            if k in REPORT_ONLY_METRIC_KEYS:
                try:
                    _attach_tip(cb, report_only_metric_tip(k), mono=True)
                except Exception:
                    pass

    def _apply_rat_metrics(self):
        """切换制式时按制式缓存恢复指标勾选，并重建勾选框与结果表。

        键集合随制式不同：离开当前制式先把勾选存进 _rat_metric_cache，
        进入新制式后从缓存（或配置）恢复，缺失键默认全选。
        """
        cur = str(self.rat_var.get()).strip().upper() or "LTE"
        saved = getattr(self, "_rat_metric_cache", {}).get(cur)
        if saved is None:
            cfg_metrics = self.cfg_loaded.get("metrics") or {}
            saved = {k: bool(cfg_metrics.get(k, True))
                     for k in all_metric_keys_now()}
        self.metric_vars = {}
        for k in all_metric_keys_now():
            self.metric_vars[k] = tk.BooleanVar(value=bool(saved.get(k, True)))
        self._rebuild_tx_metric_cbs()
        cb = getattr(self, "sensitivity_cb", None)
        if cb is not None:
            cb.configure(variable=self.metric_vars["sensitivity"],
                         text=metric_display_label("sensitivity"))

    def _merged_rat_metrics(self):
        """合并各制式的指标勾选：当前制式用实际勾选，其它制式用缓存/配置。

        基准取配置文件里的 metrics（覆盖本次会话未访问过的制式的键），
        再叠加按制式缓存与当前实际勾选。
        """
        out = dict(self.cfg_loaded.get("metrics") or {})
        for saved in (getattr(self, "_rat_metric_cache", {}) or {}).values():
            out.update({k: bool(v) for k, v in saved.items()})
        out.update({k: bool(v.get()) for k, v in self.metric_vars.items()})
        return out

    def _snapshot_rat_metrics(self):
        """把当前指标勾选存入按制式缓存（切制式前调用）。"""
        cur = str(self.rat_var.get()).strip().upper() or "LTE"
        cache = getattr(self, "_rat_metric_cache", None)
        if cache is None:
            cache = self._rat_metric_cache = {}
        cache[cur] = {k: bool(v.get()) for k, v in self.metric_vars.items()}

    def _on_gsm_pcl_mode_change(self):
        """兼容旧调用：GSM 场景现在与 LTE 共用复选回调。"""
        self._on_sens_mode_change()

    def _open_gsm_pcl_range_dialog(self):
        """弹窗为每个已勾选 GSM 频段设置 PCL 范围（做法同测试信道的【设置范围】）。

        GSM 带宽唯一固定，所以只按频段设置（没有带宽维度）；首末须落在该
        频段的合法 PCL 区间（900 族 5~19 / DCS1800·PCS1900 0~15）。
        **同一频段可以加多组**（如先加 5-7 再加 15-19，只测这两段，跳过中间），
        列表里一行一组，选中后可单独删除；组间重叠/相邻会自动合并。
        取消时恢复进入前的范围表；未设置的频段按 Pmax 测。
        """
        bands = [b for b in ALL_BANDS if self.band_vars[b].get()]
        if not bands:
            messagebox.showinfo("自定义PCL范围", "请先勾选频段。")
            return
        orig = json.loads(json.dumps(self.gsm_pcl_ranges))
        win = tk.Toplevel(self)
        win.title("自定义PCL范围")
        win.transient(self)
        win.resizable(False, False)
        ttk.Label(win, text="选择频段，填首/末 PCL 后点【添加】；"
                            "同一频段可添加多组（如先加 5-7 再加 15-19）；"
                            "鼠标停在输入框上可查看该频段合法范围；"
                            "未设置的频段按 Pmax 测。").pack(
                                anchor="w", padx=10, pady=(10, 6))
        band_names = [band_label(b) for b in bands]
        band_by_name = {band_label(b): b for b in bands}
        row1 = ttk.Frame(win)
        row1.pack(fill="x", padx=10, pady=2)
        ttk.Label(row1, text="频段").pack(side="left")
        band_cb = ttk.Combobox(row1, values=band_names, state="readonly", width=14)
        band_cb.set(band_names[0])
        band_cb.pack(side="left", padx=(4, 12))
        row2 = ttk.Frame(win)
        row2.pack(fill="x", padx=10, pady=2)
        ttk.Label(row2, text="首PCL").pack(side="left")
        start_e = ttk.Entry(row2, width=7)
        start_e.pack(side="left", padx=(4, 10))
        ttk.Label(row2, text="末PCL").pack(side="left")
        end_e = ttk.Entry(row2, width=7)
        end_e.pack(side="left", padx=4)

        def range_tip_text():
            """首/末输入框悬停提示：随当前频段动态给出合法 PCL 区间。"""
            b = band_by_name.get(band_cb.get())
            if not b:
                return "请先选择频段。"
            lo, hi = rat_drivers.gsm_pcl_allowed(b)
            return ("%s 合法 PCL：%d ~ %d（共 %d 级，每级 2dB）\n"
                    "900 族：PCL5=33dBm … PCL19=5dBm\n"
                    "DCS1800/PCS1900：PCL0=30dBm … PCL15=0dBm\n"
                    "首/末 PCL 须落在此范围内，范围内每个 PCL 在结果表占一组指标列。\n"
                    "同一频段可以添加多组：只测加进去的那几段，中间不测。"
                    % (band_label(b), lo, hi, hi - lo + 1))

        _attach_tip(start_e, range_tip_text)
        _attach_tip(end_e, range_tip_text)

        entries = []

        def refresh_list():
            """已设列表：一行一组（同频段可多行），entries 与行号一一对应。"""
            entries[:] = []
            for b in ALL_BANDS:
                if b not in bands:
                    continue
                for lo, hi in (self.gsm_pcl_ranges.get(b) or []):
                    entries.append((b, lo, hi))
            lb.delete(0, tk.END)
            for b, lo, hi in entries:
                pcls = gsm_pcl_list_for(b, {"gsm_pcl_mode": "range",
                                            "gsm_pcl_ranges": {b: [[lo, hi]]}})
                lb.insert(tk.END, "%s : PCL%d~PCL%d（%d 级，%s）" %
                          (band_label(b), lo, hi, len(pcls), _pcl_span(pcls)))

        def add_range():
            b = band_by_name.get(band_cb.get())
            if not b:
                messagebox.showwarning("自定义PCL范围", "请选择频段。", parent=win)
                return
            try:
                lo, hi = int(start_e.get().strip()), int(end_e.get().strip())
            except ValueError:
                messagebox.showwarning("自定义PCL范围", "首末 PCL 必须是整数。",
                                       parent=win)
                return
            if lo > hi:
                lo, hi = hi, lo
            a_lo, a_hi = rat_drivers.gsm_pcl_allowed(b)
            if lo < a_lo or hi > a_hi:
                messagebox.showwarning(
                    "自定义PCL范围",
                    "%s 合法 PCL 为 %d~%d。" % (band_label(b), a_lo, a_hi),
                    parent=win)
                return
            # 追加一组（不是覆盖）：同频段多组各自生效，重叠/相邻由归一化合并
            groups = list(self.gsm_pcl_ranges.get(b) or [])
            groups.append([lo, hi])
            self.gsm_pcl_ranges[b] = groups
            self.gsm_pcl_ranges = normalize_gsm_pcl_ranges(self.gsm_pcl_ranges)
            refresh_list()

        def del_range():
            """选中一行只删这一组；该频段最后一组被删掉才整体回到 Pmax。"""
            sel = lb.curselection()
            if not sel:
                return
            b, lo, hi = entries[sel[0]]
            left = [g for g in (self.gsm_pcl_ranges.get(b) or [])
                    if not (int(g[0]) == lo and int(g[1]) == hi)]
            if left:
                self.gsm_pcl_ranges[b] = left
            else:
                self.gsm_pcl_ranges.pop(b, None)
            refresh_list()

        def clear_all():
            if not self.gsm_pcl_ranges:
                return
            if not messagebox.askyesno("自定义PCL范围",
                                       "清空所有已设置的 PCL 范围？\n"
                                       "清空后所有频段都按 Pmax 测。",
                                       parent=win):
                return
            self.gsm_pcl_ranges.clear()
            refresh_list()

        ttk.Button(row2, text="添加", width=8, command=add_range).pack(
            side="left", padx=(12, 0))
        ttk.Label(win, text="已设置范围（一行一组；选中后可单独删除）:").pack(
            anchor="w", padx=10, pady=(8, 2))
        lb = tk.Listbox(win, width=48, height=7)
        lb.pack(padx=10, fill="both")
        refresh_list()
        row3 = ttk.Frame(win)
        row3.pack(fill="x", padx=10, pady=6)
        ttk.Button(row3, text="删除选中", command=del_range).pack(side="left")
        ttk.Button(row3, text="清空全部", command=clear_all).pack(side="left",
                                                                 padx=(6, 0))
        ttk.Button(row3, text="取消", command=lambda: (
            self.gsm_pcl_ranges.clear(),
            self.gsm_pcl_ranges.update(orig), win.destroy())).pack(side="right")
        ttk.Button(row3, text="确定", command=lambda: (
            self._refresh_gsm_pcl_hint(), self._refresh_band_bw_summary(),
            self._on_sens_mode_change(),   # PCL 范围变了 → 立即重建 @PCL 指标列
            win.destroy())).pack(side="right", padx=(0, 6))
        # 弹窗居中（与信道范围对话框同口径）
        win.update_idletasks()
        tx = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        ty = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 2
        win.geometry("+%d+%d" % (max(0, tx), max(0, ty)))
        win.grab_set()

    def _open_power_custom_range_dialog(self):
        """LTE/WCDMA 自定义闭环功率范围：按 (频段,带宽) 添加多段 dBm 范围。

        与【自定义信道范围】同样的交互：选中频段/带宽 → 填首末 dBm → 添加；
        同一 (频段,带宽) 可添加多组，重叠/相邻自动合并；'*' 表示该频段所有
        带宽共用。取消时整体回滚。
        """
        pairs = [(b, w) for b in ALL_BANDS if self.band_vars[b].get()
                 for w in BW_CHOICES if w in band_supported_bws(b)
                 and self.band_bw_vars[b][w].get()]
        # 即使没勾任何频段也允许打开：全局项（所有频段 / 所有带宽）本身可用
        orig = json.loads(json.dumps(self.power_custom_ranges))
        win = tk.Toplevel(self)
        win.title("自定义功率范围（闭环功率 dBm）")
        win.transient(self)
        win.resizable(False, False)
        ttk.Label(win, text="选择频段×带宽，填首末闭环功率(dBm)后点【添加】；"
                            "同一组合可添加多组（逐整数 dBm 测）。\n"
                            "带宽选 '*' = 该频段所有带宽共用；"
                            "频段选 '%s' = 所有频段所有带宽共用（个别频段单独设置时优先）。"
                            "未设置的组合不测自定义档。" % ALL_BANDS_LABEL).pack(
                                anchor="w", padx=10, pady=(10, 6))
        band_names, band_by_name = [ALL_BANDS_LABEL], {ALL_BANDS_LABEL: "*"}
        for b, _w in pairs:
            nm = band_label(b)
            if nm not in band_by_name:
                band_names.append(nm)
                band_by_name[nm] = b
        row1 = ttk.Frame(win)
        row1.pack(fill="x", padx=10, pady=2)
        ttk.Label(row1, text="频段").pack(side="left")
        band_cb = ttk.Combobox(row1, values=band_names, state="readonly", width=18)
        # 有勾选频段时默认落在第一个真实频段（保持原来的操作习惯），
        # 一个都没勾时才默认全局项——避免手滑把定点设置加成全局规则。
        band_cb.set(band_names[1] if len(band_names) > 1 else band_names[0])
        band_cb.pack(side="left", padx=(4, 10))
        ttk.Label(row1, text="带宽").pack(side="left")
        bws = sorted({w for b, w in pairs if b == band_by_name[band_cb.get()]})
        bw_cb = ttk.Combobox(row1, values=["*"] + bws, state="readonly", width=9)
        bw_cb.set("*")
        bw_cb.pack(side="left", padx=4)

        def on_band_change(_evt=None):
            b = band_by_name.get(band_cb.get())
            if b == "*":                 # 全局项只有"所有带宽"一种口径
                bw_cb.configure(values=["*"])
            else:
                _bws = sorted({_w for _b, _w in pairs if _b == b})
                bw_cb.configure(values=["*"] + _bws)
            bw_cb.set("*")
        band_cb.bind("<<ComboboxSelected>>", on_band_change)

        row2 = ttk.Frame(win)
        row2.pack(fill="x", padx=10, pady=2)
        ttk.Label(row2, text="首 dBm").pack(side="left")
        start_e = ttk.Entry(row2, width=7)
        start_e.pack(side="left", padx=(4, 10))
        ttk.Label(row2, text="末 dBm").pack(side="left")
        end_e = ttk.Entry(row2, width=7)
        end_e.pack(side="left", padx=4)
        _attach_tip(start_e, "闭环功率目标，范围 -50~23 dBm（整数）。\n"
                             "LTE：CONF:LTE:SIGN:UL:TPC:CLTPower + TPC:SET CLOop\n"
                             "WCDMA：TPC:SET CLOsed + TPC:CLT:SET\n"
                             "同一 (频段,带宽) 可添加多段，逐整数 dBm 测。")
        _attach_tip(end_e, "闭环功率目标，范围 -50~23 dBm（整数）。\n"
                           "首末相同 = 只测一个功率点。")

        entries = []

        def refresh_list():
            entries[:] = []
            for b, bwmap in self.power_custom_ranges.items():
                for bw, groups in bwmap.items():
                    for lo, hi in groups:
                        entries.append((b, bw, lo, hi))
            lb.delete(0, tk.END)
            for b, bw, lo, hi in entries:
                lb.insert(tk.END, "%s / %s : %d~%d dBm（%d 点）" %
                          (ALL_BANDS_LABEL if b == "*" else band_label(b),
                           "所有带宽" if bw == "*" else bw, lo, hi, hi - lo + 1))

        def add_range():
            b = band_by_name.get(band_cb.get())
            bw = str(bw_cb.get().strip())
            if not b or not bw:
                messagebox.showwarning("自定义功率范围", "请选择频段和带宽。", parent=win)
                return
            try:
                lo, hi = int(start_e.get().strip()), int(end_e.get().strip())
            except ValueError:
                messagebox.showwarning("自定义功率范围", "首末功率必须是整数 dBm。",
                                       parent=win)
                return
            if not (-50 <= lo <= 23 and -50 <= hi <= 23):
                messagebox.showwarning("自定义功率范围",
                                       "闭环功率范围为 -50~23 dBm。", parent=win)
                return
            if lo > hi:
                lo, hi = hi, lo
            bwmap = dict(self.power_custom_ranges.get(b) or {})
            bwmap.setdefault(bw, []).append([lo, hi])
            self.power_custom_ranges[b] = bwmap
            self.power_custom_ranges = normalize_power_custom_ranges(
                self.power_custom_ranges)
            refresh_list()

        def del_range():
            sel = lb.curselection()
            if not sel:
                return
            b, bw, lo, hi = entries[sel[0]]
            bwmap = self.power_custom_ranges.get(b) or {}
            left = [g for g in bwmap.get(bw, [])
                    if not (int(g[0]) == lo and int(g[1]) == hi)]
            if left:
                bwmap[bw] = left
            else:
                bwmap.pop(bw, None)
            if bwmap:
                self.power_custom_ranges[b] = bwmap
            else:
                self.power_custom_ranges.pop(b, None)
            refresh_list()

        def clear_all():
            if not self.power_custom_ranges:
                return
            if not messagebox.askyesno("自定义功率范围",
                                       "清空所有已设置的闭环功率范围？", parent=win):
                return
            self.power_custom_ranges.clear()
            refresh_list()

        ttk.Button(row2, text="添加", width=8, command=add_range).pack(
            side="left", padx=(12, 0))
        ttk.Label(win, text="已设置范围（一行一组；选中后可单独删除）:").pack(
            anchor="w", padx=10, pady=(8, 2))
        lb = tk.Listbox(win, width=48, height=7)
        lb.pack(padx=10, fill="both")
        refresh_list()
        row3 = ttk.Frame(win)
        row3.pack(fill="x", padx=10, pady=6)
        ttk.Button(row3, text="删除选中", command=del_range).pack(side="left")
        ttk.Button(row3, text="清空全部", command=clear_all).pack(side="left",
                                                                 padx=(6, 0))
        ttk.Button(row3, text="取消", command=lambda: (
            self.power_custom_ranges.clear(),
            self.power_custom_ranges.update(orig), win.destroy())).pack(side="right")
        ttk.Button(row3, text="确定", command=lambda: (
            self._refresh_power_custom_hint(), self._on_metrics_change(),
            win.destroy())).pack(side="right", padx=(0, 6))
        win.update_idletasks()
        tx = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        ty = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 2
        win.geometry("+%d+%d" % (max(0, tx), max(0, ty)))
        win.grab_set()

    def _power_scenario_tip(self, key):
        """三个复选场景的悬停说明：按当前制式只显示对应信息。"""
        rat = str(self.rat_var.get()).strip().upper() or "LTE"
        if is_gsm_rat():
            return {
                "high": "PCLmax（MS 最大发射功率档）\n"
                        "• 900 族：PCL5 = 33dBm\n"
                        "• DCS1800 / PCS1900：PCL0 = 30dBm\n"
                        "可与 PCLmin / 自定义复选，取各档 PCL 的并集。",
                "low": "PCLmin（MS 最小发射功率档）\n"
                       "• 900 族：PCL19 = 5dBm\n"
                       "• DCS1800 / PCS1900：PCL15 = 0dBm\n"
                       "可与 PCLmax / 自定义复选。",
                "custom": "自定义 PCL：按频段设置首末 PCL，每个频段可多段\n"
                          "• 900 族 PCL 5~19；DCS/PCS PCL 0~15\n"
                          "结果表按 @PCLmax / @PCLmin / @PCLc1.. 对齐各频段（自定义档标 @PCLcN，不再错标成 PCLmin/max）；未设置范围的频段按 PCLmax 测。\n"
                          "与 PCLmax/PCLmin 复选时合并去重。",
            }.get(key, "")
        if rat.startswith("WCD"):
            return {
                "high": "Pmax：UE 上行最大发射功率\n"
                        "• WCDMA：TPC:SET ALL1\n"
                        "可与 Pmin / 自定义复选，各档在结果表各占一列。",
                "low": "Pmin：UE 上行小功率档\n"
                       "• WCDMA：走仪表 MINPower（最小发射功率）\n"
                       "可与 Pmax / 自定义复选。",
                "custom": "自定义：闭环功率目标（按 dBm 填写）\n"
                          "按【频段 + 带宽】分别设置，可多段，逐整数 dBm 测；\n"
                          "带宽 '*' = 该频段所有带宽共用。\n"
                          "每个功率值在结果表多一列，与 Pmax/Pmin 并列。",
            }.get(key, "")
        # LTE（默认）
        return {
            "high": "Pmax：UE 上行最大发射功率\n"
                    "• LTE：CONF:LTE:SIGN:UL:TPC:SET MAXPower（约 23dBm）\n"
                    "可与 Pmin / 自定义复选，各档在结果表各占一列。",
            "low": "Pmin：UE 上行小功率档\n"
                   "• LTE：走仪表 MINPower（最小发射功率）\n"
                   "可与 Pmax / 自定义复选。",
            "custom": "自定义：闭环功率目标（按 dBm 填写）\n"
                      "按【频段 + 带宽】分别设置，可多段，逐整数 dBm 测；\n"
                      "带宽 '*' = 该频段所有带宽共用。\n"
                      "每个功率值在结果表多一列，与 Pmax/Pmin 并列。",
        }.get(key, "")

    def _refresh_power_custom_hint(self):
        """LTE/WCDMA 自定义功率范围摘要（挂在【设置功率范围】的悬停提示里）。"""
        var = getattr(self, "power_custom_hint_var", None)
        if var is None:
            return
        if is_gsm_rat() or not self.power_custom_ranges:
            var.set("")
            return
        parts = []
        for band in list(self.power_custom_ranges)[:2]:
            bwmap = self.power_custom_ranges[band]
            segs = []
            for bw, groups in list(bwmap.items())[:2]:
                segs.append("%s:%s" % (bw, ",".join(
                    ("%d~%d" % (int(lo), int(hi))) for lo, hi in groups)))
            parts.append("%s[%s]" % (band_label(band), " ".join(segs)))
        txt = "生效：" + "；".join(parts)
        if len(self.power_custom_ranges) > 2:
            txt += " 等 %d 个频段" % len(self.power_custom_ranges)
        var.set(txt)

    def _gsm_pcl_tip_text(self):
        """「自定义PCL范围」按钮的悬停提示：合法区间 + 当前生效情况。

        原来是按钮下方一行蓝色小字，界面改成只留三个档位按钮后，这部分信息
        全部搬到悬停提示里（含随勾选/范围表实时刷新的「生效：…」）。
        """
        head = ("自定义 PCL 范围（按频段单独设置，做法同测试信道的【设置信道范围】）\n"
                "  • 900 族（GSM450/480/850/P/E/R/ER-GSM900）：PCL 5~19\n"
                "    5=33dBm，19=5dBm，每级 2dB\n"
                "  • DCS1800 / PCS1900：PCL 0~15（0=30dBm，15=0dBm）\n"
                "同一频段可添加多组（只测加进去的那几段，中间不测）。\n"
                "未设置范围的频段按 PCLmax 测；结果表按 @PCLmax / @PCLmin / @PCLc1.. 对齐各频段。")
        var = getattr(self, "gsm_pcl_hint_var", None)
        body = str(var.get()) if var is not None else ""
        # hint 里自带「生效：」前缀，这里换成「当前生效：」，避免出现「当前：生效：」
        if body.startswith("生效："):
            body = body[len("生效："):]
        return head + ("\n\n当前生效：" + body if body else "")

    def _refresh_gsm_pcl_hint(self):
        """自定义PCL范围摘要：列出已设频段生效的 PCL，未设置的按 Pmax 测。

        文本只写进 gsm_pcl_hint_var，由「自定义PCL范围」按钮的悬停提示展示
        （界面不再有常驻的蓝色提示行）。只有 range 档才展开明细；max/min 档
        只给该档的 PCL 区间提示。界面汇总只取前两个频段，超出的用
        「等 N 个频段」，避免提示框过宽。
        """
        var = getattr(self, "gsm_pcl_hint_var", None)
        if var is None:
            return
        if not is_gsm_rat():
            var.set("")
            return
        bands = [b for b in ALL_BANDS if self.band_vars[b].get()]
        mode = str(self.gsm_pcl_mode_var.get() or "max")
        if mode == "range":
            if not bands:
                var.set("自定义PCL范围：先勾选频段")
                return
            setb = [b for b in bands if self.gsm_pcl_ranges.get(b)]
            unset = [b for b in bands if not self.gsm_pcl_ranges.get(b)]

            def _one(b):
                """单个频段的生效描述：多组时标出组数，避免以为是整段。"""
                pcls = gsm_pcl_list_for(b, {"gsm_pcl_mode": "range",
                                            "gsm_pcl_ranges": self.gsm_pcl_ranges})
                n_g = len(self.gsm_pcl_ranges.get(b) or [])
                return "%s %s%s" % (band_label(b), _pcl_span(pcls),
                                    "(%d组)" % n_g if n_g > 1 else "")

            if setb:
                txt = "生效：" + "；".join(_one(b) for b in setb[:2])
                if len(setb) > 2:
                    txt += " 等 %d 个频段" % len(setb)
            else:
                txt = "生效：未设置任何频段（全部按 Pmax 测）"
            if unset:
                txt += "  ｜  %s%s未设置→按Pmax" % (
                    "、".join(band_label(b) for b in unset[:2]),
                    "等 %d 个频段" % len(unset) if len(unset) > 2 else "")
            var.set(txt)
            return
        # max/min 档：直接说明该档在每个频段对应哪个 PCL（Pmax=PCL5/PCL0）
        picks = []
        if any(rat_drivers.gsm_pcl_family(b) == "900" for b in bands) and bands:
            picks.append("900 族 PCL5/33dBm" if mode == "max"
                         else "900 族 PCL19/5dBm")
        if any(rat_drivers.gsm_pcl_family(b) == "dcs" for b in bands):
            picks.append("DCS·PCS PCL0/30dBm" if mode == "max"
                         else "DCS·PCS PCL15/0dBm")
        tag = "Pmax" if mode == "max" else "Pmin"
        var.set("%s：%s" % (tag, "；".join(picks) if picks else "先勾选频段"))

    def _fit_window_height(self):
        """按内容实际高度收紧窗口：WCDMA/GSM 简化频段面板比 LTE 矩阵矮。"""
        try:
            self.update_idletasks()
            req = self.winfo_reqheight()
            w = self.winfo_width()
            if w <= 1:                       # 尚未显示（启动早期）用默认宽
                w = 1320
            h = max(860, min(req + 8, 1010))
            self.geometry("%dx%d" % (int(w), int(h)))
        except tk.TclError:
            pass

    def _refresh_rat_ui_state(self):
        """窗口标题 + 三个制式按钮的高亮状态（切换后立即生效）。"""
        name = str(self.rat_var.get()).strip().upper() or "LTE"
        self.title("CMW500 %s 射频指标测试工具（信令模式）" % name)
        for key, btn in (getattr(self, "rat_btns", None) or {}).items():
            try:
                btn.configure(style=("RatActive.TButton" if key == name
                                     else "Rat.TButton"))
            except tk.TclError:
                pass
        self._rat_ui_ready = True

    def _install_checkmark_style(self, style):
        """clam 主题的勾选框是 ×，用勾形图片替换 indicator，显示为 ✓。

        PhotoImage 必须保持引用，否则会被 GC 导致图标空白，故挂到 self。
        """
        def make_img(checked):
            im = tk.PhotoImage(width=14, height=14)
            im.put("#ffffff", (0, 0, 13, 13))
            for i in range(14):
                im.put("#8a8a8a", (i, 0)); im.put("#8a8a8a", (i, 13))
                im.put("#8a8a8a", (0, i)); im.put("#8a8a8a", (13, i))
            if checked:
                for x, y in [(3, 7), (3, 8), (4, 8), (4, 9), (5, 9), (5, 10),
                             (6, 9), (6, 8), (7, 7), (7, 6), (8, 5), (8, 4),
                             (9, 3), (9, 4), (10, 3), (10, 2)]:
                    im.put("#1a7d32", (x, y))
            return im

        try:
            self._chk_off = make_img(False)
            self._chk_on = make_img(True)
            style.element_create(
                "Checkmark.indicator", "image",
                self._chk_off, ("selected", self._chk_on),
                ("disabled", self._chk_off), ("selected disabled", self._chk_on))
            style.layout("TCheckbutton", [
                ("Checkbutton.padding", {"sticky": "nswe", "children": [
                    ("Checkmark.indicator", {"side": "left", "sticky": ""}),
                    ("Checkbutton.focus", {"side": "left", "sticky": "w", "children": [
                        ("Checkbutton.label", {"sticky": "nswe"})]})]})])
        except Exception as exc:
            # 样式定制失败不影响功能（退化为 clam 原生勾选框）
            # 此处 log_box 尚未创建，只写文件日志/控制台，不走 self.log()
            msg = "[样式] 勾形勾选框设置失败，使用默认: %s" % exc
            if getattr(self, "run_log", None):
                self.run_log.write(msg)
            print(msg)

    def _scroll_checklist(self, parent, options, var_dict, ncols=6, height=92):
        outer = ttk.Frame(parent)
        canvas = tk.Canvas(outer, height=height, highlightthickness=0)
        sb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        canvas.create_window((0, 0), window=inner, anchor="nw")
        for i, opt in enumerate(options):
            ttk.Checkbutton(inner, text=opt, variable=var_dict[opt], width=7).grid(
                row=i // ncols, column=i % ncols, sticky="w", padx=2, pady=1)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.configure(yscrollcommand=sb.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        outer.columnconfigure(0, weight=1)
        return outer

    # ---------------- 频段 × 各自带宽 矩阵 ----------------
    def _build_band_bw_matrix(self):
        """每个频段一行，单独勾选该频段要测的带宽（制式切换时原地重建）。

        可选带宽完全取自内置 specs/<制式>/bands.json（band_supported_bws）；
        不支持的带宽显示灰色 — 且不创建勾选框，从源头杜绝非法组合。
        WCDMA/GSM 频段少、带宽由制式唯一固定，走横向简化面板（_build_band_flow）。
        """
        if RAT is not None:
            self._build_band_flow()
            return
        old = getattr(self, "_band_box", None)
        if old is not None:
            try:
                old.destroy()
            except tk.TclError:
                pass
        bw_cols = ui_bw_choices()
        ncol = len(bw_cols)
        # 标题直接写在 LabelFrame 边框上：原先 text="" 的空标题仍会占一整行
        # 字高（实测 28px 纯空白，就是用户圈出来的那条缝），把标题挪到边框上
        # 后这段空白正好被标题用掉，行内不再单独放一个「频段与带宽」Label。
        box = ttk.LabelFrame(self.band_host, text="频段与带宽", padding=(8, 2))
        self._band_box = box
        box.pack(fill="x", pady=(0, 5))

        # 标题与批量按钮同一行：三个批量按钮保持与右侧 4 个按钮相同的常规高度，
        # 行高由按钮自身高度决定（不再锁死 58px 拉伸）
        bar = ttk.Frame(box)
        bar.pack(fill="x", pady=(0, 4))
        ttk.Button(bar, text="最小带宽", width=8, style="Bar.TButton",
                   command=self._bulk_band_bws_min).pack(
                       side="left", padx=(2, 6))
        ttk.Button(bar, text="全部带宽", width=8, style="Bar.TButton",
                   command=lambda: self._bulk_band_bws(True)).pack(
                       side="left", padx=(0, 6))
        ttk.Button(bar, text="清空选择", width=8, style="Bar.TButton",
                   command=self._clear_all_selection).pack(
                       side="left", padx=(0, 6))
        ttk.Label(bar, textvariable=self.band_bw_summary_var,
                  foreground="#2e7d32", anchor="e").pack(side="right")

        hint = ttk.Frame(box)
        hint.pack(fill="x", pady=(0, 4))
        _bw_hint = ("带宽固定 3.84MHz / 200kHz（制式决定，不可选）；"
                    if RAT is not None else
                    "勾选频段默认只勾 10MHz（不支持则取最接近的）；")
        ttk.Label(hint,
                  text="批量：先勾选多个频段，点【最小带宽】各自只勾最小支持带宽，"
                       "或点表头带宽复选框一次性全选/取消该带宽；"
                       + _bw_hint +
                       "【清空选择】会连已勾选频段一起取消；"
                       "灰色表头 = 当前无可作用频段。",
                  foreground="#4a9eda").pack(side="left")

        def setup_cols(fr):
            fr.columnconfigure(0, weight=0, minsize=112)
            for j in range(1, ncol + 1):
                fr.columnconfigure(j, weight=1, minsize=104)

        # 表头固定在滚动区外，滚动时始终可见
        head = ttk.Frame(box)
        head.pack(fill="x", padx=(0, 18))   # 右侧留滚动条宽度，与数据列对齐
        setup_cols(head)
        ttk.Label(head, text="频段", anchor="w").grid(
            row=0, column=0, sticky="w", padx=(2, 4))
        for j, w in enumerate(bw_cols, 1):
            cb = ttk.Checkbutton(head, text=bw_label(w),
                                 variable=self.head_bw_vars[w],
                                 command=lambda ww=w: self._on_head_bw_toggle(ww))
            cb.grid(row=0, column=j, sticky="w", padx=2)
            self.head_bw_cbs[w] = cb

        outer = ttk.Frame(box)
        outer.pack(fill="x")
        # 默认仅可见约 5 行频段（原 9 行占界面太高），其余靠右侧滚动条上下滑动
        canvas = tk.Canvas(outer, height=130, highlightthickness=0)
        sb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        win = canvas.create_window((0, 0), window=inner, anchor="nw")
        setup_cols(inner)
        canvas.configure(yscrollcommand=sb.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        outer.columnconfigure(0, weight=1)

        def _sync_width(_e=None):
            try:
                canvas.itemconfig(win, width=canvas.winfo_width())
            except tk.TclError:
                pass
        canvas.bind("<Configure>", _sync_width)
        inner.bind("<Configure>",
                   lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        def _wheel(e):
            # 3 格 ≈ 1.7 行频段；小 delta（触摸板）靠余量累加，不会再出现划半天不动
            steps = wheel_scroll_steps(canvas, e)
            if steps:
                try:
                    canvas.yview_scroll(-steps * 3, "units")
                except tk.TclError:
                    pass
            return "break"

        def _bind_wheel_tree(wgt):
            """把滚轮绑到滚动区里「每一个」控件上。

            原来只在 canvas/inner 上绑 <Enter>→bind_all，而 inner 里全是
            勾选框和标签：指针一碰到子控件，canvas 就收到 <Leave>（NotifyInferior）
            把 bind_all 解掉了，所以只有停在空白处滚轮才管用——正是「有时候滑不动」。
            现在子控件各绑一份，滚轮落在哪个格子都能带动画布。
            """
            wgt.bind("<MouseWheel>", _wheel)
            for _c in wgt.winfo_children():
                _bind_wheel_tree(_c)

        self.band_row_cbs = {}
        for i, b in enumerate(ALL_BANDS, 1):
            cb = ttk.Checkbutton(
                inner, text=band_label(b), variable=self.band_vars[b], width=12,
                command=lambda bb=b: self._on_band_toggle(bb))
            cb.grid(row=i, column=0, sticky="w", padx=(2, 4), pady=1)
            _attach_band_tip(cb, b, lambda b=b: self._band_tip_dynamic(b))
            self.band_row_cbs[b] = cb
            supported = band_supported_bws(b)
            for j, w in enumerate(bw_cols, 1):
                if w in supported:
                    ttk.Checkbutton(inner, text="", variable=self.band_bw_vars[b][w],
                                    command=self._refresh_band_bw_summary).grid(
                        row=i, column=j, sticky="w", padx=2, pady=1)
                else:
                    ttk.Label(inner, text="—", foreground="#aaaaaa").grid(
                        row=i, column=j, sticky="w", padx=2, pady=1)
        # 行控件已建完，再把滚轮一次性铺到整个「工作频段与带宽」框里的所有控件
        # （含表头/提示行/批量按钮/滚动条），指针停在哪都能滚动这个列表
        _bind_wheel_tree(box)
        self._refresh_band_bw_summary()

    def _build_band_flow(self):
        """WCDMA/GSM 简化频段面板：频段横向铺开，不设带宽列。

        这两个制式频段只有 9/21 个、带宽由制式唯一固定（3.84MHz / 200kHz），
        竖排矩阵 + 一列"占位带宽"既占高度又容易让人误解成还要选带宽。
        GSM/WCDMA 全部单行铺开（WCDMA 21 个短标签 B1~B21 约 900px 也在窗口内），
        勾频段即完成选择。
        """
        old = getattr(self, "_band_box", None)
        if old is not None:
            try:
                old.destroy()
            except tk.TclError:
                pass
        self.band_row_cbs = {}
        bw_txt = bw_label("B050" if RAT.key == "WCDMA" else "B014")
        # 标题写边框上：text="" 的空标题仍占一整行字高（约 28px 纯空白），
        # 与 LTE 面板同样的处理，见 _build_band_bw_matrix。
        box = ttk.LabelFrame(self.band_host, text="频段选择", padding=(8, 2))
        self._band_box = box
        box.pack(fill="x", pady=(0, 5))

        bar = ttk.Frame(box)
        bar.pack(fill="x", pady=(0, 4))
        ttk.Button(bar, text="全选", width=6, style="Bar.TButton",
                   command=self._select_all_bands).pack(side="left", padx=(2, 6))
        ttk.Button(bar, text="清空", width=6, style="Bar.TButton",
                   command=self._clear_all_selection).pack(side="left", padx=(0, 6))
        ttk.Label(bar, text="带宽固定 %s（由制式决定，无需选择）" % bw_txt,
                  foreground="#4a9eda").pack(side="left", padx=(0, 12))
        ttk.Label(bar, textvariable=self.band_bw_summary_var,
                  foreground="#2e7d32", anchor="e").pack(side="right")

        flow = ttk.Frame(box)
        flow.pack(fill="x")
        # GSM / WCDMA 全部单行铺开，勾频段即完成选择
        ncol = len(ALL_BANDS)
        for i, b in enumerate(ALL_BANDS):
            cb = ttk.Checkbutton(flow, text=band_label(b),
                                 variable=self.band_vars[b],
                                 command=lambda bb=b: self._on_band_toggle(bb))
            cb.grid(row=i // ncol, column=i % ncol, sticky="w", padx=2, pady=2)
            _attach_band_tip(cb, b, lambda b=b: self._band_tip_dynamic(b))
            self.band_row_cbs[b] = cb
        self._refresh_band_bw_summary()

    def _select_all_bands(self):
        """简化面板的【全选】：勾选当前制式全部频段（带宽是固定占位列）。"""
        for b in ALL_BANDS:
            self.band_vars[b].set(True)
            for w in band_supported_bws(b):
                self.band_bw_vars[b][w].set(True)
        self._refresh_band_bw_summary()

    def _head_bw_targets(self, bw):
        """表头总控作用对象：已勾选且支持该带宽的频段。"""
        return [b for b in ALL_BANDS
                if self.band_vars[b].get() and bw in band_supported_bws(b)]

    def _on_head_bw_toggle(self, bw):
        """点表头某个带宽复选框 → 所有已勾选且支持它的频段一次全选/全取消。"""
        on = self.head_bw_vars[bw].get()
        targets = self._head_bw_targets(bw)
        for b in targets:
            self.band_bw_vars[b][bw].set(on)
        if targets:
            self._set_status("表头批量：%s 已%s %d 个已勾选频段" %
                             (bw_label(bw), "勾选" if on else "取消", len(targets)))
        self._refresh_band_bw_summary()

    def _on_band_toggle(self, band):
        """勾选频段时若该频段一个带宽都没选，默认只勾 10MHz；取消勾选时清空其带宽。

        不支持 10MHz 的频段取最接近的支持带宽（5MHz/3MHz）并在状态栏提示；
        用户已手动勾过带宽的频段保持原样，不覆盖其选择。
        取消频段勾选时一并清掉该频段已勾带宽，避免留下"带宽勾着但频段没选"
        的残留状态（勾回该频段时会再默认补 10MHz）。
        """
        if self.band_vars[band].get():
            if not any(v.get() for v in self.band_bw_vars[band].values()):
                w = default_bw_for_band(band)
                if w:
                    self.band_bw_vars[band][w].set(True)
                    if RAT is not None:
                        # WCDMA/GSM 带宽由制式固定，勾频段即完成选择，不提示
                        pass
                    elif w != DEFAULT_BW:
                        self._set_status("%s 不支持 10MHz，默认勾选 %s" %
                                         (band_label(band), bw_label(w)))
                    else:
                        self._set_status("%s 默认勾选 %s" %
                                         (band_label(band), bw_label(w)))
        else:
            # 取消频段 → 清空该频段全部带宽勾选（保留残留会造成汇总/批量误判）
            for w in BW_CHOICES:
                self.band_bw_vars[band][w].set(False)
        self._refresh_band_bw_summary()

    def _bulk_band_bws(self, on):
        """批量：已选频段全选各自支持的带宽 / 仅清空所有频段的带宽。

        界面上的「清空全部选择」按钮不走这里，而是调用 _clear_all_selection，
        它在清空带宽的同时还会取消已勾选的频段。
        """
        for b in ALL_BANDS:
            if on and not self.band_vars[b].get():
                continue
            supported = band_supported_bws(b) if on else []
            for w in BW_CHOICES:
                self.band_bw_vars[b][w].set(w in supported)
        self._refresh_band_bw_summary()

    def _bulk_band_bws_min(self):
        """「最小带宽」：已勾选频段各自只勾最小支持带宽，清掉其它已勾带宽。

        只作用于已勾选的频段；未勾选频段保持原样（即使有手工残留也不动），
        与「清空」按钮的语义区分开。每个频段的最小带宽取自 min_bw_for_band()。
        """
        n = 0
        for b in ALL_BANDS:
            if not self.band_vars[b].get():
                continue
            w = min_bw_for_band(b)
            for cw in BW_CHOICES:
                self.band_bw_vars[b][cw].set(cw == w)
            if w:
                n += 1
        self._refresh_band_bw_summary()
        self._set_status("最小带宽：%d 个已勾选频段改为各自最小支持带宽" % n)

    def _clear_all_selection(self):
        """清空全部选择：取消所有已勾选的频段，并清空所有频段的带宽勾选。

        表头批量复选框状态由 _refresh_band_bw_summary 统一同步
        （没有可作用频段时自动置灰并复位）。直接 set 变量不会触发
        Checkbutton 的 command，因此不会误触发 _on_band_toggle 的默认勾选。
        """
        n_bands = sum(1 for b in ALL_BANDS if self.band_vars[b].get())
        for b in ALL_BANDS:
            self.band_vars[b].set(False)
            for w in BW_CHOICES:
                self.band_bw_vars[b][w].set(False)
        self._refresh_band_bw_summary()
        self._set_status("已清空全部选择：取消 %d 个频段及全部带宽勾选" % n_bands)

    def _current_channel_mode(self):
        """当前实际生效的信道模式（range > full > three）。"""
        if getattr(self, "range_scan_var", None) and self.range_scan_var.get():
            return "range"
        if getattr(self, "full_scan_var", None) and self.full_scan_var.get():
            return "full"
        return "three"

    def _selected_band_bws(self, only=None):
        """当前勾选的 {频段: [带宽]}；与 _read_cfg 的组合枚举口径一致。"""
        out = {}
        for b in ([only] if only else ALL_BANDS):
            if b not in getattr(self, "band_bw_vars", {}):
                continue
            out[b] = [w for w in BW_CHOICES
                      if w in band_supported_bws(b) and self.band_bw_vars[b][w].get()]
        return out

    def _effective_channel_tip(self, only=None):
        """鼠标悬停时现算：当前模式下真正会下发的信道集。

        与 build_combos 同一优先级（自定义范围 > 全信道 > 三信道），改勾选、
        改范围、切制式后无需重开窗口，下一次悬停即更新。
        """
        mode = self._current_channel_mode()
        title = {"three": "三信道", "full": "全信道",
                 "range": "自定义范围"}.get(mode, mode)
        ranges = getattr(self, "channel_ranges", None)
        bws = self._selected_band_bws(only)
        if only:
            return "\n".join(effective_channels_text(
                only, mode, ranges, bws))
        bands = [b for b in ALL_BANDS
                 if getattr(self, "band_vars", {}).get(b) and self.band_vars[b].get()]
        lines = ["当前实际生效信道集（%s）：" % title]
        for b in bands[:8]:
            lines.extend(effective_channels_text(b, mode, ranges, bws))
        if len(bands) > 8:
            lines.append("  …（其余 %d 个频段略）" % (len(bands) - 8))
        return "\n".join(lines)

    def _band_tip_dynamic(self, band):
        """频段悬停正文：频段资料 + 该频段当前实际生效的信道（不显示静态示例）。"""
        return band_tip_text(band, self._current_channel_mode(),
                             getattr(self, "channel_ranges", None),
                             self._selected_band_bws(band))

    def _set_channel_mode(self, mode):
        """公共测试信道三选一：three / full / range。

        信道集对所有已勾选指标（TX+RX）生效，与是否测灵敏度无关。
        取消当前项时回退到三信道——公共设置必须始终有一种信道集。
        """
        self.three_scan_var.set(mode == "three")
        self.full_scan_var.set(mode == "full")
        self.range_scan_var.set(mode == "range")
        self._refresh_band_bw_summary()
        # 刷新「设置信道范围」按钮可用状态（只有 range 模式可点）
        # 用 __dict__ 直接检查避免触发 Tk.__getattr__ 递归（selftest 的 _fake 无 __init__）
        if "_update_scenario_frame_visibility" in type(self).__dict__ \
                and "scen_lte_frame" in self.__dict__:
            try:
                self._update_scenario_frame_visibility()
            except Exception:
                pass

    def _on_three_scan_toggle(self):
        """三信道：勾上则清掉另两项；取消则回退到三信道（保持选中）。"""
        self._set_channel_mode("three")

    def _on_full_scan_toggle(self):
        """全信道：勾上则清掉另两项；取消则回退到三信道。"""
        if self.full_scan_var.get():
            self._set_channel_mode("full")
            self._set_status("全信道已开启：TX/RX 所有指标按全部合法信道逐点测，耗时显著增加")
        else:
            self._set_channel_mode("three")

    def _on_range_scan_toggle(self):
        """自定义：勾上则清掉另两项；取消则回退到三信道。"""
        if self.range_scan_var.get():
            self._set_channel_mode("range")
            n = sum(1 for b in ALL_BANDS if self.band_vars[b].get()
                    for w in BW_CHOICES
                    if w in band_supported_bws(b)
                    and self.band_bw_vars[b][w].get()
                    and w in (self.channel_ranges.get(b) or {}))
            self._set_status("自定义已开启：%d 个频段×带宽已设范围%s" %
                             (n, "" if n else "，请点【设置信道范围】填写首末信道"))
        else:
            self._set_channel_mode("three")

    def _open_channel_range_dialog(self):
        """弹窗为每个已勾选 (频段,带宽) 设置首末 DL EARFCN。

        只列已勾选且该带宽合法的频段×带宽；首末须落在该带宽的合法 EARFCN
        范围内（与全信道枚举同口径）。取消时恢复进入前的范围表。
        """
        pairs = [(b, w) for b in ALL_BANDS if self.band_vars[b].get()
                 for w in BW_CHOICES if w in band_supported_bws(b)
                 and self.band_bw_vars[b][w].get()]
        if not pairs:
            messagebox.showinfo("自定义信道范围", "请先勾选频段及其带宽。")
            return
        orig = json.loads(json.dumps(self.channel_ranges))
        win = tk.Toplevel(self)
        win.title("自定义信道范围")
        win.transient(self)
        win.resizable(False, False)
        ttk.Label(win, text="选择频段×带宽，填首/末 DL EARFCN 后点【添加】；"
                            "鼠标停在输入框上可查看该组合的合法范围；"
                            "未设置的组合保持默认三信道。").pack(
                                anchor="w", padx=10, pady=(10, 6))
        band_names = []
        band_by_name = {}
        for b, _w in pairs:
            nm = band_label(b)
            if nm not in band_by_name:
                band_names.append(nm)
                band_by_name[nm] = b
        row1 = ttk.Frame(win)
        row1.pack(fill="x", padx=10, pady=2)
        ttk.Label(row1, text="频段").pack(side="left")
        band_cb = ttk.Combobox(row1, values=band_names, state="readonly", width=10)
        band_cb.set(band_names[0])
        band_cb.pack(side="left", padx=(4, 12))
        ttk.Label(row1, text="带宽").pack(side="left")
        bw_cb = ttk.Combobox(row1, state="readonly", width=10)
        bw_cb.pack(side="left", padx=4)
        row2 = ttk.Frame(win)
        row2.pack(fill="x", padx=10, pady=2)
        ttk.Label(row2, text="首信道").pack(side="left")
        start_e = ttk.Entry(row2, width=9)
        start_e.pack(side="left", padx=(4, 10))
        ttk.Label(row2, text="末信道").pack(side="left")
        end_e = ttk.Entry(row2, width=9)
        end_e.pack(side="left", padx=4)

        def bw_names_for(band):
            return {bw_label(w): w for bb, w in pairs if bb == band}

        def refresh_bw(_evt=None):
            b = band_by_name.get(band_cb.get())
            names = list(bw_names_for(b).keys()) if b else []
            bw_cb.configure(values=names)
            if names:
                bw_cb.set(names[0])

        band_cb.bind("<<ComboboxSelected>>", refresh_bw)
        refresh_bw()

        def range_tip_text():
            """首/末输入框悬停提示：随当前频段×带宽动态给出合法 EARFCN 范围。"""
            b = band_by_name.get(band_cb.get())
            w = bw_names_for(b).get(bw_cb.get()) if b else None
            if not b or not w:
                return "请先选择频段和带宽。"
            legal = all_band_channels(b, w)
            if not legal:
                return "%s / %s：无合法 DL EARFCN。" % (band_label(b), bw_label(w))
            cmin, cmax = legal[0][1], legal[-1][1]
            return ("%s / %s 合法 DL EARFCN：%d ~ %d（共 %d 个）\n"
                    "首/末信道须落在此范围内，范围内合法信道全部测试。" %
                    (band_label(b), bw_label(w), cmin, cmax, len(legal)))

        # _attach_tip 支持可调用文本：每次弹出时求值，切换频段/带宽后自动跟着变
        _attach_tip(start_e, range_tip_text)
        _attach_tip(end_e, range_tip_text)

        entries = []

        def refresh_list():
            entries[:] = [(b, w, v[0], v[1])
                          for b in ALL_BANDS
                          for w, v in sorted((self.channel_ranges.get(b) or {}).items())
                          if (b, w) in pairs]
            lb.delete(0, tk.END)
            for b, w, lo, hi in entries:
                lb.insert(tk.END, "%s / %s : CH%d~CH%d（%d 点）" %
                          (band_label(b), bw_label(w), lo, hi,
                           len(range_channels(b, w, lo, hi))))

        def add_range():
            b = band_by_name.get(band_cb.get())
            w = bw_names_for(b).get(bw_cb.get()) if b else None
            if not b or not w:
                messagebox.showwarning("自定义信道范围", "请选择频段和带宽。", parent=win)
                return
            try:
                lo, hi = int(start_e.get().strip()), int(end_e.get().strip())
            except ValueError:
                messagebox.showwarning("自定义信道范围", "首末信道必须是整数。", parent=win)
                return
            if lo > hi:
                lo, hi = hi, lo
            legal = all_band_channels(b, w)
            if not legal:
                messagebox.showwarning("自定义信道范围",
                                       "%s/%s 无合法 DL EARFCN。" %
                                       (band_label(b), bw_label(w)), parent=win)
                return
            cmin, cmax = legal[0][1], legal[-1][1]
            if lo < cmin or hi > cmax:
                messagebox.showwarning(
                    "自定义信道范围",
                    "%s/%s 合法 DL EARFCN 为 %d~%d。" %
                    (band_label(b), bw_label(w), cmin, cmax), parent=win)
                return
            self.channel_ranges.setdefault(b, {})[w] = [lo, hi]
            refresh_list()

        def del_range():
            sel = lb.curselection()
            if not sel:
                return
            b, w = entries[sel[0]][:2]
            (self.channel_ranges.get(b) or {}).pop(w, None)
            refresh_list()

        ttk.Button(row2, text="添加", width=8, command=add_range).pack(side="left", padx=(12, 0))
        ttk.Label(win, text="已设置范围（选中后可删除）:").pack(
            anchor="w", padx=10, pady=(8, 2))
        lb = tk.Listbox(win, width=54, height=6)
        lb.pack(padx=10, fill="both")
        refresh_list()
        row3 = ttk.Frame(win)
        row3.pack(fill="x", padx=10, pady=6)
        ttk.Button(row3, text="删除选中", command=del_range).pack(side="left")
        ttk.Button(row3, text="取消", command=lambda: (self.channel_ranges.clear(),
                   self.channel_ranges.update(orig), win.destroy())).pack(side="right")
        ttk.Button(row3, text="确定", command=lambda: (
            self._refresh_band_bw_summary(), win.destroy())).pack(side="right", padx=(0, 6))
        # 弹窗中心对齐主窗口中心（上下左右都居中），不依赖窗口管理器默认位置。
        # geometry 的 +x+y 定位窗口外框，winfo_root* 给的是客户区；Windows 上
        # 标题栏/边框会带来十几到几十像素偏差，故按实测残差再校正一次。
        win.update_idletasks()
        tx = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        ty = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 2
        win.geometry("+%d+%d" % (max(0, tx), max(0, ty)))
        win.update_idletasks()
        dx = (self.winfo_rootx() + self.winfo_width() / 2.0) - \
             (win.winfo_rootx() + win.winfo_width() / 2.0)
        dy = (self.winfo_rooty() + self.winfo_height() / 2.0) - \
             (win.winfo_rooty() + win.winfo_height() / 2.0)
        if abs(dx) > 0.5 or abs(dy) > 0.5:
            win.geometry("+%d+%d" % (max(0, int(tx + dx)), max(0, int(ty + dy))))
        win.grab_set()

    def _refresh_band_bw_summary(self):
        bands = [b for b in ALL_BANDS if self.band_vars[b].get()]
        bb = {b: [w for w in BW_CHOICES
                  if w in band_supported_bws(b) and self.band_bw_vars[b][w].get()]
              for b in ALL_BANDS}
        for b, cb in (getattr(self, "band_row_cbs", None) or {}).items():
            if RAT is not None:
                # 简化面板（WCDMA/GSM）：勾选框只显示频段名，不加带宽计数后缀
                continue
            cb.configure(text="%s (%d/%d)" %
                         (band_label(b), len(bb[b]), len(band_supported_bws(b))))
        pairs = [(b, w) for b in bands for w in bb[b]]
        # 勾选「全信道扫描」时按全部合法 EARFCN 计数（与 build_combos 同口径），
        # 不能一律按低/中/高 3 点算，否则界面显示的点数远小于实际要测的组合数
        full = bool(self.full_scan_var.get()) if hasattr(self, "full_scan_var") else False
        ranges = (getattr(self, "channel_ranges", None)
                  if getattr(self, "range_scan_var", None)
                  and self.range_scan_var.get() else None)
        # GSM 场景读取：每个 PCL 一行结果 → 测试点数按频段 PCL 数放大
        _pcl_cfg = {
            "gsm_pcl_mode": str(getattr(self, "gsm_pcl_mode_var",
                                        None) and self.gsm_pcl_mode_var.get() or "max"),
            "gsm_pcl_list": str(getattr(self, "gsm_pcl_list_var",
                                        None) and self.gsm_pcl_list_var.get() or ""),
            "gsm_pcl_ranges": getattr(self, "gsm_pcl_ranges", None) or {},
        }
        points = sum(band_points_count(b, w, full, ranges, cfg=_pcl_cfg)
                     for b, w in pairs)
        # WCDMA/GSM 的带宽由制式唯一固定，逐频段列一遍"200kHz/3.84MHz"没有信息量，
        # 反而把这一行撑得超宽（会挤出窗口右边）；简化面板只写一句固定带宽。
        detail = ("带宽固定：%s" % bw_label(ui_bw_choices()[0])) if RAT is not None \
            else band_bws_summary(bands, bb, sep="；", limit=4)
        # 测量进行中：勾选仍可改，但本轮用的是启动时的组合快照。明确写出来，
        # 免得用户以为改了会立刻生效（下一轮【开始测试】才按新勾选跑）。
        _lock_hint = ("   ｜ 本轮测量已锁定，勾选改动下次【开始测试】生效"
                      if getattr(self, "busy", False) else "")
        _scen_txt = ("（自定义范围）" if ranges else ("（全信道）" if full else ""))
        if is_gsm_rat():
            _pm = str(_pcl_cfg.get("gsm_pcl_mode") or "max")
            if _pm == "range":
                _gs = sum(len(v or []) for v in (self.gsm_pcl_ranges or {}).values())
                _scen_txt += "｜PCL：自定义(%d组)" % _gs
            else:
                _scen_txt += ("｜PCL：最大" if _pm == "max" else
                              "｜PCL：最小" if _pm == "min" else "｜PCL：任意")
        self.band_bw_summary_var.set(
            "已选 %d 频段 / %d 组合 / %d 测试点%s   ｜   %s%s" %
            (len(bands), len(pairs), points,
             _scen_txt, detail, _lock_hint))
        # 表头总控状态同步：全勾=True / 部分或全空=False；无可作用频段则置灰
        for w in BW_CHOICES:
            tgt = self._head_bw_targets(w)
            self.head_bw_vars[w].set(
                bool(tgt) and all(self.band_bw_vars[b][w].get() for b in tgt))
            cb = (getattr(self, "head_bw_cbs", None) or {}).get(w)
            if cb is not None:
                cb.configure(state=("normal" if tgt else "disabled"))
        # GSM 任意PCL：有效范围/生效值提示随勾选频段同步刷新
        if is_gsm_rat():
            self._refresh_gsm_pcl_hint()

    def _rx_path_ui_values(self):
        """由当前配置的端口表生成三种模式的下拉显示串。"""
        cfg = self.cfg_loaded or {}
        return [rx_path_display(m, cfg) for m in RX_PATH_MODES]

    def _refresh_rx_path_ui(self):
        """配置里改了 RF 口后刷新下拉选项与显示（保持当前选中模式）。"""
        cur_mode = rx_path_from_ui(self.rx_path_var.get())
        values = self._rx_path_ui_values()
        # RF 口组合下拉：选到六套预设之一就显示组合名，否则显示「自定义」
        if hasattr(self, "rf_combo_cb"):
            combo = combo_of_cfg(self.cfg_loaded) or RF_PORT_COMBO_CUSTOM
            if str(self.rf_combo_var.get()) != combo:
                self.rf_combo_var.set(combo)
        if not hasattr(self, "rx_path_cb"):
            return False
        self.rx_path_cb.configure(values=values)
        # 模式串已不含端口，宽度按三种模式名实测即可（端口在【RF口】下拉里看）
        self.rx_path_cb.configure(width=_fit_combo_width(self.rx_path_cb, values,
                                                        min_width=14))
        new_display = values[RX_PATH_MODES.index(cur_mode)]
        if self.rx_path_var.get() != new_display:
            self.rx_path_var.set(new_display)
        return True

    def _save_rf_combo_only(self, name):
        """只把 RF 口组合写回 config.json（组合名 + 展开后的端口表），其余键不动。"""
        try:
            data = {}
            if os.path.isfile(CONFIG_PATH):
                with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                    data = json.load(f)
            ports = normalize_rx_path_ports(rf_ports_from_combo(name))
            data["rf_port_combo"] = name
            data["rx_path_ports"] = {
                m: {"scenario": p["scenario"], "rx": list(p["rx"]),
                    "tx": [list(t) for t in p["tx"]]}
                for m, p in ports.items()}
            save_config(data)
            try:
                self._cfg_mtime = os.path.getmtime(CONFIG_PATH)
            except OSError:
                pass
        except Exception:
            pass

    def _on_rf_combo_change(self, _event=None):
        """RF 口组合下拉：换一组口 → 三种模式端口表自动展开并落盘。"""
        name = str(self.rf_combo_var.get()).strip()
        ports = rf_ports_from_combo(name)
        if not ports:
            # 「自定义」：端口由 config 的 rx_path_ports 决定，这里不改动
            self._set_status("RF 口为自定义接法，请在参数配置里改 rx_path_ports")
            self.log("[RF口] 当前为自定义接法，端口未改动"
                     "（改 config.json 的 rf_port_combo 或 rx_path_ports）")
            return
        self.cfg_loaded = dict(self.cfg_loaded or {})
        self.cfg_loaded["rf_port_combo"] = name
        self.cfg_loaded["rx_path_ports"] = normalize_rx_path_ports(ports)
        self._refresh_rx_path_ui()
        self._save_rf_combo_only(name)
        self.log("[RF口] 组合切换为 %s：%s" % (name, RF_PORT_COMBOS[name]["desc"]))
        for row in rf_path_rows(self.cfg_loaded):
            self.log("[RF口] %s %s | 下行 %s | 上行 %s"
                     % (row["mode"], row["scenario"], row["down"], row["up"]))
        self._set_status("RF 口 → %s（%s），三种模式路由已自动展开"
                         % (name, RF_PORT_COMBOS[name]["desc"]))

    def _maybe_reload_config(self):
        """轮询检查 config.json 是否在外部被修改，测量中不刷新。

        由 _poll_queue 每 80ms 调用；mtime 变化才读盘，避免无谓 IO。
        界面上的连接参数（接口/板号/地址/端口）与 RF 口都由 config.json 驱动，
        直接编辑文件即可生效；正在输入的控件（有焦点）不覆盖，避免打断输入。
        """
        if self.busy:
            return
        # 降频到每 10 次轮询（约 800ms）才 stat 一次：原来 80ms 一次 = 12.5 次/秒
        # 持续 stat，纯属无谓系统调用；外部改 config.json 的生效延迟从 80ms
        # 变成 ≤0.8s，交互上完全看不出来。
        self._cfg_tick = (getattr(self, "_cfg_tick", 0) + 1) % 10
        if self._cfg_tick:
            return
        try:
            mtime = os.path.getmtime(CONFIG_PATH) if os.path.isfile(CONFIG_PATH) else 0
        except OSError:
            return
        if getattr(self, "_cfg_mtime", None) is None:
            self._cfg_mtime = mtime
            return
        if mtime == self._cfg_mtime:
            return
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            # rf_port_combo 优先（两行展开），留空才用 rx_path_ports 手写端口
            new_ports = normalize_rx_path_ports(
                rf_ports_from_combo(data.get("rf_port_combo"))
                or data.get("rx_path_ports"))
        except Exception:
            # 文件可能正在被编辑器写入：不更新 mtime，下轮继续重试
            self.log("[配置] config.json 暂不可读，稍后重试")
            return
        self._cfg_mtime = mtime
        self._apply_link_cfg(data)
        old_ports = normalize_rx_path_ports(
            (self.cfg_loaded or {}).get("rx_path_ports"))
        if new_ports == old_ports:
            return
        self.cfg_loaded["rx_path_ports"] = new_ports
        self.cfg_loaded["rf_port_combo"] = combo_of_ports(new_ports) or ""
        self.cfg_loaded["rx_path"] = norm_rx_path(
            rx_path_from_ui(data.get("rx_path", self.cfg_loaded.get("rx_path", "prx"))))
        _rf, _rx = rx_path_ports(self.cfg_loaded["rx_path"], self.cfg_loaded)
        self.cfg_loaded["rf"], self.cfg_loaded["rx"] = _rf, _rx
        self._refresh_rx_path_ui()
        self._set_status("已同步 RF 口配置：" + rx_path_desc(
            self.cfg_loaded["rx_path"], self.cfg_loaded))
        self.log("[配置] 检测到参数配置变更，RF 口/下拉已自动刷新")

    def _apply_link_cfg(self, data):
        """把 config.json 的接口/板号/地址/端口同步到界面（外部改文件即时生效）。"""
        notes = []
        for which, pre, label in (("cmw", "cmw", "终测仪"), ("psu", "psu", "电源")):
            mode_var = self.cmw_iface_var if which == "cmw" else self.psu_iface_var
            board_var = self.cmw_board_var if which == "cmw" else self.psu_board_var
            addr_var = self.ip_var if which == "cmw" else self.psu_host_var
            port_var = self.port_var if which == "cmw" else self.psu_port_var
            entry = (self.cmw_addr_entry if which == "cmw" else self.psu_addr_entry)
            raw = data.get(pre + "_ip")
            gp_raw = data.get(pre + "_gpib_addr")
            if raw is None and gp_raw is None:
                continue
            if raw is None:
                raw = ""
            mode = str(data.get(pre + "_link") or "").strip().upper()
            if mode not in LINK_MODES:
                mode = link_mode_from_address(raw)
            board = gpib_board_of(data.get(pre + "_gpib_board",
                                           board_var.get().replace("GPIB", "")))
            if mode == "GPIB":
                # GPIB 地址优先取 *_gpib_addr（新字段）；为空才回退旧版写在 *_ip 的值
                src = gp_raw if str(gp_raw or "").strip() else raw
                addr, board = split_gpib_cfg(src, board)
                board_label = gpib_board_label(board)
            else:
                addr, board_label = clean_address(raw), None
            if str(mode_var.get()).strip().upper() != mode:
                mode_var.set(mode)
                notes.append("%s 接口→%s" % (label, mode))
            if board_label and str(board_var.get()).strip().upper() != board_label.upper():
                board_var.set(board_label)
                notes.append("%s 板号→%s" % (label, board_label))
            # 正在输入的框不覆盖，避免打断用户
            try:
                focused = entry.focus_get() is entry
            except Exception:
                focused = False
            if not focused and str(addr_var.get()).strip() != addr:
                addr_var.set(addr)
                notes.append("%s 地址→%s" % (label, addr or "(空)"))
            port = str(data.get(pre + "_port") or "").strip()
            if port and port_var.get().strip() != port:
                port_var.set(port)
                notes.append("%s 端口→%s" % (label, port))
            self._apply_link_mode(which)
            # 两个地址槽同步：LAN 槽取 *_ip，GPIB 槽取 *_gpib_addr（旧版写在 *_ip 的资源串也认）
            lan, gpib = self._addr_slots(which)
            f_gp = str(data.get(pre + "_gpib_addr") or "").strip()
            if f_gp:
                gpib = gpib_primary_only(f_gp)
            f_lan = str(data.get(pre + "_ip") or "").strip()
            if f_lan and link_mode_from_address(f_lan) != "GPIB":
                f_lan = clean_address(f_lan)
                if not focused:
                    lan = f_lan
            mem = self._addr_mem(which)
            mem["LAN"], mem["GPIB"] = lan, gpib
            self.cfg_loaded[pre + "_ip"] = lan
            self.cfg_loaded[pre + "_gpib_addr"] = gpib
            self.cfg_loaded[pre + "_link"] = mode
            self.cfg_loaded[pre + "_gpib_board"] = gpib_board_of(board_var.get())
            self.cfg_loaded[pre + "_port"] = port_var.get().strip()
        if notes:
            self._set_status("已同步 config.json：" + "、".join(notes[:3]))
            self.log("[配置] 检测到 config.json 变更：" + "；".join(notes))

    def _on_rx_path_change(self, *_event):
        """兼容旧调用：端口映射由配置驱动，切换下拉无需额外动作。"""
        return

    # ---------------- 接口下拉（LAN / GPIB） ----------------
    def _board_label(self, which):
        var = self.cmw_board_var if which == "cmw" else self.psu_board_var
        return str(var.get()).strip() or "GPIB0"

    def _port_value(self, which):
        return (self.port_var.get().strip() if which == "cmw"
                else self.psu_port_var.get().strip()) or "5025"

    def _addr_hint(self, which):
        """地址框内的灰色示例文字（随接口切换，空值时才显示）。"""
        gpib = str(self.cmw_iface_var.get() if which == "cmw"
                   else self.psu_iface_var.get()).strip().upper() == "GPIB"
        return "如 20（主地址）" if gpib else "如 192.168.1.100"

    def _addr_mem(self, which):
        """取（或初始化）某设备的地址记忆槽：LAN / GPIB 两个槽互不覆盖。"""
        store = getattr(self, "_addr_mem_store", None)
        if not isinstance(store, dict):
            store = self._addr_mem_store = {}
        if which not in store:
            c = self.cfg_loaded or {}
            gp = gpib_addr_mem(c, which,
                               CONFIG_DEFAULTS.get(which + "_gpib_addr", ""))
            lan = str(c.get(which + "_ip") or "").strip()
            if lan and link_mode_from_address(lan) == "GPIB":
                lan = ""       # *_ip 里存的是 GPIB 串/数字：不算 LAN 地址
            store[which] = {"LAN": lan, "GPIB": gp}
        return store[which]

    def _addr_slots(self, which):
        """按当前接口把地址框归到两个槽，返回 (LAN 地址, GPIB 主地址) 供落盘。"""
        var = self.ip_var if which == "cmw" else self.psu_host_var
        mode = str(self.cmw_iface_var.get() if which == "cmw"
                   else self.psu_iface_var.get()).strip().upper()
        mem = dict(self._addr_mem(which))
        cur = clean_address(var.get())
        if cur:
            if mode == "GPIB":
                mem["GPIB"] = gpib_primary_only(cur)
            else:
                mem["LAN"] = cur
        return (str(mem.get("LAN") or "").strip(),
                str(mem.get("GPIB") or "").strip())

    def _on_link_mode_change(self, which):
        """接口下拉切换：记住原接口的地址，再回填新接口上次用过的地址。

        LAN ↔ GPIB 各记一份（config 的 *_ip / *_gpib_addr），切来切去不用重敲 20。
        """
        mode_var = self.cmw_iface_var if which == "cmw" else self.psu_iface_var
        addr_var = self.ip_var if which == "cmw" else self.psu_host_var
        label = "终测仪" if which == "cmw" else "电源"
        gpib = str(mode_var.get()).strip().upper() == "GPIB"
        target, src = ("GPIB", "LAN") if gpib else ("LAN", "GPIB")
        mem = self._addr_mem(which)
        cur = clean_address(addr_var.get())
        if cur:
            # 先按原接口口径存档：GPIB 槽只留主地址数字，IP 不混进来
            mem[src] = gpib_primary_only(cur) if src == "GPIB" else cur
        restore = str(mem.get(target) or "").strip()
        if clean_address(addr_var.get()) != restore:
            addr_var.set(restore)
        if restore:
            self.log("[接口] %s → %s：已回填上次用的地址 %s"
                     "（默认值见 config.json 的 %s_gpib_addr / %s_ip）"
                     % (label, target, restore, which, which))
        self._apply_link_mode(which, log=True)

    def _apply_link_mode(self, which, log=False):
        """接口切换后统一刷新：板号可用性、地址框校验与提示、地址标签文案。"""
        if which == "cmw":
            mode_var, board_cb = self.cmw_iface_var, self.cmw_board_cb
            entry, lbl_var, hint = (self.cmw_addr_entry, self.cmw_addr_lbl_var,
                                    self._cmw_hint)
            label, on = "终测仪", True
        else:
            mode_var, board_cb = self.psu_iface_var, self.psu_board_cb
            entry, lbl_var, hint = (self.psu_addr_entry, self.psu_addr_lbl_var,
                                    self._psu_hint)
            label = "电源"
            # 电源设置项与「程控」无关：没勾选程控也要能设置接口/板号/地址。
            # on 恒 True，控件可用性只由接口能力（LAN/GPIB）决定。
            on = True
        gpib = str(mode_var.get()).strip().upper() == "GPIB"
        try:
            board_cb.configure(state="readonly" if gpib else "disabled")
        except Exception:
            pass
        try:
            if not on:
                entry.configure(state="disabled", validate="none")
            elif gpib:
                # GPIB 只允许输入数字（主地址 0~30）：从源头消灭 GPIB0::20::INSTR 拼错
                entry.configure(state="normal", validate="key",
                                validatecommand=self._gpib_vcmd)
            else:
                entry.configure(state="normal", validate="none")
        except Exception:
            pass
        lbl_var.set("GPIB 地址:" if gpib else "IP 地址:")
        try:
            hint()
        except Exception:
            pass
        if log:
            if gpib:
                self.log("[接口] %s → GPIB：地址只填主地址数字（0~%d，CMW500 出厂 20），"
                         "板号选 %s；GPIB 不占用 IP/端口"
                         % (label, GPIB_PRIMARY_MAX, self._board_label(which)))
            else:
                self.log("[接口] %s → LAN：地址填 IP（如 192.168.1.100），"
                         "端口固定 %s（可在 config.json 的 *_port 修改）"
                         % (label, self._port_value(which)))

    def _sync_board(self, which, board):
        """把实际使用的板号写回下拉（地址里显式写了板号时用）。"""
        var = self.cmw_board_var if which == "cmw" else self.psu_board_var
        label = gpib_board_label(board)
        if str(var.get()).strip().upper() != label.upper():
            var.set(label)
            self._apply_link_mode(which)

    def _sync_iface(self, which, mode):
        """把自动判定出的接口写回下拉框，并同步板号/地址框状态。

        自动切换（如 LAN 模式下误填 20 → 自动转 GPIB）时：
        ① 先把框里的地址存进原接口的槽；
        ② 若框里的地址形态和新接口不匹配（IP 放在 GPIB 里 / 数字放在 LAN 里），
           回填新接口上次用过的地址，保证框里显示的永远是当前接口能用的值。
        """
        var = self.cmw_iface_var if which == "cmw" else self.psu_iface_var
        addr_var = self.ip_var if which == "cmw" else self.psu_host_var
        old = str(var.get()).strip().upper()
        if old != mode:
            cur = clean_address(addr_var.get())
            if cur:
                mem = self._addr_mem(which)
                slot = old if old in ("LAN", "GPIB") else "LAN"
                mem[slot] = gpib_primary_only(cur) if slot == "GPIB" else cur
                # 当前地址是否还能用于新接口：GPIB 认纯数字，LAN 认 IP/主机名
                keep = (bool(re.fullmatch(r"\d{1,2}", cur))
                        if mode == "GPIB" else look_like_host(cur))
                if not keep:
                    restore = str(self._addr_mem(which).get(mode) or "").strip()
                    if clean_address(addr_var.get()) != restore:
                        addr_var.set(restore)
            var.set(mode)
        self._apply_link_mode(which)

    def _resolve_link(self, device, mode, addr, board=0):
        """按【接口】下拉校验地址：GPIB 只认主地址数字，其余尽量按内容纠正。

        返回 (实际接口, 归一后的地址, 板号)。
        """
        a = clean_address(addr)
        mode = str(mode or "").strip().upper()
        board = gpib_board_of(board)
        if not a:
            raise LinkError("请填写%s地址：LAN 填 IP（如 192.168.1.100），"
                            "GPIB 只填主地址数字（如 20）" % device)
        if mode == "GPIB":
            parsed = parse_gpib_addr(a)
            if parsed:
                addr_board, primary = parsed
                if not gpib_primary_ok(primary):
                    raise LinkError("%s 的 GPIB 主地址 %s 超出范围（0~%d）。"
                                    % (device, primary, GPIB_PRIMARY_MAX))
                if addr_board is not None and addr_board != board:
                    self.log("[接口] %s 地址里写了板号 GPIB%d，已改用该板号" %
                             (device, addr_board))
                    board = addr_board
                return "GPIB", build_gpib_resource(board, primary), board
            if _IPV4_RE.match(a):
                # 明显是 IPv4（粘贴了 LAN 地址）：按内容为准，自动切回 LAN
                self.log("[接口] %s 地址 %s 是 IP，与所选的 GPIB 不符，"
                         "已自动切到 LAN" % (device, a))
                return "LAN", a, board
            raise LinkError("%s 地址 \"%s\" 不是 GPIB 主地址。\n"
                            "• GPIB：只填一个数字（0~%d，如 CMW500 出厂 20）\n"
                            "• 走网线：把【接口】切到 LAN 后填 IP（如 192.168.1.100）\n"
                            "• 板号在【板号】下拉里选，不用写进地址"
                            % (device, a, GPIB_PRIMARY_MAX))
        if is_visa_address(a) or re.fullmatch(r"\d{1,3}", a):
            parsed = parse_gpib_addr(a)
            primary = parsed[1] if parsed else a
            if parsed and parsed[0] is not None:
                board = parsed[0]
            self.log("[接口] %s 地址 %s 只有数字/GPIB 串（不可能是 IP），"
                     "按 GPIB 处理：%s" % (device, a,
                                          build_gpib_resource(board, primary)))
            return "GPIB", build_gpib_resource(board, primary), board
        return "LAN", a, board

    def _on_instrument_change(self, _event=None):
        """仪表型号切换：接口下拉候选按新型号能力表更新，非法当前值取首项。

        后续新增仪器只需在 INSTRUMENT_MODELS / INSTRUMENT_LINK_MODES 登记，
        本方法自动生效，无需改动。
        """
        model = str(self.instrument_var.get()).strip()
        modes = list(link_modes_for("cmw", model))
        icb = getattr(self, "cmw_iface_cb", None)
        if icb is not None:
            icb["values"] = modes
        if str(self.cmw_iface_var.get()).strip().upper() not in modes:
            self.cmw_iface_var.set(modes[0])
        self._apply_link_mode("cmw")
        if _event is not None:
            self.log("[仪表] 已切换为 %s，接口下拉已限定为 %s"
                     % (model, "/".join(modes)))

    def _on_rat_change(self, name, _event=None):
        """制式切换：切全局 profile + 原地重建界面（频段/带宽/指标/结果表）。

        不再提示重启：切换后下方频段与带宽按新制式重建，勾选状态按制式缓存
        来回恢复，指标文案与结果表信道列同步切换；配置里的 rat 立即落盘。
        """
        name = str(name or self.rat_var.get()).strip().upper()
        choices = (list(rat_drivers.RAT_CHOICES) if rat_drivers else ["LTE"])
        if name not in choices:
            return
        if getattr(self, "busy", False):
            messagebox.showwarning("测量中", "测量进行中不能切换制式，请先暂停或停止。")
            return
        cur = str(self.rat_var.get()).strip().upper() or "LTE"
        if cur == name and getattr(self, "_rat_ui_ready", False):
            return

        # 离开当前制式前缓存勾选与指标选择，切回来时原样恢复；
        # 首次进入用内置默认频段
        self._rat_band_cache[cur] = self._current_band_selection()
        self._snapshot_rat_metrics()
        self.rat_var.set(name)
        set_rat(name)
        _channels_cache_clear()
        saved = self._rat_band_cache.get(name)
        if saved is None:
            saved = self._default_band_selection_for(name)
        self._apply_band_selection(saved)

        prof = RAT
        # 整块重建频段×带宽矩阵（ALL_BANDS / 带宽列都变了，只改变量不够）
        self._build_band_bw_matrix()
        # 指标键集合与测试场景随制式切换（GSM=功率/频差/相差/开关谱/调制谱+PCL 场景）
        self._apply_rat_metrics()
        self._update_scenario_frame_visibility()
        # 结果表切制式后清空，表头信道列改为 UARFCN / ARFCN（GSM 的 PCL 做指标后缀）
        # cfg 必须带全 power_scenarios / power_custom_ranges，否则
        # configured_power_modes 会按默认 "high" 生成，丢 Pmin/custom 列。
        self._build_result_grid({
            "metrics": {k: bool(v.get()) for k, v in self.metric_vars.items()},
            "sens_power_mode": self.sens_power_mode_var.get(),
            "psu_enable": bool(self.psu_enable_var.get()),
            "power_scenarios": [k for k, v in self.power_scenario_vars.items()
                                if bool(v.get())],
            "power_custom_ranges": self.cfg_loaded.get("power_custom_ranges") or {},
        })
        self._refresh_rat_ui_state()
        self._fit_window_height()      # 简化面板更矮，窗口高度随之收紧
        self.cfg_loaded["rat"] = name
        self.log("[制式] 已切换为 %s：%s" %
                 (name, "原 LTE 命令树" if prof is None else
                  "%s 命令树，%d 个频段" % (prof.label, len(prof.load_bands()[0]))))
        self._set_status("已切换到 %s（频段/带宽/指标已同步，无需重启）" % name)
        self.save_settings()   # rat 与当前制式的频段选择立即写入 config.json

    def _on_psu_model_change(self, _event=None):
        """电源型号切换：接口/通道下拉只保留该型号支持的选项，非法当前值取首项。

        只支持 GPIB 的型号（E3631A / 66300 系列）下拉里没有 LAN，地址回填 5；
        任何新型号只要在 PSU_LINK_MODES / psu_channels 登记，这里自动生效。
        """
        model = str(self.psu_model_var.get()).strip()
        chans = list(psu_channels(model))
        cb = getattr(self, "psu_channel_cb", None)
        if cb is not None:
            cb["values"] = chans
        if str(self.psu_channel_var.get()).strip().upper() not in chans:
            self.psu_channel_var.set(chans[0])
        modes = list(link_modes_for("psu", model))
        icb = getattr(self, "psu_iface_cb", None)
        if icb is not None:
            icb["values"] = modes
        if str(self.psu_iface_var.get()).strip().upper() not in modes:
            self.psu_iface_var.set(modes[0])
        if modes == ["GPIB"] and not str(self.psu_host_var.get()).strip():
            self.psu_host_var.set(CONFIG_DEFAULTS["psu_gpib_addr"])
        self._apply_link_mode("psu")
        if _event is not None and modes == ["GPIB"]:
            self.log("[电源] %s 仅支持 GPIB：接口下拉已限定为 GPIB，地址 %s"
                     % (model, self.psu_host_var.get()))

    def _on_psu_enable_change(self):
        """程控复选框：只控制「是否连接/控制电源」，不限制参数设置。

        程控 = 测量时是否真的给电源上电并回读电流；接口/板号/地址/通道/电压
        都是纯设置项，没勾选程控时也应能随时查看和修改。因此这里**不置灰**
        任何电源控件，只刷新右侧连接状态标签；控件可用状态由接口能力
        （_apply_link_mode）和型号能力（_on_psu_model_change）决定。
        """
        on = bool(self.psu_enable_var.get())
        # 只标「未程控」；勾选后由 _connect_psu 按实际连接结果显示
        # （已连接 / 连接失败 / 未连接），这里不猜状态，避免与测量流程互相覆盖。
        if not on and getattr(self, "psu_label", None) is not None:
            self.psu_label.config(text="○ 未程控", foreground="#888888")
        # 接口状态提示仍按当前接口刷新（GPIB 下板号有效、LAN 下地址有效），
        # 与程控勾选无关，保证任何状态下提示文字都正确
        self._apply_link_mode("psu")

    def _selected_power_scenarios(self):
        """当前勾选的测试场景列表（允许全空，下游自行兜底）。"""
        vs = getattr(self, "power_scenario_vars", None)
        if not vs:
            return normalize_power_scenarios(self.sens_power_mode_var.get())
        picked = [k for k in POWER_SCENARIO_KEYS if vs[k].get()]
        return picked

    def _sync_power_shadow(self):
        """把复选状态同步到旧单值变量（老函数/日志仍读它们）。"""
        picked = self._selected_power_scenarios()
        self.sens_power_mode_var.set(scenario_shadow_mode(picked))
        # GSM 影子：复选时以自定义优先，否则按 Pmax/Pmin 取首个
        gmode = ("range" if "custom" in picked else
                 "min" if picked == ["low"] else "max")
        self.gsm_pcl_mode_var.set(gmode)

    def _on_sens_mode_change(self):
        """测试场景复选变化：刷新范围按钮、影子变量与结果表首行。"""
        self._sync_power_shadow()
        picked = self._selected_power_scenarios()
        _update_scenario_frame_visibility = getattr(
            self, "_update_scenario_frame_visibility", None)
        if _update_scenario_frame_visibility:
            _update_scenario_frame_visibility()
        _labels = GSM_POWER_SCENARIO_LABELS if is_gsm_rat() else POWER_SCENARIO_LABELS
        self._set_status("测试场景：%s（可复选）" %
                         " + ".join(_labels[k] for k in picked))
        self._on_metrics_change()

    def _on_metrics_change(self):
        """勾选 TX/RX 指标后立刻刷新结果表首行，无需点击开始测试。

        测量进行中（busy）不重建，避免把已插入的数据行清掉。
        """
        if getattr(self, "busy", False):
            return
        if not hasattr(self, "metric_vars") or not hasattr(self, "_res_canvas"):
            return
        try:
            cfg = {
                "metrics": {k: bool(v.get()) for k, v in self.metric_vars.items()},
                "power_scenarios": self._selected_power_scenarios(),
                "power_scenario": self.sens_power_mode_var.get().strip(),
                "sens_power_mode": self.sens_power_mode_var.get().strip(),
                "power_custom_ranges": self.power_custom_ranges,
                "psu_enable": bool(self.psu_enable_var.get()),  # 程控复选框
            }
            self._rebuild_result_columns(cfg)
        except Exception:
            pass

    # ---------------- 日志/状态 ----------------
    def log(self, text):
        if self.run_log:
            self.run_log.write(text)
        if threading.current_thread() is threading.main_thread():
            self._log_direct(text)
        else:
            self.msg_queue.put(("log", text))

    # ---------------- AT 控制（USB 串口，手动 debug） ----------------
    AT_BAUD = 115200          # ASR 平台 USB CDC 虚拟串口，波特率不敏感
    AT_PROBE_HINTS = ("modem", "asr", "at ", "at-", "serial")  # 描述关键词 → 优先探测

    def _detect_at_ports(self, manual=False):
        """枚举 COM 口 + 主动探测哪个口真能应答 AT，回填下拉框。

        manual=True 由【检测】按钮触发（逐个口写日志）；启动时静默跑一次。
        2026-12-03 起不再只看描述：配置里残留的 COM1（主板串口）能枚举到却永远
        没有 AT 回显，只按枚举结果保留它 → 初始化时 CFUN/AT*BAND 全零回显、
        2 次即熔断，GSM 根本建不起链路。现在开串口发 AT 实测，只认有回显的口。
        """
        if serial is None:
            self.log("[AT] 缺少 pyserial 模块，AT 控制不可用（pip install pyserial）")
            return
        # Tk 变量只能在主线程读，先取出配置口（探测时排最前先试）
        prefer = self.at_port_var.get().strip()
        self._at_probing = True

        def worker():
            names, suggest, hits = [], "", []
            try:
                ports = [(p.device, (p.description or "").strip())
                         for p in serial.tools.list_ports.comports()]
                names = [dev for dev, _ in ports]
                if not ports:
                    if manual:
                        self.log("[AT] 未发现任何 COM 口（请检查 DUT USB 是否插好）")
                    at_probe_store("", False)
                else:
                    if manual:
                        for dev, desc in ports:
                            self.log("[AT] 发现 %s  %s" % (dev, desc or "（无描述）"))
                    # 主动探测：配置口排最前，能应答就直接用它
                    suggest, hits = probe_at_port(ports, prefer=prefer,
                                                  log=self.log if manual else None)
                    at_probe_store(suggest, bool(suggest))
                    if not suggest:
                        self.log("[AT] %d 个口全部无 AT 回显（模组未插/未上电/线松，"
                                 "或都不在列表里）" % len(ports))
                    elif manual:
                        self.log("[AT] 默认选 %s（modem device 优先，已实测有回显）"
                                 % suggest)
            except Exception as e:
                self.log("[AT] 端口枚举异常: %s" % type(e).__name__)
            finally:
                self._at_probing = False
                # 带上 manual / hits：手动【检测】与启动探测都要能按结果换口
                self.msg_queue.put(("at_ports", (names, suggest, manual, hits)))

        threading.Thread(target=worker, daemon=True).start()

    def _resolve_at_port_for_run(self, cfg, wait_s=8.0, probe_if_missing=True,
                                 force_probe=False):
        """本轮开跑前确定真正能用的 AT 口（初始化与测量线程都先过这一关）。

        1) 等启动那次主动探测跑完（最多 wait_s；正常 1~3s 就好）；
        2) 探测说配置口没回显 → 改用探测到的口，同步界面+落盘，清 AT 熔断；
        3) 从来没探测过（刚打开就点初始化）→ 这里同步补探一次；
        4) force_probe=True：忽略旧缓存强制重探。UE 开机过程中 COM 口会变化
           （先下载口后 modem 口），启动时探到的结果可能过期（2026-12-04
           17:15 那轮 COM13 就是因为探测发生在上电前、之后不再重探而漏掉）。
        返回最终使用的口（可能为 None）。会原地改 cfg["at_port"]。
        """
        _t0 = time.time()
        while getattr(self, "_at_probing", False) and time.time() - _t0 < wait_s:
            time.sleep(0.2)
        probed, ok, ts = at_probe_result()
        if (force_probe or not ts) and probe_if_missing and serial is not None:
            try:
                cur = _at_port_for(cfg) or ""
                ports = [(p.device, (p.description or "").strip())
                         for p in serial.tools.list_ports.comports()]
                if ports:
                    probed, _hits = probe_at_port(ports, prefer=cur, log=self.log)
                    ok = bool(probed)
                    at_probe_store(probed, ok)
                    self.log("[AT] %sAT 口探测：%s（枚举 %d 口）"
                             % ("上电后重新做一次" if force_probe else "开跑前补做一次",
                                ("%s 有回显" % probed) if ok else "全部无回显",
                                len(ports)))
                elif force_probe:
                    self.log("[AT] 上电后仍未枚举到任何 COM 口（检查 DUT USB/驱动）")
            except Exception as _exc:
                self.log("[AT] %s探测失败：%s"
                         % ("上电后" if force_probe else "开跑前", _exc))
        cur = _at_port_for(cfg) or ""
        # 用户开跑前可能手动换过口：先单独验它自己有没有回显，有就尊重用户选择，
        # 不要拿旧探测结果硬顶（否则「我刚选了 COM25，一点初始化又跳回 COM18」）。
        if ok and probed and cur and cur.upper() != probed.upper() and serial:
            try:
                if _probe_one_at_port(cur, timeout=AT_PROBE_TIMEOUT):
                    self.log("[AT] 配置的 AT 口 %s 实测有回显 → 按配置使用" % cur)
                    probed, ok = cur, True
                    at_probe_store(cur, True)
            except Exception:
                pass
        final = resolve_at_port_checked(cfg, probed, ok, self.log)
        if ok and final and final.upper() != cur.upper():
            self.log("[AT] 配置的 AT 口 %s 无 AT 回显 → 本轮改用探测口 %s"
                     "（已同步界面并保存）" % (cur or "（空）", final))
            cfg["at_port"] = final
            at_breaker_reset(self.log, "换到探测口 %s" % final)
            self.msg_queue.put(("at_port_force", final))
        elif not final:
            self.log("[AT] 没有可用 AT 口：GSM 的 CFUN/ATD 建链将不可用"
                     "（请插好模组 USB、在【AT 口】选口后点【检测】）")
        return final or None

    def _send_at_cmd(self):
        """发送输入框里的 AT 指令（后台线程执行，日志实时回显）。

        支持多条指令依次执行：用 ; 分隔（如 AT+CFUN=0; AT+CFUN=1），
        同一串口会话内按顺序逐条下发，单条失败不中断后续指令。
        """
        if getattr(self, "_at_busy", False):
            return
        raw = self.at_cmd_var.get().strip()
        if not raw:
            return
        cmds = [c.strip() for c in raw.replace("；", ";").split(";") if c.strip()]
        if not cmds:
            return
        if serial is None:
            self.log("[AT] 缺少 pyserial 模块，AT 控制不可用（pip install pyserial）")
            return
        port = self.at_port_var.get().strip()
        if not port or port.lower() == "auto":
            # 空值（或旧配置残留 auto）时回退到探测缓存；正常应手动选口
            port = getattr(self, "_at_port_detected", "")
            if not port:
                self.log("[AT] 未选择 AT 口：请在 AT口 下拉中选 COMx，或点【检测】刷新列表")
                return
        self._at_busy = True
        self.btn_at_send.config(state="disabled")
        if len(cmds) > 1:
            self.log("[AT] 批量执行 %d 条指令（依次下发）" % len(cmds))
        threading.Thread(target=self._at_worker, args=(port, cmds), daemon=True).start()

    def _at_worker(self, port, cmds):
        """在同一串口会话内依次下发多条指令；每条读到 OK/ERROR 或 8s 超时。

        - 单条失败（异常/超时）不中断后续指令；
        - 全程持 _at_lock（防重入）；打开失败自动重试 3 次；
        - 外层 join(15s×条数) 看门狗：串口/模组卡死时释放按钮，
          残留阻塞线程为 daemon，随进程退出；
        - 结束后经队列在主线程保存输入框内容（at_cmd 持久化）。
        """
        if not self._at_lock.acquire(timeout=15):
            self.log("[AT] 发送放弃：探测/另一条指令占用串口超过 15s")
            self._at_busy = False
            self.msg_queue.put(("at_done", None))
            return
        any_resp = [False]   # 手动发送是否读到任何回显（用于解除 AT 熔断）
        try:
            def run():
                ser = None
                try:
                    # 打开重试：口被短暂占用（检测残留句柄等）时等 0.8s 再试
                    for attempt in range(3):
                        try:
                            ser = serial.Serial(port, self.AT_BAUD, timeout=1.0)
                            break
                        except serial.SerialException as oe:
                            if attempt == 2:
                                self.log("[AT] %s 打不开（口被占用）： %s\n"
                                         "[AT] 建议：先关闭占用该口的其它串口工具\n"
                                         "（如单独 AT 工具/串口助手），Windows 串口独占、"
                                         "两程序不能同开一个口" % (port, oe))
                                return
                            time.sleep(0.8)
                except Exception as e:
                    self.log("[AT] %s 打开失败: %s %s" % (port, type(e).__name__, e))
                    return
                try:
                    time.sleep(0.3)
                    ser.reset_input_buffer()
                    for i, cmd in enumerate(cmds):
                        tag = ("[%d/%d] " % (i + 1, len(cmds))) if len(cmds) > 1 else ""
                        self.log("[AT] %s%s > %s" % (tag, port, cmd))
                        try:
                            ser.write((cmd + "\r\n").encode())
                        except Exception as e:
                            # 写失败（模组重启掉口等）：本条失败，继续下一条
                            self.log("[AT] %s < 写入失败: %s" % (port, e))
                            continue
                        t0 = time.time()
                        while time.time() - t0 < 8.0:
                            try:
                                data = ser.readline()
                            except Exception as e:
                                self.log("[AT] %s < 读取失败: %s" % (port, e))
                                break
                            if not data:
                                continue
                            line = data.decode(errors="replace").strip()
                            if line:
                                any_resp[0] = True
                                self.log("[AT] %s < %s" % (port, line))
                                if line in ("OK", "ERROR") or line.startswith("+CME ERROR"):
                                    break
                        if len(cmds) > 1:
                            time.sleep(0.3)   # 条与条之间留模组处理间隙
                finally:
                    try:
                        ser.close()
                    except Exception:
                        pass
            t = threading.Thread(target=run, daemon=True)
            t.start()
            t.join(max(15.0, 15.0 * len(cmds)))
            if t.is_alive():
                self.log("[AT] %s 卡死（串口/模组无响应），已跳过本次发送" % port)
        finally:
            self._at_lock.release()
            self._at_busy = False
            # 手动发送收到了回显 → AT 口是通的，解除熔断并恢复状态栏配色
            if any_resp[0]:
                at_breaker_reset(self.log, "手动 AT 已收到回显")
                try:
                    self.status_label.config(style="TLabel")
                except Exception:
                    pass
            self.msg_queue.put(("at_done", None))
            self.msg_queue.put(("at_save", None))


    def _log_direct(self, text):
        ts = datetime.datetime.now().strftime("%H:%M:%S")
        # 先判断「插入前是否就停在最底部」再插入：插入后行数变了，yview 的
        # last 会小于 1（如 15/16 行 = 0.94），若插完再判断就永远认为"用户翻上去了"，
        # 之后再也不跟随——正是「日志不再自动滚到最新」的原因。
        # 只有原本在底部才自动跟随：测量中日志刷得很快，用户上翻看历史时不该被拽回底部。
        try:
            _follow = float(self.log_box.yview()[1]) >= 0.999
        except (tk.TclError, TypeError, ValueError):
            _follow = True
        self.log_box.insert("end", "[%s] %s\n" % (ts, text))
        if _follow:
            self.log_box.see("end")

    def _set_status(self, text):
        self.status_var.set(text)

    def _set_busy(self, busy):
        state = "disabled" if busy else "normal"
        for b in (self.btn_init, self.btn_measure):
            b.config(state=state)
        # 测量中禁止换制式：全局 RAT 决定命令树/组合表，中途切会串行错乱
        for _b in (getattr(self, "rat_btns", None) or {}).values():
            try:
                _b.config(state=state)
            except tk.TclError:
                pass
        # 暂停/停止只在测量进行中可用：初始化时 _run_stop 还是 None（那是
        # _init_worker，不是测量线程），此时即使 busy 也得置灰。
        _run_state = "normal" if (busy and self._run_stop is not None) else "disabled"
        for _b in (getattr(self, "btn_pause", None), getattr(self, "btn_stop", None)):
            if _b is not None:
                try:
                    _b.config(state=_run_state)
                except Exception:
                    pass
        if not busy:
            # 空闲态：【暂停】按钮兼作【继续】——暂停后点它直接从断点接着测，
            # 不用走「开始测量 → 是否续测？」那一步询问。
            _paused = bool(getattr(self, "_paused", False))
            try:
                self.btn_pause.config(text="继续" if _paused else "暂停",
                                      state="normal" if _paused else "disabled")
            except Exception:
                pass
            try:
                self.btn_stop.config(state="disabled")
            except Exception:
                pass

    def _set_conn_text(self, text, color=None):
        """连接指示灯文案：初始化成功但 UE 未注册时保持绿色但带后缀说明。"""
        try:
            self.conn_label.config(text=text, foreground=color or "#2e7d32")
        except Exception:
            pass

    # ---------------- 配置读取 ----------------
    def _num(self, name, var, cast=float):
        raw = var.get().strip()
        if not raw:
            raise ValueError("%s 不能为空" % name)
        try:
            return cast(raw)
        except ValueError:
            raise ValueError("%s 数值无效: %s" % (name, raw))

    def _tdd_capability(self):
        """缓存式探测仪表 TDD 授权（仅探测一次）。返回 (capable, detail)。"""
        if getattr(self, "_tdd_cap_cache", None) is not None:
            return self._tdd_cap_cache
        try:
            # 必须读用户配置（self.cfg_loaded），只读 CONFIG_DEFAULTS 会让
            # config.json 里的 tdd_detect=0 失效，仍误探测并剔除 TDD 组合
            _detect = (self.cfg_loaded or {}).get(
                "tdd_detect", CONFIG_DEFAULTS.get("tdd_detect", "0"))
            if str(_detect) == "0":
                self._tdd_cap_cache = (True, "TDD 探测已禁用（按仪表支持处理）")
                return self._tdd_cap_cache
        except Exception:
            pass
        scpi = None
        try:
            # 独立临时连接：不触碰 self.scpi / 连接指示灯（探测后立即关闭）
            host = self.ip_var.get().strip()
            port = int(self.port_var.get().strip() or 5025)
            scpi = ScpiTransport(host, port, timeout=10.0, eol="\n")
            scpi.connect()
            capable, detail = detect_tdd_capability(scpi, self.log)
        except Exception as e:
            capable, detail = False, "TDD 探测失败: %s" % e
        finally:
            if scpi is not None:
                try:
                    scpi.close()
                except Exception:
                    pass
        self._tdd_cap_cache = (capable, detail)
        self.log("[TDD] 授权探测：%s（%s）" %
                 ("支持" if capable else "不支持", detail))
        return self._tdd_cap_cache

    def _read_cfg(self):
        cfg = dict(CONFIG_DEFAULTS)
        # 非界面项（只能改 config.json）：从已加载配置原样带过来，否则每次保存
        # 都会被 CONFIG_DEFAULTS 覆盖 —— 包括 AT 锁网/呼叫指令、TDD 帧结构、
        # 注册等待时长等。界面上有对应控件的键不在此列（由下面 UI 值覆盖）。
        for _k in ("at_tdd_cmds", "at_lock_enable", "at_lock_lte",
                   "at_lock_wcdma", "at_lock_gsm",
                   "gsm_call_dial_cmd", "gsm_call_answer_cmd",
                   "phase_split"):
            if _k in (self.cfg_loaded or {}):
                cfg[_k] = self.cfg_loaded[_k]
        _rx_mode = rx_path_from_ui(self.rx_path_var.get())
        # RF 口组合/端口都用界面当前值覆盖 CONFIG_DEFAULTS 的默认组合；
        # 否则 save_settings 会把用户选的 RF1+RF3 写回成默认 RF1+RF2，
        # 而组合优先级高于端口表 → 界面显示 RF1+RF3、实际下发 RF1+RF2 路由。
        apply_ui_rf_to_cfg(cfg, (self.cfg_loaded or {}).get("rf_port_combo"),
                           (self.cfg_loaded or {}).get("rx_path_ports"))
        _rf, _rx = rx_path_ports(_rx_mode, cfg)
        # 地址记忆：LAN / GPIB 各存一份，接口来回切换都不丢（GPIB 只存主地址数字）
        _cmw_lan, _cmw_gp = self._addr_slots("cmw")
        _psu_lan, _psu_gp = self._addr_slots("psu")
        cfg.update({
            "rat": self.rat_var.get().strip(),
            "instrument": self.instrument_var.get().strip(),
            "psu_model": self.psu_model_var.get().strip(),
            "cmw_ip": _cmw_lan,
            "cmw_gpib_addr": _cmw_gp,
            "cmw_port": self.port_var.get().strip(),
            # 接口下拉（LAN/GPIB）：保存后下次启动按此恢复，不必再从地址猜
            "cmw_link": self.cmw_iface_var.get().strip().upper(),
            # GPIB 板号单独存：地址框只保存主地址数字（如 20）
            "cmw_gpib_board": gpib_board_of(self.cmw_board_var.get()),
            # RF口/RX 按接收模式派生（界面已无独立下拉）
            "rx_path": _rx_mode, "rf": _rf, "rx": _rx,
            "psu_enable": bool(self.psu_enable_var.get()),  # 程控复选框控制
            "psu_ip": _psu_lan,
            "psu_gpib_addr": _psu_gp,
            "psu_port": self.psu_port_var.get().strip(),
            "psu_link": self.psu_iface_var.get().strip().upper(),
            "psu_gpib_board": gpib_board_of(self.psu_board_var.get()),
            "psu_channel": self.psu_channel_var.get().strip().upper(),
            "psu_voltage": self.psu_voltage_var.get().strip(),
            "psu_readv": True,   # 电压/电流默认记录，无勾选框
            "psu_samples": PSU_DEFAULT_SAMPLES,
            "freq": self.freq_var.get().strip(),
            "enp": self.enp_var.get().strip(),
            "eatt": self.eatt_var.get().strip(),
            "umar": self.umar_var.get().strip(),
            "rsrp": self.rsrp_var.get().strip(),
            "pmax": self.pmax_var.get().strip(),
            "dl_rb": self.dl_rb_var.get().strip(),
            "dl_mod": self.dl_mod_var.get().strip().upper(),
            "sens_start": self.sens_start_var.get().strip(),
            "sens_stop": self.sens_stop_var.get().strip(),
            "sens_step": self.sens_step_var.get().strip(),
            "sens_near": self.sens_near_var.get().strip(),
            "sens_coarse": self.sens_coarse_var.get().strip(),
            "sens_hotspot_margin": self.sens_hotspot_margin_var.get().strip(),
            "sens_hotspot_span": self.sens_hotspot_span_var.get().strip(),
            "sens_throughput": self.sens_throughput_var.get().strip(),
            "bler_subframes": self.bler_subframes_var.get().strip(),
            "bler_timeout": self.bler_timeout_var.get().strip(),
            "tpc_settle": self.tpc_settle_var.get().strip(),
            "evm_lim": self.evm_lim_var.get().strip(),
            "aclr_lim": self.aclr_lim_var.get().strip(),
            "freq_lim": self.freq_lim_var.get().strip(),
            "sens_lim": self.sens_lim_var.get().strip(),
            # 测试场景复选（Pmax/Pmin/自定义），旧单值键由它派生
            "power_scenarios": self._selected_power_scenarios(),
            "power_scenario": self.sens_power_mode_var.get().strip(),
            "sens_power_mode": self.sens_power_mode_var.get().strip(),  # 兼容旧调用
            "power_custom_ranges": self.power_custom_ranges,
            "sens_low_power": self.sens_low_power_var.get().strip(),
            # GSM 测试场景（PCL）：mode + 按频段的自定义范围（旧单串原样带回）
            "gsm_pcl_mode": self.gsm_pcl_mode_var.get().strip(),
            "gsm_pcl_ranges": normalize_gsm_pcl_ranges(self.gsm_pcl_ranges),
            "gsm_pcl_list": self.gsm_pcl_list_var.get().strip(),
            # GSM 呼叫建立方式（界面已不暴露）：dial=ATD112 默认 / answer / none
            "gsm_call_mode": self.gsm_call_mode_var.get().strip(),
            "full_scan": bool(self.full_scan_var.get()),
            "range_scan": bool(self.range_scan_var.get()),
            "channel_ranges": normalize_channel_ranges(self.channel_ranges),
            "at_port": self.at_port_var.get().strip(),
            "at_cmd": self.at_cmd_var.get().strip(),
            # GUI 启动时 AT 自动识别结果（供测量线程的掉线自动恢复使用）
            "at_port_detected": getattr(self, "_at_port_detected", ""),
            # 指标勾选按制式合并：当前制式取实际勾选，其它制式保留各自的缓存，
            # 来回切换制式不会互相覆盖（键集合随制式不同）
            "metrics": self._merged_rat_metrics(),
        })
        # 缓存一次刚保存的指标（下次切换离开当前制式前，save_settings 已落盘）
        self._snapshot_rat_metrics()
        cfg["bands"] = [b for b in ALL_BANDS if self.band_vars[b].get()]
        # 每个频段各自勾选的带宽（只保留该频段支持的，杜绝非法信道）
        band_bws = {}
        for b in ALL_BANDS:
            sup = band_supported_bws(b)
            band_bws[b] = [w for w in BW_CHOICES
                           if w in sup and self.band_bw_vars[b][w].get()]
        cfg["band_bws"] = band_bws
        # bws 保留为并集（报告/旧字段兼容），不再是组合枚举依据
        cfg["bws"] = [w for w in BW_CHOICES
                      if any(w in band_bws.get(b, []) for b in cfg["bands"])]
        # 测试项 = 每个已选频段 × 该频段自己的带宽 × 信道
        # 优先级：自定义范围 > 全信道 > 默认低/中/高三信道。
        # 信道按 (频段, 带宽) 从本目录 specs\LTE\bands.json 的 R19 数据取
        if cfg["range_scan"]:
            cfg["full_scan"] = False   # 配置文件里同时为真时以自定义范围为准
        ranges = cfg["channel_ranges"] if cfg["range_scan"] else None
        combos, skipped = build_combos(cfg["bands"], band_bws,
                                       full_scan=bool(cfg.get("full_scan")),
                                       channel_ranges=ranges, cfg=cfg)
        # GSM 自定义PCL范围：每个频段取自己的合法区间（900 族 5~19、
        # DCS1800/PCS1900 0~15）。未设置范围的频段按 Pmax 测（build_combos
        # 已按此枚举），这里只记日志，免得报告里那些频段用的是 Pmax 而用户
        # 以为按自己填的范围在跑。
        if is_gsm_rat() and str(cfg.get("gsm_pcl_mode") or "") == "range":
            _rng = normalize_gsm_pcl_ranges(cfg.get("gsm_pcl_ranges"))
            # 每个生效频段实际测哪些 PCL（多组时按段列出来，报告能对得上）
            _use = [b for b in cfg["bands"]
                    if _rng.get(b) and gsm_pcl_list_for(b, cfg)]
            if _use:
                self.log("[GSM PCL] 自定义范围（同一频段可多组）：%s"
                         % "；".join(
                             "%s %s%s" % (
                                 band_label(b),
                                 _pcl_span(gsm_pcl_list_for(b, cfg)),
                                 "(%d组)" % len(_rng[b]) if len(_rng[b]) > 1 else "")
                             for b in _use))
            _unset = [b for b in cfg["bands"] if not _rng.get(b)]
            if _unset:
                self.log("[GSM PCL] 未设自定义范围，按 Pmax 测：%s"
                         % "、".join(band_label(b) for b in _unset))
            _empty = [b for b in cfg["bands"]
                      if _rng.get(b) and not gsm_pcl_list_for(b, cfg)]
            if _empty:
                self.log("[GSM PCL] 范围与合法区间无交集，本次跳过：%s"
                         % "、".join(band_label(b) for b in _empty))
        # TDD 授权过滤：仪表无 KS550 时 TDD band/CHAN 写入会被 -221/-222 拒绝，
        # 但 UE 仍在网 → 会产出"看着正常实则跑旧 FDD 小区"的无效数据（112703.log
        # 55 组）。探测一次（缓存），无授权则剔除全部 TDD 组合并明确告知。
        if any(is_tdd_band(c[0]) for c in combos):
            capable, detail = self._tdd_capability()
            if not capable:
                tdd_bands = sorted({c[0] for c in combos if is_tdd_band(c[0])})
                combos = [c for c in combos if not is_tdd_band(c[0])]
                skipped = skipped + [combo_display(b, w) for b in tdd_bands
                                     for w in band_bws.get(b, [])]
                self.log("[TDD] 跳过 TDD 频段 %s：%s（不会产出无效数据）" %
                         (",".join(band_label(b) for b in tdd_bands), detail))
        cfg["combos"] = combos
        cfg["skipped_combos"] = skipped

        if not cfg["bands"]:
            raise ValueError("请至少勾选一个频段")
        if not cfg["bws"]:
            raise ValueError(
                "请为勾选的频段选择至少一个带宽。\n"
                "每个频段可单独勾选不同带宽；只有该频段支持的带宽可勾选"
                "（灰色 — 表示不支持）。")
        if not combos:
            raise ValueError(
                "所选频段与带宽没有有效组合。\n"
                "被跳过: %s\n请改选该频段支持的带宽（各频段支持带宽见"
                "《LTE频段_带宽_高中低信道对照表.txt》）。" % (", ".join(skipped) or "无"))
        if not any(cfg["metrics"].values()):
            raise ValueError("请至少勾选一个测试指标")
        # 测试场景复选校验 + 旧单值键同步（Pmax+Pmin 复选 = 旧 both）
        cfg["power_scenarios"] = normalize_power_scenarios(cfg.get("power_scenarios"))
        cfg["power_custom_ranges"] = normalize_power_custom_ranges(
            cfg.get("power_custom_ranges"))
        _picked = cfg["power_scenarios"]
        if "custom" in _picked and not cfg["power_custom_ranges"] and not is_gsm_rat():
            raise ValueError("已勾选「自定义」但未设置闭环功率范围，"
                             "请点【设置功率范围】添加频段/带宽与 dBm 范围")
        cfg["power_scenario"] = cfg["sens_power_mode"] = scenario_shadow_mode(_picked)
        if "low" in _picked:
            raw = (cfg.get("sens_low_power") or "").strip()
            if raw:  # 非空才校验范围；空 = MINPower 不需验证
                try:
                    lp = float(raw)
                except ValueError:
                    raise ValueError("小功率值无效: %s" % raw)
                if lp < -50 or lp > 23:
                    raise ValueError("小功率值需在 -50 ~ 23 dBm 之间（CMW TPC CLTPower 范围）")
        # 灵敏度判定门限：Throughput 百分比 0~100（默认 95，PASS 条件 TPut ≥ 门限）
        try:
            tp = float(cfg.get("sens_throughput", "95"))
        except (TypeError, ValueError):
            raise ValueError("Throughput 门限无效: %s" % cfg.get("sens_throughput"))
        if tp <= 0 or tp > 100:
            raise ValueError("Throughput 门限需在 0 ~ 100% 之间（默认 95）")
        # 外接衰减器补偿校验（0 = 不接衰减器；当前不接，保持 0）
        try:
            eatt = float(cfg.get("eatt", "0") or 0)
        except (TypeError, ValueError):
            raise ValueError("外部衰减值无效: %s" % cfg.get("eatt"))
        if eatt < 0 or eatt > 80:
            raise ValueError("外部衰减值需在 0 ~ 80 dB 之间")
        # 仪表接口必须在该型号能力表内（新型号若在 INSTRUMENT_LINK_MODES 里
        # 限制了接口，这里会给出明确提示，而不是静默用不支持的接口去连）
        _cmw_modes = link_modes_for("cmw", cfg.get("instrument"))
        if str(cfg.get("cmw_link", "")).upper() not in _cmw_modes:
            raise ValueError("仪表 %s 的接口只能是 %s"
                             % (cfg.get("instrument"), "/".join(_cmw_modes)))
        if cfg["psu_enable"]:
            _modes = link_modes_for("psu", cfg.get("psu_model"))
            if str(cfg.get("psu_link")).upper() not in _modes:
                raise ValueError("电源接口只能是 %s（当前型号 %s）"
                                 % ("/".join(_modes), cfg.get("psu_model")))
            if not link_addr(cfg, "psu"):
                raise ValueError("请填写电源地址（%s，电源默认启用）"
                                 % ("GPIB 主地址数字，如 5"
                                    if str(cfg.get("psu_link")).upper() == "GPIB"
                                    else "LAN 的 IP，如 192.168.1.200"))
            _chans = list(psu_channels(cfg.get("psu_model")))
            if cfg["psu_channel"] not in _chans:
                raise ValueError("电源通道只能是 %s" % "/".join(_chans))
            if cfg["psu_voltage"]:
                lo, hi, hint = psu_volt_range(cfg.get("psu_model"), cfg["psu_channel"])
                v = float(cfg["psu_voltage"])
                if v < lo or v > hi:
                    raise ValueError("电压 %.3f 超出 %s 范围 %s" % (v, cfg["psu_channel"], hint))
        for key, attr in _VAR_MAP.items():
            self._num(key, getattr(self, attr))
        return cfg

    def save_settings(self):
        try:
            cfg = self._read_cfg()
        except Exception:
            # 业务校验失败（如未勾频段）时仍要保留 AT 口等界面选择，避免整体回退丢失
            cfg = dict(self.cfg_loaded)
            cfg["at_port"] = self.at_port_var.get().strip()
        if save_config(cfg):
            self.cfg_loaded = cfg

    def _save_at_port_only(self):
        """只把 AT 口写回 config.json，绕过其它业务校验。

        用户选完口径就落盘，不能等到关闭时——关闭时若频段/电源等校验不过，
        整份配置会回退，AT 口选择就丢了。
        """
        try:
            data = {}
            if os.path.isfile(CONFIG_PATH):
                with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                    data = json.load(f)
            port = self.at_port_var.get().strip()
            if data.get("at_port") == port:
                return
            data["at_port"] = port
            save_config(data)
            if isinstance(getattr(self, "cfg_loaded", None), dict):
                self.cfg_loaded["at_port"] = port
        except Exception:
            pass

    # ---------------- 连接 ----------------
    def _connect_scpi(self):
        raw = self.ip_var.get()
        addr = clean_address(raw)
        if not addr:
            raise LinkError("请填写 CMW500 地址：LAN 填 IP（如 192.168.1.100），"
                            "GPIB 填 GPIB0::20::INSTR（也可只填地址号 20）")
        mode, addr, board = self._resolve_link(
            "CMW500", self.cmw_iface_var.get(), addr, self.cmw_board_var.get())
        if mode == "GPIB":
            self._sync_board("cmw", board)
        self._sync_iface("cmw", mode)
        if raw.strip() != addr:
            self.log("[连接] 地址已自动规整：%r → %r" % (raw.strip(), addr))
        port = self.port_var.get().strip() or "5025"
        eol = "\n"  # CMW500 及绝大多数现代 SCPI 仪器默认 LF，无需 CRLF 可配置
        scpi, desc = open_scpi(addr, port, timeout=10.0, eol=eol)
        if isinstance(scpi, VisaTransport):
            self.log("[连接] %s 走 VISA，端口框（%s）不参与" % (desc, port))
        elif desc.rsplit(":", 1)[0] != addr:
            # 地址框里连端口一起填了（10.1.2.3:5025），以地址框为准
            self.log("[连接] 地址框内容按『主机 + 端口』解析，实际连接 %s" % desc)
        idn = scpi.connect()
        self.scpi = scpi
        self.conn_label.config(text="● 已连接", foreground="#2e7d32")
        self.idn_label.config(text=idn)
        self.log("[连接] %s %s" % (desc, idn))
        return scpi

    def _connect_psu(self):
        # 程控复选框未勾选：完全跳过电源（不连接、不下发电压、不采功耗）
        if not bool(self.psu_enable_var.get()):
            self.log("[电源] 程控未勾选，跳过电源初始化与功耗采集")
            if getattr(self, "psu_label", None) is not None:
                self.psu_label.config(text="○ 未程控", foreground="#888888")
            return None
        addr = clean_address(self.psu_host_var.get())
        if not addr:
            self.log("[电源连接] 跳过：未填写 IP / GPIB 地址")
            self.psu_label.config(text="● 未连接（跳过）", foreground="#888")
            return None
        mode, addr, board = self._resolve_link(
            "电源", self.psu_iface_var.get(), addr, self.psu_board_var.get())
        if mode == "GPIB":
            self._sync_board("psu", board)
        self._sync_iface("psu", mode)
        port = self.psu_port_var.get().strip() or "5025"
        psu, desc = open_scpi(addr, port, timeout=10.0)
        if isinstance(psu, VisaTransport):
            self.log("[电源连接] %s 走 VISA，端口框（%s）不参与" % (desc, port))
        try:
            idn = psu.connect()
            psu.write("SYST:REM")
        except Exception as e:
            psu.close()
            self.log("[电源连接] ⚠️ 失败：%s — %s" % (
                desc, str(e) if isinstance(e, ScpiError) else type(e).__name__))
            self.log("[电源连接] 提示：电源功耗测量不可用，但射频指标（灵敏度/EVM/ACLR）不受影响")
            self.psu_label.config(text="⚠️ 连接失败（功耗跳过）", foreground="#e67e22")
            return None
        if not (idn or "").strip():
            # socket 建立但设备没回 IDN：真机 180539.log Run2 曾静默继续，
            # 之后 12 条功耗查询全空才提示"运行中断开"，误导排障方向。
            psu.close()
            self.log("[电源连接] ⚠️ %s 已连接但未返回 IDN（设备无响应/地址错误），"
                     "功耗数据跳过" % desc)
            self.log("[电源连接] 提示：请确认电源地址与链路可达；射频指标不受影响")
            self.psu_label.config(text="⚠️ 无响应（功耗跳过）", foreground="#e67e22")
            return None
        self.psu = psu
        self.psu_label.config(text="● 已连接", foreground="#2e7d32")
        self.log("[电源连接] %s %s" % (desc, idn))
        return psu

    def _psu_mark_connected(self):
        """PSU 断线自动重连成功后，把界面电源状态点回绿色（worker 线程调用）。"""
        try:
            self.psu_label.config(text="● 已连接", foreground="#2e7d32")
        except Exception:
            pass

    def disconnect(self):
        self._stop_ue_watch()
        if self.scpi:
            self.scpi.close()
            self.scpi = None
        if self.psu:
            self.psu.close()
            self.psu = None
        self.initialized = False
        self.conn_label.config(text="● 未连接", foreground="#888888")
        self.psu_label.config(text="● 未连接", foreground="#888888")

    # ---------------- ① 初始化仪表 ----------------
    def initialize(self):
        # 点击痕迹：冻结版无控制台，「点了没反应」时全靠这一行判断点击有没有
        # 真正进来（与 _gui_watchdog 的心跳配合）
        self.log("[点击] 初始化仪表（busy=%s, initialized=%s）"
                 % (self.busy, self.initialized))
        if self.busy:
            messagebox.showinfo("忙", "请等待当前操作结束。")
            return
        # 重新初始化会重建小区：先停掉后台注册监视，避免它和新连接抢命令通道
        self._stop_ue_watch()
        # 非续测流程必须按第 1 个组合建网：清掉上次续测失败可能残留的起点，
        # 否则初始化会用错频段/带宽建小区，首组合带着旧 RMC 测出全 INV
        if not self._resume_pending:
            self._resume_start_idx = 0
        try:
            cfg = self._read_cfg()
        except ValueError as exc:
            messagebox.showwarning("输入错误", str(exc))
            return
        self.save_settings()
        self.busy = True
        self._set_busy(True)
        self._set_status("初始化中...")
        threading.Thread(target=self._init_worker, args=(cfg,), daemon=True).start()

    def _init_worker(self, cfg):
        try:
            # 初始化小区必须用第一个「待测」组合的频段/带宽：
            # 正常从头测时就是 combos[0]；断点续测时是断点后的第一个组合，
            # 否则小区按旧频段/带宽建网，首组合直接测会带旧 RMC → 全 INV。
            _combos = cfg.get("combos") or [("", "", "", -1)]
            _start = int(getattr(self, "_resume_start_idx", 0) or 0)
            _start = max(0, min(_start, len(_combos) - 1))
            first = _combos[_start]
            band, bw = first[0], first[1]
            if _start:
                self.log("[续测] 初始化按第 %d 个组合建网：%s / %s"
                         % (_start + 1, band_label(band) if band else "默认",
                            bw_label(bw) if bw else "默认"))
            # 记录小区实际建立的频段/带宽：测量循环用它判断"是否换带宽"，
            # 不能假定它等于开始测量时的首组合——用户可能在初始化后
            # 修改了带宽勾选（真机 180539.log：init 按 10MHz 建小区，
            # 测量首组合却是 1.4MHz，快速路径未重配 RMC → MEV 全 INV）。
            self.cell_actual = (band, bw)
            # AT 口探测放在「上电 + 小区 ON,ADJ」之后、CFUN 之前（见步骤 ②.7）。
            # 电源已不再复位，COM 口全程都在设备管理器里，不需要记录上电前口集合
            # 去等新口枚举。
            scpi = self._connect_scpi()
            psu = self._connect_psu()

            # --- 步骤 ⓪：复位仪表（原始状态未知，先回到确定态）---
            # 仪表 *RST 清掉上一次残留的小区/路由/测量配置，必须在上电/建小区之前。
            # 电源不再复位：*RST 会关输出让 UE 断电，开机时 COM4 下载口先出、
            # COM13 modem 口几秒后才出，AT 探测落在窗口里会误判"全无回显"
            # （2026-12-04 现场多轮实证）。电源连接时已下发 SYST:REM。
            self.msg_queue.put(("init_progress", "初始化 0/4：正在复位仪表…"))
            for cmd in build_reset_commands("cmw"):
                scpi.write(cmd)
                self.log("[SCPI] %s（连接后复位）" % cmd)
            time.sleep(0.3)   # 给 *RST 落地时间，避免后续命令排进复位前
            if psu:
                self.log("[PSU] 跳过复位（保留 UE 供电，避免重新枚举 COM 口）")

            # --- 步骤 ①：PSU 上电 ---
            # 先给 DUT 上电，再打开小区：UE 必须在信号发出前已开机，才有机会
            # 搜网并注册。旧流程在 UE 注册后才供电，UE 没注册时直接抛错，
            # 日志里一条 [PSU] 命令都看不到（真机 170658/170710/170923.log）。
            if psu:
                for cmd in build_psu_voltage_commands(cfg):
                    psu.write(cmd)
                    self.log("[PSU] " + cmd)

            # --- 步骤 ②：建小区（SCPI → CELL:STAT ON → 等 ON,ADJ）---
            # 必须先建小区让信号发出，再让模组 CFUN=1 开射频扫网——
            # 这是参考工具 ASRrun V2.0.8 两份日志（15:27 / 16:06）实证的唯一正确时序：
            #   小区 ON,ADJ（15:27:47）→ CFUN=0→1（+4s）→ AT*BAND=1 → UE 秒注册
            # 反了（先 CFUN 再建小区）：模组 CFUN=1 时小区还没起来，扫一圈没信号
            # 就进入 idle 省电模式——等你小区建好，模组已经放弃主动搜网了。
            self.msg_queue.put(("init_progress", "初始化 1/4：仪表已连接，正在建立小区…"))
            cmds, meta = build_signaling_init(cfg, band, bw)
            for cmd in cmds:
                scpi.write(cmd)
                self.log("[SCPI] " + cmd)

            scpi.write(meta["cell_on"])
            self.log("[SCPI] " + meta["cell_on"])
            ok, st = wait_for(scpi, meta["cell_state_q"],
                              cell_ready, 30.0, 0.4, self.log, expect=RE_CELL)
            if not ok:
                raise ScpiError("小区未就绪（需 ON,ADJ）: %s" % st)

            # --- 步骤 ②.5：CSW 探测 + Cell OFF→ON 重启（参考 ASRrun L119-176）---
            # 参考工具实证：小区刚 ON,ADJ 后 CSW 可能永远 ON（仪表还没真正
            # 发出可识别的 WCDMA 信号），必须先 Cell OFF 再 Cell ON 重启，
            # 然后再 CFUN 冷启动——否则模组 CFUN=1 开射频时扫不到有效信号。
            # 参考工具做法：Cell ON,ADJ → CSW 查 20 次都 ON → Cell OFF→ON → CFUN
            # 我们优化为：查 5 次 CSW，如果全 ON → Cell OFF→ON 重启（省 20s）。
            if RAT is not None and RAT.key in ("WCDMA", "LTE"):
                _csw_q = meta.get("conn_state_q", "")
                if _csw_q:
                    _csw_on_count = 0
                    for _ in range(5):
                        try:
                            _s = scpi.query(_csw_q).strip()
                        except Exception:
                            _s = ""
                        self.log("[CSW探测] %s" % (_s or "(无响应)"))
                        if ("ON" in _s.upper()
                                and "REG" not in _s.upper()
                                and "CEST" not in _s.upper()):
                            _csw_on_count += 1
                        else:
                            break
                        time.sleep(0.5)
                    if _csw_on_count >= 5:
                        self.log("[Cell重启] CSW 连续 5 次 ON 无 REG — 参考工具实证此时"
                                 "需 Cell OFF→ON 让信号真正生效")
                        # 关小区
                        scpi.write(meta.get("cell_off", "SOUR:%s:CELL:STAT OFF" % meta["p"]))
                        time.sleep(1.0)
                        wait_for(scpi, meta["cell_state_q"],
                                 lambda s: "OFF" in (s or "").upper(),
                                 5.0, 0.3, self.log, expect=RE_CELL)
                        # 开小区
                        scpi.write(meta["cell_on"])
                        self.log("[Cell重启] Cell STAT ON（第二次）")
                        ok, st = wait_for(scpi, meta["cell_state_q"],
                                          cell_ready, 30.0, 0.4, self.log, expect=RE_CELL)
                        if not ok:
                            raise ScpiError("Cell 重启后仍未 ON,ADJ: %s" % st)
                        self.log("[Cell重启] OK — 小区重新 ON,ADJ，信号已生效")

            # --- 步骤 ②.7：上电后强制探测 AT 口 ---
            # 电源不再复位，COM 口全程在设备管理器里，不需要"等新口枚举"的
            # 12s 窗口。启动时那次探测模组的 DTR/RTS 可能没就绪，这里在小区
            # ON,ADJ 之后重探一次即可（探测函数已补 DTR/RTS 置位）。
            # 配置口若已失效会由 resolve_at_port_checked 跳过 AT，不硬打不熔断。
            self.msg_queue.put(("init_progress", "初始化 2/4：正在确认 AT 串口…"))
            self._resolve_at_port_for_run(cfg, force_probe=True)

            # --- 步骤 ③：CFUN=0→1 冷启动 + 步骤 ④：AT*BAND=N 锁制式 ---
            # 参考工具 log 15:27:47~15:27:55 完整时序：
            #   ON,ADJ → Cell OFF→ON（必要时）→ at+cfun=0（等 Detach）→ at+cfun=1
            #   → at*band=1（锁 WCDMA）→ 模组立即扫到小区信号
            # CFUN=0→1 在小区之后，保证 CFUN=1 开射频瞬间信号已在空气里。
            self.msg_queue.put(("init_progress", "初始化 2/4：小区已就绪，正在重启模组…"))
            _rat_key = RAT.key if RAT is not None else "LTE"
            _at_port_any = _at_port_for(cfg) or ""
            # 2026-12-04 17:57/17:59 两轮实证：COM13/COM15 已枚举但 AT 全无回显，
            # 继续硬打 CFUN=0→1 + AT*BAND 有风险——CFUN=0 可能已让模组脱网、
            # CFUN=1 无回显拉不回，UE 永久停在 ON 注册不上（那两轮 27s 仍 ON）；
            # 而 17:31 那轮 AT 整段跳过、UE 自然注册 3s 就到 CEST。
            # 只有探测明确有回显口时才做 CFUN/锁网；全无回显则整段跳过，
            # 让 UE 靠小区信号自然注册，不打扰模组。
            _probed, _probed_ok, _probed_ts = at_probe_result()
            if _probed_ok and _probed:
                if _at_port_any:
                    _cold_ok = gsm_cold_start_at(
                        _at_port_any, self.log,
                        off_s=float(cfg.get("at_cold_off_s", GSM_COLD_OFF_S)
                                    or GSM_COLD_OFF_S),
                        ready_s=float(cfg.get("at_cold_ready_s", GSM_COLD_READY_S)
                                      or GSM_COLD_READY_S),
                        tag="[%s冷启]" % _rat_key)
                    self.log("[AT冷启] %s %s" % (
                        _rat_key, "已完成 CFUN=0→1" if _cold_ok else "CFUN 无回显（继续）"))
                else:
                    self.log("[AT冷启] 未配置/未探测到 AT 口，跳过 CFUN 冷启动")

                # CFUN=1 之后再锁制式：模组刚重启完射频协议栈，紧接着发 AT*BAND
                # 让它按指定制式扫网——此时小区信号已稳定，秒级注册。
                at_rat_lock(cfg, self.log)
            else:
                self.log("[AT冷启] 本轮 AT 口全部无回显 → 跳过 CFUN/锁网，"
                         "让 UE 靠小区信号自然注册（避免 CFUN=0 打飞模组后拉不回）")

            # --- AT*BAND=N 之后的「扫网缓冲期」（关键！参考工具实证）---
            # 参考工具 ASRrun V2.0.8 log 15:27:55~15:28:00：
            #   at*band=1 OK → 模组异步 +DIP:+MMSG（内部扫网中）→ 5s 后 CSW=REG
            # 关键：at*band=1 之后**完全不碰 AT 口**，直接 time.sleep(5) 等扫网。
            # 16:54:39 log 反例：扫网缓冲期重开 COM18 并设 DTR=True/RTS=True，
            # 导致模组刚扫到 +DIP 后 CSW 永远 ON——DTR 控制线在某些 Qualcomm
            # 模块上会触发电源管理或状态机复位。必须纯 sleep，不碰串口！
            if _at_port_any and RAT is not None and RAT.key != "GSM":
                _secs = 5.0
                self.log("[扫网缓冲] 等待 %.0fs 让模组 AT*BAND=%s 生效并扫网（期间不碰 AT 口，避免 DTR 控制线干扰）"
                         % (_secs, {"LTE": 5, "WCDMA": 1, "GSM": 0}.get(RAT.key, 5)))
                time.sleep(_secs)

            # --- GSM 建链（2026-12-01 参考工具两份日志实证）---
            # 完整时序：小区 ON,ADJ → AT+CFUN=0/1 → AT*BAND=0 → ATD112; → SYNC
            # → CEST。旧流程只发 AT*BAND=0、从不拨号，模组带着上一轮制式缓存
            # 不去搜 GSM，仪表永远停在 ON（16:49 那轮初始化后再无日志正是如此）。
            _gsm = RAT is not None and RAT.key == "GSM"
            _at_port = _at_port_for(cfg) if _gsm else ""
            _at_call = bool(_gsm and gsm_call_command(cfg) and _at_port)
            st = ""
            if _gsm:
                self.msg_queue.put(("init_progress",
                                    "初始化 3/4：模组已重启，GSM 正在搜网建链…"))
            if _at_call:
                self.log("[呼叫] GSM 走 UE 侧 %s 建连接（AT 口 %s），"
                         "不发仪表 MT 呼叫" % (gsm_call_command(cfg), _at_port))
                _cs_ok, st = gsm_connect_flow(cfg, scpi, self.log,
                                              cold_start=False, tag="[呼叫]")
                if not _cs_ok:
                    self.log("[呼叫] 建链未完成（CS=%s）：初始化仍算成功，小区已 "
                             "ON,ADJ；点【开始测试】会立即重试。仍失败请检查 "
                             "① 模组 AT 口是否插好 ② 射频/天线连接 ③ SIM 卡"
                             % (st or "无响应"))
            elif _gsm:
                self.log("[呼叫] 没有可用 AT 口 → 退回仪表 MT 呼叫（兜底）："
                         "模组不自动接听时会停在 CONN，随后回落 ON")
                scpi.write(meta["conn_cmd"])
                self.log("[SCPI] " + meta["conn_cmd"])
                _cs_ok, st = gsm_conn_track(scpi, self.log, timeout=15.0,
                                            interval=0.5, tag="[呼叫]")
                if not _cs_ok:
                    self.log("[呼叫] 仪表 MT 呼叫未建立（当前 %s）——请插好模组 "
                             "AT 口并在【AT 口】里选中后重新初始化" % (st or "?"))
            else:
                # LTE / WCDMA：发仪表侧 CONN（UE 已 CFUN=0→1 重启过，
                # 小区已 ON,ADJ，模组扫网注册后仪表 CSW/PSW ACT CONN 即可建链）。
                # 参考工具 ASRrun V2.0.8 WCDMA log 16:07:59 紧随 CSW=CEST 之后发。
                _conn_act = (RAT.conn_action_cmd() if RAT is not None
                             else "CALL:LTE:SIGN:PSW:ACT CONN")
                _conn_q = (conn_query() if RAT is not None
                           else "FETC:LTE:SIGN:PSW:STAT?")
                self.log("[连接] %s（小区已 ON,ADJ，等待 UE 注册后仪表 ACT CONN）"
                         % _conn_act)
                # 先等 UE 扫网注册（ATT/CEST），再发 ACT CONN → CEST
                self.msg_queue.put(("init_progress", "初始化 3/4：模组已重启，等待 UE 注册…"))
                _reg_ok, _reg_st = wait_for(
                    scpi, _conn_q, conn_ready, 15.0, 0.6, self.log,
                    query_timeout=2.0, expect=RE_PSW,
                    stall_s=6.0, stall_states=("SIGN", "ON"))
                self.log("[连接态] %s（%s）" % (
                    _reg_st or "无响应",
                    "UE 已注册" if _reg_ok else "未等到注册，继续尝试建链"))
                self.msg_queue.put(("init_progress", "初始化 4/4：正在建立业务信道…"))
                scpi.write(_conn_act)
                self.log("[SCPI] " + _conn_act)
                # 注册没等到（停滞在中间态）时盯住 ATT，一到就重发 ACT CONN
                # 推进 CEST；注册已成功则直接确认 CEST。
                _conn_ok, st = wait_att_then_cest(
                    scpi, self.log, _conn_q, _conn_act, _reg_ok, _reg_st)
                self.log("[连接态] %s（CONN 建链）"
                         % ("已进入 CEST" if _conn_ok else
                            ("当前 %s" % (st or "无响应"))))
            if conn_ready(st):
                self.log("[连接状态] %s（已注册/业务信道已建立）" % st)
                self.msg_queue.put(("init_done",
                                    "仪表初始化完成（小区 ON,ADJ，UE 已就绪: %s）" % st))
            else:
                self.log("[连接状态] %s（尚无业务信道）——初始化仍然成功：小区已建立，"
                         "等板子注册后直接点【开始测试】，不需要重新初始化。"
                         % (st or "?"))
                self.msg_queue.put(("init_done",
                                    "仪表初始化完成（小区已建立，尚无业务信道，"
                                    "注册后可直接点【开始测试】）"))
            self._start_ue_watch(scpi, cfg)
        except LinkError as exc:
            # 地址/接口填错属用户可自行修正的业务错误：只回消息文本。
            # 之前它落进 except Exception 被整段 traceback 弹窗，用户只看到
            # "line 6849, in _resolve_link" 这类无用信息（真机 18:44 GPIO0 那次）。
            self.msg_queue.put(("error", "初始化失败：%s" % exc))
        except ScpiError as exc:
            # 连接/初始化类错误的消息本身就是给用户看的（地址写错、UE 未注册…），
            # 只回消息文本，不甩堆栈——之前 getaddrinfo failed 的裸堆栈无法排障。
            self.msg_queue.put(("error", "初始化失败：%s" % exc))
        except (OSError, socket.timeout, socket.gaierror) as exc:
            self.msg_queue.put(("error", "连接失败：%s" % exc))
        except Exception:
            self.msg_queue.put(("error", traceback.format_exc()))

    # ---------------- ①-b UE 注册：后台监视 + 开测前等待 ----------------
    def _stop_ue_watch(self):
        ev = getattr(self, "_ue_stop", None)
        th = getattr(self, "_ue_thread", None)
        self._ue_stop = None
        self._ue_thread = None
        if ev is not None:
            ev.set()
        # 等它退出（最多 3s：正卡在一次 2s 查询里）：监视线程一旦残留，
        # 就会和测量线程抢同一条 socket 命令通道，回读错位。
        if th is not None and th.is_alive():
            try:
                th.join(3.0)
            except Exception:
                pass

    def _start_ue_watch(self, scpi, cfg=None):
        """初始化成功后后台盯 UE 注册/连接态，只刷新指示灯，不参与测量。"""
        self._stop_ue_watch()
        stop = threading.Event()
        th = threading.Thread(target=self._ue_watch_worker,
                              args=(scpi, stop, cfg or {}), daemon=True)
        self._ue_stop = stop
        self._ue_thread = th
        th.start()

    def _ue_watch_worker(self, scpi, stop, cfg=None):
        """后台盯 UE 注册上就退出：每 3s 查一次，最长看 30 分钟。

        GSM 额外做两件事（参考工具日志 16:07:24→16:07:41 的时序）：
          ① 状态一变化就记一条（ON→SYNC→LUPD→CEST），"建立一下就掉"能
             直接看到掉到哪一步、停了几秒，不用再靠猜；
          ② 一旦驻留（SYNC/LUPD/CONN/ATT）就自动拨 ATD112 推进到 CEST，
             不必等用户点【开始测试】——否则日志一片空白，界面像没反应。
        其它制式保持原行为：注册上即退出，空闲时不占用仪表命令通道。
        """
        cfg = cfg or {}
        _gsm = RAT is not None and RAT.key == "GSM"
        t_start = time.time()
        deadline = t_start + 1800
        prev = None
        last_beat = t_start
        # 初始化刚跑过一轮建链：后台第一次重试推后 20~60s，避免刚失败就立刻
        # 又折腾一遍模组（CFUN 冷启动要 12s，反复重启反而更难驻留）
        last_call = t_start
        cold_tries = 0
        while not stop.is_set() and time.time() < deadline:
            try:
                st = (scpi.query(conn_query(), timeout=2.0,
                                 expect=RE_PSW) or "").strip()
            except Exception:
                st = ""
            if stop.is_set():
                return
            now = time.time()
            if conn_ready(st):
                self.msg_queue.put(("ue_reg", st))
                self.log("[注册] UE 已就绪（%s，业务信道已建立）" % st)
                return
            if _gsm:
                if st != prev:
                    self.log("[注册] CS 状态 %s → %s"
                             % (prev or "（起始）", st or "无响应"))
                    prev = st
                if (conn_registered(st) and gsm_call_command(cfg)
                        and _at_port_for(cfg) and now - last_call >= 20.0):
                    last_call = now
                    self.log("[注册] UE 已驻留（%s），后台建立业务信道" % (st or "?"))
                    try:
                        gsm_connect_flow(cfg, scpi, self.log, cold_start=False,
                                         tag="[注册]")
                    except RunStopped:
                        return
                    except Exception as exc:
                        self.log("[注册] 后台建链异常: %s" % exc)
                    continue
                # CS 一直停在 ON（模组根本没搜到 GSM）：后台最多补 2 次冷启动，
                # 省得用户以为「初始化完没反应」还要手动再点一次初始化。
                if (not conn_registered(st) and cold_tries < 2
                        and gsm_call_command(cfg) and _at_port_for(cfg)
                        and now - last_call >= 60.0):
                    cold_tries += 1
                    last_call = now
                    self.log("[注册] CS 一直停在 %s → 第 %d/2 次冷启动重试"
                             % (st or "无响应", cold_tries))
                    try:
                        gsm_connect_flow(cfg, scpi, self.log, cold_start=True,
                                         tag="[注册]")
                    except RunStopped:
                        return
                    except Exception as exc:
                        self.log("[注册] 后台冷启动异常: %s" % exc)
                    continue
                if now - last_beat >= 15.0:
                    last_beat = now
                    self.log("[注册] 心跳：CS=%s，已等 %.0fs（点【开始测试】会"
                             "立即重试建链）" % (st or "无响应", now - t_start))
            if stop.wait(3.0):
                return
        if not stop.is_set():
            self.log("[注册] 后台等待 UE 注册超过 30 分钟，停止监视；"
                     "板子注册后直接点【开始测试】即可（无需重新初始化）")

    def _ensure_gsm_call(self, scpi, cfg, cold_start=False):
        """GSM：把 CS 连接推进到 CEST，成功返回 True。

        有 AT 口 → 走 gsm_connect_flow（锁 band + ATD112 + 状态轨迹）。掉线
        重连传 cold_start=False（省掉 CFUN 那 12s）；状态已回落到 ON（模组彻底
        脱网）时传 True 做一次冷启动，否则模组不会重新搜 GSM。
        无 AT 口 → 退回仪表 MT 呼叫（模组不自动接听就会停在 CONN 后回落 ON）。
        """
        if RAT is None or RAT.key != "GSM":
            return True
        if not _at_port_for(cfg):
            self.log("[呼叫] 无可用 AT 口 → 退回仪表 MT 呼叫（兜底）")
            try:
                _mc = RAT.conn_action_cmd()
                scpi.write(_mc)
                self.log("[SCPI] " + _mc)
            except Exception as exc:
                self.log("[呼叫] 仪表呼叫下发失败: %s" % exc)
                return False
            ok, st = gsm_conn_track(scpi, self.log, timeout=15.0, interval=0.5,
                                    tag="[呼叫]")
            if not ok:
                self.log("[呼叫] 未进入 CEST（当前 %s）——业务信道没建起来"
                         % (st or "?"))
            return ok
        ok, st = gsm_connect_flow(cfg, scpi, self.log, cold_start=cold_start,
                                  tag="[呼叫]")
        if not ok:
            self.log("[呼叫] 未进入 CEST（当前 %s）——业务信道没建起来"
                     % (st or "无响应"))
        return ok

    def _wait_ue_ready(self, cfg):
        """开测前等 UE 注册；超时返回 False，由调用方给提示。

        注册是 DUT 自己的事，与仪表初始化无关。把「等」放在开测前，而不是
        让用户重新初始化（重初始化会重建小区 → 板子从头搜网，越等越久）。

        GSM 分两步：先等驻留（SYNC/LUPD/ATT/CONN），再用 ATD112 / 仪表呼叫
        推进到 CEST——只有 CEST 才有业务信道可测 TX/灵敏度，光"在网"不够。
        """
        scpi = self.scpi
        if scpi is None:
            return True
        _gsm = RAT is not None and RAT.key == "GSM"
        try:
            st = (scpi.query(conn_query(), timeout=2.0,
                             expect=RE_PSW) or "").strip()
        except Exception:
            st = ""
        if conn_ready(st):
            return True
        if _gsm:
            # GSM 不会自己进 CEST：先跑一遍建链（没驻留就连同冷启动一起做），
            # 别把 180s 白白花在等一个永远不会出现的 CEST 上。
            _cold = not conn_registered(st)
            self.log("[注册] UE 当前 %s，先%s建业务信道再开测"
                     % (st or "无响应", "冷启动并" if _cold else ""))
            if self._ensure_gsm_call(scpi, cfg, cold_start=_cold):
                self.msg_queue.put(("ue_reg", "CEST"))
                return True
        try:
            timeout = float(cfg.get("ue_reg_wait") or 180)
        except (TypeError, ValueError):
            timeout = 180.0
        timeout = max(0.0, timeout)
        self.log("[注册] UE 尚未注册（%s）：最多等 %.0fs（ue_reg_wait）。"
                 "小区已建立，不用重新初始化。" % (st or "?", timeout))
        self.msg_queue.put(("ue_wait", st or "?"))
        t0 = time.time()
        last_log = t0
        last_try = t0
        while time.time() - t0 < timeout:
            # 等待中点【暂停】/【停止】要能立刻退出，不必等满 ue_reg_wait
            if self._run_stopped():
                raise RunStopped(self._run_stop_mode or "stop")
            time.sleep(1.0)
            try:
                st = (scpi.query(conn_query(), timeout=2.0,
                                 expect=RE_PSW) or "").strip()
            except Exception:
                continue
            if conn_ready(st):
                self.log("[注册] UE 已就绪（%s），等了 %.0fs，开始测量"
                         % (st, time.time() - t0))
                self.msg_queue.put(("ue_reg", st))
                return True
            # GSM：每 30s 重试一次建链（状态回落到 ON 时补冷启动），
            # 而不是只在第一次驻留时试一下就干等到底。
            if _gsm and time.time() - last_try >= 30.0:
                last_try = time.time()
                self.log("[注册] 重试建链（CS=%s，已等 %.0fs）"
                         % (st or "无响应", time.time() - t0))
                if self._ensure_gsm_call(scpi, cfg,
                                         cold_start=not conn_registered(st)):
                    self.log("[注册] 业务信道已建立，等了 %.0fs，开始测量"
                             % (time.time() - t0))
                    self.msg_queue.put(("ue_reg", "CEST"))
                    return True
            if time.time() - last_log >= 15:
                last_log = time.time()
                self.log("[注册] 仍在等待 UE 注册（%s，已等 %.0fs / %.0fs）"
                         % (st or "?", time.time() - t0, timeout))
        return False

    # ---------------- ①-c 暂停 / 停止（测量中） ----------------
    def _run_stopped(self):
        """本轮是否已请求暂停/停止（worker 线程与界面共用这个 Event）。"""
        ev = getattr(self, "_run_stop", None)
        return bool(ev is not None and ev.is_set())

    def _request_run_stop(self, mode):
        """置停止信号。mode = "pause" | "stop"，收尾逻辑据此区别处理。"""
        self._run_stop_mode = mode
        try:
            self._run_stop.set()
        except Exception:
            pass
        for _b in (getattr(self, "btn_pause", None), getattr(self, "btn_stop", None)):
            if _b is not None:
                try:
                    _b.config(state="disabled")
                except Exception:
                    pass
        if mode == "pause":
            try:
                self.btn_pause.config(text="暂停中…")
            except Exception:
                pass
            self._set_status("正在暂停：当前组合测完即停（已完成数据不丢）…")
            self.log("[暂停] 已请求暂停：当前组合测完后停下，断点保留；"
                     "点【开始测量】从暂停点继续（不用重新初始化）")
        else:
            try:
                self.btn_stop.config(text="停止中…")
            except Exception:
                pass
            self._set_status("正在停止：当前组合测完即停…")
            self.log("[停止] 已请求停止本轮：当前组合测完后收尾"
                     "（断点保留 + 导出 partial 报告）")

    def pause_measurement(self):
        """暂停 / 继续（同一个按钮切换）。

        测量中：停在当前组合之后，保留断点与仪表连接；
        已暂停：直接从断点接着测（不弹「是否续测」询问）。
        """
        if self.busy and getattr(self, "_run_stop", None) is not None:
            if not self._run_stopped():
                self._request_run_stop("pause")
            return
        if getattr(self, "_paused", False):
            self.log("[暂停] 点【继续】：从暂停点接着测")
            self.start_measurement()
            return
        messagebox.showinfo("未在测量", "当前没有正在进行的测量。")

    def stop_measurement(self):
        """停止：结束本轮（不是关工具）。已完成数据保存，仪表保持连接。"""
        if not (self.busy and getattr(self, "_run_stop", None) is not None):
            messagebox.showinfo("未在测量", "当前没有正在进行的测量。")
            return
        if self._run_stopped():
            return
        if not messagebox.askyesno(
                "停止本轮测试？",
                "点【是】在当前组合测完后停止本轮。\n\n"
                "已完成的数据会保存：断点保留（以后点【开始测量】可续测），"
                "并额外导出一份 *_partial 报告。\n"
                "仪表与电源保持连接，不用重新初始化。"):
            return
        self._request_run_stop("stop")

    # ---------------- ② 开始测量 ----------------
    def start_measurement(self, resume=None):
        # 点击痕迹（同上）：确认「开始测量」这一下到底有没有进到函数里
        self.log("[点击] 开始测量（busy=%s, initialized=%s, 续测=%s）"
                 % (self.busy, self.initialized, "是" if resume is not None else "否"))
        if self.busy:
            messagebox.showinfo("忙", "上一次测量尚未结束。")
            return
        if not self.initialized:
            messagebox.showwarning("未初始化", "请先点上方【初始化仪表】建立信令连接。")
            return
        try:
            cfg = self._read_cfg()
        except ValueError as exc:
            messagebox.showwarning("输入错误", str(exc))
            return
        except Exception:
            # 非输入类异常（配置结构/驱动表之类）以前会直接抛给 Tk：冻结版没有
            # stderr，用户看到的就是「点了开始测量毫无反应」。这里至少落日志+弹框。
            _tb = traceback.format_exc()
            self.log("[开始测量] 读取配置异常：\n" + _tb)
            messagebox.showerror("开始测量失败",
                                 ("读取配置时出错（已写入日志）：\n%s" % _tb)[-800:])
            return
        # 制式状态兜底：cfg["rat"] 取自界面下拉，RAT 是模块级驱动对象。
        # 断点续测/配置热加载时两者可能不同步：组合表含 PCL（GSM）却拿 LTE 的
        # None 驱动去下发，就会在 measure_worker 里报
        # AttributeError: 'NoneType' object has no attribute 'pcl_command'。
        # 开跑前强制按本轮配置对齐，杜绝这类中断。
        try:
            _cfg_rat = str(cfg.get("rat") or "LTE").strip().upper()
            if ((RAT is None and _cfg_rat != "LTE") or
                    (RAT is not None and RAT.key != _cfg_rat)):
                set_rat(_cfg_rat)
                self.log("[制式] 开跑前按本轮配置对齐为 %s（防止 PCL 组合走错驱动）"
                         % _cfg_rat)
        except Exception as _exc:
            self.log("[制式] 对齐失败：%s" % _exc)
        # 断点续测：手动点【开始测量】时若发现断点，先问一句要不要接着测；
        # 自动续测/暂停后继续都把断点当参数传进来，不再弹询问框。
        # _resume_src 区分续测来源：pause=点【暂停】再【继续】；checkpoint=崩溃/关工具后
        # 重开工具的断点恢复。两者数据链路相同，但日志措辞要分开——否则暂停续跑的日志
        # 会写成「断点续测」「上次断点时间」，看着像工具异常退出过。
        _resume_src = "checkpoint" if resume is not None else ""
        if resume is None:
            _st = read_checkpoint()
            if _st and getattr(self, "_paused", False):
                # 刚从【暂停】恢复：断点就是暂停点，直接接着测，不再问一遍
                self._paused = False
                resume = _st
                _resume_src = "pause"
                _pd = checkpoint_pending_done(_st)
                if str(_st.get("phase") or "") == "rx":
                    self.log("[暂停] 从暂停点继续：TX 指标已全部完成，灵敏度做到 %d/%d，"
                             "从第 %d 个组合继续补灵敏度"
                             % (_st.get("phase_done") or 0, _st["total"],
                                int(_st.get("phase_done") or 0) + 1))
                else:
                    self.log("[暂停] 从暂停点继续：已完成 %d/%d，从第 %d 个组合开始"
                             % (_st["done"], _st["total"],
                                _st["total"] - _pd + 1))
            elif _st:
                resume = self._confirm_resume(_st, cfg)
                if resume is not None:
                    _resume_src = "checkpoint"
        # 续测以断点里的组合表为准（指纹已校验一致，顺序/长度与当前完全相同），
        # 防止 specs 更新或界面微调导致组合表错位、把结果对上错误的信道
        if resume is not None:
            try:
                cfg["combos"] = [tuple(c) for c in resume["combos"]]
            except Exception:
                resume = None
                _resume_src = ""
        # 供 _restore_resume_rows / _measure_worker 里的日志选词用
        self._resume_src = _resume_src if resume is not None else ""
        self.save_settings()
        # 本次运行的创建时间：续测沿用原断点的创建时间，报告里看得出跨了几次
        self._run_created_at = ((resume or {}).get("created_at") or
                                datetime.datetime.now().isoformat(timespec="seconds"))
        self._ckpt_warned = False
        # 续测：明细文件里已有这些行（两段式下可能多于 done 条，因为 RX 段
        # 的明细追加在 TX 段之后），从这里接着追加；从头测则从 0 重建
        self._ckpt_items_written = len((resume or {}).get("items") or [])
        # 同步保存限频状态重置：新的一轮第一个组合就落一份快照
        self._snap_xlsx_ts = None
        self._snap_txt_ts = None
        self._snap_warned_txt = False
        self._snap_warned_xlsx = False
        _start_dt = datetime.datetime.now()   # 开始时间（用于报告末尾显示总耗时）
        # 每轮测试独立日志：与即将导出的结果文件共用同一时间戳（一一匹配）。
        # 前缀跟制式走（LTE_/WCDMA_/GSM_），否则测 GSM 也生成 LTE_xxx.log/xlsx，
        # 事后按文件名分不出制式。整轮固定下来，日志/快照/报告都用它。
        # 首轮 restart 会把启动日志改名到这个文件后继续追加，所以 AT 探测/
        # 初始化记录也在同一文件，不再另产 cmw500_*.log。
        _pfx = rat_file_prefix(cfg.get("rat"))
        self._run_prefix = _pfx
        _base_stamp = _start_dt.strftime("%Y%m%d_%H%M%S")
        _stamp = _base_stamp
        _n = 1
        while (os.path.exists(os.path.join(
                   RESULT_DIR, "%s_%s.xlsx" % (_pfx, _stamp))) or
               os.path.exists(os.path.join(
                   LOG_DIR, "%s_%s.log" % (_pfx, _stamp)))):
            _n += 1
            _stamp = "%s_%02d" % (_base_stamp, _n)
        self.run_stamp = _stamp
        _log_path = os.path.join(LOG_DIR, "%s_%s.log" % (_pfx, _stamp))
        try:
            if self.run_log:
                self.run_log.restart(_log_path)
            else:
                self.run_log = RunLogger(path=_log_path)
            self.log("[日志] 本轮日志: %s" % self.run_log.path)
        except Exception as exc:
            self.run_log = None
            print("本轮日志重建失败:", exc)
        # 清理上一轮/更早遗留的 *_partial（续测每次都换新 stamp，旧快照再也
        # 没人管，会一直堆在 result\ 里）。只删 2 小时前的，避免误删另一个
        # 实例正在写的文件。
        try:
            self._cleanup_orphan_snapshots()
        except Exception:
            pass
        # 新一轮开始：重置暂停/停止信号（每轮独立 Event，上一轮残留的信号
        # 会让本轮一开跑就"已停止"）
        self._run_stop = threading.Event()
        self._run_stop_mode = ""
        self._paused = False
        self.busy = True
        self._set_busy(True)
        # 摘要行追加「本轮测量已锁定」：勾选仍可点，但本轮按这份快照跑
        try:
            self._refresh_band_bw_summary()
        except Exception:
            pass
        self._set_status("测量中 (0/%d)..." % len(cfg["combos"]))
        # 按本次勾选的指标重建结果表列（未勾选的指标列不显示）
        self._rebuild_result_columns(cfg)
        # 清空结果表：每测完一个组合就实时插入一行
        self._clear_result_rows()
        if self.run_log:
            if resume:
                if getattr(self, "_resume_src", "") == "pause":
                    self.run_log.section(
                        "暂停续测：从第 %d/%d 个组合继续（已完成 %d 个）"
                        % (resume["done"] + 1, len(cfg["combos"]), resume["done"]))
                    self.run_log.write("[暂停] 暂停点时间 %s，本次继续时间 %s"
                                       % (resume.get("updated_at") or "?",
                                          datetime.datetime.now().isoformat(
                                              timespec="seconds")))
                else:
                    self.run_log.section(
                        "断点续测：从第 %d/%d 个组合继续（已完成 %d 个）"
                        % (resume["done"] + 1, len(cfg["combos"]), resume["done"]))
                    self.run_log.write("[断点] 上次断点时间 %s，本次运行创建时间 %s"
                                       % (resume.get("updated_at") or "?",
                                          self._run_created_at))
            else:
                self.run_log.section("测试启动（组合数=%d）" % len(cfg["combos"]))
            self.run_log.kv([("仪表地址", link_desc(link_addr(cfg, "cmw"),
                                                    cfg.get("cmw_port"))),
                             ("接收模式", rx_path_label(cfg.get("rx_path"))),
                             ("RF口组合", combo_of_cfg(cfg) or "自定义"),
                             ("RF路径", rx_path_desc(cfg.get("rx_path"), cfg)),
                             ("频段", ",".join(band_label(b) for b in cfg["bands"])),
                             ("频段/各自带宽", band_bws_summary(
                                 cfg["bands"], cfg.get("band_bws") or {})),
                             ("带宽并集", ",".join(bw_label(w) for w in cfg["bws"])),
                             ("扫描模式",
                              "自定义范围" if cfg.get("range_scan")
                              else ("全信道（逐 %s）" % channel_header()
                                    if cfg.get("full_scan")
                                    else ("低/中/高三信道（每段各 3 点，多段按频率低→高）"
                                          if is_gsm_rat() else "低/中/高三信道"))),
                             ("电源启用", cfg["psu_enable"]),
                             ("指标", ",".join(k for k, v in cfg["metrics"].items() if v)),
                             ("信道表", channel_table_source()),
                             ("测速参数", "功率档稳定 %ss / BLER 轮询 %ss / 子帧 %s / "
                                          "电源采样 %s" % (
                                              cfg.get("tpc_settle", "2.5"),
                                              cfg.get("sens_poll", "0.15"),
                                              cfg.get("bler_subframes", "600"),
                                              cfg.get("psu_read_mode", "tx_only")))])
            # RF 路径映射表：每份日志自带三种模式的路由，换口后不用再翻日志反推
            self.run_log.write("[RF口] 三种接收模式的连接器/转换器（FDC 校准口见括号）：")
            for _r in rf_path_rows(cfg):
                self.run_log.write("[RF口] %-7s %-6s 下行 %-32s 上行 %s"
                                   % (_r["mode"], _r["scenario"], _r["down"], _r["up"]))
            skipped = cfg.get("skipped_combos") or []
            if skipped:
                self.run_log.write("[跳过] 该频段不支持此带宽，已跳过: %s" % ", ".join(skipped))
        # 续测：先把断点里已完成的行回填到结果表（表格与状态栏都从断点接着走）。
        # 回填必须在新测量线程启动之前做完，否则新行会插到旧行前面、顺序错乱。
        if resume:
            self._restore_resume_rows(resume, cfg)
        # 测量线程要独占命令通道：先停掉后台注册监视
        self._stop_ue_watch()
        threading.Thread(target=self._measure_worker, args=(cfg, resume), daemon=True).start()

    def _recover_wait_ue(self, scpi, cfg, why=""):
        """切换/附着失败后不立刻终止整轮：小区保持 ON,ADJ，等 UE 自己注册上来。

        真机 2026-11-30 17:18：B8→B34(TDD) 重建后 UE 一直 PSW=ON，旧逻辑
        55s 判死 → 整轮终止；用户手动补 AT*BAND=5 后十几秒 UE 就 ATT，但
        工具已经停了，只能重开（重初始化还会再折腾一次板子）。
        现在改为：判定失败后进入等待窗口（cfg["ue_reg_wait"]，默认 180s），
        每 3s 查一次 PSW、每 15s 写一条进度；注册上就直接继续本组合测量。
        只有等待超时才终止本轮（已完成组合仍由断点/partial 保住）。
        """
        try:
            wait_s = float((cfg or {}).get("ue_reg_wait", 180) or 180)
        except (TypeError, ValueError):
            wait_s = 180.0
        wait_s = max(30.0, min(wait_s, 1800.0))
        self.log("[恢复] %s；小区保持 ON,ADJ，等 UE 注册最多 %.0fs（ue_reg_wait，"
                 "可在 config.json 调整）— 不用重新初始化，注册上会自动继续"
                 % ((why or "UE 未附着").strip().rstrip("。"), wait_s))
        deadline = time.time() + wait_s
        last_log = time.time()
        last_call = 0.0
        while time.time() < deadline:
            # 等 UE 注册是个长等待（默认 180s）：点【暂停】/【停止】必须能立刻
            # 退出，否则用户以为按钮没反应又会去强关工具
            if self._run_stopped():
                raise RunStopped(self._run_stop_mode or "stop")
            try:
                st = scpi.query(conn_query(), timeout=2.0, expect=RE_PSW) or ""
            except Exception:
                st = ""
            now = time.time()
            if conn_ready(st):
                self.log("[恢复] UE 已就绪（%s），继续本组合测量" % st)
                return True
            # GSM：驻留上来不等于可测——换 TCH 信道后 CS 连接会被重配，必须
            # 重新拨号才回 CEST。状态已彻底回落到 ON 时补一次冷启动（模组脱离
            # 服务后不会自己搜 GSM），否则只拨号，省掉 CFUN 那 12s。
            if (RAT is not None and RAT.key == "GSM" and now - last_call >= 20.0):
                last_call = now
                _cold = not conn_registered(st)
                self.log("[恢复] GSM 重建链路（CS=%s，%s）"
                         % (st or "无响应", "冷启动+拨号" if _cold else "直接拨号"))
                if self._ensure_gsm_call(scpi, cfg, cold_start=_cold):
                    self.log("[恢复] 业务信道已建立，继续本组合测量")
                    return True
            if now - last_log >= 15.0:
                last_log = now
                self.log("[恢复] 仍在等待 UE 注册（PSW=%s，剩余 %.0fs）"
                         % ((st or "无响应").strip(), max(0.0, deadline - now)))
            time.sleep(3.0)
        self.log("[恢复] 等待 %.0fs 仍未注册 → 终止本轮（已完成组合已保存，"
                 "重启工具可续测；若需处理模组制式/band，请检查 at_tdd_cmds）" % wait_s)
        return False

    def _measure_worker(self, cfg, resume=None):
        start_idx = int((resume or {}).get("done") or 0)
        # 新一轮测量：清零 AT 熔断（上一轮可能因 AT 口选错被熔断，用户也许已改口
        # 或重插线；不重置会让这一轮从头就不试 AT，白丢恢复能力）
        at_breaker_reset(self.log, "开始新一轮测量")
        # 本轮 AT 口先按探测结果定下来（配置里残留的 COM1 之类发不出 AT 的口
        # 会在这里被换掉），否则中途掉线恢复/GSM 建链全部白等。
        try:
            self._resolve_at_port_for_run(cfg)
        except Exception as _exc:
            self.log("[AT] 开测前确定 AT 口失败（继续测量）：%s" % _exc)
        # 通信连续失败计数清零：上一轮末尾的偶发失败不该计入本轮判定
        scpi_soft_reset()
        # 断点指纹只在这里算一次：每组合重算要对全部组合做 json+sha1
        # （7096 组合约 5~8ms/次），累计是几十秒的纯浪费；cfg 测量期间不变。
        try:
            self._run_fp = resume_fingerprint(cfg)
        except Exception:
            self._run_fp = ""
        try:
            _start_dt = datetime.datetime.now()   # 整体计时（耗时统计）
            # 线程侧再兜一次底：即使调用方没走 start_measurement（自动续测、
            # 初始化后自动开跑等），也按本轮 cfg 对齐驱动。含 PCL 的组合必须
            # 有 GSM 驱动，否则直接给可读错误，不再抛 NoneType.pcl_command。
            try:
                _want_rat = str(cfg.get("rat") or "LTE").strip().upper()
                if ((RAT is None and _want_rat != "LTE") or
                        (RAT is not None and RAT.key != _want_rat)):
                    set_rat(_want_rat)
                    self.log("[制式] 测量线程按本轮配置对齐为 %s" % _want_rat)
                if any(split_combo(c)[4] is not None
                       for c in (cfg.get("combos") or [])):
                    if RAT is None or RAT.key != "GSM":
                        raise ValueError(
                            "本轮组合含 GSM PCL，但当前制式驱动是 %s。"
                            "请把制式切回 GSM 后重新开测（不要在断点界面改变制式）。"
                            % ((RAT.key if RAT is not None else "LTE")))
            except ValueError:
                raise
            except Exception as _exc:
                self.log("[制式] 线程侧对齐检查跳过：%s" % _exc)
            # cfg["metrics"] 是 _merged_rat_metrics() 的合并结果（配置文件要同时
            # 记住 LTE/GSM/WCDMA 各自勾选），但本轮测量只能带当前制式的键：
            # 否则 LTE 轮会多出 GSM 的 power/freq/phase，日志"指标:"行和结果列
            # 都会串制式。这里复制一份过滤后的测量专用 cfg。
            try:
                _valid_keys = set(all_metric_keys_now())
                cfg["metrics"] = {k: bool(v) for k, v in
                                  (cfg.get("metrics") or {}).items()
                                  if k in _valid_keys}
            except Exception as _exc:
                self.log("[指标] 按制式过滤失败（沿用原勾选）：%s" % _exc)
            enabled = {k for k, v in cfg["metrics"].items() if v}
            # 电流/电压/功率默认随电源记录，不再需要单独勾选 current。
            # 纯 RX（只勾 sensitivity）时电源电流与射频判定无关：实测 1581 组合
            # 读了 2031 次 MEAS、占总耗时 0.6%，纯属刷屏 + 白跑电源口往返。
            # 默认 tx_only = 只有带 TX 指标时才逐组合采样；纯 RX 只用开跑前那一次快照。
            _tx_keys_now = set(tx_metric_keys_now())
            _has_tx = bool(enabled & _tx_keys_now)
            _psu_read_mode = str(cfg.get("psu_read_mode") or "tx_only").strip().lower()
            want_current = bool(cfg.get("psu_enable")) and (
                _psu_read_mode == "always"
                or (_psu_read_mode == "tx_only" and _has_tx))
            items = []
            # 同频段同带宽上一信道的灵敏度(RS EPRE)，供下一信道热点续扫
            sens_hotspots = {}
            # 续测：继承断点里已完成的 items 与灵敏度热点缓存 —— items 让最终导出的
            # 是一份完整报告；热点让续测首组合直接落在窗口内，省一次 warmup。
            if resume:
                items = list(resume.get("items") or [])
                for _rec in (resume.get("hotspots") or []):
                    try:
                        _k, _v = _rec
                        sens_hotspots[tuple(_k)] = float(_v)
                    except Exception:
                        continue
                # 两段式续测：phase=="rx" 时 TX 段已全完成，进度看 phase_done
                _is_rx_resume = str(resume.get("phase") or "") == "rx"
                self.log("[%s] 继承已完成 %d 个组合、%d 条热点缓存，从第 %d 个组合%s开始"
                         % ("暂停续测" if getattr(self, "_resume_src", "") == "pause"
                            else "断点续测",
                            len(items), len(sens_hotspots),
                            (int(resume.get("phase_done") or 0) + 1)
                            if _is_rx_resume else (start_idx + 1),
                            "（灵敏度段，TX 指标已完成）" if _is_rx_resume else ""))
            # GSM：PCL 由行改列后，GUI 一行 = 同一信道的多个 PCL。这里维护
            # 「信道 key → 当前聚合行 / 行号」，续测时从断点 items 重建，
            # 后续每测完一个 PCL 只更新对应那一行，不再逐 PCL 追加新行。
            _gsm_pcls_run = gsm_pcl_tags_for_cfg(cfg)[0] if is_gsm_rat() else []
            if is_gsm_rat():
                set_gsm_pcl_context(gsm_pcl_tags_for_cfg(cfg))
            _gsm_disp_wide, _gsm_disp_idx = {}, {}
            for _it in (items if is_gsm_rat() else []):
                _k = gsm_channel_key(_it.get("combo", ""))
                _ww = make_wide_row(
                    _it.get("combo", ""), _it.get("data") or {},
                    metrics=cfg.get("metrics"),
                    psu_enable=bool(cfg.get("psu_enable", True)),
                    power_modes=configured_power_modes(cfg),
                    sens_power_mode=cfg.get("sens_power_mode", "high"),
                    gsm_pcls=_gsm_pcls_run)
                _it["wide"] = _ww
                if _k not in _gsm_disp_wide:
                    _gsm_disp_wide[_k] = list(_ww)
                    _gsm_disp_idx[_k] = len(_gsm_disp_idx) + 1
                else:
                    _gsm_disp_wide[_k] = gsm_merge_wide(_gsm_disp_wide[_k], _ww)
            total = len(cfg["combos"])
            # 异常关闭时的应急导出要用到：直接持有内存里的 items 引用（worker
            # 不停追加，关闭时先 list() 拷贝），比重新读 jsonl 更完整、更快
            self._live_run = {"cfg": cfg, "items": items, "start": _start_dt,
                              "total": total,
                              "stamp": getattr(self, "run_stamp", "") or ""}
            # 初始化仪表时已按某频段/带宽建立小区并注册 UE。以 init 实际建立的
            # (band,bw) 为起点（cell_actual）：同一频段+带宽内换信道走快速重同步
            # 路径；频段或带宽变化则走 try_fast_retune（自带 RMC 重配）。
            # 不能假定 init 带宽=测量首组合带宽——用户可能在 init 后改过勾选，
            # 此时首组合若直接走快速路径会带着旧 RMC（如 N50@1.4MHz）去测 TX，
            # UE 无法被调度上行 → MEV 全 INV/NCAP（真机 180539.log Run1 事故）。
            _cell_actual = getattr(self, "cell_actual", None)
            if _cell_actual and _cell_actual[0] and _cell_actual[1]:
                last_cell = _cell_actual
            else:
                first = cfg["combos"][0] if cfg["combos"] else ("", "", "", -1)
                last_cell = (first[0], first[1])
            # Pmin 档功率未配置时只提醒一次（每个组合都提醒会刷屏）
            _pmin_hint_done = False
            # === 开跑前等 UE 注册 ===
            # 初始化现在只保证「小区 ON,ADJ」，不再要求 UE 已注册（板子冷启动慢）。
            # 需要 UE 的指标在这里统一等（默认 180s，ue_reg_wait 可配）；超时也
            # 只是这一轮不跑，小区仍在，板子注册后直接再点【开始测试】即可。
            if enabled & (_tx_keys_now | {"sensitivity"}):
                if not self._wait_ue_ready(cfg):
                    self.msg_queue.put((
                        "error",
                        "开跑前 UE 仍未注册到小区，本轮未开始（小区一直保持建立）。\n"
                        "不用重新初始化：确认板子已开机/信号足够，注册上来后"
                        "直接再点【开始测试】。\n"
                        "如需等更久，可把 config.json 的 ue_reg_wait 调大（秒）。"))
                    return
            _stopped = ""      # "" = 正常跑完；"pause"/"stop" = 用户中断
            # === TX/RX 两段式（phase_split，仅 LTE）===
            # 同一组合内"先 TX 后灵敏度"会让下一个组合的 TX 撞上 RX 口径残留：
            # 灵敏度段把上行 RMC 换成 N20@LOW、UE 压到 MINPower，回切 TX 时
            # RMC:UL/RBP:UL 在连接态被仪表静默忽略（SYST:ERR? 无错误），实测连测
            # 6 次全 Reliability=3 Overdriven（101252.log 组合 7/12）。
            # 改为「先把所有组合的 TX 测完，再把所有组合的灵敏度测完」，两段
            # 各自等价于实机已验证的"只测 TX"/"只测灵敏度"两轮跑法。
            _split_on = (RAT is None and
                         str(cfg.get("phase_split", "1")).strip().lower()
                         not in ("0", "false", "no", "off", ""))
            _phases, _phase_seq = plan_phase_sequence(
                cfg["combos"], enabled, _tx_keys_now, _split_on)
            # 续测：断点 phase=="rx" 表示 TX 段已全完成、RX 段已做 phase_done 个
            _rx_start = 0
            if resume and str(resume.get("phase") or "") == "rx":
                _rx_start = int(resume.get("phase_done") or 0)
            if len(_phases) > 1:
                self.log("[两段式] TX/RX 分段执行：先测完 %d 个组合的 TX 指标，"
                         "再测完 %d 个组合的灵敏度（避免灵敏度段 RX 口径残留"
                         "导致 TX 输入过驱）" % (total, total))
            _rx_done = _rx_start
            for _ph, idx, combo in _phase_seq:
                _en = (enabled if _ph == "both" else
                       ((enabled & _tx_keys_now) if _ph == "tx"
                        else (enabled & {"sensitivity"})))
                if _ph == "rx":
                    if idx <= _rx_start:
                        continue
                elif idx <= start_idx:
                    continue
                # 暂停/停止：只在**组合边界**生效 —— 上一个组合已完整落盘断点，
                # 停在这里能精确续测；组合内部硬中断会留下半套 SCPI 状态。
                if self._run_stopped():
                    _stopped = self._run_stop_mode or "stop"
                    break
                band, bw, pos, earfcn, pcl = split_combo(combo)
                label = "%s / %s / %s(CH%s)" % (
                    band_label(band) if band else "默认频段",
                    bw_label(bw) if bw else "默认带宽", pos, earfcn)
                if pcl is not None:
                    label += " / PCL%s" % pcl
                self.log("[组合 %d/%d] %s" % (idx, total, label))
                if _ph == "rx":
                    self._set_status("测量中 灵敏度 (%d/%d): %s" % (idx, total, label))
                else:
                    self._set_status("测量中 (%d/%d): %s" % (idx, total, label))

                scpi = self.scpi
                # === 切换保护：切信道/切 STYP 前先把下行电平恢复到强信号 ===
                # 真机 log（cmw500_20261123_094316）证实：上一组合灵敏度扫描
                # 结束后电平停在灵敏度附近（-125 dBm RS EPRE，弱信号），此时
                # 切信道→切 STYP UDCH 会让 UE 掉线，且弱信号下 CALL:PSW:ACT CONN
                # 无法重新附着（PSW:STAT 一直 ON），20s 超时中止整个测量。
                # 故每次切换前先把 RS EPRE 拉回灵敏度起点（强信号），确保 UE
                # 在强信号稳定注册态下完成切换；切换后再从该电平开始扫描。
                # 仅在勾选灵敏度时生效（未勾选时电平始终为初始 rsrp 强信号）。
                if "sensitivity" in _en:
                    try:
                        strong = float(cfg.get("sens_start", -85))
                    except (TypeError, ValueError):
                        strong = -85.0
                    # 按制式取电平命令：GSM=TCH:CSW / WCDMA=CPICH / LTE=RS EPRE。
                    # 旧代码无条件发 LTE 的 RSEPre，GSM 轮次里被仪表回 -141，
                    # 保护实际没做（2026-12-01 17:07 log 组合 1~3 实录）。
                    cmd = dl_level_cmd(cfg, strong)
                    scpi.write(cmd)
                    self.log("[SCPI] " + cmd)
                    self.log("[切换保护] 切信道前把下行电平恢复到强信号 %.1f dBm"
                             "（避免灵敏度附近弱信号切换掉线）" % strong)
                # 换频段/带宽：连接态热改参数（参考工具 18340.log 实证模式：
                # 不重启小区，UE 保持注册，~3-5s）；同频段热切绝不重发 CELL ON
                # （对已 ON 小区重发 ON = 小区整机重启 → 20s 查询黑洞 + UE 掉线，
                # 真机 191624.log 三次带宽切换 50~60s 的根源）。UE 掉线时先试
                # AT CFUN 强制重注册，再回退完整小区重建。
                # 仅换信道（同频段同带宽）走下面的快速重同步路径。
                retuning = bool(band) and (band != last_cell[0] or bw != last_cell[1])
                # TX 诊断上下文：LTE 连接态热切（band/bw 变化）后的首个组合，
                # NCAP 无上行时不能提示"初始化带宽不匹配"（142823.log 组合 91）
                tx_context = "hotswitch" if (retuning and RAT is None) else ""
                # FDD↔TDD 跨双工必须重建小区：duplex 只能在 CELL OFF 后切换，
                # 且 BAND 合法范围随 duplex 变化（手册 p.306），热切必被仪表拒绝。
                # 仅 LTE 有 duplex 概念：WCDMA/GSM 恒 FDD，band_duplex("DCS 1800")
                # 这类名字也取不到值。
                duplex_change = (RAT is None and bool(band) and bool(last_cell[0])
                                 and band_duplex(band) != band_duplex(last_cell[0]))
                if duplex_change and self.log:
                    self.log("[频段快切] FDD↔TDD 跨双工切换 → 强制重建小区"
                             "（duplex 只能在 CELL OFF 后切换）")
                # GSM 任意两 band 优先走 CMW500 连接态 handover：UE 不重新
                # 扫网注册，省掉每次 CELL OFF/ON + CFUN=0→4s→1 + ATD112
                # （25~30s）。1800↔1900 经勾选的 900/850 中转改 Band
                # Indicator（handover 函数内部两段完成）。默认开启
                # （gsm_band_handover=1），任一段失败回退整小区重建。
                _ho_ok = False
                if (retuning and RAT is not None and RAT.key == "GSM"
                        and not duplex_change
                        and str(cfg.get("gsm_band_handover", "1")) == "1"
                        and last_cell[0]):
                    _ho_ok = gsm_band_handover(scpi, cfg, last_cell[0], band,
                                               earfcn, pcl=pcl, log=self.log)
                # 非 handover 路径：WCDMA/GSM 换频段/带宽必须重建小区。
                # 走 try_fast_retune 等于把 LTE 命令打到 GSM 树上（2026-12-01
                # 17:13 实录：GSM 小区被搞成 OFF，CS 一路 OFF 回不来）。
                if (retuning and not _ho_ok and RAT is not None
                        and self.log):
                    self.log("[频段切换] %s 换频段/带宽 → 重建小区（%s 不支持连接态"
                             "热改频段，BAND 代号/路由/BCCH 都要重下）"
                             % (RAT.label, RAT.label))
                if retuning and not _ho_ok and (duplex_change or RAT is not None):
                    try:
                        retune_cell(scpi, cfg, band, bw, earfcn, self.log,
                                    for_tx=(_ph != "rx"))
                    except ScpiError as exc:
                        # 跨双工重建：小区其实已 ON,ADJ，失败只是 UE 没跟上。
                        # 不立刻终止整轮（旧行为），先等 UE 注册再继续本组合。
                        _m = str(exc)
                        if "UE 未重新附着" in _m or "UE 掉线" in _m:
                            if not self._recover_wait_ue(scpi, cfg, _m):
                                raise
                        else:
                            raise
                    # 重建后必须同步 last_cell：否则下一同频段组合仍以旧频段为
                    # 基准判 duplex_change，被重复误判为跨双工、反复重建小区
                    # （134354.log 中 B34 中/高两信道各多花约 10s 的根因）。
                    last_cell = (band, bw)
                    # 同步到实例：不重新初始化直接再点【开始测试】时，下一轮
                    # 必须以小区**当前实际**所在 (band,bw) 为起点。只用 init
                    # 时的旧值会让首组合误判「仅换信道」，漏掉 BAND/BW 重配 →
                    # 在错误频段上改 CHAN，仪器拒绝或产出无效数据。
                    self.cell_actual = (band, bw)
                elif retuning and _ho_ok:
                    # handover 后 CS 连接仍在，后续组合不必再拨号
                    _GSM_CALL_OK_AT[0] = time.time()
                    last_cell = (band, bw)
                    self.cell_actual = (band, bw)
                elif retuning:
                    _hot_ok = try_fast_retune(scpi, cfg, band, bw, earfcn, self.log,
                                              last_cell=last_cell,
                                              for_tx=(_ph != "rx"))
                    if not _hot_ok:
                        # 热切把 UE 弄掉线后，**先重建小区**再考虑 AT：
                        # 真机 143626.log（B1 全带宽）实测顺序反了 —— 旧逻辑先打
                        # AT CFUN=0→1（冷启动约 40s），再回退重建小区，结果 UE
                        # 刚冷启动又被打断，三次附着尝试全部失败、整轮只跑完 6/151。
                        # 重建小区是确定的（关小区→重配→开小区→等 ON,ADJ），
                        # 不会和 UE 的冷启动抢时序。AT 只作为重建后的最后手段。
                        self.log("[切换] 热切后 UE 未回 CEST → 直接重建小区"
                                 "（先重建再考虑 AT：CFUN 冷启动会与重建抢时序）")
                        _bad = ""
                        try:
                            retune_cell(scpi, cfg, band, bw, earfcn, self.log,
                                        for_tx=(_ph != "rx"))
                        except ScpiError as exc:
                            _m = str(exc)
                            if "UE 未重新附着" in _m or "UE 掉线" in _m:
                                _bad = _m
                            else:
                                raise
                        if _bad:
                            _st_at = at_recover_ue(scpi, cfg, self.log)
                            if _st_at:
                                self.log("[切换] 重建后仍未附着 → AT 强制重注册已"
                                         "恢复（%s）" % _st_at)
                                # CFUN=0→1 是 UE 冷启动：功控内环尚未收敛，若紧接着
                                # 下发 MAXPower 就测 TX，开环功率会过冲 → CMW 输入
                                # Overdriven（Rel=3）→ 全 INV（175046.log 实证）。
                                try:
                                    _cold_settle = max(1.0, min(15.0,
                                        float(cfg.get("attach_settle", 2) or 2) * 3))
                                except (TypeError, ValueError):
                                    _cold_settle = 6.0
                                if _cold_settle:
                                    self.log("[AT恢复] CFUN 冷启动后等待 %.1fs 让 UE"
                                             " 功控环路锁定，避免 MAXPower 过冲 Overdriven"
                                             % _cold_settle)
                                    time.sleep(_cold_settle)
                            elif not self._recover_wait_ue(scpi, cfg, _bad):
                                raise ScpiError(_bad)
                    last_cell = (band, bw)
                    # 同上：热切/重建后小区已在新频段，写回实例供下一轮使用
                    self.cell_actual = (band, bw)
                else:
                    if RAT is None:
                        if band:
                            cmd = "CONF:LTE:SIGN:BAND %s" % band
                            scpi.write(cmd); self.log("[SCPI] " + cmd)
                        if bw:
                            cmd = "CONF:LTE:SIGN:CELL:BAND:DL %s" % bw
                            scpi.write(cmd); self.log("[SCPI] " + cmd)
                        if earfcn is not None and int(earfcn) >= 0:
                            cmd = build_channel_cmd(cfg, earfcn)
                            scpi.write(cmd); self.log("[SCPI] " + cmd)
                            _ul = build_ul_chan_cmd(band, earfcn)
                            if _ul:
                                scpi.write(_ul); self.log("[SCPI] " + _ul)
                        # 损耗补偿：统一由 FDC 表按频点插值，这里只写日志核对，
                        # 不再改写 EATT（否则与 FDC 叠加成 2× 补偿）
                        _mhz = earfcn_to_dl_center_mhz(band, earfcn)
                        _loss = lookup_loss_mhz(cfg, _mhz) if _mhz else None
                        if _loss:
                            self.log("[FDC] DL=%.1f MHz → 损耗 %s dB"
                                     "（由 FDC 表补偿，EATT 不再叠加）"
                                     % (_mhz, _fmt_db(_loss)))
                    else:
                        # WCDMA/GSM 同频段同带宽只换信道：参考工具实测只发
                        # CONF:GSM:SIGN:RFS:CHAN:TCH（BCCH 建小区时定一次，
                        # 之后不随业务信道变），绝不重发 BAND/CELL ON。
                        if earfcn is not None and int(earfcn) >= 0:
                            cmd = build_channel_cmd(cfg, earfcn, band, bw)
                            scpi.write(cmd); self.log("[SCPI] " + cmd)
                    # 手册 23.2.3 (p.1681): 切换信道后连接进入
                    # "Signaling in Progress" 重同步，UE 需重新同步才可能被调度
                    # 上行发射。给足重同步时间，避免切完立即测得全 INV。
                    try:
                        chan_settle = max(0.0, min(10.0, float(cfg.get("chan_settle", 1.5))))
                    except (TypeError, ValueError):
                        chan_settle = 1.5
                    if chan_settle:
                        self.log("[重同步] 切换参数后等待 %.1fs 让 UE 在新信道"
                                 "重新同步（切信道会触发 Signaling in Progress）。" % chan_settle)
                        time.sleep(chan_settle)
                    # 配置校验：SYST:ERR? 清错误队列（对齐参考工具），及早发现
                    # -203 option missing 之类的静默配置失败
                    check_scpi_errors(scpi, self.log,
                                      "组合 %d/%d 配置后" % (idx, total))

                need_rf = bool(_en & _tx_keys_now)
                need_ue = need_rf or ("sensitivity" in _en)
                # KEEP 模式补强：同频段同带宽切信道走 else 分支，不经过
                # _apply_cell_params 的 RMC 重配；参考工具 1756.log 每次切
                # 信道后都重发 RMC:UL + RBP:UL（140/500/656 行），否则 UE
                # 虽注册 ATT 却不按 RMC 调度上行 → MEV 全 INV（140933.log）。
                # retuning 路径已由 _apply_cell_params 重发，此处不重复。
                # LTE 专属（RMC/UDCH 调度），WCDMA/GSM 不下发
                if need_rf and band and not retuning and RAT is None:
                    _rb = 6 if bw == "B014" else int(BW_TO_MHZ.get(bw, 10) * 5)
                    # TX 口径用满 RB（36.521-1 §6）；ul_cfg 的 20@11/20@16 属于
                    # §7 灵敏度口径，只在 measure_sensitivity 里用。
                    for _cmd in ul_rmc_ul_cmds(band, bw, full_rb=_rb, for_tx=True):
                        scpi.write(_cmd)
                        self.log("[SCPI] " + _cmd)
                # === 测前复查注册态 ===
                # 每个组合都会重配 BAND/带宽/CHAN:DL，可能使 UE 掉线；
                # 必须确认仍处于注册/连接态才测，杜绝"没注册就测试"。
                if need_ue and not retuning:
                    try:
                        ensure_registered(scpi, self.log, cfg=cfg)
                    except ScpiError as exc:
                        self.log("[中止] 组合 %d/%d 测前 UE 未注册：%s" % (idx, total, exc))
                        # 不给"已注册却不继续"的结局：等 UE 回来继续本组合，
                        # 真正等不到才终止（已完成组合仍由断点/partial 保住）。
                        if not self._recover_wait_ue(scpi, cfg, str(exc)):
                            self.msg_queue.put(("measure_failed", str(exc)))
                            return

                # === 测试场景（TX/RX 公用）===
                # Pmax / Pmin / 自定义 三个复选；勾选 Pmax+Pmin = 旧 both。
                # GSM：功率场景就是 PCL（每个组合自带，自定义 PCL 已展开成组合行）。
                if pcl is not None:
                    run_modes = ["high"]   # GSM 不走 Pmax/Pmin 双档
                else:
                    run_modes = power_scenario_modes(cfg, band, bw)
                    if not run_modes:
                        raise ValueError("频段 %s / 带宽 %s 没有可测的功率场景" % (band, bw))
                # 首个 TX 用第一档测；其余档在灵敏度循环里顺带补测，或走独立补测块
                first_pm = run_modes[0]
                if need_rf:
                    if pcl is not None:
                        if RAT is None or RAT.key != "GSM":
                            raise ValueError(
                                "组合 %d/%d 含 PCL%s，但当前制式驱动不是 GSM"
                                "（%s），不下发 PCL 命令" %
                                (idx, total, pcl,
                                 RAT.key if RAT is not None else "LTE"))
                        _pcmd, _pdesc = RAT.pcl_command(band, pcl)
                        scpi.write(_pcmd)
                        self.log("[SCPI] " + _pcmd)
                        self.log("[场景] 组合 %d/%d：TX 功率 = %s" % (idx, total, _pdesc))
                        _settle = max(0.0, float(cfg.get("tpc_settle", 2.5) or 2.5))
                        if _settle:
                            self.log("[功率] PCL 已下发，等待 %.1fs 稳定后测量" % _settle)
                            time.sleep(_settle)
                    else:
                        self.log("[场景] 组合 %d/%d：TX 功率档=%s（%s）%s" %
                                 (idx, total, power_mode_label(first_pm),
                                  first_pm,
                                  "，多档场景：其余档随后补测" if len(run_modes) > 1 else ""))
                        set_sens_power(scpi, cfg, first_pm, self.log)

                # 两段式：RX 段复用 TX 段已测到的数据（灵敏度结果叠加在同一份 data 上）
                if _ph == "rx" and len(items) >= idx:
                    _prev = (items[idx - 1] or {}).get("data") or {}
                    data = dict(_prev)
                    data.pop("_sens_by_mode", None)
                else:
                    data = {}
                if need_rf:
                    if pcl is not None or RAT is not None:
                        data.update(measure_tx_rat(scpi, cfg, _en, self.log,
                                                   band=band, pcl=pcl,
                                                   power_mode=first_pm))
                    else:
                        # 每次 TX 测量前强制重建「上行可测状态」：只要本轮前面
                        # 跑过灵敏度（RX），仪表就残留 RX 口径（OCNG ON / 下行
                        # 电平扫到 -128 dBm / 功控在 MINPower / 上行 EARFCN 未
                        # 显式设）。3GPP 把 TX(§6) 与 RX(§7) 定义为两套配置，
                        # 混用即会输入过驱（Reliability=3 → 全 INV，090944.log
                        # 组合 7/12 B20/15MHz 实证）。两段式（phase_split）下 TX
                        # 段本来就不碰灵敏度，这一步退化成"进入 TX 段第一组合时
                        # 对齐一次"，几乎零开销；单遍模式仍是每个组合都做。
                        if RAT is None and ("sensitivity" in enabled or tx_context):
                            ensure_tx_meas_ready(
                                scpi, cfg, band, bw, earfcn, first_pm, self.log,
                                ctx="组合 %d/%d TX前" % (idx, total))
                        data.update(measure_tx(scpi, cfg, _en, self.log,
                                               band=band, power_mode=first_pm,
                                               context=tx_context,
                                               bw=bw, earfcn=earfcn))
                        # 热切兜底：B20 10→15MHz 这类场景 UE 仍 PSW=ATT，但新带宽
                        # 上行没建起来，measure_tx 内部三次重试只重发功率+INIT 救不回。
                        # 重建小区让 UE 走完整附着流程后复测一次（冷启同频点 Pmax 成功
                        # 已验证）。只在这一种场景触发，其它组合耗时不受影响。
                        if need_hotswitch_rebuild(tx_context, data):
                            self.log("[TX重建兜底] 组合 %d/%d 热切后 TX 经 %d 次仍全 INV"
                                     "（Rel=%s，NCAP %.0f%%）→ 先按成功路径重配（只 UL RMC），"
                                     "失败再降级重建小区，复测一次"
                                     % (idx, total, data.get("attempts", 1),
                                        data.get("reliability"),
                                        data.get("ncap_ratio", 0.0) * 100))
                            _ok_rebuild = False
                            # 首选：15:48 实证成功的序列——重发 BAND/BW/CHAN + UL RMC，
                            # 刻意不下发 RMC:DL/STYP（B20 15MHz 在这套 DL RMC 重配
                            # 序列下上行调度建不起来）。不关小区，耗时只有 1.5s 同步。
                            try:
                                retune_ul_only(scpi, cfg, band, bw, earfcn, self.log)
                                _ok_rebuild = True
                            except ScpiError as _exc:
                                self.log("[TX重建兜底] 成功路径重配未回网：%s → 降级重建小区"
                                         % _exc)
                            # 降级：原重建流程（CELL OFF→ON + 全套 RMC + 重新附着）
                            if not _ok_rebuild:
                                try:
                                    retune_cell(scpi, cfg, band, bw, earfcn, self.log,
                                                for_tx=(_ph != "rx"))
                                    _ok_rebuild = True
                                except ScpiError as _exc:
                                    _m = str(_exc)
                                    if ("UE 未重新附着" in _m or "UE 掉线" in _m) and \
                                            self._recover_wait_ue(scpi, cfg, _m):
                                        _ok_rebuild = True
                                    else:
                                        self.log("[TX重建兜底] 重建小区失败：%s" % _m)
                            if _ok_rebuild:
                                last_cell = (band, bw)
                                self.cell_actual = (band, bw)
                                # 重建后 RMC 已按新带宽重配，功率目标要重发并等稳定
                                set_sens_power(scpi, cfg, first_pm, self.log)
                                try:
                                    _rs = max(0.0, float(cfg.get("tpc_settle", 2.5) or 2.5))
                                except (TypeError, ValueError):
                                    _rs = 2.5
                                if _rs:
                                    time.sleep(_rs)
                                _again = measure_tx(scpi, cfg, _en, self.log,
                                                    band=band, power_mode=first_pm,
                                                    context="hotswitch_rebuilt",
                                                    bw=bw, earfcn=earfcn)
                                _tries_before = data.get("attempts", 1)
                                data.update(_again)
                                # update 会把 attempts 覆盖成复测的次数，这里累加回
                                # 两段总次数，让中止提示里的「经 N 次」不失真。
                                data["attempts"] = (_tries_before +
                                                    _again.get("attempts", 1))
                                data["tx_rebuilt_retry"] = True
                                if data.get("valid"):
                                    self.log("[TX重建兜底] 组合 %d/%d 重建后复测正常"
                                             "（Rel=%s），本组合继续" %
                                             (idx, total, data.get("reliability")))
                                else:
                                    self.log("[TX重建兜底] 组合 %d/%d 重建后仍无效"
                                             "（Rel=%s），按失败处理" %
                                             (idx, total, data.get("reliability")))
                                    data["diagnosis"] = (
                                        "热切后 TX 全 INV，已按成功路径重配"
                                        "（只 UL RMC，不下发 RMC:DL）"
                                        "及/或重建小区、重发功率后复测仍无效。\n" +
                                        (data.get("diagnosis") or ""))
                    # === GSM handover 兜底：上行无效先诊断，再改走重建重试 ===
                    # 实测（2026-12-08 11:19）：PCS1900 handover 后 CS=CEST，
                    # 但 UE 不在 1900 上发射（Reliability=4 欠载）。先回读仪表
                    # 状态（band/BCCH/TCH/BINDicator）留证，再改走「重建小区 +
                    # 900 中转改 indicator + UE 重新注册」重测本组合。
                    if (not data.get("valid", True) and is_gsm_rat()):
                        gsm_band_readback(scpi, self.log, tag="（上行无效时）")
                        if (_ho_ok and
                                str(cfg.get("gsm_tx_invalid_rebuild", "1")) == "1"):
                            self.log("[频段快切] handover 建立的连接上行无效 → "
                                     "改走「重建小区 + 中转频段改 Band Indicator」"
                                     "后重试本组合")
                            if gsm_rebuild_with_transit(scpi, cfg, band, bw,
                                                        earfcn, pcl=pcl,
                                                        log=self.log):
                                data.update(measure_tx_rat(
                                    scpi, cfg, _en, self.log, band=band,
                                    pcl=pcl, power_mode=first_pm))
                                if data.get("valid", True):
                                    self.log("[频段快切] 重建后重测本组合成功，"
                                             "继续本轮")
                                    last_cell = (band, bw)
                                    self.cell_actual = (band, bw)
                    # 按档保存 TX 原始数据（high/low 同时留旧键，兼容老报告）。
                    # 同时存有效性与诊断：失败档在报告里显式标"无效"，不再留空
                    # 让人误当合格值（154804.log CH6225 Pmin 档就是空的）。
                    data.setdefault("_tx_by_mode", {})[first_pm] = {
                        "mod_avg": data.get("mod_avg") or [],
                        "aclr": data.get("aclr") or [],
                        "valid": data.get("valid", True),
                        "reliability": data.get("reliability"),
                        "ncap_ratio": data.get("ncap_ratio", 0.0),
                        "diagnosis": data.get("diagnosis", ""),
                    }
                    if first_pm == "low":
                        data["mod_avg_low"] = data.get("mod_avg") or []
                        data["aclr_low"] = data.get("aclr") or []
                    # === 快失败：首个射频组合结果全 INV → UE 未发射，立即中止 ===
                    # 已注册却仍全 INV，说明 UE 没在上行发射；继续跑剩余组合
                    # 只会得到一堆无效值并导出误导性空报告，故立即停止、不导出。
                    if not data.get("valid", True):
                        diag = data.get("diagnosis") or \
                            diagnose_reliability(data.get("reliability"), cfg)
                        self.log("[中止] 组合 %d/%d 的 CMW 上行测量结果经 %d 次仍全部"
                                 "无效（INV/NAV）。Reliability=%s：%s\n%s" %
                                 (idx, total, data.get("attempts", 1),
                                  data.get("reliability"), data.get("reliability_text", ""), diag))
                        # 已测好的组合必须先落盘再走：旧实现直接 return，整轮白测
                        # （2026-12-04 133751.log 12 个组合测完 6 个就中止，一个报告
                        # 都没出）。partial 报告带"测量中止"标注，不会冒充完整数据。
                        _kept = merge_phase_items(items, total)
                        if _kept:
                            self.log("[中止] 已完成的 %d/%d 个组合先导出 partial 报告，"
                                     "避免整轮白测" % (len(_kept), total))
                            try:
                                self._export_partial(_kept, _start_dt, cfg,
                                                     RunStopped("stop", "上行测量中止"))
                            except Exception as _e:
                                self.log("[导出] 中止前 partial 导出失败：%s"
                                         % type(_e).__name__)
                        self.msg_queue.put(("measure_failed",
                            "组合 %d/%d：UE 已处于注册态(ATT)，但 CMW 上行测量经 %d 次"
                            "仍全部返回无效值。\n\n"
                            "Reliability 指示 = %s：%s\n\n%s\n\n"
                            "已中止；已完成 %d/%d 个组合已导出为 partial 报告。" %
                            (idx, total, data.get("attempts", 1),
                             data.get("reliability"), data.get("reliability_text", ""),
                             diag, len(_kept), total)))
                        return
                # RX 段（只测灵敏度）不采 Pmax 功耗：此刻 UE 并不在满功率发射态，
                # 采到的值会把 TX 段已存好的 psu_high 覆盖成误导性读数。
                if (_ph != "rx") and want_current and self.psu:
                    try:
                        # 旧实现紧挨着拍两次快照（idle + snap），实测两值完全一致
                        # （间隔 <0.1s，UE 发射状态不会变），合并为一次，省 6 行/组合
                        snap = read_psu_snapshot(self.psu, cfg, self.log,
                                                 on_reconnect=self._psu_mark_connected)
                        if snap:
                            snap.setdefault("idle_current", snap.get("current"))
                            # 循环前快照：UE 处于满功率发射（TX 指标刚测完），
                            # 记作 Pmax 档电流。low/both 模式还需要 Pmin 档电流，
                            # 在 low 档灵敏度测完后再采一次（见循环内）。
                            # 注意用独立变量名：这段的 mode 原来直接覆盖了上面的
                            # 测试场景 mode（power_scenario），一旦两个键不再同步，
                            # 下面两处 `mode == "both"` 判断会静默失效（Pmin 档
                            # TX 不再补测），排查起来极隐蔽。
                            if len(run_modes) > 1:
                                data["psu_high"] = snap
                                data["psu"] = snap
                                if "low" in run_modes:
                                    data["psu_low"] = None  # 待 low 档后采
                            elif first_pm == "low":
                                # 循环前先存一份作为兜底（low 档是循环内唯一档），
                                # low 档后采到 psu_low 会覆盖掉
                                data["psu"] = snap
                                data["psu_low"] = snap  # 兜底：low 档后重采前先用这份
                            else:
                                data["psu_high"] = snap
                                data["psu"] = snap
                        else:
                            # 快照失败：read_psu_snapshot 内部已带断线自动重连
                            #（30s 节流）。这里不再永久丢弃 psu 对象——电源恢复后
                            # 下一组合自动续采（2026-12-01 971 组合长跑后 736 行
                            # 电源列空就是旧实现永久放弃导致）。本组合该列留空。
                            self.log("[电源连接] ⚠️ 本组合功耗快照失败（含自动重连尝试），"
                                     "下一组合继续重试；射频指标不受影响")
                    except Exception as e:
                        # 同上：不永久丢弃 psu 对象，下一组合经 read_psu_snapshot
                        # 内部重连继续尝试
                        self.log("[电源连接] ⚠️ 运行中异常：%s — 本组合功耗跳过，"
                                 "下一组合继续重试" % type(e).__name__)
                if "sensitivity" in _en:
                    # 按复选的功率档逐档测量；每档独立热点续扫，结果各占一列。
                    for pm in run_modes:
                        # 热点缓存按接收路径隔离：PRX/DRX/双流各走自己的口径，
                        # 不能共用同一 (band,bw,pm) 的实测值（否则串档）。
                        hkey = (band, bw, pm, cfg.get("rx_path", "prx"))
                        hot = sens_hotspots.get(hkey)
                        # 同档热点 = 本功率档刚测过上一个信道，UE 已在该档稳定，
                        # 可跳过 warmup（真机日志统计：同档热点续扫占 99.8%，
                        # 理论种子只出现在每个 (band,bw) 的首信道）。
                        # 曾试过「Pmin 借 Pmax 实测值作种子」，实测收益≈0
                        # （low 档同档热点覆盖 99.8%，理论种子仅 3 次/12.9h），
                        # 且若 Pmin 比 Pmax 差超 ±3dB 会缩窄窗口漏拐点，故不做。
                        seed = None if hot is not None else refsens_epre_for(band, bw)
                        self.log("[灵敏度] 组合 %d/%d 功率档=%s（%s）" %
                                 (idx, total, power_mode_label(pm), pm))
                        try:
                            sens = measure_sensitivity(scpi, cfg, _en, self.log,
                                                       band=band, bw=bw, hotspot=hot,
                                                       theory_seed=seed, power_mode=pm,
                                                       force_warmup=hot is None)
                        except ScpiError as exc:
                            self.log("[中止] 组合 %d/%d 功率档=%s 灵敏度后 UE 恢复失败：%s" %
                                     (idx, total, pm, exc))
                            self.msg_queue.put(("measure_failed", str(exc)))
                            return
                        if not sens:
                            # 【空值重扫】该档一点数据都没拿到。真机 173610/175534.log
                            # 共 18 例，**全部落在 Pmax 档**：组合第一档，EBLer 首点
                            # 返回 19,INV,... 无统计块，同一电平重测一次仍 INV，扫描
                            # 以「无有效强边界可定界」直接 break，这一档永久空值
                            # （Excel 里表现为 Sens@Pmax 橙色，Pmin 正常）。
                            # 收尾阶段已把 RS EPRE 拉回强信号、UE 也已重附着，此时
                            # 丢掉整档数据没有道理 —— 确认 UE 在线后从头重扫一次；
                            # 仍失败才保留空值。
                            self.log("[灵敏度重试] 组合 %d/%d 功率档=%s 本次无有效数据"
                                     "（首点无统计块/UE 掉线）→ 确认 UE 在线后重扫一次"
                                     % (idx, total, pm))
                            _ue_ok = True
                            try:
                                ensure_registered(scpi, self.log, cfg=cfg)
                            except ScpiError as _re:
                                _rs = at_recover_ue(scpi, cfg, self.log)
                                if not _rs:
                                    # 第三级兜底：AT 不可用/无效时重建小区。真机
                                    # 18:46 那轮 AT 口配成 COM1，6 次 AT 恢复全部
                                    # 落空，而这些档本来重建小区就能救回来 ——
                                    # 「等 UE 回来 + 重建小区后重扫」才算真正兜住。
                                    if band and bw:
                                        self.log("[灵敏度重试] AT 恢复未生效（%s）"
                                                 "→ 重建小区 %s/%s 后再重扫"
                                                 % (_re, band_label(band), bw_label(bw)))
                                        _ue_ok = False
                                        _cell_switched = False
                                        try:
                                            retune_cell(scpi, cfg, band, bw, earfcn,
                                                        self.log, for_tx=(_ph != "rx"))
                                            _cell_switched = True
                                            _ue_ok = True
                                        except ScpiError as _rte:
                                            _m = str(_rte)
                                            if "UE 未重新附着" in _m or "UE 掉线" in _m:
                                                # 小区已按新参数 ON,ADJ，只是 UE 没跟上：
                                                # 先等注册，再决定是否放弃本档
                                                _cell_switched = True
                                                _ue_ok = self._recover_wait_ue(
                                                    scpi, cfg, _m)
                                            if not _ue_ok:
                                                self.log("[灵敏度重试] 重建小区后 UE 仍未"
                                                         "注册（%s），跳过重扫，保留空值"
                                                         % _m)
                                        if _cell_switched:
                                            # 小区已经切过去了：同步基准，否则下一个
                                            # 组合会按旧 (band,bw) 误判「仅换信道」
                                            last_cell = (band, bw)
                                            self.cell_actual = (band, bw)
                                    else:
                                        _ue_ok = False
                                        self.log("[灵敏度重试] UE 未能恢复（%s）且无明确"
                                                 "频段/带宽可重建，跳过重扫，保留空值"
                                                 % _re)
                            if _ue_ok:
                                # 重扫前先确保是连接态：只有 ATT 时 EBLer 拿不到块，
                                # 直接重扫等于白跑一趟（已 CEST 则零开销返回）
                                ensure_connected(scpi, self.log, timeout=8.0)
                                try:
                                    sens = measure_sensitivity(
                                        scpi, cfg, _en, self.log,
                                        band=band, bw=bw, hotspot=None,
                                        theory_seed=refsens_epre_for(band, bw),
                                        power_mode=pm, force_warmup=True)
                                except ScpiError as _re:
                                    # 链路已断（对端关闭/连续查询失败）：这不是
                                    # 「这一档没测到」，继续往下跑只会把本组合记成
                                    # 已完成（灵敏度空值）再空耗下一个组合，必须终止
                                    if isinstance(_re, ScpiDisconnected):
                                        raise
                                    self.log("[灵敏度重试] 重扫异常：%s" % _re)
                                    sens = None
                                if sens:
                                    self.log("[灵敏度重试] 重扫成功（该档数据已补齐）")
                                else:
                                    self.log("[灵敏度重试] 重扫仍无有效数据，"
                                             "保留空值（Excel 橙色，需人工复核）")
                        if sens:
                            # pm=="high" 永远写入 data["sensitivity"]（大功率列），
                            # pm=="low"  永远写入 data["sensitivity_low"]（小功率列）。
                            # 下游 make_wide_row 按 sens_power_mode 决定取哪一列显示：
                            #   high only → 只取 sensitivity
                            #   low  only → 只取 sensitivity_low
                            #   both      → 两列都取
                            data.setdefault("_sens_by_mode", {})[pm] = sens
                            if pm == "high":
                                data["sensitivity"] = sens
                            elif pm == "low":
                                data["sensitivity_low"] = sens
                            if sens.get("result_epre") is not None:
                                sens_hotspots[hkey] = sens["result_epre"]
                                self.log("[灵敏度扫描] 热点缓存 %s/%s[%s][%s] = %.1f dBm RS EPRE，"
                                         "供同频段下一信道续扫" %
                                         (band_label(band), bw_label(bw), pm,
                                          cfg.get("rx_path", "prx"),
                                          sens["result_epre"]))
                        # low/both 模式下，low 档灵敏度测完后再采一次 PSU，
                        # 记作 Pmin 档电流（循环前快照是 Pmax 档电流）
                        if pm != first_pm and want_current and self.psu:
                            try:
                                _psu_low = read_psu_snapshot(
                                    self.psu, cfg, self.log,
                                    on_reconnect=self._psu_mark_connected)
                                if _psu_low:
                                    if data.get("psu_high") and data["psu_high"].get("idle_current"):
                                        _psu_low["idle_current"] = data["psu_high"]["idle_current"]
                                    data.setdefault("_psu_by_mode", {})[pm] = _psu_low
                                    if pm == "low":
                                        data["psu_low"] = _psu_low
                            except Exception:
                                pass
                        # low/both 模式下，low 档灵敏度测完 UE 仍处于 CLOop 功率态，
                        # 重测一次 TX 指标（maxpower/ACLR/EVM/freqerr），存为 low 档结果。
                        # 这样 make_wide_row 可按 RX 功率档取对应档的 TX 指标值。
                        # both 场景才需要补测 Pmin 档 TX；单 Pmin 场景首个 TX
                        # 已在该档测过，避免重复测量（见上方 first_pm）。
                        if need_rf and pm != first_pm:
                            try:
                                # low 档弱信号扫描可能把 UE 探掉线：重测 TX 前必须确认
                                # 已注册，掉线则先重附着，避免 3 次 Underdriven 空耗重试。
                                try:
                                    _st_low = scpi.query(conn_query(), timeout=2.0, expect=RE_PSW)
                                except Exception:
                                    _st_low = ""
                                if not conn_ready(_st_low):
                                    self.log("[功率重测] UE 未注册（%s），先重附着再测 TX" % _st_low)
                                    # 方案 A：同样启用硬掉线快速升级（重建小区后 RMC
                                    # 满 RB + 强信号正好满足随后的 TX 测量）
                                    reconnect_after_styp(
                                        scpi, self.log, cfg=cfg,
                                        retune_ctx={"band": band, "bw": bw, "earfcn": earfcn})
                                self.log("[功率重测] 组合 %d/%d：%s 档灵敏度测完，"
                                         "UE 已在该功率态，重测 TX 指标" %
                                         (idx, total, power_mode_label(pm)))
                                if RAT is None:
                                    # Pmin 灵敏度扫完立刻补测 TX，是第二个 RX→TX
                                    # 回切点（154804.log 组合 1 恢复后仅 1s 就 FETCh
                                    # → 三次全 INV）。同样先重建上行可测状态再测。
                                    ensure_tx_meas_ready(
                                        scpi, cfg, band, bw, earfcn, pm, self.log,
                                        ctx="组合 %d/%d 功率重测前" % (idx, total))
                                    _low_meas = measure_tx(
                                        scpi, cfg, _en, self.log,
                                        band=band, power_mode=pm,
                                        context="rmc_restore",
                                        bw=bw, earfcn=earfcn)
                                else:
                                    _low_meas = measure_tx_rat(
                                        scpi, cfg, _en, self.log,
                                        band=band, pcl=pcl, power_mode=pm)
                                if _low_meas:
                                    data.setdefault("_tx_by_mode", {})[pm] = {
                                        "mod_avg": _low_meas.get("mod_avg") or [],
                                        "aclr": _low_meas.get("aclr") or [],
                                        "valid": _low_meas.get("valid", True),
                                        "reliability": _low_meas.get("reliability"),
                                        "ncap_ratio": _low_meas.get("ncap_ratio", 0.0),
                                        "diagnosis": _low_meas.get("diagnosis", ""),
                                    }
                                    if not _low_meas.get("valid", True):
                                        self.log("[功率重测] ⚠️ %s 档 TX 结果无效"
                                                 "（Reliability=%s：%s），报告中该列标"
                                                 "「无效」" %
                                                 (power_mode_label(pm),
                                                  _low_meas.get("reliability"),
                                                  _low_meas.get("diagnosis", "")))
                                    if pm == "low":
                                        if _low_meas.get("mod_avg"):
                                            data["mod_avg_low"] = _low_meas["mod_avg"]
                                        if _low_meas.get("aclr"):
                                            data["aclr_low"] = _low_meas["aclr"]
                            except ScpiDisconnected:
                                # 链路已断：本组合的 Pmin 档数据不可能再测到，
                                # 若吞掉就会把半套数据当"已完成"落进断点
                                raise
                            except Exception:
                                pass  # low 档重测失败不影响 high 档已有结果
                        # 切到下一功率档前，把电平拉回强信号，避免弱信号切档掉线
                        if pm != run_modes[-1]:
                            try:
                                _strong = float(cfg.get("sens_start", -85))
                            except (TypeError, ValueError):
                                _strong = -85.0
                            _cmd = dl_level_cmd(cfg, _strong)
                            scpi.write(_cmd)
                            self.log("[SCPI] " + _cmd)
                            self.log("[切换保护] 切功率档前把下行电平恢复到强信号 %.1f dBm"
                                     "（避免灵敏度附近弱信号切换掉线）" % _strong)
                # === both 场景：Pmin 档 TX 补测（与灵敏度解耦）===
                # 原先 Pmin 档 TX 只在「勾选灵敏度」时顺带补测（在 low 档灵敏度
                # 之后，省一次功率切换）。只勾 TX 指标时就没有这一步，@Pmin 列
                # 只能拿到 Pmax 的重复值 —— 171835.log 里 Power 两列都是 21.92
                # 就是这么来的。这里补一条独立路径：只要 both 场景 + 需要 TX +
                # Pmin 档数据缺失，就在强信号下切到 Pmin 档单独测一遍。
                for _pm_extra in run_modes[1:]:
                    if not need_rf or (data.get("_tx_by_mode") or {}).get(_pm_extra):
                        continue
                    self.log("[功率重测] 组合 %d/%d：%s 档 TX 指标单独补测" %
                             (idx, total, power_mode_label(_pm_extra)))
                    try:
                        # 提示放在下发命令之前，日志顺序才符合因果（否则会晚 4s 才出现）
                        if (_pm_extra == "low" and not _pmin_hint_done
                                and not (cfg.get("sens_low_power") or "").strip()):
                            _pmin_hint_done = True
                            self.log("[功率重测] ⚠️ Pmin 档未指定功率 → 用 MINPower"
                                     "（UE 最小发射功率，可能低到 -45dBm 量级），CMW 有可能报"
                                     " Underdriven；若要测得到，请在「② 测试场景」的 Pmin "
                                     "输入框填一个可测功率（如 -40）。本提示每次运行只出现一次。")
                        set_sens_power(scpi, cfg, _pm_extra, self.log)
                        # 弱功率档下 UE 可能已掉线：先复查注册，掉线先重附着
                        try:
                            _st_low2 = scpi.query(conn_query(), timeout=2.0,
                                                  expect=RE_PSW)
                        except Exception:
                            _st_low2 = ""
                        if not conn_ready(_st_low2):
                            self.log("[功率重测] UE 未注册（%s），先重附着再测 %s 档 TX" %
                                     (_st_low2, power_mode_label(_pm_extra)))
                            reconnect_after_styp(
                                scpi, self.log, cfg=cfg,
                                retune_ctx={"band": band, "bw": bw, "earfcn": earfcn})
                        if RAT is not None:
                            _low_meas = measure_tx_rat(
                                scpi, cfg, _en, self.log, band=band, pcl=pcl,
                                power_mode=_pm_extra)
                        else:
                            _low_meas = measure_tx(
                                scpi, cfg, _en, self.log,
                                band=band, power_mode=_pm_extra,
                                context="rmc_restore")
                        if _low_meas:
                            data.setdefault("_tx_by_mode", {})[_pm_extra] = {
                                "mod_avg": _low_meas.get("mod_avg") or [],
                                "aclr": _low_meas.get("aclr") or [],
                                "valid": _low_meas.get("valid", True),
                                "reliability": _low_meas.get("reliability"),
                                "ncap_ratio": _low_meas.get("ncap_ratio", 0.0),
                                "diagnosis": _low_meas.get("diagnosis", ""),
                            }
                            if _pm_extra == "low":
                                if _low_meas.get("mod_avg"):
                                    data["mod_avg_low"] = _low_meas["mod_avg"]
                                if _low_meas.get("aclr"):
                                    data["aclr_low"] = _low_meas["aclr"]
                            if not _low_meas.get("valid", True):
                                self.log("[功率重测] ⚠️ %s 档 TX 结果无效"
                                         "（Reliability=%s：%s），报告中该列标「无效」" %
                                         (power_mode_label(_pm_extra),
                                          _low_meas.get("reliability"),
                                          _low_meas.get("diagnosis", "")))
                        # 该档电流：此刻 UE 正处于对应功率发射态，采一次作数
                        if want_current and self.psu:
                            try:
                                _psu_low2 = read_psu_snapshot(
                                    self.psu, cfg, self.log,
                                    on_reconnect=self._psu_mark_connected)
                                if _psu_low2:
                                    if data.get("psu_high") and \
                                            data["psu_high"].get("idle_current"):
                                        _psu_low2["idle_current"] = \
                                            data["psu_high"]["idle_current"]
                                    data.setdefault("_psu_by_mode", {})[_pm_extra] = _psu_low2
                                    if _pm_extra == "low":
                                        data["psu_low"] = _psu_low2
                            except Exception:
                                pass
                    except ScpiDisconnected:
                        raise
                    except Exception as exc:
                        self.log("[功率重测] ⚠️ %s 档 TX 补测失败：%s，该列留空" %
                                 (power_mode_label(_pm_extra), exc))
                data["raw"] = data.get("raw", {})

                data["combo"] = label
                lim = {
                    "evm_lim": cfg["evm_lim"], "aclr_lim": cfg["aclr_lim"],
                    "freq_lim": cfg["freq_lim"], "sens_lim": cfg["sens_lim"],
                }
                rows = make_rows(data, lim)
                wide = make_wide_row(label, data, lim, metrics=cfg["metrics"],
                                     sens_power_mode=cfg.get("sens_power_mode", "high"),
                                     power_modes=run_modes,
                                     psu_enable=bool(cfg.get("psu_enable", True)),
                                     gsm_pcls=(_gsm_pcls_run if is_gsm_rat()
                                               else None))
                items.append({"combo": label, "data": data, "rows": rows, "wide": wide})
                # 断点：每测完一个组合立即落盘（原子写）。这一行是"关窗口/掉电/
                # 崩溃都不丢进度"的关键——13 小时那次的教训就是只在收尾导出。
                # 两段式：RX 段把 done 固定成 total（TX 段已全完成），进度记在
                # phase_done，续测时才知道灵敏度做到了第几个组合。
                if _ph == "rx":
                    _rx_done = idx
                    self._save_run_checkpoint(cfg, total, total, items, sens_hotspots,
                                              phase="rx", phase_done=_rx_done)
                else:
                    self._save_run_checkpoint(cfg, idx, total, items, sens_hotspots,
                                              phase="tx", phase_done=0)
                # 同步保存：让已完成的结果随时能打开查看，不必等整轮跑完
                # （txt 按 partial_txt_every/partial_txt_interval 限频；
                #   xlsx 按 partial_every / partial_interval 限频）
                self._write_snapshot(cfg, merge_phase_items(items, total), _start_dt)

                # --- 实时显示：GSM 同一信道只占一行，多 PCL 更新同一行 ---
                if is_gsm_rat():
                    _k = gsm_channel_key(label)
                    if _k in _gsm_disp_wide:
                        _gsm_disp_wide[_k] = gsm_merge_wide(_gsm_disp_wide[_k], wide)
                        _row_vals = list(_gsm_disp_wide[_k])
                        _row_kind, _row_payload = "row_set", (
                            _gsm_disp_idx[_k], _row_vals[:self.wide_col_count])
                    else:
                        _gsm_disp_wide[_k] = list(wide)
                        _gsm_disp_idx[_k] = len(_gsm_disp_idx) + 1
                        _row_vals = list(wide)
                        _row_kind, _row_payload = "row", (
                            _row_vals[:self.wide_col_count],)
                else:
                    _row_kind, _row_payload = (
                        ("row_set", (idx, wide[:self.wide_col_count]))
                        if _ph == "rx"
                        else ("row", (wide[:self.wide_col_count],)))
                # 每列独立 FAIL 判定（单元格级标红，不再整行标红）
                try:
                    _fail_flags = _build_fail_flags(
                        _row_vals[:self.wide_col_count] if is_gsm_rat()
                        else wide[:self.wide_col_count],
                        label, cfg, power_modes=run_modes,
                        gsm_pcls=(_gsm_pcls_run if is_gsm_rat() else None))
                except Exception:
                    _fail_flags = [False] * self.wide_col_count
                if _row_kind == "row_set":
                    self.msg_queue.put(("row_set", _row_payload + (_fail_flags,)))
                else:
                    self.msg_queue.put(("row", _row_payload + (_fail_flags,)))

            # === 用户点【暂停】/【停止】：按中断收尾，不导出正式报告 ===
            if _stopped:
                self._finish_stopped(merge_phase_items(items, total),
                                     _start_dt, cfg, total, _stopped)
                return
            # 汇总有效性：若勾选了 CMW 射频指标却全部无效 → UE 未注册/未发射
            _merged_items = merge_phase_items(items, total)
            rf_enabled = bool(enabled & _tx_keys_now)
            any_valid = any((it["data"].get("valid", True)) for it in _merged_items)
            all_invalid = bool(rf_enabled and _merged_items and not any_valid)
            if all_invalid:
                self.log("[失败] 全部 %d 个组合的 CMW 测量结果无效（INV/NAV）。"
                         "UE 未注册或未在上行发射，本次数据不可用。" % len(_merged_items))
            _end_dt = datetime.datetime.now()
            _secs = (_end_dt - _start_dt).total_seconds()
            result = {
                "time": _end_dt.isoformat(timespec="seconds"),
                "start_time": _start_dt.isoformat(timespec="seconds"),
                "end_time": _end_dt.isoformat(timespec="seconds"),
                "elapsed_sec": round(_secs, 1),
                "elapsed_str": _fmt_elapsed(_secs),
                "cfg": cfg, "items": _merged_items, "all_invalid": all_invalid,
            }
            if resume:
                # 报告里留痕：这一份是「上次测到 X 后继续」合并出来的
                result["resumed"] = {
                    "from_done": start_idx,
                    "prev_stamp": resume.get("stamp") or "",
                    "prev_updated_at": resume.get("updated_at") or "",
                }
            os.makedirs(RESULT_DIR, exist_ok=True)
            # 与 start_measurement 重建的日志文件共用时间戳与前缀，保证一一匹配
            stamp = getattr(self, "run_stamp", None) or \
                    datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            _pfx = getattr(self, "_run_prefix", "") or rat_file_prefix(cfg.get("rat"))
            xlsx = os.path.join(RESULT_DIR, "%s_%s.xlsx" % (_pfx, stamp))
            txt = os.path.join(RESULT_DIR, "%s_%s.txt" % (_pfx, stamp))
            ok, err = export_results(result, xlsx, txt)
            result["export"] = {"xlsx": xlsx, "txt": txt, "ok": ok, "err": err}
            # 导出成功 → 本轮结束，断点作废；导出失败则保留断点（done==total），
            # 下次启动仍可"续测"一次把这份数据重新导出，不会重复测量。
            if ok:
                clear_checkpoint()
                self._cleanup_snapshots()   # 正式报告已出，过程中的快照不再需要
                self.log("[断点] 本轮已全部完成并导出，断点已清除")
            else:
                self.log("[断点] ⚠️ 导出失败，断点保留：重启工具后可再跑一次重新导出")
            self.msg_queue.put(("result", result))
        except RunStopped as _rs:
            # 在长等待里（等 UE 注册、切频段后重附着）点了暂停/停止：这不是故障，
            # 走同一条中断收尾，绝不能弹 traceback 让人以为工具崩了。
            try:
                self._finish_stopped(
                    merge_phase_items(locals().get("items") or [],
                                      locals().get("total") or 0),
                    locals().get("_start_dt"),
                    locals().get("cfg") or {},
                    locals().get("total") or 0,
                    _rs.mode or "stop")
            except Exception as _e:
                self.log("[中断] 收尾失败：%s" % _e)
        except Exception as exc:
            tb = traceback.format_exc()
            # 真机事故（LTE_20261126_195411）：连续跑 13.4 小时、完成 1629/7096
            # 个组合后，一次瞬时 STAT? 超时把整轮打断；而导出只在正常收尾执行，
            # 于是 13 小时的数据一个文件都没留下。这里补一条应急导出，把已经测完
            # 的组合存成 *_partial.xlsx / .txt，宁可带"中途中断"标记也不丢数据。
            try:
                _done_items = merge_phase_items(locals().get("items") or [],
                                                locals().get("total") or 0)
                if _done_items:
                    self._export_partial(_done_items, locals().get("_start_dt"),
                                         locals().get("cfg") or {}, exc)
            except Exception as _e:
                self.log("[导出] 中断应急导出失败：%s（原始数据见日志）" % _e)
            # 断点已在每个组合结束时落盘：重启工具会自动从下一个组合接着测
            _n_done = len(merge_phase_items(locals().get("items") or [],
                                            locals().get("total") or 0))
            if _n_done:
                self.log("[断点] 本轮中断，已完成 %d 个组合的断点已保留，"
                         "重启工具会自动接着测" % _n_done)
            else:
                self.log("[断点] 本轮中断时还没有完成的组合，无断点可续")
            self.msg_queue.put(("error", tb))
        finally:
            self._live_run = None

    def _export_partial(self, items, start_dt, cfg, exc=None, reason=None):
        """中断时导出已完成组合，文件名带 _partial，避免与完整结果混淆。

        exc = 异常（异常路径）；reason = 文本（用户点【停止】这种非异常路径）。
        路径与过程中的同步快照相同，因此停止时这份「带明细的完整版」会覆盖
        那份限频生成的快照，用户打开看到的就是最新全量数据。
        """
        now = datetime.datetime.now()
        sdt = start_dt or now
        secs = max(0.0, (now - sdt).total_seconds())
        if not reason:
            reason = ("%s: %s" % (type(exc).__name__, exc)) if exc else "中断"
        result = {
            "time": now.isoformat(timespec="seconds"),
            "start_time": sdt.isoformat(timespec="seconds"),
            "end_time": now.isoformat(timespec="seconds"),
            "elapsed_sec": round(secs, 1),
            "elapsed_str": _fmt_elapsed(secs),
            "cfg": cfg, "items": items, "all_invalid": False,
            "interrupted": True,
            "interrupt_reason": reason,
        }
        os.makedirs(RESULT_DIR, exist_ok=True)
        stamp = getattr(self, "run_stamp", None) or now.strftime("%Y%m%d_%H%M%S")
        _pfx = getattr(self, "_run_prefix", "") or rat_file_prefix(cfg.get("rat"))
        xlsx = os.path.join(RESULT_DIR, "%s_%s_partial.xlsx" % (_pfx, stamp))
        txt = os.path.join(RESULT_DIR, "%s_%s_partial.txt" % (_pfx, stamp))
        ok, err = export_results(result, xlsx, txt)
        self.log("[导出] %s，已把完成 %d 个组合导到 %s%s"
                 % ("中途异常" if exc else "本轮中断", len(items),
                    os.path.basename(xlsx),
                    "" if ok else "（失败：%s）" % err))

    def _finish_stopped(self, items, start_dt, cfg, total, mode):
        """【暂停】/【停止】的统一收尾：报进度、按需导 partial、回状态给界面。

        - 暂停：只停线程，不导出（断点与过程中快照已是最新），仪表保持连接，
          点【开始测量】直接从断点续（_paused 让 start_measurement 不再询问）。
        - 停止：额外导一份带明细的 *_partial 报告，断点同样保留，可稍后续测。
        """
        items = list(items or [])
        _done = len(items)
        total = int(total or 0)
        _label = "暂停" if mode == "pause" else "停止"
        if _done:
            self.log("[%s] 本轮已%s：完成 %d/%d 个组合，断点已保存"
                     "（点【开始测量】可从第 %d 个组合继续，不用重新初始化）"
                     % (_label, _label, _done, total, _done + 1))
        else:
            self.log("[%s] 本轮%s时还没有完成的组合，无断点可续" % (_label, _label))
        if mode != "pause" and _done:
            try:
                self._export_partial(items, start_dt, cfg,
                                     reason="用户点击【停止】结束本轮")
            except Exception as _e:
                self.log("[导出] 停止时导出 partial 失败：%s" % _e)
        self.msg_queue.put(("run_stopped",
                            {"mode": mode, "done": _done, "total": total}))

    def _export_live_recovery(self, reason):
        """关窗口/进程退出时，把内存里已完成的组合导成带图 xlsx。

        内存 items 比 jsonl 更新（最后一条可能还没 flush），所以优先用它；
        worker 还没建立 _live_run 时退回断点重建。文件名带 _recovered，
        与正式报告、_partial 快照都不冲突，重复关闭只会覆盖同名文件。
        """
        live = getattr(self, "_live_run", None)
        if not live:
            return export_checkpoint_report(reason, log=self.log)
        # 两段式：内存里是「TX 段 N 条 + RX 段 K 条」，导出前先合并成每组合一条
        snapshot = merge_phase_items(list(live.get("items") or []),
                                     live.get("total") or 0)
        if not snapshot:
            return None
        cfg = live.get("cfg") or {}
        now = datetime.datetime.now()
        sdt = live.get("start") or now
        secs = max(0.0, (now - sdt).total_seconds())
        result = {
            "time": now.isoformat(timespec="seconds"),
            "start_time": sdt.isoformat(timespec="seconds"),
            "end_time": now.isoformat(timespec="seconds"),
            "elapsed_sec": round(secs, 1),
            "elapsed_str": _fmt_elapsed(secs),
            "cfg": cfg, "items": snapshot, "all_invalid": False,
            "interrupted": True, "interrupt_reason": reason,
        }
        os.makedirs(RESULT_DIR, exist_ok=True)
        stamp = live.get("stamp") or now.strftime("%Y%m%d_%H%M%S")
        _pfx = getattr(self, "_run_prefix", "") or rat_file_prefix(cfg.get("rat"))
        xlsx = os.path.join(RESULT_DIR, "%s_%s_recovered.xlsx" % (_pfx, stamp))
        txt = os.path.join(RESULT_DIR, "%s_%s_recovered.txt" % (_pfx, stamp))
        try:
            ok, err = export_results(result, xlsx, txt)
        except Exception as exc:
            ok, err = False, str(exc)
        self._recovery_written = True
        try:
            self.log("[导出] %s：已把完成 %d 个组合导到 %s%s"
                     % (reason, len(snapshot), os.path.basename(xlsx),
                        "" if ok else "（失败：%s）" % err))
        except Exception:
            pass
        return xlsx if ok else None

    # ---------------- 过程中同步保存 ----------------
    def _snapshot_paths(self):
        """过程中快照的两个路径（与最终报告同名 + _partial 后缀，不会混淆）。"""
        stamp = getattr(self, "run_stamp", None) or \
                datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        _pfx = getattr(self, "_run_prefix", "") or rat_file_prefix()
        base = os.path.join(RESULT_DIR, "%s_%s_partial" % (_pfx, stamp))
        return base + ".xlsx", base + ".txt"

    def _cleanup_snapshots(self):
        """正常跑完并导出正式报告后删掉过程中快照，避免和正式结果混在一起。"""
        xlsx, txt = self._snapshot_paths()
        for p in (xlsx, txt, xlsx + ".tmp"):
            try:
                if os.path.isfile(p):
                    os.remove(p)
            except Exception:
                pass

    # 孤儿快照的判定阈值：2 小时没被写过就一定不是"正在跑的那一轮"
    # （正常跑动时 txt 每 5 个组合 / 120s 必刷一次，xlsx 每 50 个组合 / 600s）
    ORPHAN_PARTIAL_HOURS = 2

    def _cleanup_orphan_snapshots(self):
        """删掉不属于本轮的历史 *_partial 残留，返回删除个数。

        续测/重测每次都生成新 stamp，上一轮的 <制式>_<旧stamp>_partial.* 不会
        再被 _cleanup_snapshots 认领，会一直堆在 result\\ 里与正式报告混在一起。
        这里在新一轮开始时统一扫一遍；带 mtime 保护（默认 2 小时），
        避免误删另一实例正在写的文件。三个制式前缀都认（LTE/WCDMA/GSM），
        否则换制式后上一制式的快照永远清不掉。
        """
        stamp = getattr(self, "run_stamp", "") or ""
        try:
            names = sorted(os.listdir(RESULT_DIR))
        except Exception:
            return 0
        cutoff = time.time() - self.ORPHAN_PARTIAL_HOURS * 3600
        _pfx = tuple(p + "_" for p in _RAT_FILE_PREFIXES)
        _own = tuple(p + "_" + stamp + "_partial." for p in _RAT_FILE_PREFIXES) \
            if stamp else ()
        removed = []
        for n in names:
            if not n.startswith(_pfx) or "_partial." not in n:
                continue
            if _own and n.startswith(_own):
                continue           # 本轮自己的文件
            p = os.path.join(RESULT_DIR, n)
            try:
                if not os.path.isfile(p) or os.path.getmtime(p) >= cutoff:
                    continue       # 可能是别的实例正在写
                os.remove(p)
                removed.append(n)
            except Exception:
                pass
        if removed:
            _show = "、".join(removed[:5]) + ("…" if len(removed) > 5 else "")
            self.log("[同步保存] 清理 %d 个历史 *_partial 残留：%s"
                     % (len(removed), _show))
        return len(removed)

    def _write_snapshot(self, cfg, items, start_dt, force_xlsx=False):
        """测试过程中同步落盘，让已完成的结果随时能打开。

        跑满 7000 个组合要 50 小时，中途任何意外都不该让"已测数据"只存在于
        内部断点里（jsonl 只有工具自己看得懂）。所以：
          - txt：全量重写约 10ms，但 7096 行末段接近 1MB，逐组合重写会累计
            数 GB 写盘 → 按 partial_txt_every 个组合 / partial_txt_interval 秒限频；
          - xlsx：要重建整张表，按"每 N 个组合 / 每 T 秒"限频，避免拖慢测量。
        停止/暂停/崩溃路径由 _export_partial 直接导出完整 *_partial，不受限频影响。
        两者都不含「灵敏度探底」明细页（7096 组合会到 10 万行，重写要几秒），
        明细只在跑完的正式导出里给；但 xlsx 快照会带「灵敏度图示」，
        这样异常关闭时最新一份文件里已经有曲线可看（partial_charts=false 可关）。
        """
        try:
            if not items:
                return False
            if str(cfg.get("partial_save", "true")).strip().lower() in \
                    ("false", "0", "no", "off"):
                return False
            now = datetime.datetime.now()
            sdt = start_dt or now
            secs = max(0.0, (now - sdt).total_seconds())
            total = len(cfg.get("combos") or []) or len(items)
            result = {
                "time": now.isoformat(timespec="seconds"),
                "start_time": sdt.isoformat(timespec="seconds"),
                "end_time": now.isoformat(timespec="seconds"),
                "elapsed_sec": round(secs, 1),
                "elapsed_str": _fmt_elapsed(secs),
                "cfg": cfg, "items": list(items), "all_invalid": False,
                "snapshot": True, "progress": len(items), "total": total,
            }
            os.makedirs(RESULT_DIR, exist_ok=True)
            xlsx, txt = self._snapshot_paths()

            # ---- txt：限频重写 ----
            # 原实现每个组合整表重写一次（7096 行的末段约 1MB → 全会话累计
            # 数 GB 写盘，对 SSD 是纯浪费）。改为「每 N 个组合 / 每 T 秒」一次：
            # 断点（jsonl）仍然逐组合落盘，异常退出可续测；*_partial 在
            # 停止/暂停/崩溃时由 _export_partial 直接导出，不受本限制。
            try:
                txt_every = max(1, int(cfg.get("partial_txt_every") or 5))
            except (TypeError, ValueError):
                txt_every = 5
            try:
                txt_interval = max(5, int(cfg.get("partial_txt_interval") or 120))
            except (TypeError, ValueError):
                txt_interval = 120
            _last_txt = getattr(self, "_snap_txt_ts", None)
            txt_due = (force_xlsx or _last_txt is None or
                       len(items) % txt_every == 0 or
                       (now - _last_txt).total_seconds() >= txt_interval)
            if txt_due:
                ok_t, err_t = export_results(result, None, txt, detail=False)
                if ok_t:
                    self._snap_txt_ts = now
                elif not getattr(self, "_snap_warned_txt", False):
                    self._snap_warned_txt = True
                    self.log("[同步保存] ⚠️ 快照 txt 写入失败：%s（不影响测量，"
                             "可能文件正被 Excel/记事本占用）" % err_t)

            # ---- xlsx：限频重建 ----
            every = max(1, int(cfg.get("partial_every") or 20))
            interval = max(30, int(cfg.get("partial_interval") or 300))
            last = getattr(self, "_snap_xlsx_ts", None)
            due = (force_xlsx or last is None or len(items) % every == 0 or
                   (now - last).total_seconds() >= interval)
            if not due:
                return True

            tmp = xlsx + ".tmp"
            # 快照也带「灵敏度图示」：工具被强杀/掉电时，最后一份 xlsx 里已经有曲线，
            # 不用等下次启动重建。可用 partial_charts=false 关掉（图多时略慢）。
            _want_charts = str(cfg.get("partial_charts", "true")).strip().lower() \
                not in ("false", "0", "no", "off")
            ok_x, err_x = export_results(result, tmp, txt, detail=False,
                                         charts=_want_charts)
            if ok_x:
                try:
                    os.replace(tmp, xlsx)
                    self._snap_xlsx_ts = now
                    self.log("[同步保存] 已完成 %d/%d（%s，%.1f%%）→ %s"
                             % (len(items), total, _fmt_elapsed(secs),
                               100.0 * len(items) / max(total, 1),
                               os.path.basename(xlsx)))
                except Exception as exc:
                    # 目标文件被 Excel 打开时会拒绝替换：删掉 tmp，下次再刷
                    try:
                        os.remove(tmp)
                    except Exception:
                        pass
                    self.log("[同步保存] 快照 xlsx 未能更新（%s），稍后自动重试" % exc)
            else:
                try:
                    os.remove(tmp)
                except Exception:
                    pass
                if not getattr(self, "_snap_warned_xlsx", False):
                    self._snap_warned_xlsx = True
                    self.log("[同步保存] ⚠️ 快照 xlsx 写入失败：%s（不影响测量）" % err_x)
            return True
        except Exception as exc:
            # 同步保存绝不允许影响测量
            self.log("[同步保存] 跳过本次（%s）" % exc)
            return False

    # ---------------- 断点续测 ----------------
    def _save_run_checkpoint(self, cfg, done, total, items, hotspots,
                             phase="tx", phase_done=0):
        """每测完一个组合落一次断点：明细追加 + meta 原子写。

        明细（.items.jsonl）只追加本次新增的组合，写入量与组合数成正比；
        meta 只存 stamp/进度/指纹/热点等小字段，整写成本恒定；组合表本身
        （唯一「全程不变」的大块数据）放独立 combos 文件，只在开跑时写一次。
        三者都是"宁可少记一点，也不会记错"：meta 落后 → 读时按 done 截断重测 1 个；
        明细比 meta 短 → 以实际条数为准，绝不把没落盘的组合当成已完成。

        phase/phase_done 供 TX/RX 两段式使用：phase="rx" 时 done 恒等于 total
        （TX 段已全完成），phase_done 是 RX 段（灵敏度）已完成的组合数；
        RX 段每条明细都是完整快照，追加在 TX 明细之后，读回时按 merge_phase_items 合并。
        """
        # 指纹只在开跑时算一次（对 7096 个组合做 json+sha1 约 5~8ms，
        # 每组合重算是纯浪费）；cfg 在测量期间不会被改，缓存安全。
        _fp = getattr(self, "_run_fp", "") or resume_fingerprint(cfg)
        if not getattr(self, "_run_fp", ""):
            self._run_fp = _fp
        # 组合表：内容全程不变，摘要只在第一次算（之后连 stat 都省掉解析开销），
        # 每组合调用一次也只产生一次实际写盘。
        _ckey = write_checkpoint_combos(cfg.get("combos") or [],
                                        key=getattr(self, "_run_combos_key", "") or "")
        if _ckey:
            self._run_combos_key = _ckey
        st = {
            "version": CHECKPOINT_VERSION,
            "stamp": getattr(self, "run_stamp", "") or "",
            "created_at": self._run_created_at or "",
            "updated_at": datetime.datetime.now().isoformat(timespec="seconds"),
            "cfg_key": _fp,
            # 组合表已拆到独立文件，这里只留校验摘要（旧格式的 "combos" 字段
            # 仍能被 read_checkpoint 读取，向前兼容）
            "combos_key": _ckey,
            "total": int(total), "done": int(done),
            # 两段式：此刻测的是哪一段、该段已完成多少组合（单遍模式恒为 tx/0）
            "phase": str(phase or "tx"),
            "phase_done": int(phase_done or 0),
            # 完整配置去掉 combos（combos 在独立文件）：异常退出后可据此
            # 重建一份带指标列/图表的标准 xlsx，而不只是工具内部格式的 jsonl
            "cfg_slim": {k: v for k, v in cfg.items() if k != "combos"},
            # tuple 键（band,bw,pm,path）在 JSON 里必须转成列表，读回再还原
            "hotspots": [[list(k), v] for k, v in hotspots.items()],
            "summary": {
                "bands": list(cfg.get("bands") or []),
                "metrics": sorted(k for k, v in (cfg.get("metrics") or {}).items() if v),
                "scenario": cfg.get("power_scenario"),
                "rx_path": cfg.get("rx_path"),
                "combo": cfg.get("rf_port_combo") or "",
            },
        }
        _written = int(getattr(self, "_ckpt_items_written", 0) or 0)
        _new = list(items)[max(0, _written):]
        # 首次写入（从头测 or 续测首个组合）重建明细；之后只追加
        _reset = _written <= 0
        if _new or _reset:
            if append_checkpoint_items(_new, reset=_reset):
                self._ckpt_items_written = len(items)
            elif not self._ckpt_warned:
                self._ckpt_warned = True
                self.log("[断点] ⚠️ 断点明细写入失败（目录只读/磁盘满/被占用？）："
                         "本次若中断将无法续测，请检查 %s"
                         % os.path.dirname(checkpoint_path()))
        if not write_checkpoint_meta(st) and not self._ckpt_warned:
            self._ckpt_warned = True
            self.log("[断点] ⚠️ 断点进度写入失败（目录只读/磁盘满？）："
                     "本次若中断将无法续测，请检查 %s"
                     % os.path.dirname(checkpoint_path()))

    def _restore_resume_rows(self, st, cfg):
        """把断点里已完成的行回填到结果表，续测时进度从断点接着走。"""
        # 两段式：断点里可能是「TX 段 N 条 + RX 段 K 条」，回填按组合合并后的
        # 一份算（否则同一组合会回填出两行，RX 段那一行还是重复的）
        items = merge_phase_items(st.get("items") or [], st.get("total") or 0)
        if not items:
            return
        _tag = "暂停续测" if getattr(self, "_resume_src", "") == "pause" else "断点续测"
        self._set_status("%s：回填已完成 %d 行…" % (_tag, len(items)))
        self.log("[%s] 回填 %d 个已完成组合到结果表" % (_tag, len(items)))
        _pcls = (gsm_pcl_tags_for_cfg(cfg)[0] if is_gsm_rat() else None)
        if is_gsm_rat():
            set_gsm_pcl_context(gsm_pcl_tags_for_cfg(cfg))
        _disp = (gsm_display_items(items, cfg, metrics=cfg.get("metrics"),
                                   psu_enable=bool(cfg.get("psu_enable", True)),
                                   power_modes=configured_power_modes(cfg),
                                   gsm_pcls=_pcls,
                                   sens_power_mode=cfg.get("sens_power_mode",
                                                           "high"))
                 if is_gsm_rat() else items)
        for i, it in enumerate(_disp, 1):
            wide = list(it.get("wide") or [])
            vals = wide[:self.wide_col_count]
            try:
                flags = _build_fail_flags(vals, it.get("combo") or "", cfg,
                                          power_modes=configured_power_modes(cfg),
                                          gsm_pcls=_pcls)
            except Exception:
                flags = [False] * len(vals)
            self._append_result_row(vals, flags)
            if i % 200 == 0:
                try:
                    self.update()   # 分批刷新：1600 行回填时窗口不至于看起来卡死
                except Exception:
                    pass
        # 回填完停在最后一行：紧接着新测的行会从这里继续往下加
        try:
            self.after_idle(self._scroll_res_to_latest)
        except Exception:
            pass

    def _confirm_resume(self, st, cfg):
        """点【开始测量】时发现断点：配置一致问续不续，不一致直接丢弃从头测。"""
        # 原生模态弹窗期间 after 轮询停摆，用户走开不看会误报主循环阻塞
        self._watchdog_hold(3600.0)
        try:
            _match = (resume_fingerprint(cfg) == st.get("cfg_key"))
        except Exception:
            _match = False
        _sum = st.get("summary") or {}
        # 两段式：RX 段（灵敏度）未完成时 done 已经是 total，直接显示会像"全测完了"
        if str(st.get("phase") or "") == "rx":
            _prog = ("TX 指标 %d / %d（已完成）｜灵敏度 %d / %d"
                     % (st["total"], st["total"],
                        int(st.get("phase_done") or 0), st["total"]))
        elif st["done"] >= st["total"] and checkpoint_pending_done(st) > 0:
            _prog = ("TX 指标 %d / %d（已完成）｜灵敏度 0 / %d（未开始）"
                     % (st["total"], st["total"], st["total"]))
        else:
            _prog = "%d / %d 个组合" % (st["done"], st["total"])
        _desc = ("上次运行：%s\n进度：%s\n指标：%s｜场景：%s｜RF口：%s"
                 % (st.get("stamp") or "?", _prog,
                    ",".join(_sum.get("metrics") or []) or "-",
                    SENS_POWER_LABELS.get(_sum.get("scenario"),
                                          _sum.get("scenario") or "-"),
                    _sum.get("combo") or "自定义"))
        if not _match:
            messagebox.showinfo(
                "发现断点（配置已变更）",
                "%s\n\n当前频段/带宽/指标/场景/RF口/门限与断点不同，"
                "已完成的数据与新口径不可比，本次从头测（旧断点已丢弃）。" % _desc)
            clear_checkpoint()
            self.log("[断点续测] 配置与断点不一致，已丢弃断点，从头测")
            return None
        if messagebox.askyesno(
                "发现未完成的测试 — 是否续测？",
                "%s\n\n点【是】从第 %d 个组合继续（已完成结果保留，最终合并成一份报告）；\n"
                "点【否】从头重新测（旧断点将被丢弃）。" % (_desc, st["done"] + 1)):
            return st
        clear_checkpoint()
        self.log("[断点续测] 用户选择从头测，已丢弃断点")
        return None

    def _auto_resume_check(self):
        """启动后自动发现断点：配置一致就弹窗让用户选（不自动开跑），不一致只提示。"""
        st = read_checkpoint()
        if not st:
            return
        # done==total 只可能是"跑完但导出失败"遗留：没有待测组合，不自动开跑
        # （两段式下 RX 段未完成时 done 也是 total，故用 checkpoint_pending_done 判）
        if checkpoint_pending_done(st) <= 0:
            self.log("[断点续测] 断点显示已测完 %d/%d（疑似导出失败遗留），不自动续测；"
                     "点【开始测量】可重新导出" % (st["done"], st["total"]))
            return
        if not bool(self.cfg_loaded.get("auto_resume", True)):
            self.log("[断点续测] 发现未完成运行（%d/%d），但 auto_resume=false，未自动续测；"
                     "点【开始测量】会询问是否继续。" % (st["done"], st["total"]))
            return
        # 断点太旧（隔了好几天）时现场条件多半已变，不自动跑，只保留手动入口
        try:
            max_h = float(self.cfg_loaded.get("auto_resume_max_hours", "72") or 0)
        except (TypeError, ValueError):
            max_h = 72.0
        if max_h > 0:
            try:
                _upd = datetime.datetime.fromisoformat(str(st.get("updated_at") or ""))
                _age_h = (datetime.datetime.now() - _upd).total_seconds() / 3600.0
            except Exception:
                _age_h = 0.0
            if _age_h > max_h:
                self.log("[断点续测] 断点是 %.1f 小时前的（阈值 %.0f h），现场条件多半已变，"
                         "不自动续测；点【开始测量】可手动继续。" % (_age_h, max_h))
                return
        try:
            cfg_now = self._read_cfg()
        except ValueError as exc:
            self.log("[断点续测] 当前配置不完整（%s），不自动续测" % exc)
            return
        if resume_fingerprint(cfg_now) != st.get("cfg_key"):
            self.log("[断点续测] 发现断点（%s，已完成 %d/%d），但当前配置与断点不一致，"
                     "未自动续测 —— 避免两套口径的数据拼进同一份报告。"
                     % (st.get("stamp") or "?", st["done"], st["total"]))
            self._show_auto_notice(
                "发现断点（配置不一致）",
                "上次运行测到 %d/%d 个组合，但当前频段/带宽/指标/场景/RF口/门限"
                "与断点不同。\n\n为避免两种口径的数据混在一份报告里，本次未自动续测。\n"
                "点【开始测量】会提示从头测。" % (st["done"], st["total"]))
            return
        # 不再倒计时自动开跑：旧版 10s 后直接初始化 + 接着测，用户还没看清
        # 就跑了（还常常来不及改勾选）。现在弹窗等用户明确选择。
        self._offer_resume(st)

    def _offer_resume(self, st):
        """启动发现断点 → 弹窗等用户明确选择，**不再倒计时自动开跑**。

        旧版 delay 秒后自动初始化 + 接着测，用户经常还没看清就跑了（想改勾选
        也来不及），只能关工具。现在三个选项：继续续测 / 从头重新测 / 稍后再说；
        右上角 X 与 Esc 等同「稍后再说」，绝不默默开始。
        """
        _sum = st.get("summary") or {}
        _base = ("检测到上次未完成的测试：\n\n"
                 "运行：%s\n进度：%d / %d 个组合（%d%%）\n"
                 "指标：%s｜场景：%s｜RF口：%s\n断点时间：%s\n"
                 % (st.get("stamp") or "?", st["done"], st["total"],
                    int(round(100.0 * st["done"] / max(1, st["total"]))),
                    ",".join(_sum.get("metrics") or []) or "-",
                    SENS_POWER_LABELS.get(_sum.get("scenario"),
                                          _sum.get("scenario") or "-"),
                    _sum.get("combo") or "自定义",
                    st.get("updated_at") or "?"))
        try:
            win = tk.Toplevel(self)
            win.title("发现未完成的测试")
            win.transient(self)
            win.resizable(False, False)
            lab = tk.Label(win, text=_base + "\n请选择接下来的操作（不会自动开始）：",
                           justify="left", padx=18, pady=12)
            lab.pack()
            bar = ttk.Frame(win)
            bar.pack(pady=(0, 12))

            def _close():
                try:
                    win.grab_release()
                except Exception:
                    pass
                try:
                    win.destroy()
                except Exception:
                    pass

            def _resume_now():
                _close()
                self._finish_resume_offer(st)

            def _start_over():
                _close()
                self._start_over_now()

            def _later():
                _close()
                self.log("[断点续测] 已选择稍后再说：断点保留（%d/%d），"
                         "点【开始测量】可继续" % (st["done"], st["total"]))
                self._set_status("发现未完成的测试（%d/%d），断点已保留 —— "
                                 "点【开始测量】继续" % (st["done"], st["total"]))

            ttk.Button(bar, text="继续续测", width=12,
                       command=_resume_now).pack(side="left", padx=6)
            ttk.Button(bar, text="从头重新测", width=12,
                       command=_start_over).pack(side="left", padx=6)
            ttk.Button(bar, text="稍后再说", width=10,
                       command=_later).pack(side="left", padx=6)
            # 关窗口 / Esc = 稍后再说；回车 = 继续续测
            win.protocol("WM_DELETE_WINDOW", _later)
            win.bind("<Return>", lambda _e: _resume_now())
            win.bind("<Escape>", lambda _e: _later())
            win.update_idletasks()
            cx = self.winfo_rootx() + self.winfo_width() // 2
            cy = self.winfo_rooty() + self.winfo_height() // 2
            win.geometry("+%d+%d" % (max(0, cx - win.winfo_reqwidth() // 2),
                                     max(0, cy - win.winfo_reqheight() // 2)))
            # 模态：必须明确选一项，避免误点主界面按钮后在"没初始化"状态开跑
            try:
                win.grab_set()
            except Exception:
                pass
            win.focus_set()
        except Exception as exc:
            # 弹窗做不出来时**不能**再自动开跑（这正是用户要取消的行为）：
            # 只提示断点还在，由用户手动点【开始测量】
            self.log("[断点续测] 弹窗创建失败（%s）；断点保留，"
                     "点【开始测量】可手动继续" % exc)

    def _start_over_now(self):
        """「从头重新测」：丢弃断点，按当前勾选从第 1 个组合开跑。

        还没初始化就先初始化，初始化完成后由 _autostart_after_init 自动开测
        （否则用户还要再点一次【初始化仪表】+【开始测量】）。
        """
        clear_checkpoint()
        self._paused = False
        self._resume_pending = None
        self._resume_start_idx = 0
        self.log("[断点续测] 用户选择从头重新测：旧断点已丢弃")
        if self.busy:
            return
        if self.initialized:
            self.start_measurement()
        else:
            self._autostart_after_init = True
            self.initialize()

    def _finish_resume_offer(self, st):
        """用户点了【继续续测】：再校验一次配置（可能刚改过勾选），然后开跑。"""
        if self.busy:
            self.log("[断点续测] 当前有操作进行中，跳过续测（断点保留）")
            return
        try:
            cfg_now = self._read_cfg()
        except ValueError as exc:
            self.log("[断点续测] 配置不完整（%s），跳过续测（断点保留）" % exc)
            return
        if resume_fingerprint(cfg_now) != st.get("cfg_key"):
            self.log("[断点续测] 选择期间配置已变更，跳过续测（断点保留）")
            self._show_auto_notice(
                "已跳过续测",
                "配置刚被改过（频段/带宽/指标/场景/RF口/门限与断点不同），"
                "本次不接着测。\n"
                "断点已保留：点【开始测量】会询问是否继续。")
            return
        self._begin_resume(st)

    def _begin_resume(self, st):
        """断点续测正式开跑：先按待测组合建网（初始化），再接着测。"""
        self.log("[断点续测] 自动继续：已完成 %d/%d，从第 %d 个组合开始"
                 % (st["done"], st["total"], st["done"] + 1))
        self._set_status("断点续测：正在自动初始化仪表…")
        self._resume_pending = st
        self._resume_start_idx = int(st["done"])
        self.initialize()

    def _open_config(self):
        """打开 config.json（系统默认 JSON 编辑器），方便修改 freq_loss_segments 等参数。"""
        try:
            import os as _os
            _os.startfile(CONFIG_PATH)
        except Exception as e:
            self._set_status("打开 config.json 失败: %s" % e)

    # ---------------- 自动消失提示框 ----------------
    def _show_auto_notice(self, title, text, ms=None):
        """非模态提示框：ms 毫秒后自动关闭，无需人工点击确认。

        初始化完成等提示不能阻塞主线程/中断测试；Toplevel 不 grab 焦点，
        定时器到点或用户提前点“确定”都会关闭，重复 destroy 被静默忽略。
        """
        if ms is None:
            try:
                ms = int(float(self.cfg_loaded.get("init_popup_ms", 3000)))
            except (TypeError, ValueError):
                ms = 3000
        ms = max(500, min(60000, ms))
        try:
            win = tk.Toplevel(self)
            win.withdraw()  # 先隐藏，定位完成后再显示，避免从左上角闪现
            win.title(title)
            win.transient(self)
            win.resizable(False, False)
            tk.Label(win, text=text, justify="left", wraplength=520,
                     padx=18, pady=14).pack()
            tk.Button(win, text="确定", width=8,
                      command=lambda: _close_tk_window(win)).pack(pady=(0, 12))
            # 相对主窗口正居中：弹框中心 = 主窗口中心（上下左右均对齐）
            win.update_idletasks()
            pw, ph = win.winfo_reqwidth(), win.winfo_reqheight()
            cx = self.winfo_rootx() + self.winfo_width() // 2
            cy = self.winfo_rooty() + self.winfo_height() // 2
            win.geometry("+%d+%d" % (max(0, cx - pw // 2), max(0, cy - ph // 2)))
            win.deiconify()
            win.after(ms, lambda: _close_tk_window(win))
        except Exception:
            # 任何 GUI 异常都只写日志，绝不阻塞测量流程
            self.log("[提示] %s：%s" % (title, text))

    # ---------------- 界面异常 / 主循环监测 ----------------
    def _watchdog_hold(self, seconds=3600.0):
        """挂起看门狗"主循环阻塞"告警（模态弹窗期间专用）。

        Windows 原生 messagebox 会阻塞 Tk 的 after 轮询 → 主循环心跳停摆，
        看门狗把「正在等人点弹窗」误报成「界面卡死」（2026-12-01 GSM 长跑
        00:24 完成弹窗没人点，误报"阻塞 8h24m"直到早上人点掉）。凡是可能
        长时间停留的原生模态弹窗，弹出前先 hold；自定义 Toplevel（after
        照常跑）不需要。
        """
        try:
            self._wd_suspend_until = max(
                float(getattr(self, "_wd_suspend_until", 0.0) or 0.0),
                time.time() + float(seconds))
        except Exception:
            pass

    def _on_gui_exception(self, exc, val, tb):
        """Tk 回调里未捕获异常的统一出口（替代默认的 stderr 打印）。

        冻结版（无控制台）下默认实现等于静默吞掉：按钮回调一抛异常，用户
        看到的就是「点了没反应」，事后连日志都查不到。这里强制落到运行日志
        + 弹一次错误框，任何界面问题都不会再无声无息。
        """
        text = "".join(traceback.format_exception(exc, val, tb))
        try:
            self.log("[GUI异常] 界面回调异常：\n" + text)
        except Exception:
            # self.log 本身失败（run_log 已关等）时退化成直接写文件
            try:
                if self.run_log:
                    self.run_log._raw("[GUI异常] " + text.rstrip() + "\n")
            except Exception:
                pass
        try:
            messagebox.showerror(
                "界面异常（已写入日志）",
                ("%s: %s\n\n完整堆栈已写入：\n%s"
                 % (getattr(exc, "__name__", exc), val,
                    getattr(self.run_log, "path", "(无日志)")))[:800])
        except Exception:
            pass

    def _gui_watchdog(self):
        """每 2s 检查 Tk 主循环心跳；停摆超 8s 记一条到运行日志。

        「点了按钮没反应」只有两种可能：主线程卡在某个同步调用里（界面不
        重绘、点击不派发），或者窗口根本没收到点击。心跳能一眼区分二者：
        日志里有「主循环阻塞」= 卡死；没有 = 点击没进来。
        """
        while True:
            try:
                time.sleep(2.0)
                # 模态弹窗期间挂起：after 轮询本来就停了，等人为确认不算卡死
                if time.time() < float(getattr(self, "_wd_suspend_until", 0.0) or 0.0):
                    continue
                gap = time.time() - float(getattr(self, "_hb_ts", time.time()))
                if gap < 8.0:
                    continue
                if time.time() - float(getattr(self, "_hb_warn_ts", 0.0) or 0.0) < 20.0:
                    continue
                self._hb_warn_ts = time.time()
                _lg = getattr(self, "run_log", None)
                if _lg is not None:
                    _lg.write("[GUI] 界面主循环已阻塞 %.0fs：此时按钮点击不会"
                              "被处理（多为某个同步调用没返回）" % gap)
            except Exception:
                pass

    # ---------------- 队列轮询 ----------------
    def _poll_queue(self):
        # 主循环心跳：watchdog 靠它判断界面是否卡死（见 _gui_watchdog）
        self._hb_ts = time.time()
        _n = 0                      # 本轮已处理条数（见 POLL_BATCH_MAX）
        try:
            while _n < POLL_BATCH_MAX:
                kind, payload = self.msg_queue.get_nowait()
                _n += 1
                if kind == "log":
                    self._log_direct(payload)
                    continue
                if kind == "at_breaker":
                    # AT 口连续零回显 → 已熔断：日志 + 红字状态栏 + 非模态提示。
                    # 不弹模态框：测量还在跑，不能让人工确认卡住主线程。
                    _txt = str(payload or "")
                    # 熔断函数 _at_note_result() 已用同一份 log 打过 [AT熔断]，
                    # 这里只做界面提示，不再重复写一遍日志（2026-12-04 两轮日志重复）。
                    try:
                        self.status_label.config(style="Alert.TLabel")
                    except Exception:
                        pass
                    self._set_status("⚠️ AT 口不可用（已熔断）：本轮掉线将直接重建小区")
                    self._show_auto_notice("AT 口无响应 — 已熔断本轮 AT 尝试",
                                           _txt, ms=8000)
                    continue
                if kind == "init_progress":
                    # 初始化阶段进度（过程消息，只刷状态栏，不解除 busy/按钮）。
                    # 初始化约 15s，早期只有"初始化中..."一动不动，用户以为卡住。
                    self._set_status(str(payload or ""))
                    continue
                if kind == "row":
                    # 测量结果实时逐行显示（过程消息，不解除 busy）
                    # payload = (wide_vals, fail_flags) —— fail_flags 是 bool 列表
                    try:
                        if isinstance(payload, tuple) and len(payload) == 2:
                            _wide_vals, _flags = payload
                            # 兼容旧版 payload：第二个元素是行级 tag 字符串而非 bool 列表
                            if isinstance(_flags, str):
                                _flags = [False] * len(_wide_vals)
                        else:
                            _wide_vals = payload
                            _flags = [False] * len(_wide_vals)
                        self._append_result_row(list(_wide_vals), list(_flags))
                    except Exception:
                        pass
                    continue
                if kind == "row_set":
                    # 两段式 RX 段：同一组合的第二份结果替换原来那一行
                    # payload = (idx, wide_vals, fail_flags)
                    try:
                        _i, _wide_vals, _flags = payload
                        self._set_result_row(int(_i), list(_wide_vals), list(_flags))
                    except Exception:
                        pass
                    continue
                if kind == "at_ports":
                    # payload = (端口名列表, 探测到的可用口, 是否手动检测, 探测明细)
                    # 手动【检测】：切到探测口；启动探测：配置口无回显时也自动换
                    # （2026-12-03 08:59 那轮 COM1 能枚举到却没 AT 回显，旧的
                    #  「当前值在列表里就保留」把它一直留着，GSM 整轮发不出 AT）
                    payload = list(payload) + [False, False, []]
                    names, suggest, manual = payload[0], payload[1], bool(payload[2])
                    hits = payload[3] or []
                    try:
                        cur = self.at_port_var.get().strip()
                        vals = list(dict.fromkeys(list(names)))
                        self.at_port_cb.config(values=vals)
                        _hit_desc = dict((d, s) for d, s, s2 in hits) if hits else {}
                        _chg_reason = ""
                        if manual and suggest:
                            if suggest != cur:
                                _chg_reason = "重新检测 AT 口"
                            self.at_port_var.set(suggest)     # 显式检测 → 重选探测口
                            # 用户点【检测】往往正是因为 AT 不起作用：清掉熔断，
                            # 让新的 AT 口重新参与自动恢复；状态栏也恢复正常配色。
                            at_breaker_reset(self.log, _chg_reason or "重新检测 AT 口")
                            try:
                                self.status_label.config(style="TLabel")
                            except Exception:
                                pass
                        elif suggest and cur and suggest != cur:
                            # 启动自动探测：配置口排在最前先探且没回显 → 换口。
                            # 这是「打开工具就自动检测」的核心，避免初始化时
                            # 还拿着 COM1 去发 AT 白等 20s 再熔断。
                            self.log("[AT] 启动自动检测：%s 无 AT 回显 → 自动改用 %s"
                                     % (cur, suggest +
                                        ("（%s）" % _hit_desc.get(suggest, "")
                                         if _hit_desc.get(suggest) else "")))
                            self.at_port_var.set(suggest)
                            at_breaker_reset(self.log, "启动检测换到 %s" % suggest)
                            _chg_reason = "启动检测换口"
                        elif suggest and not cur:
                            self.at_port_var.set(suggest)     # 首次运行/配置为空
                        elif not suggest and cur:
                            self.log("[AT] 启动自动检测：%s 及其它口均无 AT 回显，"
                                     "初始化时若发不出 AT 请检查模组 USB 与串口线"
                                     % cur)
                        elif cur.lower() == "auto":
                            self.at_port_var.set("")          # 旧配置残留值
                        self._at_port_detected = self.at_port_var.get().strip()
                        if self.at_port_var.get().strip() != cur:
                            self._save_at_port_only()         # 自动选定后立即落盘
                    except Exception:
                        pass
                    continue
                if kind == "at_port_force":
                    # 初始化/测量线程按探测结果改了口：同步界面并落盘
                    try:
                        port = str(payload or "").strip()
                        if port and self.at_port_var.get().strip() != port:
                            self.at_port_var.set(port)
                            self._at_port_detected = port
                            self._save_at_port_only()
                    except Exception:
                        pass
                    continue
                if kind == "at_done":
                    self._at_busy = False
                    self.btn_at_send.config(state="normal")
                    continue
                if kind == "at_save":
                    # AT 发送完成后保存输入框内容（含 at_cmd/at_port），下次启动恢复
                    try:
                        self.save_settings()
                    except Exception:
                        pass
                    continue
                if kind in ("ue_wait", "ue_reg"):
                    # UE 注册状态只刷指示灯（可能来自初始化后的后台监视，也可能
                    # 来自开测前的等待），不能改 busy/按钮状态，否则会把刚点下的
                    # 测量误判为结束。
                    if kind == "ue_reg":
                        self._set_conn_text(
                            "● 已连接｜UE 已注册(%s)" % payload, "#2e7d32")
                    else:
                        self._set_conn_text(
                            "● 已连接｜等待 UE 注册(%s)" % payload, "#e67e22")
                        if self.busy:
                            self._set_status("等待 UE 注册…")
                    continue
                _was_busy = self.busy
                self.busy = False
                self._set_busy(False)
                if _was_busy:
                    # 本轮结束：刷新摘要，去掉「本轮测量已锁定」提示
                    try:
                        self._refresh_band_bw_summary()
                    except Exception:
                        pass
                if kind == "init_done":
                    self.initialized = True
                    self._set_status(payload)
                    self.log("[初始化] " + payload)
                    # 自动消失，无需人工点击确认（时间由 init_popup_ms 配置）
                    self._show_auto_notice("初始化完成", payload)
                    # 断点续测：初始化完成即自动接着测，不再要求用户点【开始测量】。
                    # 延 400ms 让上面那个"初始化完成"提示先出现，避免两个窗口叠在一起。
                    _st = self._resume_pending
                    if _st:
                        self._resume_pending = None
                        self.after(400, lambda s=_st: self.start_measurement(resume=s))
                    elif getattr(self, "_autostart_after_init", False):
                        # 用户在断点弹窗里选了「从头重新测」：初始化完成后直接开跑
                        self._autostart_after_init = False
                        self.log("[断点续测] 初始化完成，按当前设置从第 1 个组合开测")
                        self.after(400, self.start_measurement)
                elif kind == "result":
                    self._show_result(payload)
                elif kind == "measure_failed":
                    # CMW 上行测量无效导致的中止：明确报错，绝不提示"测试完成"
                    self._set_status("测量中止：CMW 上行测量无有效结果")
                    self.log("[测量中止] " + payload)
                    # 模态 showerror 会停掉 after 轮询：夜里没人点“确定”就整夜
                    # 卡住（2026-12-02 长跑 20:23 中止后空转到次日 08:45）。
                    # 改用自动消失的 Toplevel（60s），日志与状态栏仍保留原因。
                    self._show_auto_notice(
                        "测量中止 — 上行信号无效（见 Reliability 诊断）",
                        payload, ms=60000)
                elif kind == "run_stopped":
                    # 用户点了【暂停】/【停止】：不是故障，只回状态，不弹错误框
                    _info = payload or {}
                    _mode = _info.get("mode") or "stop"
                    _done = int(_info.get("done") or 0)
                    _total = int(_info.get("total") or 0)
                    if _mode == "pause":
                        self._paused = True
                        # 重设一次按钮：暂停后【暂停】按钮变【继续】并可用
                        self._set_busy(False)
                        self._set_status("已暂停：完成 %d/%d 个组合 —— 点"
                                         "【继续】接着测（不用重新初始化）"
                                         % (_done, _total))
                    else:
                        self._paused = False
                        # 重设一次按钮：停止后【暂停】按钮回到置灰的初始文案
                        # （上面通用的 _set_busy(False) 还是按「暂停中」算的）
                        self._set_busy(False)
                        self._set_status("已停止：完成 %d/%d 个组合，已存断点"
                                         "与 *_partial 报告" % (_done, _total))
                    if _was_busy:
                        try:
                            self._refresh_band_bw_summary()
                        except Exception:
                            pass
                else:
                    if self._resume_pending:
                        self.log("[断点续测] 自动续测失败（见上方错误），断点仍保留；"
                                 "修好仪表/UE 后点【开始测量】可继续")
                        self._resume_pending = None
                        self._resume_start_idx = 0
                    # 初始化失败就别再挂着「从头重新测」的自动开跑标记，
                    # 否则用户下次手动点【初始化仪表】成功后会被意外开测
                    if getattr(self, "_autostart_after_init", False):
                        self._autostart_after_init = False
                        self.log("[断点续测] 初始化失败，已取消「从头重新测」的自动开测")
                    self._set_status("出错，详见日志")
                    self.log("[错误]\n" + payload)
                    # 同上：错误提示不能是模态框，否则整夜无人确认会卡死主循环。
                    self._show_auto_notice("操作失败", payload[-800:], ms=60000)
        except queue.Empty:
            pass
        except Exception as _e:
            # 兜底：任何意外异常都不能终止 poll 循环
            import traceback as _tb
            try:
                self.log("[GUI] poll_queue 意外异常（已兜底，继续轮询）: %s\n%s" %
                         (type(_e).__name__, _tb.format_exc(limit=3)))
            except Exception:
                pass
        # 参数配置在外部被修改时自动同步 RF 口/下拉（测量中不刷新）
        try:
            self._maybe_reload_config()
        except Exception:
            pass
        # 队列还有积压就 10ms 后再来一轮，否则回到 80ms 常规节奏
        try:
            _backlog = not self.msg_queue.empty()
        except Exception:
            _backlog = False
        self.after(10 if _backlog else 80, self._poll_queue)

    # ---------------- Frame+Label 网格结果表（单元格级标红） ----------------
    # 每个单元格是独立 ttk.Label，FAIL 的单元格单独设红色 foreground。
    # 替代 Treeview：Treeview 只支持行级 tag 无法实现单元格级标红。

    # 冻结窗格：左上角固定区（表头行 + 左 3 列），主区双向滚动。
    # 用 4 个区域拼一张表：corner(固定) / 表头 Canvas(横向同步) /
    # 左列 Canvas(纵向同步) / 主 Canvas(双向，挂滚动条)。
    RESULT_PREFIX_COLS = 3

    def _build_result_grid(self, cfg):
        """构建四象限结果表：首行与左三列在双向滚动时保持不变。"""
        # 切制式时传进来的 cfg 还没有 bands（界面勾选在 band_vars 里），
        # 这里补齐，否则刚切到 GSM 会看到一列 PCL 都没有，开测后才突然出现。
        _cfg_for_pcls = dict(cfg)
        if is_gsm_rat() and not _cfg_for_pcls.get("bands"):
            _cfg_for_pcls["bands"] = [b for b, v in
                                      getattr(self, "band_vars", {}).items()
                                      if bool(v.get())]
            _cfg_for_pcls.setdefault("gsm_pcl_ranges",
                                     getattr(self, "gsm_pcl_ranges", None) or {})
        _gsm_pcls = (gsm_pcl_tags_for_cfg(_cfg_for_pcls)[0]
                     if is_gsm_rat() else None)
        if is_gsm_rat():
            set_gsm_pcl_context(gsm_pcl_tags_for_cfg(_cfg_for_pcls))
        headers = wide_headers(cfg.get("metrics"),
                               cfg.get("sens_power_mode", "high"),
                               bool(cfg.get("psu_enable", True)),
                               power_modes=configured_power_modes(cfg),
                               gsm_pcls=_gsm_pcls)
        self.wide_col_count = len(headers)
        # 组合固定区统一 4 列：Band/BW/Channel/Frequency。
        # GSM 的 PCL 已并入指标列后缀（Power@PCL5 等），不再单独占列。
        self._prefix_n = 4
        prefix_n = self._prefix_n
        # 表头固定按 2 行显示（header_display 产出「名称\n标注 (单位)」）。列宽必须
        # 容得下两行里较长的那一行，否则 Tk 会把该行再折一次 → 表头变 3 行
        # （"UL/DL Frequency" 这类长名称就会踩到）。这里用实际字体逐列量宽，
        # 固定区/指标区分别取最大值，并留 14px 内边距。
        _hdr_font = tkfont.nametofont("TkDefaultFont")
        try:
            _bold = tkfont.Font(font=_hdr_font)
            _bold.configure(weight="bold")
        except Exception:
            _bold = _hdr_font
        disp = [header_display(h) for h in headers]

        def _text_w(s):
            return max([_bold.measure(x) for x in str(s).split("\n")] or [0])

        self._prefix_w = max(96, max([_text_w(x) for x in disp[:prefix_n]] or [0]) + 14)
        self._metric_w = max(96, max([_text_w(x) for x in disp[prefix_n:]] or [0]) + 14)
        _body_h = RESULT_VISIBLE_ROWS * RESULT_ROW_H
        _left_w = prefix_n * self._prefix_w

        # --- 首次：四象限 Canvas + 滚动条（之后复用） ---
        if not hasattr(self, "_res_canvas") or self._res_canvas is None:
            self._corner = ttk.Frame(self.res_frame, width=_left_w,
                                     height=RESULT_HEADER_H)
            self._hdr_canvas = tk.Canvas(self.res_frame, highlightthickness=0,
                                         height=RESULT_HEADER_H)
            self._left_canvas = tk.Canvas(self.res_frame, highlightthickness=0,
                                          width=_left_w, height=_body_h)
            self._res_canvas = tk.Canvas(self.res_frame, highlightthickness=0,
                                         height=_body_h)
            self._res_hsb = ttk.Scrollbar(self.res_frame, orient="horizontal")
            self._res_vsb = ttk.Scrollbar(self.res_frame, orient="vertical")
            # 主 Canvas 滚动 → 同步表头横滚 / 左列纵滚 / 滚动条
            self._res_canvas.configure(
                xscrollcommand=self._on_res_xscroll,
                yscrollcommand=self._on_res_yscroll)
            # 滚动条反向驱动主 Canvas（其 scrollcommand 再同步另外两个）
            self._res_hsb.configure(
                command=lambda *a: self._res_canvas.xview(*a))
            self._res_vsb.configure(
                command=lambda *a: self._res_canvas.yview(*a))
            # 布局：row0 = 冻结表头行；row1 = 数据区；row2 = 横向滚动条
            self._corner.grid(row=0, column=0, sticky="nsew")
            self._hdr_canvas.grid(row=0, column=1, sticky="nsew")
            self._left_canvas.grid(row=1, column=0, sticky="nsew")
            self._res_canvas.grid(row=1, column=1, sticky="nsew")
            self._res_vsb.grid(row=1, column=2, sticky="ns")
            self._res_hsb.grid(row=2, column=1, sticky="ew")
            # 可视区尺寸变化后重新判断是否需要横向滚动条（列少时隐藏）
            self._res_canvas.bind("<Configure>", self._on_res_canvas_config, add="+")
            self.res_frame.grid_rowconfigure(0, weight=0, minsize=RESULT_HEADER_H)
            self.res_frame.grid_rowconfigure(1, weight=0, minsize=_body_h)
            self.res_frame.grid_columnconfigure(0, weight=0, minsize=_left_w)
            self.res_frame.grid_columnconfigure(1, weight=1)
            # 滚轮：普通→纵向，Shift→横向；绑定四个区域保证任意位置都能滚
            for w in (self._corner, self._hdr_canvas,
                      self._left_canvas, self._res_canvas):
                w.bind("<MouseWheel>", self._on_res_mousewheel)
                w.bind("<Shift-MouseWheel>", self._on_res_mousewheel)
        # 固定区宽度必须每次都跟着表头文本更新：
        # UL/DL Frequency 比 UL Frequency / DL Frequency 宽，首次全勾时算出的
        # _left_w 最大；若只在首次创建时设 width/minsize，取消勾选后 grid 第 0 列
        # 仍按旧的较大 minsize 占位，固定区与指标区之间就空出一列
        # （2026-12-04 截图：未勾灵敏度 / 只勾灵敏度时频率列右侧出现空白格）。
        self._corner.configure(width=_left_w)
        self._left_canvas.configure(width=_left_w)
        self.res_frame.grid_columnconfigure(0, weight=0, minsize=_left_w)
        # corner 是复用的 Frame：切制式会让 prefix_n 在 4(LTE) 与 5(GSM) 之间变化，
        # 多余列的旧 minsize 要清掉，否则同样会残留一列空白
        for _ci in range(prefix_n, prefix_n + 3):
            self._corner.grid_columnconfigure(_ci, minsize=0)
        # --- 销毁旧内容并重建 ---
        # 数据行不再使用 frame+Label（每行每列一个控件）：1581 组合 = 3.6 万控件，
        # 插入耗时上百秒；更致命的是 Canvas 内嵌窗口（create_window 的 frame）
        # 在 y 超过约 32767px 后不再渲染——1581 行 × 23px = 36363px，实测滚到底
        # 整片空白（用户反馈"测到一定数量就不显示"）。
        # 改为 Canvas 原生 item：文本/矩形不是窗口，36000px 处仍正常显示；
        # 且只渲染可视行（见 _sync_visible_rows），item 总数恒定，插入 O(1)。
        for cv in (self._res_canvas, self._left_canvas, self._hdr_canvas):
            cv.delete("all")
        for name in ("_grid_frame", "_left_frame", "_hdr_frame"):
            old = getattr(self, name, None)
            if old is not None:
                try:
                    old.destroy()
                except Exception:
                    pass
        # 兼容旧属性名：置空避免残留引用（数据已改由 canvas item 承载）
        self._grid_frame = None
        self._left_frame = None
        for w in self._corner.winfo_children():
            w.destroy()
        self._hdr_frame = ttk.Frame(self._hdr_canvas)      # 指标列表头（数量少，仍用控件）
        self._hdr_canvas.create_window((0, 0), window=self._hdr_frame, anchor="nw")
        # 数据容器：全量数据留在内存，canvas 上只画可视行
        self._rows = []          # [(wide_vals, fail_flags), ...]
        self._items = {}         # 行号 -> [(canvas, item_id), ...]
        self._grid_row = 0       # 已接收行数（= len(self._rows)）
        self._auto_follow = True  # 是否跟随最新行（用户上翻查看历史时置 False）
        self._metric_cols = max(0, len(headers) - prefix_n)
        try:
            self._cell_font = tkfont.nametofont("TkDefaultFont")
        except Exception:
            self._cell_font = "TkDefaultFont"

        # 冻结表头：固定区（Band/BW/Channel/Frequency[/PCL]）放 corner，其余放 hdr_frame
        # wraplength 锁定表头不撑宽列（如 "LCRB @ RBstart" 会把列撑到 101px，
        # 导致表头与数据行错开）；表头/数据四区列宽必须逐列相等。
        # disp / _bold 已在函数开头算好（列宽也是据此量的）。
        for ci, h in enumerate(disp[:prefix_n]):
            ttk.Label(self._corner, text=h, font=_bold, anchor="center",
                      justify="center", relief="solid", borderwidth=1,
                      wraplength=self._prefix_w - 6,
                      background="#e8e8e8").grid(
                row=0, column=ci, sticky="nsew", padx=1, pady=1)
        for ci, h in enumerate(disp[prefix_n:]):
            ttk.Label(self._hdr_frame, text=h, font=_bold, anchor="center",
                      justify="center", relief="solid", borderwidth=1,
                      wraplength=self._metric_w - 6,
                      background="#e8e8e8").grid(
                row=0, column=ci, sticky="nsew", padx=1, pady=1)
        # 表头高度按实际行数自适应（场景标注 2 行，窗口字体放大时也不会裁字）
        _nlines = max((len(x.split("\n")) for x in disp), default=2)
        hdr_h = max(RESULT_HEADER_H, _nlines * RESULT_HEADER_LINE_H + 6)
        try:
            self._hdr_canvas.configure(height=hdr_h)
            self.res_frame.grid_rowconfigure(0, weight=0, minsize=hdr_h)
        except Exception:
            pass
        # 列宽固定：表头（corner / hdr_frame）按控件列宽；数据行按像素坐标直接绘制，
        # 两者共用同一组列宽，保证表头与数据逐列对齐。
        nm = max(0, len(headers) - prefix_n)
        for fr, count, w in ((self._corner, prefix_n, self._prefix_w),
                             (self._hdr_frame, nm, self._metric_w)):
            for ci in range(count):
                fr.columnconfigure(ci, minsize=w, weight=0)
        for fr in (self._corner, self._hdr_frame):
            fr.rowconfigure(0, minsize=hdr_h, weight=0)
        # 表头尺寸变化（字体/列数）→ 重判横向滚动条与可视行
        def _cfg(_evt=None):
            self.after_idle(self._update_res_hsb)
            self.after_idle(self._sync_visible_rows)
        self._hdr_frame.bind("<Configure>", _cfg)
        for cv in (self._res_canvas, self._left_canvas):
            cv.bind("<Configure>", _cfg, add="+")
        self._sync_scrollregion()
        # 列数变化后立刻判断横向滚动条；首次渲染后再判一次（窗口尚未映射时宽度为1）
        self._sync_res_hsb_now()
        self.after_idle(self._update_res_hsb)
        # 重建列会清空数据行，纵向位置回到顶部
        self.after_idle(self._scroll_res_to_top)
        # 滚轮铺满整个「测试结果」框（表头/左列/滚动条/边框留白），指针停哪都能滚；
        # 每次重建都铺一遍，因为表头 Frame 等子控件是销毁重建的新对象
        self._bind_res_wheel(self.res_frame)

    def _bind_res_wheel(self, wgt):
        """递归把滚轮绑到结果区每个控件上（普通→纵向，Shift→横向）。"""
        try:
            wgt.bind("<MouseWheel>", self._on_res_mousewheel)
            wgt.bind("<Shift-MouseWheel>", self._on_res_mousewheel)
        except tk.TclError:
            return
        for _c in wgt.winfo_children():
            self._bind_res_wheel(_c)

    def _on_res_xscroll(self, first, last):
        self._res_hsb.set(first, last)
        self._hdr_canvas.xview_moveto(float(first))

    def _on_res_yscroll(self, first, last):
        self._res_vsb.set(first, last)
        self._left_canvas.yview_moveto(float(first))
        # 是否停在底部 → 决定有新行时是否自动跟随；用户上翻看历史时不打扰
        try:
            self._auto_follow = float(last) >= 0.999
        except (TypeError, ValueError):
            self._auto_follow = True
        # 虚拟化：滚动后重算可视行（只增删进出视口的行）
        self.after_idle(self._sync_visible_rows)

    def _scroll_res_to_latest(self):
        """结果行更新后自动滚到最新一行（冻结左列由 yscrollcommand 同步）。

        虚拟化后不能依赖 frame 的 <Configure> 撑大 scrollregion，
        必须先按行数更新 scrollregion 再 yview_moveto(1.0)，否则滚不到底部。
        """
        cv = getattr(self, "_res_canvas", None)
        if cv is None:
            return
        try:
            self._sync_scrollregion()
            cv.yview_moveto(1.0)
            self._auto_follow = True
            self._sync_visible_rows()
        except Exception:
            pass

    def _scroll_res_to_top(self):
        """清空数据行后回到顶部。"""
        cv = getattr(self, "_res_canvas", None)
        if cv is None:
            return
        try:
            cv.yview_moveto(0.0)
            self._auto_follow = True
            self._sync_visible_rows()
        except Exception:
            pass

    def _on_res_canvas_config(self, _evt=None):
        """可视区尺寸变化后重判横向滚动条并重算可视行。"""
        self.after_idle(self._update_res_hsb)
        self.after_idle(self._sync_visible_rows)

    def _sync_scrollregion(self):
        """按行数/列数设置三个 canvas 的滚动范围。

        虚拟化后画布上只有可视行的 item，bbox("all") 不再代表整张表，
        滚动范围必须用「行数 × 行高」「列数 × 列宽」计算。

        表头 canvas 也必须显式设 scrollregion：不设时 Tk 把它当成不可滚动的
        定长画布，xview 永远是 (0,1)，xview_moveto 无效 → 数据左右滑动时
        表头纹丝不动（实际就是表头与数据错开）。
        """
        try:
            h = max(len(self._rows) * RESULT_ROW_H, 1)
            wl = max(getattr(self, "_prefix_n", 3) * self._prefix_w, 1)
            wm = max(self._metric_cols * self._metric_w, 1)
            self._left_canvas.configure(scrollregion=(0, 0, wl, h))
            self._res_canvas.configure(scrollregion=(0, 0, wm, h))
            # 表头与主区共用同一内容宽度，比例→像素的换算才能逐列对齐；
            # 高度取表头自身高度，保证表头不会被纵向拖动。
            bb = self._hdr_canvas.bbox("all")
            hdr_h = bb[3] if bb else RESULT_HEADER_H
            self._hdr_canvas.configure(scrollregion=(0, 0, wm, max(hdr_h, 1)))
        except Exception:
            pass

    def _visible_rows(self):
        """返回当前视口对应的行号区间 [first, last)，上下各留 4 行缓冲。"""
        n = len(getattr(self, "_rows", ()) or ())
        if not n:
            return 0, 0
        cv = getattr(self, "_res_canvas", None)
        if cv is None:
            return 0, 0
        try:
            h = max(cv.winfo_height(), RESULT_ROW_H)
            top = cv.canvasy(0)
        except Exception:
            return 0, min(n, 8)
        first = int(top // RESULT_ROW_H) - 4
        last = int((top + h) // RESULT_ROW_H) + 5
        return max(0, first), min(n, max(last, first + 1))

    def _render_row(self, r):
        """把第 r 行画到两个 canvas 上（矩形 + 文本，均为原生 item）。"""
        vals, flags = self._rows[r]
        y = r * RESULT_ROW_H
        bg = "#ffffff" if r % 2 == 0 else "#fafafa"
        prefix_n = getattr(self, "_prefix_n", 3)
        ids = []
        n = min(len(vals), self.wide_col_count)
        for ci in range(n):
            text = "" if vals[ci] is None else str(vals[ci])
            bad = bool(ci < len(flags) and flags[ci])
            # 空指标值（BLER 统计无效导致该功率档无结果）：整格填红，
            # 与「超限仅红字」区分，滚到该行一眼就能看出是哪格没数据。
            missing = ci >= prefix_n and not text.strip()
            cell_bg = "#ffc7ce" if missing else bg
            if ci < prefix_n:
                cv, x, w = self._left_canvas, ci * self._prefix_w, self._prefix_w
            else:
                cv = self._res_canvas
                x = (ci - prefix_n) * self._metric_w
                w = self._metric_w
            ids.append((cv, cv.create_rectangle(
                x + 1, y + 1, x + w - 1, y + RESULT_ROW_H - 1,
                fill=cell_bg, outline="#d9d9d9")))
            ids.append((cv, cv.create_text(
                x + w // 2, y + RESULT_ROW_H // 2 + 1, text=text, anchor="center",
                fill="#d32f2f" if bad else "#333333", font=self._cell_font)))
        self._items[r] = ids

    def _sync_visible_rows(self):
        """只保留视口内的行 item：滑出即删、滑入即画（item 总数恒定）。"""
        if not hasattr(self, "_items") or not hasattr(self, "_rows"):
            return
        if not self._rows:
            return
        first, last = self._visible_rows()
        want = set(range(first, last))
        # 批量删除（逐个 delete 每个 item 一次 Tcl 调用，滚动时明显发涩）
        drop = [r for r in self._items if r not in want]
        if drop:
            left_ids, res_ids = [], []
            for r in drop:
                for cv, iid in self._items.pop(r):
                    if cv is self._left_canvas:
                        left_ids.append(iid)
                    else:
                        res_ids.append(iid)
            try:
                if left_ids:
                    self._left_canvas.delete(*left_ids)
                if res_ids:
                    self._res_canvas.delete(*res_ids)
            except Exception:
                pass
        for r in range(first, last):
            if r not in self._items and r < len(self._rows):
                self._render_row(r)

    def _set_result_row(self, idx, wide_vals, fail_flags):
        """替换第 idx 行（1 基）：两段式 RX 段是同一组合的第二份结果。

        RX 段只补灵敏度，不能像 TX 段那样再追加一行——否则同一组合在结果表里
        出现两行（一行只有 TX、一行全都有），报告和界面就对不上了。
        """
        if not hasattr(self, "_rows") or idx <= 0 or idx > len(self._rows):
            return
        r = idx - 1
        self._rows[r] = (list(wide_vals), list(fail_flags))
        # 只重画该行：先删旧 item，再按需重画（不在视口内就等滚到时再画）
        ids = self._items.pop(r, None)
        if ids:
            try:
                _left = [iid for cv, iid in ids if cv is self._left_canvas]
                _res = [iid for cv, iid in ids if cv is not self._left_canvas]
                if _left:
                    self._left_canvas.delete(*_left)
                if _res:
                    self._res_canvas.delete(*_res)
            except Exception:
                pass
            self._render_row(r)

    def _update_res_hsb(self):
        """指标列总宽 > 可视宽度才显示横向滚动条；否则隐藏并归零横向偏移。

        虚拟化后内容宽度不能取自 bbox("all")（只有可视行），改用列宽×列数，
        并取表头实际宽度（字体放大时表头可能略宽）作为下限。
        """
        cv = getattr(self, "_res_canvas", None)
        hsb = getattr(self, "_res_hsb", None)
        if cv is None or hsb is None:
            return
        try:
            bb_hdr = self._hdr_canvas.bbox("all")
            content_w = max(self._metric_cols * self._metric_w,
                            bb_hdr[2] if bb_hdr else 0)
            view_w = cv.winfo_width()
            if view_w <= 1 or content_w <= 0:
                return
            need = content_w > view_w + 2
            shown = bool(hsb.winfo_ismapped())
            if need and not shown:
                hsb.grid(row=2, column=1, sticky="ew")
            elif not need and shown:
                hsb.grid_remove()
                # 隐藏滚动条时回到最左，避免停在不可见的滚动位置
                cv.xview_moveto(0.0)
                self._hdr_canvas.xview_moveto(0.0)
            self._sync_scrollregion()
        except Exception:
            pass

    def _sync_res_hsb_now(self):
        """列重建后立即按新内容宽度刷新横向滚动条可见性与可视行。"""
        try:
            self._res_canvas.update_idletasks()
            self._update_res_hsb()
            self._sync_visible_rows()
        except Exception:
            pass

    def _on_res_mousewheel(self, event):
        """Shift+滚轮 → 水平滚动；普通滚轮 → 垂直滚动（主 Canvas 同步冻结区）。

        返回 "break" 阻止 ttk 滚动条等类绑定再滚一次（否则落在滚动条上会双倍跳动）。
        """
        steps = wheel_scroll_steps(self._res_canvas, event)
        if not steps:
            return "break"
        if event.state & 0x1:  # Shift 按下：横向看更多指标列
            self._res_canvas.xview_scroll(-steps, "units")
        else:
            self._res_canvas.yview_scroll(-steps, "units")
        return "break"

    def _append_result_row(self, wide_vals, fail_flags):
        """追加一行数据：写入内存 + 只渲染可视行（Canvas 原生 item，不创建控件）。

        之前的实现每格一个 ttk.Label，1581 组合 = 3.6 万控件：插入耗时上百秒，
        且 Canvas 内嵌窗口在 y > 32767px 后不渲染（约 1425 行后整片消失）。
        现在画布 item 总数只与视口高度相关，行数再多也不变慢、不会消失。
        """
        if not hasattr(self, "_rows"):
            return
        self._rows.append((list(wide_vals), list(fail_flags)))
        self._grid_row = len(self._rows)
        self._sync_scrollregion()
        if getattr(self, "_auto_follow", True):
            # 停在底部：跟随最新行
            self._scroll_res_to_latest()
        else:
            # 用户正在上翻查看历史：只补画进入视口的行，不抢滚动位置
            self._sync_visible_rows()

    def _clear_result_rows(self):
        """清空数据行（保留冻结表头与左列区结构）。"""
        if not hasattr(self, "_items"):
            return
        for ids in self._items.values():
            for cv, iid in ids:
                try:
                    cv.delete(iid)
                except Exception:
                    pass
        self._items.clear()
        self._rows.clear()
        self._grid_row = 0
        self._sync_scrollregion()
        self.after_idle(self._scroll_res_to_top)

    def _rebuild_result_columns(self, cfg):
        """按本次勾选指标 + 灵敏度功率档重建结果表列。"""
        self._build_result_grid(cfg)

    def _show_result(self, result):
        self.last_result = result
        # 结果行已在测量过程中实时逐行插入，这里不再清空重填（避免闪烁）
        exp = result.get("export") or {}
        n = len(result["items"])

        # 耗时信息写入状态栏（结果区不再预留空 Label 行，去掉红框所示空白）
        _el = result.get("elapsed_str") or ""
        _elapsed_text = ""
        if _el:
            _elapsed_text = "  总耗时 %s（%.1fs）  平均 %.1fs/组合" % (
                _el, result.get("elapsed_sec", 0),
                (result.get("elapsed_sec", 0) / n) if n else 0)
            try:
                self.elapsed_label.config(text=_elapsed_text.strip())
            except Exception:
                pass

        if exp.get("ok"):
            self._set_status("测量完成：%d 组合，报告已生成 %s / %s%s" %
                    (n, exp.get("xlsx"), exp.get("txt"), _elapsed_text))
            self.log("[导出] XLSX: %s" % exp.get("xlsx"))
            self.log("[导出] TXT : %s" % exp.get("txt"))
            if exp.get("err"):
                self.log("[导出提示] %s" % exp["err"])
            if result.get("all_invalid"):
                # 数据全无效时绝不能提示"测试完成"，避免误导用户
                self._set_status("测量失败：CMW 上行测量全为无效值")
                # 取首个组合的 Reliability 诊断，给出精确原因
                first = result["items"][0]["data"] if result["items"] else {}
                diag = first.get("diagnosis") or diagnose_reliability(
                    first.get("reliability"), result.get("cfg") or {})
                # 失败弹窗是原生模态框：可能整夜没人点，先挂起看门狗再弹
                self._watchdog_hold(3600.0)
                messagebox.showerror(
                    "测量失败 — 上行信号无效（见 Reliability 诊断）",
                    "%d 个组合的 CMW 上行测量结果全部为无效值（INV/NAV），"
                    "本次数据不可用，未据此判定指标。\n\n"
                    "Reliability=%s：%s\n\n%s\n\n"
                    "（报告已导出仅供排查：%s）" %
                    (n, first.get("reliability"),
                     first.get("reliability_text", ""), diag, exp.get("txt")))
            else:
                # 测试完成提示（第 3 项需求）：改用非模态自动消失横幅——原生
                # messagebox 会停掉 after 轮询，长跑结束时没人点弹窗，看门狗会
                # 把它误报成主循环阻塞（2026-12-01 误报 8h24m 实证）。横幅 30s
                # 自动关，也可点「确定」提前关；状态栏与日志里同样留有结论。
                self._show_auto_notice(
                    "测试完成",
                    "全部 %d 个组合（频段×带宽×低/中/高信道）测量完成。\n\n"
                    "Excel: %s\nTXT: %s\n\n结果已显示在上方表格（指标按列）。" %
                    (n, exp.get("xlsx"), exp.get("txt")), ms=30000)
        else:
            self._set_status("测量完成，但导出失败: %s" % exp.get("err", ""))
            self._watchdog_hold(3600.0)
            messagebox.showwarning("测量完成但导出失败",
                                   "测量已完成，但报告导出失败：\n%s" % exp.get("err", ""))
        if self.run_log:
            self.run_log.section("测量结果：%d 组合" % n)
            for it in result["items"]:
                self.run_log.write(" | ".join(str(x) for x in it.get("wide", [])))

    # ---------------- 关闭 ----------------
    def _recover_leftover_checkpoint(self):
        """启动时若发现上次未跑完的断点，后台重建一份带图的 *_recovered.xlsx。

        针对「掉电/任务管理器强杀」这类来不及执行关闭逻辑的情况：数据本身在
        jsonl 里没丢，但没人看得懂，这里自动转成正常 xlsx（含灵敏度图示）。
        与自动续测互不影响：续测仍从断点继续，恢复报告只是给当前已完成部分留档。
        """
        try:
            st = read_checkpoint()
        except Exception:
            return
        if not st or int(st.get("done") or 0) <= 0:
            return
        # 已有不比断点旧的恢复报告就不重复生成（每次启动都重建太浪费）
        try:
            _pfx = rat_file_prefix((st.get("cfg_slim") or {}).get("rat"))
            _rep = os.path.join(RESULT_DIR, "%s_%s_recovered.xlsx"
                                % (_pfx, st.get("stamp") or ""))
            if os.path.isfile(_rep) and \
                    os.path.getmtime(_rep) >= os.path.getmtime(checkpoint_path()):
                return
        except OSError:
            pass

        def _job():
            try:
                export_checkpoint_report("检测到未完成的断点，启动时恢复", log=self.log)
            except Exception as exc:
                try:
                    self.log("[恢复] 启动恢复报告失败：%s" % exc)
                except Exception:
                    pass

        try:
            threading.Thread(target=_job, daemon=True).start()
        except Exception:
            pass

    def _on_close(self):
        if self.busy:
            # 直接关窗口是唯一的中止方式：断点已在每个组合结束时落盘。
            # 这里再补一份带「灵敏度图示」的 *_recovered.xlsx，保证关掉后马上能看
            # 完成部分的曲线（不必等下次启动、也不必手工读断点）。
            try:
                self._set_status("正在导出完成部分的恢复报告…")
                self.update_idletasks()
                self._export_live_recovery("测量中关闭工具")
            except Exception as exc:
                try:
                    self.log("[导出] 关闭时应急导出失败：%s" % exc)
                except Exception:
                    pass
            try:
                _st = read_checkpoint()
                if _st:
                    self.log("[断点] 测量中关闭工具：已完成 %d/%d 的断点已保存，"
                             "下次启动会自动接着测" % (_st["done"], _st["total"]))
                else:
                    self.log("[断点] 测量中关闭工具：还没有完成的组合，无断点可续")
            except Exception:
                pass
        self.save_settings()
        self.disconnect()
        if self.run_log:
            self.run_log.write("工具关闭")
            self.run_log.close()
        self.destroy()


# 变量名 -> 变量对象映射（供 _read_cfg 数值校验）
_VAR_MAP = {
    "enp": "enp_var", "eatt": "eatt_var", "umar": "umar_var",
    "rsrp": "rsrp_var", "pmax": "pmax_var",
    "sens_start": "sens_start_var", "sens_stop": "sens_stop_var",
    "sens_step": "sens_step_var", "sens_near": "sens_near_var",
    "sens_coarse": "sens_coarse_var",
    "sens_hotspot_margin": "sens_hotspot_margin_var",
    "sens_hotspot_span": "sens_hotspot_span_var",
    "sens_throughput": "sens_throughput_var",
    "bler_timeout": "bler_timeout_var", "tpc_settle": "tpc_settle_var",
}


def main():
    app = App()

    def _recover_on_exit():
        # 兜底：窗口关闭逻辑没走到（主线程异常 / 解释器退出）时，进程退出前
        # 再试一次带图应急导出；_on_close 已成功导出过就不重复写
        try:
            if getattr(app, "busy", False) and \
                    not getattr(app, "_recovery_written", False):
                app._export_live_recovery("进程异常退出")
        except Exception:
            pass

    atexit.register(_recover_on_exit)
    app.mainloop()


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        if getattr(sys, "frozen", False):
            # windowed exe 无控制台：自检输出写到 temp/selftest_result.txt，
            # 不落在根目录（根目录只保留必要文件，中间产物统一进 temp/）
            import io as _io
            _tmpdir = os.path.join(APP_DIR, "temp")
            try:
                os.makedirs(_tmpdir, exist_ok=True)
            except Exception:
                pass
            _buf = _io.StringIO()
            _old = sys.stdout
            sys.stdout = _buf
            _ok = True
            try:
                run_selftest()
            except SystemExit as _e:
                _ok = _e.code in (0, None)
            except Exception:
                import traceback as _tb
                _tb.print_exc(file=_buf)
                _ok = False
            finally:
                sys.stdout = _old
            try:
                with open(os.path.join(_tmpdir, "selftest_result.txt"),
                          "w", encoding="utf-8") as _f:
                    _f.write(_buf.getvalue() or
                             ("selftest %s" % ("OK" if _ok else "FAIL")))
            except Exception:
                pass
            sys.exit(0 if _ok else 1)
        run_selftest()
    elif "--loss-table" in sys.argv:
        # 按粗粒度锚点重算 FDC 损耗表（1 位小数）；可带一个参数覆盖 2 GHz 损耗值
        _i = sys.argv.index("--loss-table")
        _ref = LOSS_MODEL_REF_DB
        if len(sys.argv) > _i + 1:
            try:
                _ref = float(sys.argv[_i + 1])
            except ValueError:
                pass
        print(recommend_loss_report(_ref))
        if getattr(sys, "frozen", False):
            # windowed exe 无控制台：把结果写到 exe 同目录，方便复制
            try:
                _p = os.path.join(APP_DIR, "freq_loss_segments.txt")
                with open(_p, "w", encoding="utf-8") as _f:
                    _f.write(recommend_loss_report(_ref) + "\n")
            except Exception:
                pass
    elif "--enhance-xlsx" in sys.argv:
        # 给旧版导出的结果报告补「空值标橙 + 超限标红 + 分频段灵敏度图表」，
        # 默认另存为 *_enhanced.xlsx，不覆盖原文件、不重跑测量。
        _i = sys.argv.index("--enhance-xlsx")
        _paths = [a for a in sys.argv[_i + 1:] if not a.startswith("--")]
        if not _paths:
            print("用法: python cmw500_multirat_tool.py --enhance-xlsx <xlsx> [xlsx ...]")
            sys.exit(2)
        _results = [enhance_existing_xlsx(p) for p in _paths]
        for _ok, _msg in _results:
            print("%s %s" % ("OK  " if _ok else "FAIL", _msg))
        if getattr(sys, "frozen", False):
            try:
                _dir = os.path.join(APP_DIR, "temp")
                os.makedirs(_dir, exist_ok=True)
                with open(os.path.join(_dir, "enhance_result.txt"), "w",
                          encoding="utf-8") as _f:
                    _f.write("\n".join("%s %s" % ("OK" if _o else "FAIL", _m)
                                       for _o, _m in _results) + "\n")
            except Exception:
                pass
        sys.exit(0 if all(_o for _o, _m in _results) else 1)
    elif "--demo" in sys.argv:
        run_demo()
    else:
        main()

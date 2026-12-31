#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""温箱（高低温试验箱）程控驱动。

资料来源：docs/Temperature chamber/
  · TH1200      —— MODBUS-RTU 从站（9600 8N1，站号由 D8121 设定，默认 1）
                   通讯地址/部分单温度指令.docx + 通讯地址原本.xlsx：
                   温度PV = D536 (0x0218, 读寄存器 0x03, 0.1℃)
                   温度SV = D1870 (0x074E, 写单个寄存器 0x06)
                   定值启动 = M1200 (0x04B0) + M212 (0x00D4) 写单线圈 0x05 FF00
                   定值停止 = M1200 OFF + M213 (0x00D5) ON
                   温度控制方式 = M1204 (0x04B4) ON（单温度）
                   温度到计时 = M1205 (0x04B5) ON
  · ESPEC SH/SU —— ASCII 协议（RS-485 / RS-232，19200/9600/4800，8N1 或按面板）
                   SH-1 rs485.pdf + A系列_20150902_通信协议.pdf：
                   "1,MON?"      -> "23.5,85,CONSTANT,0"（首值为实测温度）
                   "1,TEMP?"     -> "23.0,85.0,100.0,0.0"（次值为设定温度）
                   "1,TEMP,S23.0" -> "OK : 1, TEMP, S23.0"
                   "1,POWER,ON"  -> "OK : 1, POWER, ON"（启动定值运行）
                   "1,POWER,OFF" -> "OK : 1, POWER, OFF"
  · Vostch VT4002 —— 手册未公布寄存器表，按 MODBUS-RTU 兼容实现，
                   寄存器可由 config.json 的 chamber_registers 覆盖。
  · TestEquity 115 —— Watlow F4 温度控制器，MODBUS-RTU（9600 8N1，站号1，
                   DB9 用 null-modem 交叉线，2/3 交叉；本机仅 RS-232C，
                   无 LAN 口，GPIB(TE-1052)/Ethernet(TE-1055) 均为外置转接盒选件）。
                   来源：TestEquity Model 115 Operation
                   and Service Manual + Sample 16-bit Modbus Packet：
                   实测温度 = 寄存器 100 (0x0064)，功能码 03，÷10=℃（有符号补码）
                   设定温度 = 寄存器 300 (0x012C)，功能码 06，目标℃×10 补码
                   写设定值即启动控温，无独立启停线圈。
                   注：与 docs/温补/Log 参考工具日志帧完全一致。
  · hengbang    —— 参考工具 TempSignalTool 的 MODBUS-RTU 温箱（9600 8N1 站号1）：
                   读寄存器 0x000A / 写寄存器 0x003C，0.1℃ 有符号补码，写设定即控温。
                   同套参考工具还有 HT48C / boyi107 / VT4002（均用 TH1200 寄存器）与
                   Espec（ASCII：TEMP,S / TEMP?），已分别由对应型号覆盖。

传输层：串口（pyserial）或 TCP（RS-485/232 转网口透传，裸 socket 收发原始帧）。

串口线序（手册引脚定义 vs 现场实测，详见 chamber_cable_guide()）：
  · ESPEC SH/SU（含 SH-242）  —— 手册 DCE(2=TxD,3=RxD,全握手) 要求直连；
                                  现场 SH-242 端口/线材等效 DTE，须 TX/RX 交叉(2↔3)
  · TestEquity 115(Watlow F4) —— 手册 DTE(2=RxD,3=TxD,3线) 要求交叉；
                                  现场线缆已内置交叉，直连、不需再交叉
  · Vostch VT4002             —— 手册 RS-232 交叉(2↔3)；RS-485/422 15针直连一一对应；未实测
  · TH1200 / hengbang         —— RS-485 两线 A/B（MODBUS-RTU），无 TX/RX 交叉概念
  统一物理准则：一端 TxD 接另一端 RxD、GND 共地；RS-485 则 A↔A、B↔B。
"""

import re
import socket
import time

try:
    import serial
except ImportError:
    serial = None


# 温箱型号能力表：接口、默认串口参数、协议、温补分辨率
CHAMBER_MODELS = {
    "TH1200": {
        "protocol": "modbus_rtu",
        "short": "MODBUS-RTU 串口，写 0x074E 设定/读 0x0218 实测",
        "link_modes": ("串口",),
        "baud": 9600, "bytesize": 8, "parity": "N", "stopbits": 1,
        "addr": 1,
        "pv_scale": 10.0,     # 温度显示值 / 10 = ℃
        "sv_scale": 1.0,      # 温度设定值：0x0019=25 -> 25℃
        "cable_tag": "未实测(MODBUS)",
        "cable": "TH1200：说明书仅给通讯协议/波特率/站号设定，未公布串口引脚定义，现场未实测。"
                 "MODBUS-RTU 通常为 RS-485 两线(A/B)：A↔A、B↔B、GND 共地，不存在 TX/RX 交叉，"
                 "读温无响应时对调 A/B 即可；若经 RS-232↔RS-485 转换器，按转换器标注接线。",
        "registers": {
            "pv": 0x0218,     # D536 温度PV值
            "sv_read": 0x0010,  # D16  温度SV值（只读）
            "sv_write": 0x074E,  # D1870 温度设定值
            "coil_temp_mode": 0x04B4,  # M1204 温度控制方式
            "coil_start": 0x04B0,      # M1200 定值运行
            "coil_jump_start": 0x00D4, # M212  启动画面跳转
            "coil_stop": 0x04B0,       # M1200 OFF
            "coil_jump_stop": 0x00D5,  # M213  停止画面跳转
        },
        "tip": "TH1200（MODBUS-RTU，9600 8N1，站号默认 1）：\n"
               "• 读温度PV：01 03 02 18 00 01（D536，÷10=℃）\n"
               "• 设温度SV：01 06 07 4E <值>（D1870）\n"
               "• 启动：M1204/M1200/M212 置 ON；停止：M1200 OFF + M213 ON",
    },
    "ESPEC SH/SU": {
        "protocol": "espec_ascii",
        "short": "含 SH-242；RS-232C ASCII，支持串口/串口服务器 LAN",
        "link_modes": ("串口", "LAN"),   # LAN 走串口服务器/网口透传（填 IP:端口，默认 4001）
        "baud": 9600, "bytesize": 8, "parity": "N", "stopbits": 1,
        "addr": 1,
        "eol": "\r\n",
        "cable_tag": "需 TX/RX 交叉(现场已验证)",
        "cable": "ESPEC SH/SU（含 SH-242）手册 DB9 定义（通讯协议RS232 RS485 GPIB(E).pdf §4.1 表4.1，"
                 "温箱侧=DCE）：2=SD(TxD)、3=RD(RxD)、4=DR(DSR)、5=SG(GND)、6=ER(DTR)、"
                 "7=CS(CTS)、8=RS(RTS)，2/3/4/5/6/7/8 全用到，手册要求 straight/modem 直连线。\n"
                 "现场 SH-242 实测必须 TX/RX 交叉（2↔3）才通，说明现场端口/线材等效 DTE，"
                 "与手册表4.1 相反；按现场标签接线，用全 9 芯线保证 DSR/DTR/CTS/RTS 握手全通，"
                 "3 芯线会因握手悬空不回数据。读温无响应优先对调 2↔3。\n"
                 "若接 RS-485 选件（DB9 表4.2 / SH-1 rs485 表5.1）：1=SD+(A)、2=SD-(B)、"
                 "3=RD+(A)、4=RD-(B)、5/6=GND，收发 A/B 对应连接，无 TX/RX 交叉概念。",
        "tip": "ESPEC SH/SU 系列（含 SH-242，RS-232C/RS-485 ASCII，地址 1~16）：\n"
               "• 【线序】现场 SH-242 需 TX/RX 交叉（2↔3）；详见温箱型号悬停提示\n"
               "• 读温度：1,MON? -> 23.5,85,CONSTANT,0（首值实测℃）\n"
               "• 读设定：1,TEMP? -> 23.0,85.0,100.0,0.0（次值目标℃）\n"
               "• 设温度：1,TEMP,S23.0 -> OK : 1,TEMP,S23.0\n"
               "• 启动/停止：1,POWER,ON / 1,POWER,OFF\n"
               "• 面板 RS-232C 设定1：9600 / 无奇偶；设定2：8bit / 1bit停止 /\n"
               "  CR+LF / 标准(STD)协议 / 回声OFF；电脑 USB 转串口线必须 TX/RX 交叉\n"
               "  （2↔3）接 RS-232C 口（现场 SH-242 实测，详见温箱型号悬停提示）\n"
               "• STD 协议 RS-232C 命令不带地址（MON?/TEMP, S23.0/POWER,ON），\n"
               "  旧 RS-485 带地址（1,MON?）；连接时自动探测并锁定，两种都兼容\n"
               "• 连接成功后自动发 POWER,ON 进入定值运行，无需面板手动切「运行中」\n"
               "  发完一条等响应再发下一条（监控 ≥0.3s，设定 ≥0.5s）\n"
               "• LAN：经串口服务器/网口透传（填 IP 或 IP:端口，默认 4001）发同样 ASCII 帧；\n"
               "  若直连 SH-242 原生以太网口（HTTP 网页口）则非透传，须用串口服务器",
    },
    "Vostch VT4002": {
        "protocol": "modbus_rtu",
        "short": "MODBUS-RTU 串口，寄存器同 TH1200",
        "link_modes": ("串口",),
        "baud": 9600, "bytesize": 8, "parity": "N", "stopbits": 1,
        "addr": 1,
        "pv_scale": 10.0,
        "sv_scale": 1.0,
        "cable_tag": "手册:RS232交叉/RS485直连(未实测)",
        "cable": "Vostch VT4002 手册定义（VT4002_climate_chamber.pdf §3.3.3.1~2 p15，现场未实测）：\n"
                 "· RS-232C（DB25 选件，配原装 881228 转 DB9）：PC 2↔System 3、PC 3↔System 2、"
                 "GND 7↔7，即 TX/RX 必须交叉（null-modem），温箱侧等效 DTE。\n"
                 "· RS-485/RS-422（15 针 D-sub）：1=GND、2=Tx+/Rx+、4=Rx+/Tx+、"
                 "9=Tx-/Rx-、11=Rx-/Tx-，两端同号一一对应直连，无交叉。\n"
                 "本机工具按 MODBUS-RTU 走寄存器兼容 TH1200；若用 RS-485 两线则 A↔A、B↔B，"
                 "反接时对调；以【读温】能返回温度为准确认。",
        "registers": {
            "pv": 0x0218, "sv_read": 0x0010, "sv_write": 0x074E,
            "coil_temp_mode": 0x04B4, "coil_start": 0x04B0,
            "coil_jump_start": 0x00D4, "coil_stop": 0x04B0,
            "coil_jump_stop": 0x00D5,
        },
        "tip": "Vostch VT4002（MODBUS-RTU 兼容，默认 9600 8N1，站号 1）：\n"
               "• 手册未含寄存器表，默认沿用 TH1200 寄存器（同参考工具 HT48C / boyi107：\n"
               "  写 0x074E / 读 0x0218 / 停止 0x00D5+0x04B0）；\n"
               "  若实际机台不同，可在 config.json 的 chamber_registers 覆盖。",
    },
    "TestEquity 115": {
        "protocol": "modbus_rtu",
        "short": "Watlow F4；MODBUS-RTU 串口，本机无 LAN 口",
        "link_modes": ("串口",),   # 本机仅 RS-232C；TE-1055 为外置转接盒选件，现场未装
        "baud": 9600, "bytesize": 8, "parity": "N", "stopbits": 1,
        "addr": 1,
        "pv_scale": 10.0,     # 实测寄存器 ÷10 = ℃（有符号补码，小数隐含）
        "sv_scale": 10.0,     # 设定 = 目标℃ × 10（有符号补码）
        "signed": True,       # 负温度用 16 位二补码
        "no_start_stop": True,  # 写设定温度即启动控温，无独立启停线圈
        "cable_tag": "直连,不需交叉(现场已验证)",
        "cable": "TestEquity 115（Watlow F4）手册定义（Model115 §4-13 / F4 User's Manual 图12.10c）："
                 "F4 端子 14=TX、15=RX、16=COM 转 DB9 为 2=RxD、3=TxD、5=GND（DTE，仅三线无握手），"
                 "手册要求 null-modem 交叉线（2↔3）接 PC。\n"
                 "现场实测直连、不需交叉即可，说明现场线缆/转接已内置交叉（等效 DCE），与手册要求相反；"
                 "按现场标签直连，换线后读温无响应再试 2↔3 交叉。"
                 "另需打开前面板 POWER/TEMP 物理开关，否则串口无响应。",
        "registers": {
            "pv": 0x0064,       # 寄存器 100：Input 1 Value（实测温度）
            "sv_write": 0x012C,  # 寄存器 300：Set Point 1（静态设定温度）
        },
        "tip": "TestEquity 115（Watlow F4 控制器，MODBUS-RTU，9600 8N1，站号 1）：\n"
               "• 【线序】现场验证直连即可、不需交叉（手册写 null-modem 交叉线，\n"
               "  以现场实测为准；详见温箱型号悬停提示）\n"
               "• 读实测温度：01 03 00 64 00 01 -> 01 03 02 <值> CRC（有符号 ÷10=℃）\n"
               "• 设目标温度：01 06 01 2C <值> CRC（目标℃×10 补码，如 -30℃=FE D4）\n"
               "• 写设定值即启动控温，无独立启停线圈\n"
               "• 前面板 POWER（整机电源）与 TEMP（温控使能）为物理开关，须手动打开；\n"
               "  F4 无软件开机寄存器，断电/未使能时串口无响应，软件无法远程上电\n"
               "• 本机后面板仅 RS-232C（DB9）串口，无 LAN 口；\n"
               "  GPIB(TE-1052)/Ethernet(TE-1055) 均为需另购的 RS-232C 外置转接盒选件\n"
               "• 与 docs/温补/Log 参考工具日志帧一致",
    },
    "hengbang": {
        "protocol": "modbus_rtu",
        "short": "MODBUS-RTU 串口，写 0x003C 设定/读 0x000A 实测",
        "link_modes": ("串口",),
        "baud": 9600, "bytesize": 8, "parity": "N", "stopbits": 1,
        "addr": 1,
        "pv_scale": 10.0, "sv_scale": 10.0,
        "signed": True,         # 负温度 16 位二补码
        "no_start_stop": True,  # 写设定温度即启动控温，无独立启停线圈
        "cable_tag": "未实测(MODBUS)",
        "cable": "hengbang：无硬件手册，现场未实测线序（来自 TempSignalTool 参考工具，MODBUS-RTU）。"
                 "若用 RS-485 两线(A/B)：A↔A、B↔B，无 TX/RX 交叉，反接对调 A/B；"
                 "若用 RS-232 则按 TxD↔RxD、GND 共地的准则接线，以【读温】能返回温度为准确认。",
        "registers": {
            "pv": 0x000A,       # 寄存器 10：实测温度
            "sv_write": 0x003C,  # 寄存器 60：设定温度
        },
        "tip": "hengbang（MODBUS-RTU，9600 8N1，站号 1；来自 TempSignalTool 参考工具）：\n"
               "• 读实测温度：01 03 00 0A 00 01 -> 01 03 02 <值> CRC（有符号 ÷10=℃）\n"
               "• 设目标温度：01 06 00 3C <值> CRC（目标℃×10 补码）\n"
               "• 写设定值即启动控温，无独立启停线圈",
    },
}

CHAMBER_BAUDS = ("4800", "9600", "19200", "38400", "115200")


def chamber_cable_guide():
    """温箱串口线序统一说明：现场实测优先，手册作参考。

    返回 (总说明, [(型号, 线序标签, 详细说明), ...])，GUI 温箱型号悬停提示 /
    连接失败提示共用这一份数据源，避免各处口径不一致。
    """
    summary = (
        "串口线序对比结论（手册引脚定义 vs 现场实测，接线按现场标签）：\n"
        "  ESPEC SH/SU(含SH-242) 手册 DCE(2=TxD,3=RxD,4/6/7/8握手)→直连；现场须 TX/RX 交叉(2↔3)\n"
        "  TestEquity 115(F4)    手册 DTE(2=RxD,3=TxD,3线无握手)→交叉；现场直连、不需交叉\n"
        "  Vostch VT4002         手册 RS-232交叉(2↔3)；RS-485/422(15针)同号直连；未实测\n"
        "  TH1200 / hengbang     RS-485 两线 A/B，无 TX/RX 交叉（说明书未公布引脚图）\n"
        "统一物理准则：一端 TxD 接另一端 RxD、GND 共地；RS-485 则 A↔A、B↔B。\n"
        "现场两台与各自手册恰好相反，差异来自实际线材/接口板/转换器的 DTE/DCE 角色，\n"
        "并非协议不同。万用表判法：RS-232 空闲时 TxD 对 GND 为 -3~-15V、RxD≈0V，\n"
        "找出两端 TxD 对接到对方 RxD 即可；ESPEC 另需全 9 芯接通 DSR/DTR/CTS/RTS 握手。\n"
        "最终验证：点【读温】能返回合理温度即正确。"
    )
    rows = [(m, CHAMBER_MODELS[m].get("cable_tag", "未实测"),
             CHAMBER_MODELS[m].get("cable", ""))
            for m in CHAMBER_MODELS]
    return summary, rows


def chamber_link_modes(model=None):
    """返回该型号支持的接口列表（串口 / LAN）。"""
    spec = CHAMBER_MODELS.get(str(model or "").strip())
    return list(spec["link_modes"]) if spec else ["串口", "LAN"]


def chamber_defaults(model=None):
    spec = CHAMBER_MODELS.get(str(model or "").strip()) or \
        CHAMBER_MODELS["TH1200"]
    return dict(spec)


def modbus_crc16(frame):
    """标准 Modbus CRC16（低字节在前）。"""
    crc = 0xFFFF
    for b in frame:
        crc ^= b
        for _ in range(8):
            crc = (crc >> 1) ^ 0xA001 if (crc & 1) else (crc >> 1)
    return crc & 0xFFFF


def build_modbus_rtu(addr, func, reg, value_or_count):
    """构造 Modbus-RTU 帧：地址 + 功能码 + 2字节寄存器 + 2字节值/数量 + CRC(低前)。"""
    body = bytes([
        int(addr) & 0xFF, int(func) & 0xFF,
        (int(reg) >> 8) & 0xFF, int(reg) & 0xFF,
        (int(value_or_count) >> 8) & 0xFF, int(value_or_count) & 0xFF,
    ])
    crc = modbus_crc16(body)
    return body + bytes([crc & 0xFF, (crc >> 8) & 0xFF])


def parse_modbus_register(resp, addr, func):
    """校验 Modbus-RTU 响应并取第一个 16 位寄存器值；失败返回 None。"""
    if not resp or len(resp) < 7:
        return None
    if resp[0] != (int(addr) & 0xFF):
        return None
    if resp[1] == (int(func) | 0x80):
        return None       # 异常响应
    if resp[1] != (int(func) & 0xFF):
        return None
    if modbus_crc16(resp[:-2]) != (resp[-2] | (resp[-1] << 8)):
        return None
    if func == 0x03:
        nbytes = resp[2]
        if nbytes < 2 or len(resp) < 3 + nbytes + 2:
            return None
        return (resp[3] << 8) | resp[4]
    if func == 0x06:
        return (resp[4] << 8) | resp[5]
    return None


class ChamberTransport(object):
    """串口或 TCP 透传收发原始字节帧（带超时与帧间隔）。"""

    def __init__(self, link, target, baud=9600, bytesize=8, parity="N",
                 stopbits=1, timeout=1.0, tcp_port=4001, gap=0.08):
        self.link = str(link or "串口").strip()
        self.target = str(target or "").strip()
        # 串口只填数字时自动补 COM 前缀（如 14 → COM14），LAN 保持 IP 原样
        if self.link != "LAN" and self.target.isdigit():
            self.target = "COM" + self.target
        self.baud = int(baud)
        self.bytesize = int(bytesize)
        self.parity = str(parity or "N").strip().upper()
        self.stopbits = int(stopbits)
        self.timeout = float(timeout)
        self.gap = float(gap)
        self._ser = None
        self._sock = None
        # LAN 地址可写 "10.0.0.5:4001" 或纯 IP（默认 tcp_port）
        self.tcp_host = self.target
        self.tcp_port = int(tcp_port)
        if ":" in self.target:
            h, _, p = self.target.rpartition(":")
            try:
                self.tcp_host, self.tcp_port = h, int(p)
            except ValueError:
                pass

    def connect(self):
        if self.link == "LAN":
            try:
                s = socket.create_connection((self.tcp_host, self.tcp_port),
                                             timeout=max(5.0, self.timeout))
            except socket.timeout:
                raise socket.timeout(
                    "TCP 连接 %s:%d 超时（检查 IP/端口是否正确、网线是否通、"
                    "是否为串口服务器透传；若直连 SH-242/SU 原生以太网口为 HTTP 网页口，非透传）"
                    % (self.tcp_host, self.tcp_port))
            except OSError as e:
                raise OSError("TCP 连接 %s:%d 失败：%s" %
                              (self.tcp_host, self.tcp_port, e))
            s.settimeout(self.timeout)
            self._sock = s
            return "TCP %s:%d" % (self.tcp_host, self.tcp_port)
        if serial is None:
            raise RuntimeError("缺少 pyserial，无法打开温箱串口")
        _par = {"N": serial.PARITY_NONE, "E": serial.PARITY_EVEN,
                "O": serial.PARITY_ODD}.get(self.parity, serial.PARITY_NONE)
        _sb = serial.STOPBITS_TWO if self.stopbits == 2 else serial.STOPBITS_ONE
        s = serial.Serial(self.target, self.baud, bytesize=self.bytesize,
                          parity=_par, stopbits=_sb, timeout=self.timeout)
        s.dtr = True
        s.rts = True
        self._ser = s
        return "串口 %s @%d" % (self.target, self.baud)

    def exchange(self, frame, timeout=None, eol=None):
        """发一帧并读回一帧。

        eol 非空（ASCII 协议）：读到该结束符为止；
        eol 为空（Modbus-RTU）：按功能码推算期望长度，读满即返回。
        """
        if self._ser is None and self._sock is None:
            raise RuntimeError("温箱未连接")
        to = self.timeout if timeout is None else float(timeout)
        if self._ser is not None:
            self._ser.timeout = to
            self._ser.reset_input_buffer()
            self._ser.write(frame)
            if eol:
                return self._ser.readline()
            # RTU：先读 3 字节头（addr, func, bytecount/值高），再按功能码补读
            # 0x03 响应头 3 字节含 bytecount，还需 bytecount + 2 字节 CRC；
            # 0x05/0x06 响应共 8 字节，头 3 字节后还需 5 字节。
            head = self._ser.read(3)
            if len(head) < 3:
                return head
            need = (head[2] + 2) if head[1] == 0x03 else 5
            return head + self._ser.read(need)
        # TCP 透传
        self._sock.settimeout(to)
        self._sock.sendall(frame)
        if eol:
            buf = b""
            end = eol.encode()
            deadline = time.time() + to
            while time.time() < deadline:
                chunk = self._sock.recv(1)
                if not chunk:
                    break
                buf += chunk
                if buf.endswith(end):
                    break
            return buf
        # RTU：先读 3 字节头再按字节数读全
        buf = b""
        deadline = time.time() + to
        while len(buf) < 3 and time.time() < deadline:
            chunk = self._sock.recv(3 - len(buf))
            if not chunk:
                break
            buf += chunk
        if len(buf) < 3:
            return buf
        need = (buf[2] + 2) if buf[1] == 0x03 else 5
        while len(buf) < 3 + need and time.time() < deadline:
            chunk = self._sock.recv(3 + need - len(buf))
            if not chunk:
                break
            buf += chunk
        return buf

    def close(self):
        for attr in ("_ser", "_sock"):
            obj = getattr(self, attr, None)
            if obj is not None:
                try:
                    obj.close()
                except Exception:
                    pass
                setattr(self, attr, None)


class ChamberController(object):
    """温箱控制器：连接 / 读温度 / 设温度 / 启停 / 等待到达目标温度。"""

    def __init__(self, model="TH1200", link="串口", target="", baud=None,
                 addr=1, tcp_port=4001, log=None, overrides=None):
        self.model = str(model or "TH1200").strip()
        spec = chamber_defaults(self.model)
        self.spec = spec
        self.protocol = spec["protocol"]
        self.addr = int(addr if addr is not None else spec["addr"])
        self.baud = int(baud or spec["baud"])
        self.eol = spec.get("eol", "")
        self.pv_scale = float(spec.get("pv_scale", 1.0))
        self.sv_scale = float(spec.get("sv_scale", 1.0))
        self.signed = bool(spec.get("signed", False))
        self.no_start_stop = bool(spec.get("no_start_stop", False))
        # ESPEC ASCII 命令是否带地址前缀：
        # 旧 RS-485 手册（SH-1 rs485.pdf）示例全带 "1, MON?"；
        # 新 RS-232C 手册（4000104005410，2015）明确 RS-232C/GPIB 不带地址 "MON?"。
        # 默认按型号配置，连接时若首选格式无响应会自动试另一种并锁定。
        self.addr_prefix = bool(spec.get("addr_prefix", True))
        self._addr_auto = True
        self.regs = dict(spec.get("registers") or {})
        if isinstance(overrides, dict):
            for k in ("pv_scale", "sv_scale"):
                if k in overrides:
                    try:
                        setattr(self, k, float(overrides[k]))
                    except (TypeError, ValueError):
                        pass
            if isinstance(overrides.get("registers"), dict):
                self.regs.update(overrides["registers"])
        self.log = log
        self.transport = ChamberTransport(
            link, target, baud=self.baud, bytesize=spec.get("bytesize", 8),
            parity=spec.get("parity", "N"), stopbits=spec.get("stopbits", 1),
            tcp_port=tcp_port)

    def _note(self, text):
        if self.log:
            try:
                self.log("[温箱] " + text)
            except Exception:
                pass

    def connect(self):
        desc = self.transport.connect()
        self._note("连接 %s %s（协议 %s，站号 %d）" %
                   (self.model, desc, self.protocol, self.addr))
        # RS-232C 手册：DSR/DTR/CTS/RTS 握手线全部 Used、四线半双工、
        # 用直连线（straight/modem cable）。3 线（仅 TX/RX/GND）会导致握手
        # 悬空、温箱不回数据。记录引脚电平，便于现场从 log 一眼判断接线。
        _ser = getattr(self.transport, "_ser", None)
        if _ser is not None:
            try:
                self._note("串口握手线 DSR=%s CTS=%s DTR=%s RTS=%s" %
                           (bool(_ser.dsr), bool(_ser.cts),
                            bool(_ser.dtr), bool(_ser.rts)))
            except Exception:
                pass
        # 试探读一次温度，验证链路与站号
        try:
            t = self.read_temperature()
        except Exception as e:
            self.close()
            raise RuntimeError("温箱已连接但读温度失败：%s" % e)
        if t is None:
            self.close()
            if self.model == "TestEquity 115":
                raise RuntimeError(
                    "温箱无响应（请先确认前面板 POWER 与 TEMP 两个物理开关都已打开；"
                    "控制器断电时串口无响应，软件无法远程上电，再检查站号/串口/波特率/接线）")
            raise RuntimeError("温箱无响应（检查站号/串口/波特率/接线）")
        self._note("当前温度 %.1f℃" % t)
        # 温箱停在 STOP / 未启动定值运行时，设温/读写温度可能不生效：
        #   · ESPEC SH-242（RS-232C）：发 POWER, ON 进入定值运行
        #   · TH1200 / VT4002：写 M1204/M1200/M212 启动线圈
        # 连接成功后对所有「有软件启动命令」的型号自动 start() 一次，
        # 省去每次到面板手动切「运行中」；读温/设温/温补流程全部受益。
        # no_start_stop 型号（TestEquity 115 / hengbang）无软件启动命令，
        # 靠前面板物理 POWER 开关，无法远程启动，此处跳过。
        if not self.no_start_stop:
            try:
                if self.start():
                    self._note("已自动启动定值运行")
                else:
                    self._note("启动定值运行未返回 OK，请在面板确认温箱处于运行中")
            except Exception as e:
                self._note("自动启动定值运行失败：%s" % e)
        return "%s %.1f℃" % (desc, t)

    def close(self):
        self.transport.close()

    # ---------- Modbus-RTU ----------
    def _rtu_read_reg(self, reg, timeout=1.0):
        frame = build_modbus_rtu(self.addr, 0x03, reg, 1)
        resp = self.transport.exchange(frame, timeout=timeout)
        return parse_modbus_register(resp, self.addr, 0x03)

    def _rtu_write_reg(self, reg, val, timeout=1.0):
        frame = build_modbus_rtu(self.addr, 0x06, reg, val)
        resp = self.transport.exchange(frame, timeout=timeout)
        return parse_modbus_register(resp, self.addr, 0x06) is not None

    def _rtu_write_coil(self, reg, on, timeout=1.0):
        frame = build_modbus_rtu(self.addr, 0x05, reg, 0xFF00 if on else 0x0000)
        resp = self.transport.exchange(frame, timeout=timeout)
        return parse_modbus_register(resp, self.addr, 0x05) is not None

    def _rtu_signed(self, raw):
        """把 16 位寄存器原始值按有符号补码转换（仅 signed 型号）。"""
        if raw is None:
            return None
        v = int(raw) & 0xFFFF
        return (v - 0x10000) if (self.signed and (v & 0x8000)) else v

    # ---------- ESPEC ASCII ----------
    def _ascii_frame(self, cmd, addr_prefix):
        # 旧 RS-485 手册："1, MON?" / "1, TEMP, S23.0" / "1, POWER, ON"
        # 新 RS-232C 手册（4000104005410）："MON?" / "TEMP, S23.0" / "POWER, ON"（不带地址）
        body = ("%d, %s" % (self.addr, cmd)) if addr_prefix else cmd
        return (body + self.eol).encode("ascii")

    def _ascii_cmd(self, cmd, timeout=3.0, post_delay=None):
        orig = self.addr_prefix
        tries = [orig] + ([not orig] if self._addr_auto else [])
        text = ""
        ok = False
        for i, pref in enumerate(tries):
            self.addr_prefix = pref
            frame = self._ascii_frame(cmd, pref)
            self._note("TX %s" % frame.decode("ascii", errors="replace").strip())
            resp = self.transport.exchange(frame, timeout=timeout, eol=self.eol)
            text = resp.decode("ascii", errors="replace").strip()
            self._note("RX %s" % (repr(text) if text else "(空/无响应)"))
            # 空响应或 NA: 错误 → 可能地址格式不对，自动试另一种格式
            if text and not re.match(r"^\s*NA\s*:", text, re.I):
                ok = True
                if i > 0:
                    self._addr_auto = False   # 锁定已确认可用的格式
                    self._note("命令地址格式已切换为 %s" %
                               ("带地址" if pref else "不带地址"))
                break
        if not ok:
            self.addr_prefix = orig
        # 手册 §1.4：发完一条等响应，收到响应到下一条需间隔（监控 ≥0.3s，设定 ≥0.5s）
        # 只读探测可传更小 post_delay 加速扫描
        time.sleep((0.35 if "?" in cmd else 0.55) if post_delay is None
                   else post_delay)
        return text

    def read_temperature(self, timeout=None, post_delay=None):
        """读温箱当前实测温度（℃）；失败返回 None。

        timeout / post_delay 仅供只读探测加速用；常规调用保持默认。
        """
        if self.protocol == "espec_ascii":
            r = self._ascii_cmd("MON?", **(dict(timeout=timeout) if timeout is not None else {}),
                                **({"post_delay": post_delay} if post_delay is not None else {}))
            return parse_espec_mon_temp(r)
        raw = self._rtu_signed(self._rtu_read_reg(
            self.regs.get("pv", 0x0218),
            timeout=timeout if timeout is not None else 1.0))
        return (raw / self.pv_scale) if raw is not None else None

    def read_setpoint(self):
        """读温箱设定温度（℃）；失败返回 None。"""
        if self.protocol == "espec_ascii":
            r = self._ascii_cmd("TEMP?")
            if not r or re.match(r"^\s*(NA\s*:|OK\b)", r, re.I):
                return None
            parts = [x.strip() for x in r.split(",")]
            if len(parts) >= 2:
                m = re.search(r"(-?\d+(?:\.\d+)?)", parts[1])
                if m:
                    return float(m.group(1))
            return None
        reg = self.regs.get("sv_read")
        if reg is None:
            return None
        raw = self._rtu_signed(self._rtu_read_reg(reg))
        return (raw / self.sv_scale) if raw is not None else None

    def set_temperature(self, target, verify=False):
        """设定目标温度（℃），返回是否成功。

        verify=True 时读回设定点（ESPEC `TEMP?` 第 2 字段 / Modbus SV 寄存器）
        校验是否真的生效；不一致则重发一次，仍不符返回 False。
        ESPEC 面板【设置保护-远程设定】开启时通信改设定会回 `NA:PROTECT ON`，
        虽然 `POWER, ON` 仍可执行，温箱却会按旧设定点运行（表现为 50℃ 不降反升）。
        """
        t = float(target)
        def _send():
            if self.protocol == "espec_ascii":
                r = self._ascii_cmd("TEMP, S%.1f" % t)
                ok = r.upper().startswith("OK")
                self._note("设定温度 %.1f℃ -> %s" % (t, r or "(无响应)"))
                return ok
            val = int(round(t * self.sv_scale))
            ok = self._rtu_write_reg(self.regs.get("sv_write", 0x074E), val & 0xFFFF)
            self._note("设定温度 %.1f℃（寄存器值 %d）-> %s" %
                       (t, val, "OK" if ok else "失败"))
            return ok
        ok = _send()
        if not verify or not ok:
            return ok
        sv = self.read_setpoint()
        if sv is not None and abs(float(sv) - t) <= 0.2:
            return True
        self._note("设定点读回 %s℃ ≠ 目标 %.1f℃，重发设定" %
                   ("%.1f" % sv if sv is not None else "无响应", t))
        if not _send():
            return False
        sv = self.read_setpoint()
        if sv is not None and abs(float(sv) - t) <= 0.2:
            return True
        self._note("设定未生效：设定点读回 %s℃ ≠ 目标 %.1f℃"
                   "（检查面板【设置保护/远程设定】、报警上下限与 NA 响应）" %
                   ("%.1f" % sv if sv is not None else "无响应", t))
        return False

    def start(self):
        """启动温箱定值运行（按设定温度控温）。"""
        if self.protocol == "espec_ascii":
            r = self._ascii_cmd("POWER, ON")
            self._note("启动定值运行 -> %s" % (r or "(无响应)"))
            return r.upper().startswith("OK")
        if self.no_start_stop:
            self._note("写设定温度即启动控温，无需单独启动")
            return True
        # TH1200：M1204 温度控制方式 ON、M1200 定值运行 ON、M212 启动画面跳转 ON
        ok = True
        for key in ("coil_temp_mode", "coil_start", "coil_jump_start"):
            reg = self.regs.get(key)
            if reg is not None:
                ok = self._rtu_write_coil(reg, True) and ok
                time.sleep(self.transport.gap)
        self._note("启动定值运行 -> %s" % ("OK" if ok else "部分线圈写入失败"))
        return ok

    def stop(self):
        """停止温箱运行。"""
        if self.protocol == "espec_ascii":
            r = self._ascii_cmd("POWER, OFF")
            self._note("停止运行 -> %s" % (r or "(无响应)"))
            return r.upper().startswith("OK")
        if self.no_start_stop:
            self._note("该型号无独立停止线圈，写新设定温度即可切换目标")
            return True
        ok = True
        reg = self.regs.get("coil_stop")
        if reg is not None:
            ok = self._rtu_write_coil(reg, False)
        time.sleep(self.transport.gap)
        reg = self.regs.get("coil_jump_stop")
        if reg is not None:
            ok = self._rtu_write_coil(reg, True) and ok
        self._note("停止运行 -> %s" % ("OK" if ok else "失败"))
        return ok

    def wait_reach(self, target, tol=1.0, timeout=3600.0, settle_s=0.0,
                   poll=2.0, stop_probe=None, log=None, direction=None):
        """等待温箱实测温度**先达到设定温度**，并在保温期内持续监控过冲。

        direction: "up"=升温 / "down"=降温；None 时按首次读到的温度推断。
        必须先跨过设定值才允许用容限（2026-12-30 用户要求）：
          · 升温：实测 >= target 且 |实测-target| <= tol（如设定 30℃、容差 1℃，
            首次进入 [30.0, 31.0] 才算触达设定）
          · 降温：实测 <= target 且 |实测-target| <= tol（首次进入 [29.0, 30.0]）

        保温期过冲监控（2026-12-30 用户定稿）：首次进入设定方向容限即开始
        settle_s 秒保温，期间每 poll 秒读温记录峰值，不重计保温、不额外等待：
          · 保温全程未超出容限（如设定 30℃±1℃，最高 30.9℃）→ 直接判有效；
          · 保温期间曾冲出容限（如升到 32℃ > 31℃）→ 保温结束时须已回落到
            设定方向容限内（如 31.0℃）才算有效；若仍未回落，则继续等回落
            （仍受 timeout 保护），超时则报「过冲峰值 X℃ 未回落」。
        这样覆盖整个热稳定过程，无过冲时总耗时与原来完全一致（不设固定
        观察窗/次数），且开测前返回的是保温结束时的真实实测温度。

        stop_probe: 可选无参回调，抛 RunStopped 以响应用户暂停/停止。
        返回 (ok, reason, temp_read)：ok=True 表示到位且保温等待完成。
        """
        target = float(target)
        tol = max(0.1, float(tol))
        poll = max(0.001, float(poll))
        settle_s = max(0.0, float(settle_s or 0.0))
        _dir = str(direction or "").strip().lower() or None
        if _dir not in ("up", "down"):
            _dir = None
        deadline = time.time() + max(1.0, float(timeout))

        def _in_dir(v):
            return (v is not None and abs(v - target) <= tol and (
                _dir is None
                or (_dir == "up" and v >= target)
                or (_dir == "down" and v <= target)))

        last = None
        while time.time() < deadline:
            if stop_probe:
                stop_probe()
            try:
                last = self.read_temperature()
            except Exception as e:
                if log:
                    log("[温箱] 读温度异常：%s" % e)
                last = None
            if _dir is None and last is not None:
                _dir = "down" if last > target else "up"
            crossed = _in_dir(last)
            if crossed:
                if log:
                    log("[温箱] 已达到设定 %.1f℃（实测 %.1f℃，误差 %+.1f℃，容差 ±%.1f℃）"
                        % (target, last, last - target, tol))
                break
            if log:
                log("[温箱] 等待%s到设定 %.1f℃：当前 %s，容差 ±%.1f℃"
                    % ("升温" if _dir != "down" else "降温", target,
                       "%.1f℃" % last if last is not None else "无响应", tol))
            time.sleep(poll)
        else:
            return False, "等待温度到位超时（设定 %.1f℃，最后 %s）" % (
                target, "%.1f℃" % last if last is not None else "无响应"), last
        peak = last
        overshot = False
        _overshot_log_val = None
        if settle_s > 0:
            if log:
                log("[温箱] 温度到位，保温观察 %.1fs 后开始测试" % settle_s)
            t0 = time.time()
            while time.time() - t0 < settle_s and time.time() < deadline:
                if stop_probe:
                    stop_probe()
                time.sleep(min(poll, max(0.0, settle_s - (time.time() - t0))))
                if stop_probe:
                    stop_probe()
                try:
                    cur = self.read_temperature()
                except Exception as e:
                    if log:
                        log("[温箱] 读温度异常：%s" % e)
                    cur = None
                if cur is None:
                    continue
                last = cur
                if abs(cur - target) > abs(peak - target):
                    peak = cur
                if not _in_dir(cur):
                    overshot = True
                    if log and (_overshot_log_val is None or
                                abs(cur - target) > abs(_overshot_log_val - target)):
                        _overshot_log_val = cur
                        log("[温箱] 保温期过冲观察：实测 %.1f℃ 超出 %.1f℃±%.1f℃，"
                            "保温结束前须回落至容限内" % (cur, target, tol))
        if overshot:
            while time.time() < deadline and not _in_dir(last):
                if stop_probe:
                    stop_probe()
                try:
                    cur = self.read_temperature()
                except Exception as e:
                    if log:
                        log("[温箱] 读温度异常：%s" % e)
                    cur = None
                if cur is not None:
                    last = cur
                    if abs(cur - target) > abs(peak - target):
                        peak = cur
                    if log:
                        log("[温箱] 等待过冲回落：当前 %.1f℃（设定 %.1f℃±%.1f℃，峰值 %.1f℃）"
                            % (cur, target, tol, peak))
                time.sleep(poll)
            if not _in_dir(last):
                return False, "等待温度到位超时（设定 %.1f℃，过冲峰值 %.1f℃ 未回落至容限 ±%.1f℃，最后 %s）" % (
                    target, peak, tol, "%.1f℃" % last if last is not None else "无响应"), last
            if log:
                log("[温箱] 过冲峰值 %.1f℃ 已回落至 %.1f℃（容限 ±%.1f℃），判到位"
                    % (peak, last, tol))
        reason = "到位（%.1f℃）+ 保温 %.1fs" % (
            last if last is not None else target, settle_s)
        if overshot:
            reason += "（过冲峰值 %.1f℃已回落）" % peak
        return True, reason, last


def probe_chamber_ports(model, ports, baud=None, addr=None, timeout=0.8,
                        exclude=None, log=None):
    """只读探测哪些 COM 口是指定型号的温箱，供下拉框自动识别。

    与 AT 探测不同：温箱可能未开前面板 POWER/TEMP 物理开关或停在 STOP，
    本来就会无响应，因此这里**不过滤**端口，只按「能读到温度」排优先级，
    返回 [(dev, desc, ok, temp_or_None), ...]（保持枚举顺序，命中的靠前）。
    全程只读（connect + read_temperature），绝不 start()/设温，不改温箱状态。
    波特率严格用配置值（baud / 型号默认），**绝不自动切换**（2026-12-29 定稿）。

    model：当前选中的温箱型号，决定协议/波特率/站号；
    ports：[(dev, desc), ...] 枚举到的串口；
    exclude：要跳过的口（如 AT 口），避免与 AT 抢占；
    timeout：单口读温超时（秒），加速扫描。
    """
    ex = {str(x or "").strip().upper()
          for x in (exclude or []) if str(x or "").strip()}
    spec = chamber_defaults(model)
    primary = baud if baud is not None else spec.get("baud")
    results = []
    for dev, desc in (ports or []):
        d = str(dev or "").strip()
        if not d or d.upper() in ex:
            continue
        temp = None
        denied = False
        try:
            c = ChamberController(
                model=model, link="串口", target=d,
                baud=primary,
                addr=addr if addr is not None else spec.get("addr"),
                tcp_port=4001)
            c.transport.timeout = float(timeout)
            try:
                c.transport.connect()
                temp = c.read_temperature(timeout=timeout, post_delay=0.05)
            finally:
                c.close()
        except Exception as e:
            temp = None
            if isinstance(e, PermissionError) or "PermissionError" in type(e).__name__:
                denied = True
        if log:
            if denied and temp is None:
                log("[温箱] 探测 %s 打不开（已被其它程序占用：串口助手/另一个测试工具"
                    "开着同一口）→ 请关掉占用程序" % d)
            else:
                log("[温箱] 探测 %s%s → %s" % (
                    d, ("  " + desc) if desc else "",
                    ("命中（%.1f℃）" % temp) if temp is not None else "无响应"))
        results.append((d, desc, temp is not None, temp))
    # 命中的排前，相对顺序保持稳定
    results.sort(key=lambda r: 0 if r[2] else 1)
    return results


def parse_espec_mon_temp(text):
    """严格解析 ESPEC SH/SU `MON?` 应答的首值实测温度（℃），取不到返回 None。

    真机应答形如 "23.5,85,CONSTANT,0"（逗号分隔，首值实测℃、次值设定℃），
    或 RS-485 带地址回显 "1,23.5,85,CONSTANT,0"。

    只读串口扫描必须严格：AT 模组（如 ASR/ASC Modem Device）收到 "1, MON?"
    会回显命令本身或 "+CME ERROR: 3"、"OK"、"AT" 等含数字文本，旧的
    `re.search(r"(-?\\d+)")` 抓到第一个数字（如回显地址 "1"）就误判成 1.0℃
    温箱命中，把 AT 口锁成温箱口、再因互排除让 AT 探测跳过真 AT 口形成死锁。
    因此要求：逗号分隔 ≥2 段、无 AT/错误/命令回显特征、实测与设定段均为
    合理范围内的数值。
    """
    s = str(text or "").strip()
    if not s:
        return None
    # 响应不得含命令回显 / AT 特征 / 错误标志
    if re.search(r"(MON\s*\?|TEMP\s*\?|\bOK\b|\bERROR\b|\bNA\s*:|\bAT\b|^\+)",
                 s, re.I):
        return None
    parts = [p.strip() for p in s.split(",")]
    num = r"^[+-]?\d+(?:\.\d+)?$"
    addr = r"^\d{1,2}$"   # RS-485 站号前缀（ESPEC 默认 1，范围 0~31）
    val = None
    if (len(parts) >= 4 and re.match(addr, parts[0])
            and re.match(num, parts[1]) and re.match(num, parts[2])):
        # "1,23.5,85,CONSTANT,0"：首段为站号，实测温度是第二段
        val = float(parts[1])
    elif len(parts) >= 2 and re.match(num, parts[0]):
        # "23.5,85,CONSTANT,0" / "34.0, ,CONSTANT,0"：不带地址（RS-232C），
        # 首段即实测温度（设定值可为空，故不强制次段为数值）
        val = float(parts[0])
    if val is not None and -100.0 <= val <= 200.0:
        return val
    return None


def parse_rftemp_response(text):
    """解析模组 `at*rftemp=1` 的返回 `*RFTEMP:0,1004` → 1004（TemperatureTable）。

    兼容 `*RFTEMP: 0, 1004`、`*RFTEMP:1004`、或纯数字行；取不到返回 None。
    """
    s = str(text or "")
    m = re.search(r"\*\s*RFTEMP\s*:\s*([^,\r\n]+)\s*,\s*(\d+)", s, re.I)
    if m:
        try:
            return int(m.group(2))
        except ValueError:
            return None
    m = re.search(r"\*\s*RFTEMP\s*:\s*(\d+)", s, re.I)
    if m:
        try:
            return int(m.group(1))
        except ValueError:
            return None
    for line in s.splitlines():
        t = line.strip()
        if t.isdigit() and len(t) <= 5:
            return int(t)
    return None

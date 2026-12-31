#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""LTE 温补文件生成。

参考 LTE Temperature compensation on Crane platform_V1.1.pptx page5-9，以及
docs/温补 下两类真实文件格式：

  A) Crane / 1602 A0 风格（默认模板）：
     [LteTemperatureComp] 段 + B<n>TemperatureCompFlag={Y|N}；
     每频段 B<n>TemperatureCompNum / TemperatureTable / TempErr_H/M/L / TempFreShift_H/M/L。
     H/M/L 是【高/中/低功率档】，前期只测中间信道 max power，默认 M/L 填成与 H 相同
     （用户口径：1602 A0 的 B1TempErr_H/M/L 是不同功率下的值，默认 M/L 与 H 一样即可，
     都是测试的中间信道）。

  B) ASR8603 风格（ASR8603TempComp_20250414.txt）：
     [LTE_B<n>] 节 + TemperatureCompFlag={Y|N} + FrequencyTable={f1,f2,f3}
     + TempErr_{H,M,L}_freq{1,2,3}。
     FrequencyTable 的 3 个频率 = 该频段【低/中/高 3 个信道】，
     freq1/2/3 分别填低/中/高信道的 TempErr；每个 freq 下 H/M/L 功率档默认同值。

温度表值口径（PPT page5-9）：
  · at*rftemp=1 -> `*RFTEMP:0,1004`，第二个数即 TemperatureTable 值。
  · Power = 对应温度下仪器信令模式测得的 full RB 上行功率（dBm）。
  · TempErr = (22 - Power) * 100（22 = 校准 TB 目标 23dBm part RB → full RB 22dBm）。
"""

import re

# 常见温补文件里的频段键（与 docs/温补/*.txt 中 BxTemperatureCompFlag 一致）
TEMP_COMP_FLAG_KEYS = (
    "B1", "B2", "B3", "B4", "B5", "B7", "B8", "B12", "B13", "B14",
    "B20", "B28", "B28B", "B34", "B38", "B39", "B40", "B41",
)

# 校准 TB 目标 23 dBm(part RB) → full RB 目标 22 dBm（PPT page7）
DEFAULT_TEMP_COMP_TARGET_DBM = 22.0

# 各频段数据块之间的间隔空行数（便于人工阅读区分频段；块内参数行仍间隔 1 行）
BAND_GAP_LINES = 3


def _normalize_band_gaps(lines, start_re, gap=BAND_GAP_LINES):
    """把每个频段数据块起始行前的连续空行统一规整为 gap 行。

    start_re 为匹配频段块首行的已编译正则（Crane: B<n>TemperatureCompNum，
    ASR8603: [LTE_B<n>]）。只动块与块之间的空行，块内部格式原样保留。
    """
    starts = [i for i, l in enumerate(lines) if start_re.match(l.strip())]
    out = []
    prev = 0
    for k, i in enumerate(starts):
        out.extend(lines[prev:i])
        # 去掉紧邻块首行之前原有的空行，统一补 gap 行；文件开头不补空行
        while out and not out[-1].strip():
            out.pop()
        if out or k > 0:
            out.extend([""] * gap)
        prev = i
    out.extend(lines[prev:])
    return out

# 内置默认模板骨架（取自 docs/温补/1608 A0_LTE_Temp comp.txt，
# 去掉各 band 的实测数组；生成时按勾选频段写入新数组）
DEFAULT_TEMPLATE = """TempratureCompFlag = {Y}

TempCaliNum = {9}
TemperatureTest = {60,79,95,127,144,224,246,368,460}

B0TempErr_H = {-98,-76,-56,-13,10,58,85,132,155}
B0TempErr_M = {-67,-49,-39,-13,8,35,53,82,96}
B0TempErr_L = {-24,-17,-12,-4,6,15,21,29,31}

B0TempFreShift_H = {0,0,0,0,0,0,0,0,0}
B0TempFreShift_M = {0,0,0,0,0,0,0,0,0}
B0TempFreShift_L = {0,0,0,0,0,0,0,0,0}

B1TempErr_H = {375,316,259,198,144,91,35,-17,-69,-117,-169,-214,-259}
B1TempErr_M = {0,0,0,0,0,0,0,0,0,0,0,0,0,0}
B1TempErr_L = {0,0,0,0,0,0,0,0,0,0,0,0,0,0}

B1TempFreShift_H = {0,0,0,0,0,0,0,0,0,0,0,0,0,0}
B1TempFreShift_M = {0,0,0,0,0,0,0,0,0,0,0,0,0,0}
B1TempFreShift_L = {0,0,0,0,0,0,0,0,0,0,0,0,0,0}

Start_OF_the_Volt_Para_Config

VoltCompFlag = {N}

VoltageCaliNum = {4}
VoltageTest = {3400,3600,3800,4200}

B0VoltErr_H = {200,100,0,-100}
B0VoltErr_M = {200,100,0,-100}
B0VoltErr_L = {0,0,0,0}

B1VoltErr_H = {200,100,0,-100}
B1VoltErr_M = {200,100,0,-100}
B1VoltErr_L = {0,0,0,0}


[LteTemperatureComp]
//TempUpdatedPeriod is temperature udpdate period,0 disable;100 mean 1000ms
TempUpdatedPeriod=100
ReadTempVoltIndictEna=1
ReadTemperatureMethod=2
//LTE RF TX temperature compensation
%s


BCommonTemperatureCompNum={7}
BCommonTemperatureTable={379,227,162,72,40,20,2}
BCommonTempErr_H = {209,153,91,0,-116,-218,-297}
BCommonTempErr_M = {248,188,128,33,-72,-172,-246}
BCommonTempErr_L = {234,179,124,34,-54,-145,-210}
BCommonTempFreShift_H = {0,0,0,0,0,0,0,0,0}
BCommonTempFreShift_M = {0,0,0,0,0,0,0,0,0}
BCommonTempFreShift_L = {0,0,0,0,0,0,0,0,0}
"""


def default_template_text():
    """返回内置默认温补模板文本（所有频段先置 N）。"""
    flags = "\n".join("%sTemperatureCompFlag={N}" % k
                      for k in TEMP_COMP_FLAG_KEYS)
    return DEFAULT_TEMPLATE % flags


def temp_comp_points(t_high, t_low, step):
    """按固定【步进(℃)】从低温到高温生成整数温度点（含首尾），按【低→高】返回。

    升温比降温快，温补从低温开始逐步升温：例如 -40, 85, 10
    -> [-40, -30, -20, ..., 70, 80, 85]（末段 80→85 步进 5，高温必为末点）。
    若 (高温-低温) 恰为步进整数倍，则末点恰为高温、不重复追加。
    温度一律取整；步进 ≤0、高低温相等或点数 >60 抛 ValueError。
    """
    try:
        hi = float(t_high)
        lo = float(t_low)
        st = float(step)
    except (TypeError, ValueError):
        raise ValueError("高温/低温/步进必须是数字")
    if st <= 0:
        raise ValueError("温度步进须大于 0")
    if hi <= lo:
        raise ValueError("高温须大于低温（当前 %g ≤ %g）" % (hi, lo))
    pts = []
    t = lo
    while t < hi - 1e-9:
        pts.append(int(round(t)))
        t += st
    pts.append(int(round(hi)))          # 高温必为末点（末步可小于步进）
    if len(pts) >= 2 and pts[-1] == pts[-2]:
        pts.pop()                       # 恰整倍命中高温时去重
    if len(pts) > 60:
        raise ValueError("温度点数 %d 超过 60，请增大步进" % len(pts))
    return pts


def lte_band_key(band):
    """把 LTE 频段键归一成温补文件里的键：'OB1'/'B1' -> 'B1'、'OB28B' -> 'B28B'。

    内部频段键（CMW500 SCPI 用 OB1/OB3…）必须先剥掉前缀 O，
    否则温补文件会出现 OB1TemperatureCompFlag / OB1TemperatureCompNum 这类
    平台不识别的键，且实测数据会被追加到文件末尾而不是改原 B1 块。
    """
    s = str(band or "").strip().upper().replace(" ", "")
    m = re.match(r"^OB(\d+)([A-Z]?)$", s)
    if m:
        return "B%s%s" % (int(m.group(1)), m.group(2))
    m = re.match(r"^B(\d+)([A-Z]?)$", s)
    if m:
        return "B%s%s" % (int(m.group(1)), m.group(2))
    m = re.match(r"^(\d+)([A-Z]?)$", s)
    if m:
        return "B%s%s" % (int(m.group(1)), m.group(2))
    return s


def temp_err_from_power(power_dbm, target_dbm=DEFAULT_TEMP_COMP_TARGET_DBM):
    """TempErr = (target_dbm - power_dbm) * 100，四舍五入取整（PPT page7）。"""
    if power_dbm is None:
        return None
    return int(round((float(target_dbm) - float(power_dbm)) * 100.0))


def _fmt_int_list(vals):
    return "{" + ",".join(str(int(round(v))) for v in vals) + "}"


def detect_format(template_text):
    """识别温补模板格式：'asr8603'（[LTE_Bx]+FrequencyTable）或 'crane'（[LteTemperatureComp]）。"""
    t = str(template_text or "")
    if re.search(r"\[\s*LTE_B", t, re.I) or "FrequencyTable" in t or "TempErr_H_freq1" in t:
        return "asr8603"
    return "crane"


def _band_block(key, temp_table, temp_err):
    """Crane/1602 风格：生成一个频段的温补数组块；M/L 功率档默认填成与 H 相同。"""
    n = len(temp_table)
    zeros = [0] * n
    err = list(temp_err)
    return "\n".join([
        "%sTemperatureCompNum={%d}" % (key, n),
        "",
        "%sTemperatureTable = %s" % (key, _fmt_int_list(temp_table)),
        "",
        "%sTempErr_H = %s" % (key, _fmt_int_list(err)),
        "",
        "%sTempErr_M = %s" % (key, _fmt_int_list(err)),
        "",
        "%sTempErr_L = %s" % (key, _fmt_int_list(err)),
        "",
        "%sTempFreShift_H = %s" % (key, _fmt_int_list(zeros)),
        "",
        "%sTempFreShift_M = %s" % (key, _fmt_int_list(zeros)),
        "",
        "%sTempFreShift_L = %s" % (key, _fmt_int_list(zeros)),
    ])


def _load_text(path):
    with open(path, "rb") as f:
        b = f.read()
    for enc in ("utf-8", "gbk", "utf-16"):
        try:
            return b.decode(enc), ("\r\n" if b"\r\n" in b else "\n")
        except UnicodeDecodeError:
            continue
    return b.decode("utf-8", errors="replace"), "\n"


def _meas_channels(meas, n):
    """从 measurements[band] 取出 低/中/高 三信道的 TempErr 数组（缺档用中信道兜底）。

    meas 兼容两种写法：
      {"temp_table":[...], "temp_err":[...]}                       —— 旧单信道（视作中信道）
      {"temp_table":[...], "channels": {"低":[...],"中":[...],"高":[...]}} —— 三信道
    """
    chans = meas.get("channels") or {}
    mid = list(chans.get("中") or meas.get("temp_err") or [])
    low = list(chans.get("低") or mid)
    high = list(chans.get("高") or mid)
    if len(mid) != n:
        mid = [0] * n
    if len(low) != n:
        low = list(mid)
    if len(high) != n:
        high = list(mid)
    return {"低": low, "中": mid, "高": high}


def _generate_crane(txt, measurements, checked):
    """在原模板上原地修改 Crane/1602 A0 风格温补文件，并删除未测频段块。

    · 实测频段：原地替换原 B<n>TemperatureCompNum 起的整块数组（TemperatureTable /
      TempErr_H/M/L / TempFreShift_H/M/L），Flag 置 {Y}；不新造 OB<n> 键。
    · 未测频段：删除其 Flag 行与整块数组，避免残留旧频段数据。
    · BCommon / 全局参数 / 电压段 / ExpectTemperature* 原样保留。
    """
    nl = "\r\n" if "\r\n" in txt else "\n"
    lines = txt.replace("\r\n", "\n").split("\n")
    flag_re = re.compile(r"^(B\d+[A-Z]?)TemperatureCompFlag\s*=\s*\{([YN])\}", re.I)
    num_re = re.compile(r"^(B\d+[A-Z]?)TemperatureCompNum\b", re.I)

    # ① [LteTemperatureComp] 段：更新全局参数；实测频段 Flag={Y}，未测频段删 Flag 行
    out = []
    in_lte_sec = False
    flags_written = set()
    for line in lines:
        s = line.strip()
        if s.startswith("["):
            in_lte_sec = (s.upper() == "[LTETEMPERATURECOMP]")
            out.append(line)
            continue
        if in_lte_sec:
            if re.match(r"^TempUpdatedPeriod\s*=", s, re.I):
                out.append("TempUpdatedPeriod=100")
                continue
            if re.match(r"^ReadTempVoltIndictEna\s*=", s, re.I):
                out.append("ReadTempVoltIndictEna=1")
                continue
            if re.match(r"^ReadTemperatureMethod\s*=", s, re.I):
                out.append("ReadTemperatureMethod=2")
                continue
            m = flag_re.match(s)
            if m:
                key = m.group(1).upper()
                if key in checked:
                    out.append("%sTemperatureCompFlag={Y}" % key)
                    flags_written.add(key)
                continue
        out.append(line)
    if flags_written:
        _flag_lines = [i for i, l in enumerate(out) if flag_re.match(l.strip())]
        if _flag_lines:
            last_flag = _flag_lines[-1]
            for key in sorted(checked - flags_written):
                out.insert(last_flag + 1, "%sTemperatureCompFlag={Y}" % key)
                last_flag += 1

    # ② 频段数组块：从后往前原地替换实测块、删除未测块（避免行号漂移）
    starts = [(i, num_re.match(l.strip()).group(1).upper())
              for i, l in enumerate(out) if num_re.match(l.strip())]
    for i, key in reversed(starts):
        nxt = len(out)
        for j in range(i + 1, len(out)):
            s = out[j].strip()
            if num_re.match(s) or re.match(r"^ExpectTemperature", s, re.I):
                nxt = j
                break
        meas = (measurements or {}).get(key)
        tbl = list((meas or {}).get("temp_table") or [])
        if key in checked and tbl:
            ch = _meas_channels(meas, len(tbl))
            block = _band_block(key, tbl, ch["中"]).split("\n")
            out[i:nxt] = [""] + block + [""]
        else:
            del out[i:nxt]

    # ③ 模板里没有的勾选频段：追加到 ExpectTemperature* 之前
    present = {key for _, key in starts}
    extra = []
    for key in sorted(checked - present):
        meas = (measurements or {}).get(key)
        tbl = list((meas or {}).get("temp_table") or [])
        if tbl:
            ch = _meas_channels(meas, len(tbl))
            extra.extend([""] + _band_block(key, tbl, ch["中"]).split("\n") + [""])
    if extra:
        e_idx = next((i for i, l in enumerate(out)
                      if re.match(r"^ExpectTemperature", l.strip(), re.I)), len(out))
        out[e_idx:e_idx] = extra
    out = _normalize_band_gaps(out, num_re)
    return nl.join(out).rstrip() + nl


def _asr_section_lines(key, checked, meas=None, channel_freqs=None):
    """生成一个 [LTE_Bx] 节的内容（含节标题行）。

    freq1/2/3 对应低/中/高 3 个信道；每个 freq 的 H/M/L 功率档填同值。
    FrequencyTable 优先保留模板原值，模板无该节时用 channel_freqs[key] 兜底。
    """
    out = ["[LTE_%s]" % key,
           "", "TemperatureCompFlag = { %s }" % ("Y" if key in checked else "N"), ""]
    if not meas:
        return out
    tbl = list(meas.get("temp_table") or [])
    if not tbl:
        return out
    n = len(tbl)
    ch = _meas_channels(meas, n)
    freqs = list((channel_freqs or {}).get(key) or [])
    out.extend([
        "TemperatureCompNum = { %d }" % n, "",
        "TemperatureTable = %s" % _fmt_int_list(tbl), "",
        "FrequencyCompNum = { 3 }", "",
    ])
    if len(freqs) >= 3:
        out.extend(["FrequencyTable = {%s}" % ", ".join(str(int(x)) for x in freqs[:3]), ""])
    for fi, pos in enumerate(("低", "中", "高"), 1):
        e = _fmt_int_list(ch[pos])
        for pwr in ("H", "M", "L"):
            out.append("TempErr_%s_freq%d = %s" % (pwr, fi, e))
        out.append("")
    return out


def _generate_asr8603(txt, measurements, checked, channel_freqs=None):
    """生成 ASR8603 风格温补文件（[LTE_Bx] 分节，FrequencyTable + *_freq1/2/3）。"""
    nl = "\r\n" if "\r\n" in txt else "\n"
    lines = txt.replace("\r\n", "\n").split("\n")
    # 找所有节 [xxx] 的起止
    secs = []
    for i, line in enumerate(lines):
        m = re.match(r"^\s*\[\s*([^\]]+?)\s*\]\s*$", line)
        if m:
            secs.append((i, m.group(1).strip().upper()))
    lte_secs = {}
    for idx, (start, name) in enumerate(secs):
        mm = re.match(r"^LTE_(B\d+[A-Z]?)$", name)
        if mm:
            end = secs[idx + 1][0] if idx + 1 < len(secs) else len(lines)
            lte_secs[mm.group(1).upper()] = (start, end)

    for key, (start, end) in sorted(lte_secs.items(), key=lambda kv: kv[1][0], reverse=True):
        body = lines[start + 1:end]
        meas = (measurements or {}).get(key)
        n = len(list((meas or {}).get("temp_table") or []))
        ch = _meas_channels(meas, n) if (meas and n) else None
        # 1) Flag
        for j, line in enumerate(body):
            if re.match(r"^TemperatureCompFlag\s*=", line.strip(), re.I):
                body[j] = "TemperatureCompFlag = { %s }" % ("Y" if key in checked else "N")
        # 2) 有实测数据时替换 Num / TemperatureTable / FrequencyTable / TempErr_*_freq1..3
        if ch is not None:
            for j, line in enumerate(body):
                s = line.strip()
                if re.match(r"^TemperatureCompNum\s*=", s, re.I):
                    body[j] = "TemperatureCompNum = { %d }" % n
                elif re.match(r"^TemperatureTable\s*=", s, re.I):
                    body[j] = "TemperatureTable = %s" % _fmt_int_list(meas["temp_table"])
                elif re.match(r"^FrequencyTable\s*=", s, re.I) and channel_freqs and \
                        len(channel_freqs.get(key) or []) >= 3:
                    body[j] = "FrequencyTable = {%s}" % ", ".join(
                        str(int(x)) for x in channel_freqs[key][:3])
                elif re.match(r"^TempErr_([HML])_freq([123])\s*=", s, re.I):
                    mm = re.match(r"^TempErr_([HML])_freq([123])\s*=", s, re.I)
                    pos = ("低", "中", "高")[int(mm.group(2)) - 1]
                    body[j] = "TempErr_%s_freq%s = %s" % (
                        mm.group(1).upper(), mm.group(2), _fmt_int_list(ch[pos]))
        lines[start + 1:end] = body

    # 勾选频段在模板里没有 [LTE_Bx] 节：追加新节
    have = set(lte_secs)
    for key in sorted(checked - have):
        meas = (measurements or {}).get(key)
        lines.extend(_asr_section_lines(
            key, checked, meas, channel_freqs))
    lines = _normalize_band_gaps(
        lines, re.compile(r"^\[\s*LTE_B\d+[A-Z]?\s*\]$", re.I))
    return nl.join(lines).rstrip() + nl


def generate_temp_comp_text(template_text, measurements, checked_bands,
                            target_dbm=DEFAULT_TEMP_COMP_TARGET_DBM,
                            channel_freqs=None):
    """基于模板文本生成新温补文件内容（自动识别 Crane/ASR8603 两种格式）。

    measurements: {band_key:
        {"temp_table": [int,...],
         "temp_err": [int,...],                                  # 兼容旧单中信道写法
         "channels": {"低": [int,...], "中": [...], "高": [...]}} # 三信道写法}
      —— 数组等长，顺序与温度点顺序一致（低温→高温）。
    checked_bands: 勾选的 band_key 集合/列表，决定 BxTemperatureCompFlag 的 Y/N。
    channel_freqs: {band_key: [低/中/高 3 个信道频率]}，仅 ASR8603 的 FrequencyTable 用。
    """
    txt = str(template_text or default_template_text())
    checked = set(str(k).strip().upper() for k in (checked_bands or []))
    if detect_format(txt) == "asr8603":
        return _generate_asr8603(txt, measurements, checked, channel_freqs)
    return _generate_crane(txt, measurements, checked)


def generate_temp_comp_file(out_path, measurements, checked_bands,
                            template_path=None, target_dbm=DEFAULT_TEMP_COMP_TARGET_DBM,
                            channel_freqs=None):
    """生成温补 txt 文件，返回 (ok, err)。"""
    try:
        if template_path and __import__("os").path.isfile(template_path):
            template_text, _ = _load_text(template_path)
        else:
            template_text = default_template_text()
        content = generate_temp_comp_text(
            template_text, measurements, checked_bands, target_dbm, channel_freqs)
        with open(out_path, "w", encoding="utf-8", newline="") as f:
            f.write(content)
        return True, ""
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)

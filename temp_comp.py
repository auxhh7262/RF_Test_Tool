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


# 温补 txt 里的 TempErr 数组行：Crane 为 B<n>TempErr_H/M/L，
# ASR8603 为 TempErr_H/M/L_freq1..3（无频段前缀，频段由所在 [LTE_Bx] 节决定）
_TEMP_ERR_LINE_RE = re.compile(
    r"^\s*((?:B\d+[A-Z]?)?TempErr_[HML](?:_freq[123])?)"
    r"\s*=\s*\{([^}]*)\}\s*$", re.I)
_LTE_SEC_RE = re.compile(r"^\s*\[\s*LTE_(B\d+[A-Z]?)\s*\]\s*$", re.I)
_CRANE_NUM_RE = re.compile(r"^\s*(B\d+[A-Z]?)TemperatureCompNum\b", re.I)
_FLAG_LINE_RE = re.compile(r"^\s*TemperatureCompFlag\s*=\s*\{\s*([YN])\s*\}", re.I)


def _parse_int_array(body):
    vals = []
    for tok in str(body or "").replace(" ", "").split(","):
        if tok == "":
            continue
        vals.append(int(round(float(tok))))
    return vals


def _temp_err_entries(text):
    """逐行遍历 TempErr 数组行 → [(行号, 频段, 字段名大写, [int...], 原字段名)]。

    Crane：字段自带 B<n> 前缀（B1TempErr_H），频段由字段决定；
    ASR8603：字段为 TempErr_H_freq1（无频段前缀），频段取所在 [LTE_Bx] 节标题，
             节外的游离行跳过，避免跨频段同名数组互相覆盖。
    """
    out = []
    band = ""
    for i, line in enumerate(str(text or "").replace("\r\n", "\n").split("\n")):
        ms = _LTE_SEC_RE.match(line)
        if ms:
            band = ms.group(1).upper()
            continue
        m = _TEMP_ERR_LINE_RE.match(line)
        if not m:
            continue
        field = m.group(1)
        mb = re.match(r"^(B\d+[A-Z]?)TempErr_", field, re.I)
        b = mb.group(1).upper() if mb else band
        if not b:
            continue
        out.append((i, b, field.upper(), _parse_int_array(m.group(2)), field))
    return out


def _active_temp_comp_bands(text):
    """本文件里实测过的频段集合（大写）。
    Crane：存在 B<n>TemperatureCompNum 块（未测块生成时已整块删除）；
    ASR8603：节内 TemperatureCompFlag = { Y }（未勾选频段生成时会置 N）。
    """
    t = str(text or "").replace("\r\n", "\n")
    crane = set(m.group(1).upper() for m in
                (_CRANE_NUM_RE.match(l.strip()) for l in t.splitlines()) if m)
    if crane:
        return crane
    active = set()
    sec, flag = "", ""
    for l in t.splitlines():
        ms = _LTE_SEC_RE.match(l)
        if ms:
            if sec and flag == "Y":
                active.add(sec)
            sec, flag = ms.group(1).upper(), ""
            continue
        mf = _FLAG_LINE_RE.match(l)
        if mf and sec:
            flag = mf.group(1).upper()
    if sec and flag == "Y":
        active.add(sec)
    return active


def _temp_err_map(text):
    """{(频段, 字段名大写): [int...]}，仅保留实测活跃频段的 TempErr 数组。"""
    active = _active_temp_comp_bands(text)
    entries = _temp_err_entries(text)
    res = {}
    for _i, band, field, vals, _raw in entries:
        res[(band, field)] = vals
    if not active:
        active = set(b for (b, _f) in res)
    return {k: v for k, v in res.items() if k[0] in active}


def _band_comp_counts(text):
    """活跃频段 -> TemperatureCompNum 个数（= 该频段 TempErr 数组长度）。"""
    m = _temp_err_map(text)
    counts = {}
    for (band, _field), vals in m.items():
        if band not in counts:
            counts[band] = len(vals)
    return counts


# 温补 txt 里的 TemperatureTable 行：Crane 为 B<n>TemperatureTable，
# ASR8603 为 TemperatureTable（频段由所在 [LTE_Bx] 节决定）
_TEMP_TABLE_LINE_RE = re.compile(
    r"^\s*((?:B\d+[A-Z]?)?TemperatureTable)\s*=\s*\{([^}]*)\}\s*$", re.I)


def _temp_table_entries(text):
    """逐行遍历 TemperatureTable 行 → [(行号, 频段, [int...])]。"""
    out = []
    band = ""
    for i, line in enumerate(str(text or "").replace("\r\n", "\n").split("\n")):
        ms = _LTE_SEC_RE.match(line)
        if ms:
            band = ms.group(1).upper()
            continue
        m = _TEMP_TABLE_LINE_RE.match(line)
        if not m:
            continue
        mb = re.match(r"^(B\d+[A-Z]?)TemperatureTable\b", m.group(1), re.I)
        b = mb.group(1).upper() if mb else band
        if not b:
            continue
        vals = _parse_int_array(m.group(2))
        if vals:
            out.append((i, b, vals))
    return out


def _temp_table_map(text):
    """{频段: [int...]}，仅保留活跃频段的 TemperatureTable。"""
    active = _active_temp_comp_bands(text)
    res = {}
    for _i, b, vals in _temp_table_entries(text):
        res[b] = vals
    if not active:
        active = set(res)
    return {k: v for k, v in res.items() if k in active}


def _is_monotonic_seq(vals):
    """列表是否单调（允许相邻相等）；长度 < 2 视为不单调。"""
    if len(vals) < 2:
        return False
    up = all(vals[i] <= vals[i + 1] for i in range(len(vals) - 1))
    dn = all(vals[i] >= vals[i + 1] for i in range(len(vals) - 1))
    return up or dn


def _curve_points(xs, ys):
    """整理折线点：按 x 升序排列；相同 x 处的 y 取平均。返回 (xs_sorted, ys_sorted)。"""
    pts = sorted(zip([float(x) for x in xs], [float(y) for y in ys]),
                 key=lambda p: p[0])
    ox, oy = [], []
    i, n = 0, len(pts)
    while i < n:
        x = pts[i][0]
        acc, cnt = 0.0, 0
        while i < n and pts[i][0] == x:
            acc += pts[i][1]
            cnt += 1
            i += 1
        ox.append(x)
        oy.append(acc / cnt)
    return ox, oy


def _interp_curve(xs, ys, x):
    """折线 (xs, ys) 在 x 处线性插值；超出两端按首/末段斜率线性外推。"""
    n = len(xs)
    if n == 0:
        return 0.0
    if n == 1:
        return float(ys[0])
    x = float(x)
    if x <= xs[0]:
        x0, x1, y0, y1 = xs[0], xs[1], ys[0], ys[1]
    elif x >= xs[-1]:
        x0, x1, y0, y1 = xs[-2], xs[-1], ys[-2], ys[-1]
    else:
        lo, hi = 0, n - 1
        while hi - lo > 1:
            mid = (lo + hi) // 2
            if xs[mid] <= x:
                lo = mid
            else:
                hi = mid
        x0, x1, y0, y1 = xs[lo], xs[hi], ys[lo], ys[hi]
    if x1 == x0:
        return float(y1)
    return float(y0) + (float(y1) - float(y0)) * (x - float(x0)) / float(x1 - x0)


def extract_temp_err_arrays(text):
    """提取温补文本中活跃频段的 TempErr 数组：{字段名大写: [int,...]}。

    Crane 字段自带频段（B1TempErr_H）；ASR8603 按节区分频段，键为
    "B1:TempErr_H_freq1"（多个 [LTE_Bx] 节不再互相覆盖）。
    """
    res = {}
    for _i, band, field, vals, _raw in _temp_err_entries(text):
        key = field if field.startswith("B") else "%s:%s" % (band, field)
        res[key] = vals
    return res


def merge_temp_comp_texts(text1, text2):
    """合并两次温补结果文本：TempErr 曲线对齐相加，TemperatureTable 取第二份。

    典型用途：第一次温补得到基线补偿、烧录后再测一次得到残余偏差，
    最终补偿 = 第一次 TempErr（按传感器读数对齐）+ 第二次 TempErr。

    合并口径（2026-12-31 调整）：
    · TemperatureTable 以第二份为准：第二份对应「第一份补偿已生效」后的工况，
      其传感器读数覆盖实际工作点（高温段常比第一份高若干 counts）；
    · TempErr 不再按数组下标直接相加：把第一份 (T1, E1) 视为折线，在第二份
      温度表每个读数 T2[i] 处线性插值（超出 T1 范围按首/末段斜率外推），
      再加第二份 E2[i]：merged[i] = interp(E1, T2[i]) + E2[i]；合并结果即以
      第二份 TemperatureTable 为横坐标的曲线；
    · 两份温度表一致时退化为逐项相加；某频段缺少 TemperatureTable、表长与
      TempErr 点数不符或 T1 非单调时，该频段退回按下标直接相加，TemperatureTable
      也保持第一份，并记入 info["table_fallback"]；
    · 只改 TempErr_H / TempErr_M / TempErr_L（ASR8603 为 *_freq1..3）以及被
      合并频段的 TemperatureTable；TemperatureCompNum / FrequencyTable /
      TempFreShift / Flag / BCommon / 全局参数等其他内容全部沿用第一份文本。
    · 按「频段 + 字段」对齐：第二份只测了部分频段时，只合并这些频段，
      其余频段保持第一份原值（记入 only_first），不会报错也不翻倍。
    · 合并前校验「对应频段」的 TemperatureCompNum 个数（TempErr 数组长度）必须一致：
      两份文件里同一频段点数不同就抛 ValueError，不合并；不同频段之间点数
      可以不同，仅在一种文件中出现的频段不参与校验。
    · 同一频段同一字段长度不一致、或没有可合并的频段时抛 ValueError。
    返回 (merged_text, info)；info={"fields": 合并数组数,
    "only_first": 仅第一份有的字段, "only_second": 仅第二份有的字段,
    "table_from_second": 采用第二份温度表的频段,
    "table_interp": 按温度表插值对齐的频段,
    "table_fallback": 退回按下标相加的频段(原因),
    "table_max_diff": {频段: 两份温度表最大差}}。
    """
    map1 = _temp_err_map(text1)
    map2 = _temp_err_map(text2)
    if not map1:
        raise ValueError("第一份文件里没有找到实测温补频段的 TempErr 数组")
    if not map2:
        raise ValueError("第二份文件里没有找到实测温补频段的 TempErr 数组")
    # 合并前校验：同一频段在两份文件中的 TemperatureCompNum 个数必须一致
    # （频段之间点数可以不同；只在一份中出现的频段不校验）
    cnt1 = _band_comp_counts(text1)
    cnt2 = _band_comp_counts(text2)
    _mismatch = []
    for _b in sorted(set(cnt1) & set(cnt2)):
        if cnt1[_b] != cnt2[_b]:
            _mismatch.append("%s 第一份=%d，第二份=%d" % (_b, cnt1[_b], cnt2[_b]))
    if _mismatch:
        raise ValueError(
            "对应频段 TemperatureCompNum 个数不一致，不能合并：%s"
            % "；".join(_mismatch))
    raw_name = {}
    for _i, band, field, _vals, raw in _temp_err_entries(text1) + _temp_err_entries(text2):
        key = (band, field)
        if key not in raw_name:
            raw_name[key] = raw if field.startswith("B") else "%s:%s" % (band, raw)

    def _disp(key):
        return raw_name.get(key) or ("%s:%s" % (key[0], key[1]))

    tt1 = _temp_table_map(text1)
    tt2 = _temp_table_map(text2)
    _n1, _n2 = {}, {}
    for (b, _f), v in map1.items():
        _n1.setdefault(b, len(v))
    for (b, _f), v in map2.items():
        _n2.setdefault(b, len(v))

    # 每个待合并频段先决定是否按温度表插值对齐（T2 = 第二份 TemperatureTable）
    table_from_second = []
    table_interp = []
    table_fallback = []
    table_max_diff = {}
    band_t2 = {}                 # 频段 -> 第二份 TemperatureTable（可按表插值时）
    for _b in sorted(set(k[0] for k in map1) & set(k[0] for k in map2)):
        t1 = tt1.get(_b)
        t2 = tt2.get(_b)
        reason = ""
        if not t1 or not t2:
            reason = "缺少 TemperatureTable"
        elif len(t1) != _n1.get(_b) or len(t2) != _n2.get(_b):
            reason = "TemperatureTable 长度与 TempErr 点数不符"
        elif not _is_monotonic_seq(t1):
            reason = "第一份 TemperatureTable 非单调，无法插值"
        else:
            _e1 = next((v for k, v in map1.items() if k[0] == _b), [])
            _xs, _ys = _curve_points(t1, _e1)
            if len(_xs) < 2:
                reason = "第一份 TemperatureTable 无有效区间"
        if reason:
            table_fallback.append("%s（%s）" % (_b, reason))
            continue
        table_from_second.append(_b)
        table_interp.append(_b)
        band_t2[_b] = t2
        table_max_diff[_b] = max(
            abs(t2[i] - t1[i]) for i in range(min(len(t1), len(t2))))

    merged_vals = {}
    only_first = []
    for key, va in map1.items():
        if key not in map2:
            only_first.append(key)
            continue
        vb = map2[key]
        if len(va) != len(vb):
            raise ValueError("%s 数组长度不一致（第一次 %d 项，第二次 %d 项）"
                             % (_disp(key), len(va), len(vb)))
        _t2 = band_t2.get(key[0])
        if _t2 is None or len(_t2) != len(vb):
            # 退回按下标直接相加（温度表保持第一份）
            merged_vals[key] = [x + y for x, y in zip(va, vb)]
            continue
        # 第一份 (T1, E1) 折线在第二份温度表读数处插值/外推，再加第二份 E2
        _xs, _ys = _curve_points(tt1[key[0]], va)
        merged_vals[key] = [
            int(round(_interp_curve(_xs, _ys, _t2[i]) + vb[i]))
            for i in range(len(vb))]
    if not merged_vals:
        raise ValueError("两份文件没有同名频段的 TempErr 数组，无法合并")
    only_second = [k for k in map2 if k not in map1]
    nl = "\r\n" if "\r\n" in str(text1) else "\n"
    lines = str(text1).replace("\r\n", "\n").split("\n")
    done = set()
    for i, band, field, _vals, _raw in _temp_err_entries(text1):
        key = (band, field)
        if key not in merged_vals:
            continue
        m = _TEMP_ERR_LINE_RE.match(lines[i])
        if not m:
            continue
        lines[i] = "%s%s = %s" % (
            lines[i][:m.start(1)], m.group(1), _fmt_int_list(merged_vals[key]))
        done.add(key)
    if len(done) != len(merged_vals):
        raise ValueError("部分合并字段在第一份文本中无法写回")
    # 被合并频段的 TemperatureTable 改为第二份的值（与插值后的 TempErr 同一横坐标）
    tdone = set()
    for i, band, _vals in _temp_table_entries(text1):
        _t2 = band_t2.get(band)
        if _t2 is None or band in tdone:
            continue
        m = _TEMP_TABLE_LINE_RE.match(lines[i])
        if not m:
            continue
        lines[i] = "%s%s = %s" % (
            lines[i][:m.start(1)], m.group(1), _fmt_int_list(_t2))
        tdone.add(band)
    if len(tdone) != len(band_t2):
        raise ValueError("部分频段的 TemperatureTable 在第一份文本中无法写回")
    info = {"fields": len(merged_vals),
            "only_first": [_disp(k) for k in only_first],
            "only_second": [_disp(k) for k in only_second],
            "table_from_second": table_from_second,
            "table_interp": table_interp,
            "table_fallback": table_fallback,
            "table_max_diff": table_max_diff}
    return nl.join(lines), info

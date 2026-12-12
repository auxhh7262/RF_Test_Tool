#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""制式驱动层（RAT profile）—— CMW500 多制式射频测试工具。

设计目的
--------
把「信令建网 / 信道配置 / TX 测量 / BLER 灵敏度」这些**制式相关**的 SCPI
命令与指标口径集中到一处；主工具 cmw500_multirat_tool.py 只保留传输、电源、
断点、导出、GUI 这些**制式无关**的公共流程。

LTE 走原路径（RAT=None），行为与归档在 legacy_lte/ 的旧 LTE 工具一致，作为回归基线。
WCDMA / GSM 走本文件的 profile。

命令依据
--------
* R&S CMW500 Operating Manual 1202.3986.32-03：
    - 9.4 WCDMA Command Reference（General Measurement Settings / Multi Evaluation）
    - WCDMA Signaling Command Reference（配置树 CONF:WCDMa:SIGN:*）
* RsCmwWcdmaSig / RsCmwWcdmaMeas 官方 SCPI API 文档（3.8.10.26）：
    - CONF:WCDMa:SIGN:RFSettings:CARRier:CHANnel:DL   （设 DL UARFCN，UL 自动推导）
    - CONF:WCDMa:SIGN:RFSettings:CARRier:BAND          （工作频段 OB1..OB26）
    - CONF:WCDMa:SIGN:CELL:CARRier:SCODe               （主扰码索引 ×16）
    - CONF:WCDMa:SIGN:BER? / READ:... / FETC:...        （BLER/BER 接收机测量）
    - ROUT:WCDMa:MEAS:SCENario:CSPath 'WCDMA Sig1'      （Combined Signal Path）
    - FETC:WCDMa:MEAS:MEValuation:TRACe:EVMagnitude:RMS:AVERage?
    - FETC:WCDMa:MEAS:MEValuation:STATe?                （OFF/RDY/RUN）
* 3GPP TS 34.121（WCDMA RF）、TS 45.005（GSM RF）

⚠️ 实机验证清单
--------------
标注 ``[VERIFY]`` 的命令是从文档树推断的标准写法，尚未在本工具实机上跑过。
首次接入仪表时建议用工具的「命令自检」逐条写入并读取 ``SYST:ERR?``，
把不被接受的命令在本文件里改掉即可 —— 主流程代码无需改动。
"""

import json
import os
import re

APP_DIR = os.path.dirname(os.path.abspath(__file__))

RAT_LTE = "LTE"
RAT_WCDMA = "WCDMA"
RAT_GSM = "GSM"
RAT_CHOICES = (RAT_LTE, RAT_WCDMA, RAT_GSM)

# ---------------------------------------------------------------------------
# 模组制式锁定（AT*BAND，ASR cat.1 口径）
# 建小区前先让 UE 停在目标制式，避免它在上一次制式里搜网导致注册慢/注册不上：
#   AT*BAND=5 → LTE（原 LTE 工具在切 TDD 前就会补发这条）
#   AT*BAND=1 → WCDMA
#   AT*BAND=0 → GSM
# 三条取值已于 2026-12-01 实机确认（WCDMA/GSM 侧 1/0 生效，注册明显加快），
# 不再是「待验证」项；换模组固件后若注册仍慢，再用 config.json 覆盖重试：
# at_lock_lte / at_lock_wcdma / at_lock_gsm（多条用 ; 分隔）。
# ---------------------------------------------------------------------------
RAT_AT_LOCK = {
    RAT_LTE: "AT*BAND=5",
    RAT_WCDMA: "AT*BAND=1",
    RAT_GSM: "AT*BAND=0",
}


def _load_json(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


# ---------------------------------------------------------------------------
# 频段/信道数据（来自 RF Band Tool，3GPP 表本地快照）
# ---------------------------------------------------------------------------

_BAND_DATA_CACHE = {}


def load_band_data(rat):
    """返回 (bands_dict, refsens_dict)。数据缺失时返回空 dict，不抛异常。

    结果按 rat 缓存：频段数据是静态快照，判定函数（频差限值等）每行都会
    查，不缓存的话 971 组合要反复读几百次 JSON。
    """
    cached = _BAND_DATA_CACHE.get(rat)
    if cached is not None:
        return cached
    folder = {RAT_WCDMA: "WCDMA", RAT_GSM: "GSM"}.get(rat, "")
    if not folder:
        return {}, {}
    base = os.path.join(APP_DIR, "specs", folder)
    out = (_load_json(os.path.join(base, "bands.json")),
           _load_json(os.path.join(base, "refsens.json")))
    _BAND_DATA_CACHE[rat] = out
    return out


def wcdma_segment_channels(seg):
    """展开一个 WCDMA UARFCN 段（values 段或 n_min..n_max step 段）。"""
    if seg.get("values"):
        return [int(x) for x in seg["values"]]
    try:
        lo, hi = int(seg.get("n_min", 0)), int(seg.get("n_max", 0))
        step = int(seg.get("step") or 1)
    except (TypeError, ValueError):
        return []
    if hi < lo or step <= 0:
        return []
    # 全信道表可能上万条，等距抽样避免生成巨大列表
    if (hi - lo) // step > 20000:
        step = max(step, ((hi - lo) // 20000 + 1) * step)
    return list(range(lo, hi + 1, step))


def wcdma_segment_start_freq_mhz(seg, direction="dl"):
    """段的起始频率（TS 25.101：N = 5 × (f[MHz] − f_offs)）。

    B2/B4/B5 等频段有两个段：general 段 f_offs=0，additional 段 f_offs 非 0，
    且 additional 段 UARFCN 数字比 general 段小得多。按 UARFCN 数字排序会把
    additional 段误排到最前，按频率排序必须把 f_offs 算进去。
    """
    try:
        offs = float(seg.get("f_offs") or 0)
    except (TypeError, ValueError):
        offs = 0.0
    chans = wcdma_segment_channels(seg)
    if not chans:
        return None
    return min(chans) / 5.0 + offs


def _contained_freq_segments(ranges, tol=0.15):
    """返回被其它段频率范围**完全包含**的段下标集合。

    WCDMA 的 general/additional 两段本质是同一载波在相邻频段的两种 UARFCN
    编号，频率范围几乎完全重合（B2：general 1932.4~1987.6，additional
    1932.5~1987.5）。三信道逐段各取 3 点时两段会测到近乎相同的频点，纯属
    浪费时间（144237.log B2 实测 6 个信道，两段各 3 点频率只差 0.1MHz）。
    仅用于 want<=3 的重复段抑制；范围完全相等的段保留下标靠前那段。
    tol 允许 0.15MHz 边界差，覆盖 general/additional 0.1MHz 的端点偏移。
    """
    drop = set()
    n = len(ranges)
    for i in range(n):
        if ranges[i] is None:
            continue
        li, hi = ranges[i]
        for j in range(n):
            if i == j or ranges[j] is None:
                continue
            lj, hj = ranges[j]
            bigger = (lj < li - tol or hj > hi + tol)
            contains = (lj <= li + tol and hj >= hi - tol)
            if contains and (bigger or (not bigger and j < i)):
                drop.add(i)
                break
    return drop


def wcdma_channel_positions(band_rec, want=3):
    """WCDMA 三信道：**每个 UARFCN 段各取低/中/高 3 点**（与 GSM 同口径）。

    - 多段频段（B2/B4/B5/B7/B12/…）逐段各取 3 点，段按起始频率由低到高排列；
    - **want<=3 时若某段频率范围被另一段完全包含则跳过被包含段**（general
      已覆盖 additional 全范围，测了就是重复；2026-12-09 B2 实测证实）；
      跳过后只剩一段则回到「低/中/高」标签，组合数从 6 降为 3；
    - 单段（B1/B8）仍是「低/中/高」3 点；
    - additional 段 f_offs 非 0，绝不按 UARFCN 数字跨段排序。
    """
    segs = (band_rec.get("uarfcn") or {}).get("dl", {}).get("segments") or []
    info = []
    for idx, seg in enumerate(segs):
        chans = wcdma_segment_channels(seg)
        if not chans:
            continue
        freq = wcdma_segment_start_freq_mhz(seg, "dl")
        info.append((freq if freq is not None else float("inf"), idx,
                     sorted(set(chans))))
    info.sort(key=lambda x: (x[0], x[1]))
    if not info:
        return []
    # 三信道：丢弃被外层段完全包含的重复段（general 覆盖 additional）
    if want <= 3 and len(info) > 1:
        ranges = []
        for _f, _i, chans in info:
            try:
                offs = float(segs[_i].get("f_offs") or 0)
            except (TypeError, ValueError):
                offs = 0.0
            ranges.append((min(chans) / 5.0 + offs, max(chans) / 5.0 + offs))
        drop = _contained_freq_segments(ranges)
        if drop:
            info = [x for k, x in enumerate(info) if k not in drop]
    labels = ("低", "中", "高")
    multi = len(info) > 1
    out = []
    for n, (_freq, _idx, chans) in enumerate(info, 1):
        if want <= 1 or len(chans) <= want:
            picks = list(range(len(chans)))[:max(want, 1)]
        else:
            picks = sorted(set(int(round(i * (len(chans) - 1) / float(want - 1)))
                               for i in range(want)))
        for j, i in enumerate(picks[:max(want, 1)]):
            tag = labels[j] if j < len(labels) else str(j + 1)
            out.append(("段%d%s" % (n, tag) if multi else tag, chans[i]))
    return out


def gsm_segment_start_mhz(seg):
    """GSM ARFCN 段的起始频率 MHz（优先 DL，缺 DL 用 UL；都没有返回 None）。

    E-GSM900 这类双段频段的 ARFCN 顺序与频率顺序**相反**：
      段 0~124     → f_dl_start 935.0 MHz
      段 975~1023  → f_dl_start 925.2 MHz
    所以多段排序必须按频率，不能按 ARFCN 数字大小。
    """
    for key in ("f_dl_start", "f_ul_start"):
        try:
            return float(seg[key])
        except (KeyError, TypeError, ValueError):
            continue
    return None


def gsm_channel_positions(band_rec, want=3):
    """GSM 三信道：**每个连续 ARFCN 段各取低/中/高 3 点**。

    - 多段频段（E-GSM900 / R-GSM900 / ER-GSM900）共 2×3=6 点，段按
      `f_dl_start`（缺失退 `f_ul_start`）由低到高排列，位置标签带「段N」前缀；
    - 单段频段维持原来的「低/中/高」标签不变；
    - 段内等距取首/中/末（want>3 时线性取点），不跨段插值、不合并去重，
      否则双段只测 3 点会漏掉另一段的频点。
    """
    segs = []
    for idx, seg in enumerate(band_rec.get("segments") or []):
        try:
            lo, hi = int(seg.get("n_min", 0)), int(seg.get("n_max", 0))
        except (TypeError, ValueError):
            continue
        if hi < lo:
            continue
        freq = gsm_segment_start_mhz(seg)
        # 频率未知放最后，同频按原配置顺序（稳定排序）
        segs.append((freq if freq is not None else float("inf"), idx, lo, hi))
    segs.sort(key=lambda x: (x[0], x[1]))
    if not segs:
        return []
    # 与 WCDMA 同规则：want<=3 时丢弃被外层段频率范围完全包含的重复段。
    # GSM 现有多段频段（E/R/ER-GSM900）各段频率并不互相包含，不会被过滤；
    # 这里统一实现，避免将来新增重叠段时漏处理。
    if want <= 3 and len(segs) > 1:
        ranges = []
        for freq, _idx, lo, hi in segs:
            if freq is None or freq == float("inf"):
                ranges.append(None)
            else:
                ranges.append((freq, freq + (hi - lo) * 0.2))
        drop = _contained_freq_segments(ranges)
        if drop:
            segs = [x for k, x in enumerate(segs) if k not in drop]
    labels = ("低", "中", "高")
    multi = len(segs) > 1
    out = []
    for n, (_freq, _idx, lo, hi) in enumerate(segs, 1):
        chans = list(range(lo, hi + 1))
        if want <= 1 or not chans:
            picks = [0]
        elif len(chans) <= want:
            picks = list(range(len(chans)))
        else:
            picks = sorted(set(int(round(i * (len(chans) - 1) / float(want - 1)))
                               for i in range(want)))
        for j, i in enumerate(picks[:max(want, 1)]):
            tag = labels[j] if j < len(labels) else str(j + 1)
            out.append(("段%d%s" % (n, tag) if multi else tag, chans[i]))
    return out


def wcdma_all_channels(band_rec):
    """展开 WCDMA 频段全部 DL UARFCN，按**频率**由低到高，不做抽样/截断。

    多段频段的 additional 段 UARFCN 数字小但频率与 general 段相近（B2
    CH412 = 1932.4MHz < CH9662 = 1932.4MHz 同段起点），按数字升序会把
    两个段拆成"低/中/高"时严重偏斜，全信道模式也按频率排序保持一致。
    """
    segs = (band_rec.get("uarfcn") or {}).get("dl", {}).get("segments") or []
    out = {}
    for seg in segs:
        offs = 0.0
        try:
            offs = float(seg.get("f_offs") or 0)
        except (TypeError, ValueError):
            pass
        for ch in wcdma_segment_channels(seg):
            out[ch] = ch / 5.0 + offs
    return sorted(out, key=lambda c: (out[c], c))


def wcdma_channel_freq_mhz(band_key, uarfcn, direction="dl"):
    """按频段表把 UARFCN 换算成中心频率 MHz（含段内 f_offs）。

    TS 25.101：N = 5 × (f − f_offs)。B2/B4/B5 的 additional 段 f_offs
    非 0，旧实现直接 N/5 会把 B2 CH412 算成 82.4MHz（实际 1932.4MHz）。
    找不到段/频段时退回 N/5，保持旧行为不报错。
    """
    try:
        n = int(uarfcn)
    except (TypeError, ValueError):
        return None
    bands, _ = load_band_data(RAT_WCDMA)
    rec = bands.get(str(band_key).lstrip("Bb")) or bands.get(str(band_key)) or {}
    segs = ((rec.get("uarfcn") or {}).get(direction) or {}).get("segments") or []
    for seg in segs:
        chans = wcdma_segment_channels(seg)
        if n not in chans:
            continue
        try:
            offs = float(seg.get("f_offs") or 0)
        except (TypeError, ValueError):
            offs = 0.0
        return n / 5.0 + offs
    return n / 5.0


def wcdma_dl_to_ul_uarfcn(band_key, dl_uarfcn):
    """按 3GPP 频段表把 DL UARFCN 换算成配对 UL UARFCN。

    WCDMA FDD 的 UL/DL UARFCN 不同（B1 差 950、B8 差 225），不能直接拿
    DL/5 当上行频率。bands.json 里每个频段的 DL/UL segments 一一对应，
    找到 DL 所在段后用段内相对位置映射；TDD（如 B32 无 UL 段）返回 None。
    """
    if dl_uarfcn is None:
        return None
    try:
        dl_n = int(dl_uarfcn)
    except (TypeError, ValueError):
        return None
    bands, _ = load_band_data(RAT_WCDMA)
    rec = bands.get(str(band_key).lstrip("Bb")) or bands.get(str(band_key)) or {}
    dl_segs = ((rec.get("uarfcn") or {}).get("dl") or {}).get("segments") or []
    ul_segs = ((rec.get("uarfcn") or {}).get("ul") or {}).get("segments") or []
    for idx, seg in enumerate(dl_segs):
        lo, hi = int(seg.get("n_min", 0)), int(seg.get("n_max", 0))
        if not (lo <= dl_n <= hi) or idx >= len(ul_segs):
            continue
        useg = ul_segs[idx]
        ul_lo, ul_hi = int(useg.get("n_min", 0)), int(useg.get("n_max", 0))
        if ul_hi < ul_lo:
            continue
        ul_n = ul_lo + (dl_n - lo)
        if ul_lo <= ul_n <= ul_hi:
            return ul_n
    # 兜底：按全段 n_min 偏移（单段频段与上面一致；多段越界时才走这里）
    try:
        dl_min = int((rec.get("uarfcn") or {}).get("dl", {}).get("n_min"))
        ul_min = int((rec.get("uarfcn") or {}).get("ul", {}).get("n_min"))
        ul_n = ul_min + (dl_n - dl_min)
        return ul_n if ul_n > 0 else None
    except (AttributeError, KeyError, TypeError, ValueError):
        return None


def wcdma_channel_in_band(band_key, uarfcn, direction="dl"):
    """UARFCN 是否落在该 WCDMA 频段的某个 UARFCN 段内（严格范围）。

    wcdma_dl_to_ul_uarfcn() 末尾有「按全段 n_min 偏移」兜底，越界的 DL 也会
    算出 UL（B2 传 DL10563 返回 10163），不能拿它的返回值判断信道合法性。
    初始化建网必须做本函数的严格校验，否则把 B1 残留信道配到 B2 会被仪表
    回 -222 Data out of range（2026-12-12 续测日志实证）。
    """
    if uarfcn in (None, ""):
        return False
    try:
        n = int(uarfcn)
    except (TypeError, ValueError):
        return False
    bands, _ = load_band_data(RAT_WCDMA)
    rec = bands.get(str(band_key).lstrip("Bb")) or bands.get(str(band_key)) or {}
    segs = ((rec.get("uarfcn") or {}).get(direction) or {}).get("segments") or []
    for seg in segs:
        try:
            if int(seg.get("n_min", 0)) <= n <= int(seg.get("n_max", 0)):
                return True
        except (TypeError, ValueError):
            continue
    return False


def wcdma_uarfcn_freq_mhz(uarfcn, band=None, direction="dl"):
    """WCDMA UARFCN → 中心频率 MHz。

    给了 band 时按 TS 25.101 的 N = 5 × (f − f_offs) 查段，additional 段
    必须加 f_offs；不给 band 时退回旧口径 N/5（兼容老调用与自检）。
    """
    if uarfcn is None:
        return None
    if band is not None:
        return wcdma_channel_freq_mhz(band, uarfcn, direction)
    try:
        return int(uarfcn) / 5.0
    except (TypeError, ValueError):
        return None


def gsm_all_channels(band_rec):
    """展开 GSM 频段全部 ARFCN（segments 各段 n_min..n_max），升序去重。"""
    out = set()
    for seg in band_rec.get("segments") or []:
        lo, hi = int(seg.get("n_min", 0)), int(seg.get("n_max", 0))
        if hi >= lo:
            out.update(range(lo, hi + 1))
    return sorted(out)


# ---------------------------------------------------------------------------
# GSM 功率控制等级 PCL（TS 45.005 §4.1，MS class 4）
#   900 族（GSM450/480/850/P/E/R/ER-GSM900）：PCL 5..19 → 33..5 dBm
#     （PCL5=33dBm 起每级 -2 dB，PCL19=5dBm；0~4 属更高功率等级，class 4 不用）
#   DCS1800/PCS1900：PCL 0..15 → 30..0 dBm（每级 -2 dB）
# ---------------------------------------------------------------------------
GSM_PCL_DBM = {
    "900": {pcl: 39 - 2 * (pcl - 2) for pcl in range(5, 20)},
    "dcs": {pcl: 30 - 2 * pcl for pcl in range(0, 16)},
}
# 「最大 PCL」= MS 最大发射功率对应的 PCL（编号最小）：900 族 = 5（33dBm），
# DCS/PCS = 0（30dBm）；「最小 PCL」= 各族范围上界：900 族 19（5dBm）、DCS/PCS 15（0dBm）。
# 用户可输入范围就取该族完整阶梯：900 族 5..19，DCS/PCS 0..15。
GSM_DCS_BANDS = ("DCS 1800", "PCS 1900")

# ---------------------------------------------------------------------------
# 频段键 → CMW500 信令频段代号
# 依据 2026-12-01 厂商参考工具 ASRrun V2.0.8 的实测日志：
#   CONF:GSM:SIGN:BAND G18  = DCS 1800（日志里 TCH 711 / BCCH 735）
#   CONF:GSM:SIGN:BAND G09  = GSM 900（E-GSM 扩展段用 G09 + TCH 975 即可）
# 旧代码直接下发频段中文名（"DCS 1800"），CMW500 不认这个取值 → 小区看起来
# 起来了（ON,ADJ），但 UE 一直 +CREG:0 / CESQ 无服务、注册不上，
# 这也是 ATD112 报 +CME ERROR:100 的真正原因。
# 未出现在参考日志里的频段按 R&S 命名惯例给值并标 [VERIFY]，
# 首次上机跑该频段时用 SYST:ERR? / 实际注册情况核对。
# ---------------------------------------------------------------------------
GSM_BAND_CMW_CODE = {
    "GSM_450": "G04",       # [VERIFY] 参考日志无此频段（手册枚举 G04=GSM400）
    "GSM_480": "G04",       # [VERIFY] 手册枚举无独立 GSM480，归入 G04
    "GSM_850": "G085",      # 手册枚举 G085=GSM850（2026-12-02 长跑实录：G85 被
                            # 回 -141；CMW500 手册 "G04|GG08|G085|G09|G18|G19"）
    "P_GSM_900": "G09",     # 参考日志实测
    "E_GSM_900": "G09",     # 参考日志实测（TCH 975 即扩展段）
    "R_GSM_900": "G09",     # 手册枚举无独立 RGSM，R-GSM 信道(955-1023)落 EGSM 段
    "ER_GSM_900": "G09",
    "DCS 1800": "G18",      # 参考日志实测
    "PCS 1900": "G19",      # 2026-12-01 长跑 299 组合实测无报错
}
# GSM GT800 若将来要用：手册代号 GG08。

# BCCH 与 TCH 的默认信道间隔（参考日志 G18: TCH 711 → BCCH 735，差 24）
GSM_BCCH_OFFSET = 24
# 可以下发 CONF:GSM:SIGN:CELL:BINDicator 的频段代号：仪表只接受 DCS1800/PCS1900
# 这两个（G18/G19），G09/G85 会回 -141 Invalid character data（2026-12-01
# 17:39 log 实录：组合 1 配置后 -141,"...BINDicator G09"）。参考工具同样只在
# G18 时下发 BINDicator。
GSM_BAND_INDICATOR_OK = ("G18", "G19")
# 调制谱/开关谱结果数组的排布（2026-12-01 实机逐项核实，别再按"等间距"猜）：
#   `FETCh:GSM:MEAS:MEValuation:SMODulation|SSWitching:FREQuency?` 返回
#   1 个可靠性标志 + **41 个值槽** = 20 个负频偏 + 1 个载波 + 20 个正频偏；
#   数值槽与 `CONF:GSM:MEAS:MEV:SMOD|SSW:OFR` 频偏表**由内向外**一一对应：
#     · 正侧：下标 20+k → 频偏表第 k 项（k=1..n），
#     · 负侧：下标 20-k → 同频偏的负值，
#     · 下标 20 = 载波本身：调制谱恒 0.00 dB，开关谱 = 实测突发功率（dBm）。
#   仪表频偏表最多 20 项，出厂默认并不完整：
#     SMOD = 100/200/250/400/600/800/1000/1200/1400/1600/1800 kHz（3GPP 全表，
#            每个频偏在 §4.2.1.3 表 a1)/b1) 都有限值，全部测）
#     SSW  = 400/600/1200/1800 kHz（表 4.2-4a 只有这四列）
#   所以 meas_config_commands 里把调制谱表下发成 3GPP 全表；开关谱表只下发
#   4.2-4a 有限值的四点——800/1000/1400 kHz 规范没给限值，不测也不出报告行。
#   旧实现曾把 SSW 也下发成 7 点（含无限值的 800/1000/1400k），报告里那三行
#   Limit 空、标"仅记录"；2026-12-07 按用户要求直接从测试项里去掉。
# 旧实现把 41 槽当成"±2.0 MHz、100 kHz/点"的等距网格（错），于是 SSW 的 4 个
# 真实频偏被标成 ±0.1/±0.2/±0.3/±0.4 MHz，看起来像"只测到 ±0.4 MHz"。
# 单位：调制谱 dB（相对载波）；开关谱 dBm（绝对功率，需减载波换 dBc）。
GSM_MOD_OFFSETS_HZ = (100000, 200000, 250000, 400000, 600000, 800000,
                      1000000, 1200000, 1400000, 1600000, 1800000)
GSM_SW_OFFSETS_HZ = (400000, 600000, 1200000, 1800000)
GSM_SPEC_SLOTS = 20          # 单侧最多槽位（仪表 OFRequence 上限）
GSM_SPEC_CENTER_IDX = 20     # 载波在"去掉可靠性后"数组里的下标
# ---------------------------------------------------------------------------
# 输出射频谱限值 —— 照抄 3GPP 原表，不做「一律 -60」这种简化：
#   · 调制谱：TS 45.005 §4.2.1.3 表 a1)（GSM 400/900/850/700 MS，Case 1 = GMSK）
#             与表 b1)（DCS 1800 MS）。单位 dB（30 kHz 内相对载波功率），
#             行 = **功率等级**，列 = 频偏。
#   · 开关谱：TS 45.005 §4.2.2 表 4.2-4a（MS）。单位 **dBm（绝对功率）**，
#             30 kHz 滤波 + peak hold 测量，行 = 功率等级，
#             列只有 400 / 600 / 1200 / 1800 kHz 四点。
# 三个必须记牢的口径（2026-12-01 对照 Rel-19 原文核实，别再按印象写）：
#   ① 开关谱**不是** -60 dBc。MS 限值是绝对 dBm，且随功率等级变：
#        ≥39 dBm 行 = -21 / -26 / -32 / -36 dBm
#        ≤37 dBm 行 = -23 / -26 / -32 / -36 dBm
#      本工具只在最大 PCL 测（900 族 33 dBm、DCS/PCS 30 dBm），两族都落在
#      ≤37 dBm 行 → 数值相同，所以「两族同一套限值」是巧合而不是假设。
#      表外频偏（800/1000/1400 kHz）**3GPP 没有给限值**（表只有那四列），
#      报告里 Limit 留空、不判定；不要自行插值——插出来的数（1.4 MHz 会得
#      -33.33 dBm）规范里不存在，写进报告会被当成合格判据。
#      表里两行是功率**类别**（39 dBm = 8 W 机型；≤37 dBm = 其余全部等级），
#      按阈值取行，不在两行之间插值。
#   ② 调制谱限值同样随功率等级变：≥600 kHz<1800 kHz 在 ≥39 dBm 行放宽到
#      -66 dB、37 dBm 行 -64、35 dBm 行 -62，只有 ≤33 dBm 行才是 -60。
#   ③ 400 kHz 那一列对 8-PSK/QPSK/16-QAM/32-QAM 是 -54 dB（表注 *）；本工具
#      只测 GMSK，故取 -60。
# 只用于报告里的「Limit 列 + 超限标红」，不参与合格判定（判定仍走各指标 lim 配置）。
# ---------------------------------------------------------------------------
# 调制谱列序：100 / 200 / 250 / 400 / ≥600<1800 / ≥1800<3000 / ≥3000<6000 / ≥6000 kHz
# （DCS 表只有 7 列：… / ≥600<1800 / ≥1800<6000 / ≥6000）
GSM_MOD_LIMIT_TABLE = {
    "900": [   # TS 45.005 表 a1)，Case 1（GMSK）
        (39, (0.5, -30.0, -33.0, -60.0, -66.0, -69.0, -71.0, -77.0)),
        (37, (0.5, -30.0, -33.0, -60.0, -64.0, -67.0, -69.0, -75.0)),
        (35, (0.5, -30.0, -33.0, -60.0, -62.0, -65.0, -67.0, -73.0)),
        (33, (0.5, -30.0, -33.0, -60.0, -60.0, -63.0, -65.0, -71.0)),
    ],
    "dcs": [   # TS 45.005 表 b1)，Case 1（GMSK）
        # PCS 1900 用表 c1)：列比 b1 多切一刀（600~<1200 / 1200~<1800），
        # 但本工具只用 PCL0 = 30 dBm 那一行，而 c1 的 30 dBm 行与 b1 的
        # 30 dBm 行数值完全相同（-60/-60/-65/-73），所以两族合并到这。
        # 若以后要测 33 dBm 的 PCS 机型，必须补 c1 的 33 dBm 行
        # （1.8M 处 -68，比这里 32 dBm 行的 -67 还严 1 dB），不能直接借用。
        (36, (0.5, -30.0, -33.0, -60.0, -60.0, -71.0, -79.0)),
        (34, (0.5, -30.0, -33.0, -60.0, -60.0, -69.0, -77.0)),
        (32, (0.5, -30.0, -33.0, -60.0, -60.0, -67.0, -75.0)),
        (30, (0.5, -30.0, -33.0, -60.0, -60.0, -65.0, -73.0)),
        (28, (0.5, -30.0, -33.0, -60.0, -60.0, -63.0, -71.0)),
        (26, (0.5, -30.0, -33.0, -60.0, -60.0, -61.0, -69.0)),
        (24, (0.5, -30.0, -33.0, -60.0, -60.0, -59.0, -67.0)),
    ],
}
# 开关谱：TS 45.005 表 4.2-4a，列 = 400 / 600 / 1200 / 1800 kHz，单位 dBm
GSM_SW_LIMIT_OFFSETS_HZ = (400000, 600000, 1200000, 1800000)
GSM_SW_LIMIT_TABLE = {
    39: (-21.0, -26.0, -32.0, -36.0),   # ≥39 dBm（8 W 机型）
    37: (-23.0, -26.0, -32.0, -36.0),   # ≤37 dBm（本工具的 33/30 dBm 都在这一行）
}
# 调制谱绝对例外（TS 45.005 §4.2.1.4.1 iii) 表 4.2-1「Exceptions for MS
# wideband noise level」）：表 ax)/bx)/cx) 的相对限值若比下表的绝对下限**更严**，
# 改用绝对下限（即实际生效限值 = max(相对限值, 绝对下限 - 载波功率)）。
#   <600 kHz：所有频段一律 -36 dBm；
#   600 ~ <1800 kHz：900 族 -51 dBm，DCS1800/PCS1900 -56 dBm；
#   ≥1800 kHz：900 族 -46 dBm，DCS1800/PCS1900 -51 dBm。
# 高功率档（33/30 dBm）例外全部不生效（只有低 PCL 才会顶到下限）；
# 参考工具 ASRrun 把 DCS/PCS 600~1600k 的下限写成 -51（应为 -56，偏严但保守）。
GSM_MOD_ABS_FLOORS = {
    "900": {"lt600": -36.0, "mid": -51.0, "hi": -46.0},
    "dcs": {"lt600": -36.0, "mid": -56.0, "hi": -51.0},
}
# 相位误差限值（TS 45.005 §4.6.1 GMSK）：148 bit 突发有效段内
# RMS ≤ 5°、峰值 ≤ 20°。各 GSM 频段统一，无按频段/功率分档。
GSM_PHASE_RMS_LIMIT = 5.0
GSM_PHASE_PEAK_LIMIT = 20.0
# 频率误差（TS 45.010 §6.1「MS carrier frequency」）：MS 载波频率准确度
# ≤ 0.1 ppm（GSM400 为 0.2 ppm，本工具不测 GSM400 族）；限值随载波频率
# 缩放（900 族 UL ≈ ±90 Hz、DCS ≈ ±177 Hz、PCS ≈ ±188 Hz）。
GSM_FREQ_ERR_PPM = 0.1
GSM_FREQ_ERR_PPM_GSM400 = 0.2
GSM400_BAND_KEYS = ("GSM_450", "GSM_480")

# ---------------------------------------------------------------------------
# 3GPP ACLR / EVM / 频率误差 协议限值（单一数据源，2026-12-11 对照规范核定）
# ---------------------------------------------------------------------------
# ACLR 邻道下限（dB，越大越好；判定 v < limit 即 FAIL）
#   WCDMA: TS 25.101 表 6.11 / TS 34.121-1 表 5.10B.1 → ±5MHz=33、±10MHz=43
#   LTE  : TS 36.101 表 6.6.2.3.1-1 E-UTRA=30；表 6.6.2.3.2-1 UTRA1=33、UTRA2=36
# 注意：旧实现把 WCDMA 的 UTRA1/UTRA2 与 LTE 的 E-UTRA 混用同一个 30 dB 配置值，
#       会把 30~33 dB 的不合格 WCDMA UE 误判 PASS（UTRA1）或放过更多（UTRA2）。
ACLR_LIMIT_WCDMA_UTRA1_DB = 33.0
ACLR_LIMIT_WCDMA_UTRA2_DB = 43.0
ACLR_LIMIT_LTE_EUTRA_DB = 30.0
ACLR_LIMIT_LTE_UTRA1_DB = 33.0
ACLR_LIMIT_LTE_UTRA2_DB = 36.0

# EVM 上限（%，越小越好；判定 v > limit 即 FAIL）
#   LTE  : TS 36.101 表 6.5.2.1.1-1 → QPSK/BPSK=17.5、16QAM=12.5、64QAM=9.0
#   WCDMA: TS 25.101 §6.8.2.1 → QPSK=17.5、16QAM=14.0
# 本工具上行 RMC 固定 QPSK（build RMC:UL ...,QPSK），故默认取 17.5；16QAM/64QAM
# 仅供将来扩展调制时按实际调制选值，不参与当前 QPSK 判定。
EVM_LIMIT_LTE_PCT = {"QPSK": 17.5, "BPSK": 17.5, "16QAM": 12.5, "64QAM": 9.0}
EVM_LIMIT_WCDMA_PCT = {"QPSK": 17.5, "16QAM": 14.0}

# 频率误差：LTE TS 36.101 §6.5.1 / WCDMA TS 25.101 §6.3 均为 ±0.1 ppm 相对量，
# 随上行载频缩放。绝对 Hz 限值 = 0.1e-6 × f_UL(Hz) = 0.1 × f_UL(MHz)。
FREQ_ERR_PPM_LTE = 0.1
FREQ_ERR_PPM_WCDMA = 0.1


def freq_err_limit_hz(f_ul_mhz, ppm):
    """0.1 ppm 频率误差限值（Hz）= ppm × f_UL(MHz)。f_UL 取不到返回 None。"""
    try:
        if f_ul_mhz is None:
            return None
        return float(ppm) * float(f_ul_mhz)
    except (TypeError, ValueError):
        return None


def aclr_limit_db(rat_key, neighbor):
    """按制式 + 邻道返回 ACLR 协议下限（dB）。

    neighbor: 'eutra1' | 'utra1' | 'utra2'。返回 None 表示该制式无此邻道。
    """
    k = str(rat_key or "").upper()
    if k == "WCDMA":
        return {"utra1": ACLR_LIMIT_WCDMA_UTRA1_DB,
                "utra2": ACLR_LIMIT_WCDMA_UTRA2_DB}.get(neighbor)
    if k == "LTE":
        return {"eutra1": ACLR_LIMIT_LTE_EUTRA_DB,
                "utra1": ACLR_LIMIT_LTE_UTRA1_DB,
                "utra2": ACLR_LIMIT_LTE_UTRA2_DB}.get(neighbor)
    return None


def evm_limit_pct(rat_key, modulation="QPSK"):
    """按制式 + 调制返回 EVM 协议上限（%）；未知调制回退 QPSK。"""
    k = str(rat_key or "").upper()
    table = EVM_LIMIT_WCDMA_PCT if k == "WCDMA" else EVM_LIMIT_LTE_PCT
    return table.get(str(modulation or "QPSK").upper(), table.get("QPSK"))
# TS 51.010 语音参考灵敏度（900/850/DCS/PCS 族统一 -102 dBm）：
# bands.json 没有 refsens 字段时的回退值，用于首信道灵敏度扫描的种子。
GSM_REFSENS_DBM = -102.0


def gsm_cmw_band(band_key):
    """频段键 → CMW500 代号；未登记的原样返回（现场可直接写 G09/G18）。"""
    return GSM_BAND_CMW_CODE.get(str(band_key), str(band_key))


def gsm_band_key_by_label(label):
    """界面显示名 → bands.json 键（组合标签里写的是 name，如 'E-GSM 900'，
    JSON 键是 'E_GSM_900'）。本身就是键、或找不到时原样返回。"""
    s = str(label or "").strip()
    bands = load_band_data(RAT_GSM)[0]
    if s in bands:
        return s
    for k, rec in bands.items():
        if str(rec.get("name") or "").strip() == s:
            return k
    # 混合写法兜底：'P_GSM 900' / 'P-GSM-900' / 'P_GSM_900' 都指向同一键。
    # 现场/自检里出现过 'P_GSM 900'（下划线+空格），早期只把下划线换成
    # 连字符，空格没归一 → 查不到键 → CMW 代号落空 → 1800→1900 中转选错。
    def _norm(x):
        return "".join(ch for ch in str(x).lower()
                       if ch not in (" ", "_", "-"))
    for k in bands:
        if _norm(k) == _norm(s):
            return k
    return s


def gsm_bcch_for(band_key, tch):
    """由 TCH 推 BCCH：+24，越出该频段 ARFCN 范围时反向取 -24。"""
    try:
        tch = int(tch)
    except (TypeError, ValueError):
        return None
    lo, hi = 0, 1023
    try:
        rec = load_band_data(RAT_GSM)[0].get(str(band_key)) or {}
        segs = rec.get("segments") or []
        if segs:
            lo = min(int(s["n_min"]) for s in segs)
            hi = max(int(s["n_max"]) for s in segs)
    except Exception:
        pass
    for cand in (tch + GSM_BCCH_OFFSET, tch - GSM_BCCH_OFFSET):
        if lo <= cand <= hi:
            return cand
    return tch


def gsm_offset_list(raw):
    """`CONF:GSM:MEAS:MEV:SMOD|SSW:OFR?` 回读 → 已启用的频偏列表（Hz）。

    仪表回读形如 `4.000000E+005,6.000000E+005,...,OFF,OFF`：已启用的排在
    前面，后面是 OFF 占位（共 20 项）。解析失败就给空表，调用方回退到
    本模块的 3GPP 全表常量。
    """
    out = []
    for x in str(raw or "").split(","):
        x = x.strip()
        if not x:
            continue
        up = x.upper()
        if up.startswith("OFF") or up.startswith("ON"):
            continue
        try:
            out.append(int(round(float(x))))
        except (TypeError, ValueError):
            continue
    return out


def gsm_spec_offset_payload(offsets_hz):
    """频偏列表 → `OFRequence` 参数串：20 个位置，前 n 个数值，其余 OFF。

    实测语法（CMW500 FW 3.8.10，2026-12-01 18:0x）：
      · `OFR 400000,600000,...`（少于 20 项）→ -109 Missing parameter；
      · `OFR 400000,ON,600000,ON,...`（成对 ON/OFF）→ -103 Invalid separator；
      · `OFR 400000,600000,...,OFF,OFF,...`（恰好 20 项）→ 正常，回读一致。
    """
    vals = ["%d" % int(o) for o in list(offsets_hz or ())[:GSM_SPEC_SLOTS]]
    vals += ["OFF"] * (GSM_SPEC_SLOTS - len(vals))
    return ",".join(vals)


def gsm_spectrum_points(raw, offsets_hz):
    """频谱数组 → [(频偏 MHz, 值)]（含载波点；未测到为 None）。

    排布见模块头 GSM_MOD_OFFSETS_HZ 注释：两侧都从载波往外、依次对应频偏表
    第 1..n 项，因此第 k 项的值落在下标 20±k 上。
    """
    body = [x.strip() for x in str(raw or "").split(",")][1:]
    if len(body) <= GSM_SPEC_CENTER_IDX:
        return []

    def val(i):
        try:
            return float(body[i])
        except (TypeError, ValueError, IndexError):
            return None

    n = min(len(offsets_hz or ()), GSM_SPEC_SLOTS)
    c = GSM_SPEC_CENTER_IDX
    out = [(0.0, val(c))]
    for k in range(1, n + 1):
        off = float(offsets_hz[k - 1]) / 1e6
        out.append((-off, val(c - k)))
        out.append((off, val(c + k)))
    out.sort(key=lambda p: p[0])
    return out


def gsm_spectrum_pairs(points):
    """[(频偏, 值)] → 仪表 Table View 的 [(频偏, Negative, Positive)]。

    中心载波点（频偏 0）不出现；两侧都为空（NCAP/NAV）的频偏整行跳过。
    """
    d = {}
    for o, v in points or []:
        d[round(o, 4)] = v
    rows = []
    for o in sorted({abs(k) for k in d if abs(k) > 1e-9}):
        neg, pos = d.get(-o), d.get(o)
        if neg is None and pos is None:
            continue
        rows.append((o, neg, pos))
    return rows


def _gsm_mod_row(band_key, power_dbm):
    """→ (该功率等级的限值元组, '900'/'dcs', 实际采用的功率 dBm)。

    表 a1)/b1) 按 MS **功率等级**分行（900 族 39/37/35/33 dBm；DCS 36/34/32/
    30/28/26/24 dBm）。§4.2.1.1 只对 **BTS** 写了「功率落在两行之间时线性
    插值」，MS 没有这条规则，所以这里也不插值：本工具用标称功率（PCL 换算）
    查表，恰好落在某一行上，直接取该行。
    功率高于最高行 → 最高行；低于最低行 → 最低行；未知 → 最低功率行（最严）。
    """
    fam = "dcs" if str(band_key or "") in GSM_DCS_BANDS else "900"
    rows = GSM_MOD_LIMIT_TABLE[fam]
    try:
        p = None if power_dbm is None else float(power_dbm)
    except (TypeError, ValueError):
        p = None
    if p is None:
        return rows[-1][1], fam, float(rows[-1][0])
    if p >= rows[0][0]:
        return rows[0][1], fam, float(rows[0][0])
    if p <= rows[-1][0]:
        return rows[-1][1], fam, float(rows[-1][0])
    for row in rows:            # 表按功率降序：取第一条不高于该功率的行
        if p >= row[0]:
            return row[1], fam, float(row[0])
    return rows[-1][1], fam, float(rows[-1][0])


def _gsm_sw_row(power_dbm):
    """→ (各点限值 dBm 元组, 行标签)。

    表 4.2-4a 只有两行，且两行是**功率类别**而不是连续函数：
    39 dBm 行 = 最大输出 39 dBm（8 W）的机型，≤37 dBm 行 = 其余全部功率
    等级。按阈值取行，**不在两行之间插值**（38 dBm 那种中间值规范里没有）。
    """
    try:
        p = 37.0 if power_dbm is None else float(power_dbm)
    except (TypeError, ValueError):
        p = 37.0
    if p >= 39.0:
        return GSM_SW_LIMIT_TABLE[39], "39 dBm"
    return GSM_SW_LIMIT_TABLE[37], "≤37 dBm"


def gsm_mod_limit_detail(offset_mhz, band_key=None, power_dbm=None):
    """调制谱限值明细 → dict（给报告写来源说明用）。

    limit          实际生效的相对限值（dB，相对载波）
    table_rel      表 a1)/b1) 的相对限值（dB）
    floor_abs      §4.2.1.4.1 表 4.2-1 绝对例外下限（dBm）
    floor_rel      绝对下限折算成相对载波（floor_abs - 标称功率）
    floor_applied  True = 相对限值更严、例外下限生效（仅低功率档发生）
    """
    vals, fam, used_p = _gsm_mod_row(band_key, power_dbm)
    try:
        o = abs(float(offset_mhz)) * 1000.0
    except (TypeError, ValueError):
        o = 400.0
    if o < 200:
        idx = 0
    elif o < 250:
        idx = 1
    elif o < 400:
        idx = 2
    elif o < 600:
        idx = 3
    elif o < 1800:
        idx = 4
    elif fam == "900":
        idx = 5 if o < 3000 else (6 if o < 6000 else 7)
    else:
        idx = 5 if o < 6000 else 6
    idx = min(idx, len(vals) - 1)
    table_rel = float(vals[idx])
    region = "lt600" if o < 600 else ("mid" if o < 1800 else "hi")
    floor_abs = float(GSM_MOD_ABS_FLOORS[fam][region])
    # 例外下限折算用**组合实际标称功率**（PCL 换算），不能用表行功率——
    # 低 PCL 查表会钳到最低行（33 dBm），用行功率折算会让例外永不生效，
    # 而协议比较的是该档实际发射功率的绝对发射值。取不到才退表行功率。
    try:
        p_ref = float(power_dbm)
    except (TypeError, ValueError):
        p_ref = float(used_p)
    floor_rel = floor_abs - p_ref
    applied = floor_rel > table_rel
    return {"limit": max(table_rel, floor_rel), "table_rel": table_rel,
            "floor_abs": floor_abs, "floor_rel": floor_rel,
            "floor_applied": applied}


def gsm_mod_spectrum_limit(offset_mhz, band_key=None, power_dbm=None):
    """调制谱实际生效限值（dB，相对载波）。

    来源 = TS 45.005 §4.2.1.3 表 a1)/b1)（按频偏落列，列内定值不插值）
    与 §4.2.1.4.1 iii) 表 4.2-1 绝对例外（相对限值更严时改用绝对下限，
    即 max(表值, 下限-标称功率)）两者中较宽松的一条 —— 协议原文
    「if a requirement in tables ax), bx) and cx) is tighter than the
    limit given in the following, the latter shall be applied instead」。
    """
    return gsm_mod_limit_detail(offset_mhz, band_key, power_dbm)["limit"]


def gsm_sw_spectrum_limit(offset_mhz=None, power_dbm=None):
    """开关谱限值（**dBm 绝对功率**）—— TS 45.005 §4.2.2 表 4.2-4a。

    表里只有 400 / 600 / 1200 / 1800 kHz 四列，**其余频偏 3GPP 没有规定
    限值**，本函数返回 None；调用方必须把 Limit 留空、不判定、不标红。

    不要为了"填满表格"去插值：800/1000/1400 kHz 线性插值会得到 -28 /
    -30 / -33.33 dBm 这类数，那只是相邻两点连线，不是规范要求。
    仪表出厂 SSW 频偏表恰好就是这四个点，也从侧面印证规范只测这四点。
    """
    ys, _label = _gsm_sw_row(power_dbm)
    try:
        o = abs(float(offset_mhz)) * 1e6      # MHz → Hz（表用 Hz）
    except (TypeError, ValueError):
        return None
    for i, f in enumerate(GSM_SW_LIMIT_OFFSETS_HZ):
        if abs(o - f) <= 1000.0:              # 1 kHz 容差：频偏表全是整 kHz
            return float(ys[i])
    return None


def gsm_orfs_limit_summary(band_key, power_dbm):
    """→ (调制谱限值说明, 开关谱限值说明)，写进报告「测试配置」页自证来源。

    直接用本次实际采用的表行生成，改表/换功率等级时说明自动跟着变。
    """
    vals, fam, used_p = _gsm_mod_row(band_key, power_dbm)
    parts = ["100k:%+.1f" % vals[0], "200k:%.0f" % vals[1],
             "250k:%.0f" % vals[2], "400k:%.0f" % vals[3],
             "600k-1.8M:%.0f" % vals[4]]
    if fam == "900":
        parts += ["1.8-3M:%.0f" % vals[5], "3-6M:%.0f" % vals[6],
                  ">6M:%.0f" % vals[7]]
    else:
        parts += ["1.8-6M:%.0f" % vals[5], ">6M:%.0f" % vals[6]]
    mod = "TS 45.005 §4.2.1.3 表%s %s %.0f dBm 行 | 调制谱(dB): %s" % (
        "b1)" if fam == "dcs" else "a1)",
        "DCS1800" if fam == "dcs" else "900族", used_p, " ".join(parts))
    _fl = GSM_MOD_ABS_FLOORS[fam]
    mod += "；另有 §4.2.1.4.1 表4.2-1 绝对例外（相对限更严时改用）：" \
           "<600k %.0f dBm / 600k-1.8M %.0f dBm / ≥1.8M %.0f dBm" % (
               _fl["lt600"], _fl["mid"], _fl["hi"])
    ys, label = _gsm_sw_row(power_dbm)
    sw = "TS 45.005 §4.2.2 表4.2-4a %s 行 | 开关谱(dBm): " \
         "400k:%.0f 600k:%.0f 1.2M:%.0f 1.8M:%.0f" \
         "（规范只有这四个频偏；800/1000/1400k 无限值，已不测）" % (
             label, ys[0], ys[1], ys[2], ys[3])
    return mod, sw


def gsm_pcl_family(band_key):
    """频段 → PCL 表族：'dcs'（DCS1800/PCS1900）或 '900'（其余）。"""
    return "dcs" if str(band_key) in GSM_DCS_BANDS else "900"


def gsm_pcl_dbm(band_key, pcl):
    """PCL → 标称功率 dBm（TS 45.005）；非法 PCL 返回 None。"""
    try:
        return GSM_PCL_DBM[gsm_pcl_family(band_key)].get(int(pcl))
    except (TypeError, ValueError):
        return None


# ---------------------------------------------------------------------------
# GSM 各功率控制等级的**输出功率容差**（TS 45.005 表 4.1-4a/4b/4c）
#   注意：限值不是各档统一 ±2dB，而是随 PCL 分档变化——高功率档 ±2/±3、
#   低功率档放宽到 ±4/±5。功率图上下限、判定必须按这张表取。
#   报告按 normal conditions（常规工作环境）取；extreme 供极端条件参考。
#   table 4.1-4a：GSM400/900/ER/850/700，PCL 0-2=39dBm±2 / 3-15=±3 / 16-19=±5
#   table 4.1-4b：DCS1800，29=36±2 / 30-8=±3 / 9-13=±4 / 14-19=±5
#   table 4.1-4c：PCS1900 同 DCS（PCL0/3 class1/2 例外 ±2，本工具按 class3/4）
# ---------------------------------------------------------------------------
def gsm_pcl_power_tolerance(band_key, pcl, conditions="normal"):
    """返回该 PCL 的功率容差 (dB)；取不到返回 None。

    conditions: 'normal'（默认，报告口径）或 'extreme'。

    口径（TS 45.005 §4.1.1）：
      · 最高功率档（PCLmax：900族=5、DCS/PCS=0）命令功率等于该 power class
        最大标称功率，按 §4.1.1(ii) 适用 **class 最大功率容差**（表 4.1-1，
        normal ±2 / extreme ±2.5），不是逐 PCL 表的 ±3。
      · 其余档按逐 PCL 表 4.1-4a（900 族）/ 4.1-4b（DCS）/ 4.1-4c（PCS）。
      · 只覆盖工具实际可测范围：900 族 5~19、DCS/PCS 0~15（见 gsm_pcl_allowed）。
        协议表里 900 族 0~4、DCS 29~31、PCS 30/31 等更高功率档本工具不测
        （PCS 1900 根本没有 PCL30/31 档），超范围一律返回 None。
    """
    try:
        p = int(pcl)
    except (TypeError, ValueError):
        return None
    fam = gsm_pcl_family(band_key)
    # §4.1.1(ii)：PCL = 该 class 最大标称功率时用 class 容差（表 4.1-1）
    if p == gsm_maxpower_pcl(band_key):
        return 2.0 if str(conditions).lower().startswith("norm") else 2.5
    # 严格按工具可测范围，超范围一律 None（不凭协议表造档位）
    lo, hi = gsm_pcl_allowed(band_key)
    if not (lo <= p <= hi):
        return None
    if fam == "900":
        # TS 45.005 表 4.1-4a：GSM400/900/ER/850/700（本工具测 5~19）
        if p <= 15:
            n, e = 3.0, 4.0
        else:  # 16~19
            n, e = 5.0, 6.0
    else:
        # TS 45.005 表 4.1-4b (DCS) / 4.1-4c (PCS)：本工具测 0~15，
        # 两族在 0~15 的标称功率与容差完全一致，无需分族。
        if p <= 8:
            n, e = 3.0, 4.0
        elif p <= 13:
            n, e = 4.0, 5.0
        else:  # 14~15
            n, e = 5.0, 6.0
    return n if str(conditions).lower().startswith("norm") else e


def gsm_arfcn_ul_freq_mhz(band_key, arfcn):
    """ARFCN → 上行载波频率 MHz（TS 45.005 表 5.2 口径）。

    band_key 兼容界面显示名（'E-GSM 900'）与 JSON 键（'E_GSM_900'）。
    用 specs/GSM/bands.json 各频段 segments 的 f_ul_start 逐段线性插值
    （GSM 信道间隔 200 kHz：f_ul = f_ul_start + 0.2×(ARFCN - n_min)）。
    找不到频段/信道时退回该频段 UL 中心频率；数据全缺返回 None。
    """
    try:
        arfcn = int(arfcn)
    except (TypeError, ValueError):
        return None
    rec = load_band_data(RAT_GSM)[0].get(gsm_band_key_by_label(band_key)) or {}
    segs = rec.get("segments") or []
    for s in segs:
        try:
            lo, hi = int(s["n_min"]), int(s["n_max"])
            f0 = float(s["f_ul_start"])
        except (KeyError, TypeError, ValueError):
            continue
        if lo <= arfcn <= hi:
            return f0 + 0.2 * (arfcn - lo)
    try:
        return (float(rec["f_ul_low"]) + float(rec["f_ul_high"])) / 2.0
    except (KeyError, TypeError, ValueError):
        return None


def gsm_arfcn_dl_freq_mhz(band_key, arfcn):
    """ARFCN → 下行载波频率 MHz（TS 45.005 表 5.2 口径）。

    与 gsm_arfcn_ul_freq_mhz() 同源：优先按 segments 的 f_dl_start 逐段插值，
    缺失时用该频段 spacing_mhz 加到上行频率上（FDD 固定双工间隔）。
    结果表按 TX/RX 勾选显示 UL/DL 频率时用。
    """
    try:
        arfcn = int(arfcn)
    except (TypeError, ValueError):
        return None
    rec = load_band_data(RAT_GSM)[0].get(gsm_band_key_by_label(band_key)) or {}
    segs = rec.get("segments") or []
    for s in segs:
        try:
            lo, hi = int(s["n_min"]), int(s["n_max"])
            f0 = float(s["f_dl_start"])
        except (KeyError, TypeError, ValueError):
            continue
        if lo <= arfcn <= hi:
            return f0 + 0.2 * (arfcn - lo)
    ul = gsm_arfcn_ul_freq_mhz(band_key, arfcn)
    if ul is None:
        return None
    try:
        return ul + float(rec["spacing_mhz"])
    except (KeyError, TypeError, ValueError):
        # 个别频段没有 spacing_mhz：用 f_dl_low/f_ul_low 之差
        try:
            return ul + float(rec["f_dl_low"]) - float(rec["f_ul_low"])
        except (KeyError, TypeError, ValueError):
            return None


def gsm_freq_err_limit_hz(band_key, arfcn=None):
    """GSM 频率误差限值（Hz）—— TS 45.010 §6.1「MS carrier frequency」。

    MS 载波频率准确度 ≤ 0.1 ppm（GSM400 族放宽到 0.2 ppm）；限值随**上行
    载波频率**缩放（900 族 ≈ ±90 Hz、DCS ≈ ±177 Hz、PCS ≈ ±188 Hz）。
    band_key 兼容显示名与 JSON 键。ARFCN 给不出频率时退回该频段 UL 中心；
    全缺返回 None（不判定）。
    """
    band_key = gsm_band_key_by_label(band_key)
    ppm = (GSM_FREQ_ERR_PPM_GSM400 if str(band_key) in GSM400_BAND_KEYS
           else GSM_FREQ_ERR_PPM)
    f = gsm_arfcn_ul_freq_mhz(band_key, arfcn)
    if f is None:
        rec = load_band_data(RAT_GSM)[0].get(str(band_key)) or {}
        try:
            f = (float(rec["f_ul_low"]) + float(rec["f_ul_high"])) / 2.0
        except (KeyError, TypeError, ValueError):
            return None
    return ppm * f


def gsm_pcl_allowed(band_key):
    """该频段合法的 PCL 范围 (lo, hi)：900 族 5..19，DCS/PCS 0..15。

    多频段混选时按「各自取本族范围」处理：同一条输入串对 900 族只取 5~19、
    对 DCS/PCS 只取 0~15（见 gsm_parse_pcl_list 的按频段过滤）。
    """
    if gsm_pcl_family(band_key) == "dcs":
        return (0, 15)
    return (5, 19)


def gsm_maxpower_pcl(band_key):
    """「最大 PCL」：MS 最大发射功率对应的 PCL（900 族=5，DCS/PCS=0）。"""
    return 0 if gsm_pcl_family(band_key) == "dcs" else 5


def gsm_minpower_pcl(band_key):
    """「最小 PCL」：MS 最小发射功率对应的 PCL（900 族=19，DCS/PCS=15）。"""
    return gsm_pcl_allowed(band_key)[1]


def gsm_parse_pcl_list(band_key, raw):
    """解析用户输入的 PCL 列表："5" / "5-19" / "5, 7-10, 19"。

    支持逗号分隔的单值与区间（含首末）；越界项按该频段自己的合法范围
    （900 族 5~19 / DCS.PCS 0~15）丢弃 —— 多频段混选时同一串输入对每个
    频段各自过滤，因此可返回空列表（调用方跳过该频段，不静默改成最大 PCL）。
    """
    lo_min, hi_max = gsm_pcl_allowed(band_key)
    out = set()
    for token in re.split(r"[,，;；\s]+", str(raw or "").strip()):
        if not token:
            continue
        m = re.match(r"^(\d+)(?:[-~]\s*(\d+))?$", token)
        if not m:
            continue
        a = int(m.group(1))
        b = int(m.group(2)) if m.group(2) else a
        if a > b:
            a, b = b, a
        for pcl in range(a, b + 1):
            if lo_min <= pcl <= hi_max:
                out.add(pcl)
    return sorted(out)


# ---------------------------------------------------------------------------
# WCDMA profile
# ---------------------------------------------------------------------------

class WcdmaProfile(object):
    """WCDMA FDD 12.2kbps RMC 口径（对齐 3GPP TS 34.121）。

    与 LTE 的关键差异：
      · 信道 = UARFCN（无带宽选择，固定 3.84 MHz）
      · 小区需主扰码，RMC 固定 DL/UL 12.2 kbps
      · 接收机指标 = BER（FETC:WCDMa:SIGN:BER? 第 1 结果），不是 EBLer:REL?
      · TX 结果从 MEV TRACe 树取 EVM / 频率误差 / 相位误差 / ACLR
    """

    key = RAT_WCDMA
    label = "WCDMA"
    sig_root = "WCDMa:SIGN"
    meas_root = "WCDMa:MEAS"
    master = "WCDMA Sig1"
    at_lock_cmd = RAT_AT_LOCK[RAT_WCDMA]

    # TX 指标口径（沿用现有勾选结构，映射到 WCDMA 可测量项）
    metric_keys = ("power", "evm", "aclr", "freq", "sensitivity")
    metric_labels = {
        "power": "功率",
        "evm": "EVM",
        "aclr": "ACLR",
        "freq": "频率误差",
        "sensitivity": "灵敏度(BER)",
    }
    # 灵敏度扫描的判据量名：TS 34.121-1 §6.2.5 参考灵敏度用 BER ≤ 0.001，
    # 报告里必须写「BER ≤ x%」，不是 LTE 的 Throughput(%) 也不是 BLER。
    # 主流程用 100 - BER 当等价 Throughput 比较，但列名/单位按制式。
    sens_metric_label = "BER"
    # 下行电平列名（WCDMA 扫的是 CPICH 功率，不是 RS EPRE）
    sens_level_label = "CPICH Power(dBm)"
    # WCDMA 全部指标都在 MEV 一轮里取（无独立 SPEC 测量）
    tx_spec_keys = ()

    def channel_cmd(self, channel, band="", bw=""):
        # DL UARFCN；UL 信道由仪表按频段自动配对
        # 用完整写法对齐初始化 cell_init_commands（RFSettings:CARRier1:CHANnel）
        return ("CONF:%s:RFSettings:CARRier1:CHANnel:DL %d"
                % (self.sig_root, int(channel)))

    def load_bands(self):
        return load_band_data(RAT_WCDMA)

    def channels_for(self, band_rec, want=3):
        return wcdma_channel_positions(band_rec, want)

    def all_channels(self, band_rec):
        """全信道枚举：该频段全部 DL UARFCN（升序）。"""
        return wcdma_all_channels(band_rec)

    def band_label(self, key, rec):
        # bands.json 的 "band" 是罗马数字（I/II/…），界面统一显示 B1/B2…
        return "B%s" % str(key).lstrip("Bb")

    def refsens_for(self, band, refsens):
        for k in (str(band), str(band).lstrip("B")):
            if k in refsens:
                v = refsens[k]
                if isinstance(v, dict):
                    v = v.get("refsens") or v.get("value") or v.get("level")
                try:
                    return float(v)
                except (TypeError, ValueError):
                    pass
        return None

    def cell_init_commands(self, cfg, band="", bw=""):
        """返回 (命令列表, meta)。命令严格对齐参考工具 ASRrun V2.0.8 2026-12-02 log（L38-69）。

        命令顺序完全按参考工具排列（15:27:15~15:27:21），前缀用 WCDM / MEAS，
        注意 SIGN 和 MEAS 两套根的不同用法：MEAS 用于 ROUT/TRIG/INIT 测量配置，
        SIGN 用于 CELL/CONN/RFS/UL/DL 小区配置。

        2026-12-02 晚修：加 Cell OFF→ON 重启逻辑到 init_worker（rat_drivers 只返回
        初始化命令，重启是主流程行为，见 cmw500_multirat_tool.py _init_worker 内
        "CSW 永远 ON 时 Cell OFF→ON 重启"那段）。
        """
        p = self.sig_root    # WCDM:SIGN
        m = self.meas_root   # WCDM:MEAS
        # 复位由主流程 _init_worker 连接后统一做（build_reset_commands），此处不重复
        c = []

        def f(key, default=0.0):
            try:
                return float(cfg.get(key, default))
            except (TypeError, ValueError):
                return default

        # 0. 先关小区（参考 L40）——清除旧残留
        c.append("SOUR:%s:CELL:STAT OFF" % p)

        # 1. 开关矩阵（参考 L41）
        c.append("ROUT:%s:SCEN:SCEL RF1C,RX1,RF1C,TX1" % p)

        # 2. 下行初始功率 + AWGN（参考 L42-43）——初始化时设低电平让 UE 容易搜到
        c.append("CONF:%s:RFSettings:CARRier1:COPower -56.1" % p)
        c.append("CONF:WCDMa:SIGN:RFSettings:CARRier1:AWGN OFF")   # 参考 L43

        # 3. 工作频段（参考 L44-46）
        if band:
            ob = str(band).lstrip("Bb")
            c.append("CONF:%s:CARRier:BAND OB%s" % (p, ob))

        # 4. 信道配置（参考 L47-50）——直接设 DL，再查 UL 后设 UL
        # 2026-12-12 修：旧实现无条件用 B1 默认 10563/9613，与传入 band 无关；
        # 断点续测按 B2 建网时下发 B1 信道，仪表回 -222 越界。现在按当前 band
        # 严格校验 cfg 里的信道（可能是上次测别的频段残留），越界则回退到本
        # 频段低信道 + 协议配对 UL。正常从头测时主流程会传入 combos[0] 的实际
        # 信道，这里仍保留带内优先，避免误改用户显式指定。
        _bk = str(band).lstrip("Bb") if band else ""

        def _cfg_ch(key):
            v = cfg.get(key)
            if v in (None, ""):
                return None
            try:
                return int(v)
            except (TypeError, ValueError):
                return None

        dl_ch = _cfg_ch("wcdma_dl_channel")
        if dl_ch is not None and _bk and not wcdma_channel_in_band(_bk, dl_ch, "dl"):
            dl_ch = None
        if dl_ch is None:
            try:
                _rec = load_band_data(RAT_WCDMA)[0].get(_bk) or {}
                dl_ch = int(wcdma_channel_positions(_rec, 3)[0][1])
            except (IndexError, TypeError, ValueError):
                dl_ch = 10563
        ul_ch = _cfg_ch("wcdma_ul_channel")
        if ul_ch is not None and _bk and not wcdma_channel_in_band(_bk, ul_ch, "ul"):
            ul_ch = None
        if ul_ch is None and _bk:
            ul_ch = wcdma_dl_to_ul_uarfcn(_bk, dl_ch)
        if ul_ch is None:
            ul_ch = dl_ch - 950   # 默认间隔（无频段信息时的最后兜底）
        c.append("CONF:%s:RFSettings:CARRier1:CHANnel:DL %d" % (p, dl_ch))
        c.append("CONF:%s:RFSettings:CARRier:CHANnel:UL %d" % (p, ul_ch))

        # 5. 扰码（参考 L51-52）——完整命令 CARRier1:SCODe
        try:
            scode = int(cfg.get("wcdma_scode", 0) or 0)
        except (TypeError, ValueError):
            scode = 0
        c.append("CONF:%s:UL:SCOD #H0" % p)
        c.append("CONF:%s:CELL:CARRier1:SCODe #H%X" % (p, scode))

        # 6. 小区物理参数（参考 L53-62）
        c.append("CONF:%s:CELL:PSD ON" % p)
        c.append("CONF:%s:UL:TPC:SET CLO;MODE A1S1;TPOW -20" % p)    # 初始 CLO -20dBm
        c.append("CONF:%s:DL:CARR1:LEV:PCP -3.3" % p)                 # 主 CPICH（参考 L55）
        c.append("CONF:%s:DL:LEVel:PSCH -8.3; SSCH -8.3; PCCP -5.3; SCCP -5.3; PICH -8.3; AICH -8.3" % p)
        c.append("CONF:%s:DL:LEV:DPCH ON; DPCH -10.3" % p)
        c.append("CONF:%s:CELL:MCC 1;MNC 1, D2;LAC 1" % p)           # 小区 ID（参考 L58）
        c.append("CONF:%s:UER:ENAB OFF" % p)                           # UER 关闭（参考 L59）
        c.append("CONF:%s:CELL:RESelection:QUALity -18,-115" % p)      # 重选参数（参考 L60）
        c.append("CONF:%s:DL:ENH:DPCH:POFF 0" % p)                    # DPCH POFF（参考 L61）
        c.append("CONF:%s:UL:PRAC:DRXC 8" % p)                         # 开环功率控制 DRXC（参考 L62）

        # 7. 12.2kbps RMC + TFCS（参考 L63-66）——RMC 在最后
        c.append("CONF:%s:CONN:RMC:KTLR OFF" % p)
        c.append("CONF:%s:CONN:UET RMC" % p)
        c.append("CONF:%s:CONN:RMC:DRAT R12K2,R12K2" % p)
        c.append("CONF:%s:UPL:GFAC:RMC1 8, 15; RMC2 8, 15; RMC3 8, 15; RMC4 8, 15" % p)

        # 8. 测量路由 + 触发源（参考 L67-69）——注意用 MEAS 根
        c.append("SYST:RES 'WCDMA Meas1'")
        c.append("ROUT:%s:SCEN:CSP 'WCDMA Sig1'" % m)                  # MEAS 根（不是 SIGN）
        c.append("TRIG:%s:MEV:SOUR 'WCDMA Sig1: Frame Trigger'" % m)

        meta = {
            "p": p, "m": m,
            "cell_on": "SOUR:%s:CELL:STAT ON" % p,
            "cell_off": "SOUR:%s:CELL:STAT OFF" % p,
            "cell_state_q": "SOUR:%s:CELL:STAT:ALL?" % p,
            "conn_cmd": "CALL:%s:CSW:ACT CONN" % p,
            "conn_state_q": "FETC:%s:CSW:STAT?" % p,
        }
        return c, meta

    def tx_queries(self, cfg):
        """WCDMA TX MEV FETCh 命令（对齐 CMW500 Operating Manual 2.0.10 §26.5.3.25/26）。

        手册实锤：
          · MOD:AVER? 返回 14 个值（+末尾 NCAP/NAV），0-based: Reliability, EVMrms,
            EVMpeak, MagErrorRMS, MagErrorPeak, PhErrorRMS, PhErrorPeak, IQoffset,
            IQimbalance, CarrFreqErr, TransTimeErr, UEpower, PowerSteps, PhaseDisc
          · SPEC:AVER?（无 RELative 参数！WCDMA Multi Eval 不支持 RELative）
            返回 dBm 绝对值，0-based: Reliability, CarrierPower, ACLRminus2(-10MHz),
            ACLRminus1(-5MHz), ACLRplus1(+5MHz), ACLRplus2(+10MHz), OBW, ...
            ACLR 报表口径 = CarrierPower_dBm - ACLR_dBm（正数 dB，越大越好，与 LTE 一致）
        """
        m = self.meas_root
        mod = "FETC:%s:MEV:MOD:AVER?" % m
        return {
            "init": "INIT:%s:MEV" % m,
            "state": "FETC:%s:MEV:STAT?" % m,
            # 手册 §26.5.3.26：FETCh:WCDMa:MEAS:MEV:MOD:AVER?
            "power": mod,
            "evm": mod,
            "freq": mod,
            "phase": mod,
            # 手册 §26.5.3.25：FETCh:WCDMa:MEAS:MEV:SPEC:AVER? （无 RELative！）
            "aclr": "FETC:%s:MEV:SPEC:AVER?" % m,
        }

    # MOD:AVER? 0-based index（CMW500 Operating Manual 2.0.10 Page 2085 实锤）
    # 实机交叉验证（3 组 CH10562/10700/10838 全吻合手册）
    MOD_IDX = {
        "power": 11,      # UE power (dBm)，手册 1-based index 12
        "evm": 1,         # EVMrms (%)，手册 1-based index 2
        "freq": 9,        # CarrFreqErr (Hz)，手册 1-based index 10
        "phase": 5,       # PhErrorRMS (deg)，手册 1-based index 6
        "phase_peak": 6,  # PhErrorPeak (deg)，手册 1-based index 7
    }

    # SPEC:AVER? 0-based index（CMW500 Operating Manual 2.0.10 Page 2081 实锤）
    # 返回 dBm 绝对值，报表转「相对载波低多少 dB」= CarrierPower - ACLR_dBm
    SPEC_IDX = {
        "carrier": 1,     # CarrierPower (dBm)
        "aclr_utra2_lo": 2,   # -10MHz
        "aclr_utra1_lo": 3,   # -5MHz
        "aclr_utra1_hi": 4,   # +5MHz
        "aclr_utra2_hi": 5,   # +10MHz
        "obw": 6,             # Occupied BW (MHz)
    }

    def meas_config_commands(self, cfg, band=""):
        """WCDMA TX 测量配置（参考 ASRrun 2026-12-02 log，对齐 TS 34.121）。

        这是 WCDMA 12.2kbps RMC 标准测试的必要参数，缺一不可：
          · DMOD A3G / AMOD WOOF — 正确的解调与分析方式
          · DSF SF4 — 专用信道 SF，必须与 RMC 12.2kbps 匹配
          · CDTH -16.0 / ROT 0 / SCO 10 — Code Domain 分析限值
          · GFAC TFCS — 已在 cell 初始化里下发
        """
        m = self.meas_root
        # 所有 18 个 MEV 结果项全开（参考 log）：POW/EVM/ACLR/FERR/PERR 等
        res = ",".join(["ON"] * 18)
        return [
            "CONF:%s:MEV:REP SING; SCON NONE; MSC 3; PSL 0; SYNC ANY" % m,
            "CONF:%s:MEV:MPER:MOD FULL" % m,             # 调制周期 FULL
            "CONF:%s:MEV:DMOD:MOD A3G" % m,              # 解调方式 A3G（关键！）
            "CONF:%s:MEV:AMOD:MOD WOOF" % m,             # 分析方式 WOOF（关键！）
            "CONF:%s:MEV:CDTH:MOD -16.0" % m,            # Code Domain 阈值
            "CONF:%s:MEV:SSC:MOD 0" % m,                 # Secondary Scrambling Code
            "CONF:%s:MEV:DSF:MOD SF4" % m,               # 专用信道 SF（关键，12.2kbps RMC）
            "CONF:%s:MEV:ROT:MOD 0" % m,                 # Rotation
            "CONF:%s:MEV:SCO:MOD 10" % m,                # Serving Code
            "CONF:%s:MEV:LIM:RCD:EECD ON,2,256,ON,15,64,ON,60,256,"
            "OFF,30,256,OFF,168,4,OFF,168,4,OFF,168,4,OFF,168,4" % m,
            "CONF:%s:MEV:RES %s" % (m, res),             # 全部 18 结果项 ON
        ]

    def parse_tx(self, raw_map):
        """解析 WCDMA TX（完全对齐 CMW500 手册 0-based index）。

        MOD:AVER? → power/evm/freq/phase 标量（用 MOD_IDX）
        SPEC:AVER? → aclr_* 正 dB 标量（CarrierPower_dBm - 邻道 dBm，与 LTE 同口径）
        同时保留原始串到 out["_mod_raw"]/out["_spec_raw"] 供 one_shot 注入 list。
        """
        out = {"reliability": "", "valid": False}

        # --- MOD:AVER? 解析 ---
        mod_raw = str((raw_map or {}).get("power") or "")
        mod_parts = [x.strip() for x in mod_raw.split(",")] if mod_raw else []
        out["_mod_raw"] = mod_raw
        if mod_parts:
            out["reliability"] = mod_parts[0].upper()
            for key, idx in self.MOD_IDX.items():
                if len(mod_parts) > idx:
                    try:
                        v = float(mod_parts[idx])
                        # NCAP/NAV → None
                        if str(mod_parts[idx]).upper() in ("NCAP", "NAV", "INV"):
                            v = None
                        out[key] = v
                    except (TypeError, ValueError):
                        pass

        # --- SPEC:AVER? 解析（dBm → dBc）---
        spec_raw = str((raw_map or {}).get("aclr") or "")
        spec_parts = [x.strip() for x in spec_raw.split(",")] if spec_raw else []
        out["_spec_raw"] = spec_raw
        if spec_parts:
            def _f(s):
                try:
                    v = float(s)
                    if str(s).upper() in ("NCAP", "NAV", "INV"):
                        return None
                    return v
                except (TypeError, ValueError):
                    return None

            carrier = _f(spec_parts[self.SPEC_IDX["carrier"]]) \
                if len(spec_parts) > self.SPEC_IDX["carrier"] else None

            for key, idx in self.SPEC_IDX.items():
                if key == "carrier":
                    continue
                if len(spec_parts) > idx:
                    dbm = _f(spec_parts[idx])
                    if dbm is not None and carrier is not None:
                        # 仪表返回邻道绝对 dBm；报表统一存「低多少 dB」的正数，
                        # 与 LTE 的 ACLR 列（下限 30 dB，越大越好）一致。
                        out[key] = round(carrier - dbm, 1)
                    else:
                        out[key] = None

        out["valid"] = any(k in out and out[k] is not None
                           for k in ("power", "evm", "freq"))
        return out

    def maxpower_command(self, cfg):
        # WCDMA 用 TPC ALL1 把 UE 推到满功率（TS 34.121 5.4.2）
        try:
            settle = max(0.0, float(cfg.get("tpc_settle", 2.5) or 2.5))
        except (TypeError, ValueError):
            settle = 2.5
        return {"set_max": "CONF:%s:UL:TPC:SET ALL1" % self.sig_root,  # [VERIFY]
                "settle": settle}

    def sens_power_commands(self, cfg, mode, power_min, band=""):
        p = self.sig_root
        if mode == "low":
            # WCDMA 的 TPC:SET 不接受 MINPower（那是 LTE 树里的值，仪表回
            # -141 Invalid character data；2026-12-08 144304.log 连报 5 次，
            # 使 Pmin 档上行功率根本没设下去、TX 全 Rel=4）。参考工具 ASRrun
            # 初始化就用 CLO;MODE A1S1;TPOW -20，全程只用该值与 ALL1。
            if power_min is not None:
                return (["CONF:%s:UL:TPC:SET CLO;MODE A1S1;TPOW %.1f"
                         % (p, power_min)],
                        "闭环目标 %.1f dBm" % power_min)
            # Pmin 留空 = 协议最小输出功率：TS 34.121-1 §5.4.3 要求 UE
            # 发射 < -49dBm（ normative < -50dBm）。CMW500 WCDMA 的 TPC 树
            # 不接受 LTE 的 MINPower（-141），只能用 CLO 闭环目标；TPOW -50
            # 即把闭环目标压到仪表下限，等价于最小功率工况。旧实现留空也发
            # TPOW -20（-20dBm 是自定义低功率点，不是 Pmin），已修正。
            return (["CONF:%s:UL:TPC:SET CLO;MODE A1S1;TPOW -50" % p],
                    "闭环目标 -50 dBm（协议最小输出功率，TS34.121 §5.4.3）")
        return (["CONF:%s:UL:TPC:SET ALL1" % p], "ALL1（UE 最大发射功率）")

    def bler_commands(self, cfg, level):
        """灵敏度档的 BLER 测量命令（参考 ASRrun L355-373）。

        参考工具灵敏度流程：
          BER 配置（初始化时） → 切信道 → 确认 CSW=CEST
          → INIT:BER → 设电平（RFSettings:CARRier1:COPower）
          → 确认 CSW=CEST → INIT:BER → FETC:BER:STAT:ALL? → FETCh:BER?

        关键：参考工具用 RFSettings:CARRier1:COPower 设灵敏度电平，
        不是 DL:CARR1:LEV:PCP（旧命令 -113）。
        """
        p = self.sig_root
        # 统计深度：默认对齐参考工具（ASRrun 2026-12-07 WCDMA 日志灵敏度段
        # 一直下发 CONF:WCDM:SIGN:BER:TBL 100，即约 2s/点；判据取 FETCh:BER?
        # 的 Ber 字段、门限 0.1%，结果 0.0943%/0.0123% 判 PASS）。上一版按
        # TS 34.121-1 附录 F（345 错误事件 ≈ 1150 块 / 22.9s）改成 1150，
        # 单点慢 10 倍、整轮灵敏度扫描被拖垮，回退到参考工具口径。
        # 需要严格按协议统计时把 wcdma_ber_tblocks 改回 1150 即可（无需改代码）。
        try:
            blocks = int(float(cfg.get("wcdma_ber_tblocks", 100) or 100))
        except (TypeError, ValueError):
            blocks = 100
        blocks = max(1, min(50000, blocks))
        try:
            tmo = float(cfg.get("wcdma_ber_timeout", 10) or 10)
        except (TypeError, ValueError):
            tmo = 10.0
        return {
            # 设下行电平：参考 L370 CONF:WCDM:SIGN:RFSettings:CARRier1:COPower -103.0
            "set_level": "CONF:%s:RFSettings:CARRier1:COPower %.1f" % (p, level),
            # WCDMA 无 subframes 概念，统计深度由 TBLocks 决定（走 scope 键下发）
            "scope": "CONF:%s:BER:TBLocks %d" % (p, blocks),
            "subframes": "",
            "timeout": "CONF:%s:BER:TOUT %.1f" % (p, tmo),
            "init": "INIT:%s:BER" % p,
            "state_q": "FETC:%s:BER:STAT:ALL?" % p,
            "fetch": "FETCh:WCDMa:SIGN:BER?",
        }

    def ber_config_commands(self, cfg):
        """灵敏度测试前的 BER 配置（参考 ASRrun L355-356）。

        CONF:WCDM:SIGN:BER:PNR ON; SCON NONE   ← PN 开关 + 干扰关闭
        TBLocks 由 bler_commands() 的 scope 键按 wcdma_ber_tblocks 下发
        （默认 100 ≈ 2s/点，对齐参考工具；要严格按协议附录 F 的
        345 错误事件则设 1150 块 / 22.9s）。
        """
        p = self.sig_root
        return [
            "CONF:%s:BER:PNR ON; SCON NONE" % p,
        ]

    def parse_bler(self, resp):
        """解析 FETC:WCDMa:SIGN:BER? 的返回。

        CMW500 手册 27.6.11 字段顺序：
          Reliability, Ber, Bler, Dbler, LostTransBlocks,
          Ult_Fci_Faults, Fdr, Pn_Discontinuity
        TS 34.121-1 §6.2.5 参考灵敏度判据是 **Ber ≤ 0.001（0.1%）**，
        所以判据量取 vals[0]（Ber），不是 Bler/Dbler。
        真机实证：弱信号 `7,2.87E-2,1.0,1.0,...` Ber=2.87% 而 Bler=100%；
        旧实现取 vals[1:3]=Bler，把 BER 判据换成了一个完全不同的量。

        bler/ber_pct 两个键保留兼容（导出/自检按 profile 取 ber）。
        """
        parts = [x.strip() for x in str(resp or "").split(",")]
        if not parts:
            return None
        rel = parts[0].upper()
        if rel in ("NAV", "INV", "OFF"):
            return None

        def num(s):
            s = s.upper()
            if s in ("NAV", "INV"):
                return None
            try:
                return float(s)
            except ValueError:
                return None

        vals = [num(x) for x in parts[1:]]
        ber = vals[0] if vals else None          # Ber（协议判据量，0~100%）
        bler = vals[1] if len(vals) > 1 else None  # 真实 Bler（仅诊断，不参与判定）
        dbler = vals[2] if len(vals) > 2 else None
        # 无 Ber（如响应只有可靠性+INV）时退回 Bler，避免空判据
        metric = ber if ber is not None else bler
        return {"ber": metric, "bler": bler, "ber_pct": metric,
                "dbler": dbler, "reliability": rel, "raw": str(resp or "")}

    def sens_lower_better(self):
        """WCDMA 判据方向：BER 越小越好。"""
        return True

    def sens_ber_limit(self):
        """WCDMA 参考灵敏度判据：BER ≤ 0.1%（TS 34.121-1 §6.2.5 / §6.2.2）。

        附录 F 表 F.6.1.8 给出 TL=1.234 的测试容差，那是仪表判 PASS/FAIL
        用的 test limit（0.1234%）；本工具按规范正文 minimum requirement
        0.001 出报告；统计深度默认 100 块（≈2s/点，参考工具口径），
        要严格按附录 F（345 错误事件）可把 wcdma_ber_tblocks 设为 1150。
        """
        return 0.1

    def conn_action_cmd(self):
        """WCDMA 建立连接：CSW 不是 PSW（参考工具实测用 CSW）。"""
        return "CALL:%s:CSW:ACT CONN" % self.sig_root

    def conn_state_query(self):
        """WCDMA 连接态查询：CSW = Connection Setup State。"""
        return "FETC:%s:CSW:STAT?" % self.sig_root

    def state_connected(self, text):
        """CSW 注册/连接态判定（参考工具 ASRrun V2.0.8 WCDMA log 实证）。

        CSW 状态机：ON → REG（扫网注册）→ PAG（寻呼）→ CONN（连接中）
        → CEST（连接已建立）。其中 REG 是 ACT CONN 前的前置状态——
        UE 扫到小区注册后 CSW 立即返回 REG，此时仪表可以发 CALL:CSW:ACT CONN
        升级到连接态。旧代码只认 CEST/CONN，不认 REG，导致 UE 明明注册了
        但 wait_for(conn_ready) 永远等不到，25s 超时后才继续——此时再发
        ACT CONN 可能已经错过了注册窗口。
        """
        t = str(text or "").upper()
        return any(k in t for k in ("REG", "CEST", "CONN", "PAG"))

    def state_cest(self, text):
        """TX/BER 开测判据：只认 CEST，REG/PAG/CONN 都只是过渡态。

        2026-12-08 142459.log 组合 4 切 B1→B8 后 CSW=PAG 就放行测量，
        上行三次全 Reliability=4。conn_ready() 为「等待注册」放宽到接受
        REG/PAG（ACT CONN 前置窗口），但测量前必须用本函数收紧到 CEST。
        """
        return "CEST" in str(text or "").upper()

    def state_ready(self, text):
        t = str(text or "").upper()
        return "RDY" in t

    def tx_result_parser(self):
        """返回把 FETCh 原始串解析成 {metric: value} 的函数名标识。

        主工具用通用 parse_values + 索引映射；WCDMA 索引在 process_tx 中按
        profile.tx_index 取，便于实测后只改这里。
        """
        return "wcdma_mev"


# ---------------------------------------------------------------------------
# GSM profile（骨架：命令树已确认，指标口径待实机调通）
# ---------------------------------------------------------------------------

class GsmProfile(object):
    """GSM 口径（TS 45.005）。TX 指标：功率/频差/相差/开关谱/调制谱；RX：BER。"""

    key = RAT_GSM
    label = "GSM"
    sig_root = "GSM:SIGN"
    meas_root = "GSM:MEAS"
    master = "GSM Sig1"
    at_lock_cmd = RAT_AT_LOCK[RAT_GSM]

    # TX 指标口径（用户指定）：功率、频差、相差、开关谱（ORFSw）、调制谱（ORFSm）
    metric_keys = ("power", "freq", "phase", "orfs_sw", "orfs_mod", "sensitivity")
    metric_labels = {
        "power": "功率",
        "freq": "频差",
        "phase": "相差",
        "orfs_sw": "开关谱",
        "orfs_mod": "调制谱",
        "sensitivity": "灵敏度(BER)",
    }
    # 灵敏度判据量名：GSM 看的是 BER（TS 51.010 语音 RBER ≤ 2.439%），
    # 报告里不能沿用 LTE 的 Throughput(%) 口径。
    sens_metric_label = "BER"
    # 下行电平列名：GSM 扫的是小区/业务信道电平（RFS:LEV），不是 RS EPRE
    sens_level_label = "Cell Power(dBm)"
    # 开关谱/调制谱不再是独立 SPEC 测量：参考工具实测两者都在同一轮
    # MEValuation 里（SMODulation/SSWitching 结果树），置空即不再单独 INIT。
    tx_spec_keys = ()

    def channel_cmd(self, channel, band="", bw=""):
        """切业务信道：只改 TCH（参考工具实测口径）。

        参考工具日志（2026-12-01 16:07:45）每换一个信道只发
        `CONF:GSM:SIGN:RFS:CHAN:TCH 37` + `CONF:GSM:SIGN:RFS:PCL:TCH:CSW 5`，
        **从不重发 BCCH**——BCCH 在建小区时定一次，之后由仪表保持（同一小区
        的广播信道不随业务信道变），UE 依然能进 CEST（实测 3s 内）。

        旧实现每次带 `;:CONF:...:CHAN:BCCH <TCH+24>`：E-GSM900 高信道
        TCH=1023 时算出 1047 越界，仪表回
        `-222,"Data out of range;CONF:GSM:SIGN:RFS:CHAN:BCCH 1047"`，
        复合命令后半段失败（2026-12-01 17:07 log 组合 3 实录）。
        """
        try:
            tch = int(channel)
        except (TypeError, ValueError):
            tch = 0
        return "CONF:%s:RFS:CHAN:TCH %d" % (self.sig_root, tch)

    def load_bands(self):
        return load_band_data(RAT_GSM)

    def channels_for(self, band_rec, want=3):
        return gsm_channel_positions(band_rec, want)

    def all_channels(self, band_rec):
        """全信道枚举：该频段全部 ARFCN（升序）。"""
        return gsm_all_channels(band_rec)

    def pcl_command(self, band, pcl):
        """下发 UE 上行功率控制等级（TS 45.005 PCL，整数）。

        参考工具实测命令是 `CONF:GSM:SIGN:RFS:PCL:TCH:CSW <n>`；旧代码用的
        `CONF:GSM:SIGN:UL:PC:SET` 在 GSM 信令树里不存在（GPRS 才用 UL:PC）。
        下发后回读 `CONF:GSM:SIGN:RFS:PCL:TCH:CSW?` 可确认是否生效。
        """
        try:
            pcl_i = int(pcl)
        except (TypeError, ValueError):
            pcl_i = self.maxpower_pcl(band)
        dbm = gsm_pcl_dbm(band, pcl_i)
        desc = "PCL%d（标称 %g dBm）" % (pcl_i, dbm) if dbm is not None \
            else "PCL%d" % pcl_i
        return ("CONF:%s:RFS:PCL:TCH:CSW %d" % (self.sig_root, pcl_i), desc)

    def maxpower_pcl(self, band):
        """「最大 PCL」：MS 最大发射功率对应的 PCL（900 族=5，DCS/PCS=0）。"""
        return gsm_maxpower_pcl(band)

    def minpower_pcl(self, band):
        """「最小 PCL」：MS 最小发射功率对应的 PCL（900 族=19，DCS/PCS=15）。"""
        return gsm_minpower_pcl(band)

    def parse_pcl_list(self, band, raw):
        return gsm_parse_pcl_list(band, raw)

    def band_label(self, key, rec):
        return str(rec.get("name") or key)

    def refsens_for(self, band, refsens):
        for k in (str(band), str(band).replace("_", "-")):
            if k in refsens:
                v = refsens[k]
                if isinstance(v, dict):
                    v = v.get("refsens") or v.get("value") or v.get("level")
                try:
                    return float(v)
                except (TypeError, ValueError):
                    pass
        # bands.json 没有 refsens 字段时回退标准值：TS 51.010 语音参考灵敏度
        # 对 900/850/DCS/PCS 各族均为 -102 dBm（GSM480 为 -101，差 1dB 内不影响
        # 二分窗口）。没有这个回退值时灵敏度只能从 -85 起全窗扫，白扫 4 个
        # 强信号点（2026-12-01 17:07 log 组合 1 实录）。
        return GSM_REFSENS_DBM

    def cell_init_commands(self, cfg, band="", bw=""):
        """GSM 建小区（序列取自 2026-12-01 厂商参考工具实测日志）。

        缺任何一条 UE 都注册不上（实测：小区 ON,ADJ 但 +CREG:0、CESQ 无服务）：
          ① 频段必须是代号 G09/G18（旧代码下 "DCS 1800" 不生效）；
          ② 信令 RF 连接点 ROUT:GSM:SIGN:SCEN:SCELl（旧代码完全没下发）；
          ③ BCCH/TCH 信道号（CONF:GSM:SIGN:RFS:CHAN:BCCH|TCH）；
          ④ 业务信道电平 RFS:LEV:TCH:CSW（不是 CELL:POW）；
          ⑤ CELL:PSD OFF。
        """
        p = self.sig_root
        m = self.meas_root
        code = gsm_cmw_band(band) if band else ""
        # 复位由主流程 _init_worker 连接后统一做（build_reset_commands），此处不重复
        c = ["SOUR:%s:CELL:STAT OFF" % p]
        # 清残留呼叫（参考工具每轮建小区前都发一次 ACTion DISCONNECT）：
        # 上一轮的 CS 连接若还挂在那里，新小区起来后 UE 会卡在旧状态机里，
        # 表现为 CS 一直 ON 或 CONN 后回落 ON。失败只记日志，不阻断建小区。
        c.append("CALL:%s:CSWitched:ACTion DISCONNECT" % p)
        c.append("ROUT:%s:SCEN:CSPath '%s'" % (m, self.master))
        # 信令场景 RF 连接点：GSM 收发同口（参考日志 RF1C,RX1,RF1C,TX1）
        c.append("ROUT:%s:SCEN:SCELl %s"
                 % (p, str(cfg.get("gsm_rf_conn") or "RF1C,RX1,RF1C,TX1")))
        if code:
            c.append("CONF:%s:BAND %s" % (p, code))
            # BINDicator 只在 DCS1800 / PCS1900 下发：G09 会被仪表判
            # -141 Invalid character data（2026-12-01 17:39 log 实录），
            # 参考工具日志里 BAND G09 时也从不发 BINDicator，只有 G18 才发。
            if code in GSM_BAND_INDICATOR_OK:
                c.append("CONF:%s:CELL:BINDicator %s" % (p, code))
            # 参考工具在建小区前就把 TCH/BCCH/PCL 定好（G18: TCH711 / BCCH735）。
            # 不预设的话首个组合会沿用仪表上一次残留的信道，UE 可能驻留在
            # 别的频点上，白等一轮注册。cfg 可用 gsm_tch / gsm_pcl 覆盖。
            rec = load_band_data(RAT_GSM)[0].get(str(band)) or {}
            tch = None
            _t = cfg.get("gsm_tch")
            if _t not in (None, ""):
                try:
                    tch = int(_t)
                except (TypeError, ValueError):
                    tch = None
            if tch is None:
                try:
                    tch = int(gsm_channel_positions(rec, 3)[1][1])
                except (IndexError, TypeError, ValueError):
                    tch = None
            if tch is not None:
                bcch = gsm_bcch_for(band, tch)
                c.append("CONF:%s:RFS:CHAN:TCH %d" % (p, tch))
                c.append("CONF:%s:RFS:CHAN:BCCH %d" % (p, bcch))
            # 注：PCL 不在这里设——参考工具是切信道/开测时才下发
            # RFS:PCL:TCH:CSW（建小区阶段保持仪表原值）。
        try:
            level = float(cfg.get("gsm_level", -80) or -80)
        except (TypeError, ValueError):
            level = -80.0
        c.append("CONF:%s:RFS:LEV:TCH:CSW %.1f" % (p, level))
        # BER 统计块数（参考工具 500）：太小则灵敏度判据抖动，
        # 太大会拖慢每个电平点；config 可用 gsm_ber_scope 覆盖。
        try:
            scope = int(cfg.get("gsm_ber_scope", 500) or 500)
        except (TypeError, ValueError):
            scope = 500
        c.append("CONF:%s:BER:CSW:SCO %d" % (p, max(100, min(scope, 5000))))
        c.append("CONF:%s:CELL:PSD OFF" % p)
        meta = {
            "p": p, "m": m, "band_code": code,
            "cell_on": "SOUR:%s:CELL:STAT ON" % p,
            "cell_state_q": "SOUR:%s:CELL:STAT:ALL?" % p,
            # GSM 语音走 CS 域（CSWitched）；旧代码用的 PSW 是 GPRS/PS 域，
            # 状态永远读不到 CEST，导致"注册不上"的误判。
            "conn_cmd": "CALL:%s:CSWitched:ACTion CONNECT" % p,
            "conn_state_q": "FETCh:%s:CSWitched:STATe?" % p,
        }
        return c, meta

    def tx_queries(self, cfg):
        """GSM TX：一轮 MEV 同时带功率/相差/频差/调制谱/开关谱。

        参考工具实测：CONF:GSM:MEAS:MEV:RES:PVT ON; MSC ON; PERR ON; SMFR ON;
        SSFR ON 之后，一次 INIT:GSM:MEAS:MEValuation 即可取全部结果：
          · FETC:GSM:MEAS:MEV:MOD:AVER?        → 功率/EVM/相差/频差/定时
          · FETC:GSM:MEAS:MEV:PVT?             → 功率-时间模板
          · FETCh:...:SMODulation:FREQuency?   → 调制谱
          · FETCh:...:SSWitching:FREQuency?    → 开关谱
        旧代码的 INIT/FETC:GSM:MEAS:SPEC:... 这套树不存在（指标必然无效）。
        power/phase/freq 三个键指向同一条 MOD:AVER?，由 parse_tx 按不同下标取值。
        """
        m = self.meas_root
        mod = "FETC:%s:MEV:MOD:AVER?" % m
        return {
            "init": "INIT:%s:MEValuation" % m,
            "state": "FETCh:%s:MEValuation:STATe:ALL?" % m,
            "power": mod,
            "phase": mod,
            "freq": mod,
            "timing": mod,
            "pvt": "FETC:%s:MEV:PVT?" % m,
            "orfs_mod": "FETCh:%s:MEValuation:SMODulation:FREQuency?" % m,
            "orfs_sw": "FETCh:%s:MEValuation:SSWitching:FREQuency?" % m,
            # 频偏表回读：结果数组的 41 个槽靠它才能映射到真实频偏（顺序 = 由
            # 内向外），仪表被手工改过表也能对上，不依赖本模块常量。
            "orfs_mod_ofr": "CONF:%s:MEV:SMOD:OFR?" % m,
            "orfs_sw_ofr": "CONF:%s:MEV:SSW:OFR?" % m,
            # 开关谱概要：`可靠,超限百分比,载波功率(dBm)`，第 3 个字段就是 dBc
            # 换算的参考功率，比拿数组中心点更稳（中心可能是 NCAP）。
            "orfs_sw_sum": "FETC:%s:MEV:SSW?" % m,
            "abort": "ABORt:%s:MEValuation" % m,
        }

    # MOD:AVER? 各字段下标（按参考工具实测值反推，2026-12-01）：
    #   0 可靠性 / 2 EVM RMS / 3 EVM Peak / 6 相差RMS / 7 相差Peak /
    #   10 频差(Hz) / 11 定时误差(bit) / 12 功率(dBm)
    MOD_IDX = {"evm": 2, "phase": 6, "phase_peak": 7, "freq": 10,
               "timing": 11, "power": 12}

    def parse_tx(self, raw_map):
        """解析 GSM TX：MOD:AVER? 按下标取标量，调制谱/开关谱按仪表 Table View 拆点。

        返回统一结构 {power, phase, phase_peak, freq, timing, orfs_mod, orfs_sw,
        orfs_sw_dbm, orfs_sw_ref_dbm, orfs_mod_rows, orfs_sw_rows, reliability,
        valid}。可靠性看 MOD 首字段（0=OK）。

        orfs_mod 单位 dB（相对载波），orfs_sw 单位 dBc（已减去突发功率），
        *_offset_mhz 是最差点的频偏，*_rows 是逐点表（频偏 | Negative | Positive）。
        """
        out = {"reliability": "", "valid": False}
        mod = str((raw_map or {}).get("power") or "")
        parts = [x.strip() for x in mod.split(",")] if mod else []
        if parts:
            out["reliability"] = parts[0].upper()
            for key, idx in self.MOD_IDX.items():
                if len(parts) > idx:
                    try:
                        out[key] = float(parts[idx])
                    except (TypeError, ValueError):
                        pass
        # 调制谱/开关谱：仪表返回一串 dBc 值（含 NCAP 空位），**必须先去掉
        # 中心载波点**再取最大（最差点）。
        # 2026-12-01 17:07 log 实测 40 点数组的两端位置：
        #   · 调制谱中心点 = 0.000000E+000（相对载波 0 dBc）
        #   · 开关谱中心点 = 3.196128E+001（给的是**绝对功率 dBm**，不是 dBc）
        # 旧实现直接 max() 会把这两点当成"最差"，于是 ORFSm 记成 0.00 dB、
        # ORFSw 记成 31.96 dB —— 与参考工具的报告口径（按 3GPP 模板逐点判，
        # 中心点不参与）完全不符，判定自然全错。
        # 调制谱/开关谱：41 个值槽 = 20 负 + 载波 + 20 正，两侧由内向外依次对应
        # 频偏表（见模块头 GSM_MOD_OFFSETS_HZ 注释）。频偏表优先用仪表回读值，
        # 读不到才用本模块的 3GPP 全表——避免"看上去只有 ±0.4MHz"那种错位。
        # 2026-12-01 实机截图确认两种单位**不一样**：
        #   · 调制谱 SMODulation：dB（30kHz 带宽相对载波），±0.1MHz 约 -8.2dB；
        #   · 开关谱 SSWitching：**dBm**（绝对功率），中心点即实测突发功率。
        # 所以开关谱要先减去突发功率换成 dBc，才能和 -60dBc 掩模比。
        _mod_ofr = (gsm_offset_list((raw_map or {}).get("orfs_mod_ofr"))
                    or list(GSM_MOD_OFFSETS_HZ))
        _sw_ofr = (gsm_offset_list((raw_map or {}).get("orfs_sw_ofr"))
                   or list(GSM_SW_OFFSETS_HZ))
        _mod_pts = gsm_spectrum_points((raw_map or {}).get("orfs_mod"), _mod_ofr)
        _sw_pts = gsm_spectrum_points((raw_map or {}).get("orfs_sw"), _sw_ofr)
        out["orfs_mod_points"] = len(_mod_ofr)
        out["orfs_sw_points"] = len(_sw_ofr)
        out["orfs_mod_rows"] = gsm_spectrum_pairs(_mod_pts)
        out["orfs_sw_rows"] = gsm_spectrum_pairs(_sw_pts)
        _mc = [(o, v) for o, v in _mod_pts if v is not None and abs(o) > 1e-9]
        if _mc:
            _o, _v = max(_mc, key=lambda c: c[1])
            out["orfs_mod"] = _v
            out["orfs_mod_offset_mhz"] = _o
        # 开关谱参考功率：`FETC:...:MEV:SSW?` 第 3 字段（仪表算好的载波功率）
        # 优先；取不到再退回数组中心点，最后退回 MOD:AVER? 的功率。
        _ref = None
        _sum = [x.strip() for x in
                str((raw_map or {}).get("orfs_sw_sum") or "").split(",")]
        if len(_sum) >= 3:
            try:
                _ref = float(_sum[2])
            except (TypeError, ValueError):
                _ref = None
        if _ref is None:
            for o, v in _sw_pts:
                if abs(o) < 1e-9 and v is not None:
                    _ref = v
        if _ref is None:
            try:
                _ref = float(out.get("power"))
            except (TypeError, ValueError):
                _ref = None
        out["orfs_sw_ref_dbm"] = _ref
        _sc = [(o, v) for o, v in _sw_pts if v is not None and abs(o) > 1e-9]
        if _sc and _ref is not None:
            _o, _v = max(_sc, key=lambda c: c[1])
            out["orfs_sw"] = _v - _ref          # dBc（最差点相对突发功率）
            out["orfs_sw_dbm"] = _v             # 同一点的绝对电平
            out["orfs_sw_offset_mhz"] = _o
        out["valid"] = ("power" in out) and str(out.get("reliability")) in ("0", "")
        return out

    def meas_config_commands(self, cfg, band=""):
        """GSM MEV 结果项开关 + 频偏表（缺项则该指标取不到 / 点数不全）。"""
        metrics = cfg.get("metrics") or {}
        on = lambda k: "ON" if metrics.get(k, True) else "OFF"
        return ["CONF:%s:MEV:RES:PVT %s; MSC %s; PERR %s; SMFR %s; SSFR %s"
                % (self.meas_root, on("power"), on("orfs_mod"),
                   on("phase"), on("orfs_sw"), on("orfs_sw")),
                # 频偏表显式下发（TS 51.010 输出射频谱掩模）：
                # 调制谱 = §4.2.1.3 全表 11 点（每点都有限值）；
                # 开关谱 = §4.2-4a 仅 400/600/1200/1800 四点——800/1000/1400k
                # 规范无限值，不测也不出报告行（2026-12-07 按用户要求去掉）。
                # 必须恰好 20 个位置参数，多余槽位用 OFF 占位，见
                # gsm_spec_offset_payload 的语法实测记录。
                "CONF:%s:MEV:SMOD:OFR %s"
                % (self.meas_root, gsm_spec_offset_payload(GSM_MOD_OFFSETS_HZ)),
                "CONF:%s:MEV:SSW:OFR %s"
                % (self.meas_root, gsm_spec_offset_payload(GSM_SW_OFFSETS_HZ)),
                # 多时隙/多帧拼起来的 MEV 必须锁到小区帧触发，否则 INIT 后的
                # 第一个突发可能落在测量窗之外（读到 NCAP）。参考工具每轮 TX
                # 前都发这条；[VERIFY] `GSM Sig1` 是 *RST 后信令小区的默认名。
                "TRIG:%s:MEV:SOUR 'GSM Sig1: FrameTrigger'" % self.meas_root]

    def maxpower_command(self, cfg):
        try:
            settle = max(0.0, float(cfg.get("tpc_settle", 2.5) or 2.5))
        except (TypeError, ValueError):
            settle = 2.5
        band = str(cfg.get("_band") or "")
        cmd, _desc = self.pcl_command(band, self.maxpower_pcl(band))
        return {"set_max": cmd, "settle": settle}

    def sens_power_commands(self, cfg, mode, power_min, band=""):
        """灵敏度用的 UE 上行功率档 → PCL 命令（GSM 没有 CLOop 概念）。

        high = Pmax 档（900 族 PCL5/33dBm，DCS·PCS PCL0/30dBm）；
        low  = Pmin 档（900 族 PCL19/5dBm，DCS·PCS PCL15/0dBm）。
        灵敏度扫的是下行电平，上行 PCL 只决定 UE 发多大（BER 由下行解调
        决定），固定到档位边界即可，不再下发 GSM 树里不存在的 UL:PC:SET。
        """
        key = band or str(cfg.get("_band") or "")
        pcl = self.minpower_pcl(key) if mode == "low" else self.maxpower_pcl(key)
        cmd, desc = self.pcl_command(key, pcl)
        return ([cmd], desc)

    def bler_commands(self, cfg, level):
        """GSM 灵敏度：BER（CS 域）测量，参考工具实测口径。

        电平用业务信道电平 `RFS:LEV:TCH:CSW`（不是 CELL:POW，后者是 BCCH
        参考电平）；结果取 `FETC:GSM:SIGN:BER:CSWitched?` 的
        `<可靠性>,<已测帧数>,<BER%>,...`。判据 BER ≤ 2.4%（TS 51.010）。
        """
        p = self.sig_root
        try:
            scope = int((cfg or {}).get("gsm_ber_scope", 500) or 500)
        except (TypeError, ValueError):
            scope = 500
        scope = max(100, min(scope, 5000))
        return {
            "set_level": "CONF:%s:RFS:LEV:TCH:CSW %.1f" % (p, level),
            # 参考工具在建小区后和每轮 BER 前都发 SCOunt 500（统计块数＝时长）；
            # 不下发时会沿用仪表上次残留值，灵敏度判据的抖动会跟着变。
            "scope": "CONFigure:%s:BLER:SCOunt %d" % (p, scope),
            "subframes": "",
            "timeout": "",
            "init": "INIT:%s:BER:CSW" % p,
            "state_q": "FETC:%s:BER:CSW:STAT:ALL?" % p,
            "fetch": "FETC:%s:BER:CSWitched?" % p,
        }

    def parse_bler(self, resp):
        """解析 GSM BER 返回：`可靠,帧数,BER%,NCAP...`。

        第一个字段是可靠性（0=OK），第二个是已统计帧数，第三个才是 BER(%)。
        返回键名沿用主流程的 bler 字段，另给 ber_pct 明确语义。
        """
        parts = [x.strip() for x in str(resp or "").split(",")]
        if len(parts) < 3:
            return None
        if parts[0].upper() in ("NAV", "INV", "OFF"):
            return None
        try:
            ber = float(parts[2])
        except (TypeError, ValueError):
            return None
        return {"bler": ber, "ber_pct": ber, "frames": parts[1],
                "reliability": parts[0].upper(), "raw": str(resp or "")}

    def sens_lower_better(self):
        """GSM 判据方向：BER 越小越好（主流程据此改比较符）。"""
        return True

    def sens_ber_limit(self):
        """GSM 参考灵敏度判据：语音 BER ≤ 2.439%（TS 51.010）。

        参考工具实测结果行（GSM900 / PCL19 / ARFCN124 / -102dBm / BER 2.346%）
        正是压这条线判 PASS，-102 dBm 也与 3GPP 参考灵敏度一致。
        """
        return 2.439

    def conn_action_cmd(self):
        """GSM 建/恢复 CS 连接的动作命令（参考工具实测：CSWitched:ACTion）。"""
        return "CALL:GSM:SIGN:CSWitched:ACTion CONNECT"

    def conn_state_query(self):
        """GSM 的注册/连接态查询：CS 域（参考工具实测）。

        `FETCh:GSM:SIGN:CSWitched:STATe?` → ON/SYNC/LUPD/CEST/REL；
        旧代码的 `FETC:GSM:SIGN:PSW:STAT?` 是 PS(GPRS) 域，测语音时永远是 ON。
        """
        return "FETCh:GSM:SIGN:CSWitched:STATe?"

    def state_connected(self, text):
        """业务信道已建立：**只认 CEST**（参考工具实测的状态词）。

        状态机：ON（小区开、无 UE）→ SYNC（同步中）→ LUPD（位置更新）
        → CEST（CS 连接已建立，可测 TX/灵敏度）→ REL（释放/掉线）。

        注意 CONN 不是 CEST：它是仪表「呼叫建立中」(CONNecting) 的过渡态。
        2026-12-01 16:35 真机实录：仪表侧 MT 呼叫 3s 就返回 CONN，13s 后回落
        ON，全程没进过 CEST。旧判定把 CONN 当已连接，日志写成「UE 已注册」，
        实际连接没建立（TX/BER 必然无效），也看不出"建立一下就掉"。
        """
        t = str(text or "").upper()
        return "CEST" in t

    def state_registered(self, text):
        """已驻留/已注册（含业务信道建立）：CEST/SYNC/LUPD/ATT/CONN。"""
        t = str(text or "").upper()
        return any(x in t for x in ("CEST", "CONN", "SYNC", "LUPD", "ATT"))

    def state_ready(self, text):
        """测量结果就绪：参考工具返回 `RDY,ADJ,INV`。"""
        return "RDY" in str(text or "").upper()

    def tx_result_parser(self):
        return "gsm_mev"


_PROFILES = {
    RAT_WCDMA: WcdmaProfile(),
    RAT_GSM: GsmProfile(),
}


def profile_for(name):
    """按配置里的制式名返回 profile；LTE 返回 None（走原 LTE 路径）。"""
    key = str(name or RAT_LTE).strip().upper()
    if key == RAT_LTE:
        return None
    return _PROFILES.get(key)


def verify_commands(profile):
    """返回该 profile 全部命令（供「命令自检」逐条下发、检查 SYST:ERR?）。"""
    if profile is None:
        return []
    cfg = {"metrics": {"evm": True, "aclr": True}, "enp": -20,
           "umar": 8, "cpich": -10, "wcdma_scode": 0, "gsm_level": -60}
    cmds, meta = profile.cell_init_commands(
        cfg, "1" if profile.key == RAT_WCDMA else "P_GSM_900")
    out = list(cmds)
    out.extend(profile.meas_config_commands(cfg, "1"))
    for k, v in profile.tx_queries(cfg).items():
        if isinstance(v, str):
            out.append(v)
    out.extend(profile.maxpower_command(cfg).get("set_max", ""))
    for mode in ("high", "low"):
        c, _ = profile.sens_power_commands(cfg, mode, None)
        out.extend(c)
    bc = profile.bler_commands(cfg, -100)
    out.extend([bc.get("set_level"), bc.get("init"),
                bc.get("state_q"), bc.get("fetch")])
    out.extend([meta.get("cell_state_q"), meta.get("conn_state_q")])
    return [x for x in out if isinstance(x, str) and x]


if __name__ == "__main__":
    for name in RAT_CHOICES:
        p = profile_for(name)
        print("%-8s -> %s" % (name, "LTE 原路径" if p is None else
                              "%d 条命令, %d 个频段" %
                              (len(verify_commands(p)), len(p.load_bands()[0]))))

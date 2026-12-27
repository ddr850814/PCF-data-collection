"""SKEY interpretation and joint-type inference.

SKEYs (Isogen symbol keys) usually encode the end connection in their final
two characters. Joint inference follows the proven wmdb heuristics:
weld-neck implies butt weld, slip-on implies fillet weld, and a weld record
with no usable SKEY inherits the previous component's SKEY.
"""

from __future__ import annotations

import json
import os
import re
from pathlib import Path

# End-connection suffix -> joint type.
_SUFFIX_JOINTS = {
    "BW": "BW",   # butt weld
    "SW": "SW",   # socket weld
    "SC": "THD",  # screwed / threaded
    "FL": "FLG",  # flanged
    "PL": "PL",   # plain end
    "PF": "PF",   # push fit 推入配合连接（规范 p112-115 端面码），非焊接头
    "CP": "CP",   # compression
    "WN": "BW",   # weld neck flange -> butt weld
    "SO": "FW",   # slip-on flange -> fillet weld
}

WELD_JOINT_TYPES = {"BW", "SW", "FW"}


def joint_from_skey(skey: str | None) -> str | None:
    """Joint type implied by a SKEY's trailing two characters."""
    if not skey or len(skey) < 2:
        return None
    return _SUFFIX_JOINTS.get(skey[-2:].upper())


def connection_from_skey(skey: str | None) -> str | None:
    """End-connection code (BW/SW/SC/FL/PL/CP/PF/WA) implied by a SKEY."""
    if not skey or len(skey) < 2:
        return None
    suffix = skey[-2:].upper()
    if suffix in ("BW", "SW", "SC", "FL", "PL", "CP", "PF", "WA"):
        return suffix
    if suffix == "WN":
        return "BW"
    if suffix == "SO":
        return "FL"
    return None


# -- SKEY -> PCF 类型反查（skeys.json "skey_to_types" 段） -------------------
# 官方映射表：skey（含 ** 通配，** 占两个字符的端接代码）-> PCF 组件类型列表。
# 仅当 COMPONENT-TYPE 分类落到 OTHER 时兜底——出口器把管件写成非标类型但保留
# 标准 SKEY 时（如 TYPE=FITTING + SKEY=RCBW 的同心变径），绘制、尺寸、报表仍按
# 真实类别处理；标准数据零影响。

_SKEY_TYPES_EXACT: dict[str, str] = {}
_SKEY_TYPES_WILD: list[tuple[re.Pattern[str], str]] = []
_SKEY_TYPES_LOADED = False


def _load_skey_types() -> None:
    """Fill the skey->type lookup tables from the first readable skeys.json."""
    global _SKEY_TYPES_LOADED
    dirs = []
    env = os.environ.get("PCF_SYMBOL_DIR")
    if env:
        dirs.append(Path(env))
    dirs.append(Path(__file__).resolve().parent.parent / "symbols")
    for d in dirs:
        path = d / "skeys.json"
        if not path.is_file():
            continue
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        for pattern, types in (data.get("skey_to_types") or {}).items():
            resolved = next((t for t in types if t != "END-PREP"), None)
            if not resolved:
                continue
            if "**" in pattern:
                rx = re.compile("^" + pattern.upper().replace("**", "..") + "$")
                _SKEY_TYPES_WILD.append((rx, resolved))
            else:
                _SKEY_TYPES_EXACT.setdefault(pattern.upper(), resolved)
        _SKEY_TYPES_LOADED = True
        return
    # 没找到可用的 skeys.json（缺失/损坏）：同样置位缓存空表。否则
    # type_from_skey 每次调用都重扫磁盘——它被建图循环反复调，二次方 IO。
    _SKEY_TYPES_LOADED = True


def type_from_skey(skey: str | None) -> str | None:
    """SKEY -> PCF 组件类型（先精确后 ** 通配，如 RCBW -> REDUCER-CONCENTRIC）。"""
    if not skey:
        return None
    if not _SKEY_TYPES_LOADED:
        _load_skey_types()
    s = skey.upper()
    resolved = _SKEY_TYPES_EXACT.get(s)
    if resolved:
        return resolved
    for rx, t in _SKEY_TYPES_WILD:
        if rx.match(s):
            return t
    return None


# -- SKEY -> mirror 属性（skeys.json "symbols" 段） ---------------------------
# 官方符号属性表（SystemMaterialData.xml）：0=none 不翻转；1=flow dependent
# 按 FLOW 流向镜像（CK**/VTM/NV**/FI** 等 40 个）；2=reducing 按两端管径
# 定向（RE**/CP**/RC** 等 15 个变径）；3=flanged end 折返（RA** 双三角、
# FLWN 等法兰 92 个）。库无此符号返回 None，调用方退回几何/类型启发式。

_SKEY_MIRROR_EXACT: dict[str, int] = {}
_SKEY_MIRROR_WILD: list[tuple[re.Pattern[str], int]] = []
_SKEY_MIRROR_LOADED = False


def _load_skey_mirror() -> None:
    """Fill the skey->mirror lookup tables from the first readable skeys.json."""
    global _SKEY_MIRROR_LOADED
    dirs = []
    env = os.environ.get("PCF_SYMBOL_DIR")
    if env:
        dirs.append(Path(env))
    dirs.append(Path(__file__).resolve().parent.parent / "symbols")
    for d in dirs:
        path = d / "skeys.json"
        if not path.is_file():
            continue
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        for pattern, info in (data.get("symbols") or {}).items():
            if not isinstance(info, dict) or "mirror" not in info:
                continue
            m = int(info["mirror"])
            if "**" in pattern:
                rx = re.compile("^" + pattern.upper().replace("**", "..") + "$")
                _SKEY_MIRROR_WILD.append((rx, m))
            else:
                _SKEY_MIRROR_EXACT.setdefault(pattern.upper(), m)
        break
    _SKEY_MIRROR_LOADED = True


def mirror_from_skey(skey: str | None) -> int | None:
    """SKEY -> mirror 属性（0/1/2/3，先精确后 ** 通配）；库无此符号为 None。"""
    if not skey:
        return None
    if not _SKEY_MIRROR_LOADED:
        _load_skey_mirror()
    s = skey.upper()
    resolved = _SKEY_MIRROR_EXACT.get(s)
    if resolved is not None:
        return resolved
    for rx, m in _SKEY_MIRROR_WILD:
        if rx.match(s):
            return m
    return None


def reducer_is_eccentric(component_type: str, skey: str | None = None) -> bool:
    """偏心变径判定：类型串明示优先，类型不明时按 SKEY 反查的类型判断。"""
    t = component_type.upper().replace("_", "-")
    if "ECCENTRIC" in t:
        return True
    if "CONCENTRIC" in t:
        return False
    resolved = type_from_skey(skey) if skey else None
    return bool(resolved and "ECCENTRIC" in resolved.upper())


# Component type -> short display class used by the renderer and reports.
def _classify_type(component_type: str) -> str:
    t = component_type.upper().replace("_", "-")
    if t.startswith("PIPE") or t == "NIPPLE":
        return "PIPE"
    if t.startswith("ELBOW") or t.startswith("BEND"):
        return "ELBOW"
    if t.startswith(("TEE-SET-ON", "TEE-STUB", "OLET", "ELBOLET", "CROSS-SET-ON", "CROSS-STUB")):
        return "OLET"
    # Branch bosses come out of real exporters under trade names (WELDOLET,
    # SOCKOLET, THREDOLET, NIPOLET, LATROLET) that don't *start* with "OLET" and
    # fell through to OTHER (bare line); stripping hyphens/underscores catches
    # THREAD-O-LET too.
    if "OLET" in t.replace("-", ""):
        return "OLET"
    if t.startswith("TEE") or t.startswith("CROSS") or t.startswith("Y-PIECE"):
        return "TEE"
    if t.startswith("VALVE"):
        return "VALVE"
    # SP3D 标准为 FLANGE-BLIND，部分导出也写成 BLIND-FLANGE。
    if (t.startswith("FLANGE") or t.startswith("BLIND-FLANGE")
            or t.startswith("LAPJOINT") or t.startswith("LAP-JOINT")):
        return "FLANGE"
    if t.startswith("REDUCER"):
        return "REDUCER"
    if t in ("GASKET", "SAFETY-DISC") or t.startswith("MISC-HYGIENIC"):
        return "GASKET"
    if t == "WELD":
        return "WELD"
    if t in ("BOLT", "NUT"):
        return "BOLT"
    if t in ("SUPPORT", "REINFORCEMENT-PAD", "PENETRATION-PLATE"):
        return "SUPPORT"
    if t.startswith("INSTRUMENT"):
        return "INSTRUMENT"
    # MISC-COMPONENT 与 INSTRUMENT 是平行的 PCF 记录类型，独立成类；
    # 符号绘制/尺寸挂载按几何走同一分支，仅仪表位号圈不再标到散件上。
    if t.startswith("MISC-COMPONENT"):
        return "MISC"
    if t.startswith("FILTER") or t.startswith("TRAP"):
        return "FILTER"
    if t == "CAP":
        return "CAP"
    if t in ("COUPLING", "UNION", "CONNECTOR", "CLAMP"):
        return "COUPLING"
    if t == "GAP":
        return "GAP"
    if t == "MULTI-PORT-COMPONENT":
        return "MULTIPORT"
    if t.startswith(("END-CONNECTION", "END-POSITION", "TAP-CONNECTION")):
        return "CONNECTION"
    if t.startswith("MESSAGE"):
        return "MESSAGE"
    return "OTHER"


_CLASSIFY_MEMO: dict[tuple[str, str | None], str] = {}


def classify(component_type: str, skey: str | None = None) -> str:
    """按 COMPONENT-TYPE 分类；类型不认识（OTHER）时用 SKEY 反查兜底。

    结果按 (归一化类型, SKEY) 记忆化——建图/焊接/下料/渲染循环里同一
    组件要问多遍，重复的归一化+startswith 链是纯浪费。skeys.json 惰
    性加载后映射恒定，缓存不会过期。
    """
    key = (component_type.upper(), skey.upper() if skey else None)
    cls = _CLASSIFY_MEMO.get(key)
    if cls is None:
        cls = _classify_type(component_type)
        if cls == "OTHER" and skey:
            resolved = type_from_skey(skey)
            if resolved:
                cls = _classify_type(resolved)
        _CLASSIFY_MEMO[key] = cls
    return cls


_VALVE_SUBTYPE_KEYWORDS = (
    ("ball", "BALL"),
    ("butterfly", "BUTTERFLY"),
    ("bfly", "BUTTERFLY"),
    ("check", "CHECK"),
    ("globe", "GLOBE"),
    ("needle", "NEEDLE"),
    ("plug", "PLUG"),
    ("pinch", "PINCH"),
    ("diaphragm", "DIAPHRAGM"),
    ("relief", "RELIEF"),
    ("safety", "RELIEF"),
    ("gate", "GATE"),
)


def valve_subtype(description: str | None, skey: str | None) -> str:
    """Classify a valve for symbol decoration from description + SKEY."""
    haystack = f"{description or ''} {skey or ''}".lower()
    for needle, subtype in _VALVE_SUBTYPE_KEYWORDS:
        if needle in haystack:
            return subtype
    if skey:
        prefix = skey[:2].upper()
        mapping = {"VB": "BALL", "VC": "CHECK", "VG": "GATE", "VT": "BUTTERFLY",
                   "VP": "PLUG", "VN": "NEEDLE", "VY": "RELIEF"}
        if prefix in mapping:
            return mapping[prefix]
    return "GATE"


def is_slip_on_flange(description: str | None) -> bool:
    """Whether a description names a slip-on flange (incl. a bare SO word)."""
    if not description:
        return False
    hay = description.lower()
    return "slip-on" in hay or "slip on" in hay or "(slip-on)" in hay or " so " in f" {hay} "


# Real exports are inconsistent about flanges: plenty arrive as COUPLING/OTHER
# records whose only evidence is the description ("Sch.80 Weld Neck Flange RF
# #300") or a FL- SKEY. Symbol dispatch and dimension landmarks use this to see
# them as flanges; the BOM/cut list/weld derivation keep classify() unchanged --
# material accounting is never altered by a display heuristic.
_FLANGE_WORDS = ("flange", "flg", "blind")


def looks_like_flange(component_type: str, description: str | None = None,
                      skey: str | None = None) -> bool:
    """Display-level flange test: the class, the SKEY, or the description."""
    if classify(component_type) == "FLANGE":
        return True
    if classify(component_type) not in ("COUPLING", "OTHER"):
        return False
    if skey and skey.upper().startswith("FL"):
        return True
    hay = (description or "").lower()
    return any(word in hay for word in _FLANGE_WORDS)


def is_weld_coupling(component_type: str, description: str | None = None,
                     skey: str | None = None) -> bool:
    """A COUPLING record that is really a weld, not a piece of material.

    The tell is "weld" in the description ("Shop Weld - .0625"), but that
    word also opens "Weld Neck Flange RF STD #150" -- and the dominant
    exporter dialect ships weld-neck flanges as COUPLING records. Matching
    on the word alone dropped those flanges off the BOM and off the sheet's
    callouts while they were still drawn, so a flange test comes first: a
    flange is material and is always accounted for.
    """
    if classify(component_type) != "COUPLING":
        return False
    if looks_like_flange(component_type, description, skey):
        return False
    return "weld" in (description or "").lower()


# Annotation records an exporter ships as components: pipe flow arrows and
# slope arrows. They are drafting marks, not things anyone buys or welds.
_ANNOTATION_WORDS = ("flow arrow", "slope arrow")


def is_annotation_symbol(component_type: str, description: str | None = None,
                         skey: str | None = None) -> bool:
    """A record that is a drawing symbol rather than a piece of material.

    Exporters emit flow/slope arrows as MISC-COMPONENT records: one repeated
    point, zero weight, classify as MISC -- they drew nothing (both ends
    the same point) yet earned a BOM row and balloon apiece. Matched on the
    description ("6 inch pipe slope arrow" -- no real material is named that);
    the SKEY (CHPL) alone is not specific enough. Pass the *resolved* description
    (own, else MATERIALS table) -- exports often name the part in only one.
    """
    hay = (description or "").lower()
    return any(word in hay for word in _ANNOTATION_WORDS)

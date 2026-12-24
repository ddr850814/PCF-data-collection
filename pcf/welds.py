"""Weld derivation and deterministic numbering.

Real-world PCF exports encode welds three ways, all handled here:

1. Explicit ``WELD`` components.
2. "Gap couplings": COUPLING/UNION/CONNECTOR/CLAMP records whose description
   contains "weld" and whose end-points are at most ~1/4" apart -- the span
   between the end-points *is* the root gap (the dominant Revit-exporter
   dialect).
3. Set-on branch attachments (TEE-SET-ON / OLET / ELBOLET): NOT derived here.
   The branch connection weld follows the branch-mouth side (BRANCH1-POINT)
   only when that side carries an explicit WELD record; its three-state
   presentation (solid / hollow ring / omitted) is render.py's job.

Optionally, coincident end-points of two weldable components with no weld
record between them are reported as field-fit welds (FFW).

Numbering is deterministic: welds are sorted by (pipeline order, component
order, position) and numbered 1..N, so the same file always yields the same
weld numbers.
"""

from __future__ import annotations

from dataclasses import dataclass, field

from . import geometry
from .model import Component, PcfDocument
from .skeys import WELD_JOINT_TYPES, classify, joint_from_skey
from .units import coord_to_inch_factor

# A coupling this short (in inches) whose description mentions "weld" is a
# weld with a modelled root gap, not a physical coupling.
GAP_COUPLING_MAX_INCHES = 0.26

# End-point pairs closer than this (inches) with no weld between them are
# candidate field-fit welds.
PROXIMITY_INCHES = 0.05

_WELDABLE_CLASSES = {"PIPE", "ELBOW", "TEE", "REDUCER", "CAP", "OLET", "VALVE", "FILTER"}
_NON_WELD_CONNECTIONS = {"FL", "SC", "CP"}


@dataclass
class Weld:
    """One derived weld point with its number, label and joint details."""
    number: int | str             # 自动号/数字声明为 int；REPEAT 文本原号
                                  # （如 FW-3351-0101-4S）直存 str，图面同显
    label: str                    # SW | FW | FFW
    joint: str | None             # BW | SW | FW | THD ... best-effort
    source: str                   # explicit | coupling | set-on | proximity
    x: float
    y: float
    z: float
    bore: float | None
    gap: float | None             # native units, None when not modelled
    pipeline: str
    description: str | None
    uci: str | None
    # 焊点图面叠大叉 X（用户定稿 2026-12-24「ERECTION-ITEM 不可靠改用
    # skey 判断」）：SKEY 尾码属 erection 焊族（WS/WO/WF，与 label 的
    # FW/FFW 同源）→ X；WW（fabrication 车间焊）与无 SKEY 焊不画。
    # 初版判据 WELD 记录自带 ERECTION-ITEM 弃用——S3D 语料 WELD 从不
    # 写该属性（只标组件层）永远零触发，500-FW 的 WS 焊全带不上标记
    erection_mark: bool = False
    neighbors: list[str] = field(default_factory=list)
    # `insert_toward` = a point on the side the pipe/nipple/swage enters from --
    # a socket weld symbol is a bracket opening towards the inserted member. None
    # (plain dot) when no neighbour is pipe-like, or for a set-on branch.
    insert_toward: tuple[float, float, float] | None = None
    # Only when derive_welds is given a spool_key: the weld's spool ("SP-1"), or
    # both spools at an inter-spool joint ("SP-1 / SP-2" + "Field Weld" in notes).
    spool: str = ""
    notes: str = ""
    # 显式 WELD/活接头焊的自身两端点（世界坐标）：长跨焊缝（两端相距远
    # 超容差的缺失直管段，PHWR-22915 实锤）圆心须按两端图面位插值，世界
    # 中点走最近点回退会被无关近邻抢锚落到空中。
    end0: tuple[float, float, float] | None = None
    end1: tuple[float, float, float] | None = None

    @property
    def xyz(self) -> tuple[float, float, float]:
        return (self.x, self.y, self.z)


# 焊点 SKEY 类别表（用户 2026-12-24「现场焊的skey 还包括很多 SW2 WSD
# WSSR XX」）——来源 S3D Smart Isogen SystemMaterialData.xml 焊点段
# （DrawingsIsometric/Alias/Core Components），每项带 Category 属性：
# ERECTION=现场 / OFFSHORE=海上（并入现场）/ 车间族（WW/WWD/WWST/WM/
# WMT 等无 Category 属性的默认车间）。尾码匹配（endswith WS/WO/WF）会
# 漏掉大半变体：WSD 尾是 SD、WSSR 尾是 SR、XX 根本不带 W
_WELD_SKEY_FW = {
    # ERECTION 现场族
    "SW2", "WS", "WST", "WSD", "WSSP", "WSSR", "WSST", "XX", "XXD",
    # OFFSHORE 海上族（按现行口径并入 FW）
    "WO", "WOD", "WOF", "WOFD", "WOFT", "WOSR", "WOST", "WOT", "WVST",
}
_WELD_SKEY_FFW = {  # ERECTION field-fit 族（现场调整焊）
    "WF", "WFD", "WFST", "WFT", "WMF", "WMFT",
}


def weld_label_from_skey(skey: str | None) -> str:
    """焊点 SKEY → FW/FFW/SW。官方类别表精确命中；未列变体按 W 后核心
    字母兜底（S/O→FW、F→FFW、W/M→SW）——WM 斜切焊族（规范 p106：WM/
    WMS/WMO/WMF）类别字母在第 3 位；XX 前缀→FW；其余（含无 SKEY）→SW。"""
    sk = (skey or "").strip().upper()
    if sk in _WELD_SKEY_FFW:
        return "FFW"
    if sk in _WELD_SKEY_FW:
        return "FW"
    if sk.startswith("W"):
        core = sk[2] if sk.startswith("WM") and len(sk) > 2 else (
            sk[1] if len(sk) > 1 else "")
        if core in ("S", "O"):
            return "FW"
        if core == "F":
            return "FFW"
    elif sk.startswith("XX"):
        return "FW"
    return "SW"


def _weld_label(comp: Component) -> str:
    """焊点标签（定稿 2026-12-24 三步收敛：文本判据→尾码匹配→官方类别
    表）：`weld_label_from_skey(comp.skey)`——explicit 与 gap coupling
    两调用分支同口径。文本判据（ITEM-DESCRIPTION/WELD-ATTRIBUTE3 含
    field）已删：描述一般全空、ATTRIBUTE3 内容不固定（S3D 装 field
    文本、500-FW 装 RT/PT 探伤码）不可靠。"""
    return weld_label_from_skey(comp.skey)


def _is_gap_coupling(comp: Component, inch_factor: float) -> bool:
    """Whether a COUPLING record is really a weld with a modelled root gap."""
    if classify(comp.type, comp.skey) != "COUPLING":
        return False
    desc = (comp.description or "").lower()
    if "weld" not in desc:
        return False
    eps = comp.end_points
    if len(eps) < 2:
        return False
    return eps[0].distance_to(eps[1]) * inch_factor <= GAP_COUPLING_MAX_INCHES


def _neighbor_names(
    doc_components: list[Component],
    graph: geometry.ConnectivityGraph,
    idx: int,
) -> list[str]:
    """Up to two distinct neighbour descriptions, skipping couplings and marks."""
    names = []
    for other_idx in sorted(graph.neighbours(idx)):
        other = doc_components[other_idx]
        if classify(other.type, other.skey) in ("COUPLING", "CONNECTION", "MESSAGE"):
            continue
        label = other.description or other.type
        if label not in names:
            names.append(label)
    return names[:2]


def _insert_toward(
    doc_components: list[Component],
    graph: geometry.ConnectivityGraph,
    idx: int,
    comp: Component,
) -> tuple[float, float, float] | None:
    """Which end of this joint the pipe/nipple/swage enters from.

    A socket weld is drawn as a bracket opening towards the inserted member,
    so the symbol is only right if we know which side that is. We look for a
    neighbouring PIPE and return whichever of this component's two ends is
    nearest to it. Returns None when neither side is pipe -- a fitting welded
    straight to a fitting has no inserted member to point at.
    """
    eps = comp.end_points
    if len(eps) < 2:
        return None
    pipe_pts: list[tuple[float, float, float]] = []
    for other_idx in graph.neighbours(idx):
        other = doc_components[other_idx]
        if classify(other.type, other.skey) != "PIPE":
            continue
        pipe_pts.extend(p.xyz for p in other.connection_points())
    if not pipe_pts:
        return None
    a, b = eps[0].xyz, eps[-1].xyz
    da = min(geometry.dist(a, p) for p in pipe_pts)
    db = min(geometry.dist(b, p) for p in pipe_pts)
    if abs(da - db) < 1e-9:
        return None
    return a if da < db else b


def component_spools(
    doc: PcfDocument,
    spool_key: str,
    *,
    graph: geometry.ConnectivityGraph | None = None,
) -> list[str | None]:
    """Per-real-component spool value, flooded so unlabelled components
    (bare welds, gap couplings) take their nearest labelled neighbour's.

    ``spool_key`` is a grouping attribute (SPOOL-IDENTIFIER, a line number)
    or the PIPELINE-REFERENCE pseudo-key. A document with no values at all
    yields all None -- callers degrade gracefully rather than fail.
    """
    key_u = spool_key.strip().upper()
    comps: list[Component] = []
    values: list[str | None] = []
    for pipeline in doc.pipelines:
        for comp in pipeline.real_components():
            comps.append(comp)
            if key_u in ("PIPELINE-REFERENCE", "PIPELINE"):
                raw = pipeline.reference
            else:
                raw = comp.get(key_u)
            raw = raw.strip() if raw else ""
            values.append(raw or None)
    if not any(v is not None for v in values):
        return values
    return geometry.flood_values(
        comps, values, geometry.model_tolerance(doc), graph=graph)


def derive_welds(
    doc: PcfDocument, *, detect_ffw: bool = False, spool_key: str | None = None
) -> list[Weld]:
    """Derive every weld in the document and number them deterministically."""
    inch_factor = coord_to_inch_factor(doc.units_coords)
    tolerance = geometry.model_tolerance(doc)

    comps: list[Component] = []
    pipeline_of: list[str] = []
    for pipeline in doc.pipelines:
        for comp in pipeline.real_components():
            comps.append(comp)
            pipeline_of.append(pipeline.reference)

    graph = geometry.ConnectivityGraph(comps, tolerance)

    raw: list[tuple[tuple, dict]] = []  # (sort_key, weld kwargs)

    last_skey: str | None = None
    for idx, comp in enumerate(comps):
        ctype = classify(comp.type, comp.skey)
        skey = comp.skey
        if skey and ctype != "WELD" and not _is_gap_coupling(comp, inch_factor):
            last_skey = skey

        if ctype == "WELD":
            if comp.material_excluded():
                continue  # 边界焊（EXCLUDE+DOTTED-UNDIMENSIONED）：对侧所有，不编号不进焊表
            eps = comp.end_points
            if eps:
                pos = geometry.midpoint(eps[0].xyz, eps[-1].xyz) if len(eps) > 1 else eps[0].xyz
                gap = eps[0].distance_to(eps[-1]) if len(eps) > 1 else 0.0
                bore = eps[0].bore
                ends = ((eps[0].xyz, eps[-1].xyz) if len(eps) > 1
                        else (pos, pos))
            else:
                cos = comp.co_ords
                if not cos:
                    continue
                pos, gap, bore = cos[0].xyz, None, cos[0].bore
                ends = (pos, pos)
            joint = joint_from_skey(skey) or joint_from_skey(last_skey)
            if joint not in WELD_JOINT_TYPES:
                joint = "BW"
            raw.append(((idx, 0), dict(
                label=_weld_label(comp), joint=joint, source="explicit",
                repeat=comp.get("REPEAT-WELD-IDENTIFIER"),
                erection_mark=weld_label_from_skey(comp.skey) != "SW",
                x=pos[0], y=pos[1], z=pos[2], bore=bore,
                gap=gap if gap and gap > 1e-9 else None,
                pipeline=pipeline_of[idx], description=comp.description, uci=comp.uci,
                neighbors=_neighbor_names(comps, graph, idx),
                insert_toward=_insert_toward(comps, graph, idx, comp),
                end0=ends[0], end1=ends[1],
            )))
            continue

        if _is_gap_coupling(comp, inch_factor):
            eps = comp.end_points
            pos = geometry.midpoint(eps[0].xyz, eps[1].xyz)
            gap = eps[0].distance_to(eps[1])
            desc = (comp.description or "").lower()
            if "socket" in desc:
                joint = "SW"
            elif "slip-on" in desc or "slip on" in desc:
                joint = "FW"
            else:
                carried = joint_from_skey(last_skey)
                joint = carried if carried in WELD_JOINT_TYPES else "BW"
            raw.append(((idx, 0), dict(
                label=_weld_label(comp), joint=joint, source="coupling",
                repeat=comp.get("REPEAT-WELD-IDENTIFIER"),
                erection_mark=weld_label_from_skey(comp.skey) != "SW",
                x=pos[0], y=pos[1], z=pos[2], bore=eps[0].bore,
                gap=gap if gap > 1e-9 else None,
                pipeline=pipeline_of[idx], description=comp.description, uci=comp.uci,
                neighbors=_neighbor_names(comps, graph, idx),
                insert_toward=_insert_toward(comps, graph, idx, comp),
                end0=eps[0].xyz, end1=eps[1].xyz,
            )))
            continue

        if ctype == "OLET" and comp.centre_points:
            # 挂点焊三态定稿（用户 2026-12-18「按支管口一侧算」）：挂点处
            # 画不画、画什么，全由支管口（BRANCH1）一侧有无显式 WELD 记录
            # 决定——记录在本图 = 实心点（主流程已收录该记录，这里不再在
            # CENTRE 推导第二道）；记录在邻图 = 渲染端画空心环提示；整套
            # 都没有 = 不画。旧的 CENTRE 无条件 set-on 推导焊已废（39005
            # 焊点 10 实锤：推导焊与支管口真记录并存的错语义）。
            continue

    welds_positions = [(kw["x"], kw["y"], kw["z"]) for _, kw in raw]

    if detect_ffw:
        prox_tol = max(PROXIMITY_INCHES / inch_factor, tolerance)
        for idx, comp in enumerate(comps):
            if classify(comp.type, comp.skey) not in _WELDABLE_CLASSES:
                continue
            for pt in comp.end_points:
                if pt.connection_type in _NON_WELD_CONNECTIONS:
                    continue
                for other_idx in graph.neighbours(idx):
                    if other_idx <= idx:
                        continue
                    other = comps[other_idx]
                    if classify(other.type, other.skey) not in _WELDABLE_CLASSES:
                        continue
                    for opt in other.end_points:
                        if opt.connection_type in _NON_WELD_CONNECTIONS:
                            continue
                        if pt.distance_to(opt) > prox_tol:
                            continue
                        mid = geometry.midpoint(pt.xyz, opt.xyz)
                        near_existing = any(
                            geometry.dist(mid, wp) <= prox_tol * 4 for wp in welds_positions
                        )
                        if near_existing:
                            continue
                        welds_positions.append(mid)
                        raw.append(((idx, 1), dict(
                            label="FFW", joint="BW", source="proximity",
                            x=mid[0], y=mid[1], z=mid[2], bore=pt.bore, gap=None,
                            pipeline=pipeline_of[idx], description=None, uci=None,
                            neighbors=[comp.description or comp.type,
                                       other.description or other.type],
                        )))

    raw.sort(key=lambda item: item[0])
    # 焊点 REPEAT-WELD-IDENTIFIER 是规范 p46-47 的显式编号（>0 才认，
    # S3D 写 0 是"无沿用"哨兵语料实锤；允许重复，不占自动号序列）。
    # 管线头 HIGHEST-WELD-NUMBER 不读：S3D 实测写的是项目级全局计数器
    # （多管线同值 1024），按它续编会让每根管线从 1025 起无意义错位，
    # 用户定稿（2026-12-23）维持每文件 1..N。人工 JSON 覆盖在渲染端
    # apply_number_overrides，优先级最高。
    auto = 0
    welds: list[Weld] = []
    for _, kw in raw:
        repeat = kw.pop("repeat", None)
        try:
            explicit = int(float(repeat)) if repeat else None
        except (ValueError, TypeError):
            explicit = None
        if explicit is not None and explicit > 0:  # 0/负数=导出器"无沿用"哨兵
            welds.append(Weld(number=explicit, **kw))
        elif explicit is None and repeat and str(repeat).strip() not in ("", "0", "/"):
            # REPEAT 文本原号（方案 3，用户定稿 2026-12-24「图面也显示原
            # 号」）：Downloads 500-FW 实锤 69 道 "FW-3351-0101-4S" 式焊
            # 口号（原项目焊号体系），直存 str 图面同显；number 允许
            # int|str 混排（JSON 覆盖/tracking 对比均透传或 str() 兼容）
            welds.append(Weld(number=str(repeat).strip(), **kw))
        else:
            auto += 1
            welds.append(Weld(number=auto, **kw))

    if spool_key:
        spool_of = component_spools(doc, spool_key, graph=graph)
        for weld, (sort_key, _kw) in zip(welds, raw):
            idx = sort_key[0]
            # The spools this joint touches: the weld record's own flooded value
            # plus every neighbour's. Two distinct spools at one joint = field weld.
            touching = {spool_of[idx]}
            touching.update(spool_of[n] for n in graph.neighbours(idx))
            touching.discard(None)
            if len(touching) > 1:
                weld.spool = " / ".join(sorted(touching))
                weld.notes = "Field Weld"
                if weld.label != "FFW":
                    weld.label = "FW"
            else:
                weld.spool = next(iter(touching), "") or ""
    return welds


def weld_key(weld: Weld) -> str:
    """焊点稳定键：UCI 优先（跨图/跨版本稳定），缺 UCI 用世界坐标兜底
    （与布局/分页无关）。预览点击改号与编号 JSON 导入导出均以此为索引。"""
    if weld.uci:
        return f"uci:{weld.uci}"
    return f"pt:{weld.x:.3f},{weld.y:.3f},{weld.z:.3f}"


def apply_number_overrides(welds: list[Weld], overrides: dict[str, int] | None) -> None:
    """按 {weld_key: 编号} 就地替换焊点编号：允许与别的焊点重复，只动
    覆盖过的点，其余保持 derive_welds 的派生自动号 1..N。空表/None =
    纯自动编号。编号不落库（无 sidecar），仅渲染时生效。"""
    if not overrides:
        return
    for weld in welds:
        n = overrides.get(weld_key(weld))
        if n is not None:
            weld.number = n

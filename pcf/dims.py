"""Dimensional callout inference with human override.

Auto-dimensioning follows the fabricator's convention: dimensions run
between *landmarks*, and the landmarks that matter are **fitting centres**.
An ell is dimensioned to its tangent-intersection corner and a tee/olet to
its branch centreline, because that is the point a fitter can actually lay
out. Pipe ends, nipple ends, and the weld ends of ells and tees are
deliberately *not* landmarks -- they are artifacts of how the model was
cut up, they sit a bore-radius away from the point that matters, and they
bury the real dimensions in noise. They earn a landmark only when they are
genuinely open (a spool terminus with nothing welded to it).

Landmark ranks, strongest first:

===== ==================================== ===============================
 rank  landmark                             source
===== ==================================== ===============================
 0     ELL CENTER, BRANCH CL                elbow/bend corner, tee/olet CL
 1     FLG FACE, VALVE CL, CAP              gasket face, valve CL, cap end
 2     LINE END                             genuinely open ends only
===== ==================================== ===============================

When two landmarks fall closer together than the readability threshold the
better-ranked one wins outright, so a centre is never displaced by an end
that happens to sit beside it. A component carrying a landmark of its own
never also contributes an open end, so no dimension measures a flange's or
a valve's own catalogue length.

Legs are *collinear runs*, not single pipes: every straight component axis
in the model is merged into a maximal straight line, coverage along that
line is walked, and the landmarks on it are chained. A run broken into a
pipe, a nipple and another pipe by intermediate welds still dimensions ell
centre to ell centre in one span, and a spool with no pipe in it at all --
two flanges bolted to an ell -- still has legs to chain along. When no leg
holds two landmarks (an eccentric reducer offsets the two faces onto
parallel centrelines) the spool's overall extent is dimensioned instead.

Inference is deterministic geometry, but the human always wins: every
render writes/refreshes a ``<name>.dims.json`` sidecar next to the PDF.
Each auto dimension carries a stable ``id`` (hash of its two 3D anchor
points). Edit the sidecar to suppress an auto dimension (``"suppressed":
true``), override its text (``"text"``), move it (``"offset_mm"``), or add
manual entries (``"kind": "manual"`` with ``from``/``to`` 3D points).
Re-rendering re-infers geometry but preserves any entry you touched.
"""

from __future__ import annotations

import hashlib
import json
from dataclasses import dataclass
from pathlib import Path

from . import geometry
from .model import Component, PcfDocument
from .skeys import (classify, is_annotation_symbol, looks_like_flange,
                    reducer_is_eccentric)
from .units import format_length

Vec3 = tuple[float, float, float]

# Landmarks closer together than this fraction of the model diagonal do not get
# their own dimension (unreadable); the better-ranked landmark absorbs the other.
_MIN_DIM_FRACTION = 0.01

# Standard perpendicular offset (page mm) of a dimension line from the run it
# measures; the renderer also uses it as the yardstick for the flange face bar
# (drawn twice this long).
DEFAULT_OFFSET_MM = 6.0

# Landmark ranks: lower wins when two landmarks coincide or crowd.
RANK_CENTRE = 0    # ELL CENTER / BRANCH CL -- what a fitter lays out to
RANK_FACE = 1      # FLG FACE / VALVE CL / CAP
RANK_END = 2       # LINE END -- genuinely open ends

# Component classes whose ends are never landmarks even when the connectivity
# graph calls them open: welds, bolting and gaskets -- their "open" ends are
# modelling artifacts of root gaps and set-on attachments.
_NEVER_OPEN_END = {"WELD", "BOLT", "GASKET", "SUPPORT", "CONNECTION",
                   "MESSAGE", "GAP"}

# Which components carry a landmark of their own -- and so never contribute
# an open end on top of it -- is decided by _own_landmark().


@dataclass
class Dimension:
    """A dimension callout between two 3D anchors, with human overrides."""
    id: str
    kind: str                    # auto | manual
    p_from: Vec3
    p_to: Vec3
    landmark_from: str
    landmark_to: str
    text: str | None = None      # explicit override; None = computed
    offset_mm: float = DEFAULT_OFFSET_MM   # offset of the dimension line
    suppressed: bool = False
    # 偏心变径等同轴尺寸：图面端点只保留轴向位移，剔除符号偏心横移。
    coaxial: bool = False

    def computed_text(self, units_coords: str) -> str:
        if self.text:
            return self.text
        return format_length(geometry.dist(self.p_from, self.p_to), units_coords)


def _dim_id(a: Vec3, b: Vec3) -> str:
    """Stable 10-hex id for the dimension between two points."""
    lo, hi = sorted([a, b])
    raw = f"{lo[0]:.3f},{lo[1]:.3f},{lo[2]:.3f}|{hi[0]:.3f},{hi[1]:.3f},{hi[2]:.3f}"
    return hashlib.sha1(raw.encode()).hexdigest()[:10]


@dataclass
class _Landmark:
    """A dimensioning landmark: 3D point, name and rank."""
    point: Vec3
    name: str
    rank: int   # lower rank wins when landmarks coincide or crowd


def _collect_landmarks(doc: PcfDocument,
                       extra_ends: list[Vec3] | None = None,
                       graph: "geometry.ConnectivityGraph | None" = None
                       ) -> list[_Landmark]:
    """Fitting centres first, faces second, genuinely open ends last.

    ``graph``：调用方（infer_dimensions）已建的连通图传入复用——同
    comps+tol 建两遍是纯浪费（桶配对全跑两遍）；缺省自建保持独立可用。
    """
    tol = geometry.model_tolerance(doc)
    comps = doc.real_components()
    if graph is None:
        graph = geometry.ConnectivityGraph(comps, tol)

    landmarks: list[_Landmark] = []

    # tol*4 半径去重的网格索引（原对 landmarks 全列表线性扫是 O(L²)，大
    # 图数千次全量 dist）：格边=去重半径，27 邻桶必覆盖圈内全部候选；
    # 候选按列表序取（first-match 语义与原线性扫描逐点一致）
    _g = tol * 4
    _grid: dict[tuple[int, int, int], list[int]] = {}

    def _cell(p: Vec3) -> tuple[int, int, int]:
        return (round(p[0] / _g), round(p[1] / _g), round(p[2] / _g))

    def _cands(point: Vec3) -> list[int]:
        cx, cy, cz = _cell(point)
        out: list[int] = []
        for dx in (-1, 0, 1):
            for dy in (-1, 0, 1):
                for dz in (-1, 0, 1):
                    out.extend(_grid.get((cx + dx, cy + dy, cz + dz), ()))
        out.sort()
        return out

    def _bucket(li: int, cell: tuple[int, int, int]) -> None:
        _grid.setdefault(cell, []).append(li)

    def add(point: Vec3, name: str, rank: int) -> None:
        for li in _cands(point):
            existing = landmarks[li]
            d = geometry.dist(existing.point, point)
            if d <= tol * 4:
                # 变径端（RED LG/RED SM）与近旁其它地标落在 tol*4 内但不同点：
                # 两端都留。用户定稿「同心变径体长直接入链」——端被 add() 去
                # 重吞掉则体长档整档缺失（DWC-35063：RED LG 距 ELL CENTER
                # 9.2mm，被 rank-0 中心按 tol*4 吞并）。真正同点（d≤EPS）才归并。
                incoming_red = name in _REDUCER_LANDMARK_NAMES
                existing_red = existing.name in _REDUCER_LANDMARK_NAMES
                if incoming_red != existing_red and d > _COINCIDENT_EPS:
                    new = _Landmark(point=point, name=name, rank=rank)
                    landmarks.append(new)
                    _bucket(len(landmarks) - 1, _cell(new.point))
                    return
                if rank < existing.rank:
                    # 名字/级别/锚点一起换：名与点必须一致（INSTR 端 rank0
                    # 压过近旁 FLG FACE 时，点不换会得到"名字是 INSTR、位
                    # 置在法兰面"的杂交 landmark——链配出的档跨错区间
                    # （2105-PA-32314 的 182 含垫片大档压住 178 本体档）。
                    # 点换了格要重挂（旧格残留会让后续 add 找不到它）
                    old_cell = _cell(existing.point)
                    existing.name = name
                    existing.rank = rank
                    existing.point = point
                    new_cell = _cell(point)
                    if new_cell != old_cell:
                        try:
                            _grid[old_cell].remove(li)
                        except (KeyError, ValueError):
                            pass
                        _bucket(li, new_cell)
                return
        new = _Landmark(point=point, name=name, rank=rank)
        landmarks.append(new)
        _bucket(len(landmarks) - 1, _cell(new.point))

    # -- pass 1: the points a fitter lays out to ---------------------------
    speaks_for_itself: set[int] = set()
    for idx, comp in enumerate(comps):
        for point, name, rank in _own_landmarks(comp, comps, graph, idx, tol):
            add(point, name, rank)
            speaks_for_itself.add(id(comp))

    # -- pass 2: genuinely open ends, only where nothing better exists -----
    # add() refuses to downgrade a coincident rank-0/1 landmark. END-POSITION-*
    # records *declare* where the line stops and are believed over the connectivity
    # walk (a modelled field weld joins to itself, or the spool boundary gets no
    # landmark); END-CONNECTION-* are continuations into another pipeline, skipped.
    # Believed, but not blindly: see _is_run_terminus().
    cont = _continuity(doc, comps)
    for comp in doc.all_components():
        if not comp.type.upper().startswith("END-POSITION"):
            continue
        for pt in comp.co_ords:
            if not _is_run_terminus(pt.xyz, cont, tol):
                continue
            add(pt.xyz, "LINE END", RANK_END)

    # Same judgement for the connectivity walk: a zero-length drafting mark mid-run
    # joins to nothing -- the graph would hand back a landmark cutting the run in half.
    for comp, pt in geometry.open_ends(doc, tol):
        if classify(comp.type, comp.skey) in _NEVER_OPEN_END:
            continue
        if id(comp) in speaks_for_itself:
            continue  # its own centre/face already speaks for it
        if not _is_run_terminus(pt.xyz, cont, tol):
            continue
        add(pt.xyz, "LINE END", RANK_END)

    # 分页接缝补桩（用户定稿 2026-12-17「连续标注跨页后没有分开算」）：
    # NTS 分页在世界坐标把链拦腰分段，两页子文档的链各自在边界端收尾——
    # 边界端被同点 WELD 占位（连通图判"已连接"，开放端检查不报）或属
    # 自带地标的件（如 TEE 支管端 speaks_for_itself）时，上方 pass 2 都
    # 不出 LINE END，接缝两侧段落双双无档（DW522730001 页1 法兰面→
    # 接图点 222.8、页2 支管中心→接图点 63.5 全失配）。渲染侧把本页
    # 接图点显式传入补桩：每页各配到接缝、两页成对闭合。真实
    # END-CONNECTION 接点本就是开放端（LINE END 同点），add() 去重
    # 无副作用；接缝落在既有地标 tol*4 内时同样被 add() 吸收、不重复。
    for p in extra_ends or ():
        add(p, "LINE END", RANK_END)

    return landmarks


@dataclass
class _Continuity:
    """What material is doing at a point, for judging END-POSITION records.

    Built once per document: ``arrows`` are the points of drafting-mark
    records, ``bodies`` the straight stretches every other component spans.
    """
    arrows: list[Vec3]
    bodies: list[tuple[Vec3, Vec3]]


# An elbow's two weld ends are joined by the diagonal across the bend, which
# the drawing never draws -- _leg_segments() splits it into arms.
_NO_STRAIGHT_BODY = {"ELBOW", "BEND"}


def _continuity(doc: PcfDocument, comps: list[Component]) -> _Continuity:
    """Build the per-document map of drafting arrows and straight bodies."""
    materials = doc.materials_descriptions()
    arrows: list[Vec3] = []
    bodies: list[tuple[Vec3, Vec3]] = []
    for comp in comps:
        desc = comp.description or materials.get(comp.item_code or "", "")
        if is_annotation_symbol(comp.type, desc, comp.skey):
            arrows.extend(p.xyz for p in comp.all_points())
            continue
        if classify(comp.type, comp.skey) in _NO_STRAIGHT_BODY:
            continue
        eps = comp.end_points
        if len(eps) >= 2:
            bodies.append((eps[0].xyz, eps[-1].xyz))
    return _Continuity(arrows=arrows, bodies=bodies)


def _is_run_terminus(point: Vec3, cont: _Continuity, tol: float) -> bool:
    """Whether an END-POSITION point is really where the line stops.

    The record says "the line ends here"; that is worth believing, but it is
    not the same claim as "no material continues past here", and two common
    exports break the second one:

    **Drafting marks.** The dominant exporter ships pipe flow arrows and slope
    arrows as zero-length ``MISC-COMPONENT`` records, each with its own
    coincident ``END-POSITION-OPEN``, dropped wherever the drafter wanted the
    arrow -- routinely the middle of a run. ``_build_bom`` already refuses to
    buy a slope arrow; believing its END-POSITION here cut a plain 20'-0"
    riser into two dimensions and turned a single sloped leg into three
    stacked offset boxes, because each fragment of a broken chain is an
    off-axis dimension that earns an offset box of its own.

    **Material passing straight through.** More generally, a point sitting
    strictly inside some component's body -- clear of both its ends -- has
    pipe running through it, whatever the record says. That catches exports
    that do not name the arrow in a description.

    Nothing here weakens the case the blanket trust was added for: a run
    dead-ending in a modelled field weld has material on one side only, so it
    is still a terminus and still gets its landmark.
    """
    if any(geometry.dist(p, point) <= tol * 4 for p in cont.arrows):
        return False
    for a, b in cont.bodies:
        axis = geometry.sub(b, a)
        span = geometry.length(axis)
        if span <= tol:
            continue
        unit = geometry.scale(axis, 1.0 / span)
        along = geometry.dot(geometry.sub(point, a), unit)
        if not (tol < along < span - tol):
            continue    # at or beyond an end, not inside the body
        foot = geometry.add(a, geometry.scale(unit, along))
        if geometry.dist(foot, point) <= tol * 4:
            return False
    return True


def _own_landmarks(comp: Component, comps: list[Component],
                   graph: geometry.ConnectivityGraph, idx: int,
                   tol: float) -> list[tuple[Vec3, str, int]]:
    """The rank-0/1 landmarks a component carries in its own right.

    A component that has one never also contributes a rank-2 open end. The
    ell corner, gasket face, valve centreline or cap end *is* the point a
    fitter lays out to; admitting the component's other end alongside it
    would dimension its own catalogue length -- a flange's 3 1/2", a valve's
    face-to-face -- which is a number from a catalogue, not from the shop.

    A reducer is the exception that carries *two*: it is where the line
    changes size, which is a point the shop has to lay out on both sides of,
    and its two ends sit on two different legs -- on an eccentric reducer,
    two parallel centrelines. One landmark would leave whichever leg it did
    not land on with nothing to chain to, which is exactly how the small-bore
    leg past a reducer went out undimensioned. The pair is tagged with a
    shared owner so the chain walk never dimensions the reducer's own body.
    """
    cls = classify(comp.type, comp.skey)
    if cls == "ELBOW":
        corner = _elbow_corner(comp)
        return [(corner, "ELL CENTER", RANK_CENTRE)] if corner is not None else []
    if cls in ("TEE", "OLET"):
        centre = branch_centre(comp)
        return [(centre, "BRANCH CL", RANK_CENTRE)] if centre is not None else []
    if looks_like_flange(comp.type, comp.description, comp.skey):
        face = flange_face(comp, comps, graph, idx, tol)
        return [(face, "FLG FACE", RANK_FACE)] if face is not None else []
    if cls == "VALVE":
        centre = _valve_centre(comp)
        return [(centre, "VALVE CL", RANK_FACE)] if centre is not None else []
    if cls == "CAP":
        end = _cap_end(comp, comps, graph, idx, tol)
        return [(end, "CAP", RANK_FACE)] if end is not None else []
    if cls == "REDUCER":
        return _reducer_ends(comp)
    if cls == "INSTRUMENT":
        # 长仪表件（XV/TV 等直通组件）本体跨度进标注链（用户定稿
        # 2026-12-12）：双端 landmark 让链在仪表两端分档、相邻配出零件
        # 长度档（2105-PA-32314 XV-32020G 178mm 实锤原无档）。rank 取
        # RANK_CENTRE 压过法兰面：仪表端与对侧 FLG FACE 常隔一片 4.5mm
        # 垫片，face rank 先到先得会把仪表端吞掉、链直配跨过本体的端接
        # 大档（182 与本体档叠画冲突实锤）；centre rank 让仪表端存活，
        # 端接只剩垫片 4.5 短档（渲染端弃画）。角式拐点件（中心离 EP
        # 连线>1mm）两端不同轴、弦不是图画的线，不进链（同 ELBOW 口径）。
        eps = comp.end_points[:2]
        if len(eps) >= 2 and eps[0].xyz != eps[1].xyz:
            a, b = eps[0].xyz, eps[1].xyz
            p = comp.centre_points[0].xyz if comp.centre_points else None
            if p is None or geometry.point_line_distance(p, a, b) <= 1.0:
                return [(a, "INSTR", RANK_CENTRE),
                        (b, "INSTR", RANK_CENTRE)]
        return []
    return []


def _reducer_ends(comp: Component) -> list[tuple[Vec3, str, int]]:
    """Both weld ends of a reducer, large end first.

    Named apart so the sidecar says which end a dimension runs to: on an
    eccentric reducer they are an inch or more apart across the run, and a
    fitter reading "RED LG" knows which one.
    """
    pts = [p for p in comp.end_points][:2]
    if len(pts) < 2:
        return []
    big, small = sorted(pts, key=lambda p: p.bore or 0.0, reverse=True)
    if big.xyz == small.xyz:
        return []
    return [(big.xyz, "RED LG", RANK_FACE), (small.xyz, "RED SM", RANK_FACE)]


def _centre_or_midpoint(comp: Component) -> Vec3 | None:
    """CENTRE-POINT when present, else the midpoint of the two ends."""
    if comp.centre_points:
        return comp.centre_points[0].xyz
    eps = comp.end_points
    if len(eps) >= 2:
        return geometry.midpoint(eps[0].xyz, eps[1].xyz)
    return None


def _elbow_corner(comp: Component) -> Vec3 | None:
    """Tangent-intersection corner of an elbow/bend.

    The CENTRE-POINT in real exports is the corner (tangent intersection)
    itself; when it is missing, the midpoint of the two ends is the best
    available stand-in.
    """
    return _centre_or_midpoint(comp)


def branch_centre(comp: Component) -> Vec3 | None:
    """Tee/olet branch centreline on the header."""
    return _centre_or_midpoint(comp)


def _valve_centre(comp: Component) -> Vec3 | None:
    """Valve centreline point (CENTRE-POINT, else midpoint of the ends)."""
    return _centre_or_midpoint(comp)


def _cap_end(comp: Component, comps: list[Component],
             graph: geometry.ConnectivityGraph, idx: int,
             tol: float) -> Vec3 | None:
    """The closed end of a cap -- the one not welded to the run."""
    eps = comp.end_points
    if not eps:
        return None
    if len(eps) == 1:
        return eps[0].xyz
    welded = _welded_end_index(eps, comps, graph, idx, tol)
    if welded is None:
        return eps[-1].xyz
    return eps[1 - welded].xyz


# Neighbours that mean "the run is welded on here", strongest first: a bare
# coupling is weaker evidence than pipe, a valve weaker still (often bolted on).
_WELDED_BY_RANK = (
    ("PIPE", "ELBOW", "TEE", "OLET", "REDUCER"),
    ("COUPLING", "WELD", "VALVE"),
)


def _welded_end_index(eps, comps: list[Component],
                      graph: geometry.ConnectivityGraph, idx: int,
                      tol: float) -> int | None:
    """Which of the first two end-points is joined to the run.

    A flange neighbour never counts, whichever end it lands on: flanges bolt
    to each other, they do not weld. That matters because the dominant
    exporter ships weld-neck flanges as COUPLING records, so on a bolted pair
    each half saw the other as run -- and whichever was reached first through
    the adjacency put its face bar on its *welded* end, at the back of the
    flange instead of the gasket.

    Ranking rather than first-hit for the same reason: with both ends
    claimed, the answer must not depend on adjacency order.
    """
    best: tuple[int, int] | None = None
    # 垫片只存在于法兰（螺栓）连接侧：一端贴着垫片时另一端必为焊端。这条
    # 结构证据优先于 rank 表——否则隔着垫片 1.5mm 的邻件（如 TEE，rank-0）
    # 会抢先认领垫片侧端点，把焊端判反（法兰面杠画向管道）。
    gasket_distances: list[list[float]] = [[], []]
    for other_idx in graph.neighbours(idx):
        other = comps[other_idx]
        if classify(other.type, other.skey) != "GASKET":
            continue
        for n, ep in enumerate(eps[:2]):
            gasket_distances[n].extend(
                ep.distance_to(pt) for pt in other.connection_points())
    nearest_gasket = [min(ds) if ds else float("inf")
                      for ds in gasket_distances]
    # 整组法兰+垫片可能都落在连接容差内，不能把“两端均在容差内”当成
    # 证据失效：比较各端到垫片的最近距离，近端才是配合面。
    if min(nearest_gasket) <= tol and nearest_gasket[0] != nearest_gasket[1]:
        return 0 if nearest_gasket[0] > nearest_gasket[1] else 1
    for other_idx in graph.neighbours(idx):
        other = comps[other_idx]
        if looks_like_flange(other.type, other.description, other.skey):
            continue
        cls = classify(other.type, other.skey)
        rank = next((r for r, names in enumerate(_WELDED_BY_RANK)
                     if cls in names), None)
        if rank is None or (best is not None and rank >= best[0]):
            continue
        for pt in other.connection_points():
            for n, ep in enumerate(eps[:2]):
                if ep.distance_to(pt) <= tol:
                    best = (rank, n)
                    break
            else:
                continue
            break
    return None if best is None else best[1]


def flange_face(comp: Component, comps: list[Component],
                graph: geometry.ConnectivityGraph, idx: int,
                tol: float) -> Vec3 | None:
    """The gasket-side face of a flange, in native coordinates.

    Exports mark it directly often enough to trust: an ``FL`` end-point
    connection type is the flanged face and a weldable one (``BW``/``PL``/
    ``SW``) is the pipe side. When the codes are ambiguous -- plenty of real
    files stamp both ends ``PL`` -- fall back to connectivity and take the
    end that nothing is welded to.
    """
    eps = comp.end_points
    if not eps:
        return None
    if len(eps) == 1:
        return eps[0].xyz
    face_idx = _flange_face_index(comp, comps, graph, idx, tol)
    return eps[face_idx].xyz


_WELDABLE_ENDS = {"BW", "PL", "SW"}


def _flange_face_index(comp: Component, comps: list[Component],
                       graph: geometry.ConnectivityGraph, idx: int,
                       tol: float) -> int:
    """Index into ``comp.end_points`` of the gasket face (0 or 1)."""
    eps = comp.end_points
    types = [(ep.connection_type or "").upper() for ep in eps[:2]]
    if "FL" in types and not all(t == "FL" for t in types):
        return types.index("FL")
    flagged = [n for n, t in enumerate(types) if t in _WELDABLE_ENDS]
    if len(flagged) == 1:
        return 1 - flagged[0]
    if comp.type.upper().replace("_", "-") in ("FLANGE-BLIND", "BLIND-FLANGE"):
        # 盲法兰没有焊端：配合面是与垫片/阀门相接的一端，另一端为自由外侧。
        # 不能沿用普通法兰的默认末端，否则符号会朝阀门内部偏移。
        neighbours = graph.adjacency.get(idx, ())
        nearest = []
        for ep in eps[:2]:
            distances = [ep.distance_to(p) for j in neighbours
                         for p in comps[j].all_points()]
            nearest.append(min(distances) if distances else float("inf"))
        if nearest[0] != nearest[1]:
            return 0 if nearest[0] < nearest[1] else 1
    welded = _welded_end_index(eps, comps, graph, idx, tol)
    if welded is not None:
        return 1 - welded
    # 两法兰直接对接（无垫片）：贴邻接法兰的那端就是螺栓配合面。法兰
    # 邻接在 _welded_end_index 里被跳过（法兰互不焊接），链尾/无焊端
    # 法兰会落到默认 return 1 而把面判到外侧（符号翻转）——用贴合法兰
    # 作最后一条证据。
    bolted = _bolted_face_index(eps, comps, graph, idx, tol)
    if bolted is not None:
        return bolted
    return 1


def _bolted_face_index(eps, comps: list[Component],
                       graph: geometry.ConnectivityGraph, idx: int,
                       tol: float) -> int | None:
    """与邻接法兰端点贴合的一端（法兰直连无垫片=螺栓配合面）。

    两端都贴合法兰（法兰串）时取端点序 1：建模 PCF 端点 0=内侧
    （先放侧）、1=外侧（新上侧）——已有法兰面保持朝链尾不动，由
    新上的法兰翻转面来配合，符号翻转语义与放置序一致。"""
    hits: set[int] = set()
    for other_idx in graph.neighbours(idx):
        other = comps[other_idx]
        if not looks_like_flange(other.type, other.description, other.skey):
            continue
        for n, ep in enumerate(eps[:2]):
            if any(pt.distance_to(ep) <= tol
                   for pt in other.connection_points()):
                hits.add(n)
    if not hits:
        return None
    return 1 if len(hits) > 1 else hits.pop()


@dataclass
class _Leg:
    """A maximal straight line through the routing, in native coordinates."""
    origin: Vec3
    unit: Vec3


def _canonical(unit: Vec3) -> Vec3:
    """Flip a direction to a canonical sign so a line has one representation."""
    for value in unit:
        if abs(value) > 1e-9:
            return unit if value > 0 else geometry.scale(unit, -1.0)
    return unit


def _off_line(leg: _Leg, point: Vec3) -> tuple[float, float]:
    """(distance along the line, distance from it) for a point."""
    rel = geometry.sub(point, leg.origin)
    t = geometry.dot(rel, leg.unit)
    foot = geometry.add(leg.origin, geometry.scale(leg.unit, t))
    return t, geometry.dist(foot, point)


# Classes whose two end-points bound a straight length of the routing, and
# so can start a leg. Pipe is the usual case, but a flange, valve or reducer
# bolted straight to a fitting is a length of line too: a spool with no pipe
# in it at all -- two flanges on an elbow, ordinary on short tie-ins and
# ship-loose assemblies -- had no leg to hang its dimensions on and came out
# with none. Fittings that turn or branch (elbows, olets) are excluded: the
# straight line between their ends is not something the drawing ever draws.
# On a normal spool this adds nothing, because a flange or valve welded into
# a run is collinear with the pipe beside it and merges into its leg.
_LEG_CLASSES = {"PIPE", "FLANGE", "VALVE", "REDUCER", "CAP", "COUPLING",
                "TEE", "INSTRUMENT", "MISC", "FILTER"}


def _leg_segments(comp: Component) -> list[tuple[Vec3, Vec3]]:
    """Straight stretches of routing this component establishes.

    Straight bodies give their own two ends. An **elbow gives its two arms**
    -- each weld end out to the tangent-intersection corner -- never its
    end-to-end chord, which is the diagonal across the bend and is not a
    line the drawing ever draws.

    The arms matter because a leg has to exist before anything can be
    dimensioned along it. A run built entirely out of fittings -- two 6"
    elbows welded back to back, an 18" offset with no pipe in it at all --
    established no leg, so the dimension between its two ell centres was
    never generated and the leg went out blank. On an ordinary spool the
    arms are collinear with the pipe they continue and merge into its leg,
    so this adds nothing.
    """
    eps = comp.end_points
    if len(eps) < 2:
        return []
    if classify(comp.type, comp.skey) in ("ELBOW", "BEND"):
        if not comp.centre_points:
            return []
        corner = comp.centre_points[0].xyz
        return [(eps[0].xyz, corner), (eps[-1].xyz, corner)]
    if classify(comp.type, comp.skey) in _LEG_CLASSES or looks_like_flange(
            comp.type, comp.description, comp.skey):
        # 偏心变径不建弦 leg：两端在平行中心线上，弦是斜线而非管线走的线
        # （与弯头不建弦同理），偏心端点会挂上斜弦配出倾斜尺寸。两端各自落
        # 在相邻管段的 leg 上；本体长度（偏心量小于 off_tol 两腿合并时链
        # 也不配对，见 infer_dimensions 的 ecc_ends）一律由
        # _reducer_body_dimensions 沿主管轴标独立档。
        if (classify(comp.type, comp.skey) == "REDUCER"
                and reducer_is_eccentric(comp.type, comp.skey)):
            return []
        return [(eps[0].xyz, eps[1].xyz)]
    return []


def _collect_legs(comps: list[Component], off_tol: float) -> list[_Leg]:
    """Merge every straight component axis into maximal collinear lines.

    A run chopped into pipe / nipple / pipe by intermediate welds is one
    leg, so its bounding ell centres get a single dimension between them
    instead of one dimension per modelled pipe piece.
    """
    legs: list[_Leg] = []
    for comp in comps:
        for a, b in _leg_segments(comp):
            axis = geometry.sub(b, a)
            if geometry.length(axis) <= off_tol:
                continue
            unit = _canonical(geometry.normalize(axis))
            for leg in legs:
                if abs(geometry.dot(unit, leg.unit)) < 0.9999:
                    continue
                if (_off_line(leg, a)[1] <= off_tol
                        and _off_line(leg, b)[1] <= off_tol):
                    break
            else:
                legs.append(_Leg(origin=a, unit=unit))
    return legs


def _leg_intervals(leg: _Leg, comps: list[Component],
                   off_tol: float, gap_tol: float) -> list[tuple[float, float]]:
    """Contiguous stretches of the leg line that carry material.

    A component contributes when at least two of its points sit on the line:
    that is true of pipes (both ends), elbows (the end on this line plus the
    corner, which is exactly how coverage reaches past the weld to the ell
    centre), tees on their run, caps, valves and flanges. Two separate runs
    that happen to be collinear -- a hairpin returning on its own axis --
    stay separate intervals, so nothing is dimensioned across thin air.
    """
    spans: list[tuple[float, float]] = []
    for comp in comps:
        ts = [t for t, off in (_off_line(leg, p.xyz) for p in comp.all_points())
              if off <= off_tol]
        if len(ts) >= 2:
            spans.append((min(ts), max(ts)))
    if not spans:
        return []
    spans.sort()
    merged = [spans[0]]
    for lo, hi in spans[1:]:
        if lo <= merged[-1][1] + gap_tol:
            merged[-1] = (merged[-1][0], max(merged[-1][1], hi))
        else:
            merged.append((lo, hi))
    return merged


# 变径两端地标：用户定稿「同心变径体长尺寸直接加入原尺寸链，与普通管段档
# 无区别」——密集链消隐时不得被近旁 rank-0 中心（ELL CENTER / BRANCH CL）
# 顶替或吞并，否则 RED LG/RED SM 从链上消失、体长档整档丢失。
_REDUCER_LANDMARK_NAMES = ("RED LG", "RED SM")
# 重合投影判等（mm）：变径端与其它地标在腿上垂足同点时不另起零长档。
_COINCIDENT_EPS = 1e-3


def _thin_by_rank(chain: list[tuple[float, _Landmark]],
                  min_span: float) -> list[tuple[float, _Landmark]]:
    """Collapse crowded landmarks into the better-ranked one beside them.

    This is what makes centres win: a pipe end or open stub sitting within
    an unreadable distance of an ell centre is absorbed by it instead of
    stealing the dimension or breaking the chain.

    Two landmarks of the *same* rank are both kept however close they sit.
    Back-to-back elbows a bore apart are a real 45-degree offset and the
    fitter needs the number; suppressing one of them because the pair is
    under 1% of the model diagonal was how ell centres went missing on long
    lines. Short spans are legible anyway on a not-to-scale sheet, where the
    warp stretches every visible run to at least ``nts_min_mm``.

    Reducer ends (RED LG / RED SM) are never thinned out: the body length is
    a chain span like any pipe segment (用户定稿), so a nearby stronger
    centre keeps the reducer end beside it instead of displacing it.
    """
    kept: list[tuple[float, _Landmark]] = []
    for t, lm in chain:
        if kept and t - kept[-1][0] < min_span:
            dt = t - kept[-1][0]
            prev = kept[-1][1]
            reducer = lm.name in _REDUCER_LANDMARK_NAMES
            if lm.rank < prev.rank:
                if (prev.name in _REDUCER_LANDMARK_NAMES
                        and dt > _COINCIDENT_EPS):
                    kept.append((t, lm))    # keep the reducer end beside it
                else:
                    kept[-1] = (t, lm)      # a centre displaces a lesser landmark
            elif lm.rank == prev.rank or (reducer and dt > _COINCIDENT_EPS):
                kept.append((t, lm))        # peers / reducer ends are real fittings
            continue
        kept.append((t, lm))
    return kept


def infer_dimensions(doc: PcfDocument,
                     extra_ends: list[Vec3] | None = None) -> list[Dimension]:
    """Dimension every straight run between consecutive landmarks.

    ``extra_ends``：渲染侧指定的链端补桩点（NTS 分页接图点），按
    LINE END 地标注入——见 _collect_landmarks 尾部分页接缝说明。
    """
    comps = doc.real_components()
    grp_tol = geometry.model_tolerance(doc)
    # 连通图建一次：传入 _collect_landmarks 复用 + 下方连通组门共用
    # （原先同参重建两遍：这里一遍 + _collect_landmarks 里一遍）
    grp_graph = geometry.ConnectivityGraph(comps, grp_tol)
    landmarks = _collect_landmarks(doc, extra_ends, grp_graph)
    if len(landmarks) < 2:
        return []

    pts = [p.xyz for c in comps for p in c.all_points()]
    box = geometry.bounding_box(pts)
    diag = geometry.dist(box[0], box[1]) if box else 1.0
    min_span = diag * _MIN_DIM_FRACTION
    tol = geometry.model_tolerance(doc)
    off_tol = max(diag * 0.002, tol)

    dims: list[Dimension] = []
    seen: set[str] = set()

    # 偏心变径体长归 _reducer_body_dimensions 的轴向独立档（用户定稿：
    # 偏心跟大端轴线、轴向值）。链走查在偏心量小于 off_tol 时两端腿在容
    # 差内合并、两端 landmark 的垂足会被配上链档——垂足落在大端还是小
    # 端腿取决于腿合并顺序，与独立档 big→far 端点不重合、id 去不上，
    # 同一变径标两次（39003 的两个 140）。链上成对跳过，偏心一律走独立档。
    ecc_ends: set[frozenset] = set()
    # (small, big, name_sm, name_lg)：链配对的偏心分档屏障用（见链走查）
    ecc_pairs: list[tuple[Vec3, Vec3, str, str]] = []
    for comp in comps:
        if classify(comp.type, comp.skey) != "REDUCER" \
                or not reducer_is_eccentric(comp.type, comp.skey):
            continue
        ends = _reducer_ends(comp)
        if len(ends) >= 2:
            ecc_ends.add(frozenset(
                tuple(round(v, 3) for v in e[0]) for e in ends))
            ecc_pairs.append(
                (ends[1][0], ends[0][0], ends[1][1], ends[0][1]))

    legs = _collect_legs(comps, off_tol)
    # 连通组门：尺寸档不跨接图断口配对。两段接同一图号（同图双支线或
    # 合并出图）时两条线的管端都停在同一个外部接点附近、常共线甚至区间
    # 重叠，腿区间合并后 landmark 链会把一段的元件配到另一段——跨过接
    # 图区画出错误档（数值是世界距离，图面却是两条分开摆放的线）。配
    # 对双方最近所属件必须在同一连通组；同管线被建模间隙拆开的组也一
    # 并拦下——跨断口/跨 spool 本就不该出尺寸。分组只按接点重合连边
    # （链式走链同口径）：ConnectivityGraph._on_axis 的骑挂边（中心落在
    # 管轴上即算连通，为支管台/支座挂标签用）不能用作材料连通——合并
    # 出图时邻线的弯头中心同样会落在对方管轴上，用它分组两条线并成一
    # 组、门即失效。
    cp_pts = [[p.xyz for p in c.connection_points()] for c in comps]
    strict: dict[int, set[int]] = {i: set() for i in range(len(comps))}
    for i, js in grp_graph.adjacency.items():
        for j in js:
            if j <= i or j in strict[i]:
                continue
            if any(geometry.dist(a, b) <= grp_tol
                   for a in cp_pts[i] for b in cp_pts[j]):
                strict[i].add(j)
                strict[j].add(i)
    comp_group: dict[int, int] = {}
    gi = 0
    for seed in range(len(comps)):
        if seed in comp_group:
            continue
        comp_group[seed] = gi
        frontier = [seed]
        while frontier:
            cur = frontier.pop()
            for nxt in strict[cur]:
                if nxt not in comp_group:
                    comp_group[nxt] = gi
                    frontier.append(nxt)
        gi += 1
    # 骑挂并组：流路挂件类（支管台/仪表——挂点即流路接口，材料经它续走）
    # 的挂点落在某根直管轴上时并入该管所在组（与 ConnectivityGraph._on_axis
    # 同款接触判定，但骑挂方限定流路挂件）。管架（SUPPORT）不算：共管廊
    # 双管的支架点会同时落在两条邻线管轴上，并组会把两条独立管线熔成一
    # 组、门失效；弯头/阀等走管件落在他线管轴上同样只是共走廊巧合。
    _attach_cls = {"OLET", "INSTRUMENT", "MISC"}

    def _axis_attach(rider: int, host: int) -> bool:
        if classify(comps[host].type, comps[host].skey) != "PIPE":
            return False
        eps = comps[host].end_points
        if len(eps) < 2:
            return False
        attach = (list(comps[rider].centre_points)
                  or list(comps[rider].co_ords)
                  or comps[rider].connection_points())
        return any(
            geometry.point_segment_distance(p.xyz, eps[0].xyz, eps[1].xyz)
            <= grp_tol for p in attach)

    for i, js in grp_graph.adjacency.items():
        if classify(comps[i].type, comps[i].skey) not in _attach_cls:
            continue
        for j in js:
            if j in strict[i]:
                continue
            if _axis_attach(i, j):
                gi_r, gi_h = comp_group[i], comp_group[j]
                if gi_r != gi_h:
                    for k, g in comp_group.items():
                        if g == gi_r:
                            comp_group[k] = gi_h
    # 含管组：组内出现直管即视为独立管线（材料实体）。骑挂件组（支座/
    # 仪表/无支管的管口件——只有点件没有管段）跟谁的档都不构成"跨线"，
    # 照常配对；只有"含管组 ↔ 含管组"的跨组配对才拦——那要么是两段接
    # 同一外部图号的两条线，要么是被建模间隙拆开的断口/spool 边界。
    group_has_pipe: dict[int, bool] = {}
    for idx, comp in enumerate(comps):
        g = comp_group[idx]
        if group_has_pipe.get(g):
            continue
        if classify(comp.type, comp.skey) == "PIPE":
            group_has_pipe[g] = True
    lmk_group: dict[int, int] = {}

    def _group_of(lm: _Landmark) -> int:
        gid = lmk_group.get(id(lm))
        if gid is None:
            best_d, gid = None, -1
            for idx, comp in enumerate(comps):
                for p in comp.all_points():
                    d = geometry.dist(lm.point, p.xyz)
                    if best_d is None or d < best_d:
                        best_d, gid = d, comp_group[idx]
            lmk_group[id(lm)] = gid
        return gid

    # 变径端地标只在变径本体所在直线上入链：同心变径两端面同轴，弦向即
    # 主管轴；弯头拐角旁 9mm 的变径端按 off_tol 会落进拐角另一臂的腿
    # （垂距 2.7mm < off_tol 16mm），在那条腿上多配出一条投影假档
    # （DWC-35063 两条 ELL CENTER→RED LG：8.76 横档 vs 9.16 真档）。
    # 非平行腿不认同心变径端。
    red_axis: dict[int, tuple[bool, Vec3]] = {}
    for comp in comps:
        if classify(comp.type, comp.skey) != "REDUCER":
            continue
        ends = _reducer_ends(comp)
        if len(ends) < 2:
            continue
        big, small = ends[0][0], ends[1][0]
        delta = geometry.sub(big, small)
        if geometry.length(delta) <= _COINCIDENT_EPS:
            continue
        chord = geometry.normalize(delta)
        ecc = reducer_is_eccentric(comp.type, comp.skey)
        for end in (big, small):
            for lm in landmarks:
                if lm.name in _REDUCER_LANDMARK_NAMES \
                        and geometry.dist(lm.point, end) <= tol * 4:
                    red_axis[id(lm)] = (ecc, chord)

    for leg in legs:
        on_leg = []
        for lm in landmarks:
            t, off = _off_line(leg, lm.point)
            if off > off_tol:
                continue
            info = red_axis.get(id(lm))
            if info is not None and not info[0] \
                    and abs(geometry.dot(leg.unit, info[1])) < 0.9999:
                continue
            on_leg.append((t, lm))
        if len(on_leg) < 2:
            continue
        on_leg.sort(key=lambda item: item[0])

        for lo, hi in _leg_intervals(leg, comps, off_tol, off_tol * 4):
            if hi - lo < min_span:
                continue
            window = [(t, lm) for t, lm in on_leg
                      if lo - off_tol <= t <= hi + off_tol]
            chain = _thin_by_rank(window, min_span)
            # 偏心分档屏障：off_tol 随文档对角线走，偏心量小于它时大小端
            # 两腿合并成一条（origin 在哪侧取决于组件序），链会把小端直接
            # 配到大端侧 landmark、档跨过变径本体，本体独立档两头接不上链
            # （PSV12012：RED SM 直配 ELL CENTER 出 152 跨档，变径 76 悬
            # 在链外）。在变径两端垂足处切开子链：跨切点的对不配；被近旁
            # rank 顶替掉的一端（RED LG 距邻中心 76.2 < min_span 340，同
            # WT-32054）补注入子链端部——链走到变径处分档、标注保持连续。
            # 两腿本就分立（偏心 > off_tol）时另一端垂距超界、无切点，链
            # 在两端面自然止档，屏障不生效。
            cuts = []
            for small, big, name_sm, name_lg in ecc_pairs:
                ts, off_s = _off_line(leg, small)
                tb, off_b = _off_line(leg, big)
                if off_s <= off_tol and off_b <= off_tol:
                    cuts.append((ts, tb, small, big, name_sm, name_lg))
            subs: list[list[tuple[float, _Landmark]]] = [chain]
            for ts, tb, small, big, name_sm, name_lg in cuts:
                nxt: list[list[tuple[float, _Landmark]]] = []
                for sub in subs:
                    left = [x for x in sub if x[0] <= ts]
                    right = [x for x in sub if x[0] >= tb]
                    if left:
                        if abs(left[-1][0] - ts) > off_tol:
                            left.append(
                                (ts, _Landmark(small, name_sm, RANK_FACE)))
                        nxt.append(left)
                    if right:
                        if abs(right[0][0] - tb) > off_tol:
                            right.insert(
                                0, (tb, _Landmark(big, name_lg, RANK_FACE)))
                        nxt.append(right)
                subs = nxt
            # 跨本体区间的对不配：ts>tb（小端垂足在大端垂足下游）时
            # left/right 区间重叠，切分防不住「从大端垂足一路配过本体、
            # 接上端面外的邻档」（15077：RED LG 直配法兰垫片面 93.5，
            # 叠在 89 本体档上）。放行 {t1,t2}=={lo,hi}——那正是量本体
            # 两垂足的注入档，与本体独立档同 id 去重、链靠它保持连续。
            body_spans = [(min(ts, tb), max(ts, tb)) for ts, tb, *_ in cuts]
            for sub in subs:
                for (_t1, lm1), (_t2, lm2) in zip(sub, sub[1:]):
                    if any(_t1 < hi and _t2 > lo and {_t1, _t2} != {lo, hi}
                           for lo, hi in body_spans):
                        continue
                    if frozenset((tuple(round(v, 3) for v in lm1.point),
                                  tuple(round(v, 3) for v in lm2.point))) in ecc_ends:
                        continue
                    g1, g2 = _group_of(lm1), _group_of(lm2)
                    if g1 != g2 and group_has_pipe.get(g1) \
                            and group_has_pipe.get(g2):
                        continue
                    # 同轴化：端点取 leg 轴线上的垂足。偏心变径端点带横向偏心
                    # （小端中心线平移了半圈壁厚差），直接配对会让尺寸线倾斜、
                    # 渲染端多出 offset 盒——链式尺寸量的是沿线距离，端点应落在线上。
                    p1 = geometry.add(leg.origin, geometry.scale(leg.unit, _t1))
                    p2 = geometry.add(leg.origin, geometry.scale(leg.unit, _t2))
                    dim_id = _dim_id(p1, p2)
                    if dim_id in seen:
                        continue
                    seen.add(dim_id)
                    dims.append(Dimension(
                        id=dim_id, kind="auto",
                        p_from=p1, p_to=p2,
                        landmark_from=lm1.name, landmark_to=lm2.name,
                    ))

    dims.extend(_reducer_body_dimensions(
        comps, legs, dims, off_tol, geometry.model_tolerance(doc)))
    dims.extend(_overall_dimensions(comps, landmarks, dims, off_tol, min_span))
    return dims


def _reducer_body_dimensions(comps: list[Component], legs: list[_Leg],
                             dims: list[Dimension],
                             off_tol: float, tol: float) -> list[Dimension]:
    """Face-to-face body length of reducers the chain walk did not dimension.

    用户定稿：变径体长是链上的一档——链走到变径处分档、标注保持连续。
    同心变径两端在同一条 leg 上，链配出 RED LG→RED SM 链档，这里按端点
    近邻去重自然跳过；链走查整腿跳过（腿材料区间 < min_span）或没有 leg
    （短接管不足 off_tol 不成 leg）时由本函数兜底，体长档不缺席。
    偏心变径（用户定稿 2026-12：跟 ISOGEN 惯例锚小端轴线、轴向值）链上
    成对跳过（ecc_ends），同样由本函数兜底。

    对侧边界件副本（CONTINUATION / MATERIAL-LIST EXCLUDE，画虚线示意）
    不计尺寸，跳过。

    The dimension is **axial**: from the small face to the large face
    *projected onto the small end's axis*, the number a fitter measures. The
    diagonal between the faces is neither. For an eccentric reducer the run
    direction comes from a leg through either end that is not the reducer's
    own chord -- the adjacent pipe axis, never the slanted line the
    eccentric offset would draw; a concentric reducer's faces are coaxial,
    so the chord itself is the axis.

    No ``off_tol`` / ``min_span`` floor: a reducer body is short by nature
    (50~130mm) and would fail them on any sheet of a decent size. Only a
    degenerate (near-zero) chord or axial projection is skipped. The
    renderer still declines to draw a callout it has no room for, and says so.
    """
    out: list[Dimension] = []
    seen = {d.id for d in dims}
    near_eps = max(tol * 4, _COINCIDENT_EPS)

    def already_dimensioned(small: Vec3, big: Vec3) -> bool:
        """链档已量过这两端面（端点取腿上垂足，与原始端面有微差，按近邻判）。"""
        for d in dims + out:
            a, b = d.p_from, d.p_to
            if ((geometry.dist(a, small) <= near_eps
                 and geometry.dist(b, big) <= near_eps)
                    or (geometry.dist(a, big) <= near_eps
                        and geometry.dist(b, small) <= near_eps)):
                return True
        return False

    for comp in comps:
        if classify(comp.type, comp.skey) != "REDUCER":
            continue
        if comp.is_continuation_copy() or comp.material_excluded():
            continue
        ends = _reducer_ends(comp)
        if len(ends) < 2:
            continue
        big, small = ends[0][0], ends[1][0]
        delta = geometry.sub(big, small)
        if geometry.length(delta) <= near_eps:
            continue
        chord = geometry.normalize(delta)
        eccentric = reducer_is_eccentric(comp.type, comp.skey)
        if eccentric:
            # 轴向取邻接管段：小端优先（ISOGEN 锚小端轴），无则取大端（客侧
            # 副本变径小端悬空，而两侧中心线平行，大端管段同样给出主管轴）；
            # 大偏心两腿至少一端有管。绝不沿斜弦标注：那不是同轴尺寸。
            axis = chord
            for want in (small, big):
                hit = next((leg.unit for leg in legs
                            if _off_line(leg, want)[1] <= off_tol
                            and abs(geometry.dot(leg.unit, chord)) < 0.9999),
                           None)
                if hit is not None:
                    axis = hit
                    break
        else:
            # 同心变径两端面同轴，弦向即轴向（不能找垂向邻管 leg：斜管上的
            # 同心变径会误取横穿 leg，投出错误的横向尺寸）。
            axis = chord
        axial = geometry.dot(delta, axis)
        if abs(axial) <= near_eps:
            continue
        far = geometry.add(small, geometry.scale(axis, axial))
        if already_dimensioned(small, far):
            continue
        dim_id = _dim_id(small, far)
        if dim_id in seen:
            continue
        seen.add(dim_id)
        out.append(Dimension(
            id=dim_id, kind="auto", p_from=small, p_to=far,
            landmark_from="RED SM", landmark_to="RED LG",
            coaxial=eccentric,
        ))
    return out


def _overall_dimensions(comps: list[Component], landmarks: list[_Landmark],
                        dims: list[Dimension], off_tol: float,
                        min_span: float) -> list[Dimension]:
    """Overall extent of each spool the leg walk could not dimension.

    Landmarks are chained along a leg (a straight line); an eccentric between two
    flanges puts the faces on parallel centrelines, so the group gets its two
    furthest landmarks dimensioned (the renderer shows a non-axis-aligned pair as
    a dashed offset box: overall length *and* offset). Runs per connected group,
    never across disjoint spools; a ship-loose item with <2 landmarks gets nothing.
    """
    graph = geometry.ConnectivityGraph(comps, off_tol)
    out: list[Dimension] = []
    seen = {d.id for d in dims}
    for group in graph.connected_sets():
        pts = [p.xyz for idx in group for p in comps[idx].all_points()]
        if not pts:
            continue
        box = geometry.bounding_box(pts)
        # Landmarks belonging to this group: those inside its own extent.
        lo, hi = box
        mine = [lm for lm in landmarks
                if all(lo[i] - off_tol <= lm.point[i] <= hi[i] + off_tol
                       for i in range(3))]
        if len(mine) < 2:
            continue
        if _group_is_dimensioned(dims, mine):
            continue
        a, b = max(
            ((p, q) for i, p in enumerate(mine) for q in mine[i + 1:]),
            key=lambda pair: geometry.dist(pair[0].point, pair[1].point),
            default=(None, None),
        )
        if a is None or geometry.dist(a.point, b.point) < min_span:
            continue
        p_from, p_to = a.point, b.point
        # 组内含偏心变径时按同轴处理：最远两点各落在变径一侧中心线上，横向
        # 差是偏心量（半圈壁厚差）而非布局尺寸。沿变径主管轴投影掉横向分量，
        # 渲染端才不会把总长拆成带偏心腿的 offset 盒（尺寸线倾斜）。
        for idx in group:
            c = comps[idx]
            if (classify(c.type, c.skey) != "REDUCER"
                    or not reducer_is_eccentric(c.type, c.skey)
                    or len(c.end_points) < 2):
                continue
            d3 = geometry.sub(c.end_points[1].xyz, c.end_points[0].xyz)
            k = max(range(3), key=lambda i: abs(d3[i]))
            if abs(d3[k]) > 1e-9:
                axis = tuple(1.0 if i == k else 0.0 for i in range(3))
                axial = geometry.dot(geometry.sub(p_to, p_from), axis)
                p_to = geometry.add(p_from, geometry.scale(axis, axial))
            break
        dim_id = _dim_id(p_from, p_to)
        if dim_id in seen:
            continue
        seen.add(dim_id)
        out.append(Dimension(
            id=dim_id, kind="auto",
            p_from=p_from, p_to=p_to,
            landmark_from=a.name, landmark_to=b.name,
            coaxial=True,
        ))
    return out


# 链档端点（leg 垂足）与地标原始点的最大允许配对差（mm）：垂足投影在小角
# 度腿轴上的偏移可到 ~0.01mm（2105-PL-12151 第一页分页切管后 ELL CENTER
# 垂足差 0.0105mm，round(3)=0.001mm 失配 → 多出 overall 档、被斜管整段盒
# 并组把盒端点从弯头拉到管口）。真实不同地标间距远大于此值。
_ENDPOINT_MATCH_TOL = 0.1


def _group_is_dimensioned(dims: list[Dimension],
                          mine: list[_Landmark]) -> bool:
    """True when some dimension already runs between two of these landmarks.

    端点按小容差（_ENDPOINT_MATCH_TOL）点到点配对，不用 round(3) 精确集合：
    链档端点是 leg 垂足重投影点，与地标原始坐标可差 ~0.01mm（超出 1μm），
    精确匹配失配会触发与链档物理重复的 overall 总长档（用户定稿
    2026-12-18：同构两图口径必须一致，都不标）。"""
    tol = _ENDPOINT_MATCH_TOL
    for d in dims:
        hit_from = hit_to = False
        for lm in mine:
            if (not hit_from and all(abs(d.p_from[i] - lm.point[i]) <= tol
                                     for i in range(3))):
                hit_from = True
            if (not hit_to and all(abs(d.p_to[i] - lm.point[i]) <= tol
                                   for i in range(3))):
                hit_to = True
        if hit_from and hit_to:
            return True
    return False


# ---------------------------------------------------------------------------
# Sidecar persistence


def sidecar_path(pdf_path: str | Path) -> Path:
    """Path of the <stem>.dims.json sidecar next to a rendered PDF."""
    # Build the name by hand rather than with_suffix(): line numbers/spool ids
    # put dots inside the stem, and with_suffix would replace everything after
    # the *first* dot -- collapsing every sheet onto one "12.dims.json".
    pdf_path = Path(pdf_path)
    return pdf_path.with_name(pdf_path.stem + ".dims.json") \
        if pdf_path.suffix == ".pdf" else Path(str(pdf_path) + ".dims.json")


def load_sidecar(path: str | Path) -> tuple[list[dict], str | None]:
    """读 sidecar JSON → (entries, 错误消息)。文件不存在返回 ([], None)；
    损坏（非法 JSON/IO 错误）返回 ([], 错误文案)——sidecar 坏了按无人工
    标注处理并出告警，不能炸掉整张图。"""
    path = Path(path)
    if not path.is_file():
        return [], None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        dims = data.get("dimensions", [])
    except (OSError, ValueError) as e:
        return [], (f"尺寸标注 sidecar 读取失败，本次按无人工标注处理: "
                    f"{path.name}: {e}")
    if not isinstance(dims, list):
        return [], (f"尺寸标注 sidecar 格式异常（dimensions 不是列表），"
                    f"本次按无人工标注处理: {path.name}")
    return dims, None


def merge_with_sidecar(inferred: list[Dimension],
                       sidecar_entries: list[dict],
                       ) -> tuple[list[Dimension], list[str]]:
    """Apply user edits from the sidecar onto freshly inferred dimensions.

    返回 (尺寸表, 告警列表)：单条记录字段级错误（缺 from/to、offset 非数
    字）跳过该条并收集告警，不让一条坏记录炸掉整张图。"""
    by_id = {d.id: d for d in inferred}
    out = list(inferred)
    warns: list[str] = []
    for entry in sidecar_entries:
        entry_id = entry.get("id", "")
        try:
            if entry.get("kind") == "manual":
                p_from = tuple(entry["from"])
                p_to = tuple(entry["to"])
                out.append(Dimension(
                    id=entry_id or _dim_id(p_from, p_to),
                    kind="manual",
                    p_from=p_from, p_to=p_to,
                    landmark_from=entry.get("landmark_from", "MANUAL"),
                    landmark_to=entry.get("landmark_to", "MANUAL"),
                    text=entry.get("text"),
                    offset_mm=float(entry.get("offset_mm", DEFAULT_OFFSET_MM)),
                    suppressed=bool(entry.get("suppressed", False)),
                ))
                continue
            target = by_id.get(entry_id)
            if target is None:
                continue
            if "suppressed" in entry:
                target.suppressed = bool(entry["suppressed"])
            if entry.get("text"):
                target.text = entry["text"]
            if "offset_mm" in entry:
                target.offset_mm = float(entry["offset_mm"])
        except (KeyError, TypeError, ValueError) as e:
            warns.append(f"尺寸标注 sidecar 记录无效，已跳过: "
                         f"{entry_id or '(无 id)'}: {e}")
    return out, warns


def write_sidecar(path: str | Path, dims: list[Dimension], units_coords: str) -> Path:
    """Write the dimension sidecar JSON and return its path."""
    path = Path(path)
    payload = {
        "comment": (
            "Dimensional callouts for the matching PDF. Edit and re-render: "
            "set suppressed=true to hide an auto dimension, set text to "
            "override the printed value, adjust offset_mm to move the line, "
            "or append kind=manual entries with from/to [x,y,z] in the PCF's "
            "native coordinates."
        ),
        "units_coords": units_coords,
        "dimensions": [
            {
                "id": d.id,
                "kind": d.kind,
                "from": list(d.p_from),
                "to": list(d.p_to),
                "landmark_from": d.landmark_from,
                "landmark_to": d.landmark_to,
                "value": d.computed_text(units_coords),
                "text": d.text,
                "offset_mm": d.offset_mm,
                "suppressed": d.suppressed,
            }
            for d in dims
        ],
    }
    path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return path

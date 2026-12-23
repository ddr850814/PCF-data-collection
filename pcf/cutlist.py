"""Deterministic pipe cut-length calculation.

Cut lengths come straight from END-POINT distance arithmetic -- no
inference. The rules, in order:

1. ``CUT-PIECE-LENGTH`` on the component wins outright (explicit override).
2. Otherwise length = |EP1 - EP2| in native units.
3. ``CUT-PIECE-ALLOWANCE EP1|EP2 <v>`` records are added per end.
4. An optional uniform ``extra_gap`` per welded end can be subtracted for
   dialects that model welds as zero-length records (classic Isogen); in the
   dominant Revit dialect the root gap is already modelled as a short "gap
   coupling" between the pipe ends, so the geometric length is already the
   cut length. Adjacent weld gaps found at each end are reported either way
   so nothing is silent.

Each cut piece also reports what sits at each end (description + connection)
and any set-on branches landing along the pipe (position from end 1,
bore, direction) so a fitter can lay out the piece without the drawing.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field, replace

from . import geometry
from .model import Component, PcfDocument, Point
from .skeys import classify
from .units import coord_to_inch_factor, format_bore, format_length
from .welds import _is_gap_coupling


@dataclass
class EndInfo:
    """What sits at one end of a pipe: connection, neighbour, weld gap."""
    connection: str | None          # PL/BW/SW/FL/... from the END-POINT record
    adjacent: str | None            # description of what the pipe joins
    adjacent_type: str | None
    weld_gap: float | None          # native units; gap modelled at this end


@dataclass
class BranchInfo:
    """A set-on branch landing along a cut pipe."""
    description: str | None
    bore: float | None
    nps: str
    distance_from_end1: float       # native units, along the pipe axis
    direction: str                  # compass/elevation direction of the branch


@dataclass
class CutPiece:
    """One fabrication piece: geometry, cut length, end and branch info."""
    label: str                      # e.g. "5A" = item-code 5, longest piece
    item_code: str | None
    description: str | None
    pipeline: str
    spool: str | None
    nps: str
    bore: float | None
    end1: Point
    end2: Point
    raw_length: float               # native units; 弯制合并件 = 直段长 + 弯段弧长
    cut_length: float               # native units, after overrides/allowances
    length_source: str              # geometry | cut-piece-length | allowance
    direction: str
    end1_info: EndInfo | None = None
    end2_info: EndInfo | None = None
    branches: list[BranchInfo] = field(default_factory=list)
    uci: str | None = None
    sheet: str = ""      # 分页页号（"p1"；单页输出为空）
    comp_index: int | None = None   # position in doc.real_components(), for
    #                                 matching a pipe back to its drawn symbol

    def cut_length_text(self, units_coords: str) -> str:
        return format_length(self.cut_length, units_coords)


def _end_info(
    pipe: Component,
    end: Point,
    comps: list[Component],
    graph: geometry.ConnectivityGraph,
    pipe_idx: int,
    tolerance: float,
    inch_factor: float,
) -> EndInfo:
    """Connection, real neighbour and modelled weld gap at one pipe end."""
    adjacent = None
    adjacent_type = None
    weld_gap = None
    # Walk through any weld/gap-coupling at this end to the real neighbour.
    for other_idx in sorted(graph.neighbours(pipe_idx)):
        other = comps[other_idx]
        touching = any(end.distance_to(op) <= tolerance for op in other.connection_points())
        if not touching:
            continue
        if classify(other.type, other.skey) == "WELD":
            eps = other.end_points
            if len(eps) >= 2:
                gap = eps[0].distance_to(eps[1])
                weld_gap = gap if gap > 1e-9 else 0.0
            else:
                weld_gap = 0.0
            continue
        if _is_gap_coupling(other, inch_factor):
            eps = other.end_points
            weld_gap = eps[0].distance_to(eps[1])
            continue
        if adjacent is None:
            adjacent = other.description or other.type
            adjacent_type = other.type
    return EndInfo(
        connection=end.connection_type,
        adjacent=adjacent,
        adjacent_type=adjacent_type,
        weld_gap=weld_gap,
    )


def _branches_on(
    pipe: Component, comps: list[Component], units_bore: str, tolerance: float
) -> list[BranchInfo]:
    """Set-on olet branches landing on this pipe, sorted from end 1."""
    eps = pipe.end_points
    if len(eps) < 2:
        return []
    a, b = eps[0].xyz, eps[1].xyz
    axis = geometry.sub(b, a)
    axis_len = geometry.length(axis)
    if axis_len < 1e-9:
        return []
    unit = geometry.normalize(axis)

    out: list[BranchInfo] = []
    for comp in comps:
        if classify(comp.type, comp.skey) != "OLET" or not comp.centre_points:
            continue
        centre = comp.centre_points[0].xyz
        t = geometry.dot(geometry.sub(centre, a), unit)
        if t < -tolerance or t > axis_len + tolerance:
            continue
        on_axis = geometry.add(a, geometry.scale(unit, t))
        if geometry.dist(on_axis, centre) > tolerance * 4:
            continue
        branch_pt = comp.branch1_points[0] if comp.branch1_points else None
        direction = "NONE"
        bore = comp.bore
        if branch_pt is not None:
            direction = geometry.direction_name(geometry.sub(branch_pt.xyz, centre))
            bore = branch_pt.bore if branch_pt.bore is not None else bore
        out.append(BranchInfo(
            description=comp.description,
            bore=bore,
            nps=format_bore(bore, units_bore) if bore is not None else "?",
            distance_from_end1=max(t, 0.0),
            direction=direction,
        ))
    out.sort(key=lambda item: item.distance_from_end1)
    return out


def bend_arc_len(comp: Component) -> float:
    """弯段弧长（原生单位）：R·θ。END-POINT=切点、CENTRE-POINT=圆心、
    ANGLE 属性=角度×100（"9000"→90°）。缺角度回退弦长反解圆心角，
    缺圆心/半径回退弦长。"""
    eps = comp.end_points
    if len(eps) < 2:
        return 0.0
    ctr = comp.centre_points
    radius = ctr[0].distance_to(eps[0]) if ctr else None
    try:
        angle = float((comp.get("ANGLE") or "").split()[0]) / 100.0
    except (ValueError, IndexError, AttributeError):
        angle = None
    if radius and radius > 1e-9:
        if angle:
            return radius * math.radians(angle)
        chord = eps[0].distance_to(eps[1])
        if chord <= 2 * radius:
            return radius * 2.0 * math.asin(chord / (2.0 * radius))
    return eps[0].distance_to(eps[1])


class _UnionFind:
    """Union-find over component indices for merging bent-tube groups."""
    def __init__(self, n: int) -> None:
        self.parent = list(range(n))

    def find(self, x: int) -> int:
        while self.parent[x] != x:
            self.parent[x] = self.parent[self.parent[x]]
            x = self.parent[x]
        return x

    def union(self, a: int, b: int) -> None:
        ra, rb = self.find(a), self.find(b)
        if ra != rb:
            self.parent[rb] = ra


def _merge_bent_piece(
    members: list[int],
    bends: list[int],
    comps: list[Component],
    pipeline: str,
    graph: geometry.ConnectivityGraph,
    doc: PcfDocument,
    tolerance: float,
    inch_factor: float,
) -> CutPiece | None:
    """把同一根弯制整管的直段与弯段合成一件下料（CutPiece）。

    组内成员按端点吸附连成一条链后从头走到尾（允许两弯段切点直连、
    链端落在弯段上），raw_length = Σ直段弦长 + Σ弯段弧长；CUT-PIECE-LENGTH
    整根值优先（各记录共享同一值，取一次即可，逐记录累加会重复计料）。
    不是单链（分叉/闭环/脱节）返回 None，调用方回退逐记录出件。
    """
    group = [*members, *bends]
    eps = {i: comps[i].end_points for i in group}
    if any(len(e) < 2 for e in eps.values()) \
            or any(eps[i][0].distance_to(eps[i][1]) <= tolerance for i in group):
        return None  # 端点不全或零长退化件：不硬并

    def near(p: Point, q: Point) -> bool:
        return p.distance_to(q) <= tolerance

    # 端点吸附成节点：同坐标的组内端点归同一节点，节点度=所挂端点数。
    # 单链判定：全部节点度≤2 且恰好两个度 1（链的两端）。
    end_node: dict[tuple[int, int], int] = {}
    nodes: list[list[tuple[int, int]]] = []
    for i in group:
        for k, p in enumerate(eps[i]):
            nid = next((n for n, occ in enumerate(nodes)
                        if near(p, eps[occ[0][0]][occ[0][1]])), None)
            if nid is None:
                nid = len(nodes)
                nodes.append([])
            nodes[nid].append((i, k))
            end_node[(i, k)] = nid
    ends = [n for n, occ in enumerate(nodes) if len(occ) == 1]
    if any(len(occ) > 2 for occ in nodes) or len(ends) != 2:
        return None

    chain: list[tuple[int, Point, Point]] = []
    used: set[int] = set()
    nid = ends[0]
    while True:
        i, k = next(o for o in nodes[nid] if o[0] not in used)
        used.add(i)
        chain.append((i, eps[i][k], eps[i][1 - k]))
        far = end_node[(i, 1 - k)]
        if len(nodes[far]) == 1:
            break  # 到达另一链端
        nid = far
    if used != set(group):
        return None  # 走完仍有成员没挂上（脱节的第二条链）：不硬并

    member_set = set(members)
    raw_length = 0.0
    branches: list[BranchInfo] = []
    for i, frm, to in chain:
        if i in member_set:
            # 分支位置从链方向上的近端量起，换算到整管自由端 1
            base = frm.distance_to(comps[i].end_points[0])
            for br in _branches_on(comps[i], comps, doc.units_bore, tolerance):
                branches.append(replace(
                    br, distance_from_end1=raw_length + base + br.distance_from_end1))
            raw_length += frm.distance_to(to)
        else:
            raw_length += bend_arc_len(comps[i])
    branches.sort(key=lambda br: br.distance_from_end1)

    length_source = "geometry"
    cut_length = raw_length
    # 整根下料长：任一记录的 CUT-PIECE-LENGTH（同 UCI 各记录共享同一值）
    for i in (*members, *bends):
        override = comps[i].get("CUT-PIECE-LENGTH")
        if override is not None:
            try:
                cut_length = float(override.split()[0])
                length_source = "cut-piece-length"
                break
            except (ValueError, IndexError):
                pass
    if length_source == "geometry":
        added = False
        for i in group:
            for allowance in comps[i].get_all("CUT-PIECE-ALLOWANCE"):
                tokens = allowance.split()
                if len(tokens) >= 2:
                    try:
                        cut_length += float(tokens[1])
                        added = True
                    except ValueError:
                        pass
        if added:
            length_source = "allowance"

    first_i, last_i = chain[0][0], chain[-1][0]
    info1 = _end_info(comps[first_i], chain[0][1], comps, graph, first_i,
                      tolerance, inch_factor)
    info2 = _end_info(comps[last_i], chain[-1][2], comps, graph, last_i,
                      tolerance, inch_factor)

    # 方向/锚定记录取最长成员（弯制件整体方向无意义，锚在图上最长一段）
    longest = max(group, key=lambda i: eps[i][0].distance_to(eps[i][1]))
    lcomp = comps[longest]
    bore = chain[0][1].bore if chain[0][1].bore is not None else lcomp.bore
    return CutPiece(
        label="",
        item_code=lcomp.item_code,
        description=lcomp.description,
        pipeline=pipeline,
        spool=lcomp.get("SPOOL-IDENTIFIER"),
        nps=format_bore(bore, doc.units_bore) if bore is not None else "?",
        bore=bore,
        end1=chain[0][1],
        end2=chain[-1][2],
        raw_length=raw_length,
        cut_length=cut_length,
        length_source=length_source,
        direction=geometry.direction_name(geometry.sub(
            eps[longest][1].xyz, eps[longest][0].xyz)),
        end1_info=info1,
        end2_info=info2,
        branches=branches,
        uci=next((comps[i].uci for i in (*members, *bends) if comps[i].uci), None),
        comp_index=longest,
    )


def _bend_piece(
    comp: Component,
    idx: int,
    pipeline: str,
    comps: list[Component],
    graph: geometry.ConnectivityGraph,
    doc: PcfDocument,
    tolerance: float,
    inch_factor: float,
) -> CutPiece:
    """孤立弯制段单独出件：默认长度取弧长 R·θ，CUT-PIECE-LENGTH 优先。"""
    eps = comp.end_points
    end1, end2 = eps[0], eps[1]
    raw_length = bend_arc_len(comp)
    length_source = "geometry"
    cut_length = raw_length
    override = comp.get("CUT-PIECE-LENGTH")
    if override is not None:
        try:
            cut_length = float(override.split()[0])
            length_source = "cut-piece-length"
        except (ValueError, IndexError):
            pass
    if length_source == "geometry":
        for allowance in comp.get_all("CUT-PIECE-ALLOWANCE"):
            tokens = allowance.split()
            if len(tokens) >= 2:
                try:
                    cut_length += float(tokens[1])
                    length_source = "allowance"
                except ValueError:
                    pass
    bore = end1.bore if end1.bore is not None else comp.bore
    return CutPiece(
        label="",
        item_code=comp.item_code,
        description=comp.description,
        pipeline=pipeline,
        spool=comp.get("SPOOL-IDENTIFIER"),
        nps=format_bore(bore, doc.units_bore) if bore is not None else "?",
        bore=bore,
        end1=end1,
        end2=end2,
        raw_length=raw_length,
        cut_length=cut_length,
        length_source=length_source,
        direction=geometry.direction_name(geometry.sub(end2.xyz, end1.xyz)),
        end1_info=_end_info(comp, end1, comps, graph, idx, tolerance, inch_factor),
        end2_info=_end_info(comp, end2, comps, graph, idx, tolerance, inch_factor),
        branches=_branches_on(comp, comps, doc.units_bore, tolerance),
        uci=comp.uci,
        comp_index=idx,
    )


def build_cutlist(doc: PcfDocument, *, extra_gap: float = 0.0) -> list[CutPiece]:
    """Compute cut pieces for every PIPE-class fabrication component, plus
    standalone BEND segments (bent-tube records with no same-code pipe on
    either side emit their own row so no material is lost).

    extra_gap: native-unit gap subtracted per end that has a zero-length
    WELD record (classic Isogen dialect). Leave at 0 when gaps are already
    modelled in the geometry (the default and the dominant dialect).
    """
    inch_factor = coord_to_inch_factor(doc.units_coords)
    tolerance = geometry.model_tolerance(doc)

    comps: list[Component] = []
    pipeline_of: list[str] = []
    for pipeline in doc.pipelines:
        for comp in pipeline.real_components():
            comps.append(comp)
            pipeline_of.append(pipeline.reference)

    graph = geometry.ConnectivityGraph(comps, tolerance)

    # 弯制整管合并：SP3D 把一根整料弯管按弯拆成多条 PIPE/BEND 记录，共享
    # 同一 UCI 与同一 CUT-PIECE-LENGTH（整根下料长、含弧段），段间无焊缝
    # （弯制非焊接）。同料号、同 SPOOL、经弯段相连的直管并成一件下料
    # （直段长 + 弯段弧长）；两弯段切点直连（中间零直管）也算同根。
    # 独立弯头（料号不属管材）照旧单列。
    pipe_codes = {c.item_code for c in comps
                  if classify(c.type, c.skey) == "PIPE" and c.item_code}
    uf = _UnionFind(len(comps))
    for idx, comp in enumerate(comps):
        if classify(comp.type, comp.skey) != "ELBOW":
            continue
        if comp.material_excluded() or not comp.item_code \
                or comp.item_code not in pipe_codes:
            continue  # 真弯头或边界副本：不并
        spool = comp.get("SPOOL-IDENTIFIER")
        for nidx in graph.neighbours(idx):
            other = comps[nidx]
            ncls = classify(other.type, other.skey)
            # 邻居接受同料号直管或同料号弯制段（两弯直连中间零直管也同根）
            if ncls not in ("PIPE", "ELBOW") \
                    or other.material_excluded() \
                    or other.item_code != comp.item_code \
                    or other.get("SPOOL-IDENTIFIER") != spool:
                continue
            uf.union(idx, nidx)
    # 纯直管组同款归组：同一根下料管被写成多条直管记录（直管台挂点断管、
    # 建模分段等）——共享同一 UCI 与同一 CUT-PIECE-LENGTH（S3D 整料声明，
    # 段间无焊口）→ 并成一件下料。上方 UnionFind 只从弯段起步（弯制整
    # 管场景），纯直管组漏在归组之外：各段出件且 CUT-PIECE-LENGTH 逐条
    # 覆盖整根长 → N 倍整料虚报（全语料 127 处、合计虚增 1.2km 实锤；
    # 弯管组 224 处行为不动）。同 UCI+CPL 但端点不相接的（图上分叉/脱
    # 节/异图同料）不并——留给 _merge_bent_piece 的单链判定回退逐件。
    _seg_by_key: dict[tuple, list[int]] = {}
    for idx, comp in enumerate(comps):
        if classify(comp.type, comp.skey) != "PIPE":
            continue
        cpl = comp.get("CUT-PIECE-LENGTH")
        if not comp.uci or cpl is None or comp.material_excluded():
            continue
        _seg_by_key.setdefault((comp.uci, cpl), []).append(idx)
    for _key, _idxs in _seg_by_key.items():
        if len(_idxs) < 2:
            continue
        for _a in range(len(_idxs)):
            for _b in range(_a + 1, len(_idxs)):
                ia, ib = _idxs[_a], _idxs[_b]
                if uf.find(ia) == uf.find(ib):
                    continue
                # 端点直接相接才并：经 WELD 占位相连的两根料端点不共点，
                # 自然排除（真焊口两侧是两根料，UCI/CPL 本就不同）
                if any(p.distance_to(q) <= tolerance
                       for p in comps[ia].end_points
                       for q in comps[ib].end_points):
                    uf.union(ia, ib)
    groups: dict[int, list[int]] = {}
    for i in range(len(comps)):
        groups.setdefault(uf.find(i), []).append(i)

    pieces: list[CutPiece] = []
    emitted: set[int] = set()
    for idx, comp in enumerate(comps):
        cls = classify(comp.type, comp.skey)
        if cls == "ELBOW":
            # 没并进任何整料件的弯制段（两边没有同料号直管，或走链回退）：
            # 单独一行出件——它是弯制管材不是采购弯头，下料必须有它。
            if idx in emitted or comp.material_excluded():
                continue
            if comp.type.upper() != "BEND":
                continue  # 采购弯头（ELBOW/ELBW 等）：管件不下料，只进 BOM
            eps = comp.end_points
            if len(eps) < 2:
                continue
            pieces.append(_bend_piece(comp, idx, pipeline_of[idx], comps,
                                      graph, doc, tolerance, inch_factor))
            continue
        if cls != "PIPE" or idx in emitted:
            continue
        if comp.material_excluded():
            continue  # 对侧边界直管副本（CONTINUATION/EXCLUDE），不进本图切割表
        eps = comp.end_points
        if len(eps) < 2:
            continue
        group = groups[uf.find(idx)]
        if len(group) > 1:
            cls_of = lambda i: classify(comps[i].type, comps[i].skey)
            merged = _merge_bent_piece(
                [i for i in group if cls_of(i) == "PIPE"],
                [i for i in group if cls_of(i) == "ELBOW"],
                comps, pipeline_of[idx], graph, doc, tolerance, inch_factor)
            if merged is not None:
                pieces.append(merged)
                emitted.update(group)
                continue
        end1, end2 = eps[0], eps[1]
        raw_length = end1.distance_to(end2)

        length_source = "geometry"
        cut_length = raw_length

        override = comp.get("CUT-PIECE-LENGTH")
        if override is not None:
            try:
                cut_length = float(override.split()[0])
                length_source = "cut-piece-length"
            except (ValueError, IndexError):
                pass

        if length_source == "geometry":
            for allowance in comp.get_all("CUT-PIECE-ALLOWANCE"):
                tokens = allowance.split()
                if len(tokens) >= 2:
                    try:
                        cut_length += float(tokens[1])
                        length_source = "allowance"
                    except ValueError:
                        pass

        info1 = _end_info(comp, end1, comps, graph, idx, tolerance, inch_factor)
        info2 = _end_info(comp, end2, comps, graph, idx, tolerance, inch_factor)

        if extra_gap and length_source == "geometry":
            for info in (info1, info2):
                if info.weld_gap is not None and info.weld_gap <= 1e-9:
                    cut_length -= extra_gap
                    length_source = "geometry-minus-gap"

        bore = end1.bore if end1.bore is not None else comp.bore
        nps = format_bore(bore, doc.units_bore) if bore is not None else "?"

        pieces.append(CutPiece(
            label="",
            item_code=comp.item_code,
            description=comp.description,
            pipeline=pipeline_of[idx],
            spool=comp.get("SPOOL-IDENTIFIER"),
            nps=nps,
            bore=bore,
            end1=end1,
            end2=end2,
            raw_length=raw_length,
            cut_length=cut_length,
            length_source=length_source,
            direction=geometry.direction_name(geometry.sub(end2.xyz, end1.xyz)),
            end1_info=info1,
            end2_info=info2,
            branches=_branches_on(comp, comps, doc.units_bore, tolerance),
            uci=comp.uci,
            comp_index=idx,
        ))

    _assign_labels(pieces)
    return pieces


def _assign_labels(pieces: list[CutPiece]) -> None:
    """Label pieces '<item-code><letter>', letters longest-first per code."""
    by_code: dict[str, list[CutPiece]] = {}
    for piece in pieces:
        by_code.setdefault(piece.item_code or "?", []).append(piece)
    for code, group in by_code.items():
        ordered = sorted(group, key=lambda p: -p.cut_length)
        if len(ordered) == 1:
            ordered[0].label = code
            continue
        for n, piece in enumerate(ordered):
            suffix = _letter_suffix(n)
            piece.label = f"{code}{suffix}"


def _letter_suffix(n: int) -> str:
    """0-based index as spreadsheet letters (A, B, ..., Z, AA)."""
    letters = ""
    n += 1
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return letters

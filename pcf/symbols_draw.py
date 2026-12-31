"""Component symbol drawing: every glyph that lives on the pipe.

Split out of render.py: spool/field-weld annotations, coordinate lines,
nozzle/equipment connections and the per-component symbol dispatcher
(``_draw_component``) with all fitting glyphs -- flange/valve/reducer,
bore tags, caps, instrument/olet/weld symbols and the ASC-library
support symbols -- plus their shared geometry (eccentric offsets,
symbol face targets, flange band/weld tables) and the material-callout
balloons.
"""

from __future__ import annotations

import json
import math
import sys
from dataclasses import dataclass
from typing import TYPE_CHECKING

from . import geometry
from .asc_symbols import (find_symbol, find_symbol_full, load_symbols,
                           operator_skey_of)
from .chain_layout import (_RIDER_EDGE, _SCHEMATIC_LEG_MM,
                           _natural_run_length)
from .continuations import Continuation
from .dims import DEFAULT_OFFSET_MM, flange_face
from .dimensions_draw import _axis_screen_dirs, _iso_text_frame
from .draw_geom import (Vec2, Vec3, _box_edge_toward, _cap_height_mm,
                        _seg_hits_obb, _text_aabb, _v2_add, _v2_len,
                        _v2_mid, _v2_norm, _v2_perp, _v2_scale, _v2_sub)
from .model import Component, PcfDocument, Point
from .projector import _orient_plan
from .sheet_tables import _bom_key
from .skeys import (classify, connection_from_skey, is_slip_on_flange,
                    is_weld_coupling, looks_like_flange, mirror_from_skey,
                    reducer_is_eccentric, type_from_skey, valve_subtype)
from .units import coord_to_inch_factor, format_length
from .welds import GAP_COUPLING_MAX_INCHES, Weld, component_spools

if TYPE_CHECKING:
    from .render import Projector, RenderOptions, _Canvas

# 图纸基准字号落定（= render._SHEET_FONT = 8.0）：spool 标注文字与图面
# 同号，避免反向 import render 造成循环。
_SHEET_FONT = 8.0

@dataclass
class Callout:
    """One balloon on the sheet: label position plus its anchored part."""

    item: str            # item-code (material) or cut label (pipe)
    kind: str            # "material" | "pipe"
    x_mm: float          # label centre, page mm
    y_mm: float
    anchor_x_mm: float   # component the callout points at
    anchor_y_mm: float


def _rider_mid(cos: list[Vec2], eps: list[Vec2]) -> Vec2 | None:
    """骑管符号（管架/流向箭头）绘制锚点。

    链式布局占链长后两端点在图面拉开（管架 6mm 空档、流向箭头双端件
    默认占位），符号取最远端点对的中点放进空档正中；物理投影模式两端
    重合（<0.5mm），退回旧锚点（co_ords 优先）保持零变化。
    """
    pts = [p for p in (*cos, *eps)]
    if not pts:
        return None
    best: tuple[float, Vec2, Vec2] | None = None
    for i in range(len(pts)):
        for j in range(i + 1, len(pts)):
            d = _v2_len(_v2_sub(pts[j], pts[i]))
            if best is None or d > best[0]:
                best = (d, pts[i], pts[j])
    if best is not None and best[0] > 0.5:
        return _v2_mid(best[1], best[2])
    return cos[0] if cos else pts[0]


# ---------------------------------------------------------------------------
# Renderer
#
# 双后端：_Canvas 与各 _draw_* 只面对统一绘图接口（fpdf2 同名方法 +
# local_context/rotation/transform 上下文），由具体后端决定落向——_FpdfBackend
# 原样转发 fpdf2 写出 PDF；_SceneBackend 收集自包含 SceneItem（颜色/线宽/字号/
# 变换全部随项快照）供 GUI 主线程用 tk.Canvas 回放矢量预览。


_SPOOL_LABEL_CLEARANCE_MM = 2.2

# How far off the centreline an "F.W." tag stands, in page mm before spread:
# clear of the run line and its weld dot, close enough to read as that joint's tag.
_FW_STANDOFF_MM = 3.6


def _draw_spool_annotations(canvas: _Canvas, proj: Projector,
                            comps: list[tuple[Component, str]],
                            anchors: dict[int, Vec2], doc: PcfDocument,
                            spool_key: str, welds: list[Weld],
                            draw_centre: Vec2) -> None:
    """Label each spool region and tag every inter-spool joint "F.W.".

    The dashed-outline labels distinguish spool ids from the square material
    callouts; the F.W. tags declare on the sheet face the field welds that
    the welds CSV declares in its notes column. Weld dots never move.
    """
    spool_of = component_spools(doc, spool_key)
    groups: dict[str, list[int]] = {}
    for idx, value in enumerate(spool_of):
        if value is not None:
            groups.setdefault(value, []).append(idx)

    for value, members in groups.items():
        pts = []
        for idx in members:
            point = anchors.get(idx)
            if point is None:
                comp_points = comps[idx][0].all_points()
                if not comp_points:
                    continue
                point = proj.page(comp_points[0].xyz)
            pts.append(point)
        if not pts:
            continue
        centroid = (sum(p[0] for p in pts) / len(pts),
                    sum(p[1] for p in pts) / len(pts))
        anchor = min(pts, key=lambda p: _v2_len(_v2_sub(p, centroid)))
        canvas.pdf.set_font("Helvetica", size=_SHEET_FONT)
        w = canvas.pdf.get_string_width(value) + 4.0
        h = 5.0
        # Spool labels are the first thing placed on the sheet, so without geometry
        # avoidance the very first candidate is accepted whatever it lands on --
        # struck through by the run they name.
        pos = canvas.place_label(anchor, w, h, draw_centre, min_leader=12.0,
                                 avoid_geometry=True,
                                 clearance=_SPOOL_LABEL_CLEARANCE_MM)
        corners = [(pos[0] - w / 2, pos[1] - h / 2), (pos[0] + w / 2, pos[1] - h / 2),
                   (pos[0] + w / 2, pos[1] + h / 2), (pos[0] - w / 2, pos[1] + h / 2)]
        # Knock out whatever is behind the text before drawing it: even a
        # near miss leaves a centreline running through the letters.
        with canvas.pdf.local_context():
            canvas.pdf.set_fill_color(255, 255, 255)
            canvas.pdf.rect(pos[0] - w / 2, pos[1] - h / 2, w, h, style="F")
        for a, b in zip(corners, corners[1:] + corners[:1]):
            canvas.dashed(a, b, width=0.25, dash=0.9)
        canvas.text((pos[0], pos[1] + 1.0), value, size=_SHEET_FONT)
        edge = _box_edge_toward(pos, anchor, w, h)
        if _v2_len(_v2_sub(anchor, edge)) > 1.0:
            canvas.dashed(edge, anchor, width=0.2, dash=0.9)

    for weld in welds:
        if weld.notes != "Field Weld":
            continue
        dot = proj.page(weld.xyz)
        canvas.pdf.set_font("Helvetica", size=6)
        w = canvas.pdf.get_string_width("F.W.") + 1.6
        h = 3.2
        along = None
        if weld.insert_toward is not None:
            along = _v2_norm(_v2_sub(proj.page(weld.insert_toward), dot))
        if along in (None, (0.0, 0.0)):
            # No pipe-like neighbour to take a direction from: fall back to
            # the free-placed horizontal tag with a leader.
            pos = canvas.place_label(dot, w, h, draw_centre, min_leader=3.5)
            canvas.text((pos[0], pos[1] + 0.8), "F.W.", size=6)
            edge = _box_edge_toward(pos, dot, w, h)
            if _v2_len(_v2_sub(dot, edge)) > 2.0:
                canvas.line(edge, dot, width=0.2, record=False)
            continue

        # Set parallel to the centreline and stood off it, the way a field weld is
        # tagged by hand; free-placed, four letters lying over a centreline are
        # not readable.
        angle = math.degrees(math.atan2(-along[1], along[0]))
        if angle > 90 or angle < -90:
            angle += 180          # never upside down
        off = _v2_perp(along)
        away = _v2_sub(dot, draw_centre)
        if off[0] * away[0] + off[1] * away[1] < 0:
            off = _v2_scale(off, -1.0)      # stand it off outwards
        pos = _v2_add(dot, _v2_scale(off, _FW_STANDOFF_MM * canvas.spread))
        # Knock the background out before drawing, rotated *with* the text: squared
        # to the page the knockout is much taller than the glyphs at 30 degrees and
        # takes a bite out of the run line and the weld dot next to it.
        with canvas.pdf.local_context():
            canvas.pdf.set_fill_color(255, 255, 255)
            with canvas.pdf.rotation(angle, pos[0], pos[1]):
                canvas.pdf.rect(pos[0] - w / 2, pos[1] - h / 2, w, h, style="F")
        # Reserved against the upright AABB, which is the conservative box.
        box = _text_aabb(pos, w, h, angle)
        canvas.text((pos[0], pos[1] + 0.8), "F.W.", size=6, angle=angle)
        canvas.label_boxes.append(box)


# ---------------------------------------------------------------------------
# Continuation callouts
#
# Every sheet exit: run carried a little past the hand-off with an arrowhead, plus a
# block naming the NEXT RENDERED DRAWING it continues onto plus the point's plant
# coordinates. Coordinates are printed whether or not the name resolved -- a fitter
# ties the two sheets together in the field by them, not by name. The PCF knows only
# which pipeline/spool carries on, never sheets; see continuations.py for the
# cross-matching contract.


def _coordinate_lines(point: Vec3, doc: PcfDocument,
                      options: RenderOptions) -> list[str]:
    """The hand-off point as plant coordinates, in two printable lines.

    Written as North / East / Elevation because that is what the model's
    coordinates *are* once ``north_axis`` has said which way the plan is
    turned -- the same orientation the north arrow on this sheet shows. The
    viewing quadrant is deliberately not applied: it picks the corner the
    drawing is seen from and moves nothing in the plant.
    """
    east, north = _orient_plan(point[0], point[1], options.north_axis)

    def fmt(value: float) -> str:
        return format_length(value, doc.units_coords, force_feet=True)

    return [f"N {fmt(north)}   E {fmt(east)}", f"EL {fmt(point[2])}"]


def _coordinate_text(point: Vec3, doc: PcfDocument,
                     options: RenderOptions) -> str:
    """N/E/EL lines joined into one callout text line."""
    return "  ".join(_coordinate_lines(point, doc, options))


def _olet_header_points(doc: PcfDocument) -> dict[int, tuple[Vec3, Vec3]]:
    """For each olet, the two end points of the header run it sits on.
    
    A set-on olet carries only its CENTRE-POINT and branch point -- no end
    points of its own, and connectivity does not join it to the header; the
    run behind its centre is found here so the fitting draws tangent to the
    pipeline. Run end points are returned rather than a direction: the
    header is drawn as the straight segment between those projections, so a
    direction from them is exactly parallel to the drawn line (a model-space
    sample is not, post-warp).
    """
    comps = doc.real_components()
    tol = geometry.model_tolerance(doc)
    out: dict[int, tuple[Vec3, Vec3, float]] = {}
    for comp in comps:
        if classify(comp.type, comp.skey) != "OLET" or not comp.centre_points:
            continue
        centre = comp.centre_points[0].xyz
        for other in comps:
            if other is comp or len(other.end_points) < 2:
                continue
            a, b = other.end_points[0].xyz, other.end_points[-1].xyz
            axis = tuple(q - p for p, q in zip(a, b))
            length = geometry.length(axis)
            if length <= tol:
                continue
            # Distance from the olet centre to this component's axis, and how
            # far along it the foot of that perpendicular falls.
            t = sum((centre[i] - a[i]) * axis[i] for i in range(3)) / (length ** 2)
            if not (-0.01 <= t <= 1.01):
                continue
            foot = tuple(a[i] + t * axis[i] for i in range(3))
            if geometry.dist(centre, foot) > tol * 4:
                continue
            # 第三个元素带上宿主管口径：变径就地标签（'大X小'）需要母管
            # 口径——OLET 自身记录只写支管 bore（CENTRE/BRANCH 两点）
            out[id(comp)] = (a, b, other.bore or 0.0)
            break
    return out


_RUN_AXIS_CLASSES = {"PIPE", "FLANGE", "VALVE"}


def _run_axis_at(comp: Component, at: Vec3, tol: float
                 ) -> tuple[Vec3, Vec3] | None:
    """Two points on ``comp``'s centreline through the port ``at``.
    
    Straight-bodied components hand back their own ends; a fitting must say
    which leg the caller is on -- an elbow's end-to-end chord is the bend
    diagonal and a tee's chord is its run whichever port you arrived at.
    Returns None when ``at`` is not on this component or the leg is too
    short.
    """
    cls = classify(comp.type, comp.skey)
    eps = comp.end_points
    ends = (eps[0].xyz, eps[-1].xyz) if len(eps) >= 2 else None

    def on_run() -> tuple[Vec3, Vec3] | None:
        if ends is None or geometry.dist(*ends) <= tol:
            return None
        if min(geometry.dist(at, ends[0]), geometry.dist(at, ends[1])) > tol:
            return None
        return ends

    if cls in _RUN_AXIS_CLASSES:
        return on_run()

    if cls in ("ELBOW", "BEND"):
        # The leg the caller is on: its weld end out to the corner.
        if ends is None or not comp.centre_points:
            return None
        corner = comp.centre_points[0].xyz
        for end in ends:
            if (geometry.dist(at, end) <= tol
                    and geometry.dist(end, corner) > tol):
                return (end, corner)
        return None

    if cls in ("TEE", "CROSS"):
        run = on_run()
        if run is not None:
            return run
        # Off the branch instead: centre out to the branch port.
        if not comp.centre_points:
            return None
        centre = comp.centre_points[0].xyz
        for br in (*comp.branch1_points, *comp.branch2_points):
            if (geometry.dist(at, br.xyz) <= tol
                    and geometry.dist(centre, br.xyz) > tol):
                return (centre, br.xyz)
    return None


def _reducer_runs(doc: PcfDocument) -> dict[int, tuple[Vec3, Vec3]]:
    """For each reducer, the end points of the run it is welded into.
    
    An eccentric reducer's two weld ends sit on different centrelines, so
    the chord between them is tilted off the pipe axis and a symbol built on
    it has no edge parallel to the pipeline -- the one thing an eccentric
    reducer must show. The axis comes from a neighbour via ``_run_axis_at``
    (elbows/tees count, on the leg the reducer is actually on), preferring
    the large end; neighbour end points are returned so projections give an
    exactly parallel direction (cf. ``_olet_header_points``).
    """
    comps = doc.real_components()
    tol = geometry.model_tolerance(doc)
    out: dict[int, tuple[Vec3, Vec3]] = {}
    for comp in comps:
        if classify(comp.type, comp.skey) != "REDUCER" or len(comp.end_points) < 2:
            continue
        first, last = comp.end_points[0], comp.end_points[-1]
        large_first = (first.bore or 0.0) >= (last.bore or 0.0)
        ordered = (first, last) if large_first else (last, first)
        for want in ordered:            # large end first
            hit = next((run for other in comps
                        if other is not comp
                        and (run := _run_axis_at(other, want.xyz, tol))), None)
            if hit is not None:
                out[id(comp)] = hit
                break
    return out


def _eccentric_small_end_exit(
        proj: Projector, comp: Component, run: tuple[Vec3, Vec3],
        proportional: bool = False) -> Vec2 | None:
    """偏心变径 SKEY 符号的小端 EXIT 图面坐标。"""

    if not reducer_is_eccentric(comp.type, comp.skey) or len(comp.end_points) < 2:
        return None
    # EP 顺序不定：按孔径排序出大端 first / 小端 last——PSV12012 有小端在
    # EP0 的件，写死 EP0=大端曾直接 return None，偏心平移整条失效成同轴
    eps = sorted(comp.end_points[:2],
                 key=lambda e: e.bore or 0.0, reverse=True)
    first, last = eps[0], eps[1]
    if not first.bore or not last.bore or first.bore <= last.bore:
        return None
    found = find_symbol_full(comp.skey or "")
    if not found:
        return None
    sym, _orient, stop = found
    if not stop or abs(stop[1]) <= 1e-9:
        return None
    ys = [c for seg in sym for c in (seg[1], seg[3])]
    # 扁平符号（Y 跨度 0，如零长空符号）同款 perp 门槛：big_half=0 会使
    # 下方 4.5/(2.0*big_half) 除零（cousins 656-662/2980-2985 同判）
    if max(ys) - min(ys) <= 1e-9:
        return None
    big_half = (max(ys) - min(ys)) / 2.0
    small_half = big_half * last.bore / first.bore
    centre = math.copysign(big_half - small_half, stop[1])
    # 取含平移表的图面位置：warp 通道调用时表为空（行为不变），
    # 链式通道必须基于摆放后的位置正算出口
    p0 = proj.page(first.xyz)
    p1 = proj.page(last.xyz)
    a = proj.page(run[0], apply_offset=False)
    b = proj.page(run[1], apply_offset=False)
    axis = _v2_sub(b, a)
    ln = _v2_len(axis)
    if ln <= 1e-9:
        return None
    u = (axis[0] / ln, axis[1] / ln)
    diff = _v2_sub(p1, p0)
    if u[0] * diff[0] + u[1] * diff[1] < 0:
        u = (-u[0], -u[1])
    run3 = tuple(last.xyz[i] - first.xyz[i] for i in range(3))
    v = _across_v(proj, run3, first.xyz, u) or _v2_perp(u)
    # 与符号分支相同的定向镜像：小端偏侧由模型实测偏心方向决定，
    # 否则管线平移与符号出口各偏一侧（30001 曾因此顶平/底平画反）
    flat3 = _reducer_flat_offset(comp, first, last, run)
    ea = proj.page(first.xyz, apply_offset=False)
    eb = proj.page(tuple(first.xyz[i] + flat3[i] for i in range(3)),
                   apply_offset=False)
    e2 = _v2_sub(eb, ea)
    if _v2_len(e2) > 1e-9 and (e2[0] * v[0] + e2[1] * v[1]) * centre < 0:
        v = (-v[0], -v[1])
    # 出口跟随符号：按比例=实际端距投影；示意=等比自然长度（与 _draw_symbol_2pt
    # 同款规则），小端管线落符号真实出口；schematic_scale 时出口偏移同倍缩小。
    sy = 4.5 / (2.0 * big_half)
    sy *= getattr(proj, "schematic_scale", 1.0)
    if proportional:
        d = (diff[0] * u[0] + diff[1] * u[1]) or _v2_len(diff)
        sx = (1.0 if stop[0] > 0 else -1.0) * d / abs(stop[0])
    else:
        sx = (1.0 if stop[0] > 0 else -1.0) * sy
    return (p0[0] + stop[0] * sx * u[0] + centre * sy * v[0],
            p0[1] + stop[0] * sx * u[1] + centre * sy * v[1])


def _eccentric_small_side_offsets(
        proj: Projector, doc: PcfDocument,
        comps: list[tuple[Component, str | None]],
        runs: dict[int, tuple[Vec3, Vec3]],
        proportional: bool = False) -> dict[Vec3, Vec2]:
    """正算偏心变径出口带动小端连通侧的图面平移。

    符号保持 4.5 mm 大端和口径比小端；小端侧后续管线整体平移到正算
    EXIT，不画折线连接。变径自身不偏移，尺寸/BOM 仍取真实模型值。
    """
    real = [comp for comp, _ref in comps]
    tol = geometry.model_tolerance(doc)
    graph = geometry.ConnectivityGraph(real, tol)
    offsets: dict[Vec3, Vec2] = {}
    for idx, comp in enumerate(real):
        if id(comp) not in runs or len(comp.end_points) < 2:
            continue
        e0, e1 = comp.end_points[0], comp.end_points[1]
        last = e0 if (e0.bore or 0.0) <= (e1.bore or 0.0) else e1  # 小端
        exit_pt = _eccentric_small_end_exit(
            proj, comp, runs[id(comp)], proportional=proportional)
        if exit_pt is None:
            continue
        delta = _v2_sub(exit_pt, proj.page(last.xyz))
        if _v2_len(delta) <= 0.001:
            continue
        starts = [j for j in graph.adjacency.get(idx, ())
                  if any(geometry.dist(pt.xyz, last.xyz) <= tol * 4
                         for pt in real[j].connection_points())]
        seen = set(starts)
        stack = list(starts)
        while stack:
            current = stack.pop()
            for nxt in graph.adjacency.get(current, ()):
                if nxt != idx and nxt not in seen:
                    seen.add(nxt)
                    stack.append(nxt)
        seen_points = set()
        for j in seen:
            for pt in real[j].all_points():
                # 同一连接点会被管端、焊点、变径等多件共享；每级变径对
                # 每个唯一坐标只累加一次，避免重复引用造成多倍偏移。
                if pt.xyz in seen_points:
                    continue
                seen_points.add(pt.xyz)
                offsets[pt.xyz] = _v2_add(offsets.get(pt.xyz, (0.0, 0.0)), delta)
    return offsets


def _continuation_eccentric_offsets(
        proj: Projector, doc: PcfDocument, continuations: list[Continuation],
        runs: dict[int, tuple[Vec3, Vec3]],
        proportional: bool = False) -> dict[Vec3, Vec2]:
    """偏心变径小端直接接图时，把声明点投到 SKEY 小端 EXIT。"""
    points = [cont.point for cont in continuations if cont.label]
    if not points:
        return {}
    tol = geometry.model_tolerance(doc) * 4
    offsets: dict[Vec3, Vec2] = {}
    for comp in doc.real_components():
        if id(comp) not in runs or len(comp.end_points) < 2:
            continue
        e0, e1 = comp.end_points[0], comp.end_points[1]
        small = (e0 if (e0.bore or 0.0) <= (e1.bore or 0.0) else e1).xyz
        matched = [point for point in points
                   if geometry.dist(point, small) <= tol]
        if not matched:
            continue
        exit_pt = _eccentric_small_end_exit(
            proj, comp, runs[id(comp)], proportional=proportional)
        if exit_pt is None:
            continue
        for point in matched:
            base = proj.page(point, apply_offset=False)
            offsets[point] = _v2_sub(exit_pt, base)
    return offsets


def _symbol_face_offsets(proj: "Projector", doc: PcfDocument,
                         comps: list[tuple[Component, str | None]],
                         reducer_runs: dict[int, tuple[Vec3, Vec3]],
                         flange_face_pts: dict[int, Vec3] | None,
                         ) -> dict[Vec3, Vec2]:
    """等比符号端面带动连接点的图面平移（端点/尺寸锚随符号走）。

    双端符号件恒等比后 EXIT 落在自然长度处而非模型端点：把两侧模型连接
    点的投影平移到符号实际端面（经 point_offsets 点对点匹配，同一模型点
    被多个管件注册取均值保持相连）。弯头/三通不注册——腿画到模型端点、
    角度随管线，短腿由 _grown_leg_end 补长。偏心变径由
    _eccentric_small_side_offsets 单独接管以免双算。与绘制端
    （_draw_component 符号调度）同一套规则的预计算镜像，两侧必须同步。
    """
    real = [c for c, _r in comps]
    desired: dict[Vec3, list[Vec2]] = {}

    def _want(pt: Vec3, page_pt: Vec2) -> None:
        desired.setdefault(pt, []).append(page_pt)

    for comp in real:
        cls = classify(comp.type, comp.skey)
        if cls not in ("VALVE", "FLANGE", "REDUCER", "COUPLING", "FILTER",
                       "INSTRUMENT", "MISC", "MULTIPORT"):
            continue
        if len(comp.end_points) < 2:
            continue
        if reducer_is_eccentric(comp.type, comp.skey):
            continue
        natural = _natural_run_length(comp.skey)
        if natural is None:
            continue
        ep0, ep1 = comp.end_points[0], comp.end_points[1]
        e0 = proj.page(ep0.xyz, apply_offset=False)
        e1 = proj.page(ep1.xyz, apply_offset=False)
        sp0, sp1 = e0, e1
        if cls == "FLANGE":
            fpt = (flange_face_pts or {}).get(id(comp))
            if _v2_len(_v2_sub(e1, e0)) < 0.5:
                band = _flange_band(proj, doc, comp, flange_face_pts, pre=True)
                if band is not None:
                    sp0 = band[0]
            elif fpt is not None:
                face = proj.page(fpt, apply_offset=False)
                if _v2_len(_v2_sub(face, e1)) < _v2_len(_v2_sub(face, e0)):
                    sp0, sp1 = e1, e0
        du = _v2_sub(sp1, sp0)
        ln = _v2_len(du)
        if ln <= 1e-9:
            continue    # 方向无法确定（重合且无接带基准），交给绘制端重合分支
        u = (du[0] / ln, du[1] / ln)
        exit_page = _v2_add(sp0, _v2_scale(u, natural))
        flipped = sp0 is e1          # START 对准的是 end_points[1]（面在 e1 侧）
        near_pt, far_pt = ((ep1.xyz, ep0.xyz) if flipped
                           else (ep0.xyz, ep1.xyz))
        _want(near_pt, sp0)
        _want(far_pt, exit_page)

    out: dict[Vec3, Vec2] = {}
    for pt, pages in desired.items():
        base = proj.page(pt, apply_offset=False)
        mean = (sum(p[0] for p in pages) / len(pages),
                sum(p[1] for p in pages) / len(pages))
        delta = (mean[0] - base[0], mean[1] - base[1])
        if _v2_len(delta) > 0.05:
            out[pt] = delta
    return out


def _eccentric_offset_pairs(doc: PcfDocument,
                            runs: dict[int, tuple[Vec3, Vec3]],
                            ) -> list[set[tuple[float, float]]]:
    """Coordinate-value intervals the not-to-scale warp must leave alone.

    An eccentric reducer's two weld ends sit on centrelines offset across the
    run by half the outside-diameter difference -- fitting geometry, not a
    pipe leg: stretching it to the minimum visible span bends the pipeline and
    hides the flat side the offset *is*. Returns one set per axis of (lo, hi)
    intervals rounded to the warp's quantisation; every gap inside an interval
    keeps true proportion.
    """
    keep: list[set[tuple[float, float]]] = [set(), set(), set()]
    for comp in doc.real_components():
        if classify(comp.type, comp.skey) != "REDUCER" or len(comp.end_points) < 2:
            continue
        if not reducer_is_eccentric(comp.type, comp.skey):
            continue
        run = runs.get(id(comp))
        if run is None:
            continue
        first, last = comp.end_points[0], comp.end_points[-1]
        d = tuple(b - a for a, b in zip(first.xyz, last.xyz))
        u = geometry.normalize(tuple(q - p for p, q in zip(run[0], run[1])))
        axial = geometry.dot(d, u)
        across = tuple(d[i] - axial * u[i] for i in range(3))
        for ax in range(3):
            if abs(across[ax]) <= 1e-9:
                continue
            lo, hi = sorted((round(first.xyz[ax], 6), round(last.xyz[ax], 6)))
            if lo != hi:
                keep[ax].add((lo, hi))
    return keep


def _fitting_symbol_targets(comps: list[tuple[Component, str]],
                            min_mm: float = 8.0,
                            height_mm: float = 4.5
                            ) -> list[list[tuple[float, float, float]]]:
    """直管件（阀门/法兰/同心变径/短接等单轴双端件）的示意尺寸目标。

    每个件的坐标区间在 warp 中固定映射为 max(符号自然图面长度, min_mm)，
    上限封顶示意尺寸，非比例伸缩只由直管吸收。跨轴件（弯头/三通）不走此
    机制：腿即管段空间，由间隙 clamp 与腿外延处理；偏心变径由 keep 保护
    真实偏心量。返回 [axis] -> [(lo, hi, target_mm)]。
    """
    out: list[list[tuple[float, float, float]]] = [[], [], []]
    for comp, _ref in comps:
        c = classify(comp.type, comp.skey)
        if c in ("PIPE", "WELD", "BOLT", "ELBOW", "TEE", "SUPPORT"):
            continue
        if reducer_is_eccentric(comp.type, comp.skey):
            continue
        eps = comp.end_points
        if len(eps) < 2:
            continue
        a, b = eps[0].xyz, eps[-1].xyz
        axes = [ax for ax in range(3)
                if abs(round(b[ax], 6) - round(a[ax], 6)) > 1e-9]
        if len(axes) != 1:
            continue
        ax = axes[0]
        lo, hi = sorted((round(a[ax], 6), round(b[ax], 6)))
        if c == "GASKET":
            # 垫片模型厚度（~1.5mm）示意比例下不可见：warp 固定为 0.6mm 图面
            # 间隙露出垫片位，法兰 EXIT 仍精确落焊端，无需平移符号
            out[ax].append((lo, hi, _GASKET_GAP_MM))
            continue
        found = find_symbol_full(comp.skey or "")
        if not found:
            continue
        sym = found[0]
        xs = [c for seg in sym for c in (seg[0], seg[2])]
        ys = [c for seg in sym for c in (seg[1], seg[3])]
        if not xs or not ys:
            continue
        perp = max(ys) - min(ys)
        if perp <= 1e-9:
            continue
        # 原始比例：区间 = 符号等比锚距（START→EXIT × 高度/横向跨度），
        # sx=sy 恒成立，符号不拉伸不压缩
        anchor = abs(found[2][0]) if found[2] and found[2][0] else 1.0
        natural = anchor * height_mm / perp
        out[ax].append((lo, hi, natural))
    return out


def _olet_branch_connected(doc: PcfDocument) -> set[int]:
    """Ids of olets whose outlet actually has something connected to it.

    BRANCH1-POINT says where the outlet *faces*, not that anything is on it;
    running the branch centreline out unconditionally litters the sheet with
    bare stubs off spare or capped fittings. "Connected" = any connection
    point of another real component landing on the branch point at
    connectivity-graph tolerance; components on other sheets do not count --
    a branch piped elsewhere is not this drawing's to show.
    """
    comps = doc.real_components()
    olets = [c for c in comps
             if classify(c.type, c.skey) == "OLET" and c.branch1_points]
    if not olets:
        return set()
    tol = geometry.model_tolerance(doc)
    out: set[int] = set()
    for comp in olets:
        branch = comp.branch1_points[0].xyz
        for other in comps:
            if other is comp:
                continue
            if any(geometry.dist(branch, pt.xyz) <= tol
                   for pt in other.connection_points()):
                out.add(id(comp))
                break
    return out


def _flange_faces(doc: PcfDocument) -> dict[int, Vec3]:
    """Gasket-face point of every flange, keyed by component identity.

    Resolved once for the whole document because it needs the connectivity
    graph, which the per-component symbol pass has no business rebuilding.
    """
    comps = doc.real_components()
    tol = geometry.model_tolerance(doc)
    graph = geometry.ConnectivityGraph(comps, tol)
    faces: dict[int, Vec3] = {}
    for idx, comp in enumerate(comps):
        if not looks_like_flange(comp.type, comp.description, comp.skey):
            continue
        face = flange_face(comp, comps, graph, idx, tol)
        if face is not None:
            faces[id(comp)] = face
    return faces


def _draw_nozzle_tag(canvas: _Canvas, anchor: Vec2, ref: str,
                     draw_centre: Vec2, point: Vec3, doc: PcfDocument,
                     options: RenderOptions) -> None:
    """设备管口信息块：CONNECTION-REFERENCE 拆成"管口号/连接信息"两行，
    末尾追加管口点 N/E/EL 坐标行（与接图/终点坐标块同源格式）。

    PCF 的 CONNECTION-REFERENCE 形如 ``P39004/Suction$80 mm RFFE 150``：
    ``$`` 前是 设备号/管口号，后是 尺寸 连接型式 压力等级。画成带边框的
    块并引线指向管口，先于尺寸/球标放置并注册进避让集合。
    """
    tag, _, info = ref.partition("$")
    lines = [tag.strip()]
    if info.strip():
        lines.append(info.strip())
    if not lines[0]:
        return
    lines.extend(_coordinate_lines(point, doc, options))
    size = 4.5
    canvas.pdf.set_font("Helvetica", size=size)
    cap = _cap_height_mm(size)
    pad = 0.6
    line_h = cap * 1.45
    box_w = max(canvas.pdf.get_string_width(t) for t in lines) + 2 * pad
    box_h = len(lines) * line_h + 2 * pad
    pos = canvas.place_label(anchor, box_w, box_h, draw_centre,
                             min_leader=4.0, avoid_geometry=True,
                             clearance=0.6)
    edge = _box_edge_toward(pos, anchor, box_w, box_h)
    canvas.line(anchor, edge, width=0.15)
    with canvas.pdf.local_context():
        canvas.pdf.set_fill_color(255, 255, 255)
        canvas.pdf.set_line_width(0.2)
        canvas.pdf.rect(pos[0] - box_w / 2, pos[1] - box_h / 2,
                        box_w, box_h, style="DF")
    top = pos[1] - box_h / 2 + pad + cap
    for i, text in enumerate(lines):
        canvas.text((pos[0], top + i * line_h), text, size=size)


def _draw_equipment_connections(canvas: _Canvas, proj: Projector,
                                equip_recs: list, comps: list,
                                draw_centre: Vec2, doc: PcfDocument,
                                options: RenderOptions) -> None:
    """设备管口：官方 NZ 符号以虚线画在设备侧，法兰面落在连接点。"""
    ends: list[tuple[Vec2, Vec2, Vec3, Vec3, Component]] = []
    # (端点, 来向, 3D 端, 3D 来向, 所属组件)——组件随行：管口贴端点
    # （gap=0）时的管向 fallback 要区分拐点式件（角阀/角式仪表的两端
    # 点连线是两腿对角线，不是管向——PL-22111 XV-22117 的 TK-2211/N2
    # 管口沿 60° 对角线画歪 ~30° 实锤），拐点件取该腿轴向（端点→拐点）。
    for comp, _ref in comps:
        ep3 = comp.end_points
        if len(ep3) < 2:
            continue
        e0, e1 = proj.page(ep3[0].xyz), proj.page(ep3[1].xyz)
        ends.append((e0, e1, ep3[0].xyz, ep3[1].xyz, comp))
        ends.append((e1, e0, ep3[1].xyz, ep3[0].xyz, comp))
    for rec in equip_recs:
        pts = rec.co_ords
        if not pts:
            continue
        nz = proj.page(pts[0].xyz)
        best = None
        for pe, ps, we, ws, comp in ends:
            d2 = (pe[0] - nz[0]) ** 2 + (pe[1] - nz[1]) ** 2
            if best is None or d2 < best[0]:
                best = (d2, pe, ps, we, ws, comp)
        if best is None:
            continue
        _, pe, ps, we, ws, comp = best
        dx, dy = pe[0] - nz[0], pe[1] - nz[1]
        gap = (dx * dx + dy * dy) ** 0.5
        if gap > 1e-6:
            u = (dx / gap, dy / gap)     # 管口 → 管线
        else:
            # 管口贴端点：直件的端点连线即管向；拐点式件（角阀/角式仪
            # 表，中心点离两端连线 >1mm）取"端点→拐点"的腿轴向——管口
            # 沿腿伸向设备侧（管线在拐点一侧），不再沿两腿对角线歪画。
            corner3 = (comp.centre_points[0].xyz
                       if comp.centre_points else None)
            if corner3 is not None \
                    and geometry.point_line_distance(corner3, we, ws) > 1.0:
                cp = proj.page(corner3)
                sx, sy = cp[0] - pe[0], cp[1] - pe[1]
            else:
                sx, sy = ps[0] - pe[0], ps[1] - pe[1]
            sl = (sx * sx + sy * sy) ** 0.5
            u = (sx / sl, sy / sl) if sl > 1e-6 else (1.0, 0.0)
        ref = rec.get("CONNECTION-REFERENCE") or ""
        # 端面代码按 AllCodeLists 'EndPreparation' 层级码表解析：文本形如
        # "0.5 in FTE Undefined" = [口径][单位][端面][压力等级]——单位 token
        # （MM/IN）不是端面；"Undefined" 是压力等级，端面以第一个非单位
        # 字母 token 为准。法兰族（RFFE/FFFE/RJFE…，全以 FE 结尾）→ NZFE
        # 法兰面管口；其余（BW/BE/PE/FTE/MTE/SE/Undefined…）→ NZWS 平颈
        # 开口（法兰管口用 FE/FS，其他端面都用 WE/WS 族）。
        tail = ref.split("$")[-1].split()
        face = next((t.upper() for t in tail
                     if t.isalpha() and t.upper() not in ("MM", "IN")), "")
        if face.endswith("FE"):
            skey = "NZFE"
        else:
            skey = "NZWS"
        try:
            found = find_symbol_full(skey)
        except Exception:
            found = None
        run3 = tuple(ws[i] - we[i] for i in range(3))
        # 与普通 SKEY 零件一致：端面沿垂直于管轴的世界横轴投影，
        # 不强制采用法兰标注的竖直面杠，避免管口与相邻零件不在同一平面。
        across = _across_v(proj, run3, we, u) or _v2_perp(u)
        h = 4.5                           # 与普通 SKEY 符号一致的图面高度
        if found is None:
            canvas.dashed(_v2_add(nz, _v2_scale(across, h / 2)),
                          _v2_sub(nz, _v2_scale(across, h / 2)), width=0.2)
            continue
        segs, _orient, stop = found
        span = abs(stop[0]) if stop else 0.0
        ys = [c for seg in segs for c in (seg[1], seg[3])]
        perp = (max(ys) - min(ys)) if ys else 1.0
        if span <= 1e-6 or perp <= 1e-6:
            continue
        d = span * (h / perp)                # 等比缩放后的 START→EXIT 距离
        # NZ 的 EXIT 是法兰面，START 是设备侧颈端；颈端必须远离管线，
        # 不能叠画到法兰、垫片和管道内部。
        p0 = _v2_sub(nz, _v2_scale(u, d))
        if gap > 1.0:
            canvas.dashed(pe, nz, width=0.3)
        _draw_symbol_2pt(canvas, skey, p0, nz, proj=proj,
                         run3=run3, wp=we, across=across, height_mm=h,
                         proportional=proj.proportional,
                         width=0.2, dashed=True)
        # 管口信息块：锚在设备侧颈端，引线指向管口本体；坐标取管口世界点
        if ref:
            _draw_nozzle_tag(canvas, p0, ref, draw_centre,
                             pts[0].xyz, doc, options)


def _swf_port_targets(comp: Component,
                      doc: PcfDocument) -> list[tuple[Point, Point]]:
    """端口枚举：连接码 SW 的端口，成对返回（宿主最近邻接点, 端口）。

    端口与焊缝分离定稿（用户定稿 2026-12-17）：承插符号只由端口层贴，
    枚举走组件拓扑（连接码），不依赖 WELD 记录——合并图关焊点支管口
    不失符号。扫描 END/BRANCH1-2/PORT-N 全部端口，PIPE 端不再过滤
    （PIPE-PIPE 对插承口靠 PIPE 侧 SW 码贴）。朝向按宿主端口内向轴定
    （用户定稿）：u = 宿主最近邻接点（阀对端/三通中心点）− 端口，口
    朝宿主（承口件）张、杯身包住插入管；横向 _across_v 走同轴。不查
    缝上邻件——WELD 焊口两端同缝点、短支管参选都会把朝向带歪。同一
    接缝双码贴由 _SWF_MARKED 去重集兜底。

    法兰类不贴（用户定稿 2027-01-01）：法兰 SKEY 是固定符号（FLWN/
    FLBL 等全名，非 RC**/TE** 尾码通配），符号自带端口形状——端口
    符号再叠加是重复，法兰根端 SW 码跳过枚举，对接侧邻件照常贴。
    """
    if classify(comp.type, comp.skey) == "FLANGE":
        return []
    swf_tol = geometry.model_tolerance(doc)
    targets: list[tuple[Point, Point]] = []
    for e3 in (*comp.end_points, *comp.branch1_points,
               *comp.branch2_points, *comp.port_points):
        if e3.connection_type != "SW":
            continue
        others = [q for q in (*comp.connection_points(),
                              *comp.centre_points)
                  if geometry.dist(q.xyz, e3.xyz) > swf_tol]
        if not others:
            continue
        targets.append((
            min(others, key=lambda q: geometry.dist(q.xyz, e3.xyz)), e3))
    return targets


def _draw_reinforcement_pad(canvas, proj, comp, doc, at):
    """补板圈（REINFORCEMENT-PAD）：MASTER 支管台挂点处的加强板弧——
    半月形凸向支口方向（语料 74 例全部 MASTER→TEE-STUB）。MASTER 缺失
    或无支口几何时画小圆圈兜底。"""
    master = None
    mid_txt = (comp.get("MASTER-COMPONENT-IDENTIFIER") or "").strip()
    if mid_txt:
        for c in doc.real_components():
            if (c.get("COMPONENT-IDENTIFIER") or "").strip() == mid_txt \
                    and classify(c.type, c.skey) == "OLET" \
                    and c.centre_points and c.branch1_points:
                master = c
                break
    if master is None:
        canvas.circle(at, 1.2, width=0.45)
        return
    c3 = proj.page(master.centre_points[0].xyz)
    b3 = proj.page(master.branch1_points[0].xyz)
    u = _v2_norm(_v2_sub(b3, c3))            # 支口方向（页面投影）
    v = (-u[1], u[0])
    r = 2.2
    pts = [c3]
    for k in range(9):                        # 半圆弧：凸向支口
        th = math.pi * k / 8.0
        pts.append(_v2_add(c3, _v2_add(
            _v2_scale(v, -r * math.cos(th)),
            _v2_scale(u, r * math.sin(th)))))
    canvas.polyline(pts, width=0.45)


def _draw_component(canvas: _Canvas, proj: Projector, comp: Component,
                    doc: PcfDocument,
                    flange_face_pts: dict[int, Vec3] | None = None,
                    flange_bar_mm: float = 2 * DEFAULT_OFFSET_MM,
                    olet_header_pts: dict[int, tuple[Vec3, Vec3, float]] | None = None,
                    olet_branch_connected: set[int] | None = None,
                    reducer_runs: dict[int, tuple[Vec3, Vec3]] | None = None,
                    instrument_tags: list | None = None,
                    bore_tags: list | None = None,
                    gasket_block_tasks: list | None = None,
                    swf_tasks: list | None = None,
                    task_rgb: tuple | None = None,
                    ) -> Vec2 | None:
    """Draw one component: symbol dispatch (SKEY library first, hand-drawn
    fallback) plus its special-cased families (flanges, reducers, instruments).

    Returns the page anchor other passes (welds, callouts, dims) key on, or
    None for components that deliberately draw nothing (empty SKEYs).
    Collector lists (instrument/bore tags, gasket tasks) defer those marks
    to the late-placement passes in the main render loop.
    """
    # 挂点类元件（空符号 SKEY 或类型串 TEE-SET-ON，见 _stub_anchor_component）：
    # = 有意整件不画，与"查不到符号回退手绘"分流。连接点仍留在模型：布局
    # 走链/连通/幻影/尺寸锚照常。
    if _stub_anchor_component(comp):
        return None
    cls = classify(comp.type, comp.skey)
    # 宽度体系按出图模式分开：按比例=孔径正比宽度 2·_bore_half_w(D)，法兰
    # 杠与法兰端口的阀/方块再乘 B16.5 突面比例 _flange_face_ratio(D)（1/2"
    # ≈1.64→24"≈1.14），整组同宽读作一个法兰连接；不按比例（示意）退回
    # 固定尺寸（ISOGEN 惯例），缺孔径时按比例模式回退 flange_bar_mm 固定杠。
    prop_mode = bool(getattr(proj, "proportional", False))
    bore_in = _bore_to_in(comp.bore, doc.units_bore) if prop_mode else None
    if bore_in is not None:
        flange_bar = 2 * _bore_half_w(bore_in) * _flange_face_ratio(bore_in)
        flange_widen = (_flange_face_ratio(bore_in)
                        if _flanged_ports(comp) else 1.0)
    else:
        flange_bar = flange_bar_mm
        flange_widen = 1.0
    # 对侧边界件副本（CONTINUATION）与不报材料件（MATERIAL-LIST EXCLUDE，
    # 双写边界客侧副本的法兰副料只带此标记不带 CONTINUATION）同画法：
    # 整件黑虚线示意（用户定稿 2026-12-19）——EXCLUDE 语料实测与 CONT
    # 同源（距离拆分导出的客侧副本），旧版只计料不虚线造成边界段"虚线
    # 管+实线法兰"首尾不一致。
    cont_copy = comp.is_continuation_copy() or comp.material_excluded()
    if cont_copy:
        # 幻影/边界副本一律黑色（定稿 2026-12-21「幻影统一黑色」）：合并图
        # 分色循环刚设的管线色在此覆盖掉，虚线笔画不传色=跟当前描色即黑
        canvas.set_draw_color(0, 0, 0)
        canvas.pdf.set_text_color(0, 0, 0)
    # 链式布局整图缩放：示意腿长同乘 schematic_scale（位置表已缩放）
    leg_mm = _SCHEMATIC_LEG_MM * getattr(proj, "schematic_scale", 1.0)
    # SW 端口承插标记任务收集：连接码 SW 的端口贴官方 SWF 库符号（延后
    # 统一画，压过全部组件本体）。焊点路径不再贴符号（端口/焊缝分离定
    # 稿 2026-12-17），端口层是唯一通道；同一接缝双码贴由去重集兜底。
    if swf_tasks is not None and not cont_copy:
        for near, e3 in _swf_port_targets(comp, doc):
            swf_tasks.append((proj.page(e3.xyz),
                              _v2_sub(proj.page(near.xyz), proj.page(e3.xyz)),
                              flange_bar,
                              (near.x - e3.x, near.y - e3.y, near.z - e3.z),
                              e3.xyz,
                              task_rgb))
    # 偏心变径也使用统一点偏移：上游变径会带动整个下游变径；
    # 符号 START 随上游平移，EXIT 仍由自身偏心量正算，避免管端与符号脱节。
    eps = [proj.page(p.xyz) for p in comp.end_points]
    cps = [proj.page(p.xyz) for p in comp.centre_points]
    b1s = [proj.page(p.xyz) for p in comp.branch1_points]
    b2s = [proj.page(p.xyz) for p in comp.branch2_points]
    cos = [proj.page(p.xyz) for p in comp.co_ords]
    pps = [proj.page(p.xyz) for p in comp.port_points]

    # 法兰常被误导出为 COUPLING 记录：符号派发兼看 description，BOM 仍只用
    # classify() 不受影响。符号库优先（统一入口）：SKEY 查到几何的双端组件
    # 先画官方符号（START→eps[0]、EXIT→eps[1] 双点仿射），手写分支仅作回退；
    # 必须先于下方 flange_face 特殊分支。SAFETY-DISC 在 classify 归 GASKET
    # 但官方符号必须画——只让普通垫片走"不画、项号并父标"分支。
    sym_first = cls == "GASKET" and (
        (comp.type or "").upper().replace("_", "-").startswith("SAFETY-DISC")
        or type_from_skey(comp.skey) == "SAFETY-DISC")
    # 焊接联管节（gap 小）不画符号——焊点语义由焊点呈现，中心线保持
    # 连续（与下方 COUPLING 原生分支同一判定）；gap 大的仍走符号。
    skip_sym = False
    if cls == "COUPLING" and len(eps) >= 2:
        gap_in = (comp.end_points[0].distance_to(comp.end_points[1])
                  * coord_to_inch_factor(doc.units_coords))
        skip_sym = (gap_in <= GAP_COUPLING_MAX_INCHES
                    and is_weld_coupling(comp.type, comp.description,
                                         comp.skey))
    # 按比例模式整体走上游手绘路径（轴向=真实端点、横向=固定可读页宽），
    # 不走 SKEY 符号——符号 X 轴仿射对齐在偏心件上靠下游平移补偿，与
    # "忠实坐标"语义冲突；SAFETY-DISC（sym_first）无手绘等价物仍走符号库。
    if (cls in ("VALVE", "FLANGE", "ELBOW", "REDUCER", "COUPLING", "FILTER",
                "INSTRUMENT", "MISC", "MULTIPORT", "OLET") or sym_first) \
            and not skip_sym and len(eps) >= 2 \
            and (sym_first or not proj.proportional):
        ep3 = comp.end_points
        run3 = (tuple(ep3[1].xyz[i] - ep3[0].xyz[i] for i in range(3))
                if len(ep3) >= 2 else None)
        sp0, sp1 = eps[0], eps[1]
        best = None            # (距离, 焊点=最近管端, 管段远端)
        if _v2_len(_v2_sub(eps[1], eps[0])) < 0.5:
            # 两端点几乎重合（平焊法兰 face-to-face≈0）：轴向取最近管段，
            # 方向必须指向该管段"远端"（沿管道离开接头），否则符号翻进阀门里。
            try:
                for c in doc.real_components():
                    if classify(c.type, c.skey) != "PIPE" or len(c.end_points) < 2:
                        continue
                    e0 = proj.page(c.end_points[0].xyz)
                    e1 = proj.page(c.end_points[1].xyz)
                    near, far = ((e0, e1) if _v2_len(_v2_sub(e0, sp0))
                                 <= _v2_len(_v2_sub(e1, sp0)) else (e1, e0))
                    dn = _v2_len(_v2_sub(near, sp0))
                    if dn < 2.0 and (best is None or dn < best[0]):
                        best = (dn, near, far)
            except (TypeError, ValueError, AttributeError, IndexError,
                    ZeroDivisionError):
                # 同 _flange_band：收窄捕获，意外异常不再静默吞掉
                best = None
            if best is not None and _v2_len(_v2_sub(best[2], sp0)) > 1.0:
                uu = _v2_norm(_v2_sub(best[2], sp0))
                sp1 = (sp0[0] + uu[0] * 6.0, sp0[1] + uu[1] * 6.0)
        if cls == "FLANGE":
            # 法兰符号：START(面线侧)锚定在垫片配合面端，并向外空开垫片
            # 厚度——法兰与阀门/对方法兰之间的垫片在图上留出间隙
            fpt = (flange_face_pts or {}).get(id(comp))
            band = _flange_band(proj, doc, comp, flange_face_pts)
            if band is not None:
                # 端点重合的法兰（平焊等）：光面端距阀面 _GASKET_GAP_MM，
                # 焊端越过焊点；主管端点与焊点随后修剪/吸附到焊端
                sp0, sp1 = band[0], band[1]
                _FLANGE_BANDS.append(band)
            elif fpt is not None:
                face = proj.page(fpt)
                if _v2_len(_v2_sub(face, eps[1])) < _v2_len(_v2_sub(face, eps[0])):
                    sp0, sp1 = eps[1], eps[0]      # 配合面在 eps[1]：翻转使 START 对准面
                # 登记焊端：管端与焊点都吸到 EXIT 锚定的这一点；不做垫片
                # 间隙平移——平移会把 EXIT 推过焊端、符号与管端/焊点错开
                _FLANGE_WELDS.append(sp1)
        axis_override = None
        if cls == "REDUCER":
            # 符号库 RE** 大端面画在 START、小端在 EXIT：端点序与孔径序不
            # 一致时先交换端序——PSV12012 有小端在 EP0 的件，不交换会把大
            # 端面锚在小端页位（梯形倒画、小端面悬空），且下方 bore_ratio/
            # ecc_dir 块按 EP0=大端写死被整体跳过，平侧定向随之失效
            if reducer_is_eccentric(comp.type, comp.skey) and len(ep3) >= 2 \
                    and 0.0 < (ep3[0].bore or 0.0) < (ep3[1].bore or 0.0):
                sp0, sp1 = sp1, sp0
            # 偏心大小头：管轴取主管走向（reducer_runs，两端同轴导出场合），
            # 符号 X→管轴、偏心量按符号 Y 保留——沿 p0→p1 对角线对齐会扭斜端面
            run = (reducer_runs or {}).get(id(comp))
            if run is not None:
                a3 = proj.page(run[0], apply_offset=False)
                b3 = proj.page(run[1], apply_offset=False)
                ln = _v2_len(_v2_sub(b3, a3))
                if ln > 1e-9:
                    ax = ((b3[0] - a3[0]) / ln, (b3[1] - a3[1]) / ln)
                    diff0 = _v2_sub(sp1, sp0)
                    if ax[0] * diff0[0] + ax[1] * diff0[1] < 0:
                        ax = (-ax[0], -ax[1])
                    axis_override = ax
        bore_ratio = None
        ecc_dir = None
        if cls == "REDUCER" and reducer_is_eccentric(comp.type, comp.skey):
            bore0, bore1 = ep3[0].bore, ep3[1].bore
            if bore0 and bore1 and bore0 != bore1:
                # EP 顺序不定：按孔径取大端/小端（与 _eccentric_small_end_exit
                # 同规则），符号出口与管线平移才落在同一点
                big_ep, small_ep = ((ep3[0], ep3[1]) if bore0 > bore1
                                    else (ep3[1], ep3[0]))
                bore_ratio = small_ep.bore / big_ep.bore
                # 模型偏心方向（顶平/底平）投影到图面，供符号定向镜像
                run0 = (reducer_runs or {}).get(id(comp))
                flat3 = _reducer_flat_offset(comp, big_ep, small_ep, run0)
                c3 = big_ep.xyz
                d3 = tuple(c3[i] + flat3[i] for i in range(3))
                pa = proj.page(c3, apply_offset=False)
                pb = proj.page(d3, apply_offset=False)
                if _v2_len(_v2_sub(pb, pa)) > 1e-9:
                    ecc_dir = _v2_sub(pb, pa)
        op_kw = {}
        # 角式拐点件（任意类别带 CENTRE-POINT：角式仪表 RA**、角阀 AV**
        # 同覆盖——纯几何，与记录类型无关，用户定稿「拐点是端口镜像」）
        # 柄锚拐点；排除表同 chain_layout 摆位分支（ELBOW/TEE 拐点数学有
        # 专属几何、SUPPORT 底座/OLET 宿管贴附点/REDUCER 偏心中面/
        # MULTIPORT 集合管的中心点不是流道拐点）。柄的存在性统一按两个
        # 客观信号：skey 有柄配对（_OP_PAIRS）且 PCF 给了 SPINDLE-DIRECTION
        # 字段——缺字段不画柄、不回退默认方向，普通阀与直通型仪表同规则。
        angle_inst = bool(cps) and len(eps) >= 2 \
            and cls not in ("ELBOW", "TEE", "SUPPORT",
                            "OLET", "REDUCER", "MULTIPORT")
        if cls == "VALVE" or angle_inst:
            # 阀柄：映射表查柄 skey，SPINDLE-DIRECTION 投影成页面方向。第二线
            # （手轮横杆）取轮盘平面内"管轴"的投影——阀杆垂直于管线，管轴天然
            # 落在轮盘平面内：立管阀臂竖直、平管阀臂顺管，两线不再页面刚性
            # 垂直；管轴与杆平行等退化回退世界竖直滚转，竖杆再回退刚性垂直。
            op_skey = _valve_operator_skey(comp.skey)
            sd3 = _FLAT_DIRECTIONS.get(
                (comp.get("SPINDLE-DIRECTION") or "").strip().upper())
            if op_skey and sd3 is not None \
                    and proj is not None and ep3:
                c3 = (comp.centre_points[0].xyz
                      if angle_inst and comp.centre_points else ep3[0].xyz)
                pa = proj.page(c3, apply_offset=False)
                pb = proj.page(tuple(c3[i] + sd3[i] for i in range(3)),
                               apply_offset=False)
                dv = _v2_sub(pb, pa)
                ln3 = _v2_len(dv)
                if ln3 > 1e-9:
                    ex = (dv[0] / ln3, dv[1] / ln3)
                    ey = None
                    # DIRECTION（柄转方向，2026-12-29 接上）：显式手柄
                    # 滚转——轮盘平面内取其垂直于阀杆的分量投影。语料
                    # 90% 阀与 SPINDLE 同值（分量≈0 自然落回管轴推算）；
                    # 斜柄阀（U 45 E / N 45 E 等角度语法）由
                    # _isogen_direction 解析出真朝向
                    dvec = _isogen_direction(comp.get("DIRECTION"))
                    if dvec is not None:
                        dt2 = sum(dvec[i] * sd3[i] for i in range(3))
                        wv = tuple(dvec[i] - dt2 * sd3[i]
                                   for i in range(3))
                        lwv = math.sqrt(sum(v * v for v in wv))
                        if lwv > 1e-6:
                            pw = proj.page(
                                tuple(c3[i] + wv[i] / lwv
                                      for i in range(3)),
                                apply_offset=False)
                            dw2 = _v2_sub(pw, pa)
                            lw2 = _v2_len(dw2)
                            if lw2 > 1e-9:
                                ey = (dw2[0] / lw2, dw2[1] / lw2)
                                # 臂朝页面上方（水平时朝左），方向定则
                                if ey[1] > 1e-9 or (abs(ey[1]) <= 1e-9
                                                    and ey[0] > 0):
                                    ey = (-ey[0], -ey[1])
                    if ey is None:
                        r3 = tuple(ep3[-1].xyz[i] - c3[i]
                                   for i in range(3))
                        rl = math.sqrt(r3[0] ** 2 + r3[1] ** 2
                                       + r3[2] ** 2)
                        if rl > 1e-9:
                            r3 = (r3[0] / rl, r3[1] / rl, r3[2] / rl)
                            dt = (r3[0] * sd3[0] + r3[1] * sd3[1]
                                  + r3[2] * sd3[2])
                            w3 = (r3[0] - dt * sd3[0],
                                  r3[1] - dt * sd3[1],
                                  r3[2] - dt * sd3[2])
                            lnw = math.sqrt(
                                w3[0] ** 2 + w3[1] ** 2 + w3[2] ** 2)
                            if lnw > 1e-9:
                                pw = proj.page(
                                    tuple(c3[i] + w3[i] / lnw
                                          for i in range(3)),
                                    apply_offset=False)
                                dw = _v2_sub(pw, pa)
                                lw = _v2_len(dw)
                                if lw > 1e-9:
                                    ey = (dw[0] / lw, dw[1] / lw)
                                    # 臂朝页面上方（水平时朝左）
                                    if ey[1] > 1e-9 or (
                                            abs(ey[1]) <= 1e-9
                                            and ey[0] > 0):
                                        ey = (-ey[0], -ey[1])
                    if ey is None:
                        if abs(sd3[2]) > 0.999:
                            ey = (ex[1], -ex[0])
                        else:
                            w3 = (-sd3[0] * sd3[2], -sd3[1] * sd3[2],
                                  1.0 - sd3[2] ** 2)
                            pw = proj.page(
                                tuple(c3[i] + w3[i] for i in range(3)),
                                apply_offset=False)
                            dw = _v2_sub(pw, pa)
                            lnw = _v2_len(dw)
                            ey = ((dw[0] / lnw, dw[1] / lnw) if lnw > 1e-9
                                  else (ex[1], -ex[0]))
                    op_kw["operator"] = (op_skey, ex, ey)
        prop_kw = {}
        if proj.proportional:
            # 按比例模式才需要生长空间（示意模式符号恒等比不生长）
            du = _v2_sub(sp1, sp0)
            dln = _v2_len(du)
            if dln > 1e-9:
                ax_u = (du[0] / dln, du[1] / dln)
                prop_kw = {
                    "room0": _growth_room(sp0, (-ax_u[0], -ax_u[1]),
                                          id(comp)),
                    "room1": _growth_room(sp1, ax_u, id(comp))}
            if cls == "FLANGE":
                prop_kw["no_grow"] = True
        # 符号路径宽度体系同样按模式分开：按比例=孔径正比宽度（法兰杠/法兰
        # 端口件=flange_bar，其余=管径宽 2·_bore_half_w）；示意=恒定 4.5 不传 width_mm
        sym_w = None
        if prop_mode and bore_in is not None:
            sym_w = (flange_bar if (cls == "FLANGE" or flange_widen != 1.0)
                     else 2 * _bore_half_w(bore_in))
        # flow dependent（CK**/VTM 止回阀族，厂商 mirror=flow dependent）：
        # 符号内置流向箭头 START→EXIT=正向（FLOW 1，EP1→EP2）；FLOW 2
        # 流向相反时整符 X 轴镜像。FLOW 0/3（无定向/双向）不翻转。
        # flow dependent 族由 skeys.json 官方 mirror 表权威判定（==1），
        # 覆盖 CK**/VTM/NV**/FI**/TU** 等 40 个符号；库缺该符号时回退
        # CK**/VTM 族名启发式。
        _mir = mirror_from_skey(comp.skey)
        if _mir is None:
            _fam = (comp.skey or "").upper().split("*")[0]
            _mir = 1 if (_fam.startswith("CK")
                         or _fam.startswith("VTM")) else None
        flip_x = _mir == 1 and (comp.get("FLOW") or "").strip() == "2"
        # 角式拐点件按腿盖章（RA** 两三角、C3** 三三角、H3**/AV** 两三角
        # ——符号库只定义一个三角：底边中点=START 连接点、锥顶=收笔点）。
        # 每条腿（END-POINT→CENTRE）盖一次：START 锚腿端管线接点、锥顶拉
        # 到 CENTRE 拐点，N 条腿 N 个三角角对角顶在拐点、底边中点分别落
        # 在管线上；柄只盖一次，锚在拐点。查不到符号仍走下方直通单画+
        # 手绘回退。
        if angle_inst:
            # flanged end（mirror==3）权威门 + 中心点离线几何门双保险：
            # 直通件（SV**/II** 等，中心点恰在 EP 连线上）不是拐点式
            # 件——回落常规 2pt 直通画法，端面消化/尺寸配档不动；只有
            # mirror 表标 3（或库缺该符号回退几何判定）且中心点离线
            # （真拐点，RA** 仪表折返双三角、角阀 AV** 同）才按腿盖章。
            corner3 = comp.centre_points[0].xyz
            off_line = geometry.point_line_distance(
                corner3, ep3[0].xyz, ep3[1].xyz)
            if (_mir is None or _mir == 3) \
                    and off_line > 1.0 \
                    and find_symbol_full(comp.skey or ""):
                # 折返画法随腿伸缩（pin_exit），腿端/拐点直接取链式位——
                # 拐点件在链式按拐点摆位（chain_layout 拐点摆位分支，同
                # ELBOW corner 口径），两腿与上下游管同系，无需回退近似。
                # 历史：这里曾用 point_offsets.pop 回退位画腿——POP 清的是
                # 整个键（链式 delta 同 dict），下游管/焊失位走最近点回退
                # 乱画（PL-22241 CA** 立管被画成水平实锤）；链式拐点摆位
                # 落地后腿向/位置均取自链式系，POP 整段废除。
                corner = proj.page(corner3)
                op = op_kw.get("operator")
                drawn = False
                for i, e3 in enumerate(ep3):
                    ep = proj.page(e3.xyz)
                    if _v2_len(_v2_sub(corner, ep)) <= 1e-6:
                        continue
                    leg3 = tuple(corner3[k] - e3.xyz[k] for k in range(3))
                    drawn = _draw_symbol_2pt(
                        canvas, comp.skey, ep, corner,
                        proj=proj, run3=leg3, wp=e3.xyz,
                        axis=_v2_norm(_v2_sub(corner, ep)),
                        proportional=proj.proportional,
                        pin_exit=True, dashed=cont_copy,
                        width=0.2,
                        operator=op if not drawn else None,
                        op_anchor=corner) or drawn
                anchor = corner
                if cls == "INSTRUMENT" and not cont_copy:
                    if instrument_tags is None:
                        _draw_instrument_tag(canvas, anchor, comp)
                    else:
                        instrument_tags.append((anchor, comp))
                return anchor
        if _draw_symbol_2pt(canvas, comp.skey, sp0, sp1,
                            proj=proj, run3=run3, axis=axis_override,
                            wp=ep3[0].xyz if ep3 else None,
                            bore_ratio=bore_ratio,
                            proportional=proj.proportional,
                            dashed=cont_copy,
                            width=0.2,
                            width_mm=sym_w,
                            flip_x=flip_x,
                            ecc_dir=ecc_dir, **op_kw, **prop_kw):
            if cls == "REDUCER" and len(eps) >= 2 and not cont_copy \
                    and not proj.proportional:
                tag = _bore_tag_text((comp.end_points[0].bore,
                                      comp.end_points[-1].bore),
                                     doc.units_bore)
                if tag:
                    _draw_bore_tag(canvas, proj, _v2_mid(eps[0], eps[1]),
                                   axis_override or _v2_sub(eps[1], eps[0]),
                                   tag, bore_tags=bore_tags)
            anchor = cps[0] if cps else _v2_mid(eps[0], eps[1])
            # 仪表位号圈与手绘分支同一保证：符号库路径也要标。延后到全部
            # 组件画完统一放置——随件绘制时避让只看得见文档序在前的线段，
            # XV 阀本体常在其后才画（输入为空，圈叠上阀体）。
            if cls == "INSTRUMENT" and not cont_copy:
                if instrument_tags is None:
                    _draw_instrument_tag(canvas, anchor, comp)
                else:
                    instrument_tags.append((anchor, comp))
            return anchor

    face_pt = (flange_face_pts or {}).get(id(comp))
    if face_pt is not None and len(eps) >= 2:
        face = proj.page(face_pt)
        face_first = _v2_len(_v2_sub(face, eps[0])) <= _v2_len(_v2_sub(face, eps[1]))
        _draw_flange(canvas, proj, eps[0], eps[1], comp, face_first, flange_bar)
        return _v2_mid(eps[0], eps[1])

    # 流向箭头（SKEY=FLOW）：优先用符号库官方符号，无符号时回退实心小三角；
    # 沿管道流向定向（FLOW=2 反向），图面符号不进 BOM/气球
    if comp.type.upper().replace("_", "-").startswith("FLOW-ARROW"):
        at = _rider_edge_anchor(comp, proj) or _rider_mid(cos, eps)
        if at is not None and proj is not None and doc is not None:
            run = _nearest_pipe_run_dir(proj, doc, at)
            if run is not None:
                d = run[0]
                dw = run[1] if len(run) > 1 else None
                ln = _v2_len(d)
                u = (d[0] / ln, d[1] / ln)
                if (comp.get("FLOW") or "1").strip() == "2":
                    u = (-u[0], -u[1])
                v = (-u[1], u[0])
                # 跨向取"垂直于管轴的世界轴"投影（与符号统一入口/支撑同规则）
                if dw is not None and comp.co_ords:
                    wp = comp.co_ords[0].xyz
                    axis = max(range(3), key=lambda i: abs(dw[i]))
                    across = (0.0, 1.0, 0.0) if axis == 0 else (1.0, 0.0, 0.0)
                    a2 = proj.page(wp, apply_offset=False)
                    b2 = proj.page((wp[0] + across[0], wp[1] + across[1],
                                    wp[2] + across[2]), apply_offset=False)
                    vn = (b2[0] - a2[0]) ** 2 + (b2[1] - a2[1]) ** 2
                    if vn > 1e-12:
                        vn = vn ** 0.5
                        vv = ((b2[0] - a2[0]) / vn, (b2[1] - a2[1]) / vn)
                        if abs(vv[0] * u[0] + vv[1] * u[1]) < 0.99:
                            v = vv
                try:
                    flow_sym = find_symbol("FLOW")
                except Exception:
                    flow_sym = None
                if flow_sym:
                    sym = flow_sym[0]
                    xs = [c for seg in sym for c in (seg[0], seg[2])]
                    ys = [c for seg in sym for c in (seg[1], seg[3])]
                    extent = max(max(xs) - min(xs), max(ys) - min(ys), 1e-6)
                    scale = 4.5 / extent
                    for x1, y1, x2, y2 in sym:
                        canvas.line(
                            (at[0] + (x1 * u[0] + y1 * v[0]) * scale,
                             at[1] + (x1 * u[1] + y1 * v[1]) * scale),
                            (at[0] + (x2 * u[0] + y2 * v[0]) * scale,
                             at[1] + (x2 * u[1] + y2 * v[1]) * scale),
                            width=0.2, color=_paint_color(proj, SYMBOL_COLOR))
                else:
                    length, width = 2.0, 1.2
                    tip = (at[0] + u[0] * length / 2, at[1] + u[1] * length / 2)
                    b1 = (at[0] - u[0] * length / 2 + v[0] * width / 2,
                          at[1] - u[1] * length / 2 + v[1] * width / 2)
                    b2 = (at[0] - u[0] * length / 2 - v[0] * width / 2,
                          at[1] - u[1] * length / 2 - v[1] * width / 2)
                    if getattr(proj, "pipeline_colors", False):
                        canvas.pdf.polygon([tip, b1, b2], style="F")
                    else:
                        canvas.pdf.set_fill_color(0, 0, 255)
                        canvas.pdf.polygon([tip, b1, b2], style="F")
                        canvas.pdf.set_fill_color(0, 0, 0)
        return None

    if cls == "PIPE":
        if len(eps) >= 2:
            a, b = eps[0], eps[1]
            # 端点连通性闸门：修剪/吸附只允许发生在"模型上真相连"的管端
            # ↔法兰端点之间（模型容差内重合，判据同连通图）。纯页面临近
            # 无连通性检查时，投影巧合的邻线会被吸过来——两平行分支的
            # 东/北图面分量抵消后，别家管端可落进本法兰 1.5mm 圈，直管
            # 被画到他人法兰根部（2105-WT-32002 尺寸1079 直管接到 1100
            # 法兰案例）。先按模型坐标放行，再谈页面吸附。
            pipe_xyz = [p.xyz for p in comp.end_points[:2]]
            m_tol = geometry.model_tolerance(doc)
            for fl in doc.real_components():
                if classify(fl.type, fl.skey) != "FLANGE":
                    continue
                if len(fl.end_points) < 2:
                    continue
                fl_xyz = [e.xyz for e in fl.end_points[:2]]
                linked = [min(geometry.dist(px, fx) for fx in fl_xyz) <= m_tol
                          for px in pipe_xyz]
                if not any(linked):
                    continue   # 模型上不相连：不修剪不吸附
                bd = _flange_band(proj, doc, fl, flange_face_pts)
                if bd is not None:
                    top, exitp, uu = bd
                    band_len = _v2_len(_v2_sub(exitp, top))
                    for i, p in ((0, a), (1, b)):
                        if not linked[i]:
                            continue
                        d = _v2_sub(p, top)
                        s = d[0] * uu[0] + d[1] * uu[1]
                        lat = abs(d[0] * -uu[1] + d[1] * uu[0])
                        if -1.5 <= s <= band_len + 1.0 and lat < 2.0:
                            # 直管止于接带焊端（越过焊点 0.6mm）
                            if i == 0:
                                a = exitp
                            else:
                                b = exitp
                else:
                    # 非重合法兰：管端吸附到匹配的法兰端点（焊接点）
                    fpt = (flange_face_pts or {}).get(id(fl))
                    if fpt is None:
                        continue
                    fl_eps = [proj.page(e.xyz) for e in fl.end_points[:2]]
                    for i, pend in ((0, a), (1, b)):
                        if not linked[i]:
                            continue
                        w = min(fl_eps, key=lambda q: _v2_len(_v2_sub(pend, q)))
                        if _v2_len(_v2_sub(pend, w)) < 1.5:
                            if i == 0:
                                a = w
                            else:
                                b = w
            if cont_copy:
                canvas.dashed(a, b, width=0.2)
            else:
                # 小口径（≤2"）红色细线：两端点口径取最大（缺径回落全件最大）
                pipe_bore = max(
                    (p.bore for p in comp.end_points[:2]
                     if p.bore is not None), default=None)
                if pipe_bore is None:
                    pipe_bore = comp.bore
                canvas.line(
                    a, b,
                    width=_leg_line_width(pipe_bore, doc.units_bore),
                    color=_paint_color(proj, RUN_COLOR))
            if not cont_copy and (comp.skey or "").upper().startswith("FP") \
                    and comp.type.upper().replace("_", "-") == "PIPE-FIXED":
                # 复合管段（FP**，PIPE-FIXED）自带整体法兰端（PJ/RJ 接，
                # PCF 无独立 FLANGE 件、接缝只有 GASKET），两端按 FLSO 方块
                # 收口（管线白 wipe 退到方块根部）；杠宽随出图模式
                # （按比例孔径正比 / NTS 固定 3.8）
                epw = comp.end_points[:2]
                if len(epw) == 2:
                    run3 = (epw[1].x - epw[0].x, epw[1].y - epw[0].y,
                            epw[1].z - epw[0].z)
                    _draw_flso_block(canvas, proj, a, _v2_sub(b, a), flange_bar,
                                     run3, epw[0].xyz)
                    _draw_flso_block(canvas, proj, b, _v2_sub(a, b), flange_bar,
                                     run3, epw[1].xyz)
            return _v2_mid(eps[0], eps[1])

    elif cls == "ELBOW":
        if len(eps) >= 2:
            corners = cps if cps else [_v2_mid(eps[0], eps[1])]
            if proj.proportional:
                # 按比例：腿=真实端点（上游画法），不做示意腿长生长
                chain = [eps[0], *corners, eps[1]]
                b_end = b1s[0] if b1s else None
            else:
                chain = [_grown_leg_end(eps[0], corners[0], natural=leg_mm,
                                        own_id=id(comp)),
                         *corners,
                         _grown_leg_end(eps[1], corners[-1], natural=leg_mm,
                                        own_id=id(comp))]
                b_end = (_grown_leg_end(b1s[0], corners[0], natural=leg_mm,
                                        own_id=id(comp))
                         if b1s else None)
            ep3 = comp.end_points
            if cont_copy:
                for p, q in zip(chain, chain[1:]):
                    canvas.dashed(p, q, width=0.2)
            else:
                # 逐腿按端点口径定线宽（两腿口径可一大一小；中间段取全件最大）
                nseg = len(chain) - 1
                leg_bores = [ep3[0].bore if len(ep3) > 0 else None,
                             ep3[1].bore if len(ep3) > 1 else None]
                for si, (p, q) in enumerate(zip(chain, chain[1:])):
                    if si == 0:
                        b = leg_bores[0]
                    elif si == nseg - 1:
                        b = leg_bores[1]
                    else:
                        b = None
                    if b is None:
                        b = comp.bore
                    canvas.line(
                        p, q,
                        width=_leg_line_width(b, doc.units_bore),
                        color=_paint_color(proj, RUN_COLOR))
            branch = b_end
            if branch is not None and corners:
                if cont_copy:
                    canvas.dashed(corners[0], branch, width=0.2)
                else:
                    br_bore = (comp.branch1_points[0].bore
                               if comp.branch1_points else None)
                    if br_bore is None:
                        br_bore = comp.bore
                    canvas.line(
                        corners[0], branch,
                        width=_leg_line_width(br_bore, doc.units_bore),
                        color=_paint_color(proj, RUN_COLOR))
            return corners[0]

    elif cls == "TEE":
        anchor = None
        centre = cps[0] if cps else None
        ep_bores = [p.bore for p in comp.end_points]
        run_bore = max((b for b in ep_bores if b is not None), default=None)
        if run_bore is None:
            run_bore = comp.bore
        if cont_copy:
            def stroke(p, q, **_kw):
                canvas.dashed(p, q, width=0.2)
        else:
            def stroke(p, q, **_kw):
                canvas.line(p, q, color=_paint_color(proj, RUN_COLOR), **_kw)
        if len(eps) >= 2:
            c0 = centre if centre is not None else _v2_mid(eps[0], eps[1])
            if proj.proportional:
                # 按比例：腿=真实端点（上游画法），不做示意腿长生长
                p0, p1 = eps[0], eps[1]
            else:
                p0 = _grown_leg_end(eps[0], c0, natural=leg_mm,
                                    own_id=id(comp))
                p1 = _grown_leg_end(eps[1], c0, natural=leg_mm,
                                    own_id=id(comp))
            if cont_copy:
                stroke(p0, p1, width=_RUN_LINE_W)
            else:
                # 逐腿按口径选红色细线/常规粗线：两主腿口径可不同，分界取中心
                lb0 = ep_bores[0] if len(ep_bores) > 0 and ep_bores[0] is not None \
                    else run_bore
                lb1 = ep_bores[1] if len(ep_bores) > 1 and ep_bores[1] is not None \
                    else run_bore
                w0 = _leg_line_width(lb0, doc.units_bore)
                w1 = _leg_line_width(lb1, doc.units_bore)
                if w0 == w1:
                    stroke(p0, p1, width=w0)
                else:
                    mid = _v2_mid(p0, p1)
                    d = _v2_sub(p1, p0)
                    dd = d[0] * d[0] + d[1] * d[1]
                    if dd > 1e-12:
                        t = ((c0[0] - p0[0]) * d[0]
                             + (c0[1] - p0[1]) * d[1]) / dd
                        if 0.001 < t < 0.999:
                            proj_c = _v2_add(p0, _v2_scale(d, t))
                            if _v2_len(_v2_sub(c0, proj_c)) <= 0.1:
                                mid = c0
                    stroke(p0, mid, width=w0)
                    stroke(mid, p1, width=w1)
            anchor = c0
        if centre is not None:
            # 变径三通就地标签：支管端旁标 '大X小'（主管口径取端点 bore）
            br_bores = ([p.bore for p in comp.branch1_points]
                        + [p.bore for p in comp.branch2_points])
            for leg_i, (branch, bb) in enumerate(zip((*b1s, *b2s), br_bores)):
                bw = _leg_line_width(bb if bb is not None else run_bore,
                                     doc.units_bore)
                if proj.proportional:
                    stroke(centre, branch, width=bw)
                    continue
                tip = _grown_leg_end(branch, centre, natural=leg_mm,
                                     own_id=id(comp))
                stroke(centre, tip, width=bw)
                if not cont_copy:
                    # bore 可为 None（END-POINT 缺孔径的脏数据）：混入 None
                    # 的 max() 直接 TypeError，三通整件被组件级 except 吞掉
                    run_bore = max(
                        (p.bore for p in comp.end_points
                         if p.bore is not None), default=None)
                    tag = _bore_tag_text((run_bore, bb), doc.units_bore)
                    if tag:
                        # 标在三通中心点旁、文字顺主管向（run 轴）；
                        # 多支腿（CROSS）逐腿抬 gap 防叠字
                        u = _v2_sub(eps[1], eps[0]) if len(eps) >= 2 \
                            else _v2_sub(tip, centre)
                        _draw_bore_tag(canvas, proj, centre, u, tag,
                                       gap=3.0 + 2.5 * leg_i,
                                       bore_tags=bore_tags)
            anchor = centre
        return anchor

    elif cls == "OLET":
        centre = cps[0] if cps else (eps[0] if eps else None)
        branch = b1s[0] if b1s else (eps[1] if len(eps) > 1 else None)
        if centre is not None and branch is not None:
            run = (olet_header_pts or {}).get(id(comp))
            header = (_v2_sub(proj.page(run[1]), proj.page(run[0]))
                      if run else None)
            connected = (olet_branch_connected is None
                         or id(comp) in olet_branch_connected)
            # 变径就地标签：支管端旁 '大X小'。支管 bore 在自身记录，
            # 母管口径由 _olet_header_points 几何匹配宿主管时带回
            if not cont_copy and not proj.proportional:
                host_bore = run[2] if run and len(run) > 2 else None
                tag = _bore_tag_text((host_bore,
                                      comp.branch1_points[0].bore
                                      if comp.branch1_points else None),
                                     doc.units_bore)
                if tag:
                    # 文字顺着宿主管向（几何匹配的 run 向），锚仍在支管端外
                    u = header or _v2_sub(branch, centre)
                    _draw_bore_tag(canvas, proj,
                                   _v2_add(branch, _v2_scale(_v2_norm(_v2_sub(branch, centre)), 1.2)),
                                   u, tag, bore_tags=bore_tags)
            # SKEY 符号库优先（WT 支管台等）：主管中心→支管端两接点对齐，
            # 跨向取世界轴投影；支管未连接或按比例模式保持 _draw_olet 原行为
            if connected and not proj.proportional:
                c3 = (comp.centre_points[0].xyz if comp.centre_points
                      else comp.end_points[0].xyz)
                b3 = comp.branch1_points[0].xyz
                r3 = tuple(b3[i] - c3[i] for i in range(3))
                if _draw_symbol_2pt(canvas, comp.skey, centre, branch,
                                    proj=proj, run3=r3, wp=c3,
                                    proportional=proj.proportional,
                                    dashed=cont_copy,
                                    width=0.2):
                    return _v2_mid(centre, branch)
            return _draw_olet(canvas, proj, centre, branch, header, connected)
        if centre is not None:
            canvas.circle(centre, 0.8, width=0.3)
            return centre

    elif cls == "VALVE":
        if len(eps) >= 2:
            mid = cps[0] if cps else _v2_mid(eps[0], eps[1])
            _draw_valve(canvas, proj, eps, mid, comp, bore_in,
                        widen=flange_widen)
            return mid

    elif cls == "FLANGE":
        # Only reached when the face could not be resolved (a single-ended
        # or point-only flange record).
        if len(eps) >= 2:
            _draw_flange(canvas, proj, eps[0], eps[1], comp, True, flange_bar)
            return _v2_mid(eps[0], eps[1])
        if len(eps) == 1:
            _draw_bar(canvas, eps[0], (1.0, 0.0), flange_bar / 2, width=0.6)
            return eps[0]

    elif cls == "REDUCER":
        if len(eps) >= 2:
            _draw_reducer(canvas, proj, comp, eps,
                          (reducer_runs or {}).get(id(comp)), doc.units_bore)
            if b1s:
                canvas.line(_v2_mid(eps[0], eps[1]), b1s[0], width=0.55)
            if not cont_copy and not proj.proportional:
                tag = _bore_tag_text((comp.end_points[0].bore,
                                      comp.end_points[-1].bore),
                                     doc.units_bore)
                if tag:
                    _draw_bore_tag(canvas, proj, _v2_mid(eps[0], eps[1]),
                                   _v2_sub(eps[1], eps[0]), tag,
                                   bore_tags=bore_tags)
            return _v2_mid(eps[0], eps[1])

    elif cls == "GASKET":
        # 垫片不另画符号或球标，其项号合并到父件球标。两侧邻件为手绘复合
        # 弯头/三通时在端面补 FLSO 方块——延后到全部组件画完之后统一画
        # （白 wipe 退线必须压过弯头/三通本体，文档序垫片先画会被后画
        # 的本体重绘盖掉）。
        if len(eps) >= 2:
            if gasket_block_tasks is None:
                if not cont_copy:
                    _draw_gasket_mate_blocks(canvas, proj, doc, comp, eps,
                                             flange_bar)
            else:
                gasket_block_tasks.append((comp, eps, flange_bar, cont_copy,
                                           task_rgb))
            return None

    elif cls == "CAP":
        if eps:
            end = eps[0]
            axis = _v2_norm(_v2_sub(eps[0], eps[1])) if len(eps) > 1 else (1.0, 0.0)
            _draw_cap(canvas, proj, end, axis)
            return end

    elif cls == "COUPLING":
        if len(eps) >= 2:
            # 联管节 gap 在模型空间测量（页空间会被 NTS warp 拉大误判）：
            # 超过阈值才画本体线+横杠，小 gap 焊耦合并入焊点语义不画符号
            gap_in = (comp.end_points[0].distance_to(comp.end_points[1])
                      * coord_to_inch_factor(doc.units_coords))
            if gap_in <= GAP_COUPLING_MAX_INCHES and is_weld_coupling(
                    comp.type, comp.description, comp.skey):
                # 焊接联管节经焊点派生呈现、不画符号，但中心线仍须连续：
                # warp 可把 1/16" gap 拉到近 1cm，不描线会在每个焊点处断线
                canvas.line(eps[0], eps[1], width=0.55)
                return None
            axis = _v2_norm(_v2_sub(eps[1], eps[0]))
            mid = _v2_mid(eps[0], eps[1])
            canvas.line(eps[0], eps[1], width=0.9)
            _draw_bar(canvas, mid, axis, 1.4)
            return mid

    elif cls == "SUPPORT":
        if (comp.type or "").upper().replace("_", "-").startswith(
                "REINFORCEMENT-PAD"):
            # 补板圈：不走管架符号（SUPPORT 符号语义是支承，补板是
            # 贴挂点的加强弧）——anchor 取 CO-ORDS
            at = _rider_mid(cos, eps)
            if at is not None:
                _draw_reinforcement_pad(canvas, proj, comp, doc, at)
                return at
        at = _rider_edge_anchor(comp, proj) or _rider_mid(cos, eps)
        if at is not None:
            _draw_support_symbol(canvas, at, comp, proj, doc)
            return at

    elif cls in ("INSTRUMENT", "MISC", "FILTER", "MULTIPORT"):
        anchor = None
        if len(eps) >= 2:
            _draw_box_on_axis(canvas, proj, eps[0], eps[1], bore_in,
                              widen=flange_widen)
            # 三口件（INSTRUMENT-3WAY 语料 EP×3+CENTRE）：第三端起从
            # 箱体中点拉支口线
            for extra in eps[2:]:
                canvas.line(_v2_mid(eps[0], eps[1]), extra, width=0.4)
            anchor = _v2_mid(eps[0], eps[1])
        elif pps and cps:
            for pp in pps:
                canvas.line(cps[0], pp, width=0.4)
            canvas.circle(cps[0], 1.0, width=0.3)
            anchor = cps[0]
        elif eps and cos:
            canvas.dashed(eps[0], cos[0])
            canvas.circle(cos[0], 1.6, width=0.3)
            anchor = cos[0]
        # 仪表位号圆圈：圈内写 TAG 文本（$ 拆行），幻影对侧副本不标
        # （那是邻图实体的虚线示意）；延后放置理由同符号库路径
        if cls == "INSTRUMENT" and anchor is not None and not cont_copy:
            if instrument_tags is None:
                _draw_instrument_tag(canvas, anchor, comp)
            else:
                instrument_tags.append((anchor, comp))
        return anchor

    elif cls == "BOLT":
        return None

    elif cls == "GAP":
        if len(eps) >= 2:
            canvas.dashed(eps[0], eps[1], width=0.2)
            return _v2_mid(eps[0], eps[1])

    elif cls == "CONNECTION":
        # Nothing: 接图点由 continuation 阶段负责画——图上该出现的是下一张
        # 图名，本记录只知道管线接续；render_pdf 的 real_components() 到不了这里
        return None

    elif cls == "MESSAGE":
        if cos:
            message = comp.get("TEXT") or comp.get("MESSAGE") or ""
            if message:
                canvas.text(cos[0], message, size=5.5)
        return None

    elif cls == "WELD":
        # 焊点符号由焊点阶段画；此处再描本体线会在每个焊点下多一条线，
        # socket weld 变成"点上有线"。长跨焊缝（两端相距远超容差，PHWR
        # -22915 实锤 500mm）也不描：跨距是坐标错位不是缺失直管（用户
        # 定稿 2026-12-12：焊点下面直接连三通），链式折叠回接头点后两
        # 端页面重合，画线即无中生有。
        if len(eps) >= 2:
            return _v2_mid(eps[0], eps[1])
        return eps[0] if eps else (cos[0] if cos else None)

    else:
        if len(eps) >= 3 and _v2_len(_v2_sub(eps[1], eps[0])) > 1e-6:
            # 未知多口件（≥3 端点）：画 NC 式箱体（Isogen NC 符号——矩形箱
            # 体，两端接点+上下 tap）；第 3 个起的其余端点从箱体中心各拉一条
            # tap 线到真实坐标。
            a, b = eps[0], eps[1]
            u = _v2_norm(_v2_sub(b, a))
            ep3 = comp.end_points
            run3 = (tuple(ep3[1].xyz[i] - ep3[0].xyz[i] for i in range(3))
                    if len(ep3) >= 2 else None)
            v = (_across_v(proj, run3, ep3[0].xyz, u) or _v2_perp(u))
            ln = max(_v2_len(_v2_sub(b, a)), 4.0)
            mid = _v2_mid(a, b)
            h = 4.5
            corners = [
                _v2_add(mid, _v2_add(_v2_scale(u, ln / 2), _v2_scale(v, h / 2))),
                _v2_add(mid, _v2_add(_v2_scale(u, ln / 2), _v2_scale(v, -h / 2))),
                _v2_add(mid, _v2_add(_v2_scale(u, -ln / 2), _v2_scale(v, -h / 2))),
                _v2_add(mid, _v2_add(_v2_scale(u, -ln / 2), _v2_scale(v, h / 2))),
            ]
            canvas.polyline([*corners, corners[0]], width=0.45)
            for tap in eps[2:]:
                canvas.line(mid, tap, width=0.45)
            return mid
        if len(eps) >= 2:
            canvas.line(eps[0], eps[1], width=0.45)
            return _v2_mid(eps[0], eps[1])
        if eps and cps:
            canvas.line(eps[0], cps[0], width=0.45)
            return cps[0]
        if cos:
            canvas.dot(cos[0], r=0.7)
            return cos[0]

    return None


def _draw_bar(canvas: _Canvas, centre: Vec2, axis: Vec2, half_len: float,
              width: float = 0.45) -> None:
    """Cross-bar across ``axis`` at ``centre`` (flange/gasket face marks)."""
    perp = _v2_perp(axis)
    a = _v2_add(centre, _v2_scale(perp, half_len))
    b = _v2_add(centre, _v2_scale(perp, -half_len))
    canvas.line(a, b, width=width)


# How much better one candidate axis must score to beat the fixed preference
# order. See _iso_cross_dir -- this is a tie band, not a float epsilon.
_ISO_CROSS_TIE_BAND = 1e-3


def _iso_cross_dir(proj: Projector, run: Vec2) -> Vec2:
    """A projected world axis to draw across ``run``, on an isometric plane.

    Screen-perpendicular bars read as flat marks pasted onto an isometric
    picture; the world axis most nearly perpendicular puts the bar on an iso
    plane at 30 degrees. Elevation first so a flange on any horizontal run
    draws upright; the tie band must stay wide -- runs along an iso axis leave
    the other two axes scoring identically, so ties decide by fixed order.
    """
    dirs = _axis_screen_dirs(proj)
    best, best_score = None, 0.0
    for d in (dirs[2], dirs[0], dirs[1]):
        score = abs(d[0] * run[1] - d[1] * run[0])   # |cross| = perpendicularity
        if score > best_score + _ISO_CROSS_TIE_BAND:
            best, best_score = d, score
    if best is None:
        return _v2_perp(run)
    return best


# How far back from the gasket face the black face bar stands, in page mm --
# opens a black|white|black gap on a bolted pair that reads as the gasket.
_FLANGE_GASKET_GAP_MM = 0.55


def _draw_flso_block(canvas: _Canvas, proj: Projector, at: Vec2, u_in: Vec2,
                     h: float, run3: tuple | None = None, wp: tuple | None = None,
                     dashed: bool = False, width: float = 0.2) -> None:
    """FLSO 同款法兰方块：跨管轴的窄描边矩形（沿轴总宽 0.18·h，同 FLSO
    符号 100/550 比例、stroke 轮廓形态），从端面沿 u_in（指向本体）伸入；
    横向与符号库 FLSO 同规则（_across_v：管轴分量最小的世界轴投影，与
    管轴呈 60/120 度的等轴测斜置，回退页面垂直）——不能用粗线段填充
    （线宽方向恒垂直线段，画不出斜置矩形，PDF 里成粗杠）也不用
    _iso_cross_dir（法兰杠横杠规则，水平管给页面竖直）。先白 wipe 掉
    方块占位段的本体线——管线退到方块根部——再画描边方块。
    双后端：白填充走 canvas.pdf.polygon(style="F")，PDF/Scene 同名接口。"""
    ln = _v2_len(u_in)
    u = _v2_scale(u_in, 1.0 / ln) if ln > 1e-9 else (1.0, 0.0)
    across = _across_v(proj, run3, wp, u) or _v2_perp(u)
    w = 0.09 * h
    hh = h / 2.0
    corners = [
        _v2_add(at, _v2_scale(across, hh)),
        _v2_add(_v2_add(at, _v2_scale(u, 2 * w)), _v2_scale(across, hh)),
        _v2_add(_v2_add(at, _v2_scale(u, 2 * w)), _v2_scale(across, -hh)),
        _v2_add(at, _v2_scale(across, -hh)),
    ]
    if dashed:
        for i in range(4):
            canvas.dashed(corners[i], corners[(i + 1) % 4], width=width)
        return
    # 白 wipe：矩形四周外扩 0.25mm 的纯白填充多边形，盖掉穿入的本体线
    pad = 0.25
    centre = _v2_add(at, _v2_scale(u, w))
    wipe = []
    for c in corners:
        d = _v2_sub(c, centre)
        dl = _v2_len(d) or 1.0
        wipe.append(_v2_add(c, _v2_scale(d, pad / dl)))
    with canvas.pdf.local_context():
        canvas.pdf.set_fill_color(255, 255, 255)
        canvas.pdf.polygon([(p[0], p[1]) for p in wipe], style="F")
    # 方块本体：4 边描边（同 FLSO 符号 stroke 形态）；端口符号蓝（用户定稿
    # 2026-12-17），合并图让位管线色——虚线幻影分支不传色=跟当前描色
    # （用户定稿 2026-12-19「保持现状」）
    for i in range(4):
        canvas.line(corners[i], corners[(i + 1) % 4], width=width, record=False,
                    color=_paint_color(proj, SYMBOL_COLOR))


# 本图已贴 SWF 承插标记的图面点：焊点路径与端口延后任务双入口去重——
# 同一承插接缝只贴一枚（焊点路径在组件循环后先画占集，端口任务查集跳过）。
# 全图配色（用户定稿 2026-12-17）：实际存在的符号笔画蓝、直管/弯头/三通
# 实线笔画红，其余一律黑。幻影/虚线件（跨图边界副本、邻图幻影、接图短管）
# 一律黑色（定稿 2026-12-21「幻影统一黑色」）：_draw_component 判
# cont_copy 时先把描色覆盖成黑，合并图分色循环内也不再跟管线色；循环外
# 公共虚线（接图短管/邻图幻影/终点盒）画在恢复黑之后恒黑。
SYMBOL_COLOR = (0, 0, 255)
RUN_COLOR = (255, 0, 0)

# 小口径（≤2"）直管/三通腿/弯头腿红色细线（定稿 2026-12-21）：INCH 口径
# ≤2"、MM 口径 ≤50（2"=DN50，按 50 判而不除 25.4 成 50.8），2" 含阈值；
# 线宽 0.3（定稿 2026-12-21 由 0.2 调为 0.3）。幻影/边界副本 cont_copy 仍走黑色虚线 0.2
# （各分支先行分流），不参与本规则。
_SMALL_BORE_MAX_IN = 2.0
_SMALL_BORE_MAX_MM = 50.0
_SMALL_BORE_LINE_W = 0.3
_RUN_LINE_W = 0.55


def _is_small_bore(bore: float | None, units_bore: str) -> bool:
    """该孔径是否 ≤2"（INCH ≤2 / MM ≤50；缺孔径返回 False，按原粗线画）。"""
    if bore is None:
        return False
    if units_bore.startswith("MM"):
        return bore <= _SMALL_BORE_MAX_MM + 1e-6
    return bore <= _SMALL_BORE_MAX_IN + 1e-6


def _leg_line_width(bore: float | None, units_bore: str) -> float:
    """直管/管件腿线宽：≤2" 红色细线，其余维持 0.55。"""
    return _SMALL_BORE_LINE_W if _is_small_bore(bore, units_bore) else _RUN_LINE_W


def _paint_color(proj, base):
    """管线分色模式（合并图）下返回 None——笔画跟随管线色，不染红蓝。"""
    return None if getattr(proj, "pipeline_colors", False) else base

_SWF_MARKED: list[Vec2] = []


def _draw_swf_block(canvas: _Canvas, proj: Projector, at: Vec2, u_in: Vec2,
                    h: float, run3: tuple | None = None,
                    wp: tuple | None = None) -> bool:
    """SW 端口贴附 SWF 库符号（承插焊插座标记）。

    SWF 出入口同点（收笔 X≈0），走不进 _draw_symbol_2pt 的 span 门槛
    （span≈0 拒画）——按端口贴附专用画法：符号 X 轴映射 u_in（口朝插
    入件张口，承插杯身留在端口件侧），整体高 h（法兰杠宽度体系），横向
    _across_v 等轴测斜向族（同 FLSO 方块），描边 record=False（骑在管
    线上，不扰动尺寸布点）。图面 2.5mm 内已贴过（焊点吸附位移同级）或
    符号缺失返回 False，焊点路径借此回退手绘括号。
    """
    for w in _SWF_MARKED:
        if _v2_len(_v2_sub(at, w)) < 2.5:
            return False
    try:
        found = find_symbol_full("SWF")
    except Exception:
        found = None
    if not found or not found[0]:
        return False
    sym, _orient, _stop = found
    ln = _v2_len(u_in)
    u = _v2_scale(u_in, 1.0 / ln) if ln > 1e-9 else (1.0, 0.0)
    across = _across_v(proj, run3, wp, u) or _v2_perp(u)
    ys = [c for seg in sym for c in (seg[1], seg[3])]
    perp = (max(ys) - min(ys)) if ys else 0.0
    if perp <= 1e-9:
        return False
    s = h / perp
    for x1, y1, x2, y2 in sym:
        a = _v2_add(at, (u[0] * x1 * s + across[0] * y1 * s,
                         u[1] * x1 * s + across[1] * y1 * s))
        b = _v2_add(at, (u[0] * x2 * s + across[0] * y2 * s,
                         u[1] * x2 * s + across[1] * y2 * s))
        canvas.line(a, b, width=0.2, record=False,
                    color=_paint_color(proj, SYMBOL_COLOR))
    _SWF_MARKED.append(at)
    return True


def _flange_bar_height(proj, doc, comp, bar_mm: float) -> float:
    """法兰记号高度：按比例=孔径正比（同法兰杠），NTS=固定 bar_mm。"""
    if bool(getattr(proj, "proportional", False)):
        bore_in = _bore_to_in(comp.bore, doc.units_bore)
        if bore_in is not None:
            return 2 * _bore_half_w(bore_in) * _flange_face_ratio(bore_in)
    return bar_mm


def _draw_gasket_mate_blocks(canvas: _Canvas, proj: Projector,
                             doc: PcfDocument, comp: Component,
                             eps: list[Vec2], bar_mm: float) -> None:
    """垫片接点补块：GASKET 只出现在螺栓法兰连接，两侧邻件若是手绘的
    复合弯头/三通（自带整体法兰端、无独立 FLANGE 件）则在该端面画 FLSO
    方块；变径/阀/仪表/直管不补。"""
    tol = geometry.model_tolerance(doc)
    ends = comp.end_points[:2]
    for i, e3 in enumerate(ends):
        # 邻件取**最近**命中而非文档序首个：垫片厚 ~3mm、模型容差 6.2mm，
        # 两个端面常同时落在弯头与邻管容差内——首命中会把两端都判给同
        # 一侧（OG-17005 弯头端面方块缺失即此因），最近距离才分得清侧面
        mate = None
        mate_d = None
        for o in doc.real_components():
            if o is comp or o.type.upper() in ("GASKET", "BOLT"):
                continue
            opts = o.all_points()
            if not opts:
                continue   # 无坐标记录（MESSAGE/坏点行）不参与最近邻匹配
            d = min(geometry.dist(q.xyz, e3.xyz) for q in opts)
            if mate is None or d < mate_d:
                mate, mate_d = o, d
        if (mate is None or mate_d > tol or mate.is_continuation_copy()
                or mate.material_excluded()):
            continue
        if classify(mate.type, mate.skey) not in ("ELBOW", "TEE"):
            continue
        other = ends[1 - i]
        run3 = (e3.x - other.x, e3.y - other.y, e3.z - other.z)
        _draw_flso_block(canvas, proj, eps[i],
                         _v2_sub(eps[i], eps[1 - i]),
                         _flange_bar_height(proj, doc, comp, bar_mm),
                         run3, e3.xyz)


def _draw_flange(canvas: _Canvas, proj: Projector, e0: Vec2, e1: Vec2,
                 comp: Component, face_first: bool, bar_mm: float) -> None:
    """Flange body plus one long iso-plane bar just behind the gasket face.

    Bar on the flanged end only (welded end already has its weld dot), ~2x a
    dimension offset long; body stops _FLANGE_GASKET_GAP_MM short of the face
    with an unrecorded white knockout across it -- on a bolted pair that draws
    black|white|black, reading as the gasket.
    """
    face, back = (e0, e1) if face_first else (e1, e0)
    run = _v2_norm(_v2_sub(face, back))
    if run == (0.0, 0.0):
        run = (1.0, 0.0)
    # A flange drawn shorter than the gap itself keeps its full body: better
    # a joint with no gasket gap than a flange with no body.
    gap = (_FLANGE_GASKET_GAP_MM
           if _v2_len(_v2_sub(face, back)) > 3 * _FLANGE_GASKET_GAP_MM else 0.0)
    bar_at = _v2_sub(face, _v2_scale(run, gap))
    canvas.line(back, bar_at, width=0.55)
    across = _iso_cross_dir(proj, run)
    half = bar_mm / 2
    if is_slip_on_flange(comp.description):
        half *= 1.15
    # Knock the joint clear first, so a neighbour drawn earlier through this
    # point cannot fill the gasket gap in.
    with canvas.pdf.local_context():
        canvas.pdf.set_draw_color(255, 255, 255)
        canvas.line(_v2_add(face, _v2_scale(across, half)),
                    _v2_add(face, _v2_scale(across, -half)),
                    width=_FLANGE_GASKET_GAP_MM * 0.9, record=False)
    a = _v2_add(bar_at, _v2_scale(across, half))
    b = _v2_add(bar_at, _v2_scale(across, -half))
    canvas.line(a, b, width=0.6)
    if "BLIND" in comp.type.upper() or "blind" in (comp.description or "").lower():
        # Blind: nothing passes, so double the face bar.
        offset = _v2_scale(run, -0.9)
        canvas.line(_v2_add(a, offset), _v2_add(b, offset), width=0.6)


_GASKET_GAP_MM = 0.6    # 法兰符号与配合面之间的垫片间隙（图面视觉厚度）

# 本轮渲染中已画出的"端点重合法兰"接带（top=光面端, exit=焊端, uu=轴向），
# 供焊点吸附（焊点应落在法兰带上而不是模型投影的空隙里）
_FLANGE_BANDS: list = []
# _flange_band 记忆化缓存：(id(comp), pre) → 结果。直管修剪循环每根管×
# 每个法兰都要问一次接带，不缓存时 O(管×法兰×全组件) 三重扫描。
_FLANGE_BAND_CACHE: dict[tuple[int, bool], tuple | None] = {}

# 非重合法兰的焊端锚点（页坐标）：焊点圆点吸附用，每张图重置
_FLANGE_WELDS: list[Vec2] = []

# 非管件占位点（页坐标, 组件 id）：符号生长避让用，每张图重置。
# PIPE/WELD/BOLT/GASKET 不登记——它们与零件同轴相邻，会把生长空间全锁死。
_NONPIPE_PAGE_PTS: list[tuple[Vec2, int]] = []


def _rider_edge_anchor(comp: Component, projector: "Projector") -> Vec2 | None:
    """骑管件锚点：所在直管两端页位按 t 插值（撑长后自然落位线中部）。"""
    pts = ([p.xyz for p in comp.connection_points()]
           or [p.xyz for p in comp.co_ords])
    edge = _RIDER_EDGE.get(pts[0]) if pts else None
    if edge is None:
        return None
    a = projector.page(edge[0])
    b = projector.page(edge[1])
    t = edge[2]
    return (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t)


def _growth_room(p: Vec2, direction: Vec2, own_id: int | None = None) -> float:
    """符号端点 p 沿 direction 可生长的图面距离（mm）。

    直接焊接的邻件（占位点贴着 p）锁死返回 0；隔管邻件留 1.5mm 净距；
    无遮挡返回 1e9。组件自身端点按 own_id 排除。
    """
    best = 1e9
    for (qx, qy), cid in _NONPIPE_PAGE_PTS:
        if own_id is not None and cid == own_id:
            continue
        dx, dy = qx - p[0], qy - p[1]
        proj = dx * direction[0] + dy * direction[1]
        if proj <= -0.3 or proj >= best + 0.8:   # 只看前方（含贴身焊接点）
            continue
        lat = abs(dx * direction[1] - dy * direction[0])
        if lat > 2.5:
            continue
        if proj < 0.8:            # 贴身：焊接邻件，锁死
            return 0.0
        best = proj - 1.5
    return max(best, 0.0)


def _grown_leg_end(end: Vec2, corner: Vec2, natural: float = _SCHEMATIC_LEG_MM,
                   own_id: int | None = None) -> Vec2:
    """弯头/三通腿从 corner 向 end 外延到示意腿长，受邻件空间限制。"""
    d = _v2_sub(end, corner)
    ln = _v2_len(d)
    if ln <= 1e-9 or ln >= natural:
        return end
    u = (d[0] / ln, d[1] / ln)
    grow = min(natural - ln, _growth_room(end, u, own_id))
    return _v2_add(end, _v2_scale(u, grow)) if grow > 0 else end


def _flange_band(proj, doc, comp, flange_face_pts, pre: bool = False):
    """端点重合法兰（平焊等）的接带布局：(top, exit, uu) 或 None。

    top = 光面端（从配合面向管侧退 _GASKET_GAP_MM）；exit = 焊端（越过焊点
    0.6mm）；uu = 从接头指向管道远端的单位轴向。主管端点/焊点应修剪·吸附
    到 exit——实现"主管接焊端、阀门空开光面端"的接头布局。
    pre=True 供 _symbol_face_offsets 预计算：全部用无偏移投影
    （apply_offset=False），在连接点偏移合并之前建立基准。
    """
    eps3 = comp.end_points
    if len(eps3) < 2:
        return None
    _key = (id(comp), pre)
    if _key in _FLANGE_BAND_CACHE:
        return _FLANGE_BAND_CACHE[_key]
    pp = (lambda p: proj.page(p, apply_offset=False)) if pre else proj.page
    e0 = pp(eps3[0].xyz)
    e1 = pp(eps3[1].xyz)
    if _v2_len(_v2_sub(e1, e0)) >= 0.5:
        _FLANGE_BAND_CACHE[_key] = None
        return None
    best = None
    try:
        for c in doc.real_components():
            if classify(c.type, c.skey) != "PIPE" or len(c.end_points) < 2:
                continue
            p0 = pp(c.end_points[0].xyz)
            p1 = pp(c.end_points[1].xyz)
            near, far = ((p0, p1) if _v2_len(_v2_sub(p0, e0))
                         <= _v2_len(_v2_sub(p1, e0)) else (p1, p0))
            dn = _v2_len(_v2_sub(near, e0))
            if dn < 2.0 and (best is None or dn < best[0]):
                best = (dn, near, far)
    except (TypeError, ValueError, AttributeError, IndexError,
            ZeroDivisionError) as e:
        # 收窄捕获：意外异常不再静默吞掉；且失败不写缓存，下次调用
        # 重试——旧写法把 None 缓存住，接带会被永久画丢且无迹可查
        print(f"警告: 法兰接带计算异常 {comp.type}: {e}", file=sys.stderr)
        return None
    if best is None or _v2_len(_v2_sub(best[2], e0)) <= 1.0:
        _FLANGE_BAND_CACHE[_key] = None
        return None
    weld = best[1]
    uu = _v2_norm(_v2_sub(best[2], weld))
    fpt = (flange_face_pts or {}).get(id(comp))
    if fpt is not None:
        face = pp(fpt)
        top = _v2_add(face, _v2_scale(uu, _GASKET_GAP_MM))
    else:
        top = _v2_add(weld, _v2_scale((-uu[0], -uu[1]), 1.2))
    span = max(_v2_len(_v2_sub(weld, top)) + 0.6, 1.2)
    band = (top, _v2_add(top, _v2_scale(uu, span)), uu)
    _FLANGE_BAND_CACHE[_key] = band
    return band


def _across_v(proj: "Projector | None", run3: tuple | None,
              wp: tuple | None, u: Vec2) -> Vec2 | None:
    """垂直于管轴的世界轴的图面投影。

    优先取管轴分量最小的世界轴：纯 X/Y/Z 管仍沿用原来的横轴规则，
    X/Z 空间斜管则稳定跨 Y。不能用“最大分量”决定横轴——理论等长的
    两个斜管分量只要有浮点尾数差，阀与法兰就会跨到不同世界轴。
    排序前先把主轴万分之一以下的分量归零：纯轴管两端坐标常带
    0.001mm 级浮点尾差（如 run3=(0.001,-178,0)），不量化会让 Z 排到
    X 之前、符号横向被竖直轴接管，与相邻法兰/管口的横向族不一致。
    归零之外再按主轴千分位相对量化：45° 平面斜管 X/Y 理论相等、
    尾数差 0.001 同样会打破平票（SI-14011 球阀 26 跨到 Y 而同图纯 Z
    立管球阀跨 X，页面同为竖直管但阀腿一左一右实锤）——量化成平票
    后按轴序稳定取 X，与立管的横轴族一致。
    """
    if proj is None or run3 is None or wp is None:
        return None
    main = max(abs(c) for c in run3) if run3 else 0.0
    if main > 0:
        weights = tuple(
            0.0 if abs(c) <= main * 1e-4
            else round(abs(c) / main, 3) * main
            for c in run3)
    else:
        weights = (0.0, 0.0, 0.0)
    for axis in sorted(range(3), key=lambda i: (weights[i], i)):
        across = tuple(1.0 if i == axis else 0.0 for i in range(3))
        # 点偏移只平移最终图面位置；方向两点必须同时取原始投影，
        # 否则单侧偏移会被误算成旋转。
        a2 = proj.page(wp, apply_offset=False)
        b2 = proj.page((wp[0] + across[0], wp[1] + across[1], wp[2] + across[2]),
                       apply_offset=False)
        dx, dy = b2[0] - a2[0], b2[1] - a2[1]
        ln = (dx * dx + dy * dy) ** 0.5
        if ln <= 1e-12:
            continue
        vv = (dx / ln, dy / ln)
        # 跨向与管轴的张角门槛 |vv·u|<0.7（≈45°）：符号基 bx=u、by=v 两个
        # 近共线向量会把仿射剪切压扁成乱线（45° 管前置 skew 后管轴与 Z
        # 轴投影仅差 10°，旧阈值 0.99/8° 差一点拦不住，SI-14011 球阀/
        # 法兰符号崩坏实锤）。等轴测轴间 60/120° 的正常跨向 |dot|≤0.5
        # 不受影响。
        if abs(vv[0] * u[0] + vv[1] * u[1]) < 0.7:
            return vv
    return None


_VALVE_OPS: dict[str, str] | None = None


def _valve_operators() -> dict[str, str]:
    """阀体 SKEY -> 阀柄 SKEY 映射（symbols/operators.json）。

    阀体与阀柄在符号库里是两个独立符号（柄需要按 SPINDLE-DIRECTION
    单独适配朝向，不能并进阀体几何）。by_skey 键支持 "VV**" 形式
    （** = 两个端接字符），"default" 兜底所有未列出的阀门。
    """
    global _VALVE_OPS
    if _VALVE_OPS is None:
        ops: dict[str, str] = {}
        try:
            from .asc_symbols import _candidate_dirs
            for d in _candidate_dirs():
                p = d / "operators.json"
                if p.is_file():
                    data = json.loads(p.read_text(encoding="utf-8"))
                    ops.update(data.get("by_skey") or {})
                    if data.get("default"):
                        ops.setdefault("**", data["default"])
                    break
        except (OSError, ValueError):
            pass
        _VALVE_OPS = ops
    return _VALVE_OPS


def _valve_operator_skey(skey: str | None) -> str | None:
    """阀柄 SKEY：operators.json 显式映射优先（带 ** 前缀通配），其次
    ASC 符号库厂商配对（501 行第 2 名，如 `501 VB 03SP` → VB** 挂杠杆
    03SP），最后落 default。"""
    if not skey:
        return None
    ops = _valve_operators()
    s = skey.upper()
    for pat, op in ops.items():
        p = pat.upper()
        if p == "**":
            continue
        if (p.endswith("**") and s.startswith(p[:-2])) or p == s:
            return op
    paired = operator_skey_of(s)
    if paired:
        return paired
    return ops.get("**")


def _skey_draws_nothing(skey: str | None) -> bool:
    """空 skey：符号库命中且全零长笔画（Isogen NULL 惯例，含别名表）。

    「找到了空符号」= 有意整件不画（按已画成功处理），与「查不到符号」
    = 回退手绘是两条路——零长符号曾与扁平退化符号一起被 span/perp 保护
    拦去走手绘，把两种语义混为一谈，此函数把空画判定独立出来。
    """
    global _EMPTY_CACHE_LIB
    if not skey:
        return False
    lib = load_symbols()
    if _EMPTY_CACHE_LIB is not lib:
        # 符号库重载（load_symbols(force=True) 换新表对象）后旧判定过期：
        # 编辑 .asc 把零长符号改成有形，缓存不清会永久按空画跳过整件
        _EMPTY_SKEY_CACHE.clear()
        _EMPTY_CACHE_LIB = lib
    key = skey.strip().upper()
    hit = _EMPTY_SKEY_CACHE.get(key)
    if hit is None:
        found = find_symbol_full(key)
        sym = found[0] if found else None
        hit = bool(sym) and all(
            s[0] == s[2] and s[1] == s[3] for s in sym)
        _EMPTY_SKEY_CACHE[key] = hit
    return hit


_EMPTY_SKEY_CACHE: dict[str, bool] = {}
_EMPTY_CACHE_LIB = None   # 空画判定缓存对应的符号表对象（身份比对失效）


def _stub_anchor_component(comp) -> bool:
    """挂点类元件（整件不画、BRANCH1 吸附主管、挂点焊三态、不建示意腿）。

    两路判定：①空符号 SKEY（TESO 等，数据驱动见 _skey_draws_nothing，
    Isogen NULL 惯例）；②类型串 TEE-SET-ON（用户定稿 2026-12-23「按类型
    来」：S3D 对 set-on 常写 TEBW 等普通三通 SKEY，TEBW 符号跟着画三通
    体也是错——set-on 无标准形体，图面由主管+支管+挂点焊表达；以后看
    情况可再扩 CROSS-SET-ON 等同族）。"""
    if comp.skey and _skey_draws_nothing(comp.skey):
        return True
    t = (comp.type or "").upper().replace("_", "-")
    return t.startswith("TEE-SET-ON")


# ----------------------------- 坡度标注 -----------------------------
# 缓坡管（重力流设计坡度，如 1000-OG-17003 的 1:333.3、DWC 32165 长线
# 的 1:542）在轴测图面上与水平管不可分辨（1:500 投影倾角 <0.1°），图面
# 按不斜画，但管旁要注释坡度三角符号和坡度比例。检测窗口 1:1000 ≤ 陡度
# < 1:100：上限之外是正常斜管（投影已可辨），下限之外不标（2026-12-11
# 用户定稿从 1:10000 收紧——比 1:1000 更平的缓坡不注；含换算/浮点噪声段）。
_SLOPE_MAX = 0.01         # 陡度上限 1:100
_SLOPE_MIN = 1e-3         # 陡度下限 1:1000（2026-12-11 定稿，原 1:10000）
_SLOPE_GAP_MM = 4.0       # 标注离管中线的页面法向距离
_SLOPE_FONT = 7.0         # 比例文字字号（基准字号略小一号）


def _slope_tag_runs(comps: list[tuple[Component, str]],
                    ) -> list[tuple[Vec3, Vec3, float]]:
    """坡度管段收集 + 共直线分组：返回 (起点, 终点, 陡度)。

    续接合并：与上一条链端点相接（1mm 容差，任一向）、坡度同级
    （相对差 <5%）且方向平行（|dot|≥0.999，拐弯不并）时并入该链。
    共直线分组（用户定稿 2026-12-17）：同一条直线上的坡度必然相同，
    标最长一处即达意——链方向平行且两端点到组内锚链所在直线横距
    ≤1mm 的归同组，组内只留三维最长一条（并列取文档序在前）；拐弯
    的、平行有距的段不共线，各标各的。分组纯按几何，跨管线引用落在
    同一直线上的段同样只标一处。
    """
    def unit(v: Vec3) -> Vec3:
        l = math.hypot(*v)
        return (v[0] / l, v[1] / l, v[2] / l)

    def line_dist(p: Vec3, a: Vec3, d: Vec3) -> float:
        """p 到过 a、方向 d 直线的横距。"""
        w = (p[0] - a[0], p[1] - a[1], p[2] - a[2])
        t = w[0] * d[0] + w[1] * d[1] + w[2] * d[2]
        return math.hypot(w[0] - t * d[0], w[1] - t * d[1], w[2] - t * d[2])

    runs: list[tuple[Vec3, Vec3, float]] = []
    dirs: list[Vec3] = []
    for c, _ref in comps:
        if classify(c.type, c.skey) != "PIPE" or len(c.end_points) < 2:
            continue
        if c.is_continuation_copy() or c.material_excluded():
            continue   # 对侧图纸边界件在本图只是虚线示意副本（VT522730011：
            # 坡度三角贴 12mm 黑虚线画，视觉上与实体主链呈 60° 像"垂直"），
            # 坡度随实体段标在邻图——同仪表位号圈"幻影副本不标"惯例
        a, b = c.end_points[0].xyz, c.end_points[1].xyz
        run = math.hypot(b[0] - a[0], b[1] - a[1])
        dz = abs(b[2] - a[2])
        if run < 1e-9 or dz < 1e-9:
            continue
        slope = dz / run
        if not (_SLOPE_MIN <= slope < _SLOPE_MAX):
            continue
        if runs:
            pa, pb, ps = runs[-1]
            if abs(slope - ps) / ps < 0.05:
                d_new = unit((b[0] - a[0], b[1] - a[1], b[2] - a[2]))
                d_old = dirs[-1]
                if abs(d_old[0] * d_new[0] + d_old[1] * d_new[1]
                       + d_old[2] * d_new[2]) >= 0.999:
                    if math.hypot(pb[0] - a[0], pb[1] - a[1],
                                  pb[2] - a[2]) < 1.0:
                        runs[-1] = (pa, b, ps)
                        continue
                    if math.hypot(pb[0] - b[0], pb[1] - b[1],
                                  pb[2] - b[2]) < 1.0:
                        runs[-1] = (pa, a, ps)
                        continue
                    if math.hypot(pa[0] - b[0], pa[1] - b[1],
                                  pa[2] - b[2]) < 1.0:
                        runs[-1] = (pb, a, ps)
                        continue
                    if math.hypot(pa[0] - a[0], pa[1] - a[1],
                                  pa[2] - a[2]) < 1.0:
                        runs[-1] = (pb, b, ps)
                        continue
        runs.append((a, b, slope))
        dirs.append(unit((b[0] - a[0], b[1] - a[1], b[2] - a[2])))

    # 共直线分组：方向平行且两端点都落在锚链所在直线上（横距 ≤1mm）
    groups: list[tuple[Vec3, Vec3, list[int]]] = []   # (锚点, 方向, 链号)
    for i, ((a, _b, _s), d) in enumerate(zip(runs, dirs)):
        for ga, gd, idx in groups:
            if (abs(gd[0] * d[0] + gd[1] * d[1] + gd[2] * d[2]) >= 0.999
                    and line_dist(a, ga, gd) <= 1.0):
                idx.append(i)
                break
        else:
            groups.append((a, d, [i]))

    def length(i: int) -> float:
        a, b, _s = runs[i]
        return math.hypot(b[0] - a[0], b[1] - a[1], b[2] - a[2])

    best = [max(g[2], key=lambda i: (length(i), -i)) for g in groups]
    return [runs[i] for i in sorted(best)]


def _draw_slope_tags(canvas: _Canvas, projector: Projector,
                     comps: list[tuple[Component, str]]) -> None:
    """缓坡管管旁注释：坡度三角（斜边沿管方向）+ "1:N" 比例文字。

    三角底边 5mm、高 2.5mm，是示意图不按真实坡度画（1:500 按真实比例
    只有 0.02mm；2026-12-10 从 7×3.5 缩小，用户嫌大）；比例 N 由管段
    两端模型坐标实测、四舍五入到整数。放管中线法向 4mm 处（贴管；不
    避让尺寸标注）。方向语义：长边从低点指向高点（按世界 z 排向，与
    PCF 端点记录顺序无关），短边取世界 **XOY 平面内**垂直于管子水平投影
    的方向按等轴测投影——三角与比例文字躺水平面、不取图面竖直（用户
    定稿 2026-12-10；此前取「管道-竖直平面内垂直」方向，水平管退化成
    图面竖直被否）。**短边立低端**（用户定稿 2026-12-10：短边
    立高端时比例文字随短边落在离主管远的那一端；立低端后文字落近主管
    一侧），斜边自高端管侧落向低端外顶、指示下坡。文字用 iso_text
    斜切到「长边-短边」平面上，字高方向随短边、与三角一致且固定背离
    管线（字底朝主管，选错符号时整体转 180° 翻正，定稿 2026-12-10）；
    从短边沿长边方向往外滑至带内缘越过低端 0.3mm，落在三角外近低端
    （定稿 2026-12-10）。
    """
    runs = _slope_tag_runs(comps)
    if not runs:
        return
    with canvas.tagged("slope-tags"):
        for a, b, slope in runs:
            if a[2] > b[2]:                 # 底边固定从低点指向高点：短边立
                a, b = b, a                 # 低端，文字落近主管侧
            pa, pb = projector.page(a), projector.page(b)
            mx, my = (pa[0] + pb[0]) / 2, (pa[1] + pb[1]) / 2
            dx, dy = pb[0] - pa[0], pb[1] - pa[1]
            ln = math.hypot(dx, dy) or 1.0
            ux, uy = dx / ln, dy / ln           # 长边：页面管方向（低→高）
            nx, ny = -uy, ux                    # 页面法向（贴管偏移/朝向判定）
            # 短边方向 = 世界 XOY 平面内垂直于管子水平投影的方向（用户定稿
            # 2026-12-10：三角与比例文字首选非竖直、躺水平面——此前取
            # 「管道-竖直平面内垂直管子」方向，水平管投影成图面竖直被否）。
            # 等轴测不保角，投影后与长边夹角由轴向映射决定（120°/60°）。
            d3 = (b[0] - a[0], b[1] - a[1], b[2] - a[2])
            l3 = math.sqrt(d3[0] ** 2 + d3[1] ** 2 + d3[2] ** 2) or 1.0
            d3 = (d3[0] / l3, d3[1] / l3, d3[2] / l3)
            hl = math.hypot(d3[0], d3[1])
            if hl < 1e-9:                       # 近竖直管：退回页面法向兜底
                vx, vy = -uy, ux
            else:
                n3 = (-d3[1] / hl, d3[0] / hl, 0.0)
                r0 = projector.raw(a)
                r1 = projector.raw((a[0] + n3[0], a[1] + n3[1], a[2]))
                vl = math.hypot(r1[0] - r0[0], r1[1] - r0[1]) or 1.0
                vx, vy = (r1[0] - r0[0]) / vl, (r1[1] - r0[1]) / vl
                if vx * nx + vy * ny < 0:       # 尖顶朝背离管线一侧
                    vx, vy = -vx, -vy
            ox, oy = mx + nx * _SLOPE_GAP_MM, my + ny * _SLOPE_GAP_MM
            base1 = (ox - ux * 2.5, oy - uy * 2.5)      # 低端：短边立这端，
            base2 = (ox + ux * 2.5, oy + uy * 2.5)      # 高端                # 文字随短边落近主管侧
            apex = (base1[0] + vx * 2.5, base1[1] + vy * 2.5)
            canvas.line(base1, base2, width=0.2)
            canvas.line(base1, apex, width=0.2)
            canvas.line(apex, base2, width=0.2)
            n = round(1.0 / slope)
            # 文字斜切到「管长边-短边」平面上（字高方向随短边，baseline 沿长边），
            # 不用纯旋转——纯旋转字高恒竖直，与短边方向不一致。
            along, up = _iso_text_frame((ux, uy), (vx, vy))
            # 字底永远朝主管（用户定稿 2026-12-10）：字高方向固定背离
            # 管线（与三角尖顶同侧）。_iso_text_frame 按非镜像+读序选符
            # 号，个别朝向会把字底翻到外侧——此时 along/up 同取负号整体
            # 转 180°（行列式不变、字形不镜像，读序沿新基线仍然正确）。
            if up[0] * nx + up[1] * ny < 0:
                along = (-along[0], -along[1])
                up = (-up[0], -up[1])
            # 落位（用户定稿 2026-12-10）：沿长边方向从短边「往外」滑，
            # 直到文字带（含白底框）靠三角一侧的内缘越过低端基端 0.3mm。
            # 内缘 = 带四角沿 u 的最大投影——字高方向与长边呈 60/120°、
            # 对 u 有分量，不能只按字串半宽算（字带比小三角长，滑半底长
            # 会重新盖住短边）。往里滑会压到三角边，已弃。
            label = f"1:{n}"
            # 先定字号再测宽：get_string_width 按后端当前字体度量，
            # 不 set_font 会拿到上次绘制残留字号的宽度。
            canvas.pdf.set_font("Helvetica", size=_SLOPE_FONT)
            half = canvas.pdf.get_string_width(label) / 2.0
            cap = _cap_height_mm(_SLOPE_FONT)
            mid = ((base1[0] + apex[0]) / 2, (base1[1] + apex[1]) / 2)
            tpos = (mid[0] - up[0] * cap / 2, mid[1] - up[1] * cap / 2)
            bw = half + 0.35
            umax = max((tpos[0] + s * bw * along[0] - d * up[0]) * ux
                       + (tpos[1] + s * bw * along[1] - d * up[1]) * uy
                       for s in (-1, 1) for d in (-(cap + 0.35), 0.35))
            slide = umax - (base1[0] * ux + base1[1] * uy) + 0.3
            if slide > 0:
                tpos = (tpos[0] - ux * slide, tpos[1] - uy * slide)
            canvas.iso_text(tpos, label, _SLOPE_FONT, along, up)


# ----------------------------- 等级分界 -----------------------------
# 连接件（焊点/螺栓/垫片/管接/夹紧）两侧管线等级（PIPING-SPEC）不同的接点，
# 在连接件处画垂直管轴的短粗横杠 + 两侧完整等级号（04CBDB13→04CBDB44）。
# 只在非比例模式画（用户定稿）：示意模式下焊缝两侧本是同一根线，等级换了
# 图上完全看不出来，必须标；按比例模式连接件本体（法兰/垫片缝）已可辨且
# 图面密度高，不加。
_SPEC_BREAK_KINDS = {"WELD", "BOLT", "GASKET", "COUPLING"}
_SPEC_BREAK_FONT = 5.0       # 小字等级号（尺寸数字 8pt，件号球标 7pt 档次之下）
# 分界线形态（用户定稿 2026-12-15）：像尺寸界线——只在尺寸标注所在的一侧，
# 自管壁起笔垂直管轴向外，末端越过尺寸线与尺寸文字再收笔；另一侧不画。
# 原先贴管的短粗横杠读作加粗的管子本体，现已改为单侧长线。
_SPEC_BREAK_GAP = 0.8        # 起笔离管壁的缺口（同尺寸界线）
_SPEC_BREAK_MIN = 12.0       # 最短（page mm）：越过默认 6mm 偏移的尺寸带
_SPEC_BREAK_CLEAR = 1.6      # 越过最外侧墨迹的余量
_SPEC_BREAK_MAX = 34.0       # 最长：太长的线读作图框线
_SPEC_BREAK_LINE_W = 0.35    # 线宽：尺寸界线量级，略加粗以区别于尺寸
_SPEC_BREAK_CORRIDOR = 10.0  # 量墨迹伸出量时沿管轴取的半宽（page mm）
# 文字框只按中心位置判定归属：沿管轴须贴近锚点，跨向须在尺寸带内；
# 取框的最近边伸出量（非远角点）。旧量法取远角点会被几十毫米外的
# 尺寸数字拉爆（实测 WT-32152 量到 63mm，线钳到上限横穿全图）。
_SPEC_BREAK_TEXT_ALONG_MAX = 6.0   # 文字中心沿管轴离锚点的最大距离
_SPEC_BREAK_BAND_MAX = 14.0        # 尺寸带外缘：中心跨向超过此值不算尺寸文字


def _spec_of(comp: Component) -> str | None:
    """组件的管线等级号；无字段或占位值返回 None。"""
    value = comp.get("PIPING-SPEC")
    if not value:
        return None
    value = value.strip().upper()
    if value in ("", "UNDEFINED", "NONE"):
        return None
    return value


def _comp_mid(comp: Component) -> Vec3 | None:
    """组件代表点：端点中点（管/管件都落在本体中段，侧向归属清晰）。"""
    pts = [p.xyz for p in (comp.end_points or comp.all_points())]
    if not pts:
        pts = [p.xyz for p in comp.centre_points] or \
              [p.xyz for p in comp.co_ords]
    if not pts:
        return None
    return (sum(p[0] for p in pts) / len(pts),
            sum(p[1] for p in pts) / len(pts),
            sum(p[2] for p in pts) / len(pts))


def _attach_run_dir(comp: Component, anchor: Vec3, tol: float) -> Vec3 | None:
    """组件在接点处的自身管轴方向（单位向量，自附着端指向本体）。

    带 CENTRE-POINT 的件（弯头拐点/三通中心/阀中点）取「附着端→中心」；
    直管/法兰等无中心点件取「附着端→另端」。不能用组件两端连线当管向：
    弯头两端连线是跨弯弦，其代表点中点偏在弯内，拿弦向当管轴会把等级
    号排歪（WT-16251：断口一侧接 45° 弯头，弦向把字从 30° 拧到 16.3°）。
    """
    ends = [p.xyz for p in comp.end_points]
    centres = [p.xyz for p in comp.centre_points]
    pts = ends + centres
    if len(pts) < 2:
        return None
    attached = min(pts, key=lambda p: geometry.dist(p, anchor))
    if geometry.dist(attached, anchor) > tol * 8:
        return None
    targets = [p for p in centres if geometry.dist(p, attached) > 1e-6] \
        or [p for p in ends if geometry.dist(p, attached) > 1e-6]
    if not targets:
        return None
    tgt = min(targets, key=lambda p: geometry.dist(p, attached))
    d = geometry.sub(tgt, attached)
    ln = geometry.length(d)
    if ln <= 1e-9:
        return None
    return geometry.scale(d, 1.0 / ln)


def _majority(values: list[str]) -> str | None:
    best, best_n = None, 0
    for v in values:
        n = values.count(v)
        if n > best_n:
            best, best_n = v, n
    return best


def _spec_break_sites(comps: list[tuple[Component, str]],
                      doc: PcfDocument
                      ) -> list[tuple[Vec3, Vec3, Vec3, str, str, Vec3]]:
    """连接件两侧等级不同的接点：(锚点, 正侧代表点, 负侧代表点, 正侧等级, 负侧等级, 管轴)。

    侧向判别：从连接件代表点出发，穿过连接件做 BFS（深度 3）只收集材料件
    （管/管件），取离连接件最远的那个材料件代表点定正负侧；每侧取等级号
    多数值（同侧多件口径不一致时以多数为准）。管轴取直接附着材料件在
    接点处的自身腿向（``_attach_run_dir``），不取代表点连线——接弯头时
    那是跨弯弦。法兰处 GASKET+BOLT 是两枚记录同一接点，按页面位置
    <2.5mm 去重。
    """
    components = [c for c, _ in comps]
    if not components:
        return []
    tol = geometry.model_tolerance(doc)
    graph = geometry.ConnectivityGraph(components, tol)
    sites: list[tuple[Vec3, Vec3, Vec3, str, str, Vec3]] = []
    for idx, (comp, _ref) in enumerate(comps):
        if comp.is_continuation_copy() or comp.material_excluded():
            continue
        if classify(comp.type, comp.skey) not in _SPEC_BREAK_KINDS:
            continue
        anchor = _comp_mid(comp)
        if anchor is None:
            continue
        # 穿过连接件 BFS：材料件是叶子，不继续展开
        seen = {idx}
        frontier = [idx]
        leaves: list[int] = []
        depth = 0
        while frontier and depth < 3:
            nxt = []
            for i in frontier:
                for j in graph.neighbours(i):
                    if j in seen:
                        continue
                    seen.add(j)
                    if classify(components[j].type,
                                components[j].skey) in _SPEC_BREAK_KINDS:
                        nxt.append(j)
                    else:
                        leaves.append(j)
            frontier = nxt
            depth += 1
        reps: list[tuple[Vec3, str, Component]] = []
        for j in leaves:
            mid = _comp_mid(components[j])
            spec = _spec_of(components[j])
            if mid is None or spec is None:
                continue
            reps.append((mid, spec, components[j]))
        if len(reps) < 2:
            continue
        # 参考向：离连接件最远的材料件方向（只用来定正负侧）
        far = max(reps, key=lambda r: geometry.dist(r[0], anchor))
        ax = (far[0][0] - anchor[0], far[0][1] - anchor[1],
              far[0][2] - anchor[2])
        ln = math.sqrt(ax[0] ** 2 + ax[1] ** 2 + ax[2] ** 2)
        if ln < 1e-9:
            continue
        ax = (ax[0] / ln, ax[1] / ln, ax[2] / ln)
        # 真实管轴：各侧直接接在连接件上的材料件自身腿向，按参考向对齐后
        # 合成。代表点中点/弦向在接弯头、三通时不是管轴（见 _attach_run_dir）。
        dirs: list[Vec3] = []
        for _mid, _spec, comp in reps:
            d3 = _attach_run_dir(comp, anchor, tol)
            if d3 is None:
                continue
            if geometry.dot(d3, ax) < 0:
                d3 = geometry.scale(d3, -1.0)
            dirs.append(d3)
        if dirs:
            sx = sum(d[0] for d in dirs)
            sy = sum(d[1] for d in dirs)
            sz = sum(d[2] for d in dirs)
            sl = math.sqrt(sx * sx + sy * sy + sz * sz)
            if sl > 1e-9:
                ax = (sx / sl, sy / sl, sz / sl)
        pos_specs: list[str] = []
        neg_specs: list[str] = []
        pos_pt: Vec3 | None = None
        neg_pt: Vec3 | None = None
        for mid, spec, _comp in reps:
            d = ((mid[0] - anchor[0]) * ax[0] + (mid[1] - anchor[1]) * ax[1]
                 + (mid[2] - anchor[2]) * ax[2])
            if d >= 0:
                pos_specs.append(spec)
                pos_pt = mid
            else:
                neg_specs.append(spec)
                neg_pt = mid
        spec_pos = _majority(pos_specs)
        spec_neg = _majority(neg_specs)
        if spec_pos is None or spec_neg is None or spec_pos == spec_neg:
            continue
        if pos_pt is None or neg_pt is None:
            continue
        # 同接点多连接件（法兰的 GASKET + BOLT）只留一枚
        if any(geometry.dist(anchor, s[0]) < tol * 2 for s in sites):
            continue
        sites.append((anchor, pos_pt, neg_pt, spec_pos, spec_neg, ax))
    return sites


def _draw_spec_breaks(proj: Projector,
                      comps: list[tuple[Component, str]],
                      doc: PcfDocument) -> list[tuple[Vec2, Vec2, Vec2, str, str]]:
    """等级分界的检测与登记，只收集不落笔。

    返回 (锚点, 管轴, 跨向, 正侧等级, 负侧等级) 任务表。真正落笔在
    ``_draw_spec_break_marks``，必须等尺寸线与变径标签画完：分界线的长度
    要按"越过尺寸带"实测（尺寸此刻才有墨迹），等级号也要避让它们。
    """
    if bool(getattr(proj, "proportional", False)):
        return []
    tasks: list[tuple[Vec2, Vec2, Vec2, str, str]] = []
    for anchor3, pos3, neg3, spec_pos, spec_neg, axis3 in \
            _spec_break_sites(comps, doc):
        at = proj.page(anchor3)
        # 管轴图面向量取世界管轴直接投影（不取正负代表点连线：那含弯头
        # 中点偏移，WT-16251 曾把等级号从 30° 拧到 16.3°）
        a0 = proj.page(anchor3, apply_offset=False)
        a1 = proj.page(geometry.add(anchor3, axis3), apply_offset=False)
        u = _v2_norm(_v2_sub(a1, a0))
        if u == (0.0, 0.0):
            continue
        # 跨向与符号库法兰杠同规则（_across_v：管轴分量最小的世界轴投影，
        # 水平管给 60/120° 斜置）——分界线要与断口两侧符号法兰杠平行
        # （DWC-32011 实锤 _iso_cross_dir 给页面竖直、与符号杠差 60°）；
        # 查不到合格跨向时回退法兰杠规则。
        across = _across_v(proj, axis3, anchor3, u) or _iso_cross_dir(proj, u)
        tasks.append((at, u, across, spec_pos, spec_neg))
    return tasks


def _frame_overshoot(box: tuple, bounds: tuple) -> tuple[float, Vec2]:
    """文字外框越出图框的量与把它挪回来的位移（page mm）。

    等级号若被排到纸边，PDF 会把字切掉（实测 2105-CWR-39011 的 04BFBA1
    出框）；评分时按越出量罚分，选中的仍出框就整体平移回框内。
    """
    bx, by, bw, bh = bounds
    x, y, w, h = box
    dx = 0.0
    if x < bx:
        dx = bx - x
    elif x + w > bx + bw:
        dx = bx + bw - x - w
    dy = 0.0
    if y < by:
        dy = by - y
    elif y + h > by + bh:
        dy = by + bh - y - h
    return (abs(dx) + abs(dy), (dx, dy))


def _ink_reach(canvas: _Canvas, at: Vec2, u: Vec2, direction: Vec2) -> float:
    """朝 direction 一侧、尺寸带内最远墨迹的伸出量（page mm）。

    只认两类墨迹：①与管轴平行的线段（尺寸线本体与同向界线；引线斜穿
    的段一律不算——实测长线曾追着球标引线与阀体符号伸到上限）；②尺寸
    数字的文字框，但只按框心归属判定：沿管轴须在锚点附近、跨向须在
    尺寸带内（``_SPEC_BREAK_BAND_MAX``），伸出量取框的最近边而非远角
    点（远角点会被几十毫米外的尺寸数字拉爆）。线段查锚点附近的网格
    桶，走廊 = 沿管轴 ±``_SPEC_BREAK_CORRIDOR``，半张图之外的图元
    不会被算进来。
    """
    reach = 0.0

    def _proj(pt: Vec2) -> tuple[float, float]:
        d = _v2_sub(pt, at)
        return (d[0] * direction[0] + d[1] * direction[1],
                d[0] * u[0] + d[1] * u[1])

    r = _SPEC_BREAK_CORRIDOR
    for p, q in canvas.segments_in(at[0] - r, at[1] - r, at[0] + r, at[1] + r):
        d = _v2_sub(q, p)
        ln = _v2_len(d)
        if ln < 1e-9:
            continue
        # 近平行于管轴才算尺寸线；斜线（引线/符号边）不拉长分界线
        if abs(d[0] * u[0] + d[1] * u[1]) / ln < 0.92:
            continue
        for pt in (p, q):
            side, along = _proj(pt)
            if abs(along) <= r:
                reach = max(reach, side)
    for box in canvas.label_boxes:
        x, y, w, h = box
        centre = (x + w / 2.0, y + h / 2.0)
        dc = _v2_sub(centre, at)
        along_c = dc[0] * u[0] + dc[1] * u[1]
        side_c = dc[0] * direction[0] + dc[1] * direction[1]
        # 只认尺寸带内的数字：沿管轴贴锚点、跨向在常用偏移带内（尺寸
        # 偏移 6mm 级、文字半高 + 余量）；带外的框（球标/远处尺寸数字）
        # 即使中心沿管轴碰巧落在走廊里也不算，免得线被拉飞。
        if abs(along_c) > _SPEC_BREAK_TEXT_ALONG_MAX:
            continue
        if side_c < 0.0 or side_c > _SPEC_BREAK_BAND_MAX:
            continue
        # 最近边：框在 direction 方向上离管线最近的一条边到锚点的距离。
        # 不取远角点——size 数十毫米的框（如竖排尺寸数字的 AABB）远角
        # 会把线拉到上限横穿全图（实测 WT-32152 量到 63mm）。
        corners = ((x, y), (x + w, y), (x, y + h), (x + w, y + h))
        reach = max(reach, min(_proj(c)[0] for c in corners))
    return max(reach, 0.0)


def _place_spec_number(canvas: _Canvas, at: Vec2, u_in: Vec2, sdir: Vec2,
                       reach: float, text: str, side: float,
                       extra_boxes: tuple) -> tuple[float, Vec2, tuple]:
    """一枚等级号在指定侧的干跑放置：返回 (罚分, 基线点, 墨迹框)。

    字位（用户定稿 2026-12-16 终版「两组字离主管距离要一样」）：两枚
    号沿线末端**沿管轴上下对开**——近端各贴 tip（沿管净距 eps），两枚
    与 tip 同横向位、离主管等距（原垂直于线的错开带 0.5 水平分量，
    一侧离管近一侧远）。上号条顶沿线方向探出线末端 ~w/4（60° 斜交
    固有，用户选项确认接受）；被占时沿管轴滑档避让（含尺寸墨迹——
    优先级 = 尺寸后，用户定稿 2026-12-16「还是改成避让尺寸」）。
    ``extra_boxes``：第二枚号干跑时避让第一枚号的假想墨迹框。
    """
    from .render import _set_font_for
    u_axis = u_in                     # 指向 pos3 侧（定文字去哪边）
    # 平面帧：基线沿管轴、字高沿跨向——与尺寸数字同一套帧
    along, up = _iso_text_frame(u_in, sdir)
    u_read = along
    ang = math.degrees(math.atan2(-u_read[1], u_read[0]))
    # 测宽必须先按同一字号设好字体：get_string_width 按后端当前字体
    # 度量，不先设拿到的是上次绘制残留的字宽
    _set_font_for(canvas.pdf, text, _SPEC_BREAK_FONT)
    width = canvas.pdf.get_string_width(text)
    cap = _cap_height_mm(_SPEC_BREAK_FONT)
    half_len = width / 2.0 + 0.6
    half_wid = cap / 2.0 + 0.6
    rot_off = _v2_scale(up, cap / 2.0)   # 墨迹中心 = 基线点 + cap/2·up

    def _box_of(base: Vec2) -> tuple:
        centre = _v2_add(base, rot_off)
        bx, by, bw, bh = _text_aabb(centre, width, cap, ang)
        return (bx - 0.4, by - 0.4, bw + 0.8, bh + 0.8)

    def _score(base: Vec2) -> float:
        centre = _v2_add(base, rot_off)
        s = 0.0
        for p, q in canvas.segments:
            if _seg_hits_obb(p, q, centre, u_read, half_len, half_wid):
                s += 8.0
        for p, q in canvas.dashed_segments:
            if _seg_hits_obb(p, q, centre, u_read, half_len, half_wid):
                s += 25.0
        box = _box_of(base)
        for lb in (*canvas.label_boxes, *extra_boxes):
            if (box[0] < lb[0] + lb[2] and lb[0] < box[0] + box[2]
                    and box[1] < lb[1] + lb[3] and lb[1] < box[1] + box[3]):
                s += 30.0
        return s

    # 对开定稿（用户 2026-12-16 终版「两组字离主管距离要一样」）：
    # 两枚号沿线末端沿管轴上下对开——错开方向 = 管轴 u（原垂直于线
    # 的错开带 0.5 水平分量，一侧离管近一侧远）；两枚号与 tip 同横
    # 向位、离主管等距，近端各贴 tip（沿管净距 eps）。上号条顶沿线
    # 方向探出末端 ~w/4（60° 斜交固有，用户选项确认接受）
    half_u = width / 2.0 + cap * 0.5      # 墨迹沿管半幅（字宽+字高端）
    eps = _SPEC_BREAK_LINE_W / 2.0 + 0.55  # 近端离 tip 的沿管净距
    tip = _v2_add(at, _v2_scale(sdir, reach))
    first = eps + half_u
    best: tuple[float, Vec2, tuple] | None = None
    # 让位沿管轴滑档（1.5mm/档 ×8）——被墨迹占住时贴管向远端逃逸
    for along_off in (first, first + 1.5, first + 3.0, first + 4.5,
                      first + 6.0, first + 7.5, first + 9.0,
                      first + 10.5):
        base = _v2_add(tip, _v2_scale(u_axis, side * along_off))
        box = _box_of(base)
        score = _score(base) + 0.8 * (along_off - first)
        if canvas.bounds is not None:
            score += 40.0 * _frame_overshoot(box, canvas.bounds)[0]
        if best is None or score < best[0]:
            best = (score, base, box)
    assert best is not None
    return best


def _draw_spec_break_marks(
        canvas: _Canvas,
        tasks: list[tuple[Vec2, Vec2, Vec2, str, str]]) -> None:
    """画等级分界：整侧择位（线+两枚号一起，允许整体翻面）+ 落笔。

    侧选择（用户定稿 2026-12-16「允许翻转是整个翻转」）：主侧 = 尺寸
    墨迹侧（``_ink_reach`` 两侧量测取大者，两侧皆空退上侧）；两枚号在
    主侧干跑放置均干净（罚分 < 8，无墨迹碰撞）就用主侧，否则**线连
    同两枚号整体翻到对侧重试**——不是把单枚号翻过去（单号孤悬管线
    对侧读作断线残件，用户否决）；两侧都脏取总分低者。线只画选定侧
    一条（另一侧不画，2026-12-15 定稿），自管壁起笔留缺口、垂直管轴、
    末端实测越过尺寸带（``_ink_reach`` + ``_SPEC_BREAK_CLEAR``，兜
    ``_SPEC_BREAK_MIN``、钳 ``_SPEC_BREAK_MAX``、图框钳位）。数字字位
    见 ``_place_spec_number``：沿管轴在 tip 上下对开、离主管等距。

    必须在尺寸与变径标签之后调用：线长按当时的墨迹实测，等级号也要
    避让它们（早调用 segments 里还没有这些墨迹，实测文字会压字）。
    """
    if not tasks:
        return
    from .render import _set_font_for
    with canvas.tagged("spec-break"):
        for at, u, across, spec_pos, spec_neg in tasks:
            back = _v2_scale(across, -1.0)
            reach_pos = _ink_reach(canvas, at, u, across)
            reach_neg = _ink_reach(canvas, at, u, back)
            if reach_pos == 0.0 and reach_neg == 0.0:
                primary = across if across[1] < 0 else back
            elif reach_pos >= reach_neg:
                primary = across
            else:
                primary = back
            best_plan: tuple | None = None
            for sdir in (primary, _v2_scale(primary, -1.0)):
                reach = min(max(_SPEC_BREAK_MIN,
                                _ink_reach(canvas, at, u, sdir)
                                + _SPEC_BREAK_CLEAR),
                            _SPEC_BREAK_MAX)
                if canvas.bounds is not None:
                    bx, by, bw, bh = canvas.bounds
                    tmax = math.inf
                    if sdir[0] > 0:
                        tmax = min(tmax, (bx + bw - at[0]) / sdir[0])
                    elif sdir[0] < 0:
                        tmax = min(tmax, (bx - at[0]) / sdir[0])
                    if sdir[1] > 0:
                        tmax = min(tmax, (by + bh - at[1]) / sdir[1])
                    elif sdir[1] < 0:
                        tmax = min(tmax, (by - at[1]) / sdir[1])
                    if tmax != math.inf:
                        reach = min(reach, max(tmax, _SPEC_BREAK_GAP))
                s1, p1, b1 = _place_spec_number(
                    canvas, at, u, sdir, reach, spec_pos, 1.0, ())
                s2, p2, b2 = _place_spec_number(
                    canvas, at, u, sdir, reach, spec_neg, -1.0, (b1,))
                total = s1 + s2
                plan = (total, sdir, reach, p1, b1, p2, b2)
                if best_plan is None or total < best_plan[0]:
                    best_plan = plan
                # 主侧"干净"看贴线位（档 0）：滑档罚 0.8/mm 会把碰撞稀释成
                # <8，该翻不翻（CHS-00001 实锤 CB02 贴线位压尺寸数字 54440
                # 滑 2 档空开 3mm、对侧实测全干净却没翻）——两号贴线位零
                # 碰撞零出框（best 即档 0，score==0）才免翻；两侧皆脏回退
                # 总分低者（滑档避让保底，不会叠字）。
                if s1 == 0.0 and s2 == 0.0:
                    break          # 主侧干净：不再试对侧（整翻备胎）
            _, sdir, reach, p1, b1, p2, b2 = best_plan
            if reach > _SPEC_BREAK_GAP:
                canvas.line(_v2_add(at, _v2_scale(sdir, _SPEC_BREAK_GAP)),
                            _v2_add(at, _v2_scale(sdir, reach)),
                            width=_SPEC_BREAK_LINE_W)
            along, up = _iso_text_frame(u, sdir)
            _set_font_for(canvas.pdf, spec_pos, _SPEC_BREAK_FONT)
            canvas.iso_text(p1, spec_pos, _SPEC_BREAK_FONT, along, up)
            canvas.label_boxes.append(b1)
            _set_font_for(canvas.pdf, spec_neg, _SPEC_BREAK_FONT)
            canvas.iso_text(p2, spec_neg, _SPEC_BREAK_FONT, along, up)
            canvas.label_boxes.append(b2)


def _draw_symbol_2pt(canvas: _Canvas, skey: str | None, p0: Vec2, p1: Vec2,
                     proj: "Projector | None" = None,
                     run3: tuple | None = None, wp: tuple | None = None,
                     axis: Vec2 | None = None,
                     width: float = 0.2,
                     height_mm: float = 4.5,
                     across: Vec2 | None = None,
                     dashed: bool = False,
                     bore_ratio: float | None = None,
                     proportional: bool = False,
                     room0: float | None = None,
                     room1: float | None = None,
                     no_grow: bool = False,
                     ecc_dir: Vec2 | None = None,
                     width_mm: float | None = None,
                     anchor_exit: bool = False,
                     pin_exit: bool = False,
                     flip_x: bool = False,
                     op_anchor: Vec2 | None = None,
                     operator: tuple[str, Vec2, Vec2] | None = None) -> bool:
    """SKEY 符号库双接点对齐绘制（ASC 优先 → skeys.json 官方库）。

    两种出图模式（proportional）：按比例=True 时符号铺满实际端距——
    sx=端距/跨度，短端距生长（room0/room1 限邻件空间）、超限钳制
    |sx|≤2·sy，同心变径带轴向残差校正；不按比例（示意，默认）时符号
    恒等比——sx 恒等于 sy，START 锚 p0、EXIT 落在等比自然长度处，不
    为凑端点变形，端点/尺寸锚由 _symbol_face_offsets 随符号端面平移。
    符号 X 轴直接映射管轴 u
    （span 取 EXIT 的 X 分量，偏心大小头离轴出口不扭斜端面），普通符号
    u=p0→p1。横向 v 默认取"垂直于管轴的世界轴"的图面投影（等轴测 30°
    斜向族，与支撑符号同规则）；调用方可用 across 直接指定横向方向
    （设备管口符号与管线法兰杠同用 _iso_cross_dir，保证法兰面对齐同一
    斜向族）。符号整体高度（Y 跨度）固定 height_mm；偏心大小头按口径比
    正算小端高度和偏心量，X 基始终沿主管轴，平齐底边保持平行。小端侧
    管线由 Projector.point_offsets 整体接到正算出口，不画折线连接。
    未查到符号或几何退化时返回 False，调用方走手写回退分支。
    孤立腿 tap 指示线剔除（所有 skey 通用，恒启用）——孤立腿（不与任何
    腿共端点）中只剔竖直短杠（长 ≤250、中心在符号 x 中带），即 RE/RC/
    II/NC 的中位短竖线；横线/斜线/长线/成组填充是符号本体笔画不剔。
    """
    try:
        found = find_symbol_full(skey or "")
    except Exception:
        return False
    if not found:
        return False
    sym, orient, stop = found
    # 空符号（全零长笔画，NULL 惯例）：查到即有意不画——按已画成功返回，
    # 不落入手绘回退。必须在 span/perp 退化保护之前判定（见
    # _skey_draws_nothing），否则零长符号会被当作"几何退化"拦去回退。
    if sym and all(s[0] == s[2] and s[1] == s[3] for s in sym):
        return True
    if (axis is not None and bore_ratio is not None and stop
            and 0.0 < bore_ratio < 1.0 and abs(stop[1]) > 1e-9):
        # 偏心变径正算：大端全高固定 height_mm，小端全高=大端×口径比，
        # 小端中心偏移=(大端高-小端高)/2。保留 RE** 轮廓与平齐边，
        # 不用页面端点残差反推高度。
        ys0 = [c for seg in sym for c in (seg[1], seg[3])]
        big_half = (max(ys0) - min(ys0)) / 2.0
        small_half = big_half * bore_ratio
        centre = math.copysign(big_half - small_half, stop[1])
        if centre < 0:
            small_bottom, small_top = -big_half, centre + small_half
        else:
            small_bottom, small_top = centre - small_half, big_half
        x1 = stop[0]
        x2 = max(c for seg in sym for c in (seg[0], seg[2]))
        sym = [
            (0.0, -big_half, 0.0, big_half),
            (0.0, big_half, x1, small_top),
            (x1, small_top, x2, small_bottom),
            (x2, small_bottom, 0.0, -big_half),
            *sym[4:],
        ]
        stop = (x1, centre)
    diff = _v2_sub(p1, p0)
    d = (diff[0] * diff[0] + diff[1] * diff[1]) ** 0.5
    # 轴向跨度取收笔点的 X 分量：偏心大小头（RE** EXIT=(548,-136)）的
    # 出口离轴，若用 START→EXIT 对角线对准管轴会把整个符号扭斜、端面
    # 不再垂直管轴——直接映射符号 X→管轴，偏心量保留为侧向偏移
    span = abs(stop[0]) if stop else 0.0
    if d <= 1e-6 or span <= 1e-6:
        return False
    # 收笔点在 -X 侧（官方 NZFE 定义 EXIT=(-800,0)，面杠在 START 的负向）
    # 时镜像符号 X 轴：START 仍落 p0，形状左右翻转
    sgn = 1.0 if (stop and stop[0] > 0) else -1.0
    # axis：外部指定的管轴（偏心大小头用主管走向，不用 p0→p1 对角线）
    if axis is not None:
        u = axis
        if proportional:
            d = (diff[0] * u[0] + diff[1] * u[1]) or d   # 轴向投影距离
    else:
        u = (diff[0] / d, diff[1] / d)
    # 横向：调用方指定（管口符号与管线法兰杠同族）优先，否则端面线沿
    # "垂直于管轴的世界轴"的图面投影（等轴测 30° 斜向族）；无投影信息时
    # 回退图面垂直
    v = across or (_across_v(proj, run3, wp, u) or _v2_perp(u))
    if ecc_dir is not None and abs(stop[1]) > 1e-9:
        # 偏心方向按模型实测定向：符号小端偏在 sign(stop[1])·v 侧，
        # 模型偏心投影（ecc_dir）与之相反时镜像符号——顶平/底平不画反
        if (ecc_dir[0] * v[0] + ecc_dir[1] * v[1]) * stop[1] < 0:
            v = (-v[0], -v[1])
    ys = [c for seg in sym for c in (seg[1], seg[3])]
    perp = (max(ys) - min(ys)) if ys else 1.0
    if perp < 0.05:
        # 全水平线段的扁平符号：Y 跨度≈0 会让 sy 爆到 1e6 量级，画出
        # 公里级线段并污染碰撞几何——弃符号走手绘回退
        return False
    sy = height_mm / max(perp, 1e-6)
    if proj is not None and getattr(proj, "schematic_scale", 1.0) != 1.0:
        # 链式布局整图缩放：符号尺寸与位置表同乘，保持搭积木间距
        sy *= proj.schematic_scale
    if proportional or pin_exit:
        # 按比例模式：符号长度严格等于实际端距（sx=端距/跨度）——不生长、
        # 不钳制，符号两端与真实坐标投影精确对齐；只有高度保持可读
        # （符号是示意表达，压缩到端距宽的阀/法兰在图上会缩成窄条，
        # 这是"真实比例"语义下的预期可读性代价）。
        # pin_exit（角式仪表按腿盖章，RA**/C3**/H3** 族）：符号两端几何
        # 钉死——START 锚腿端管线接点、锥顶（EXIT）拉到 CENTRE 拐点，
        # 轴向随腿长伸缩、高度仍固定 height_mm 可读（示意模式恒等比的
        # 豁免族：两三角角对角顶在拐点，不随布局压缩变形散架）。
        sx = sgn * d / span
    else:
        # 不按比例（示意）：符号恒等比，sx 恒等于 sy（镜像号除外）——
        # 轴向不单独拉伸，也不对个别符号加大/缩小。START 锚 p0 沿管轴
        # 伸出自然长度；与端点的差值由 _symbol_face_offsets 带动连接点
        # 消化（管端/焊点/尺寸锚随符号端面走，warp 目标同源等比锚距）。
        sx = sgn * sy
    if width_mm is not None:
        # 横向宽度按孔径独立覆盖（与手绘回退/法兰杠同宽）：恒等比只在缺省时
        # 成立——height_mm 的 4.5 同时校准轴向自然长度（VB** X 跨 800→9.0mm、
        # FLWN 500→4.09mm 均等于链式占位），改高度会连带缩放长度、链上留死区，
        # 所以宽度走单独通道。
        sy = width_mm / max(perp, 1e-6)
        if proj is not None and getattr(proj, "schematic_scale", 1.0) != 1.0:
            sy *= proj.schematic_scale
    # 符号基向量：P = p0 + x·bx + y·by（普通符号 bx=sx·u, by=sy·v）。
    # 偏心变径不做任何 X 剪切：bx=sx·u、by=sy·v，平齐边自然与主管平行。
    bx = (sx * u[0], sx * u[1])
    by = (sy * v[0], sy * v[1])
    if (proportional or pin_exit) and axis is not None and abs(stop[1]) <= 1e-9:
        # 按比例模式/pin_exit 的同心符号：校正轴向数值残差，EXIT 精确落 p1。
        rx = diff[0] - d * u[0]
        ry = diff[1] - d * u[1]
        bx = (bx[0] + rx / span, bx[1] + ry / span)
    x0, y0 = p0
    if anchor_exit and not proportional:
        # 收笔点锚定（幻影件用）：整体平移让 EXIT（收笔接点）精确落 p1。
        # 示意模式 START 锚 p0 沿轴伸出自然长度，端距被 σ 压缩到小于自然
        # 长度时符号会画过断点；改锚收笔点后主体退到断点外侧，接缝侧
        # 端面（收笔端）贴住断点。
        ex = (x0 + stop[0] * bx[0] + stop[1] * by[0],
              y0 + stop[0] * bx[1] + stop[1] * by[1])
        x0 += p1[0] - ex[0]
        y0 += p1[1] - ex[1]
    if len(sym) > 1:
        # 孤立腿里只剔「tap 指示线」：与任何腿不共端点，且竖直短杠
        # （|dx|≈0、长 ≤250 符号单位）、中心位于符号 x 中带 15%~85%
        # （RE/RC/II/NC 的中位短竖线，ISOGEN 约定真有支管接上才显示）。
        # 横线/斜线/长线是符号本体笔画——NZFE 管口双长线、FLSW 平行杠、
        # VG 闸阀 bowtie 交叉填充、CKXX 端部法兰杠、VYXX 对角线全保。
        def _near(p, q, tol=1.0):
            return abs(p[0] - q[0]) <= tol and abs(p[1] - q[1]) <= tol
        xs = [p for s in sym for p in (s[0], s[2])]
        xmin, xmax = min(xs), max(xs)
        span = max(xmax - xmin, 1e-6)
        kept = []
        for i, s1 in enumerate(sym):
            a1, b1 = (s1[0], s1[1]), (s1[2], s1[3])
            touches = any(
                i != j and (_near(a1, (s2[0], s2[1]))
                            or _near(a1, (s2[2], s2[3]))
                            or _near(b1, (s2[0], s2[1]))
                            or _near(b1, (s2[2], s2[3])))
                for j, s2 in enumerate(sym))
            if touches:
                kept.append(s1)
                continue
            dx = abs(s1[2] - s1[0])
            dy = abs(s1[3] - s1[1])
            length = (dx * dx + dy * dy) ** 0.5
            cx = (s1[0] + s1[2]) / 2
            if (dx <= 1e-6 and 0 < length <= 250
                    and 0.15 <= (cx - xmin) / span <= 0.85):
                continue  # tap 指示线：不画
            kept.append(s1)
        if kept:
            sym = kept
    if dashed:
        # 幻影符号保持黑（幻影零件一律黑，用户定稿 2026-12-17）
        draw = canvas.dashed
    else:
        def draw(a, b, width=width, record=True):
            canvas.line(a, b, width=width, record=record,
                        color=_paint_color(proj, SYMBOL_COLOR))
    # flow dependent 镜像（CK**/VTM 止回阀族，FLOW 2）：整符 X 轴按跨距
    # 中点翻转（x → stop[0]-x）——内置流向箭头反向，对称轮廓不变，跨度
    # 覆盖 p0→p1 不变，锚点/残差校正全部照旧。
    mx = stop[0] if (flip_x and stop) else 0.0
    pts: list[Vec2] = []
    for x1, y1, x2, y2 in sym:
        if flip_x:
            x1, x2 = mx - x1, mx - x2
        # 虚线符号（设备管口）是实体几何：记入 segments，尺寸放置与
        # 球标布线才会避让——否则 goalpost 直接压在管口符号上。
        a = (x0 + x1 * bx[0] + y1 * by[0],
             y0 + x1 * bx[1] + y1 * by[1])
        b = (x0 + x2 * bx[0] + y2 * by[0],
             y0 + x2 * bx[1] + y2 * by[1])
        pts.append(a)
        pts.append(b)
        draw(a, b, width=width, record=True)
    if operator and pts:
        # 阀柄叠加：柄是独立 skey 的符号（01SP=T 形柄、03SP=杠杆、04SP=手轮、
        # 10SP=疏水器浮子…，独立块见 ALIAS.asc 的 N**SP），厂商坐标系以阀中心
        # 连接点为 START、阀杆沿符号 +X 伸出；已归一到 START=(0,0)，锚到阀中心
        # 连接点、+X 旋到 SPINDLE-DIRECTION 图面投影，+Y 旋到轮盘平面内管轴
        # 方向的投影（臂顺管：立管阀臂竖直、平管阀臂顺管），缩放沿用阀体高度
        # 标尺 sy。
        op_skey, sp2, spy = operator
        # find_symbol_full 未命中返回 None（柄 skey 不在库时）：直接下标
        # [0] 会 TypeError，整个阀门被组件级 except 吞成丢件
        found = find_symbol_full(op_skey) if op_skey else None
        op_sym = found[0] if found else None
        dl = (sp2[0] * sp2[0] + sp2[1] * sp2[1]) ** 0.5
        if op_sym and dl > 1e-9:
            ex = (sp2[0] / dl, sp2[1] / dl)          # 符号 +X=阀杆伸出方向
            ey = spy                                  # 符号 +Y=轮盘竖直方向投影
            anchor = op_anchor or (x0 + stop[0] / 2.0 * bx[0],
                                   y0 + stop[0] / 2.0 * bx[1])    # 阀中心连接点
            for x1, y1, x2, y2 in op_sym:
                draw((anchor[0] + sy * (x1 * ex[0] + y1 * ey[0]),
                      anchor[1] + sy * (x1 * ex[1] + y1 * ey[1])),
                     (anchor[0] + sy * (x2 * ex[0] + y2 * ey[0]),
                      anchor[1] + sy * (x2 * ex[1] + y2 * ey[1])),
                     width=width, record=True)
    return True


def _bore_to_in(bore: float | None, units_bore: str) -> float | None:
    """关键点孔径换算成英寸（UNITS-BORE 感知）；缺孔径返回 None。"""
    if bore is None:
        return None
    return bore / 25.4 if units_bore.startswith("MM") else bore


def _bore_half_w(bore_in: float | None) -> float:
    """按比例图的符号横半宽（页 mm）：与孔径严格成正比（过原点直线）。

    1.2mm/英寸孔径：1" 全宽 2.4、2" 4.8、6" 14.4——宽度随管径翻倍。
    仅按比例（真实比例）模式使用；不按比例图用固定尺寸（阀 1.9，
    见 _draw_component）。缺孔径回退 1.9（固定宽度，两模式兜底一致）；
    1/8" 下限只挡脏数据（负/零孔径）。
    """
    if bore_in is None:
        return 1.9
    return 1.2 * max(bore_in, 0.125)


# 法兰突面(垫片面)直径 ÷ 管外径，随标称管径 D(英寸)变化的平滑函数。法兰垫
# 片面不随管径等比放大：小管径相对更"肥"（1/2" 突面是管外径的 1.64 倍），
# 越大越瘦（24" 只剩 1.14 倍）。下式对 ASME B16.5 Class 150 全表（1/2"~24"
# 21 档，各压力等级同尺寸突面直径相同）最小二乘拟合，最大偏差 0.05（≤0.15mm 不可辨），
# 免查表、任意孔径连续取值。数据锚点：1/2"→1.64、2"→1.53、6"→1.28、12"→1.18、24"→1.14。
def _flange_face_ratio(bore_in: float) -> float:
    """突面直径/管外径（B16.5 表拟合曲线）；bore_in 为英寸孔径。"""
    # 钳到最小标称管径 1/8"：导出脏数据（负/零/近 -6.3 孔径）会让分母
    # 归零或比例爆炸，炸掉整张图；钳后恒取曲线单调段，图面不受扰
    return 0.962 + 4.30 / (max(bore_in, 0.125) + 6.30)


def _flanged_ports(comp: Component) -> bool:
    """任一端口为法兰连接：END-POINT 行尾连接码 FL 优先，缺码按 SKEY
    尾两字符兜底（FL/SO，见 skeys.connection_from_skey）。"""
    if any(pt.connection_type == "FL" for pt in comp.end_points):
        return True
    return connection_from_skey(comp.skey) == "FL"


def _draw_valve(canvas: _Canvas, proj: Projector, eps: list[Vec2],
                mid: Vec2, comp: Component,
                bore_in: float | None = None,
                widen: float = 1.0) -> None:
    """Programmatic bowtie valve + subtype decorations (library fallback)."""
    # 回退：程序化领结 + 子类型装饰（SKEY 符号库命中时不会走到这里，
    # 统一入口见 _draw_component 顶部的 _draw_symbol_2pt）
    half_w = _bore_half_w(bore_in) * widen
    for end in eps[:4]:
        axis = _v2_norm(_v2_sub(mid, end))
        # 底边沿轴测平面横轴（与法兰面杠/变径端面同族），不用页面垂直
        # ——页面垂直不在任何轴测平面上，按比例长阀读起来像贴上去的贴纸
        perp = _iso_cross_dir(proj, axis) if proj is not None else _v2_perp(axis)
        a = _v2_add(end, _v2_scale(perp, half_w))
        b = _v2_add(end, _v2_scale(perp, -half_w))
        canvas.polyline([a, mid, b, a], width=0.4,
                        color=_paint_color(proj, SYMBOL_COLOR))
    subtype = valve_subtype(comp.description, comp.skey)
    if subtype == "BALL":
        with canvas.pdf.local_context():
            canvas.pdf.set_fill_color(255, 255, 255)
            canvas.circle(mid, 1.1, width=0.35, fill=True,
                          color=_paint_color(proj, SYMBOL_COLOR))
    elif subtype == "GLOBE":
        canvas.dot(mid, r=1.0)
    elif subtype == "CHECK":
        axis = _v2_norm(_v2_sub(eps[1], eps[0])) if len(eps) > 1 else (1.0, 0.0)
        perp = _v2_perp(axis)
        tip = _v2_add(mid, _v2_scale(perp, -2.2))
        canvas.line(mid, tip, width=0.35,
                    color=_paint_color(proj, SYMBOL_COLOR))
        canvas.dot(tip, r=0.5)
    elif subtype == "BUTTERFLY":
        axis = _v2_norm(_v2_sub(eps[1], eps[0])) if len(eps) > 1 else (1.0, 0.0)
        perp = _v2_perp(axis)
        canvas.line(_v2_add(mid, _v2_scale(perp, 1.8)),
                    _v2_add(mid, _v2_scale(perp, -1.8)), width=0.7,
                    color=_paint_color(proj, SYMBOL_COLOR))
    elif subtype == "PLUG":
        canvas.polyline([
            (mid[0] - 1.1, mid[1] - 1.1), (mid[0] + 1.1, mid[1] - 1.1),
            (mid[0] + 1.1, mid[1] + 1.1), (mid[0] - 1.1, mid[1] + 1.1),
        ], width=0.35, close=True, color=_paint_color(proj, SYMBOL_COLOR))
    elif subtype == "RELIEF":
        canvas.text((mid[0], mid[1] - 2.4), "PSV", size=5.0)


_FLAT_DIRECTIONS: dict[str, Vec3] = {
    "UP": (0, 0, 1), "DOWN": (0, 0, -1),
    "NORTH": (0, 1, 0), "SOUTH": (0, -1, 0),
    "EAST": (1, 0, 0), "WEST": (-1, 0, 0),
}


def _isogen_direction(text: str | None) -> Vec3 | None:
    """ISOGEN 方向语法 → 世界单位向量；解析失败返回 None。

    两种形态（语料实测 597 阀 578 同值/19 异值，异值全为柄转）：
    - 六向名 UP/DOWN/NORTH/SOUTH/EAST/WEST；
    - 「A a B」角度语法：从 A 方向朝 B 方向转 a 度——N 45 E=北偏东
      45°（水平方位），U 45 E=上东对角。允许多空格（语料 'U  .9 N'）
      与负角；A∥B（如 N 45 S）无定义返回 None。"""
    t = (text or "").strip().upper()
    if not t:
        return None
    flat = _FLAT_DIRECTIONS.get(t)
    if flat is not None:
        return flat
    parts = t.split()
    if len(parts) != 3:
        return None
    # 角度语法用单字母方位（语料 'N  45 E' / 'U  .9 N'）
    letter = {"N": (0, 1, 0), "S": (0, -1, 0), "E": (1, 0, 0),
              "W": (-1, 0, 0), "U": (0, 0, 1), "D": (0, 0, -1)}
    a = _FLAT_DIRECTIONS.get(parts[0]) or letter.get(parts[0])
    b = _FLAT_DIRECTIONS.get(parts[2]) or letter.get(parts[2])
    if a is None or b is None:
        return None
    try:
        ang = float(parts[1])
    except ValueError:
        return None
    dot = sum(a[i] * b[i] for i in range(3))
    perp = tuple(b[i] - dot * a[i] for i in range(3))
    ln = math.sqrt(sum(v * v for v in perp))
    if ln < 1e-9:
        return None
    perp = tuple(v / ln for v in perp)
    r = math.radians(ang)
    v = tuple(math.cos(r) * a[i] + math.sin(r) * perp[i] for i in range(3))
    ln = math.sqrt(sum(c * c for c in v))
    if ln < 1e-9:
        return None
    return tuple(c / ln for c in v)


def _reducer_flat_offset(comp: Component, big: Point, small: Point,
                         run: tuple[Vec3, Vec3] | None) -> Vec3:
    """Which way the flat of an eccentric reducer faces, in model space.

    Measured, not taken on trust: the small end's centreline is offset across
    the run *towards the flat*, by half the difference in outside diameters.
    The two sizes and the two centrelines are the whole rule, so it is read
    off the geometry rather than from FLAT-DIRECTION -- which only ever names
    a world axis, so it cannot describe a rolled run, and is missing from
    plenty of exports.

    FLAT-DIRECTION remains the fallback, for exports that put both weld ends
    on one centreline and leave the eccentricity implied.
    """
    if run is not None:
        d = tuple(s - b for b, s in zip(big.xyz, small.xyz))
        u = geometry.normalize(tuple(q - p for p, q in zip(run[0], run[1])))
        across = tuple(d[i] - geometry.dot(d, u) * u[i] for i in range(3))
        # 1% of the chord: a real eccentric offset is inches against a body of
        # inches, so anything smaller means the export did not model one.
        if geometry.length(across) > 0.01 * max(geometry.length(d), 1e-9):
            return across
    return _FLAT_DIRECTIONS.get((comp.get("FLAT-DIRECTION") or "").upper(),
                                (0, 0, -1))


def _draw_reducer(canvas: _Canvas, proj: Projector, comp: Component,
                  eps: list[Vec2], run: tuple[Vec3, Vec3] | None = None,
                  units_bore: str = "INCH") -> None:
    """Trapezoid spanning the reducer's own two weld ends, on an iso plane.

    Both body ends sit on the reducer's own projected weld points (never built
    out along a neighbour's run axis). ``run`` only squares the body -- the
    chord leans across an eccentric's run and faces squared to it lean with it.
    Cross direction is a projected world axis (`_iso_cross_dir`); the flat side
    is schematic, its side from the model (_reducer_flat_offset); the centreline
    offset stays true proportion (_eccentric_offset_pairs guards the warp).
    """
    pts = comp.end_points
    large_first = (pts[0].bore or 0.0) >= (pts[-1].bore or 0.0)
    big_pt, small_pt = (pts[0], pts[-1]) if large_first else (pts[-1], pts[0])
    big, small = (eps[0], eps[1]) if large_first else (eps[1], eps[0])
    # 两端半高按出图模式分开：按比例图各随自己的孔径（UNITS-BORE
    # 感知）；不按比例图用固定 1.9/0.9（原始示意尺寸），缺数据不画矩形
    prop_mode = bool(getattr(proj, "proportional", False))
    if prop_mode:
        big_in = _bore_to_in(big_pt.bore, units_bore)
        small_in = _bore_to_in(small_pt.bore, units_bore)
        half_big = _bore_half_w(big_in) if big_in is not None else 1.9
        half_small = _bore_half_w(small_in) if small_in is not None else 0.9
    else:
        half_big, half_small = 1.9, 0.9

    axis = (0.0, 0.0)
    if run is not None:
        axis = _v2_norm(_v2_sub(proj.page(run[1]), proj.page(run[0])))
        if axis != (0.0, 0.0):
            towards = _v2_sub(small, big)
            if axis[0] * towards[0] + axis[1] * towards[1] < 0:
                axis = _v2_scale(axis, -1.0)
    if axis == (0.0, 0.0):
        axis = _v2_norm(_v2_sub(small, big))
    if axis == (0.0, 0.0):
        return

    if reducer_is_eccentric(comp.type, comp.skey):
        offset = _reducer_flat_offset(comp, big_pt, small_pt, run)
        across = _v2_norm(_v2_sub(proj.raw(offset), proj.raw((0, 0, 0))))
        step = _step_across(_v2_sub(small, big), axis, across)
        if across != (0.0, 0.0) and step is not None:
            # How far the centreline moves across the run *on the page*: the body
            # must be at least that deep or the small end falls off the bottom and
            # the two long edges cross in a bowtie; growing the big end by exactly
            # the step also keeps the flat parallel to the run (flat is always +1).
            half_big = max(half_big, half_small + max(step, 0.0))
    else:
        across = _iso_cross_dir(proj, axis)

    if across == (0.0, 0.0):
        across = _iso_cross_dir(proj, axis)

    canvas.polyline([
        _v2_add(big, _v2_scale(across, half_big)),
        _v2_add(small, _v2_scale(across, half_small)),
        _v2_add(small, _v2_scale(across, -half_small)),
        _v2_add(big, _v2_scale(across, -half_big)),
    ], width=0.4, close=True)


def _step_across(chord: Vec2, axis: Vec2, across: Vec2) -> float | None:
    """The ``across`` component of ``chord``, in page mm.

    Solves ``chord = a*axis + b*across`` for ``b``. ``axis`` and ``across``
    are both projected *world* axes and so are not perpendicular on the page
    -- a dot product would give the wrong answer.
    """
    det = axis[0] * across[1] - axis[1] * across[0]
    if abs(det) < 1e-6:
        return None
    return (axis[0] * chord[1] - axis[1] * chord[0]) / det


def _bore_tag_text(bores, units_bore: str = "MM") -> str | None:
    """变径就地标签文本：'大X小'（降序）；等径、缺径或不足两口征返回 None。

    口径取 PCF 记录的原始数值：MM/DN 文件裸数字（200X50）；英寸文件
    （UNITS-BORE INCH）按车间惯例末尾带英寸双引号（6X4"）。
    """
    vals = [float(b) for b in bores if b]
    if len(vals) < 2:
        return None
    big, small = max(vals), min(vals)
    if big - small < 1e-9:
        return None

    def fmt(b: float) -> str:
        return str(int(round(b))) if abs(b - round(b)) < 1e-9 else f"{b:.1f}"

    tail = '"' if units_bore.upper() in ("INCH", "INCHES") else ""
    return f"{fmt(big)}X{fmt(small)}{tail}"


def _draw_bore_tag(canvas: _Canvas, proj: "Projector", anchor: Vec2,
                   along: Vec2, text: str, gap: float = 3.0,
                   bore_tags: list | None = None) -> None:
    """变径件旁的 '大X小' 就地标签：沿管向倾斜、跨向抬 gap 避开本体线。

    anchor 为标签参考点（变径本体中点、三通中心点或支管端），along 为主管向。
    页面 y 向下，text 旋转角取 atan2(-u.y, u.x)（同 F.W. 标签约定）。
    bore_tags 非空时只收集不画——统一在球标之前画（用户定稿：标签位置
    权威，画在球标前让球标/仪表圈避它；压线时只 ±6mm 小滑不离位）。
    """
    u = _v2_norm(along)
    if u == (0.0, 0.0):
        return
    if u[0] < 0 or (u[0] == 0.0 and u[1] < 0):
        u = (-u[0], -u[1])   # 翻转方向保持文字正立可读
    if bore_tags is not None:
        bore_tags.append((anchor, u, text, gap))
        return
    across = _iso_cross_dir(proj, u)
    angle = math.degrees(math.atan2(-u[1], u[0]))
    cap = _cap_height_mm(5.0)
    rot_off = (-cap / 2 * math.sin(math.radians(angle)),
               -cap / 2 * math.cos(math.radians(angle)))

    def _box_at(lift: float, slide: float) -> tuple[Vec2, tuple]:
        a = _v2_add(anchor, _v2_add(_v2_scale(across, lift),
                                    _v2_scale(u, slide)))
        c = _v2_add(a, rot_off)
        return a, _text_aabb(c, canvas.pdf.get_string_width(text), cap, angle)

    # 墨迹真实 OBB（旋转条带，半长/半宽各留 0.5mm 呼吸位）——标签沿管向
    # 倾斜与邻管线常平行，AABB 会把平行紧邻线罩进框里误报压实、白挪标签
    text_w = canvas.pdf.get_string_width(text)
    half_len = text_w / 2 + 0.5
    half_wid = cap / 2 + 0.5

    def _score(a: Vec2) -> float:
        c = _v2_add(a, rot_off)
        s = 0.0
        # _seg_hits_obb 是三轴精确 SAT（OBB 两轴 + 线段法向）：命中即
        # 真穿过文本条带，逐段累加各次碰撞分
        for p, q in canvas.segments:
            if _seg_hits_obb(p, q, c, u, half_len, half_wid):
                s += 8.0
        for p, q in canvas.dashed_segments:
            if _seg_hits_obb(p, q, c, u, half_len, half_wid):
                s += 25.0
        bx, by, bw, bh = _text_aabb(c, text_w, cap, angle)
        box = (bx - 0.4, by - 0.4, bw + 0.8, bh + 0.8)
        for lb in canvas.label_boxes:
            if (box[0] < lb[0] + lb[2] and lb[0] < box[0] + box[2]
                    and box[1] < lb[1] + lb[3] and lb[1] < box[1] + box[3]):
                s += 30.0
        return s

    # 原位（跨向抬 gap）首选；压上可见几何（管线/尺寸线/虚线）或已放
    # 文字框时沿管向小幅滑移 ±6mm×抬一档——标签无引线不能走远（用户
    # 定稿），±6mm 仍贴着变径件可辨归属；虚线罚 25 重于实线 8（接图
    # 指示压上必躲），压框 30，挪动代价温和（0.6·dist+0.3·slide）
    at, box = _box_at(gap, 0.0)
    best_s = _score(at)
    if best_s:
        for lift in (gap, gap + 2.5, gap + 5.0):
            for slide in (-8.0, -6.0, -4.0, -2.0, 2.0, 4.0, 6.0, 8.0):
                cand_at, cand_box = _box_at(lift, slide)
                cand = (_score(cand_at)
                        + 0.6 * math.dist(anchor, cand_at)
                        + 0.3 * abs(slide)
                        + (1.5 * (lift - gap) if lift > gap else 0.0))
                if cand < best_s:
                    at, box, best_s = cand_at, cand_box, cand
    canvas.label_boxes.append(box)
    canvas.text(at, text, size=5.0, angle=angle)


def _draw_cap(canvas: _Canvas, proj: "Projector", end: Vec2,
              axis_into_pipe: Vec2) -> None:
    """Pipe-end cap: half-ellipse arc facing out of the pipe."""
    # 弧面沿轴测平面横轴（与阀领结/法兰杠/方块端面同族）
    perp = _iso_cross_dir(proj, axis_into_pipe) if proj is not None \
        else _v2_perp(axis_into_pipe)
    r = 1.5
    pts = []
    for step in range(9):
        theta = math.pi * step / 8
        along = -math.sin(theta) * r * 0.9
        across = math.cos(theta) * r
        pts.append(_v2_add(end, _v2_add(_v2_scale(perp, across),
                                        _v2_scale(axis_into_pipe, along))))
    canvas.polyline(pts, width=0.4)


def _draw_box_on_axis(canvas: _Canvas, proj: "Projector", e0: Vec2,
                      e1: Vec2, bore_in: float | None = None,
                      widen: float = 1.0) -> None:
    """Inline box (filter/strainer body) spanning e0-e1 on an iso plane."""
    axis = _v2_norm(_v2_sub(e1, e0))
    # 端面沿轴测平面横轴（与阀领结/法兰杠同族），不用页面垂直
    perp = _iso_cross_dir(proj, axis) if proj is not None else _v2_perp(axis)
    # 按比例图横宽随孔径正比；不按比例图回原始 0.35×自身长度（长度
    # 已是坐标端距，方块读作一段紧凑的盒）
    if bore_in is not None:
        half = _bore_half_w(bore_in) * widen
    else:
        half = max(_v2_len(_v2_sub(e1, e0)) * 0.35, 1.2)
    corners = [
        _v2_add(e0, _v2_scale(perp, half)),
        _v2_add(e1, _v2_scale(perp, half)),
        _v2_add(e1, _v2_scale(perp, -half)),
        _v2_add(e0, _v2_scale(perp, -half)),
    ]
    canvas.polyline(corners, width=0.35, close=True)


_INSTR_FONT = 5.0   # 仪表位号圈字号（与变径就地标签同级）；圈径随文本自适应 ~8mm
_MSG_FONT = 5.5     # MESSAGE 纯标注文字字号（沿用原死代码分支的定稿值）


def _draw_instrument_tag(canvas: _Canvas, anchor: Vec2, comp: Component) -> None:
    """仪表位号圆圈：圈内横排写 TAG 文本（$ 换行拆行，两行竖排居中），
    无 TAG 回退 ITEM-CODE 单行。圈作球标放置（避让已画几何与标签），
    引线从符号锚点拉到圈边；白底圈盖住线头，引线只露圈外一段。"""
    lines = comp.tag_lines or (
        [comp.item_code] if comp.item_code else [])
    if not lines:
        return
    canvas.pdf.set_font("Helvetica", size=_INSTR_FONT)
    text_w = max(canvas.pdf.get_string_width(s) for s in lines)
    cap = _cap_height_mm(_INSTR_FONT)
    r = text_w / 2 + 1.1
    b = canvas.bounds
    if b is not None:
        # 优先放符号上方（图纸惯例）：away_from 取锚点正下方虚拟点，
        # 自然方向即正上方；上方拥挤时放置器自动换斜向/侧向
        centre = canvas.place_label(anchor, 2 * r, 2 * r,
                                    _v2_add(anchor, (0.0, 20.0)),
                                    min_leader=_CALLOUT_LEADER_MM,
                                    avoid_geometry=True,
                                    clearance=_CALLOUT_CLEARANCE_MM)
    else:
        # 无窗口信息（极少）：退回符号正上方固定偏移
        centre = _v2_add(anchor, (0.0, -(r + _CALLOUT_LEADER_MM)))
    d = _v2_sub(centre, anchor)
    ln = _v2_len(d)
    edge = (_v2_add(anchor, _v2_scale(d, (ln - r) / ln))
            if ln > r else centre)
    canvas.line(anchor, edge, width=0.15)
    with canvas.pdf.local_context():
        canvas.pdf.set_fill_color(255, 255, 255)
        canvas.circle(centre, r, width=0.2, fill=True)
    line_h = cap + 0.5
    for i, s in enumerate(lines):
        y = centre[1] + (i - (len(lines) - 1) / 2) * line_h + cap / 2
        canvas.text((centre[0], y), s, size=_INSTR_FONT)


# ---------------------------------------------------------------------------
# Dimensions
#
# Dimension lines and extension bars run along projected world-axis directions
# (isometric skew), so callouts lie on an iso plane instead of screen-
# perpendicular. Point pairs that are not axis-aligned get an *offset box*: a
# dashed rectangle (two axes differ) or cuboid (all three) whose axis-aligned
# legs are dimensioned individually, each on the side that collides least.

_OLET_HALF_MM = 1.9     # along the header: half the fitting's footprint
_OLET_RISE_MM = 1.7     # along the branch: how far it stands off the header
_OLET_BASE_MM = 0.9     # clearance from the header centreline (the weld dot)


def _draw_olet(canvas: _Canvas, proj: Projector, centre: Vec2, branch: Vec2,
               header: Vec2 | None, branch_connected: bool = True) -> Vec2:
    """A weldolet/sockolet/thredolet: a boss sitting on the header.

    Drawn as a rectangle **tangent to the pipeline** -- long edges parallel
    to the header run, standing off it towards the branch -- which on an
    isometric comes out as a skewed parallelogram. The branch centreline
    starts at the fitting's outer face, not at the header centreline, so the
    olet reads as a fitting welded onto the pipe rather than as a bare stub.

    ``branch_connected`` says whether anything is actually piped off the
    outlet (see ``_olet_branch_connected``). When nothing is, the boss is
    drawn on its own and the centreline is suppressed: the branch point still
    orients the fitting, but a centreline reaching out to it would promise a
    run that this spool does not have.

    Previously this was a 0.55 mm stub line plus a 0.8 mm open circle at the
    root -- and the weld pass stamps a 0.7 mm *filled* dot at that same
    point, so the circle was completely buried and the sheet showed nothing
    but a centreline leaving a dot.

    ``header`` is the page-space vector of the run the olet sits on. Without
    it (nothing found under the centre) we fall back to the iso axis most
    square to the branch, which is the header direction whenever the branch
    is perpendicular to the run -- the normal case.
    """
    out = _v2_norm(_v2_sub(branch, centre))
    if out == (0.0, 0.0):
        canvas.circle(centre, 0.8, width=0.3)
        return centre
    along = _v2_norm(header) if header else (0.0, 0.0)
    if along == (0.0, 0.0):
        along = _iso_cross_dir(proj, out)

    # Stand the boss clear of the weld dot at its root: the weld pass stamps a
    # 0.7 mm filled dot there, and a box sharing that edge is half swallowed.
    base = _v2_add(centre, _v2_scale(out, _OLET_BASE_MM))
    half = _v2_scale(along, _OLET_HALF_MM)
    rise = _v2_scale(out, _OLET_RISE_MM)
    root_a, root_b = _v2_add(base, half), _v2_sub(base, half)
    top_a, top_b = _v2_add(root_a, rise), _v2_add(root_b, rise)
    canvas.polyline([root_a, top_a, top_b, root_b], width=0.45, close=True)
    # Branch leaves the outer face of the fitting -- but only if there is a
    # branch to leave for.
    face = _v2_add(base, rise)
    if branch_connected:
        canvas.line(face, branch, width=0.55)
    return face


def _draw_weld_symbol(canvas: _Canvas, proj: Projector, weld: Weld,
                      dot: Vec2, doc=None) -> None:
    """The symbol for one weld: a filled dot.

    Socket-weld marks are a port-layer concern（端口/焊缝分离定稿
    2026-12-17）: the port enumeration (_swf_port_targets) stamps SWF
    symbols from component connection codes, independent of weld records.

    挂点焊三态定稿（用户 2026-12-18「按支管口一侧算」，取代旧虚线环）：
    挂点处焊点只看支管口（BRANCH1）一侧——记录在本图画实心（本函数）；
    记录在邻图画空心环 / 全套没有不画（render.py 焊点循环后的空心环段）。
    旧"虚线圆环示意焊"已废（39005 焊点 10 实锤：推导焊与支管口真记录
    并存的错语义）。dot 不进评分集：焊点在管线上，不得扰动尺寸布局。

    焊点统一 1.4mm 直径（r=0.7，实心/空心环同尺寸，用户定稿 2026-12-18）：
    与分页幻影焊点（render.py _draw_phantom_mate 的 1.4mm 虚线圆）一致；
    预览悬停高亮盖本体 bbox、自动跟随缩到同尺寸。

    ERECTION 大叉 X（定稿 2026-12-24：初版 WELD 自带 ERECTION-ITEM →
    「不可靠，改用 skey 判断」）：SKEY 尾码 WS/WO/WF（erection 焊族，
    与 label FW/FFW 同源）→ 在焊点叠 ±1.5mm 对角大叉（笔画 0.2 细线、
    record=False 不进尺寸评分集）。X 的基向量顺管道走向（_nearest_
    pipe_run_dir 取 u、页面垂直 v，退化回退正交基）——等轴测里随
    管向旋转。X 画在独立 tagged("welderx") 单标签内：不进 weld 语义集
    （悬停距离/联合 bbox 高亮不受影响），点击穿透无动作（用户定稿
    2026-12-24「大叉不用能点，只要焊点能选中」）。
    """
    canvas.dot(dot, r=0.7)
    if weld.erection_mark:
        # X = 符号式轴测投影（用户定稿 2026-12-24「两个垂直的线组成X像
        # 符号绕主管旋转」+「转完两条线长度不一样」）：本地垂直等臂十字
        # 经 (u,v) 基映射——u=管向、v=_across_v 跨轴投影（单位但与 u 非
        # 正交，等轴测典型 120°），对角线 u±v 在页面上恒垂直（|u|=|v|）
        # 但臂长不等（|u+v| : |u−v| 典型 1 : 1.73 → 3.0/5.2mm）——与管件
        # 符号同族真投影观感；跨向退化回退页面垂直（等臂对称）
        u = (1.0, 0.0)
        v = None
        if doc is not None:
            wp = (weld.x, weld.y, weld.z)
            run = _nearest_pipe_run_dir(proj, doc, dot, wp)
            if run is not None:
                d, dw = run
                ln = _v2_len(d)
                if ln > 1e-9:
                    u = (d[0] / ln, d[1] / ln)
                v = _across_v(proj, dw, wp, u)
        if v is None:
            v = _v2_perp(u)
        arms = ((u[0] + v[0], u[1] + v[1]), (u[0] - v[0], u[1] - v[1]))
        # X 单标签（"welderx",）：GUI 点击穿透无动作（用户定稿
        # 2026-12-24「大叉不用能点，只要焊点能选中」）——三元组方案
        # 已弃；单标签同时是 tags[1] 越界崩溃的源头，pcf_app 有守卫
        with canvas.tagged("welderx"):
            rr = 1.5
            for d in arms:
                canvas.line((dot[0] - rr * d[0], dot[1] - rr * d[1]),
                            (dot[0] + rr * d[0], dot[1] + rr * d[1]),
                            width=0.2, record=False)   # 细线（用户 2026-12-24）


# --- 传统 Isogen 管架符号 ---------------------------------------------------
# SKEY 语义来自 Smart Isogen SystemMaterialData.xml 的 Supports 段：
#   01HG/空=承重支撑, ANCH=固定架, GUID=导向架, SPRG=弹簧支吊架, HANG=吊架
#   （DUCK/SKID/SLVE 等暂按承重画法）。.ASC 方向模式（501 尾参）：
#   0=顺管道方向, 2=固定方向（SUPPORT-DIRECTION UP/DOWN 翻转）,
#   3=三轴六向（ANCH 双箭头，方向由 SUPPORT-DIRECTION 的世界轴决定）。
_SUPPORT_WORLD_DIRS = {
    "UP": (0, 0, 1), "DOWN": (0, 0, -1),
    "NORTH": (0, 1, 0), "N": (0, 1, 0), "Y+": (0, 1, 0), "Y": (0, 1, 0),
    "SOUTH": (0, -1, 0), "S": (0, -1, 0), "Y-": (0, -1, 0),
    "EAST": (1, 0, 0), "E": (1, 0, 0), "X+": (1, 0, 0), "X": (1, 0, 0),
    "WEST": (-1, 0, 0), "W": (-1, 0, 0), "X-": (-1, 0, 0),
    "Z+": (0, 0, 1), "Z": (0, 0, 1), "Z-": (0, 0, -1),
}
_PIPE_RUNS_CACHE: dict[int, list] = {}


def _nearest_pipe_run_dir(proj: "Projector", doc, at: Vec2,
                          world_at: Vec3 | None = None):
    """支架点附近管道走向；返回 (页空间方向, 世界空间方向)，找不到返回 None。

    世界方向用于推导跨管的世界轴（等轴测里跨管偏移沿世界轴的 30° 投影）。
    world_at 给定时，世界距离≈0（支架真立在管线上）的管段优先，其间再按
    页面距离定夺——支架常立在弯头端口上，页面最近的可能只是邻跨接续短管。
    候选集含弯头/三通的腿（centre→端点），端口上的支架才能命中真正管轴。
    """
    runs = _PIPE_RUNS_CACHE.get(id(proj))
    if runs is None:
        runs = []
        for comp in doc.real_components():
            cls = classify(comp.type, comp.skey)
            pairs: list[tuple[Vec3, Vec3, bool]] = []
            if cls == "PIPE" and len(comp.end_points) >= 2:
                pairs.append((comp.end_points[0].xyz,
                              comp.end_points[1].xyz, False))
            elif (cls in ("ELBOW", "TEE") and comp.centre_points
                    and comp.end_points):
                cw = comp.centre_points[0].xyz
                pairs = [(cw, ep.xyz, True) for ep in comp.end_points]
            for w0, w1, leg in pairs:
                a = proj.page(w0)
                b = proj.page(w1)
                d = _v2_sub(b, a)
                if _v2_len(d) > 1e-6:
                    runs.append((a, d,
                                 (w1[0]-w0[0], w1[1]-w0[1], w1[2]-w0[2]),
                                 w0, w1, leg))
        _PIPE_RUNS_CACHE.clear()
        _PIPE_RUNS_CACHE[id(proj)] = runs
    best, best_key = None, (1e18, 1e18)
    px, py = at
    for a, d, dw, w0, w1, leg in runs:
        if world_at is None and leg:
            continue           # 页面最近回退保持旧候选集（仅 PIPE）
        ax, ay = a
        dx, dy = d
        t = ((px - ax) * dx + (py - ay) * dy) / (dx * dx + dy * dy)
        t = max(0.0, min(1.0, t))
        dist = math.hypot(px - ax - t * dx, py - ay - t * dy)
        if world_at is not None:
            sd = (w1[0]-w0[0], w1[1]-w0[1], w1[2]-w0[2])
            denom = sd[0]*sd[0] + sd[1]*sd[1] + sd[2]*sd[2]
            if denom > 1e-12:
                tw = ((world_at[0]-w0[0]) * sd[0]
                      + (world_at[1]-w0[1]) * sd[1]
                      + (world_at[2]-w0[2]) * sd[2]) / denom
                tw = max(0.0, min(1.0, tw))
                wdist = math.sqrt(
                    (world_at[0]-w0[0]-tw*sd[0]) ** 2
                    + (world_at[1]-w0[1]-tw*sd[1]) ** 2
                    + (world_at[2]-w0[2]-tw*sd[2]) ** 2)
            else:
                wdist = 1e18
            if wdist > 1.0:      # 1mm 内才算"立在管上"，否则维持页面最近
                continue
            key = (wdist, dist)
        else:
            key = (dist, 0.0)
        if key < best_key:
            best_key, best = key, (d, dw)
    if best is None and world_at is not None:
        return _nearest_pipe_run_dir(proj, doc, at)
    return best


def _draw_support_symbol(canvas: _Canvas, at: Vec2, comp,
                         proj=None, doc=None) -> None:
    """Pipe-support symbol: .ASC library first (oriented along the run),
    hand-drawn Isogen support marks as fallback (see block below)."""
    skey = (comp.skey or "").upper()
    text = " ".join([comp.description or "",
                     comp.get("SUPPORT-TYPE") or ""]).upper()
    direction = (comp.get("SUPPORT-DIRECTION") or "DOWN").upper()
    s = -1.0 if direction == "UP" else 1.0     # 图面 y 向下；UP 时符号画到上方
    x, y = at
    w = 0.3

    # 优先使用 Isogen Symbol Editor 导出的 .ASC 符号库（symbols 目录）
    try:
        found = find_symbol(skey)
    except Exception:
        found = None
    if found:
        sym, orient = found
        xs = [c for seg in sym for c in (seg[0], seg[2])]
        ys = [c for seg in sym for c in (seg[1], seg[3])]
        extent = max(max(xs) - min(xs), max(ys) - min(ys), 1e-6)
        scale = 4.5 / extent                    # 归一化到约 4.5mm

        def draw_frame(u, v, sf):
            """按局部坐标系 (u=符号X轴, sf*v=符号Y轴) 画解码出的 ASC 几何"""
            for x1, y1, x2, y2 in sym:
                canvas.line(
                    (x + (x1 * u[0] + sf * y1 * v[0]) * scale,
                     y + (x1 * u[1] + sf * y1 * v[1]) * scale),
                    (x + (x2 * u[0] + sf * y2 * v[0]) * scale,
                     y + (x2 * u[1] + sf * y2 * v[1]) * scale),
                    width=w)

        if orient == 3 and proj is not None and comp.co_ords:
            # 三轴同画（ANCH）：X/Y/Z 三个世界轴向各画一次 ASC 几何
            wp = comp.co_ords[0].xyz
            for d3 in ((1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0)):
                a = proj.page(wp)
                b = proj.page((wp[0] + d3[0], wp[1] + d3[1], wp[2] + d3[2]))
                ln = math.hypot(b[0] - a[0], b[1] - a[1])
                if ln <= 1e-9:
                    continue
                u = ((b[0] - a[0]) / ln, (b[1] - a[1]) / ln)
                draw_frame(u, (-u[1], u[0]), 1.0)
            return

        # 符号局部坐标系：X 轴 = u（符号杆/线方向），Y 轴 = s*v（侧向）
        u = (1.0, 0.0)
        v = (0.0, 1.0)
        if orient == 0 and proj is not None and doc is not None:
            # 顺管道：符号 X 轴对齐管段；跨管方向取"垂直于管轴的世界轴"的投影
            # （等轴测中为 30° 斜向，立管上两条线因此有高度差）
            world_at = comp.co_ords[0].xyz if comp.co_ords else None
            run = _nearest_pipe_run_dir(proj, doc, at, world_at)
            if run is not None:
                d, dw = run
                ln = _v2_len(d)
                u = (d[0] / ln, d[1] / ln)
                across = (1.0, 0.0, 0.0)
                if dw is not None:
                    axis = max(range(3), key=lambda i: abs(dw[i]))
                    # X 向管跨 Y；Y/Z 向管跨 X（跨管轴一律取水平轴）
                    across = (0.0, 1.0, 0.0) if axis == 0 else (1.0, 0.0, 0.0)
                if comp.co_ords:
                    wp = comp.co_ords[0].xyz
                    a2 = proj.page(wp, apply_offset=False)
                    b2 = proj.page((wp[0] + across[0], wp[1] + across[1],
                                    wp[2] + across[2]), apply_offset=False)
                    vn = math.hypot(b2[0] - a2[0], b2[1] - a2[1])
                    if vn > 1e-9:
                        v = ((b2[0] - a2[0]) / vn, (b2[1] - a2[1]) / vn)
        draw_frame(u, v, s)
        return

    stem_y = 2.2

    def stem_and_base():
        canvas.line((x, y + s * 0.4), (x, y + s * stem_y), width=w)
        canvas.line((x - 1.8, y + s * stem_y), (x + 1.8, y + s * stem_y), width=w)

    if "SPRG" in skey or "SPRING" in text or "弹簧" in text:
        # 弹簧支吊架：锯齿弹簧 + 端板
        pts = [(x, y + s * 0.4)]
        for i in range(4):
            pts.append((x + (0.9 if i % 2 == 0 else -0.9), y + s * (0.9 + 0.5 * i)))
        pts.append((x, y + s * 3.1))
        canvas.polyline(pts, width=w)
        canvas.line((x - 1.6, y + s * 3.5), (x + 1.6, y + s * 3.5), width=w)
    elif "GUID" in skey or "GUIDE" in text or "STEADY" in text or "导向" in text:
        # 导向架：立柱 + 底座 + 两侧导向板
        stem_and_base()
        canvas.line((x - 1.8, y + s * stem_y), (x - 1.8, y + s * 0.8), width=w)
        canvas.line((x + 1.8, y + s * stem_y), (x + 1.8, y + s * 0.8), width=w)
    elif "ANCH" in skey or "ANCHOR" in text or "固定" in text:
        # 固定架：立柱 + 底座 + 交叉斜撑
        stem_and_base()
        canvas.line((x - 1.0, y + s * 0.8), (x + 1.0, y + s * 2.1), width=w)
        canvas.line((x + 1.0, y + s * 0.8), (x - 1.0, y + s * 2.1), width=w)
    elif "HANG" in skey or "HANGER" in text or "吊" in text:
        # 吊架：吊杆 + 顶板
        canvas.line((x, y + s * 0.4), (x, y + s * 2.6), width=w)
        canvas.line((x - 1.6, y + s * 2.6), (x + 1.6, y + s * 2.6), width=w)
    else:
        # 默认承重支撑（01HG）：立柱 + 底座 + 斜线阴影
        stem_and_base()
        for dx in (-1.3, 0.0, 1.3):
            canvas.line((x + dx, y + s * stem_y),
                        (x + dx - 0.7, y + s * (stem_y + 0.8)), width=w)


_CALLOUT_FONT = 6.0
_CALLOUT_CAP = _cap_height_mm(_CALLOUT_FONT)
_CALLOUT_PAD_MM = 0.6        # very tight padding around the number
_CALLOUT_LEADER_MM = 6.0     # shortest leader the placer will accept
_CALLOUT_CLEARANCE_MM = 1.0  # whitespace a box keeps from drawn geometry


# Whitespace a callout's *leader foot* keeps from a neighbouring fitting's anchor
# or a weld dot, in page mm -- inside it the leader reads as pointing at the neighbour.
_ANCHOR_CLEARANCE_MM = 3.0

# Where along a pipe its cut-piece callout may point, as fractions of the run:
# midpoint first, quarter points as the escape route when a fitting is welded
# on at the middle.
_PIPE_ANCHOR_FRACTIONS = (0.5, 0.3, 0.7)


def _pipe_anchor_options(comp: Component, proj: Projector) -> list[Vec2]:
    """Points along a pipe its callout leader may land on, best first.

    A pipe's anchor was hard-wired to the midpoint of its projected body, and
    a midpoint is exactly where a branch tends to be: an olet welded into the
    middle of a run put the cut-piece leader on the olet symbol and its weld
    dot every time, with the balloon then squeezed between the olet's own
    number and the spool label. The box could move; the foot could not.
    """
    eps = comp.end_points
    if len(eps) < 2:
        return []
    a, b = proj.page(eps[0].xyz), proj.page(eps[-1].xyz)
    span = _v2_sub(b, a)
    return [_v2_add(a, _v2_scale(span, t)) for t in _PIPE_ANCHOR_FRACTIONS]


def _crowding_cost(point: Vec2, occupied: list[Vec2]) -> float:
    """What it costs to land a leader foot at ``point``.

    Priced per neighbour rather than as a yes/no, so a foot with one fitting
    nearby beats one with three, and a foot that merely comes close beats one
    that lands on top.
    """
    cost = 0.0
    for other in occupied:
        gap = _v2_len(_v2_sub(point, other))
        if gap < _ANCHOR_CLEARANCE_MM:
            cost += 4.0 * (1.0 - gap / _ANCHOR_CLEARANCE_MM)
    return cost


def _draw_callout_box(canvas: _Canvas, anchor: Vec2, label: str,
                      draw_centre: Vec2,
                      options: list[Vec2] | None = None,
                      occupied: list[Vec2] | None = None,
                      occupied_subtract: list[Vec2] | None = None
                      ) -> tuple[Vec2, Vec2]:
    """One square or rectangular callout box with a leader to the run.

    The single style for **everything the shop has to identify** -- a fitting's
    item number and a cut piece's label alike: same kind of mark, one convention.
    Every callout stands clear of the centreline and points at its run -- bare
    labels force proximity-inference, which fails on busy sheets or wherever
    the warp brings two runs close.

    ``occupied_subtract``：障碍集含自身锚点时减去其拥挤代价（_crowding_cost
    是逐邻居线性求和，减法与按索引排除数学等价）——调用方免建每管过滤副本。
    """
    canvas.pdf.set_font("Helvetica", size=_CALLOUT_FONT)
    tw = canvas.pdf.get_string_width(label)
    box_h = _CALLOUT_CAP + 2 * _CALLOUT_PAD_MM
    box_w = max(tw, _CALLOUT_CAP) + 2 * _CALLOUT_PAD_MM
    if options:
        anchor, pos = canvas.place_label_multi(
            options, box_w, box_h, draw_centre,
            min_leader=_CALLOUT_LEADER_MM, avoid_geometry=True,
            clearance=_CALLOUT_CLEARANCE_MM,
            anchor_cost=lambda p: (
                _crowding_cost(p, occupied or [])
                - _crowding_cost(p, occupied_subtract or [])))
    else:
        pos = canvas.place_label(anchor, box_w, box_h, draw_centre,
                                 min_leader=_CALLOUT_LEADER_MM,
                                 avoid_geometry=True,
                                 clearance=_CALLOUT_CLEARANCE_MM)
    # Leader to the box *edge*, so the run of it is visible rather than
    # buried under the knockout, then the box over the top of it.
    edge = _box_edge_toward(pos, anchor, box_w, box_h)
    canvas.line(anchor, edge, width=0.15)
    with canvas.pdf.local_context():
        canvas.pdf.set_fill_color(255, 255, 255)
        canvas.pdf.set_line_width(0.2)
        canvas.pdf.rect(pos[0] - box_w / 2, pos[1] - box_h / 2, box_w, box_h,
                        style="DF")
    canvas.text((pos[0], pos[1] + _CALLOUT_CAP / 2), label, size=_CALLOUT_FONT)
    return anchor, pos


def _draw_callouts(canvas: _Canvas, proj: Projector, comps, anchors, bom_rows,
                   pipe_labels: dict[int, str], draw_centre,
                   every_instance: bool = True,
                   weld_dots: list[Vec2] | None = None,
                   tolerance: float = 1e-3) -> list[Callout]:
    """Draw component callouts -- one style for materials and cut pieces.

    Pipe pieces carry their cut-list name (e.g. "2A") and everything else its
    BOM item number, but both are drawn as the same square box offset from
    the centreline with a leader to the component. Pipe labels are placed
    first, so where the sheet is tight they get the shorter leaders: a cut
    piece is bound to one specific run, while an item number identifies a
    fitting that the box itself sits beside.

    With ``every_instance`` (the default) each component on the sheet gets its
    own box, so a BOM row of qty 6 balloons six times -- a fitter has to be
    able to identify the fitting in front of them, and a single balloon on one
    of six identical elbows does not do that. With it False only the first
    instance of each BOM row is ballooned.

    A **pipe** callout gets three places along its run to point at rather than
    one; a **fitting**'s stays on the fitting, because a balloon that does not
    point at the part it numbers is worse than a crowded one.
    """
    callouts: list[Callout] = []
    dots = list(weld_dots or [])
    # 全量障碍集建一次（原每根管重建 filtered 列表是 O(P²)）：排除自身
    # 锚点经 occupied_subtract 代价减法（线性求和，等价按索引排除）
    occupied_all: list[Vec2] = list(anchors.values()) + dots

    # -- pass 1: pipe item-number callouts（Isogen 惯例：直管也标 BOM 项号） --
    for idx, (comp, _ref) in enumerate(comps):
        if idx not in anchors or classify(comp.type, comp.skey) != "PIPE":
            continue
        # 对侧边界虚线副本（CONTINUATION/EXCLUDE）不在 BOM/切割表：同料号键
        # 会命中实管行，给它标项号等于虚线管假记料（BR3S-30001 虚线上标 3）
        if comp.is_continuation_copy() or comp.material_excluded():
            continue
        row = bom_rows.get(_bom_key(comp))
        label = str(row["item"]) if row else pipe_labels.get(idx)
        if not label:
            continue
        anchor = anchors[idx]
        # What the foot must keep clear of: every *other* component's anchor and
        # every weld dot -- the pipe's own anchor is one of the candidates, not
        # an obstacle.
        with canvas.tagged("callout", label):
            anchor, pos = _draw_callout_box(
                canvas, anchor, label, draw_centre,
                options=_pipe_anchor_options(comp, proj) or [anchor],
                occupied=occupied_all,
                occupied_subtract=[anchors[idx]])
        callouts.append(Callout(
            item=label, kind="pipe", x_mm=round(pos[0], 2), y_mm=round(pos[1], 2),
            anchor_x_mm=round(anchor[0], 2), anchor_y_mm=round(anchor[1], 2)))

    # -- pass 2: material item-number callouts ------------------------------
    # 垫片/螺栓优先并入任一端实际相邻的法兰（顺序“法兰/螺栓/垫片”）；两端都
    # 没有法兰时不并入阀门、三通等父件，单独出“螺栓/垫片”球标。
    flanges = [(i, comp) for i, (comp, _ref) in enumerate(comps)
               if looks_like_flange(comp.type, comp.description, comp.skey)]
    # 法兰点网格桶（原每垫片/螺栓 × 全法兰 × 全点 any() 是 O(children×F×
    # pts) 全量 dist）：格边=容差，27 邻桶覆盖圈内候选；命中取法兰索引
    # 最小者（与原 next() 按列表序取第一个数学一致）
    _fcell: dict[tuple[int, int, int], list[tuple[int, Vec3]]] = {}
    for i, flange in flanges:
        for q in flange.all_points():
            _fcell.setdefault(
                (round(q.xyz[0] / tolerance), round(q.xyz[1] / tolerance),
                 round(q.xyz[2] / tolerance)), []).append((i, q.xyz))
    flange_children: dict[int, dict[str, str]] = {}
    loose_children: dict[tuple[str, str], dict[str, str]] = {}
    loose_anchors: dict[tuple[str, str], Vec2] = {}
    for idx, (child, child_ref) in enumerate(comps):
        child_type = child.type.upper()
        if child_type not in ("GASKET", "BOLT"):
            continue
        child_row = bom_rows.get(_bom_key(child))
        child_points = child.all_points()
        if child_row is None or not child_points:
            continue
        hits: set[int] = set()
        for p in child_points:
            cx, cy, cz = (round(p.xyz[0] / tolerance),
                          round(p.xyz[1] / tolerance),
                          round(p.xyz[2] / tolerance))
            for dx in (-1, 0, 1):
                for dy in (-1, 0, 1):
                    for dz in (-1, 0, 1):
                        for fi, qxyz in _fcell.get(
                                (cx + dx, cy + dy, cz + dz), ()):
                            if geometry.dist(p.xyz, qxyz) <= tolerance:
                                hits.add(fi)
        near_flange = min(hits) if hits else None
        if near_flange is not None:
            group = flange_children.setdefault(near_flange, {})
        else:
            master = (child.get("MASTER-COMPONENT-IDENTIFIER") or "").strip()
            group_key = (child_ref, master or f"#{idx}")
            group = loose_children.setdefault(group_key, {})
            if group_key not in loose_anchors:
                projected = [proj.page(p.xyz) for p in child_points]
                loose_anchors[group_key] = (
                    sum(p[0] for p in projected) / len(projected),
                    sum(p[1] for p in projected) / len(projected))
        group[child_type] = str(child_row["item"])

    done: set[tuple] = set()
    for idx, (comp, _ref) in enumerate(comps):
        if idx not in anchors or classify(comp.type, comp.skey) == "PIPE":
            continue
        if comp.type.upper() in ("GASKET", "BOLT"):
            continue
        key = _bom_key(comp)
        row = bom_rows.get(key)
        if row is None:
            continue
        if not every_instance:
            if key in done:
                continue
            done.add(key)
        label = str(row["item"])
        children = flange_children.get(idx, {})
        label = "/".join([label] + [children[k] for k in ("BOLT", "GASKET")
                                    if k in children])
        anchor = anchors[idx]
        with canvas.tagged("callout", label):
            _anchor, pos = _draw_callout_box(canvas, anchor, label, draw_centre)
        callouts.append(Callout(
            item=label, kind="material",
            x_mm=round(pos[0], 2), y_mm=round(pos[1], 2),
            anchor_x_mm=round(anchor[0], 2), anchor_y_mm=round(anchor[1], 2)))

    for group_key, children in loose_children.items():
        anchor = loose_anchors.get(group_key)
        if anchor is None:
            continue
        label = "/".join(children[k] for k in ("BOLT", "GASKET") if k in children)
        with canvas.tagged("callout", label):
            _anchor, pos = _draw_callout_box(canvas, anchor, label, draw_centre)
        callouts.append(Callout(
            item=label, kind="material",
            x_mm=round(pos[0], 2), y_mm=round(pos[1], 2),
            anchor_x_mm=round(anchor[0], 2), anchor_y_mm=round(anchor[1], 2)))

    return callouts

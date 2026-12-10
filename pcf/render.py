"""Rules-based single-line isometric PDF rendering with weld capture.

True isometric projection after north-axis/quadrant orientation, with
picture-only departures: not-to-scale warp, plan shear tilting flat
45-degree runs off vertical (RenderOptions.skew_deg / set_skew), and chain
layout in schematic mode. Welds draw as dots -- numbered balloons live in
the weld-tracking overlay -- with page positions captured in the same pass.
Callouts are one style for everything; continuation callouts mark every
declared sheet exit (see continuations.py); dimension lines and their text
lie on isometric planes (see _plan_dim_geometry()).
"""

from __future__ import annotations

import json
import math
import os
import re
import sys
from contextlib import contextmanager
from dataclasses import dataclass, field, replace
from datetime import date as _date
from itertools import permutations
from pathlib import Path

from . import geometry
from .continuations import Continuation, reference_names
from .cutlist import CutPiece, bend_arc_len, build_cutlist
from .dims import (DEFAULT_OFFSET_MM, Dimension, flange_face,
                   infer_dimensions, load_sidecar, merge_with_sidecar)
from .model import Component, PcfDocument, Point
from .sheetpack import PagePlan, SheetInfo, plan as _plan_sheets
from .skeys import (classify, connection_from_skey, is_annotation_symbol,
                    is_slip_on_flange, is_weld_coupling, looks_like_flange,
                    mirror_from_skey, reducer_is_eccentric, type_from_skey,
                    valve_subtype)
from .splitmerge import split_pages
from .units import (coord_to_inch_factor, format_bore, format_feet_inches,
                    format_length, format_mm, is_metric_units)
from .welds import (GAP_COUPLING_MAX_INCHES, Weld, apply_number_overrides,
                    component_spools, derive_welds, weld_key)

Vec2 = tuple[float, float]
Vec3 = tuple[float, float, float]

_COS30 = math.cos(math.radians(30))
_SIN30 = math.sin(math.radians(30))

_PAPERS = {
    "tabloid": (431.8, 279.4),   # 11x17 - the industry standard iso sheet
    "a3": (420.0, 297.0),
    "letter": (279.4, 215.9),
    "a4": (297.0, 210.0),
    "a1": (841.0, 594.0),        # 合并总图固定幅面（横向）
}

_QUADRANT_INDEX = {"NE": 0, "NW": 1, "SW": 2, "SE": 3}

# 分页 1:1 最近点回退下，尺寸锚点（管中心线 landmark，注册点在管底连接
# 标高，纯竖直差一个半径量级的 Δz≈10-41mm）在 σ 回退把它甩离注册点可见
# （≥0.5mm）时吸附贴管——σ 局部压缩比若取到符号弦长对（弯头弧弦 31.75mm
# 世界 / 5.4mm 页面 ≈ σ0.21，而真实线比例 ~0.004）会把 Δz 放大成 8.6mm
# 离轴偏移，尺寸线随之倾斜甩离主管（2105-BR4S-30001 SHT4 的 19990/18135）。
# 吸附仅作用于尺寸端点读取路径（snap_nearest=True，_plan_best_dim）；带水
# 平分量的差是真实几何（阀中心距法兰面半阀长），位移不可见（<0.5mm）保持
# 已提交 σ 行为（否则 0.4mm 端点搬动也扰动碰撞评分让尺寸翻边）。阈值覆盖
# DN≤350 半径量级的建模口径差，真实管段世界距上千 mm 不会误吸附。
_NEAREST_SNAP_MM = 200.0
_NEAREST_SNAP_XY_MM = 0.01
_NEAREST_SNAP_MIN_SHIFT_MM = 0.5


@dataclass
class RenderOptions:
    """Every knob controlling one rendering pass (sheet, layout, tables)."""

    # 11x17 (tabloid/ledger) is the construction-industry standard iso sheet.
    paper: str = "tabloid"
    north_axis: str = "Y"            # Y | X | Y-decreasing | X-decreasing
    # ISOGEN 默认视角：北向标指向图面左上（西偏北 30°）——对照实测
    # 2105 参考图（Y/SE 组合：+Y→210°左上、+X→330°右上、EL→竖直）
    quadrant: str = "SE"             # NE | NW | SW | SE
    logo_path: str | None = None
    company_lines: list[str] = field(default_factory=list)
    project: str = ""
    job: str = ""
    drawing_no: str = ""
    revision: str = "0"
    date: str = ""
    requirements: list[str] = field(default_factory=list)
    # Numbered NOTES block on the drawing face, e.g. ["PWHT REQUIRED",
    # "CRITICAL CHECK VALVE INSPECTION REQUIRED"].
    notes: list[str] = field(default_factory=list)
    # DRAWING PROPERTIES title-block column, e.g. {"LINE SPEC": "CS150",
    # "MATERIAL": "A106-B"}. Insertion order is print order.
    properties: dict[str, str] = field(default_factory=dict)
    show_dimensions: bool = True
    # 焊点圆点/编号绘制开关（derive_welds 与 RenderResult.welds 数据不受
    # 影响）。合并总图只看走向/接图关系，关掉后图面不出焊点。
    show_welds: bool = True
    # 合并总图管线配色：{管线号: (r,g,b)}。设置后每条管线的管线/元件按线
    # 着色（接图块/图框等公共件保持黑色），原材料表栏位改画管线图例——
    # PDF 出带框面板，预览画同栏位的无框图例（版面与 PDF 一致）。
    pipeline_colors: dict[str, tuple[int, int, int]] | None = None
    # Page length (mm) of the bar drawn across a flange's gasket face; 按比例
    # 图按孔径拟合，此值仅在缺孔径时兜底。
    flange_bar_mm: float = 3.8
    show_bom: bool = True
    show_cut_table: bool = True
    # 材料表/切管表列宽比例（GUI 分区条拖出）：各列占比、和≈1，None=默认布局。
    # 面板宽随纸型变化，比例制跨纸型稳定且天然满足列宽总和=总宽。
    bom_col_ratios: list[float] | None = None
    cut_col_ratios: list[float] | None = None
    detect_ffw: bool = False
    dims_sidecar: str | None = None  # read overrides from here when set
    # Callout crowding: 1.0 default, 1.35 spread, 0.74 pack; clamped [0.4, 3.0]. Only
    # leadered material callouts move; weld dots and pipe labels are fixed to geometry.
    balloon_spread: float = 1.0
    # Balloon every instance of a material item so a fitter can identify each
    # fitting; False = one balloon per BOM row (quieter, fittings unidentified).
    balloon_every_instance: bool = True
    # Schematic drawing: runs compress/stretch so spans land in [nts_min_mm, nts_max_mm],
    # sheet stamped NOT TO SCALE. Warps ONLY the picture; lengths/BOM/dimension text stay true.
    not_to_scale: bool = True
    nts_min_mm: float = 8.0
    nts_max_mm: float = 70.0
    # Visual skew (degrees): tilts flat 45/135/225/315-degree runs off vertical (they would
    # project dead vertical like a riser). Only when such a run exists; picture-only. 0 disables.
    skew_deg: float = 10.0
    # Hybrid mode: grouping attribute naming the spools (e.g. SPOOL-IDENTIFIER). Spool regions
    # get labels; welds joining two spools become field welds ("F.W." tag, "Field Weld" CSV note).
    spool_key: str | None = None
    # 管线清单实时预览：只画图面内容（管线/符号/焊点/尺寸/注释/北向标/
    # NTS 戳），不出图框、标题栏、BOM/切割表等"图纸家具"。
    preview: bool = False
    # Sheet exits: one entry per END-CONNECTION-PIPELINE (point = CO-ORDS, name = reference),
    # built by continuations.build_continuation_map() over the rendered document set.
    continuations: list[Continuation] = field(default_factory=list)
    # 图名 → PcfDocument（批量渲染传入）：分图幻影件需邻图文档画断点对侧虚线幻影；
    # 单图渲染为空时幻影退化为只画接续标记。
    neighbour_docs: dict[str, PcfDocument] | None = None
    # 预览点击改号的编号覆盖表：{weld_key: 编号}，允许重复号，只动覆盖点；
    # 编号不落库（无 sidecar），GUI 经 render_preview_scene 传入。
    weld_number_overrides: dict[str, int] | None = None


@dataclass
class WeldPosition:
    """One weld: page anchor, identity and neighbours for CSV/tracking."""

    number: int
    label: str
    joint: str | None
    nps: str
    x_mm: float          # weld dot, page mm (top-left origin) -- the anchor
    y_mm: float          # the weld-tracking overlay places its own balloon
    world_x: float
    world_y: float
    world_z: float
    pipeline: str
    description: str | None
    neighbors: str
    uci: str = ""        # UNIQUE-COMPONENT-IDENTIFIER of the weld record
    spool: str = ""      # spool value ("SP-1"; "SP-1 / SP-2" at a boundary)
    notes: str = ""      # "Field Weld" for inter-spool joints (hybrid mode)
    sheet: str = ""      # 分页页号（"p1"；单页输出为空）


@dataclass
class BomLine:
    """One material-list row aggregated per component kind + size."""

    item: str
    description: str
    nps: str
    cls: str             # component class (PIPE, VALVE, FLANGE, ...)
    qty: int
    length_in: float     # total length for PIPE rows (inches); 0 otherwise
    weight: float
    ucis: str = ""       # ";"-joined UNIQUE-COMPONENT-IDENTIFIERs in the row
    code: str = ""       # original ITEM-CODE (balloon uses sequential item no.)
    sheet: str = ""      # 分页页号（"p1"；单页输出为空）


@dataclass
class Callout:
    """One balloon on the sheet: label position plus its anchored part."""

    item: str            # item-code (material) or cut label (pipe)
    kind: str            # "material" | "pipe"
    x_mm: float          # label centre, page mm
    y_mm: float
    anchor_x_mm: float   # component the callout points at
    anchor_y_mm: float
    leadered: bool


@dataclass
class RenderResult:
    """What render_pdf hands back: the PDF plus per-sheet data for export."""

    pdf_path: Path
    page_width_mm: float
    page_height_mm: float
    welds: list[WeldPosition]
    dimensions: list[Dimension]
    cut_pieces: list[CutPiece]
    bom: list[BomLine] = field(default_factory=list)
    callouts: list[Callout] = field(default_factory=list)
    continuations: list[Continuation] = field(default_factory=list)
    bom_truncated: bool = False
    cut_truncated: bool = False
    warnings: list[str] = field(default_factory=list)
    pages: int = 1       # NTS 1:1 自动分页后的页数（单页恒 1）


# ---------------------------------------------------------------------------
# Projection


def _orient_plan(x: float, y: float, north_axis: str) -> tuple[float, float]:
    """Map PCF plan coordinates to (east, north)."""
    axis = north_axis.upper()
    if axis == "Y":
        return x, y
    if axis == "X":
        return -y, x
    if axis == "Y-DECREASING":
        return -x, -y
    if axis == "X-DECREASING":
        return y, -x
    return x, y


def _rotate_quadrant(e: float, n: float, quadrant: str) -> tuple[float, float]:
    """Rotate the plan by 90°·k so ``quadrant`` faces the upper-left."""
    k = _QUADRANT_INDEX.get(quadrant.upper(), 0)
    for _ in range(k):
        e, n = n, -e
    return e, n


class Projector:
    """Model → page mapping: orientation, NTS warp, plan skew and fit.

    The same instance serves both rendering and page-space measurement
    (dimension planning, label placement), so every derived view of the
    drawing goes through raw()/page() to stay consistent.
    """

    def __init__(self, options: RenderOptions):
        self.north_axis = options.north_axis
        self.quadrant = options.quadrant
        # Optional not-to-scale warp: monotonic per-axis world remap before projection;
        # directions/topology survive, only drawn span lengths change.
        self.warp = None
        # Plan shear that tilts the flat 45-degree run off vertical; see
        # set_skew(). 0.0 = pure isometric.
        self.skew = 0.0
        # Page transform, set by fit():
        self.scale = 1.0
        self.offset = (0.0, 0.0)
        # 偏心变径正算出口带动小端侧管线的图面平移（世界坐标键）。
        self.point_offsets: dict[Vec3, Vec2] = {}
        # 出图模式：True=按比例（符号铺满实际端距），False=不按比例示意
        # （符号恒等比 sx=sy，端点/尺寸锚随符号端面走）。
        self.proportional = not options.not_to_scale
        # 链式布局（示意）专用：整图示意缩放（管件同乘、搭积木不叠件）与最近点平移
        # 回退（未映射派生点——尺寸盒角点/设备管口——跟随最近已布几何）。
        self.schematic_scale = 1.0
        self.offset_nearest = False
        # NTS 1:1 分页落位（chain_preset）：raw 是真实比例，派生点直接加最近点
        # 平移会把 raw 差量按真实长度画出页外（尺寸偏移盒 sprawled）；置 True 时
        # 最近点回退改用局部压缩比 σ 缩放 raw 差量（链式方向=raw 轴测方向）。
        self.nearest_local_scale = False

    def set_skew(self, degrees: float) -> None:
        """Tilt the plan diagonal that projects vertical by ``degrees``.

        The shear is ``e, n += k * (e - n) / 2``, which leaves ``e - n``
        (and so the page y of a plan point) untouched while sliding ``e + n``
        (page x) by an amount proportional to it. Elevation is not involved
        at all, so risers stay exactly vertical; the diagonal run picks up a
        horizontal component and tilts by ``atan(k * sqrt(3))``.
        """
        self.skew = math.tan(math.radians(degrees)) / math.sqrt(3.0)
        self._axis_dirs_cache = None   # the projected axes just moved

    def _project(self, e: float, n: float, z: float) -> Vec2:
        """Isometric projection of (east, north, elevation), skew applied."""
        if self.skew:
            shift = self.skew * (e - n) / 2
            e, n = e + shift, n + shift
        return ((e + n) * _COS30, (e - n) * _SIN30 - z)

    def raw(self, p: Vec3) -> Vec2:
        """Orient + warp a model point into unscaled iso page coordinates."""
        if self.warp is not None:
            p = self.warp(p)
        e, n = _orient_plan(p[0], p[1], self.north_axis)
        e, n = _rotate_quadrant(e, n, self.quadrant)
        return self._project(e, n, p[2])

    def fit(self, points: list[Vec3], region: tuple[float, float, float, float]) -> None:
        """Scale/centre the projection into a page-mm region (x, y, w, h)."""
        projected = [self.raw(p) for p in points]
        xs = [p[0] for p in projected]
        ys = [p[1] for p in projected]
        span_x = max(xs) - min(xs) if xs else 1.0
        span_y = max(ys) - min(ys) if ys else 1.0
        span_x = max(span_x, 1e-6)
        span_y = max(span_y, 1e-6)
        rx, ry, rw, rh = region
        margin = 0.82  # leave room for balloons and dimensions
        self.scale = min(rw * margin / span_x, rh * margin / span_y)
        cx = (max(xs) + min(xs)) / 2 if xs else 0.0
        cy = (max(ys) + min(ys)) / 2 if ys else 0.0
        self.offset = (rx + rw / 2 - cx * self.scale, ry + rh / 2 - cy * self.scale)

    def page(self, p: Vec3, *, apply_offset: bool = True,
             snap_nearest: bool = False) -> Vec2:
        """Model point → final page mm, applying scale/offset plus the
        chain-layout point_offsets and nearest-point fallbacks (see the
        inline comments; ``snap_nearest`` gates dimension-anchor snapping)."""
        sx, sy = self.raw(p)
        page = (sx * self.scale + self.offset[0], sy * self.scale + self.offset[1])
        if apply_offset:
            off = self.point_offsets.get(p)
            if off is None and self.offset_nearest and self.point_offsets:
                # 链式布局：未映射派生点（尺寸盒角点/设备管口/流向箭头/管架等）跟随邻近
                # 几何；最近两点沿连线按投影比例插值平移，避免管线两端平移量不同时掉线。
                best: tuple[float, Vec3, Vec2] | None = None
                second: tuple[float, Vec3, Vec2] | None = None
                for k, d in self.point_offsets.items():
                    dd = ((k[0] - p[0]) ** 2 + (k[1] - p[1]) ** 2
                          + (k[2] - p[2]) ** 2)
                    if best is None or dd < best[0]:
                        second = best
                        best = (dd, k, d)
                    elif second is None or dd < second[0]:
                        second = (dd, k, d)
                if best is not None and second is not None and \
                        second[0] <= best[0] * 25.0 + 1e-9:
                    _d1, k1, t1 = best
                    _d2, k2, t2 = second
                    seg = (k2[0] - k1[0], k2[1] - k1[1], k2[2] - k1[2])
                    denom = seg[0] ** 2 + seg[1] ** 2 + seg[2] ** 2
                    if denom > 1e-12:
                        rel = ((p[0] - k1[0]) * seg[0]
                               + (p[1] - k1[1]) * seg[1]
                               + (p[2] - k1[2]) * seg[2]) / denom
                        rel = max(0.0, min(1.0, rel))
                        off = (t1[0] + (t2[0] - t1[0]) * rel,
                               t1[1] + (t2[1] - t1[1]) * rel)
                if off is None:
                    off = best[2] if best is not None else (0.0, 0.0)
                if best is not None and self.nearest_local_scale:
                    # 分页 1:1：以最近两点的 打包距/raw距 估局部压缩比 σ，把
                    # 派生点的 raw 差量缩到打包尺度（方向沿用 raw 轴测方向）。
                    _dd1, k1, d1 = best
                    r1 = self.raw(k1)
                    sigma = 1.0
                    if second is not None:
                        _dd2, k2, d2 = second
                        r2 = self.raw(k2)
                        num = math.hypot((r2[0] - r1[0]) * self.scale + d2[0] - d1[0],
                                         (r2[1] - r1[1]) * self.scale + d2[1] - d1[1])
                        den = math.hypot((r2[0] - r1[0]) * self.scale,
                                         (r2[1] - r1[1]) * self.scale)
                        if den > 1e-9:
                            sigma = num / den
                    base1 = (r1[0] * self.scale + self.offset[0] + d1[0],
                             r1[1] * self.scale + self.offset[1] + d1[1])
                    out = (base1[0] + (page[0] - self.offset[0]
                                       - r1[0] * self.scale) * sigma,
                           base1[1] + (page[1] - self.offset[1]
                                      - r1[1] * self.scale) * sigma)
                    # 三道门槛全过才贴最近注册点（完整原理见 _NEAREST_SNAP_MM
                    # 常量注释）：世界距 ≤ 阈值、XY 分量≈0（纯竖直差=建模口径
                    # 差而非真实几何）、σ 位移 ≥0.5mm 肉眼可见（不可见时保持
                    # 已提交 σ 行为不动图）。
                    if (snap_nearest
                            and math.sqrt(best[0]) <= _NEAREST_SNAP_MM
                            and abs(p[0] - k1[0]) <= _NEAREST_SNAP_XY_MM
                            and abs(p[1] - k1[1]) <= _NEAREST_SNAP_XY_MM
                            and math.hypot(out[0] - base1[0],
                                           out[1] - base1[1]) >= _NEAREST_SNAP_MIN_SHIFT_MM):
                        return base1
                    return out
            dx, dy = off if off is not None else (0.0, 0.0)
            page = (page[0] + dx, page[1] + dy)
        return page

    def north_arrow_angle(self) -> float:
        """Screen angle (degrees, CCW from +x) of the north direction."""
        e, n = _rotate_quadrant(0.0, 1.0, self.quadrant)
        sx, sy = self._project(e, n, 0.0)
        return math.degrees(math.atan2(-sy, sx))


# ---------------------------------------------------------------------------
# Not-to-scale warp
#
# Monotonic per-axis world remap so drawn spans land in [nts_min_mm, nts_max_mm];
# topology preserved exactly (touching stays touching, order kept) and sub-gap
# features (modelled 1/16" weld root gaps) stay untouched. RENDERING ONLY:
# lengths/BOM/dimension text use the true model coordinates.

_NTS_ITERATIONS = 3
# World gaps at or below this (inches) are never stretched: weld root gaps
# and other modelling artifacts must stay visually negligible.
_NTS_TINY_INCHES = 0.30


def _build_nts_warp(points: list[Vec3], scale: float, min_mm: float,
                    max_mm: float, tiny_world: float,
                    keep: list[set[tuple[float, float]]] | None = None,
                    rigid: list[list[tuple[float, float, float]]] | None = None,
                    targets: list[list[tuple[float, float, float]]] | None = None):
    """Monotonic per-axis remap; distances are clamped via the current page
    scale (mm targets / scale = world-unit targets).
    
    ``rigid``: per-axis (lo, hi, s) intervals remapped with one shared slope,
    keeping non-axis-parallel runs' exact direction (independent per-gap
    clamps would swing collinear elbow legs to different angles).
    ``targets``: per-axis (lo, hi, target_mm) intervals mapped to a fixed
    page length -- inline fittings print at symbol size, only straight pipe
    absorbs stretching. ``rigid`` wins over ``keep`` where they overlap;
    ``keep`` intervals (e.g. an eccentric reducer's weld-end offset) stay at
    true proportion, and any gap wholly inside a protected interval is left
    alone.
    """
    from bisect import bisect_right

    min_world = min_mm / scale
    max_world = max(max_mm, min_mm) / scale
    axes: list[tuple[list[float], list[float]]] = []
    for ax in range(3):
        protected = sorted(keep[ax]) if keep else []
        locked = sorted(rigid[ax]) if rigid else []
        forced = sorted(targets[ax]) if targets else []
        vals = sorted({round(p[ax], 6) for p in points})
        src = [vals[0]]
        dst = [vals[0]]
        # ``locked``/``forced`` are sorted and non-overlapping, so only the last interval
        # starting at or before a gap can contain it; binary search keeps this linear.
        lows = [lo for lo, _hi, _s in locked]
        flows = [lo for lo, _hi, _t in forced]
        for v in vals[1:]:
            gap = v - src[-1]
            shared = None
            if locked:
                j = bisect_right(lows, src[-1]) - 1
                if j >= 0 and v <= locked[j][1]:
                    shared = locked[j][2]
            hit = None
            if shared is None and forced:
                # 零件示意尺寸目标：仅作用于不在 rigid 斜线段区间内的
                # 间隙（rigid 区间必须整段共享斜率，否则斜管被剪弯）
                j = bisect_right(flows, src[-1]) - 1
                if j >= 0 and v <= forced[j][1]:
                    lo, hi, tgt = forced[j]
                    # 区间整体映射到 target_mm：内部多段按世界长度等比分配
                    hit = (tgt / scale) * (gap / (hi - lo)) if hi > lo else None
            if shared is not None:
                gap *= shared
            elif hit is not None:
                gap = hit
            else:
                inside = any(lo <= src[-1] and v <= hi
                             for lo, hi in protected)
                if gap > tiny_world and not inside:
                    gap = min(max(gap, min_world), max_world)
            src.append(v)
            dst.append(dst[-1] + gap)
        axes.append((src, dst))

    def _remap(src: list[float], dst: list[float], v: float) -> float:
        if v <= src[0]:
            return dst[0] + (v - src[0])
        if v >= src[-1]:
            return dst[-1] + (v - src[-1])
        i = bisect_right(src, v)
        span = src[i] - src[i - 1]
        t = (v - src[i - 1]) / span if span > 0 else 0.0
        return dst[i - 1] + t * (dst[i] - dst[i - 1])

    def warp(p: Vec3) -> Vec3:
        return (_remap(axes[0][0], axes[0][1], p[0]),
                _remap(axes[1][0], axes[1][1], p[1]),
                _remap(axes[2][0], axes[2][1], p[2]))

    return warp


# A direction component below this (inches) is modelling noise, not a genuinely
# second axis; far under anything a fabricator lays out or the connection tolerance.
_SKEW_AXIS_FLOOR_INCHES = 1.0 / 64.0


def _skew_segments(runs: list[tuple[Vec3, Vec3]], points: list[Vec3],
                   tol: float, inch_factor: float) -> list[tuple[Vec3, Vec3]]:
    """Skewed runs, cut at every model point that sits on them.
    
    Runs parallel to a world axis are excluded, judged absolutely against the
    fabrication floor (_SKEW_AXIS_FLOOR_INCHES), never as a fraction of run
    length: a fraction swings near-axis runs by degrees and splits collinear
    runs (long pipe vs. its short elbow leg) into different treatments.
    Stations are the model's own points, never reconstructed from t.
    """
    from bisect import bisect_left, bisect_right

    floor = _SKEW_AXIS_FLOOR_INCHES / inch_factor
    # One sorted index per axis, so a run only tests points inside its own coordinate
    # slab -- the naive product is runs x points, thousands on a large sheet.
    indexed = [sorted(points, key=lambda p, ax=ax: p[ax]) for ax in range(3)]
    keys = [[p[ax] for p in indexed[ax]] for ax in range(3)]

    segments: list[tuple[Vec3, Vec3]] = []
    for a, b in runs:
        d = geometry.sub(b, a)
        length = geometry.length(d)
        if length < 1e-9:
            continue
        if sum(1 for k in range(3) if abs(d[k]) > floor) < 2:
            continue
        u = tuple(c / length for c in d)
        # Take the slab that excludes the most (not the narrowest axis): a flat offset
        # has zero Z extent, and every point at that elevation is in the Z slab.
        slabs = []
        for ax in range(3):
            lo, hi = sorted((a[ax], b[ax]))
            slabs.append((bisect_left(keys[ax], lo - tol),
                          bisect_right(keys[ax], hi + tol), ax))
        start, stop, pick = min(slabs, key=lambda s: s[1] - s[0])
        box = [sorted((a[ax], b[ax])) for ax in range(3)]
        candidates = [p for p in indexed[pick][start:stop]
                      if all(box[ax][0] - tol <= p[ax] <= box[ax][1] + tol
                             for ax in range(3))]
        # Stations are the model's own points, never reconstructed from t: the warp's
        # breakpoints are model coordinates rounded to six places; an edge off by a float
        # ulp stops covering the gap it was built for.
        stations = {0.0: a, length: b}
        for p in candidates:
            off = geometry.sub(p, a)
            t = sum(off[k] * u[k] for k in range(3))
            if t <= tol or t >= length - tol:
                continue
            if geometry.length(tuple(off[k] - t * u[k] for k in range(3))) <= tol:
                stations[t] = p
        ordered = [stations[t] for t in sorted(stations)]
        segments.extend(zip(ordered, ordered[1:]))
    return segments


def _skew_rigid_spans(proj: Projector, segments: list[tuple[Vec3, Vec3]],
                      tiny_world: float, min_mm: float, max_mm: float,
                      ) -> list[list[tuple[float, float, float]]] | None:
    """Coordinate intervals the warp must remap with one shared slope.
    
    Each skewed segment claims its extent on all three axes with the slope
    that lands it in [nts_min_mm, nts_max_mm]; overlapping claims merge into
    one group under one slope, iterated to a fixed point, so members map as
    p -> s*p + c and directions stay exact. The degenerate single-group
    sheet prints at true proportion. Returns None for orthogonal sheets
    (the common case).
    """
    if not segments:
        return None

    # Page length of each segment as the warp leaves it: rigid map is p -> s*p + c, so
    # its projected length is s * (unwarped projected length) * scale; measure unwarped,
    # then solve for s. Sub-tolerance gaps stay alone, exactly as the clamp does.
    warp, proj.warp = proj.warp, None
    try:
        lengths: list[float | None] = []
        for a, b in segments:
            pa, pb = proj.raw(a), proj.raw(b)
            page = math.hypot(pb[0] - pa[0], pb[1] - pa[1]) * proj.scale
            # Sub-tolerance gaps are modelled weld root gaps: they ride the group's
            # slope but must not *set* it -- asking a 1/16" gap to reach nts_min_mm
            # would blow the group up by orders of magnitude.
            lengths.append(None if page < 1e-9
                           or geometry.dist(a, b) <= tiny_world else page)
    finally:
        proj.warp = warp

    boxes = [[(round(min(a[ax], b[ax]), 6), round(max(a[ax], b[ax]), 6))
              for ax in range(3)] for a, b in segments]

    group = list(range(len(segments)))

    def root(i: int) -> int:
        while group[i] != i:
            group[i] = group[group[i]]
            i = group[i]
        return i

    # "No two groups overlap on any axis" equals "no two claims from different groups
    # overlap" (a group's claims are its members'), so one sorted sweep per axis chains
    # touching claims to the fixed point -- no iterating, no pairwise comparison.
    for ax in range(3):
        order = sorted((i for i in range(len(segments))
                        if boxes[i][ax][1] > boxes[i][ax][0]),
                       key=lambda i: boxes[i][ax])
        reach = float("-inf")
        head = None
        for i in order:
            lo, hi = boxes[i][ax]
            if head is not None and lo < reach:
                group[root(i)] = root(head)
                reach = max(reach, hi)
            else:
                head, reach = i, hi

    # One slope per group: take the smallest slope lifting the group's shortest segment
    # to nts_min_mm, capped so its longest stays under nts_max_mm; when the span ratio
    # exceeds max/min the cap wins and the group prints at true proportion (1.0 when
    # neither bound bites).
    bounds: dict[int, tuple[float, float]] = {}
    for i, page in enumerate(lengths):
        if page is None:
            continue
        r = root(i)
        lo, hi = bounds.get(r, (0.0, float("inf")))
        bounds[r] = (max(lo, min_mm / page), min(hi, max_mm / page))
    slope: dict[int, float] = {}
    for r, (lo, hi) in bounds.items():
        slope[r] = min(max(1.0, lo), hi) if lo <= hi else hi

    spans: list[list[tuple[float, float, float]]] = []
    for ax in range(3):
        claims = sorted((boxes[i][ax][0], boxes[i][ax][1], slope.get(root(i), 1.0))
                        for i in range(len(segments))
                        if boxes[i][ax][1] > boxes[i][ax][0])
        merged: list[tuple[float, float, float]] = []
        for lo, hi, s in claims:
            if merged and lo < merged[-1][1] and s == merged[-1][2]:
                merged[-1] = (merged[-1][0], max(merged[-1][1], hi), s)
            else:
                merged.append((lo, hi, s))
        spans.append(merged)
    return spans


# ---------------------------------------------------------------------------
# Isometric skew of flat 45-degree runs
#
# A run flat to the ground on a 45/135/225/315 bearing projects dead vertical and reads
# like a riser; Projector.set_skew() applies the drafters' visual trick -- a plan shear
# moving only the colliding diagonal ~10 degrees off vertical (risers stay exactly
# vertical, plan axes shift ~2 degrees). Applied only when such a run exists;
# picture-only: dimensions/cut lengths/BOM still come from the true model.

# |dz| under this fraction of a run's length counts as flat to the ground.
_SKEW_FLAT_FRACTION = 0.05
# A flat run drawn within ~8.5 degrees of vertical is reading as a riser.
_SKEW_VERTICAL_TAN = 0.15


def _apply_view_skew(projector: "Projector",
                     comps: list[tuple[Component, str]],
                     options: RenderOptions) -> None:
    """45° 平面管投影纯竖直（与立管同向不可分）时前置视觉 shear。

    必须在任何布局/测量/平移表生成之前调用：链式布局的方向（_pdir/
    _sym_dir/_across_v 全部经投影动态取）与 deltas 都以含 shear 的投影
    为基准，前后一致——旧版对链式禁用是因为后置 shear 会把已生成的
    平移表带偏；前置则基准统一。测量遍与页遍两遍同条件调用，preset
    复用同基准。链式布局里 45° 段与立管同竖直线叠画（SI-14011 主管
    45° 段 vs LN-14029 支管实锤）由此前置消解。
    """
    skew_deg = max(0.0, min(20.0, options.skew_deg))
    if (skew_deg
            and _draws_flat_run_vertically(projector, _straight_runs(comps))):
        projector.set_skew(skew_deg)


def _straight_runs(comps: list[tuple[Component, str]]) -> list[tuple[Vec3, Vec3]]:
    """The straight pipe centrelines the sheet draws, in world coordinates.

    Pipe bodies plus each leg of an elbow -- the elbow's end-to-end chord is
    deliberately excluded, since on a 90 it is a plan diagonal that is never
    drawn (the symbol turns at the corner).
    """
    runs: list[tuple[Vec3, Vec3]] = []
    for comp, _ref in comps:
        cls = classify(comp.type, comp.skey)
        eps = [p.xyz for p in comp.end_points]
        if len(eps) < 2:
            continue
        if cls == "PIPE":
            runs.append((eps[0], eps[1]))
        elif cls == "ELBOW" and comp.centre_points:
            corner = comp.centre_points[0].xyz
            runs.append((eps[0], corner))
            runs.append((corner, eps[1]))
    return runs


def _draws_flat_run_vertically(proj: Projector,
                               runs: list[tuple[Vec3, Vec3]]) -> bool:
    """True when some run flat to the ground projects (near) vertical.

    Judged through the projector as configured, warp included: whether the
    collision actually happens on this sheet is a question about the picture,
    not about the model.
    """
    for a, b in runs:
        delta = geometry.sub(b, a)
        world_len = geometry.length(delta)
        if world_len < 1e-9 or abs(delta[2]) > _SKEW_FLAT_FRACTION * world_len:
            continue  # a riser or a sloped run: vertical is the honest answer
        pa, pb = proj.raw(a), proj.raw(b)
        dx, dy = pb[0] - pa[0], pb[1] - pa[1]
        if abs(dy) > 1e-9 and abs(dx) <= _SKEW_VERTICAL_TAN * abs(dy):
            return True
    return False


# ---------------------------------------------------------------------------
# 2D helpers


def _v2_sub(a: Vec2, b: Vec2) -> Vec2:
    return (a[0] - b[0], a[1] - b[1])


def _v2_add(a: Vec2, b: Vec2) -> Vec2:
    return (a[0] + b[0], a[1] + b[1])


def _v2_scale(a: Vec2, s: float) -> Vec2:
    return (a[0] * s, a[1] * s)


def _v2_len(a: Vec2) -> float:
    return math.hypot(a[0], a[1])


def _v2_norm(a: Vec2) -> Vec2:
    mag = _v2_len(a)
    if mag < 1e-9:
        return (0.0, 0.0)
    return (a[0] / mag, a[1] / mag)


def _v2_perp(a: Vec2) -> Vec2:
    return (-a[1], a[0])


def _centre_off_line(p: Vec3, a: Vec3, b: Vec3) -> float:
    """世界坐标点到 a-b 直线的距离（mm）——判定仪表件是否拐点式。

    直通型仪表（SV**/II**）的 CENTRE-POINT 恰在 EP 连线上（0.0）；角式件
    （RA** 折返双三角）的中心点是拐点，离线距离为腿长量级。
    """
    ab = (b[0] - a[0], b[1] - a[1], b[2] - a[2])
    ap = (p[0] - a[0], p[1] - a[1], p[2] - a[2])
    cr = (ap[1] * ab[2] - ap[2] * ab[1],
          ap[2] * ab[0] - ap[0] * ab[2],
          ap[0] * ab[1] - ap[1] * ab[0])
    n = math.sqrt(ab[0] ** 2 + ab[1] ** 2 + ab[2] ** 2)
    if n < 1e-9:
        return 0.0
    return math.sqrt(cr[0] ** 2 + cr[1] ** 2 + cr[2] ** 2) / n


def _v2_mid(a: Vec2, b: Vec2) -> Vec2:
    return ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2)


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


def _cap_height_mm(font_pts: float) -> float:
    """Helvetica digit cap-height in mm (pt -> mm is 0.3528)."""
    return font_pts * 0.3528 * 0.72


# ---------------------------------------------------------------------------
# Renderer
#
# 双后端：_Canvas 与各 _draw_* 只面对统一绘图接口（fpdf2 同名方法 +
# local_context/rotation/transform 上下文），由具体后端决定落向——_FpdfBackend
# 原样转发 fpdf2 写出 PDF；_SceneBackend 收集自包含 SceneItem（颜色/线宽/字号/
# 变换全部随项快照）供 GUI 主线程用 tk.Canvas 回放矢量预览。


class _FpdfBackend:
    """fpdf2 直通后端：全部调用原样转发给 FPDF 实例。"""

    def __init__(self, pdf):
        self._pdf = pdf

    def __getattr__(self, name):        # set_line_width/line/text/...
        return getattr(self._pdf, name)

    @contextmanager
    def tags(self, *tags_):
        """语义标签只属于矢量场景；PDF 出图时原样忽略。"""
        yield


# 字宽度量单例：布局决策（尺寸文字放线内/外、标签盒宽、_fit_text）依赖
# get_string_width，预览回放必须与 PDF 同一套 Helvetica 度量才能保证同版式。
# fpdf2 导入推迟到首次使用。
_metrics_fpdf = None

# ---------------------------------------------------------------------------
# CJK 文本通道：PCF（GBK 导出）的 MESSAGE/描述可含中文，内置 Helvetica 只
# 覆盖 cp1252，此前降级为 '?' 上图（PL-18008 "装 桶" 显示 ？? 实锤）。
# 需要时惰性嵌入 Windows 系统黑体（simhei.ttf 单 TTF 最稳，fpdf2 按用到的
# 字形子集嵌入）；纯西文保持 Helvetica——版式/度量零影响。字体缺失时回退
# 原 cp1252 降级（？保底），出图不中断。
_CJK_FAMILY = "CJK"
_cjk_font_path_cache: str | None | bool = False   # False=未探测


def _cjk_font_path() -> str | None:
    global _cjk_font_path_cache
    if _cjk_font_path_cache is False:
        _cjk_font_path_cache = None
        windir = Path(os.environ.get("WINDIR") or r"C:\Windows")
        for name in ("simhei.ttf", "simfang.ttf", "simkai.ttf"):
            p = windir / "Fonts" / name
            if p.is_file():
                _cjk_font_path_cache = str(p)
                break
    return _cjk_font_path_cache


def _needs_cjk(text: str) -> bool:
    """cp1252 写不出的字符（中文/希伯来等）需要 CJK 字体通道。"""
    try:
        text.encode("cp1252")
        return False
    except UnicodeEncodeError:
        return True


def _ensure_cjk(pdf) -> bool:
    """给 FPDF 实例惰性注册 CJK 字体族（幂等）。返回是否可用。"""
    if getattr(pdf, "_cjk_ready", False):
        return True
    p = _cjk_font_path()
    if p is None:
        return False
    try:
        pdf.add_font(_CJK_FAMILY, fname=p)
    except Exception:
        return False
    try:
        pdf._cjk_ready = True
    except Exception:
        pass
    return True


def _set_font_for(pdf, text: str, size: float, style: str = "") -> None:
    """按文本内容选字体：中文走嵌入黑体，西文保持 Helvetica。"""
    if _needs_cjk(text) and _ensure_cjk(pdf):
        pdf.set_font(_CJK_FAMILY, style=style, size=size)
    else:
        pdf.set_font("Helvetica", style=style, size=size)


def _metrics():
    global _metrics_fpdf
    if _metrics_fpdf is None:
        from fpdf import FPDF
        _metrics_fpdf = FPDF(unit="mm")
        _metrics_fpdf.add_page()
    return _metrics_fpdf


def _metric_safe_text(text: str) -> str:
    """与 _Pdf.normalize_text 同款降级：cp1252 写不出的字符替换掉。"""
    try:
        text.encode("cp1252")
        return text
    except UnicodeEncodeError:
        return text.encode("cp1252", "replace").decode("cp1252")


def _mat_mul(a, b):
    """6 元组 PDF 矩阵复合 a·b（先作用 b 再作用 a）。"""
    a0, a1, a2, a3, a4, a5 = a
    b0, b1, b2, b3, b4, b5 = b
    return (a0 * b0 + a2 * b1,
            a1 * b0 + a3 * b1,
            a0 * b2 + a2 * b3,
            a1 * b2 + a3 * b3,
            a0 * b4 + a2 * b5 + a4,
            a1 * b4 + a3 * b5 + a5)


def _mat_apply(m, p):
    """矩阵 [a b c d e f] 作用于点：x' = a.x + c.y + e, y' = b.x + d.y + f."""
    x, y = p
    return (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])


@dataclass
class SceneItem:
    """矢量场景图元：坐标为页 mm（左上原点），绘制状态全部随项自带。

    ``matrix`` 是收集时的完整 CTM（已含 transform(...about x,y) 的平移
    合成）；回放端把图元局部坐标经它映射即可，无需理解状态机。
    """

    kind: str                                  # line|rect|ellipse|polygon|text
    pts: tuple[Vec2, ...] = ()                 # line(2 点)/polygon/text 锚点
    box: tuple[float, float, float, float] | None = None  # rect/ellipse: x,y,w,h
    text: str = ""                             # 文字内容
    size: float = 0.0                          # 字号 pt
    matrix: tuple[float, float, float, float, float, float] | None = None
    color: tuple[int, int, int] = (0, 0, 0)    # 描边/文字颜色
    fill: tuple[int, int, int] | None = None   # 填充色；None=不填充
    stroke: bool = True                        # fpdf style 含 D 才描边；纯 F 填充无边
    width: float = 0.4                         # 线宽 mm
    dash: float | None = None                  # 虚线周期 mm；None=实线
    bold: bool = False                         # 文字加粗（回放端字体权重）
    widths: tuple[float, ...] = ()             # 逐字符字宽 mm（斜切文字排布用）
    tags: tuple = ()                           # 语义标签 ("weld", 3) 等


@dataclass
class SceneModel:
    """一页图纸的矢量场景：渲染后台线程产出，GUI 主线程回放。"""

    page_w_mm: float
    page_h_mm: float
    items: list[SceneItem] = field(default_factory=list)
    ink_bbox_mm: tuple[float, float, float, float] | None = None  # 墨迹范围

    def _grow_ink(self, x0: float, y0: float, x1: float, y1: float) -> None:
        if self.ink_bbox_mm is None:
            self.ink_bbox_mm = (x0, y0, x1, y1)
        else:
            bx0, by0, bx1, by1 = self.ink_bbox_mm
            self.ink_bbox_mm = (min(bx0, x0), min(by0, y0),
                                max(bx1, x1), max(by1, y1))


class _SceneBackend:
    """矢量场景后端：与 fpdf2 调用面同形的收集器。

    当前变换矩阵（CTM）统一处理 rotation/transform 上下文：线/多边形按
    点映射，矩形升格为映射后的多边形，文字则把 CTM 原样记进 SceneItem
    交给回放端（tk 对斜切文字用逐字符映射近似）。
    """

    def __init__(self, scene: SceneModel):
        self.scene = scene
        self._stroke = (0, 0, 0)
        self._fill = (0, 0, 0)
        self._text = (0, 0, 0)
        self._width = 0.4
        self._size = 8.0
        self._bold = False
        self._dash: float | None = None
        self._ctm = None
        self._tags: tuple = ()

    # ---- 状态设置（fpdf2 同名接口）-------------------------------------
    def set_draw_color(self, r, g, b):
        self._stroke = (r, g, b)

    def set_text_color(self, r, g, b):
        self._text = (r, g, b)

    def set_fill_color(self, r, g, b):
        self._fill = (r, g, b)

    def set_line_width(self, w):
        self._width = w

    def set_dash_pattern(self, dash=0, gap=0, **_):
        self._dash = None if not dash else float(dash)

    def set_font(self, family, style="", size=8.0):
        self._size = size
        self._bold = "B" in (style or "")
        if family == _CJK_FAMILY and not _ensure_cjk(_metrics()):
            family = "Helvetica"   # 度量单例没有 CJK 字体：退西文度量
        _metrics().set_font(family, style=style, size=size)

    def get_string_width(self, s):
        return _metrics().get_string_width(_metric_safe_text(s))

    # ---- 上下文（fpdf2 同名接口）----------------------------------------
    @contextmanager
    def local_context(self):
        snap = (self._stroke, self._fill, self._text, self._width,
                self._size, self._bold, self._dash, self._ctm, self._tags)
        try:
            yield self
        finally:
            (self._stroke, self._fill, self._text, self._width,
             self._size, self._bold, self._dash, self._ctm, self._tags) = snap

    @contextmanager
    def tags(self, *tags_):
        """上下文内收集的图元携带语义标签（焊点/管线/元件/标注）。"""
        prev = self._tags
        self._tags = tuple(tags_)
        try:
            yield
        finally:
            self._tags = prev

    @contextmanager
    def rotation(self, angle, x=None, y=None):
        with self.transform(_rot_matrix(angle, x or 0.0, y or 0.0)):
            yield self

    @contextmanager
    def transform(self, matrix):
        """matrix 为 fpdf Transform；about(x, y) 已由调用方合成进矩阵。"""
        m = (matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f) \
            if hasattr(matrix, "a") else tuple(matrix)
        prev = self._ctm
        self._ctm = m if prev is None else _mat_mul(m, prev)
        try:
            yield self
        finally:
            self._ctm = prev

    # ---- 图元 ------------------------------------------------------------
    def _ink(self, *args) -> None:
        # 图纸家具（指北针/NTS 戳）位置固定在页面角落、与管线内容无关，不计入
        # 墨迹范围——否则小图的 fit 居中基准被它们拉偏（管线主体偏右）。
        if "furniture" not in self._tags:
            self.scene._grow_ink(*args)

    def line(self, x1, y1, x2, y2):
        p, q = (x1, y1), (x2, y2)
        if self._ctm is not None:
            p, q = _mat_apply(self._ctm, p), _mat_apply(self._ctm, q)
        self.scene.items.append(SceneItem(
            "line", pts=(p, q), color=self._stroke,
            width=self._width, dash=self._dash, tags=self._tags))
        self._ink(min(p[0], q[0]), min(p[1], q[1]),
                             max(p[0], q[0]), max(p[1], q[1]))

    def ellipse(self, x, y, w, h, style="D", **_):
        fill = self._fill if "F" in style else None
        stroke = "D" in style
        if self._ctm is not None:
            # 变换下的椭圆按外接框四角映射后的包围盒近似（当前调用面
            # 没有这种情形，仅作保险）。
            corners = [_mat_apply(self._ctm, c)
                       for c in ((x, y), (x + w, y), (x, y + h), (x + w, y + h))]
            xs = [c[0] for c in corners]
            ys = [c[1] for c in corners]
            x, y = min(xs), min(ys)
            w, h = max(xs) - x, max(ys) - y
        self.scene.items.append(SceneItem(
            "ellipse", box=(x, y, w, h), color=self._stroke,
            fill=fill, stroke=stroke, width=self._width, tags=self._tags))
        self._ink(x, y, x + w, y + h)

    def rect(self, x, y, w, h, style="D", **_):
        fill = self._fill if "F" in style else None
        stroke = "D" in style
        if self._ctm is not None:
            # 斜切上下文中的矩形（iso_text 白底擦除）升格为映射后的多边形
            pts = tuple(_mat_apply(self._ctm, c)
                        for c in ((x, y), (x + w, y), (x + w, y + h), (x, y + h)))
            self.scene.items.append(SceneItem(
                "polygon", pts=pts, color=self._stroke,
                fill=fill, stroke=stroke, width=self._width, tags=self._tags))
            xs = [p[0] for p in pts]
            ys = [p[1] for p in pts]
            self._ink(min(xs), min(ys), max(xs), max(ys))
            return
        self.scene.items.append(SceneItem(
            "rect", box=(x, y, w, h), color=self._stroke,
            fill=fill, stroke=stroke, width=self._width, tags=self._tags))
        self._ink(x, y, x + w, y + h)

    def polygon(self, points, style="D", **_):
        pts = tuple((p[0], p[1]) for p in points)
        if self._ctm is not None:
            pts = tuple(_mat_apply(self._ctm, p) for p in pts)
        fill = self._fill if "F" in style else None
        stroke = "D" in style
        self.scene.items.append(SceneItem(
            "polygon", pts=pts, color=self._stroke, fill=fill,
            stroke=stroke, width=self._width, tags=self._tags))
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        self._ink(min(xs), min(ys), max(xs), max(ys))

    def image(self, name, x=None, y=None, w=0.0, h=0.0, **_):
        # 预览场景不渲染位图（logo 等图纸家具）；只登记范围供 fit 使用。
        if x is not None and y is not None and w and h:
            self._ink(x, y, x + w, y + h)

    def text(self, x, y, txt):
        cjk = _needs_cjk(txt)
        if cjk and not _ensure_cjk(_metrics()):
            # 字体不可用：退回 cp1252 降级（？保底），出图不中断
            txt = _metric_safe_text(txt)
            cjk = False
        met = _metrics()
        if cjk:
            met.set_font(_CJK_FAMILY, size=self._size)
        w = met.get_string_width(txt)
        widths = tuple(met.get_string_width(ch) for ch in txt)
        cap = _cap_height_mm(self._size)
        self.scene.items.append(SceneItem(
            "text", pts=((x, y),), text=txt, size=self._size,
            color=self._text, bold=self._bold, matrix=self._ctm,
            widths=widths, tags=self._tags))
        corners = [(x, y - cap), (x + w, y - cap), (x, y), (x + w, y)]
        if self._ctm is not None:
            corners = [_mat_apply(self._ctm, c) for c in corners]
        xs = [c[0] for c in corners]
        ys = [c[1] for c in corners]
        self._ink(min(xs), min(ys), max(xs), max(ys))


def _rot_matrix(angle_deg: float, cx: float, cy: float):
    """绕 (cx, cy) 旋转 angle_deg 度，+角度视觉逆时针（与 fpdf2 出图一致）。

    场景/页面坐标 y 向下，视觉逆时针须取 (cos, -sin, sin, cos)；fpdf2 自己的
    (cos, sin, -sin, cos) 定义在 y 向上的内容空间，数值直接搬进 y 向下场景
    会视觉镜像——此前预览旋转文字（变径就地标签、F.W.）曾与出图反向即此因。
    """
    rad = math.radians(angle_deg)
    cos_a, sin_a = math.cos(rad), math.sin(rad)
    rot = (cos_a, -sin_a, sin_a, cos_a, 0.0, 0.0)
    t1 = (1.0, 0.0, 0.0, 1.0, cx, cy)
    t2 = (1.0, 0.0, 0.0, 1.0, -cx, -cy)
    return _mat_mul(t1, _mat_mul(rot, t2))


_SEG_GRID_MM = 16.0


class _SegGrid:
    """实线段空间网格（AABB 分桶）：碰撞评分的保守预筛。

    cProfile 实测单图渲染约一半时间耗在碰撞评分——place_label/_score_
    dim_geometry/变径标签对 canvas.segments 全量逐段测相交。真相交/穿
    盒之前两段 AABB 必先重叠、重叠必共桶，桶查询不漏检；命中集按原始
    段序返回——评分是浮点累加、_chain_text_alt 是短路 bool，遍历序与
    全量扫描逐位一致（被跳过的段贡献恰为 +0 或 False，不改变结果）。
    """

    __slots__ = ("cells",)

    def __init__(self) -> None:
        self.cells: dict[tuple[int, int], list[int]] = {}

    def add(self, idx: int, a: Vec2, b: Vec2) -> None:
        c = _SEG_GRID_MM
        x0, x1 = (a[0], b[0]) if a[0] <= b[0] else (b[0], a[0])
        y0, y1 = (a[1], b[1]) if a[1] <= b[1] else (b[1], a[1])
        for gx in range(math.floor(x0 / c), math.floor(x1 / c) + 1):
            for gy in range(math.floor(y0 / c), math.floor(y1 / c) + 1):
                cell = self.cells.get((gx, gy))
                if cell is None:
                    self.cells[(gx, gy)] = [idx]
                else:
                    cell.append(idx)

    def query(self, x0: float, y0: float, x1: float,
              y1: float) -> list[int]:
        """AABB 与查询盒重叠的段索引，按原始段序（加入序）排序去重。"""
        c = _SEG_GRID_MM
        seen: set[int] = set()
        for gx in range(math.floor(x0 / c), math.floor(x1 / c) + 1):
            for gy in range(math.floor(y0 / c), math.floor(y1 / c) + 1):
                bucket = self.cells.get((gx, gy))
                if bucket:
                    seen.update(bucket)
        return sorted(seen)


class _Canvas:
    """Thin drawing wrapper over fpdf2 with collision tracking for labels."""

    def __init__(self, pdf, bounds: tuple[float, float, float, float] | None = None,
                 spread: float = 1.0):
        self.pdf = pdf
        self.label_boxes: list[tuple[float, float, float, float]] = []
        # Solid geometry drawn so far; dimension placement scores candidate
        # positions against these segments to pick the least-colliding side.
        self.segments: list[tuple[Vec2, Vec2]] = []
        # 实线段的空间网格（同步于 segments，见 _SegGrid）：碰撞评分先取
        # 近桶段再精确测试，免去对全图段的全量扫描。
        self._grid = _SegGrid()
        # 虚线单独成集：变径标签评分里虚线罚 25 重于实线 8——接图/幻影
        # 虚线是跨图指示线，压上必躲；实线压碰一条可容忍保就地
        self.dashed_segments: list[tuple[Vec2, Vec2]] = []
        self.bounds = bounds  # labels are kept inside this (x, y, w, h)
        # Balloon crowding control: >1 pushes labels further apart with
        # longer leaders, <1 packs them tighter and tolerates near-touching.
        self.spread = spread
        self.pad = 0.6 * spread

    def _record_segment(self, a: Vec2, b: Vec2) -> None:
        self.segments.append((a, b))
        self._grid.add(len(self.segments) - 1, a, b)

    def segments_in(self, x0: float, y0: float, x1: float,
                    y1: float) -> list[tuple[Vec2, Vec2]]:
        """AABB 邻域（x0,y0)-(x1,y1) 内的实线段，按原始绘制序。"""
        idxs = self._grid.query(min(x0, x1), min(y0, y1),
                                max(x0, x1), max(y0, y1))
        return [self.segments[i] for i in idxs]

    @contextmanager
    def tagged(self, *tags):
        """本上下文内画出的图元在场景后端携带语义标签；fpdf 后端忽略。"""
        with self.pdf.tags(*tags):
            yield

    def line(self, a: Vec2, b: Vec2, width: float = 0.4, record: bool = True) -> None:
        self.pdf.set_line_width(width)
        self.pdf.line(a[0], a[1], b[0], b[1])
        if record:
            self._record_segment(a, b)

    def dashed(self, a: Vec2, b: Vec2, width: float = 0.2, dash: float = 1.2,
               record: bool = True) -> None:
        self.pdf.set_line_width(width)
        with self.pdf.local_context():
            self.pdf.set_dash_pattern(dash=dash, gap=dash * 0.8)
            self.pdf.line(a[0], a[1], b[0], b[1])
        if record:
            # 双登记：segments 供 place_label/尺寸等通用评分看见虚线（否则
            # 接图盒子落虚线上白底盖线——34a6404 单集曾致回归）；dashed_
            # segments 供变径标签 OBB 评分重罚 25（接图指示压上必躲）
            self._record_segment(a, b)
            self.dashed_segments.append((a, b))

    def polyline(self, pts: list[Vec2], width: float = 0.4, close: bool = False,
                 record: bool = True) -> None:
        self.pdf.set_line_width(width)
        for p, q in zip(pts, pts[1:]):
            self.pdf.line(p[0], p[1], q[0], q[1])
        if close and len(pts) > 2:
            self.pdf.line(pts[-1][0], pts[-1][1], pts[0][0], pts[0][1])
        if record:
            for p, q in zip(pts, pts[1:]):
                self._record_segment(p, q)
            if close and len(pts) > 2:
                self._record_segment(pts[-1], pts[0])

    def circle(self, centre: Vec2, r: float, width: float = 0.3, fill: bool = False) -> None:
        self.pdf.set_line_width(width)
        style = "DF" if fill else "D"
        self.pdf.ellipse(centre[0] - r, centre[1] - r, r * 2, r * 2, style=style)

    def dot(self, centre: Vec2, r: float = 0.8) -> None:
        self.pdf.ellipse(centre[0] - r, centre[1] - r, r * 2, r * 2, style="F")

    def text(self, pos: Vec2, message: str, size: float = 7.0, angle: float = 0.0,
             centred: bool = True) -> None:
        # 中文（cp1252 外字符）切嵌入黑体；西文保持 Helvetica 版式不变
        _set_font_for(self.pdf, message, size)
        width = self.pdf.get_string_width(message)
        x, y = pos
        if angle:
            with self.pdf.rotation(angle, x, y):
                self.pdf.text(x - (width / 2 if centred else 0), y, message)
        else:
            self.pdf.text(x - (width / 2 if centred else 0), y, message)

    def iso_text(self, baseline: Vec2, message: str, size: float,
                 along: Vec2, up: Vec2) -> None:
        """Draw text skewed onto an isometric plane, not merely rotated.
        
        ``along`` is the baseline direction and ``up`` the glyph-rise direction --
        two projected world axes -- so glyphs lie on the callout's plane (rotate
        + oblique, AutoCAD isometric-style). Text is centred on ``baseline``
        along it and knocked out white first in the same frame.
        """
        try:
            from fpdf.drawing_primitives import Transform
        except ImportError:  # fpdf2 < 2.8
            from fpdf.drawing import Transform

        self.pdf.set_font("Helvetica", size=size)
        width = self.pdf.get_string_width(message)
        cap = _cap_height_mm(size)
        x, y = baseline
        # PDF matrix [a b c d e f]: x' = a.x + c.y + e, y' = b.x + d.y + f. Text
        # space has x along the baseline and y *down*: (1,0) -> along, (0,1) -> -up.
        matrix = Transform(along[0], along[1], -up[0], -up[1], 0.0, 0.0)
        pad = 0.35
        with self.pdf.transform(matrix.about(x, y)):
            with self.pdf.local_context():
                self.pdf.set_fill_color(255, 255, 255)
                self.pdf.rect(x - width / 2 - pad, y - cap - pad,
                              width + 2 * pad, cap + 2 * pad, style="F")
            self.pdf.text(x - width / 2, y, message)

    def place_label(self, anchor: Vec2, w: float, h: float, away_from: Vec2,
                    min_leader: float = 5.0, avoid_geometry: bool = False,
                    clearance: float = 0.0,
                    max_radius: float | None = None) -> Vec2:
        """Find a label centre near ``anchor`` that avoids earlier labels.

        Candidates sweep rings of directions at increasing radius, natural
        placement (straight out from the drawing centre, shortest leader) first.
        With ``avoid_geometry``, drawn segments are scored too, so a label keeps
        off the centreline it names; ``clearance`` widens the box for that test
        (page mm, before spread). If nothing is clean the least-bad candidate
        wins; the anchor itself is never returned. ``max_radius`` 放宽环扫
        上限（页 mm，随 spread 缩放）：近环干净依旧提前返回，远环只在
        近环全脏时用——大件（接图盒）可拉长引线到空白处。
        """
        pos, box, _score = self._best_placement(
            anchor, w, h, away_from, min_leader, avoid_geometry, clearance,
            max_radius=max_radius)
        self.label_boxes.append(box)
        return pos

    def place_label_multi(self, anchors: list[Vec2], w: float, h: float,
                          away_from: Vec2, min_leader: float = 5.0,
                          avoid_geometry: bool = False, clearance: float = 0.0,
                          anchor_cost=None) -> tuple[Vec2, Vec2]:
        """Place one label, choosing among several places to point at.
        
        Scores each anchor's best placement (plus ``anchor_cost`` pricing a foot
        landing on a neighbour or weld dot) and takes the winning pair, so a
        callout can step along a run to somewhere clear. Anchors arrive
        best-first, so ties keep the caller's preferred anchor. Returns
        ``(anchor, position)``.
        """
        best: tuple[float, Vec2, Vec2, tuple] | None = None
        for anchor in anchors:
            pos, box, score = self._best_placement(
                anchor, w, h, away_from, min_leader, avoid_geometry, clearance)
            score += anchor_cost(anchor) if anchor_cost else 0.0
            if best is None or score < best[0]:
                best = (score, anchor, pos, box)
            if score <= 0.0:
                break       # the preferred anchor is clean; stop looking
        assert best is not None
        self.label_boxes.append(best[3])
        return best[1], best[2]

    def _best_placement(self, anchor: Vec2, w: float, h: float, away_from: Vec2,
                        min_leader: float, avoid_geometry: bool,
                        clearance: float,
                        max_radius: float | None = None,
                        ) -> tuple[Vec2, tuple[float, float, float, float], float]:
        """The sweep behind ``place_label``, without committing the box.

        Split out so an anchor can be *scored* before it is chosen. Returns
        ``(position, box, score)``; a score of 0.0 means nothing was hit.
        """
        outward = _v2_norm(_v2_sub(anchor, away_from))
        if outward == (0.0, 0.0):
            outward = (0.7071, -0.7071)
        leader = min_leader * self.spread
        step = 2.5 * self.spread

        # Angular offsets from `outward`, nearest first, alternating sides.
        angles = [0.0]
        for k in range(1, 7):
            angles.extend((k * math.pi / 6, -k * math.pi / 6))
        # 环扫半径：默认 4 环（引线最长 ~19mm）；max_radius 放宽给大件
        # （接图盒）——环距不变，只是圈数加到上限，近环干净提前返回、
        # 远环只在近环全脏时才用
        ring_cap = ((max_radius * self.spread) if max_radius is not None
                    else leader + 3 * step * 1.6)
        rings: list[float] = []
        ring = leader
        while ring <= ring_cap + 1e-9:
            rings.append(ring)
            ring += step * 1.6

        # Cost of *wanting* a candidate, independent of what it collides with:
        # short leaders and small angles off outward are preferred.
        cands = sorted(
            ((dist, ang) for dist in rings for ang in angles),
            key=lambda da: 0.05 * da[0] + 0.4 * abs(da[1]),
        )

        grow = clearance * self.spread
        near = (self._segments_near(anchor, rings[-1] + max(w, h) + grow)
                if avoid_geometry else ())

        best: Vec2 | None = None
        best_box: tuple[float, float, float, float] | None = None
        best_score = 0.0
        for dist, ang in cands:
            ca, sa = math.cos(ang), math.sin(ang)
            direction = (outward[0] * ca - outward[1] * sa,
                         outward[0] * sa + outward[1] * ca)
            candidate = self._clamp(_v2_add(anchor, _v2_scale(direction, dist)), w, h)
            box = (candidate[0] - w / 2, candidate[1] - h / 2, w, h)
            score = 5.0 * sum(1 for other in self.label_boxes
                              if _boxes_overlap(box, other, self.pad))
            if near:
                # Graded so that when nothing is clean the least-bad candidate is the
                # roomiest rather than merely the shortest leader: crossing a line costs
                # twice crowding it. With no clearance the two boxes coincide.
                clear_box = (box[0] - grow, box[1] - grow,
                             box[2] + 2 * grow, box[3] + 2 * grow)
                for p, q in near:
                    if not _seg_hits_box(p, q, clear_box):
                        continue
                    score += 3.0 if _seg_hits_box(p, q, box) else 1.5
            # 罩住/贴住自己锚点的候选不配提前返回（见 _MIN_LEADER_GAP_MM）。
            if (_v2_len(_v2_sub(anchor,
                                _box_edge_toward(candidate, anchor, w, h)))
                    <= _MIN_LEADER_GAP_MM):
                score += 4.0
            if score <= 0.0:
                return candidate, box, 0.0
            score += 0.05 * dist + 0.4 * abs(ang)
            if best is None or score < best_score:
                best, best_box, best_score = candidate, box, score

        assert best is not None and best_box is not None
        return best, best_box, best_score

    def _segments_near(self, point: Vec2, radius: float) -> list[tuple[Vec2, Vec2]]:
        """Drawn segments whose bounding box comes within `radius` of `point`.

        Placement only ever moves a label a bounded distance from its anchor,
        so scoring it against every segment on the sheet is wasted work -- on
        a busy drawing that is thousands of segments per candidate position.
        """
        px, py = point
        near = []
        for p, q in self.segments_in(px - radius, py - radius,
                                     px + radius, py + radius):
            if (min(p[0], q[0]) - radius <= px <= max(p[0], q[0]) + radius
                    and min(p[1], q[1]) - radius <= py <= max(p[1], q[1]) + radius):
                near.append((p, q))
        return near

    def _clamp(self, pos: Vec2, w: float, h: float) -> Vec2:
        if self.bounds is None:
            return pos
        bx, by, bw, bh = self.bounds
        x = min(max(pos[0], bx + w / 2), bx + bw - w / 2)
        y = min(max(pos[1], by + h / 2), by + bh - h / 2)
        return (x, y)


def _boxes_overlap(a: tuple[float, float, float, float],
                   b: tuple[float, float, float, float],
                   pad: float = 0.6) -> bool:
    """AABB overlap test (x, y, w, h boxes) with a breathing ``pad``."""
    return not (
        a[0] + a[2] + pad < b[0] or b[0] + b[2] + pad < a[0]
        or a[1] + a[3] + pad < b[1] or b[1] + b[3] + pad < a[1]
    )


# 布点下限：方块边缘到自身锚点距离低于此值时引线画不出（绘制端同为
# 0.8mm 门槛，且锚点被罩进方块时 _box_edge_toward 返回锚点本身），
# 白底方块直接压在图面上。接续示意短管/幻影线是 dashed(record=False)
# 不进避让集合，罩锚候选常得 0 分被提前返回——_best_placement 给这种
# 候选记 4.0 罚分（重于压线 3.0、轻于压标签 5.0）阻止其当选，只有所
# 有候选都无处安放时才允许 least-bad 落回这种位置。
_MIN_LEADER_GAP_MM = 0.8


def render_pdf(
    doc: PcfDocument,
    output_path: str | Path,
    options: RenderOptions | None = None,
) -> RenderResult:
    """Render one PCF document to a PDF and return captured sheet data.

    Entry point for both paths: NTS fixed 1:1 multi-sheet (auto pagination)
    and the plain single-sheet fallback; ``doc.warnings`` are merged in.
    """
    try:
        from fpdf import FPDF
        from fpdf.errors import FPDFUnicodeEncodingException
    except ImportError as exc:  # pragma: no cover
        raise ImportError(
            "fpdf2 is required for PDF rendering: pip install fpdf2"
        ) from exc

    class _Pdf(FPDF):
        """内置 helvetica 只支持 cp1252：PCF 文本经 errors=replace 读取可能
        混入 U+FFFD 等超范围字符，整张图会因此渲染失败。这里把写不出
        的字符降级为 '?'，保证出图不中断。"""

        def normalize_text(self, text: str) -> str:
            try:
                return super().normalize_text(text)
            except FPDFUnicodeEncodingException:
                return text.encode("cp1252", "replace").decode("cp1252")

    options = options or RenderOptions()
    output_path = Path(output_path)
    page_w, page_h = _PAPERS.get(options.paper.lower(), _PAPERS["tabloid"])
    pdf = _Pdf(orientation="landscape" if page_w >= page_h else "portrait",
               unit="mm", format=(page_h, page_w) if page_w >= page_h else (page_w, page_h))
    pdf.set_auto_page_break(False)
    pdf.set_text_color(0, 0, 0)
    pdf.set_draw_color(0, 0, 0)
    backend = _FpdfBackend(pdf)
    if options.not_to_scale and not options.preview:
        # NTS 固定 1:1：超幅自动分页（测量遍装箱 → 逐页 preset 落位）
        result = _render_pdf_nts(doc, options, backend, pdf, page_w, page_h,
                                 output_path)
    else:
        pdf.add_page()
        result = _render_document(doc, options, backend, page_w, page_h,
                                  pdf_path=output_path)
    pdf.output(str(output_path))
    # 文档级告警（解析期收集，如未识别的单位声明）并入结果，排最前
    if doc.warnings:
        seen = set(result.warnings)
        for w in reversed(doc.warnings):
            if w not in seen:
                seen.add(w)
                result.warnings.insert(0, w)
    return result


_NTS_WINDOW_MARGIN = 0.82   # 与 fit()/链式打包同一标注带余量
_COMP_BOX_MARGIN_MM = 4.5   # 非 PIPE 件图面盒外扩（手轮/球标/法兰杠出头）


def _drawable_comps(doc: PcfDocument) -> list[tuple[Component, str]]:
    """Flat (component, pipeline-reference) list across every pipeline."""
    comps: list[tuple[Component, str]] = []
    for pipeline in doc.pipelines:
        for comp in pipeline.real_components():
            comps.append((comp, pipeline.reference))
    return comps


def _usable_window(draw_region: tuple) -> tuple:
    """Draw region shrunk to the 0.82 margin actually usable for content."""
    rx, ry, rw, rh = draw_region
    m = _NTS_WINDOW_MARGIN
    uw, uh = rw * m, rh * m
    return (rx + (rw - uw) / 2, ry + (rh - uh) / 2, uw, uh)


def _measure_chain(doc: PcfDocument, comps: list[tuple[Component, str]],
                   draw_region: tuple, options: RenderOptions):
    """NTS 1:1 测量遍：跑一次 fit=False 链式布局产出装箱输入。

    返回 (全点平移表, SheetInfo) 或 None（链式失败 → 调用方回退 warp 整页）。
    测量投影只取方向（scale/offset 不影响链式几何），warp 必须为空。
    """
    proj = Projector(options)
    # 45° 平面管前置 shear（须在链式布局前：方向/deltas 以含 shear 投影
    # 为基准；与页遍同条件保证 preset 复用一致）
    _apply_view_skew(proj, comps, options)
    info: dict = {}
    chain = _chain_layout(proj, doc, comps, draw_region, fit=False, collect=info)
    if chain is None or not chain[0]:
        return None
    delta = chain[0]
    pos = info["pos"]
    materials = doc.materials_descriptions()
    # 与 _build_bom 同一弯段合并口径（单一来源契约）
    pipe_codes = {c.item_code for c, _ in comps
                  if c.item_code and _bom_class(c) == "PIPE"}
    boxes: list = []
    pts_list: list = []
    pipes: list[bool] = []
    pipe_axes: list = []
    bom_keys: list = []
    riders: set[int] = set()
    for ci, (comp, _ref) in enumerate(comps):
        pts = [p.xyz for p in (*comp.connection_points(), *comp.centre_points)
               if p.xyz in pos]
        pts_list.append(pts)
        cls = classify(comp.type, comp.skey)
        if cls == "SUPPORT" or comp.type.upper().replace("_", "-").startswith(
                "FLOW-ARROW"):
            riders.add(ci)
        is_pipe = cls == "PIPE" and len(pts) >= 2
        if is_pipe:
            eps = comp.end_points
            axis = (eps[0].xyz, eps[1].xyz)
            # 零长/极短轴切不开（切点必须在管内部），不作为候选
            if geometry.dist(axis[0], axis[1]) <= 1e-3:
                is_pipe = False
        pipes.append(is_pipe)
        if is_pipe:
            pipe_axes.append(axis)
        else:
            pipe_axes.append(None)
        if pts:
            x0 = min(pos[k][0] for k in pts)
            x1 = max(pos[k][0] for k in pts)
            y0 = min(pos[k][1] for k in pts)
            y1 = max(pos[k][1] for k in pts)
            if cls not in ("PIPE", "WELD", "BOLT", "GASKET"):
                # 手轮/球标/法兰杠会伸出符号体，图面盒留出头余量
                x0 -= _COMP_BOX_MARGIN_MM
                x1 += _COMP_BOX_MARGIN_MM
                y0 -= _COMP_BOX_MARGIN_MM
                y1 += _COMP_BOX_MARGIN_MM
            boxes.append((x0, y0, x1, y1))
        else:
            boxes.append(None)
        bom_keys.append(_bom_row_key(comp, materials, pipe_codes))
    sheet_info = SheetInfo(boxes=boxes, pts=pts_list, pipes=pipes,
                           pipe_axes=pipe_axes, bom_keys=bom_keys, pos=pos,
                           riders=frozenset(riders))
    return delta, sheet_info


def _page_sheet_name(options: RenderOptions, doc: PcfDocument, n: int) -> str:
    """Sheet file name: drawing number (or source stem) + _SHT_<n>."""
    stem = options.drawing_no or (Path(doc.source_path).stem if doc.source_path
                                  else "drawing")
    return f"{stem}_SHT_{n}"


def _render_pdf_nts(doc: PcfDocument, options: RenderOptions, backend, pdf,
                    page_w: float, page_h: float, output_path: Path) -> RenderResult:
    """NTS 固定 1:1 输出编排：测量遍网格切片 →（需要时）切管分页 → 逐页落位。

    预览（render_scene）不受影响：仍走 fit 自适应缩放的整段路径。
    链式失败时回退旧整页路径（warp 兜底缩），保证出图不中断。
    """
    warnings: list[str] = []
    border = 6.0
    # 合并总图管线图例占原材料表栏位（图例每页都出，与 BOM 面板同几何）
    bom_w = page_w * 0.24 if (options.show_bom or options.pipeline_colors) else 0.0
    title_h = page_h * 0.16
    draw_region = (border + 2, border + 2,
                   page_w - 2 * border - bom_w - 4,
                   page_h - 2 * border - title_h - 4)
    comps = _drawable_comps(doc)
    if not comps:
        pdf.add_page()
        return _render_document(doc, options, backend, page_w, page_h,
                                pdf_path=output_path)
    measured = _measure_chain(doc, comps, draw_region, options)
    if measured is None:
        # 链式失败（极少数拓扑）：回退旧整页路径（含 warp 兜底缩）
        pdf.add_page()
        result = _render_document(doc, options, backend, page_w, page_h,
                                  pdf_path=output_path)
        result.warnings.append(
            "chain layout unavailable; sheet scaled to fit as before")
        return result
    delta, info = measured
    usable = _usable_window(draw_region)
    capacity = _bom_capacity(draw_region[3], options.show_cut_table)
    tol = geometry.model_tolerance(doc)
    plans, cuts, comp_cell, seg_cells, notes = _plan_sheets(
        info, usable, capacity, options.show_cut_table, conn_tol=tol)
    warnings.extend(notes)

    total = len(plans)
    page_names = [_page_sheet_name(options, doc, k + 1) for k in range(total)]
    sheet_no_of = {p.cell: k + 1 for k, p in enumerate(plans)}
    proj0 = Projector(options)   # 与测量遍同参投影（raw 基准一致）

    def pos_of(w: Vec3, pipe_idx: int) -> Vec2:
        """世界点 w（在 pipe_idx 轴上）的打包图面位：直查位表，否则轴向插值。"""
        if w in info.pos:
            return info.pos[w]
        a, b = info.pipe_axes[pipe_idx]
        pa, pb = info.pos.get(a), info.pos.get(b)
        if pa is None or pb is None:
            return proj0.raw(w)
        axis = geometry.sub(b, a)
        l2 = geometry.dot(axis, axis)
        t = 0.0 if l2 <= 1e-18 else max(0.0, min(1.0,
                geometry.dot(geometry.sub(w, a), axis) / l2))
        return (pa[0] + (pb[0] - pa[0]) * t, pa[1] + (pb[1] - pa[1]) * t)

    # （需要时）切管分页：页归属闭包按盒中心/管段轴向中点归格
    subdocs: list = []
    placed_cuts: list[Vec3] = []
    if total > 1:
        def page_of(comp: Component) -> tuple[int, int]:
            oidx = getattr(comp, "_orig_idx", -1)
            segs = seg_cells.get(oidx)
            if segs is None:
                if 0 <= oidx < len(comp_cell):
                    return comp_cell[oidx]
                return plans[0].cell
            eps = comp.end_points
            a, b = info.pipe_axes[oidx]
            axis = geometry.sub(b, a)
            l2 = geometry.dot(axis, axis)
            mid = geometry.scale(geometry.add(eps[0].xyz, eps[1].xyz), 0.5)
            t = 0.0 if l2 <= 1e-18 else geometry.dot(
                geometry.sub(mid, a), axis) / l2
            for t0, t1, cell in segs:
                if t0 - 1e-9 <= t <= t1 + 1e-9:
                    return cell
            return segs[-1][2] if t > 0.5 else segs[0][2]

        subdocs, cells, cut_notes, placed_cuts = split_pages(
            doc, [c[0] for c in cuts], page_of)
        warnings.extend(f"page split: {n}" for n in cut_notes)
        if cells != [p.cell for p in plans]:
            # 归格与切片计划不一致（不应发生）：回退整页，保证出图不中断
            pdf.add_page()
            result = _render_document(doc, options, backend, page_w, page_h,
                                      pdf_path=output_path)
            result.warnings.append(
                "page grouping mismatch; sheet rendered whole")
            return result
    else:
        subdocs = [doc]
    # 落刀点精确键（.4f 重写后的解析值）← (pipe_idx, 计划切点)
    placed_of: dict[tuple[int, Vec3], Vec3] = {}
    for (wp, pipe_idx, _t), placed in zip(cuts, placed_cuts):
        placed_of[(pipe_idx, wp)] = placed

    # 页间断点合成接续声明（声明驱动同通道：箭头 + SEE ISO / SHT n），
    # 幻影件经 neighbour_docs 指向相邻页子文档。
    neighbour_base = dict(options.neighbour_docs or {})
    for k, part in enumerate(subdocs):
        if part is not doc:
            neighbour_base[page_names[k]] = part

    results: list[RenderResult] = []
    for k in range(total):
        plan = plans[k]
        page_deltas: dict[Vec3, Vec2] = {}
        page_pts: set[Vec3] = set()
        cut_here = {pidx for pidx, _a, _b in plan.pieces}
        for cid in plan.comp_ids:
            if cid in cut_here:
                continue                # 被切管只带本页管段端点（下循环）
            for pt in info.pts[cid]:
                page_pts.add(pt)
                if pt in delta:
                    page_deltas[pt] = delta[pt]
        for pidx, wa, wb in plan.pieces:
            for w in (wa, wb):
                page_pts.add(w)
                if w in delta:
                    page_deltas[w] = delta[w]
                elif w not in info.pos:
                    # 内部切点：子文档端点是落刀精确键，显式补 delta（投影仿射）
                    wkey = (pidx, tuple(round(v, 4) for v in w))
                    placed = placed_of.get(wkey)
                    if placed is None:
                        continue
                    pp = pos_of(placed, pidx)
                    base = proj0.raw(placed)
                    page_deltas[placed] = (pp[0] - base[0], pp[1] - base[1])
                    page_pts.add(placed)

        # 页盒（未切件整盒 + 被切管本页段）中心 → 可用窗口中心 = 本页 offset；
        # 盒略超窗口时钳位贴边，防符号余量出界。
        box = None
        for cid in plan.comp_ids:
            if cid in cut_here:
                continue
            box = _union_box(box, info.boxes[cid])
        for pidx, wa, wb in plan.pieces:
            pa, pb = pos_of(wa, pidx), pos_of(wb, pidx)
            box = _union_box(box, (min(pa[0], pb[0]), min(pa[1], pb[1]),
                                   max(pa[0], pb[0]), max(pa[1], pb[1])))
        if box is None:
            box = (usable[0], usable[1], usable[0] + usable[2],
                   usable[1] + usable[3])
        ox = usable[0] + usable[2] / 2 - (box[0] + box[2]) / 2
        oy = usable[1] + usable[3] / 2 - (box[1] + box[3]) / 2
        lo, hi = usable[0] - box[0], usable[0] + usable[2] - box[2]
        if lo <= hi:
            ox = min(max(ox, lo), hi)
        lo, hi = usable[1] - box[1], usable[1] + usable[3] - box[3]
        if lo <= hi:
            oy = min(max(oy, lo), hi)
        offset = (ox, oy)

        conts = [c for c in options.continuations
                 if any(geometry.dist(c.point, pt) <= tol * 4 for pt in page_pts)]
        for wp, nb_cell, pidx, inb in plan.outs:
            nb_no = sheet_no_of.get(nb_cell)
            if nb_no is None:
                continue
            if pidx < 0:
                # 跨格组件接续（短管不切兜底）：无线号/管径引用
                conts.append(Continuation(
                    point=wp, drawing=page_names[nb_no - 1],
                    reference="", inboard=inb, bore=None,
                    sheets=[page_names[nb_no - 1]],
                    sheet_tag=f"SHT {nb_no}"))
                continue
            comp, ref = comps[pidx]
            eps = comp.end_points
            conts.append(Continuation(
                point=placed_of.get((pidx, wp), wp),
                drawing=page_names[nb_no - 1],
                reference=ref or "", inboard=inb,
                bore=eps[0].bore if eps else None,
                sheets=[page_names[nb_no - 1]], sheet_tag=f"SHT {nb_no}"))

        opt = replace(options, continuations=conts,
                      neighbour_docs=dict(neighbour_base))
        pdf.add_page()
        res = _render_document(subdocs[k], opt, backend, page_w, page_h,
                               pdf_path=output_path,
                               chain_preset={"deltas": page_deltas,
                                             "offset": offset},
                               sheet_no=k + 1, sheet_total=total)
        if total > 1:
            res.warnings = [f"[SHT {k + 1}] {w}" for w in res.warnings]
        results.append(res)
    return _merge_results(results, output_path)


def _union_box(a, b):
    """Join two (x0, y0, x1, y1) boxes; None passes the other through."""
    if a is None:
        return b
    if b is None:
        return a
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def _merge_results(results: list[RenderResult], output_path: Path) -> RenderResult:
    """Concatenate per-sheet results into one result over the merged PDF."""
    base = results[0]
    return RenderResult(
        pdf_path=output_path,
        page_width_mm=base.page_width_mm,
        page_height_mm=base.page_height_mm,
        welds=[w for r in results for w in r.welds],
        dimensions=[d for r in results for d in r.dimensions],
        cut_pieces=[c for r in results for c in r.cut_pieces],
        bom=[b for r in results for b in r.bom],
        callouts=[c for r in results for c in r.callouts],
        continuations=[c for r in results for c in r.continuations],
        bom_truncated=any(r.bom_truncated for r in results),
        cut_truncated=any(r.cut_truncated for r in results),
        warnings=[w for r in results for w in r.warnings],
        pages=sum(r.pages for r in results),
    )


def render_scene(
    doc: PcfDocument,
    options: RenderOptions | None = None,
) -> tuple[SceneModel, RenderResult]:
    """矢量场景渲染：与 render_pdf 共用同一套布局/绘制管线，仅后端不同。

    返回 (SceneModel, RenderResult)：场景交给 GUI 主线程回放（不落盘、
    不经 PyMuPDF 栅格化），RenderResult 照常携带焊点页坐标等元数据
    （pdf_path 为 None）。
    """
    options = options or RenderOptions()
    page_w, page_h = _PAPERS.get(options.paper.lower(), _PAPERS["tabloid"])
    scene = SceneModel(page_w_mm=page_w, page_h_mm=page_h)
    result = _render_document(doc, options, _SceneBackend(scene), page_w, page_h)
    return scene, result


def _draw_pipeline_legend(canvas: _Canvas, colors: dict,
                          x: float, y: float, w: float, h: float,
                          bordered: bool) -> None:
    """合并总图管线图例：色样 + 管线号，占用原材料表栏位。

    行序即管线在合并文档中的顺序（与配色调色板分配同序）。行数超出
    面板高度时截断（合并条数远超行容量时图例本身已失去对照意义）。
    """
    with canvas.tagged("legend"):
        if bordered:
            with canvas.pdf.local_context():
                canvas.pdf.set_line_width(0.3)
                canvas.pdf.rect(x, y, w, h, style="D")
        canvas.text((x + 4, y + 9), "PIPELINES", size=8.0, centred=False)
        row = y + 20
        row_h = 8.5
        for ref, rgb in colors.items():
            if row > y + h - 4:
                break
            with canvas.pdf.local_context():
                canvas.pdf.set_draw_color(*rgb)
                canvas.line((x + 4, row), (x + 24, row), width=1.1)
            canvas.text((x + 28, row + 1), ref, size=7.0, centred=False)
            row += row_h


def _render_document(
    doc: PcfDocument,
    options: RenderOptions,
    backend,
    page_w: float,
    page_h: float,
    pdf_path: Path | None = None,
    chain_preset: dict | None = None,
    sheet_no: int = 0,
    sheet_total: int = 0,
) -> RenderResult:
    """chain_preset（NTS 1:1 分页路径）：{"deltas": 全点平移表, "offset": 本页
    平移}。给定时跳过 fit/链式/warp，直接按测量遍结果摆件；sheet_no/total
    进标题栏 SHEET 字段并给焊点/BOM/切割件打页号。"""
    warnings: list[str] = []

    # ---- layout regions -------------------------------------------------
    border = 6.0
    # 合并总图（pipeline_colors）：图例栏与 PDF 同位——预览版面与 PDF 一致；
    # 单线预览（无配色）保持整页图面不变
    if options.pipeline_colors:
        bom_w = page_w * 0.24
    else:
        bom_w = page_w * 0.24 if (options.show_bom and not options.preview) else 0.0
    title_h = 0.0 if options.preview else page_h * 0.16
    draw_region = (
        border + 2, border + 2,
        page_w - 2 * border - bom_w - 4,
        page_h - 2 * border - title_h - 4,
    )
    spread = max(0.4, min(3.0, options.balloon_spread))
    canvas = _Canvas(backend, bounds=draw_region, spread=spread)

    comps = _drawable_comps(doc)
    if not comps:
        raise ValueError("document contains no drawable components")

    all_points = [p.xyz for comp, _ in comps for p in comp.all_points()]

    # 设备管口（END-CONNECTION-EQUIPMENT 伪组件）：管口点属于本图画面，
    # 纳入投影范围；画法见 _draw_equipment_connections。
    equip_recs = [rec for pipeline in doc.pipelines
                  for rec in pipeline.components
                  if rec.type == "END-CONNECTION-EQUIPMENT"]
    all_points += [p.xyz for rec in equip_recs for p in rec.co_ords]

    # 分图幻影件：邻图断点紧邻零件的关键点纳入投影/NTS 变形范围，幻影与本图共用
    # 同一投影（含非比例伸缩）。只影响画面，不进 BOM/切割清单/避让集合。
    for pxyz in _phantom_points(doc, options):
        all_points.append(pxyz)

    projector = Projector(options)
    reducer_runs = _reducer_runs(doc)

    # 搭积木链式布局（示意模式）：位置由拓扑走链决定；失败回退 warp。
    # 分页路径（chain_preset）已带测量遍结果，这里只落位不再布局。
    # 45° 平面管前置视觉 shear：链式（preset/直接布局）两路都在布局前
    # 与测量遍同条件应用；非链式回退 warp 时走下方后置逻辑（含 warp 判定）。
    if options.not_to_scale:
        _apply_view_skew(projector, comps, options)
    chain = None
    floored = False
    chain_on = False
    if chain_preset is not None:
        chain_on = True
        projector.scale = 1.0
        projector.offset = chain_preset["offset"]
        projector.point_offsets.update(chain_preset["deltas"])
        projector.offset_nearest = True
        projector.nearest_local_scale = True
    else:
        projector.fit(all_points, draw_region)
        if options.not_to_scale and len(all_points) > 1:
            try:
                # 超幅：直管/腿档位按缩放比收缩重摆（符号端点对刚性，打包层只压管线
                # 边），缩放比累计迭代到装得下；档位触底仍超幅时才整体兜底缩（含符号，
                # rigid off）。
                pipe_scale = 1.0
                chain = _chain_layout(projector, doc, comps, draw_region)
                for _ in range(4):
                    if chain is None or chain[2] >= 0.98:
                        break
                    pipe_scale *= chain[2]
                    if pipe_scale < 0.15:
                        pipe_scale = 0.15
                        floored = True
                    chain = _chain_layout(projector, doc, comps, draw_region,
                                          pipe_scale=pipe_scale,
                                          rigid_symbols=not floored)
                    if floored:
                        break
            except Exception as exc:
                # 失败必须可见：静默回退会让"链式没生效"伪装成布局缺陷
                chain = None
                warnings.append(f"chain layout failed ({exc}); fell back to warp")
        chain_on = chain is not None and bool(chain[0])
    if chain_on:
        if chain_preset is None:
            projector.point_offsets.update(chain[0])
            # 符号恒定：正常收敛（打包层只压管线边）时 schematic_scale=1.0，符号端点对
            # 不缩、绘制尺寸不变；仅触底兜底时整体同缩保持自洽。未映射派生点走最近点
            # 平移回退。
            projector.schematic_scale = chain[2] if floored else 1.0
            projector.offset_nearest = True
            # σ 回退与分页 preset 路径同开：纯平移插值下两个锚点各自沿不同
            # 最近点段插平移（水平管段 vs 立管段），平移差叠上 raw 干净方向
            # 会把尺寸线甩歪（PSV12012 预览 1021/76 甩 7~9°，PDF 因 preset
            # 路径 σ+snap 贴回管点而干净）。开 σ 后派生点同样能过 snap 三
            # 门槛贴回映射点，预览与 PDF 回退行为一致。
            projector.nearest_local_scale = True
            if chain[1]:
                warnings.append(chain[1])
        # 偏心变径：小端连通侧整体平移到符号出口（按 skey 正算的小端中点，与 warp
        # 通道同一机制）。链式只把变径两端摆上主轴，偏心量由这里叠加，下游管线从
        # 符号小端中点续走。
        for k, dv in _eccentric_small_side_offsets(
                projector, doc, comps, reducer_runs,
                proportional=False).items():
            prev = projector.point_offsets.get(k)
            if prev is not None:
                projector.point_offsets[k] = _v2_add(prev, dv)
    if chain_preset is None and not chain_on and options.not_to_scale and len(all_points) > 1:
        # Fixed-count iteration: warp targets depend on page scale and vice versa,
        # so refit a few times; deterministic for same model and options.
        tiny_world = _NTS_TINY_INCHES / coord_to_inch_factor(doc.units_coords)
        # 零件示意尺寸：直管件区间固定映射为符号自然图面长度，伸缩只由直管吸收
        # （见 _fitting_symbol_targets）；偏心变径的偏心量区间仍按真实比例保护。
        keep = _eccentric_offset_pairs(doc, reducer_runs)
        sym_targets = _fitting_symbol_targets(comps, min_mm=options.nts_min_mm)
        # 只有直管/短管参与非比例伸缩；弯头腿和其他零件保持刚性。
        centrelines = [(comp.end_points[0].xyz, comp.end_points[1].xyz)
                       for comp, _ref in comps
                       if classify(comp.type, comp.skey) == "PIPE" and len(comp.end_points) >= 2]
        skew_segments = _skew_segments(
            centrelines, all_points, geometry.model_tolerance(doc),
            coord_to_inch_factor(doc.units_coords))
        for _ in range(_NTS_ITERATIONS):
            rigid = _skew_rigid_spans(projector, skew_segments, tiny_world,
                                      options.nts_min_mm, options.nts_max_mm)
            projector.warp = _build_nts_warp(
                all_points, projector.scale,
                options.nts_min_mm, options.nts_max_mm, tiny_world, keep,
                rigid, sym_targets)
            projector.fit(all_points, draw_region)

    # Flat 45-degree runs project vertical like a riser; tilt them off vertical so the
    # sheet reads (checked through the projector as configured, warp included). 链式
    # 布局已在上方前置应用（_apply_view_skew，布局前基准一致）；此处为非
    # 链式/按比例路径的后置应用，warp 后重检——已 set 时同值幂等。
    skew_deg = max(0.0, min(20.0, options.skew_deg))
    if (not chain_on and skew_deg
            and _draws_flat_run_vertically(projector, _straight_runs(comps))):
        projector.set_skew(skew_deg)
        projector.fit(all_points, draw_region)

    draw_centre = (draw_region[0] + draw_region[2] / 2,
                   draw_region[1] + draw_region[3] / 2)

    flange_face_pts = _flange_faces(doc)
    if not chain_on and not projector.proportional:
        # 正算偏心变径后，小端连通侧整体接到符号 EXIT；变径自身不偏移。
        # 按比例模式不走 SKEY 符号（手绘梯形两端即真实端点），无需平移。
        projector.point_offsets = _eccentric_small_side_offsets(
            projector, doc, comps, reducer_runs,
            proportional=projector.proportional)
    if not projector.proportional:
        # 小端后直接出图时无下游管件携带平移，接续线也要从符号 EXIT 接出；只改
        # 图面锚点，标注仍打印 PCF 声明坐标（按比例下即声明坐标的真实投影）。
        projector.point_offsets.update(_continuation_eccentric_offsets(
            projector, doc, options.continuations, reducer_runs,
            proportional=projector.proportional))
    if not chain_on and not projector.proportional:
        # 等比符号端面带动连接点（仅示意模式）：管端修剪、焊点吸附、尺寸 goalpost
        # 都随符号实际端面走（端点/尺寸计算"考虑 skey"的统一通道）；按比例模式符号
        # 本就铺满端点无需平移；链式布局已产出全点位置表，二者取一。
        projector.point_offsets.update(_symbol_face_offsets(
            projector, doc, comps, reducer_runs, flange_face_pts))
    # 空 skey 支管挂点（TESO）：件不画，但支管端 BRANCH1-POINT 停在建模挂点
    # 偏距处（页面上约一个示意腿长）会悬空——把 BRANCH1 吸附到主管挂点
    # CENTRE-POINT 的图面位置：支管直接长到主管中心线，其上的焊点随同
    # 一世界点落到主管上（用户定稿 2026-12）。同点键在 point_offsets 通道
    # 上叠加（链式/按比例两路都走这段）。挂点处焊点（支管焊主管的连接焊，
    # 模型无主管侧 WELD 记录）改画虚线圆环——跨图双写两侧各自编号照常，
    # 接图短管已由 _tie_in_geometry_present 因挂点件存在而省略。
    stub_pts: list[Vec3] = []
    for comp, _ref in comps:
        if not comp.skey or not _skey_draws_nothing(comp.skey):
            continue
        if not comp.centre_points or not comp.branch1_points:
            continue
        stub_pts.append(comp.centre_points[0].xyz)
        stub_pts.extend(b.xyz for b in comp.branch1_points)
        target = projector.page(comp.centre_points[0].xyz)
        for b in comp.branch1_points:
            dv = _v2_sub(target, projector.page(b.xyz))
            if _v2_len(dv) <= 1e-6:
                continue
            prev = projector.point_offsets.get(b.xyz)
            projector.point_offsets[b.xyz] = (
                _v2_add(prev, dv) if prev is not None else dv)

    # ---- symbol pass -----------------------------------------------------
    _FLANGE_BANDS.clear()      # 每张图重置接带注册表（焊点吸附用）
    _FLANGE_WELDS.clear()
    _FLANGE_BAND_CACHE.clear()  # 接带计算缓存同图失效（proj 偏移已定型）
    # 管架定向管段缓存按图重置：它以 id(proj) 为键，批量渲染时新 Projector 可能
    # 复用已释放对象的 id，命中残留缓存会把管架对到别的图的管段上。
    _PIPE_RUNS_CACHE.clear()
    # 符号生长避让：先登记所有非管件的页坐标占位点（含尚未绘制的），
    # 供 _growth_room 判断每个零件两端还有多少可生长空间。
    _NONPIPE_PAGE_PTS.clear()
    for comp, _ref in comps:
        if classify(comp.type, comp.skey) in ("PIPE", "WELD", "BOLT", "GASKET"):
            continue
        ecc = (classify(comp.type, comp.skey) == "REDUCER"
               and reducer_is_eccentric(comp.type, comp.skey))
        for p in comp.all_points():
            _NONPIPE_PAGE_PTS.append(
                (projector.page(p.xyz,
                                apply_offset=(not ecc) or getattr(
                                    projector, "offset_nearest", False)),
                 id(comp)))
    # 骑管撑长表已随链式布局消费完毕：清掉防跨图 id 复用误命中
    # （_RIDER_EDGE 键为模型坐标，残留永不误命中，留给绘制锚点查询）
    _RIDER_EXTRA.clear()
    olet_header_pts = _olet_header_points(doc)
    olet_branch_conn = _olet_branch_connected(doc)
    flange_bar_mm = max(1.0, options.flange_bar_mm)
    anchors: dict[int, Vec2] = {}
    # 仪表位号圈只在此收集，画在标注链最末（callouts 之后）统一放置
    instrument_tags: list[tuple[Vec2, Component]] = []
    gasket_block_tasks: list = []
    # 变径「大X小」就地标签同链收集：标注链最末统一避让放置
    bore_tags: list[tuple[Vec2, Vec2, str, float]] = []
    # 接图/终点坐标盒子（tags, 锚点, 文字行, 图心）同链收集：延后到
    # 全部幻影/示意虚线画完后统一 place（见 flush 处注释）
    junction_boxes: list[tuple[tuple[str, ...], Vec2, list[str], Vec2]] = []
    pcolors = options.pipeline_colors or {}
    for idx, (comp, ref) in enumerate(comps):
        # 语义标签：直管段按管线号（拆图/分图按 run 定位），其余元件按
        # UCI（缺省退回序号）。PDF 出图后端原样忽略。
        tag = (("pipe", ref) if classify(comp.type, comp.skey) == "PIPE"
               else ("component", comp.uci or str(idx)))
        try:
            with canvas.tagged(*tag):
                rgb = pcolors.get(ref or "")
                if rgb is not None:
                    canvas.pdf.set_draw_color(*rgb)
                    canvas.pdf.set_text_color(*rgb)
                anchor = _draw_component(canvas, projector, comp, doc,
                                         flange_face_pts, flange_bar_mm,
                                         olet_header_pts, olet_branch_conn,
                                         reducer_runs, instrument_tags,
                                         bore_tags, gasket_block_tasks)
        except Exception as exc:  # defensive: a bad record must not kill the sheet
            warnings.append(f"component {idx} ({comp.type}): not drawn ({exc})")
            anchor = None
        if anchor is not None:
            anchors[idx] = anchor
    if pcolors:
        # 公共件（设备管口/接图块/图框/图例）恢复黑色
        canvas.pdf.set_draw_color(0, 0, 0)
        canvas.pdf.set_text_color(0, 0, 0)

    if equip_recs:
        _draw_equipment_connections(canvas, projector, equip_recs, comps,
                                    draw_centre, doc, options)

    # MESSAGE 纯标注（不占位——不进组件集/分页规划/避让集合；分页由
    # splitmerge 记录件跟随最近实组件归页）：只收集，标注链最末统一
    # place 放置（见仪表圈后的绘制段）。
    message_notes: list[tuple[Vec2, list[str], str]] = []
    for pipeline in doc.pipelines:
        for comp in pipeline.components:
            if classify(comp.type, comp.skey) != "MESSAGE":
                continue
            text = (comp.get("TEXT") or comp.get("MESSAGE") or "").strip()
            if not text or not comp.co_ords:
                continue
            lines = [seg.strip() for seg in text.split("$") if seg.strip()]
            if lines:
                message_notes.append(
                    (projector.page(comp.co_ords[0].xyz), lines,
                     comp.uci or "message"))

    # ---- welds (dots only) ------------------------------------------------
    # Numbered balloons live in the weld-tracking overlay, not on the sheet; every
    # weld's page position is still captured here so the weld-map upload has an anchor.
    welds = derive_welds(doc, detect_ffw=options.detect_ffw,
                         spool_key=options.spool_key)
    # 自动号快照：GUI 改号/导入后就地刷 tags 时，用它还原未覆盖点
    auto_numbers = {weld_key(w): w.number for w in welds}
    # 编号覆盖（预览点击改号/导入 JSON）：就地替换编号，允许重复；
    # 未覆盖的焊点保持派生自动号 1..N
    apply_number_overrides(welds, options.weld_number_overrides)
    weld_positions: list[WeldPosition] = []
    weld_dots: list[Vec2] = []
    for weld in welds:
        dot = projector.page(weld.xyz)
        # 焊点吸附：落在"端点重合法兰"接带簇里的焊点，吸附到法兰焊端
        # （模型上焊口与阀面挤在几毫米内，投影后落在空隙区——应落在带上）
        for top, exitp, uu in _FLANGE_BANDS:
            d = _v2_sub(dot, top)
            s = d[0] * uu[0] + d[1] * uu[1]
            lat = abs(d[0] * -uu[1] + d[1] * uu[0])
            band_len = _v2_len(_v2_sub(exitp, top))
            if -1.5 <= s <= band_len + 1.0 and lat < 2.0:
                dot = exitp
                break
        else:
            # 非重合法兰：焊点吸附到焊端锚点（与管端吸附同一焊接点）
            for w in _FLANGE_WELDS:
                if _v2_len(_v2_sub(dot, w)) < 1.5:
                    dot = w
                    break
        weld_dots.append(dot)
        wkey = weld_key(weld)
        # 标签附 weld_key：预览单击焊点改号按键定位，重复编号也能区分；
        # 尾附自动号——改号后 GUI 免重渲染即可还原/再改
        if options.show_welds:
            on_stub = stub_pts and any(
                geometry.dist(weld.xyz, q) <= geometry.model_tolerance(doc) * 4
                for q in stub_pts)
            with canvas.tagged("weld", weld.number, wkey,
                               auto_numbers.get(wkey, weld.number)):
                _draw_weld_symbol(canvas, projector, weld, dot,
                                  dashed=on_stub)
        nps = format_bore(weld.bore, doc.units_bore) if weld.bore else "?"
        weld_positions.append(WeldPosition(
            number=weld.number, label=weld.label, joint=weld.joint, nps=nps,
            x_mm=round(dot[0], 2), y_mm=round(dot[1], 2),
            world_x=weld.x, world_y=weld.y, world_z=weld.z,
            pipeline=weld.pipeline, description=weld.description,
            neighbors=" | ".join(weld.neighbors),
            uci=weld.uci or "",
            spool=weld.spool, notes=weld.notes,
            sheet=f"p{sheet_no}" if sheet_no else "",
        ))

    # ---- spool labels + field-weld tags (hybrid mode) ----------------------
    if options.spool_key:
        _draw_spool_annotations(canvas, projector, comps, anchors, doc,
                                options.spool_key, welds, draw_centre)

    # ---- notes (before dims/callouts so both route around the block) -------
    if options.notes:
        _draw_notes(canvas, options.notes, draw_region)

    # ---- NOT TO SCALE stamp (registered early so callouts route around) ----
    if options.not_to_scale:
        with canvas.tagged("furniture"):
            _draw_nts_stamp(canvas, draw_region)

    # ---- continuations (before dims/callouts: they are the bigger blocks) ---
    # 分图（同管线断开）→ 邻图紧邻零件虚线幻影 + SEE ISO/SHT/坐标标注；跨管线
    # 接点（不同线号）→ 虚线示意短管 + SEE ISO 对方线号/坐标标注。
    drawn_continuations: list[Continuation] = []
    for cont in options.continuations:
        if not cont.label:
            continue
        with canvas.tagged("cont", cont.reference):
            if _junction_kind(doc, cont, options) == "line":
                _draw_line_tie_in(canvas, projector, cont, doc, options,
                                  draw_centre, junction_boxes)
            else:
                _draw_continuation(canvas, projector, cont, doc, options,
                                   draw_centre, junction_boxes)
                _draw_phantom_mate(canvas, projector, doc, cont, options)
        drawn_continuations.append(cont)
        if not cont.resolved:
            names = " / ".join(reference_names(cont.reference)) or cont.reference
            warnings.append(
                f"continuation at {_coordinate_text(cont.point, doc, options)} "
                f"is labelled from the PCF's own reference ({names}) "
                "-- no drawing in this render set owns the other side of that "
                "joint")

    # ---- END-POSITION 终点坐标（纯声明驱动，无几何判断、无接续线）----------
    # PCF 用 END-POSITION-OPEN/CLOSED 声明终点：按声明点直接标坐标块；与接图点
    # 重合时不重复（接图块里已带同一份坐标行）。
    tol_end = geometry.model_tolerance(doc)
    for point in _declared_end_positions(doc):
        if any(geometry.dist(point, c.point) <= tol_end
               for c in drawn_continuations):
            continue
        _draw_end_position(canvas, projector, point, doc, options,
                           draw_centre, junction_boxes)

    # ---- dimensions --------------------------------------------------------
    dimensions: list[Dimension] = []
    if options.show_dimensions:
        dimensions = infer_dimensions(doc)
        if options.dims_sidecar:
            sidecar_entries, sidecar_err = load_sidecar(options.dims_sidecar)
            if sidecar_err:
                warnings.append(sidecar_err)
            dimensions, sidecar_warns = merge_with_sidecar(
                dimensions, sidecar_entries)
            warnings.extend(sidecar_warns)
        # 链连续：共享端点的相邻档继承同一偏移方向（_plan_best_dim 对该
        # 方向的候选直接采用），链条沿一条 offset 直线连续分档，不逐档各
        # 自选边。偏心变径两端地标分居大小端轴线（轴向同位、横向差一个
        # 偏心量），round-3 键对不上——ecc_alias 把腿档的键别名到变径档
        # 的端面（小端面/大端投影点），链在变径处不断；聚组重排让变径档
        # 先于共享端点的腿档绘制（见 _chain_reducer_groups）。

        def end_key(p: Vec3) -> tuple:
            return tuple(round(v, 3) for v in p)

        draw_dims = [d for d in dimensions if not d.suppressed]
        ecc_alias: dict[tuple, tuple] = {}
        ecc_face: dict[tuple, tuple] = {}
        for c in draw_dims:
            if not c.coaxial:
                continue
            for d in draw_dims:
                if d is c:
                    continue
                for end in (d.p_from, d.p_to):
                    # 同轴档两端面相距一个体长（轴向），同一腿端可能同时
                    # 落进两端面的别名圈——取最近端面；末位覆盖会把小端
                    # 腿端错归到大端面，本体档那头被当成自由端、文本错
                    # 站已连接端（PSV12012 的 76 站 RED SM 端）。
                    near_key, near_d = None, None
                    for face in (c.p_from, c.p_to):
                        dist = geometry.dist(face, end)
                        # dist=0（腿档端恰在端面上）也归到该端面自身：
                        # 排除它会把精确共面的端错归到另一端面，端点
                        # 共享计数失真（15077 的 89 自由端被当成被接）。
                        if dist <= _ECC_ALIAS_MM \
                                and (near_d is None or dist < near_d):
                            near_key, near_d = end_key(face), dist
                    if near_key is not None:
                        ecc_alias[end_key(end)] = near_key
                        # 反查：面键 → 腿端键。变径档自身绘制时据此查到
                        # 已画腿档注册的方向（landmark 分居大小端轴线、
                        # 键不精确相等时 kf/ckf/kt/ckt 全部落空）。
                        ecc_face.setdefault(near_key, end_key(end))
        chain_dirs: dict[tuple, Vec2] = {}
        # 链分组（共线档归组，见 _dim_chains）：同一 leg 的档共享端点（经
        # 偏心别名归一）且原始投影近平行，归为一组——组内先画成功者定链
        # 线，成员直接继承归线，不再经端点键跨档注册/查询；warp/符号布局
        # 逐点位移让 landmark 页面点带横向散布，归线后整条链严格共线共方
        # 向（15077 链排实测）。拐角折线链跨方向被近平行测试排除、独立
        # 定线。绘制序不变（扁平循环逐档画，画布墨迹演化与分组前一致）。
        ordered = _chain_reducer_groups(draw_dims)
        dim_group: dict[int, int] = {}
        for gi, members in enumerate(_dim_chains(ordered, projector,
                                                 ecc_alias)):
            for d in members:
                dim_group[id(d)] = gi
        group_line: dict[int, tuple[Vec2, Vec2]] = {}

        def canon(k: tuple) -> tuple:
            return ecc_alias.get(k, k)

        # outside 短跨文本站位（用户定稿 2026-12）：预扫描端点共享——
        # 经偏心别名归一后被 ≥2 档共享的端与邻档连接，不再是本档的
        # "起点/末端"。按实际自由端站位：a 端自由站 a 端（near）；a 端
        # 被接、b 端自由站 b 端（far）；两端都被接站中点外侧引线（mid，
        # 不占任何一端——连续链中间档惯例）。只影响 outside 形式，inline/
        # leader 文本本就嵌线中点不站端。文本位置不进偏移侧评分。
        end_use: dict[tuple, int] = {}
        for d in draw_dims:
            for k in (canon(end_key(d.p_from)), canon(end_key(d.p_to))):
                end_use[k] = end_use.get(k, 0) + 1

        for dim in ordered:
            kf, kt = end_key(dim.p_from), end_key(dim.p_to)
            ckf, ckt = canon(kf), canon(kt)
            prefer = (chain_dirs.get(kf)
                      or chain_dirs.get(ckf)
                      or chain_dirs.get(kt)
                      or chain_dirs.get(ckt)
                      or chain_dirs.get(ecc_face.get(kf, kf))
                      or chain_dirs.get(ecc_face.get(kt, kt)))
            line = group_line.get(dim_group.get(id(dim), -1))
            free_from = end_use.get(ckf, 0) <= 1
            free_to = end_use.get(ckt, 0) <= 1
            text_pos = ("near" if free_from
                        else ("far" if free_to else "mid"))
            ok, direction, dim_line = _draw_dimension(
                canvas, projector, dim,
                doc.units_coords, draw_centre,
                prefer=prefer, chain_line=line, text_pos=text_pos)
            if not ok:
                warnings.append(
                    f"dimension {dim.landmark_from} -> {dim.landmark_to} "
                    f"({dim.computed_text(doc.units_coords)}) too small to draw "
                    f"-- it is in the sidecar but not on the sheet")
                continue
            if direction is not None:
                chain_dirs.setdefault(kf, direction)
                chain_dirs.setdefault(kt, direction)
                gi = dim_group.get(id(dim), -1)
                if gi >= 0 and dim_line is not None and gi not in group_line:
                    group_line[gi] = dim_line

    # ---- callouts -----------------------------------------------------------
    # 预览不出 BOM 表/切割表/球标，构建它们是纯浪费：整段短路
    if options.preview:
        bom_rows: dict = {}
        cut_pieces: list[CutPiece] = []
        pipe_labels: dict[int, str] = {}
    else:
        bom_rows = _build_bom(doc, comps)
        cut_pieces = build_cutlist(doc)
        if sheet_no:
            for piece in cut_pieces:
                piece.sheet = f"p{sheet_no}"
        pipe_labels = {c.comp_index: c.label
                       for c in cut_pieces if c.comp_index is not None}
    # 变径「大X小」就地标签：固定跨向抬 gap 原位绘制、登记墨迹框——
    # 位置权威，让后画的球标/仪表圈避它（用户定稿：不是标签避别人）；
    # 放在球标之前，球标 place_label 评分即见其框
    for tag_anchor, tag_along, tag_text, tag_gap in bore_tags:
        _draw_bore_tag(canvas, projector, tag_anchor, tag_along, tag_text,
                       gap=tag_gap)

    callouts: list[Callout] = []
    if options.show_bom and not options.preview:
        # 预览不出 BOM 表，项号球标无对照意义（管材切名/材料项号一并跳过）
        callouts = _draw_callouts(canvas, projector, comps, anchors,
                                  bom_rows, pipe_labels, draw_centre,
                                  every_instance=options.balloon_every_instance,
                                  weld_dots=weld_dots,
                                  tolerance=geometry.model_tolerance(doc) * 4)

    # 垫片接点 FLSO 方块统一延后画（白 wipe 退线必须压过全部组件本体）：
    # 文档序垫片先画时，后画的弯头/三通本体会把白 wipe 重绘盖掉，管线
    # 退到方块根部的间隙消失。
    for gtask_comp, gtask_eps, gtask_bar, gtask_cc in gasket_block_tasks:
        if not gtask_cc:
            _draw_gasket_mate_blocks(canvas, projector, doc, gtask_comp,
                                     gtask_eps, gtask_bar)

    # ---- 接图/终点盒子延后统一放置（球标后、仪表圈前）------------------------
    # 时序盲区修复：同 cont 循环内盒子先 place、幻影/示意虚线后画，评分时
    # 虚线不在集合里，盒子才"拉回来"压线（CWS-30002 19 处后画虚线穿盒实锤）。
    # 优先链（用户定稿）：材料球标 > 接图盒 > 仪表圈——盒子排球标后放，
    # 评分看全虚线/尺寸线段（尺寸线不避盒子，必须盒子避尺寸）与球标/变
    # 径标签框（label_boxes），无处干净时放宽窗拉长引线找空白。
    for tags, anchor, lines, dc in junction_boxes:
        with canvas.tagged(*tags):
            _place_box_callout(canvas, anchor, lines, dc)

    # 仪表位号圈统一延后放置（标注链最末，先于图框家具）：尺寸线/球标
    # 引线/接图虚线都已登记 segments 或 label_boxes，place_label 避让
    # 可见完整标注几何——随件绘制时只看得见文档序在前的线段，圈会叠上
    # 画在其后的阀体；尺寸线与球标引线也不避让已放圈，故须放最后
    for tag_anchor, tag_comp in instrument_tags:
        _draw_instrument_tag(canvas, tag_anchor, tag_comp)

    # MESSAGE 纯标注统一延后放置（标注链最末，仪表圈之后——优先级最低
    # 的纯注释）：尺寸线/球标引线/接图盒/仪表圈都已登记 segments 或
    # label_boxes，place_label 避让可见完整标注几何；引线从 CO-ORDS 锚
    # 点拉到文字盒边，白底垫底盖住线头。
    for note_anchor, note_lines, note_uci in message_notes:
        # 宽度度量按内容选字体（中文黑体），与绘制通道同源
        longest = max(note_lines, key=len)
        _set_font_for(canvas.pdf, longest, _MSG_FONT)
        text_w = max(canvas.pdf.get_string_width(s) for s in note_lines)
        cap = _cap_height_mm(_MSG_FONT)
        line_h = cap + 0.5
        w = text_w + 1.6
        h = len(note_lines) * line_h + 1.0
        # away_from 取锚点正下方虚拟点：自然方向即正上方（图纸惯例），
        # 拥挤时放置器自动换斜向/侧向
        centre = canvas.place_label(note_anchor, w, h,
                                    _v2_add(note_anchor, (0.0, 20.0)),
                                    # 文字盒宽（长注释可逾 20mm），下限必须
                                    # 盖过盒对角半径——否则锚点侧向落在盒
                                    # 内，引线无处可画（圈径小无此问题）
                                    min_leader=math.hypot(w / 2, h / 2) + 1.0,
                                    avoid_geometry=True,
                                    clearance=_CALLOUT_CLEARANCE_MM)
        d = _v2_sub(centre, note_anchor)
        ln = _v2_len(d)
        with canvas.tagged("component", note_uci):
            if ln > 1e-9:
                u = (d[0] / ln, d[1] / ln)
                t_x = (w / 2) / abs(u[0]) if abs(u[0]) > 1e-9 else math.inf
                t_y = (h / 2) / abs(u[1]) if abs(u[1]) > 1e-9 else math.inf
                t_edge = min(t_x, t_y)
                if ln > t_edge:
                    edge = _v2_add(centre, _v2_scale(u, -t_edge))
                    canvas.line(note_anchor, edge, width=0.15)
            with canvas.pdf.local_context():
                canvas.pdf.set_fill_color(255, 255, 255)
                canvas.pdf.polygon([(centre[0] - w / 2, centre[1] - h / 2),
                                    (centre[0] + w / 2, centre[1] - h / 2),
                                    (centre[0] + w / 2, centre[1] + h / 2),
                                    (centre[0] - w / 2, centre[1] + h / 2)],
                                   style="F")
            for i, s in enumerate(note_lines):
                y = centre[1] + (i - (len(note_lines) - 1) / 2) * line_h \
                    + cap / 2
                canvas.text((centre[0], y), s, size=_MSG_FONT)

    # ---- furniture ----------------------------------------------------------
    # 预览模式仍画北向标/注释/NTS 戳（图面内容），只跳过图框/BOM/切割表/标题栏
    # 等图纸家具。
    with canvas.tagged("furniture"):
        _draw_north_arrow(canvas, projector, (draw_region[0] + 8, draw_region[1] + 10))
    # 合并总图管线图例：预览画在图例栏（无框，不进 furniture——GUI 回放
    # 只重画指北针/NTS，图例要作为普通图元随缩放走）；PDF 走下方带框面板
    if options.pipeline_colors and options.preview:
        with canvas.tagged("legend"):
            _draw_pipeline_legend(canvas, options.pipeline_colors,
                                  x=page_w - bom_w + 4, y=border + 6,
                                  w=bom_w - 10, h=page_h - 2 * border - 8,
                                  bordered=False)
    bom_truncated = cut_truncated = False
    cont_pages = 0                  # 函数级初始化：预览跳过家具块也要算总页数
    if not options.preview:
        _draw_border(canvas, page_w, page_h, border)
        if options.show_bom:
            bom_truncated, cut_truncated = _draw_bom_panel(
                canvas, bom_rows, cut_pieces, welds, doc,
                x=page_w - border - bom_w, y=border + 2,
                w=bom_w - 2, h=page_h - 2 * border - title_h - 4,
                show_cut_table=options.show_cut_table,
                bom_ratios=options.bom_col_ratios,
                cut_ratios=options.cut_col_ratios)
        elif options.pipeline_colors:
            # 合并总图：原材料表栏位改画管线图例（带框面板，几何同 BOM 面板）
            _draw_pipeline_legend(canvas, options.pipeline_colors,
                                  x=page_w - border - bom_w, y=border + 2,
                                  w=bom_w - 2, h=page_h - 2 * border - title_h - 4,
                                  bordered=True)
        if bom_truncated or cut_truncated:
            which = " & ".join(name for name, hit in
                               (("BOM", bom_truncated), ("CUT LIST", cut_truncated)) if hit)
            warnings.append(f"{which} truncated on the sheet -- continued on "
                            "the following sheet(s)")
            _draw_overflow_warning(canvas, draw_region, which)
        _draw_title_block(canvas, doc, options, x=border, y=page_h - border - title_h,
                          w=page_w - 2 * border, h=title_h,
                          sheet=(sheet_no, sheet_total) if sheet_total > 1 else None)

        # 材料表满自动续页：图框/标题栏沿用本页 SHEET 号，图面区留白并标明
        # "材料表接上页"，BOM/切割面板从截断处继续画（项号/球标跨页对齐）
        if (bom_truncated or cut_truncated) and options.show_bom:
            bom_h = page_h - 2 * border - title_h - 4
            n_parts = len(_bom_panel_pages(len(bom_rows), len(cut_pieces),
                                           bom_h, options.show_cut_table))
            pdf = canvas.pdf
            for j in range(1, n_parts):
                pdf.add_page()
                _draw_border(canvas, page_w, page_h, border)
                canvas.text(((draw_region[0] + draw_region[2]) / 2,
                             (draw_region[1] + draw_region[3]) / 2),
                            "MATERIAL LIST CONTINUED FROM PREVIOUS SHEET",
                            size=8.0)
                _draw_bom_panel(
                    canvas, bom_rows, cut_pieces, welds, doc,
                    x=page_w - border - bom_w, y=border + 2,
                    w=bom_w - 2, h=bom_h,
                    show_cut_table=options.show_cut_table,
                    bom_ratios=options.bom_col_ratios,
                    cut_ratios=options.cut_col_ratios, part=j)
                _draw_title_block(
                    canvas, doc, options, x=border, y=page_h - border - title_h,
                    w=page_w - 2 * border, h=title_h,
                    sheet=(sheet_no, sheet_total) if sheet_total > 1 else None)
            cont_pages = n_parts - 1

    bom_lines = [
        BomLine(item=str(r["item"]), description=r["description"], nps=r["nps"],
                cls=r["class"], qty=r["qty"], length_in=round(r["length_in"], 3),
                weight=round(r["weight"], 3),
                ucis=";".join(sorted(r["_ucis"])), code=r["code"],
                sheet=f"p{sheet_no}" if sheet_no else "")
        for r in sorted(bom_rows.values(), key=lambda r: _item_sort_key(r["item"]))
    ]

    return RenderResult(
        pdf_path=pdf_path,
        page_width_mm=page_w,
        page_height_mm=page_h,
        welds=weld_positions,
        dimensions=dimensions,
        cut_pieces=cut_pieces,
        bom=bom_lines,
        callouts=callouts,
        continuations=drawn_continuations,
        bom_truncated=bom_truncated,
        cut_truncated=cut_truncated,
        warnings=warnings,
        # 本次调用的物理页数（图面页 1 + BOM 续页）——分页循环逐页调用时
        # sheet_total 是全局总页数，并入 pages 会被 _merge_results 求和成
        # total²（PSV12012 规划 3 页曾报 9 页）
        pages=1 + cont_pages,
    )


# ---------------------------------------------------------------------------
# Spool annotations (hybrid distance-split mode)


def _box_edge_toward(pos: Vec2, target: Vec2, w: float, h: float) -> Vec2:
    """Where the ray pos->target crosses the w x h box centred on pos."""
    d = _v2_sub(target, pos)
    tx = (w / 2) / abs(d[0]) if abs(d[0]) > 1e-9 else float("inf")
    ty = (h / 2) / abs(d[1]) if abs(d[1]) > 1e-9 else float("inf")
    return _v2_add(pos, _v2_scale(d, min(tx, ty, 1.0)))


# The sheet's reading size, in points: set by the fab/spool label (the mark a fabricator
# must read first); dimension values and title-block entries held to the same size.
_SHEET_FONT = 8.0

# Whitespace a spool label must keep from any drawn line, in page mm before spread:
# not intersecting is not enough -- a box that grazes a centreline reads as crowded.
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

_CONT_FONT = 5.2
_CONT_CAP = _cap_height_mm(_CONT_FONT)
_CONT_STUB_MM = 5.5          # how far the run is carried past the hand-off
_CONT_PAD_MM = 1.1           # padding inside the block
_CONT_LINE_MM = 2.6          # line pitch inside the block
_CONT_CLEARANCE_MM = 1.6     # whitespace the block keeps from drawn geometry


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


def _place_box_callout(canvas: _Canvas, anchor: Vec2, lines: list[str],
                       draw_centre: Vec2) -> None:
    """接图/终点坐标盒子盒体共通绘制：place 选位→白底框→文字→引线。

    三处盒体（分图接续/跨管线接点/END-POSITION）原是同款代码；抽出
    供就地路径与主流程延后 flush 共用。max_radius=40 放宽环扫窗：
    这类白底大盒锚在管线端部（常是虚线密集区），默认 19mm 窗内躲不
    开时允许拉长引线到空白处，而不是选"最不坏"的压线位；材料号球
    标等其他标注不走此函数，仍维持默认 19mm 窗贴锚点。
    """
    canvas.pdf.set_font("Helvetica", size=_CONT_FONT)
    text_w = max(canvas.pdf.get_string_width(line) for line in lines)
    w = text_w + 2 * _CONT_PAD_MM
    h = len(lines) * _CONT_LINE_MM + 2 * _CONT_PAD_MM - (_CONT_LINE_MM - _CONT_CAP)
    pos = canvas.place_label(anchor, w, h, draw_centre, min_leader=7.0,
                             avoid_geometry=True, clearance=_CONT_CLEARANCE_MM,
                             max_radius=40.0)

    with canvas.pdf.local_context():
        canvas.pdf.set_fill_color(255, 255, 255)
        canvas.pdf.set_line_width(0.3)
        canvas.pdf.rect(pos[0] - w / 2, pos[1] - h / 2, w, h, style="DF")
    top = pos[1] - h / 2 + _CONT_PAD_MM + _CONT_CAP
    for n, line in enumerate(lines):
        canvas.text((pos[0], top + n * _CONT_LINE_MM), line, size=_CONT_FONT)

    edge = _box_edge_toward(pos, anchor, w, h)
    if _v2_len(_v2_sub(anchor, edge)) > 0.8:
        canvas.line(edge, anchor, width=0.15)


def _draw_continuation(canvas: _Canvas, proj: Projector, cont: Continuation,
                       doc: PcfDocument, options: RenderOptions,
                       draw_centre: Vec2,
                       junction_boxes: list | None = None) -> None:
    """分图接续标记：SEE ISO 管线号/SHT/坐标文字块（仅分图型）。

    断口处不再画箭头/短管——虚线幻影接续线已表达方向与对侧内容。
    junction_boxes 传入时只收集不绘制：盒子延后到全部幻影/示意虚线
    画完后统一 place（评分才看得见它们，见主流程 flush 处注释）。
    """
    at = proj.page(cont.point)
    lines = _cont_callout_lines(doc, cont, options)
    if junction_boxes is not None:
        junction_boxes.append((("cont", cont.reference), at, lines, draw_centre))
        return
    _place_box_callout(canvas, at, lines, draw_centre)


def _declared_end_positions(doc: PcfDocument) -> list[Vec3]:
    """END-POSITION-OPEN/CLOSED 声明的管线终点坐标。

    纯声明驱动：PCF 在哪声明终点，图面就在哪标坐标，不做任何几何
    判断（不查连通、不查是否管段中部）——用户定稿要求。
    """
    return [pt.xyz for comp in doc.all_components()
            if comp.type.upper().startswith("END-POSITION")
            for pt in comp.co_ords]


def _draw_end_position(canvas: _Canvas, proj: Projector, point: Vec3,
                       doc: PcfDocument, options: RenderOptions,
                       draw_centre: Vec2,
                       junction_boxes: list | None = None) -> None:
    """终点坐标标注：白底坐标块 + 引线钉在声明点上，不画接续线。

    junction_boxes 传入时只收集不绘制（同 _draw_continuation）。
    """
    at = proj.page(point)
    lines = _coordinate_lines(point, doc, options)
    if junction_boxes is not None:
        junction_boxes.append(
            (("endpos", _coordinate_text(point, doc, options)),
             at, lines, draw_centre))
        return
    _place_box_callout(canvas, at, lines, draw_centre)


_PHANTOM_STUB_MM = 10.0   # 幻影直管虚线延伸段的图面长度上限
_LINE_TIE_STUB_MM = 6.0   # 跨管线虚线示意短管的图面长度


def _sheet_line_refs(doc: PcfDocument) -> set[str]:
    """本图所有管线号（PIPELINE-REFERENCE 属性）。"""
    return {p.reference.strip() for p in doc.pipelines
            if p.reference and p.reference.strip()}


def _junction_kind(doc: PcfDocument, cont: Continuation,
                   options: RenderOptions) -> str:
    """接点类型："split"=同管线分图断点（画幻影件），"line"=跨管线接点。

    两侧图纸共享任一管线号 → 分图幻影；否则是两条独立管线的对接 →
    画虚线短管 + SEE ISO 对方线号文字。未解析（对侧图不在渲染集）时
    用 PCF 自己声明的引用判断：引用里的线号不等于本图管线号 → 跨管线。
    """
    own = _sheet_line_refs(doc)
    if cont.sheet_tag is not None:
        return "split"    # 人工合成的页间断点，无需查邻图
    if cont.resolved:
        for name in cont.sheets:
            ndoc = (options.neighbour_docs or {}).get(name)
            if ndoc is None:
                continue
            if own & _sheet_line_refs(ndoc):
                return "split"
        return "line"
    nos = _cont_ref_nos(cont.reference)
    if nos and not (own & set(nos)):
        return "line"
    if not nos:
        return "line"    # 什么都不接 → 标注退化为只有坐标
    return "split"


def _sheet_tag(name: str) -> str:
    """邻图图名里的页号（SHT n）；取不到就退回图名本身。

    本工具的分图文件命名是 <母图>_SHT_<n> / <母图>_SPL_<值>
    （见 project.SHEET_RE / KEY_SHEET_RE），页号直接从图名提取。
    """
    m = re.search(r"[_\s-]SHT[_\s-]?(\d+)$", name, re.IGNORECASE)
    if m:
        return f"SHT {int(m.group(1))}"
    m = re.search(r"_SPL_(.+)$", name, re.IGNORECASE)
    if m:
        return f"SHT {m.group(1)}"
    return name


def _declared_ref_lines(ref: str) -> list[str]:
    """声明的 CONNECTION-REFERENCE 逐字成行：$ = 注释框内换行。

    ISOGEN 里 ``$`` 是打印字段内的换行符，所以 ``2105\\21053000$
    2105-BR3S-31051`` 在注释框里就是两行（每行按惯例去掉路径前缀）。
    同点重复声明以 ``" / "`` 合并时逐条展开，各占自己的行。
    """
    out: list[str] = []
    for part in ref.split(" / "):
        out.extend(reference_names(part))
    return out


def _cont_callout_lines(doc: PcfDocument, cont: Continuation,
                        options: RenderOptions) -> list[str]:
    """接点标注文字（图面规范）：

    SEE ISO 块逐字来自 PCF 声明（首行冠 SEE ISO，$ 起的段各占一行）；
    分图型再补 "SHT n" 页号行（页号按渲染实际情况取自图名）；末尾是
    声明 CO-ORDS 的坐标行。声明为空时退化为只有坐标。
    """
    coords = _coordinate_lines(cont.point, doc, options)
    names = _declared_ref_lines(cont.reference)
    lines = [f"SEE ISO {names[0]}", *names[1:]] if names else []
    if _junction_kind(doc, cont, options) == "split":
        if cont.sheet_tag is not None:
            tags = [cont.sheet_tag]
        else:
            tags = [_sheet_tag(n) for n in cont.sheets]
        if tags:
            tag_line = " / ".join(tags)
            # 无线号引用（跨格组件接续）时页号行冠 SEE ISO，与声明型同风格
            lines.append(tag_line) if lines else lines.append(
                f"SEE ISO {tag_line}")
    if not lines:
        return list(coords)    # 不接任何东西 → 只写坐标
    return [*lines, *coords]


def _neighbour_mates(doc: PcfDocument, cont: Continuation,
                     options: RenderOptions) -> list[Component]:
    """邻图在接点上的紧邻零件（分图幻影件的素材，每图至多一两件）。"""
    tol = geometry.model_tolerance(doc) * 4
    # 本图 CONTINUATION 副本（导出器双写的对侧边界件）：已按虚线画出，
    # 同 UCI 的邻图零件不再重复画幻影
    local_copies = {c.uci for c in doc.real_components()
                    if c.is_continuation_copy() and c.uci}
    out: list[Component] = []
    seen: set[int] = set()
    for name in cont.sheets:
        ndoc = (options.neighbour_docs or {}).get(name)
        if ndoc is None:
            continue
        ncomps = ndoc.real_components()
        for idx in geometry.components_at_point(ncomps, cont.point, tol):
            comp = ncomps[idx]
            if comp.uci and comp.uci in local_copies:
                continue
            if id(ncomps[idx]) not in seen:
                seen.add(id(ncomps[idx]))
                out.append(ncomps[idx])
    return out


def _phantom_points(doc: PcfDocument, options: RenderOptions) -> list[Vec3]:
    """需要纳入本图投影范围的幻影件关键点（只统计分图型接点）。

    跨管线接点的对方几何一律不画，其坐标也不进投影范围。"""
    pts: list[Vec3] = []
    for cont in options.continuations:
        if not cont.label or not cont.resolved:
            continue
        if _junction_kind(doc, cont, options) != "split":
            continue
        for comp in _neighbour_mates(doc, cont, options):
            pts.extend(p.xyz for p in comp.all_points())
    return pts


def _draw_phantom_mate(canvas: _Canvas, proj: Projector, doc: PcfDocument,
                       cont: Continuation, options: RenderOptions) -> None:
    """分图幻影件：把邻图断点对侧的紧邻零件按虚线画进本图。

    直管 → 虚线延伸段；管件 → SKEY 符号虚线（幻影）；焊点 → 虚线小圆。
    纯画面元素：不进 BOM/切割清单、不注册避让集合、不产生气球/焊号。
    """
    at3 = cont.point
    at = proj.page(at3)
    base_raw = proj.raw(at3)
    # 幻影映射锚定断点：远端点不走 offset_nearest 回退（可能锚到世界
    # 最近但方向错误的点，把 raw 差量画歪——BR3R-30001 立管切点案例）；
    # σ 取断点→inboard 的页距/raw距局部压缩比，幻影按打包尺度贴断点展开。
    sigma = proj.scale
    if cont.inboard is not None:
        pg = proj.page(cont.inboard)
        pg_l = _v2_len(_v2_sub(pg, at))
        raw_l = _v2_len(_v2_sub(proj.raw(cont.inboard), base_raw))
        if pg_l > 1e-6 and raw_l > 1e-12:
            sigma = pg_l / raw_l

    def pmap(w: Vec3) -> Vec2:
        if w in proj.point_offsets:
            return proj.page(w)
        r = proj.raw(w)
        return (at[0] + (r[0] - base_raw[0]) * sigma,
                at[1] + (r[1] - base_raw[1]) * sigma)

    for comp in _neighbour_mates(doc, cont, options):
        cls = classify(comp.type, comp.skey)
        if cls in ("BOLT", "GASKET", "SUPPORT", "MESSAGE"):
            continue
        eps = comp.end_points
        if cls == "PIPE" and len(eps) >= 2:
            # 直管虚线延伸段：沿对方直管走向画示意（图面长度封顶），
            # 与本图断点处的实线端头相接
            near = 0 if (geometry.dist(eps[0].xyz, at3)
                         <= geometry.dist(eps[-1].xyz, at3)) else -1
            far = eps[1] if near == 0 else eps[-2]
            pa = pmap(eps[near].xyz)
            pb = pmap(far.xyz)
            d = _v2_sub(pb, pa)
            ln = _v2_len(d)
            if ln > 1e-6:
                end = _v2_add(at, _v2_scale(d, min(ln, _PHANTOM_STUB_MM) / ln))
                canvas.dashed(at, end, width=0.35)
            continue
        if cls == "WELD" or comp.type.upper().startswith("WELD"):
            # 幻影焊点：虚线小圆（ISOGEN 幻影焊缝画法）
            canvas.pdf.set_line_width(0.25)
            with canvas.pdf.local_context():
                canvas.pdf.set_dash_pattern(dash=0.9, gap=0.7)
                canvas.pdf.ellipse(at[0] - 0.7, at[1] - 0.7, 1.4, 1.4, style="D")
            continue
        if len(eps) >= 2:
            # 幻影管件：SKEY 符号虚线，接缝侧端面对齐断点（法兰等符号按
            # 真实朝向落在幻影位置）。示意模式符号按自然长度从 START 锚
            # 伸出，σ 压缩端距小于自然长度时符号会画过断点压到接缝内侧
            # （BR3S-30001 SHT2 接缝变径管大端贴缝）——接缝侧是收笔端时
            # 改锚收笔点，符号主体退到断点外侧。
            near_last = (geometry.dist(eps[-1].xyz, at3)
                         < geometry.dist(eps[0].xyz, at3))
            e0 = pmap(eps[0].xyz)
            e1 = pmap(eps[-1].xyz)
            u = _v2_norm(_v2_sub(e1, e0))
            if u == (0.0, 0.0):
                continue
            run3 = tuple(eps[-1].xyz[i] - eps[0].xyz[i] for i in range(3))
            # 与实线 SKEY 符号/设备管口幻影同族：端面沿垂直于管轴的世界横
            # 轴投影（等轴测 30° 斜向族）。_iso_cross_dir 的竖直面杠语义是
            # 法兰标注杠专用——幻影符号用它会把端面画到与断点对侧实线法兰
            # 不同的 iso 平面（2105-DWC-31103 分页断点法兰幻影歪斜）。
            across = _across_v(proj, run3, at3, u) or _v2_perp(u)
            if _draw_symbol_2pt(canvas, comp.skey, e0, e1, proj=proj,
                                run3=run3, wp=at3, across=across,
                                proportional=proj.proportional,
                                width=0.3, dashed=True,
                                anchor_exit=near_last):
                continue
            # ASC 库缺符号时的手写虚线回退：弯头画两腿折线，三通/支管台
            # 画主管加支管腿，其余退化为两端虚线
            if cls == "ELBOW" and comp.centre_points:
                # 与三通同款恒定腿长：pmap σ 缩放真实几何会随断点压缩比漂移
                # （虚线弯头忽大忽小）。corner 锚断点外侧一腿长，朝断点腿
                # 精确落 at，出口腿保持真实投影方向、长度恒定。
                leg = _SCHEMATIC_LEG_MM * getattr(proj, "schematic_scale", 1.0)
                raw_c = pmap(comp.centre_points[0].xyz)
                ref = _v2_sub(raw_c, at)
                ln = _v2_len(ref)
                u_out = _v2_scale(ref, 1.0 / ln) if ln > 1e-9 else u
                corner = _v2_add(at, _v2_scale(u_out, leg))
                canvas.dashed(corner, at, width=0.3)
                far = (e0 if _v2_len(_v2_sub(e1, raw_c)) > _v2_len(_v2_sub(e0, raw_c))
                       else e1)
                d = _v2_sub(far, raw_c)
                bl = _v2_len(d)
                v = _v2_scale(d, 1.0 / bl) if bl > 1e-9 else (-u_out[1], u_out[0])
                canvas.dashed(corner, _v2_add(corner, _v2_scale(v, leg)),
                              width=0.3)
            elif cls in ("TEE", "OLET") and comp.centre_points:
                # 与实线同款自然腿长（恒定示意尺寸）：原回退直接画 σ 缩
                # 放真实几何，断点两侧压缩比 0.003~1.0 时虚线三通从不足
                # 1mm 漂到接近真实尺寸（TE** 库缺符号，幻影三通全走此回
                # 退）。中心锚在断点外侧一腿长处（EXIT 对齐断点，同变径
                # 管 anchor_exit 约定），腿不压接缝内侧实线。
                leg = _SCHEMATIC_LEG_MM * getattr(proj, "schematic_scale", 1.0)
                raw_c = pmap(comp.centre_points[0].xyz)
                ref = _v2_sub(raw_c, at)
                ln = _v2_len(ref)
                u_out = _v2_scale(ref, 1.0 / ln) if ln > 1e-9 else u
                centre = _v2_add(at, _v2_scale(u_out, leg))
                canvas.dashed(centre, at, width=0.3)
                canvas.dashed(centre,
                              _v2_add(centre, _v2_scale(u_out, leg)),
                              width=0.3)
                for bp in (*comp.branch1_points, *comp.branch2_points):
                    d = _v2_sub(pmap(bp.xyz), raw_c)
                    bl = _v2_len(d)
                    v = (_v2_scale(d, 1.0 / bl) if bl > 1e-9
                         else (-u_out[1], u_out[0]))
                    canvas.dashed(centre,
                                  _v2_add(centre, _v2_scale(v, leg)),
                                  width=0.3)
            else:
                canvas.dashed(e0, e1, width=0.3)


def _junction_out_dir(doc: PcfDocument, cont: Continuation,
                      proj: Projector, draw_centre: Vec2) -> Vec2:
    """跨管线虚线短管的延伸方向（图面向量，从接点指向外侧）。

    优先 inboard→接点；两者重合时（接点常落在场焊的两重合端点上）
    改用本图紧邻零件的本体点→接点方向（OLET 取支管腿、直管/弯头取
    远端→接点）；再退化才退回图心方向。
    """
    at = proj.page(cont.point)
    if cont.inboard is not None and geometry.dist(cont.inboard,
                                                  cont.point) > 1e-9:
        v = _v2_norm(_v2_sub(at, proj.page(cont.inboard)))
        if v != (0.0, 0.0):
            return v
    tol = geometry.model_tolerance(doc) * 4
    lcomps = doc.real_components()
    best: tuple[float, Vec3] | None = None
    for idx in geometry.components_at_point(lcomps, cont.point, tol):
        comp = lcomps[idx]
        body: Vec3 | None = None
        if comp.centre_points:
            body = comp.centre_points[0].xyz
        elif comp.branch1_points:
            body = comp.branch1_points[0].xyz
        elif len(comp.end_points) >= 2:
            near = min(comp.end_points,
                       key=lambda p: geometry.dist(p.xyz, cont.point))
            if geometry.dist(near.xyz, cont.point) > tol:
                body = near.xyz
        if body is None or geometry.dist(body, cont.point) <= tol:
            continue
        d = geometry.dist(body, cont.point)
        if best is None or d < best[0]:
            best = (d, body)
    if best is not None:
        v = _v2_norm(_v2_sub(at, proj.page(best[1])))
        if v != (0.0, 0.0):
            return v
    return _v2_norm(_v2_sub(at, draw_centre)) or (0.7071, -0.7071)


def _cont_ref_nos(ref: str) -> list[str]:
    """接点声明引用里的对方线号（引用串可能以 ' / ' 连接多条）。"""
    out: list[str] = []
    for part in ref.split(" / "):
        names = reference_names(part)
        if names:
            out.append(names[-1])
    return out


def _tie_in_geometry_present(doc: PcfDocument, cont: Continuation) -> bool:
    """跨管线接点上是否已有"延续示意"几何，接续短管可省。

    双写边界段（CONTINUATION 副本，已按虚线画出）或本图支管台/三通
    本身就说明"线从这里接出去"，再画示意短管就重复了。管端对管端的
    真对接（接点上只有管端/焊缝）没有这种示意，短管照画。匹配用
    all_points：支管台的接图点常是其 CENTRE-POINT（主管中心线），
    不在 connection_points 里。
    """
    tol = geometry.model_tolerance(doc) * 4
    for comp in doc.real_components():
        cls = classify(comp.type, comp.skey)
        if cls in ("WELD", "BOLT", "GASKET", "SUPPORT", "MESSAGE"):
            continue
        if not (comp.is_continuation_copy() or cls in ("OLET", "TEE", "CROSS")):
            continue
        if any(geometry.dist(p.xyz, cont.point) <= tol
               for p in comp.all_points()):
            return True
    return False


def _draw_line_tie_in(canvas: _Canvas, proj: Projector, cont: Continuation,
                      doc: PcfDocument, options: RenderOptions,
                      draw_centre: Vec2,
                      junction_boxes: list | None = None) -> None:
    """跨管线延续：接点画虚线示意短管 + SEE ISO 对方线号文字。

    两条管线数据独立，对方管件一律不画——虚线沿本图管线在接点的
    逼近方向（inboard→接点，重合时用紧邻零件本体方向）延长，
    示意"线在那边继续"。接点上已有延续示意（双写副本/支管台/三通）
    时省略短管，文字块直接锚在接点，避免与边界几何重复。
    虚线短管就地先画；盒体 junction_boxes 传入时只收集不绘制（同
    _draw_continuation，anchor 用短管端 tip）。"""
    at = proj.page(cont.point)
    if _tie_in_geometry_present(doc, cont):
        tip = at
    else:
        out = _junction_out_dir(doc, cont, proj, draw_centre)
        tip = _v2_add(at, _v2_scale(out, _LINE_TIE_STUB_MM))
        canvas.dashed(at, tip, width=0.35)

    lines = _cont_callout_lines(doc, cont, options)
    if junction_boxes is not None:
        junction_boxes.append((("cont", cont.reference), tip, lines, draw_centre))
        return
    _place_box_callout(canvas, tip, lines, draw_centre)


# ---------------------------------------------------------------------------
# Component symbols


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
    from .asc_symbols import find_symbol_full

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


def _natural_run_length(skey: str | None) -> float | None:
    """符号等比自然图面长度（|收笔点X| × 4.5 / 符号Y跨度）。

    与 _draw_symbol_2pt 的等比制同源：符号沿管轴不变形，长度恒为
    自然长度。无符号或几何退化（无收笔点/零高度）返回 None。
    """
    try:
        from .asc_symbols import find_symbol_full
        found = find_symbol_full(skey or "")
    except Exception:
        return None
    if not found:
        return None
    sym, _orient, stop = found
    if not stop or abs(stop[0]) <= 1e-9:
        return None
    ys = [c for seg in sym for c in (seg[1], seg[3])]
    perp = (max(ys) - min(ys)) if ys else 0.0
    if perp <= 1e-9:
        return None
    return abs(stop[0]) * 4.5 / perp


def _chain_pipe_len(world_len: float, scale: float = 1.0) -> float:
    """链式布局的直管图面长度档位（真实长度单调分档，保长短关系）。
    
    基准档位 ×1.5（管线拉长腾出注释空间，固定倍数不做自适应填满）。
    ``scale`` 是管线自适应因子：首轮 1.0，超幅时按缩放比重摆。
    """
    if world_len < 500.0:
        b = 12.0
    elif world_len < 1500.0:
        b = 22.5
    elif world_len < 4000.0:
        b = 36.0
    else:
        b = 51.0
    return max(6.0, b * scale)


_chain_debug: list[str] = []   # 链式布局调试日志（临时，验证后删）
_chain_qa: list[str] = []      # 闭环 QA：事件世界坐标/残差 + 歪管扫描（补偿基线用）


def _chain_layout(proj: "Projector", doc: PcfDocument,
                  comps: list[tuple[Component, str | None]],
                  draw_region: tuple,
                  pipe_scale: float = 1.0,
                  rigid_symbols: bool = True,
                  fit: bool = True,
                  collect: dict | None = None,
                  ) -> tuple[dict[Vec3, Vec2], str | None, float] | None:
    """搭积木链式布局（示意模式专用）：位置由拓扑走链决定。

    管件固定尺寸（符号自然长度；弯头/三通腿 _SCHEMATIC_LEG_MM）、
    直管按真实长度单调分档，逐件拼接：上一件出口面 = 下一件入口面，
    永不断开；每段方向 = 该管段世界轴向的无 warp 投影（轴测 30° 族），
    弯头按模型转角转。坐标不参与图面定位，只提供方向；尺寸/坐标文字
    仍取模型真值。多连通组竖排打包；整体超幅时等比缩放并返回警告。

    fit=False（NTS 固定 1:1 测量遍）：不缩放、不居中、不警告——打包后
    内容平移到原点，缩放由分页装箱接管。collect 给定时回填打包测量
    数据：pos（打包后绝对图面位表，不含 free_drop）。

    返回 (全点图面平移表, 警告|None)；与 point_offsets 通道一致。
    失败返回 None，调用方回退 warp 布局。
    """
    from collections import deque

    _chain_debug.clear()     # 批量渲染多图时不累积（防内存无限增长）
    real = [c for c, _r in comps]
    if len(real) < 2:
        return None
    tol = geometry.model_tolerance(doc)
    graph = geometry.ConnectivityGraph(real, tol)
    _plan_rider_support(real, tol)

    def _page(p: Vec3) -> Vec2:
        return proj.page(p, apply_offset=False)

    def _pdir(a: Vec3, b: Vec3) -> Vec2 | None:
        d = _v2_sub(_page(b), _page(a))
        n = _v2_len(d)
        return (d[0] / n, d[1] / n) if n > 1e-9 else None

    def _sym_dir(a: Vec3, b: Vec3) -> Vec2 | None:
        # 直通符号件（阀/法兰/变径…）走向取主轴投影：偏心变径两端点带垂直偏心量，
        # 直接投影弦线会画歪符号；主轴占比 <90% 是真斜管（45° 平面走向），保留弦线。
        w = (b[0] - a[0], b[1] - a[1], b[2] - a[2])
        ln = math.sqrt(w[0] * w[0] + w[1] * w[1] + w[2] * w[2])
        if ln <= 1e-9:
            return None
        k = max(range(3), key=lambda i: abs(w[i]))
        if abs(w[k]) / ln < 0.9:
            return _pdir(a, b)
        b2 = list(a)
        b2[k] += w[k]
        return _pdir(a, (b2[0], b2[1], b2[2]))

    def _needs_axis_snap(c: Component) -> bool:
        # 主轴吸附的受益者只有端点带径向偏心的件（偏心变径）：弦线含偏心
        # 歪斜才需要摆回主轴。其余双端件（阀/法兰/仪表/同心变径）EP 与管
        # 严格共线、弦线即真方向，默认走弦线——旧版按 0.9 占比对全体吸附
        # 误伤真斜管件（WT-39005 法兰 0.94、TRIM-R1202 镜像仪表 0.913、
        # TPT-15002 球阀 0.917 三案实锤，原 FLANGE/GASKET/VALVE/直通仪
        # 表的逐件豁免名单由此整体废除）。
        return reducer_is_eccentric(c.type, c.skey)

    def _cps(c: Component) -> list[Vec3]:
        pts = [p.xyz for p in c.connection_points()]
        # OLET/TEE-STUB 的主管贴附点存在 CENTRE-POINT（connection_points 不收）：
        # 不收进来走链走不过主管——支管台两侧管子各成一组，后到直管横跨间隙。
        if classify(c.type, c.skey) == "OLET":
            pts += [p.xyz for p in c.centre_points]
        return pts

    # 垫片两端点隔开的"共点"是假共点：垫片厚小于整图连接容差 tol，BFS 会跨过垫片
    # 致符号绘制与布局错位、垫片缝被吃掉——真实走链必须穿过垫片，不能跳过。
    gasket_ends: list[tuple[Vec3, Vec3]] = []
    for c in real:
        if classify(c.type, c.skey) == "GASKET":
            eps = [p.xyz for p in c.end_points]
            if len(eps) >= 2:
                gasket_ends.append((eps[0], eps[1]))

    def _across_gasket(a: Vec3, b: Vec3) -> bool:
        for ga, gb in gasket_ends:
            if (geometry.dist(a, ga) <= 1e-6
                    and geometry.dist(b, gb) <= 1e-6) or (
                    geometry.dist(a, gb) <= 1e-6
                    and geometry.dist(b, ga) <= 1e-6):
                return True
        return False

    # 邻接边 + 共享点（双向都要建：BFS 从任一侧都能走过去，否则图被
    # 砍成单向、走不到的组件会被当成独立组另摆——接头脱开的根因）
    edges: dict[int, list[tuple[int, Vec3]]] = {}
    for i, ci in enumerate(real):
        pts_i = _cps(ci)
        for j in graph.adjacency.get(i, ()):
            if any(k == j for k, _s in edges.get(i, ())):
                continue
            for cp in pts_i:
                if any(geometry.dist(cp, q) <= tol
                       and not _across_gasket(cp, q) for q in _cps(real[j])):
                    edges.setdefault(i, []).append((j, cp))
                    break

    pos: dict[Vec3, Vec2] = {}
    placed: set[int] = set()
    # 摆放谱系：parent[点] = (摆放时依托的上游点, 摆件索引)；children 反查。
    # 环路闭合修正要靠它从闭合点回溯到分叉点、并级联搬移侧枝。
    parent: dict[Vec3, tuple[Vec3, int]] = {}
    children: dict[Vec3, list[Vec3]] = {}
    # 待修闭合：(已占用点, 锚点, 锚点→应有位置的偏移)。直管闭环不修——
    # 直管本就是弹性件，横跨现状间隙即设计行为。
    closures: list[tuple[Vec3, Vec3, Vec2]] = []

    def _write(idx: int, pt: Vec3, where: Vec2, from_pt: Vec3) -> bool:
        """写入摆放点并登记谱系；已占用则不动（闭环守卫）。"""
        if pt in pos:
            return False
        pos[pt] = where
        parent[pt] = (from_pt, idx)
        children.setdefault(from_pt, []).append(pt)
        return True

    def _place_tap_points(idx: int, comp: Component) -> None:
        """主体骑点写位：END-POINT 之外的 CO-ORDS（嵌套 TAP-CONNECTION 导出）。

        嵌套在管件记录里的 TAP-CONNECTION 把骑点坐标落进宿主的 CO-ORDS，
        不在 END-POINT 里——图与摆位都不认识，挂在骑点上的分支组（焊点+
        管线+MESSAGE）锚不到宿主、整组脱开另起原点（1000-HOR-10012 实
        锤）。摆件后把骑点按世界投影分数插值到本体段（两端点已写 pos），
        分支组经 anchor0 跨组共点锚接续摆并并入宿主包盒。常规件 CO-ORDS
        为空；无 END-POINT 的伪组件 CO-ORDS 即接点（回退收进
        connection_points，与端点重合被滤掉），均不受影响。
        """
        conn = [p.xyz for p in comp.connection_points()]
        taps = [p.xyz for p in comp.co_ords
                if all(geometry.dist(p.xyz, q) > tol for q in conn)]
        if not taps:
            return
        keys = [q for q in (p.xyz for p in (*comp.connection_points(),
                                            *comp.centre_points))
                if q in pos]
        for tp in taps:
            if tp in pos or len(keys) < 2:
                continue
            best = None      # (垂距, 段端a, 段端b, 投影分数)
            for ia, a in enumerate(keys):
                for b in keys[ia + 1:]:
                    lab = geometry.dist(a, b)
                    if lab < 1e-6:
                        continue
                    w = (tp[0] - a[0], tp[1] - a[1], tp[2] - a[2])
                    t = (w[0] * (b[0] - a[0]) + w[1] * (b[1] - a[1])
                         + w[2] * (b[2] - a[2])) / (lab * lab)
                    if not 0.0 <= t <= 1.0:
                        continue      # 端外点不骑在段上
                    foot = (a[0] + (b[0] - a[0]) * t,
                            a[1] + (b[1] - a[1]) * t,
                            a[2] + (b[2] - a[2]) * t)
                    perp = geometry.dist(tp, foot)
                    if perp <= tol and (best is None or perp < best[0]):
                        best = (perp, a, b, t)
            if best is not None:
                _perp, a, b, t = best
                ip = (pos[a][0] + (pos[b][0] - pos[a][0]) * t,
                      pos[a][1] + (pos[b][1] - pos[a][1]) * t)
                _write(idx, tp, ip, a)

    def _place(idx: int, comp: Component, s: Vec3, p_in: Vec2, din: Vec2,
               frontier: list[tuple[Vec3, Vec2]]) -> None:
        """从入口点 s（图面位置 p_in、来向 din）摆放一个管件。

        把其余连接点/中心点写入 pos，并把 (出口点, 出口方向) 追加进
        frontier 供 BFS 继续走邻件。目标点已被摆放（环路闭合）时：
        刚性件（弯头/三通/符号/点件）登记闭合修正，直管直接横跨。
        """
        cls = classify(comp.type, comp.skey)
        # 短法兰/垫片的长度可能小于整图连接容差：不能用 tol 把另一端滤成
        # “同点”，否则焊端进入后配合面消失，走链还会越过中间法兰。
        point_tol = 1e-6 if cls in ("FLANGE", "GASKET") else tol
        others = [c for c in _cps(comp) if geometry.dist(c, s) > point_tol]
        if cls == "PIPE" and not others:
            # 短管拯救：两端距在 tol 内的短管也要占住图面档位长度，否则远端被吸回
            # 近端画成零长度；只写占位不延伸 frontier——短管不做走链通道（防闭合差连锁）。
            exact = [c for c in _cps(comp) if geometry.dist(c, s) > 1e-6]
            if exact:
                far = max(exact, key=lambda c: geometry.dist(s, c))
                d = _pdir(s, far) or din
                # 骑管撑长计入需求长度（用户定稿：撑长目的就是占真实链长，
                # 分页测量遍同样计入——放不下就随正常装箱拆页）
                _write(idx, far, _v2_add(p_in, _v2_scale(
                    d, _chain_pipe_len(geometry.dist(s, far), pipe_scale)
                    + _RIDER_EXTRA.get(id(comp), 0.0))), s)
            return
        if cls == "PIPE" and others:
            far = max(others, key=lambda c: geometry.dist(s, c))
            d = _pdir(s, far) or din
            req = _v2_add(p_in, _v2_scale(
                d, _chain_pipe_len(geometry.dist(s, far), pipe_scale)
                + _RIDER_EXTRA.get(id(comp), 0.0)))
            if _write(idx, far, req, s):
                frontier.append((far, d))
            else:
                gapv = _v2_sub(req, pos[far])
                along = gapv[0] * d[0] + gapv[1] * d[1]
                perp_v = _v2_sub(gapv, _v2_scale(d, along))
                perp = _v2_len(perp_v)
                _chain_debug.append(
                    f"PIPE chord: idx={idx} req={req} occ={pos[far]} "
                    f"owner={parent.get(far)}")
                if perp > 2.0:
                    # 横向错位超阈：两端点分属两条链、写入位置横向脱开，
                    # 直接横跨会把本该沿 d 的直管画成斜线。登记闭环把
                    # far 侧拉回 d 轴线；轴向差仍是直管弹性，保持横跨。
                    closures.append((far, s, _v2_add(
                        perp_v, _v2_sub(pos[far], pos[s]))))
                    _chain_qa.append(
                        f"QA chord fix: far={far} frm={s} perp={perp:.2f}")
                elif (pos[far][0] - pos[s][0]) * d[0] \
                        + (pos[far][1] - pos[s][1]) * d[1] < 2.0:
                    # 对接位过近/反向：相向两链走过头，far 的占用位落在
                    # 入口 s 的反向侧（或不足最小可画跨距）。管长恒正无
                    # 法表达负跨距，横跨画线必然反向、插进对侧符号里
                    # （HOS-12004 旁路管 52 插进阀门实锤）。按全量 gapv
                    # 登记闭环，补偿链把 far 侧支链拉回正向对接位；正向
                    # 远距 gap 才是直管弹性，保持横跨不修。
                    closures.append((far, s, _v2_sub(req, pos[s])))
                    _chain_qa.append(
                        f"QA chord overlap: far={far} frm={s} "
                        f"gap={_v2_len(gapv):.2f}")
                else:
                    _chain_qa.append(
                        f"QA chord: far={far} frm={s} "
                        f"gap={_v2_len(gapv):.2f}")
        elif cls == "ELBOW" and others:
            corner = _v2_add(p_in, _v2_scale(din, _SCHEMATIC_LEG_MM))
            far = others[0]
            # 出口腿方向 = 中心→出口的世界轴投影；用 s→far 弦线会把 90°
            # 弯头画成 30°/72° 等错误转角（弦线是两腿对角线）
            c3 = comp.centre_points[0].xyz if comp.centre_points else s
            d = _pdir(c3, far) or _pdir(s, far) or din
            anchor = c3
            if comp.centre_points:
                if not _write(idx, c3, corner, s):
                    _chain_debug.append(
                        f"ELBOW centre occupied: idx={idx} "
                        f"existing={pos[c3]} corner={corner}")
            req = _v2_add(corner, _v2_scale(d, _SCHEMATIC_LEG_MM))
            if _write(idx, far, req, anchor):
                frontier.append((far, d))
            else:
                closures.append((far, anchor, _v2_sub(req, pos[anchor])))
                _chain_debug.append(
                    f"ELBOW closure: idx={idx} err={_v2_sub(req, pos[far])}")
            _chain_debug.append(
                f"ELBOW placed: idx={idx} "
                f"leg0={_v2_len(_v2_sub(pos[c3], pos[s])):.2f} "
                f"leg1={_v2_len(_v2_sub(pos[far], pos[c3])):.2f} "
                f"far_owner={parent.get(far)}")
        elif cls == "TEE":
            centre = _v2_add(p_in, _v2_scale(din, _SCHEMATIC_LEG_MM))
            c3 = (comp.centre_points[0].xyz if comp.centre_points else s)
            if comp.centre_points:
                _write(idx, c3, centre, s)
            for c in others:
                d = _pdir(c3, c) or _pdir(s, c) or din
                req = _v2_add(centre, _v2_scale(d, _SCHEMATIC_LEG_MM))
                if _write(idx, c, req, c3):
                    frontier.append((c, d))
                else:
                    closures.append((c, c3, _v2_sub(req, pos[c3])))
        elif cls == "SUPPORT":
            # 管架占一档链长（示意模式撑开直管给符号腾位，防压邻件/放不下；
            # 比例投影不经链式布局）。远端沿来向摆出空档，链从空档远端继续；
            # 已落位（环闭合）则注册闭合量刚性拉齐。
            if not others:
                return
            far = max(others, key=lambda c: geometry.dist(s, c))
            d = din if _v2_len(din) > 1e-6 else (_pdir(s, far) or din)
            req = _v2_add(p_in, _v2_scale(d, _SUPPORT_CHAIN_MM))
            if _write(idx, far, req, s):
                frontier.append((far, d))
            else:
                closures.append((far, s, _v2_sub(req, p_in)))
            for c in others:
                if c is not far and not _write(idx, c, p_in, s) and \
                        _v2_len(_v2_sub(pos[c], p_in)) > 0.4:
                    closures.append((c, s, (0.0, 0.0)))
        elif cls in ("WELD", "BOLT", "MESSAGE"):
            # 点件：直通，其余接点吸附在同一位置
            for c in others:
                if not _write(idx, c, p_in, s) and \
                        _v2_len(_v2_sub(pos[c], p_in)) > 0.4:
                    closures.append((c, s, (0.0, 0.0)))
            if others:
                frontier.append((others[0], din))
        elif cls == "CAP":
            for c in others:
                _write(idx, c, p_in, s)
        else:
            # 双端符号件（阀/法兰/变径/短接/仪表…）：固定自然长度直通，多余接点按
            # 腿长展开；垫片不画符号但占住一小段图面长度，否则法兰面与阀面贴死。
            natural = _natural_run_length(comp.skey)
            if natural is None:
                natural = 1.0 if cls == "GASKET" else 6.0
            if not others:
                return
            far = max(others, key=lambda c: geometry.dist(s, c))
            if _needs_axis_snap(comp):
                # 偏心变径：弦线含偏心歪斜，吸附摆回主轴（真斜管占比 <0.9
                # 时 _sym_dir 自身也走弦线）
                d = _sym_dir(s, far) or din
            else:
                # 其余双端件：EP 与管共线，弦线即真方向（斜向/镜像保留）
                d = _pdir(s, far) or din
            req = _v2_add(p_in, _v2_scale(d, natural))
            if _write(idx, far, req, s):
                if comp.centre_points:
                    _write(idx, comp.centre_points[0].xyz,
                           _v2_mid(p_in, pos[far]), s)
                frontier.append((far, d))
            else:
                closures.append((far, s, _v2_sub(req, p_in)))
            for c in others:
                if c is far:
                    continue
                dc = _pdir(s, c) or din
                req = _v2_add(p_in, _v2_scale(dc, _SCHEMATIC_LEG_MM))
                if not _write(idx, c, req, s):
                    closures.append((c, s, _v2_sub(req, p_in)))

    def _anc(p: Vec3) -> list[Vec3]:
        """p 的祖先链（含 p），沿 parent 回到组根。"""
        chain = [p]
        while p in parent:
            p = parent[p][0]
            chain.append(p)
        return chain

    def _shift_subtree(root: Vec3, delta: Vec2, skip: set[Vec3]) -> None:
        """root 子树整体平移 delta（刚性跟随，保持内部几何）。"""
        stack = [root]
        while stack:
            q = stack.pop()
            if q in skip:
                continue
            skip.add(q)
            pos[q] = _v2_add(pos[q], delta)
            stack.extend(children.get(q, ()))

    def _absorb_closures() -> None:
        """多级补偿链消化环路闭合差。

        ① 闭合臂（q→分叉点）贪心伸缩各段吃 err：直管延长优先（容量
        最大），弯头/三通腿当短管（±腿长），其余符号 1/4 段长微调——
        符号本体恒等比不变形，只挪占位；② 闭合臂吃不满时锚臂反向
        伸缩（把 anchor 侧挪向 q）；③ 仍不满则整组平移兜底（box-shift，
        平移较小侧并合并包盒）；④ 两侧都无包盒时平移闭合点子树。
        先算后动：吃不满不落盘，天然无需回滚；分叉点两臂都不动，
        两臂互不牵扯。
        """
        for q, anchor, off in closures:
            req = _v2_add(pos[anchor], off)
            err = _v2_sub(req, pos[q])
            if _v2_len(err) < 0.4:
                continue
            chain_q = _anc(q)
            fork = next((p for p in chain_q if p in anchor_set(anchor)),
                        None)

            def _arm_shift(root: Vec3, target: Vec2,
                           stop: Vec3 | None) -> bool:
                """沿 root→stop 谱系臂贪心伸缩各段吃满 target。

                每段两种操作：延长（沿段轴正放）或缩短（反向收），容量
                按段类型：直管延到 400 / 缩到余 3；弯头三通腿当短管
                ±腿长；其余符号 1/4 段长微调。段类别分优先级（直管 >
                腿 > 刚性符号）、同档内取投影最大的操作吃 min(投影, 容
                量)，容量随吃递减、未耗尽可复用（等轴测两轴互成 60°，
                单方向吃分量会再引入正交残差、需回头续吃，一次性移除
                操作会饿死），吃满（remain < 0.4）才落盘返回 True；吃
                不满不落盘返回 False，交下一级兜底。落盘按
                w(j) = target - Σ_{k<j} Δ_k 逐区间平移：段 j 净伸缩恰为
                Δ_j、root 端位移恰为 target，stop（分叉点）不动，臂外
                侧枝随挂点刚性跟随。
                """
                pts = _anc(root)
                if stop is not None and stop in pts:
                    pts = pts[:pts.index(stop) + 1]
                if len(pts) < 2:
                    _chain_debug.append(f"arm fail: short arm root={root}")
                    return False
                pool: list[list] = []
                # 段优先级：0 直管（弹性件，闭差首选） / 1 弯头三通腿 /
                # 2 其余刚性符号（0.25n 微调收尾）。同档内才比投影——纯
                # 最大投影会把 22mm 闭差整条喂给方向恰好顺的弯头腿、两
                # 侧直管纹丝不动（15020 左上弯头腿拉到 25.8mm 实锤）；
                # 腿兜底（无直管的 TEE↔TEE 区间）与刚性件零挪动两条既
                # 有定稿仍成立。
                for i in range(len(pts) - 1):
                    pq, pi = pts[i], pts[i + 1]
                    if pi not in pos or pq not in pos:
                        _chain_debug.append(
                            f"arm fail: pt missing root={root}")
                        return False
                    seg = _v2_sub(pos[pq], pos[pi])
                    n = _v2_len(seg)
                    if n < 1e-6:
                        continue
                    d = (seg[0] / n, seg[1] / n)
                    comp = real[parent[pq][1]]
                    cls = classify(comp.type, comp.skey)
                    if cls == "PIPE":
                        # 压缩保底=一条示意腿长：弯头/三通的符号腿是刚性
                        # 笔画（固定 6.75mm 不随段缩），管段压到腿长以内时
                        # 邻件腿必越段界叠画到管线上（HOS-12004 管48 压
                        # 3mm 后弯头腿伸出 1.5mm 实锤）。吃不满的 err 交
                        # anchor 侧臂分摊（对侧直管伸长），不再死压单段。
                        cap_x, cap_s = 400.0, max(
                            n - _SCHEMATIC_LEG_MM - 0.5, 0.0)
                        tier = 0
                    elif cls in ("ELBOW", "TEE"):
                        # 腿可伸不可压（压腿毁转角，HOS-12004 弯46 腿压
                        # 零长尖点化实锤）；伸长不设小上限（用户定稿
                        # 2026-12）：腿间长度画的是管线而非符号变形，
                        # 主管 TEE↔TEE 区间无直管时 err 全靠腿伸长消化；
                        # 原 cap 顶格后转嫁给阀/法兰 0.25n 微调，刚性件
                        # 被挪会把邻接接缝拉断（OLET 横线与法兰杠断口
                        # 0.9mm 实锤）——腿分摊延伸让刚性件零挪动。
                        cap_x, cap_s = 400.0, 0.0
                        tier = 1
                    else:
                        cap_x = cap_s = 0.25 * n
                        tier = 2
                    pool.append([i, (d[0], d[1]), cap_x, tier])
                    pool.append([i, (-d[0], -d[1]), cap_s, tier])
                picked: dict[int, tuple[float, float]] = {}
                remain = target
                # 容量随吃递减、未耗尽可复用（原一次性移除操作会饿死：
                # 等轴测两轴互成 60°，沿 x 轴吃分量会再引入竖向残差、
                # 回头想再吃竖向容量时该操作已被移除——14003 双臂分别
                # 停在 1.3/0.67mm 上够不到 0.4 门槛，被迫 box-shift 整
                # 组刚性平移把闭环撕开）。
                rounds = 0
                while _v2_len(remain) >= 0.4:
                    rounds += 1
                    if rounds > 400:
                        _chain_debug.append(
                            f"arm fail: rounds root={root}")
                        return False
                    best, best_p, best_t = None, 0.05, 3
                    for op in pool:
                        if op[2] <= 1e-9:
                            continue        # 零容量操作不参选不空耗轮次
                        proj = remain[0] * op[1][0] + remain[1] * op[1][1]
                        if proj <= 0.05:
                            continue
                        if op[3] < best_t or (op[3] == best_t
                                              and proj > best_p):
                            best, best_p, best_t = op, proj, op[3]
                    if best is None:
                        _chain_debug.append(
                            f"arm fail: no capacity root={root} "
                            f"target=({target[0]:.1f},{target[1]:.1f}) "
                            f"arm_len={len(pts)}")
                        return False
                    i, u, cap = best[0], best[1], best[2]
                    take = min(best_p, cap)
                    step = (u[0] * take, u[1] * take)
                    picked[i] = _v2_add(picked.get(i, (0.0, 0.0)), step)
                    remain = _v2_sub(remain, step)
                    best[2] = cap - take
                    if best[2] <= 1e-9:
                        pool.remove(best)
                arm = set(pts[:-1])
                moved = set(arm)
                acc = (0.0, 0.0)
                _chain_debug.append(
                    "arm shift: root=" + str(root) + " picked="
                    + "; ".join(
                        f"{j}:{classify(real[parent[pts[j]][1]].type,
                                        real[parent[pts[j]][1]].skey)}"
                        f"=({picked[j][0]:.1f},{picked[j][1]:.1f})"
                        for j in picked))
                for j in range(len(pts) - 1):
                    w = _v2_sub(target, acc)
                    pos[pts[j]] = _v2_add(pos[pts[j]], w)
                    for c in children.get(pts[j], ()):
                        if c not in moved:
                            _shift_subtree(c, w, moved)
                    acc = _v2_add(acc, picked.get(j, (0.0, 0.0)))
                return True

            tag = "elastic-q"
            if not _arm_shift(q, err, fork):
                tag = "elastic-a"
                if not _arm_shift(anchor, _v2_sub(pos[q], req), fork):
                    tag = "box-shift"
            req = _v2_add(pos[anchor], off)
            resid_v = _v2_sub(pos[q], req)
            if _v2_len(resid_v) >= 0.4:
                # 伸缩吃不满：刚性平移较小的那一侧整组，再把闭合两侧
                # 合并；否则后续竖排打包会把已经对齐的两组重新分开，
                # 将跨组符号拉成长线。两侧都无包盒时平移闭合点子树
                # （该组尚未登记包盒，登记时用平移后的位置）。
                bq, ba = key_box.get(q), key_box.get(anchor)
                tgt, delta = None, (-resid_v[0], -resid_v[1])
                if bq is not None and ba is not None:
                    if len(group_boxes[bq][4]) <= len(group_boxes[ba][4]):
                        tgt = bq
                    else:
                        tgt, delta = ba, resid_v
                elif bq is not None:
                    tgt = bq
                elif ba is not None:
                    tgt, delta = ba, resid_v
                if tgt is not None:
                    box = group_boxes[tgt]
                    for kk in box[4]:
                        pos[kk] = _v2_add(pos[kk], delta)
                    if bq is not None and ba is not None and bq != ba:
                        other = ba if tgt == bq else bq
                        merged = group_boxes[other][4]
                        box[4].extend(merged)
                        for kk in merged:
                            key_box[kk] = tgt
                        group_boxes[other][4] = []
                    elif (bq is None) != (ba is None):
                        # 无包盒的一侧属于正在摆放的当前组，待当前组登记后再合并。
                        pending_merges.add(bq if bq is not None else ba)
                    xs = [pos[k][0] for k in box[4]]
                    ys = [pos[k][1] for k in box[4]]
                    box[0], box[1] = min(xs), min(ys)
                    box[2], box[3] = max(xs), max(ys)
                else:
                    _shift_subtree(q, (-resid_v[0], -resid_v[1]), set())
            _chain_qa.append(
                f"QA closure: anchor={anchor} far={q} "
                f"err0={_v2_len(err):.2f} "
                f"residual={_v2_len(_v2_sub(pos[q], req)):.2f} "
                f"tgt={tag}")
            _chain_debug.append(
                f"closure: err={_v2_len(err):.1f} tag={tag} "
                f"resid={_v2_len(_v2_sub(pos[q], req)):.1f}")
        closures.clear()

    def anchor_set(anchor: Vec3) -> set[Vec3]:
        return set(_anc(anchor))

    # BFS 逐组布局：组内从该件最长的跨起步，方向取其投影
    group_boxes: list[list] = []
    key_box: dict[Vec3, int] = {}   # 摆放点 → 所属包盒（锚定组合并用）
    for start in range(len(real)):
        if start in placed:
            continue
        comp = real[start]
        cps = _cps(comp)
        placed.add(start)
        _chain_debug.append(
            f"GROUP start: idx={start} {comp.type} anchor="
            f"{next((c for c in cps if c in pos), None)}")
        if not cps:
            continue
        # 跨组共点：接点已在已摆结构上（如支座坐在弯头端点）——锚在原位置接着摆，
        # 不另起原点、不参与竖排打包，否则共点被撕成两个图面位置。
        anchor0 = next((c for c in cps if c in pos), None)
        if anchor0 is not None:
            s = anchor0
            others0 = [c for c in cps if geometry.dist(c, anchor0) > tol]
            # 起步方向：偏心变径吸附主轴（弦线含偏心歪斜、回走会把歪方向传
            # 给挂在组根上的三通/弯头入口腿）；其余件弦线即真方向直接走
            if others0:
                tgt = max(others0, key=lambda c: geometry.dist(anchor0, c))
                din = (_sym_dir(anchor0, tgt) if _needs_axis_snap(comp)
                       else _pdir(anchor0, tgt))
            else:
                din = (1.0, 0.0)
            din = din or (1.0, 0.0)
        else:
            if len(cps) >= 2:
                pairs = [(a, b) for a in cps for b in cps
                         if a != b and geometry.dist(a, b) > tol]
                if pairs:
                    s, f = max(pairs, key=lambda ab: geometry.dist(*ab))
                else:                 # 端点全部重合（平焊法兰等）：按点件摆
                    s, f = cps[0], None
            else:
                s, f = cps[0], None
            # 同上：偏心变径吸附主轴起步，其余件走弦线真方向
            din = ((_sym_dir(s, f) if _needs_axis_snap(comp)
                    else _pdir(s, f))
                   if f is not None else (1.0, 0.0))
        # 弯头/三通起步：行进方向取 s→中心（s→f 是弦线，方向错）
        if comp.centre_points and classify(comp.type, comp.skey) in (
                "ELBOW", "TEE"):
            din = _pdir(s, comp.centre_points[0].xyz) or din
        if din is None:
            din = (1.0, 0.0)
        before = set(pos)
        pending_merges: set[int] = set()
        if anchor0 is None:
            pos[s] = (0.0, 0.0)
        frontier: list[tuple[Vec3, Vec2]] = []
        _place(start, comp, s, pos[s], din, frontier)
        _place_tap_points(start, comp)
        # 起步件近端（s 侧）的邻件也要走链：frontier 只带远端出口，近端邻件落不到链
        # 上会各自另起组（盲法兰被甩出阀组）。行进方向取反（从 s 向组外走）。
        frontier.append((s, _v2_scale(din, -1.0)))
        # 非管优先、直管靠后（deferred）：环路尽量由直管闭合——直管是弹性件，横跨
        # 现状间隙即可；无管可闭合时由 _absorb_closures 摊进闭合侧最顺向的直管。
        pending = deque((start, pt, d) for pt, d in frontier)
        deferred: deque[tuple[int, Vec3, Vec2, int, Vec3]] = deque()
        while pending or deferred:
            if pending:
                owner, pt, d = pending.popleft()
                candidates = []
                for j, shared in edges.get(owner, ()):
                    if j in placed or geometry.dist(shared, pt) > tol:
                        continue
                    cls = classify(real[j].type, real[j].skey)
                    entry = shared
                    if cls in ("FLANGE", "GASKET"):
                        # shared 属于上游件；短法兰/垫片必须从自己的真实端点进入，
                        # 不能把容差内的邻点当成它自身的连接点。
                        entry = min(_cps(real[j]),
                                    key=lambda q: geometry.dist(q, shared))
                    candidates.append((j, shared, entry, cls))
                # 同一接头存在精确相接的法兰/垫片时，容差内的其他法兰不得抄近路
                # 越过它（盲法兰—垫片—承插焊法兰的间距可能全部小于 tol）。
                exact_flange = any(
                    cls in ("FLANGE", "GASKET")
                    and geometry.dist(shared, entry) <= 1e-6
                    for _j, shared, entry, cls in candidates)
                for j, shared, entry, cls in candidates:
                    if (exact_flange and cls in ("FLANGE", "GASKET")
                            and geometry.dist(shared, entry) > 1e-6):
                        continue
                    if cls == "PIPE":
                        deferred.append((owner, pt, d, j, entry))
                        _chain_debug.append(
                            f"defer PIPE: j={j} owner={owner} shared={entry}")
                        continue
                    placed.add(j)
                    if not _write(j, entry, pos[pt], pt) and \
                            _v2_len(_v2_sub(pos[entry], pos[pt])) > 0.4:
                        # 共点已被他组占用且位置不一致：登记闭合修正
                        closures.append((entry, pt, (0.0, 0.0)))
                    nb_front: list[tuple[Vec3, Vec2]] = []
                    _place(j, real[j], entry, pos[entry], d, nb_front)
                    _place_tap_points(j, real[j])
                    pending.extend((j, p2, d2) for p2, d2 in nb_front)
            else:
                _o, pt, d, j, shared = deferred.popleft()
                if j in placed:
                    continue
                placed.add(j)
                if not _write(j, shared, pos[pt], pt) and \
                        _v2_len(_v2_sub(pos[shared], pos[pt])) > 0.4:
                    closures.append((shared, pt, (0.0, 0.0)))
                nb_front = []
                _place(j, real[j], shared, pos[shared], d, nb_front)
                _place_tap_points(j, real[j])
                pending.extend((j, p2, d2) for p2, d2 in nb_front)
        _absorb_closures()
        keys = [k for k in pos if k not in before]
        if anchor0 is not None:
            # 锚定组：并入锚点所在的包盒，打包时随主结构一起平移，
            # 否则主结构平移后锚定件被撕在原地（腿被拽长的根因）
            bi = key_box.get(anchor0)
            if bi is not None and (keys or pending_merges):
                box = group_boxes[bi]
                box[4].extend(keys)
                for k in keys:
                    key_box[k] = bi
                for other in pending_merges:
                    if other == bi:
                        continue
                    merged = group_boxes[other][4]
                    box[4].extend(merged)
                    for k in merged:
                        key_box[k] = bi
                    group_boxes[other][4] = []
                xs = [pos[k][0] for k in box[4]]
                ys = [pos[k][1] for k in box[4]]
                box[0], box[1] = min(xs), min(ys)
                box[2], box[3] = max(xs), max(ys)
            continue
        if keys:
            bi = len(group_boxes)
            key_box.update({k: bi for k in keys})
            group_boxes.append([0.0, 0.0, 0.0, 0.0, keys])
            box = group_boxes[bi]
            for other in pending_merges:
                if other == bi:
                    continue
                merged = group_boxes[other][4]
                box[4].extend(merged)
                for k in merged:
                    key_box[k] = bi
                group_boxes[other][4] = []
            xs = [pos[k][0] for k in box[4]]
            ys = [pos[k][1] for k in box[4]]
            box[0], box[1] = min(xs), min(ys)
            box[2], box[3] = max(xs), max(ys)

    if not pos:
        return None

    # QA 形状保真度扫描：闭合修正后的图面段方向 vs 模型轴向投影。走链
    # 写入时刻方向精确沿 _pdir/_sym_dir；偏角超 8° 只会来自闭合修正把
    # 差吃进方向（吸收管斜拉）——"哪里没对齐"的定位清单。打包平移与
    # rebuild 弹性压边只改长度不改段方向，故在修正后立刻扫即可。
    for pt, (frm, idx) in parent.items():
        cls = classify(real[idx].type, real[idx].skey)
        if cls not in ("PIPE", "ELBOW", "TEE"):
            continue
        ref = _pdir(frm, pt)
        seg = _v2_sub(pos[pt], pos[frm])
        n = _v2_len(seg)
        if ref is None or n < 1e-6:
            continue
        cosang = max(-1.0, min(1.0,
                     (seg[0] * ref[0] + seg[1] * ref[1]) / n))
        ang = math.degrees(math.acos(cosang))
        if ang > 8.0:
            _chain_qa.append(
                f"QA skew: ang={ang:.1f} len={n:.1f} type={cls} "
                f"frm={frm} to={pt}")

    # 中段贴附件（支座/仪表挂在管壁中段、不与任何接点重合）自成松散组：排除出竖排
    # 打包，打包后再按所挂直管的最终图面位置整组平移吸附（打包前吸附会被撕掉）。
    pipe_segs: list[tuple[Vec3, Vec3]] = []
    pos_keys = list(pos)
    for c in real:
        if classify(c.type, c.skey) != "PIPE":
            continue
        ep = [p.xyz for p in c.connection_points()]
        if len(ep) < 2:
            continue
        # 同一接头各组件的端点声明存在 ±0.001mm 舍入差（弯头 748、
        # 直管 749 并存），精确 in-pos 查找会把直管整段排除出贴附候选，
        # 挂在管轴中段的支座/流向箭头随之失去吸附目标。端点按容差
        # 吸附到已布键（段端必须落在 pos，贴附件二次吸附要读最终位）。
        ends: list[Vec3 | None] = []
        for q in ep[:2]:
            near = min(pos_keys, key=lambda k: geometry.dist(k, q))
            ends.append(near if geometry.dist(near, q) <= tol else None)
        if ends[0] is not None and ends[1] is not None and ends[0] != ends[1]:
            pipe_segs.append((ends[0], ends[1]))
    # 管端点集：贴附件判定的反例特征——组内含直管就是管线连通组，不是挂壁件
    pipe_ends = {ep for seg in pipe_segs for ep in seg}
    to_snap: list[tuple[list[Vec3], Vec3, Vec3, Vec3, float]] = []
    kept_boxes = []
    free_drop: set[Vec3] = set()
    for box in group_boxes:
        keys = box[4]
        if not keys:             # 跨组闭合时已并入其他包盒
            continue
        hit = None
        for k in keys:
            for a, b in pipe_segs:
                lab = geometry.dist(a, b)
                if lab < 1e-6 or min(geometry.dist(k, a),
                                     geometry.dist(k, b)) <= tol:
                    continue
                if geometry.point_segment_distance(k, a, b) <= tol:
                    ab = (b[0] - a[0], b[1] - a[1], b[2] - a[2])
                    # 投影分数并钳位：3D 距离/段长只对共线点成立，端外
                    # 离轴点会算出 >1 的"比例"，插值冲出段外（掉线）
                    t = ((k[0] - a[0]) * ab[0] + (k[1] - a[1]) * ab[1]
                         + (k[2] - a[2]) * ab[2]) / (lab * lab)
                    hit = (k, a, b, min(1.0, max(0.0, t)))
                    break
            if hit:
                break
        if hit and any(k in pipe_ends for k in keys):
            # 组内含直管：是管线连通组而非挂壁附件。合并出图时相邻管线的
            # 管端会恰好落在对方管段延长线上（两条支线接同一外部头、管端
            # 相距仅几十毫米）——误判成贴附件会把整组排除出竖排打包与适配
            # 统计：适配比停在 1.0 不缩放、图溢出页面，接图盒被 place_label
            # 的 _clamp 拉回页内而引线/锚点飞在页外。照常参与打包。
            # 全量 366 张语料扫描：单文件渲染零命中，行为不变。
            hit = None
        if hit:
            to_snap.append((keys, *hit))
        elif len(keys) == 1:
            # 离轴单点松散件（支座/仪表挂在管端外、不在任何管线轴上）：不进打包、
            # 不写 point_offsets——绘制时 page() 最近段插值钳到所挂管线最终图面位置。
            free_drop.add(keys[0])
        else:
            kept_boxes.append(box)
    group_boxes = kept_boxes
    # 贴附组的键集合：bbox 统计排除（贴附单点组的 pos 还停在打包前的
    # 原点附近，计入会把包围盒撑爆、错误压小适配比例）
    snap_keys = {k for keys, _k, _a, _b, _t in to_snap for k in keys}

    # 组竖排打包（y 向下为正，组间留 14mm），再整体居中；
    # 超幅只缩不放（管件固定尺寸是布局语义，放大失真）
    cursor_y = 0.0
    for gx0, gy0, gx1, gy1, keys in group_boxes:
        dx, dy = -gx0, cursor_y - gy0
        for k in keys:
            pos[k] = (pos[k][0] + dx, pos[k][1] + dy)
        cursor_y += (gy1 - gy0) + 14.0
    # 贴附件吸附：改在最终 rebuild 之后按 new_pos 线段插值执行——打包后
    # 此刻吸附会被随后的弹性拉伸撕掉；未覆盖点（孤立接点/中心点）也必须
    # 在打包之后吸附到世界最近的已布点，否则留在打包前的旧位置上（飞出）。
    mapped = list(pos)
    unmap_twin: dict[Vec3, Vec3] = {}
    for comp in real:
        for p in (*comp.connection_points(), *comp.centre_points):
            if p.xyz in pos:
                continue
            near = min(mapped, key=lambda k: geometry.dist(k, p.xyz))
            pos[p.xyz] = pos[near]
            unmap_twin[p.xyz] = near
    xs = [p[0] for k, p in pos.items()
          if k not in free_drop and k not in snap_keys]
    ys = [p[1] for k, p in pos.items()
          if k not in free_drop and k not in snap_keys]
    bx0, by0, bx1, by1 = min(xs), min(ys), max(xs), max(ys)
    bw = max(bx1 - bx0, 1e-6)
    bh = max(by1 - by0, 1e-6)
    rx, ry, rw, rh = draw_region
    m = 0.82
    if fit:
        s = min(1.0, rw * m / bw, rh * m / bh)
        cx_t, cy_t = rx + rw / 2.0, ry + rh / 2.0
        bcx, bcy = (bx0 + bx1) / 2.0, (by0 + by1) / 2.0
        warn = None
        if s < 0.999:
            warn = f"chain layout scaled to {s:.2f} to fit the sheet"
    else:
        # 1:1 测量遍：只平移到原点，不缩放不居中（分页装箱接管适配）
        s = 1.0
        warn = None
        cx_t, cy_t = -bx0, -by0
        bcx, bcy = 0.0, 0.0
    # 按边弹性缩放（符号恒定的关键）：超幅只压管线边（直管/弯头/三通摆放
    # 的边 ×s），符号/垫片/点件边刚性跟随长度不变——全局绕中心乘 s 会把
    # 符号端点对一起压近、符号随之画小。rigid_symbols=False 触底兜底时
    # 全体弹性退回整体缩小。沿摆放谱系按写入序重放：parent 先于 child。
    # 注意兜底分支必须真的"全体弹性"：根点按 s 缩放而子点保持刚性会得到
    # 混合变换——符号端点被拖向缩放位、管端留在打包间距，符号缩短且与
    # 管道脱开（合并出图内容多到触底时成片出现）。
    flex_cls = ("PIPE", "ELBOW", "TEE")
    new_pos: dict[Vec3, Vec2] = {}
    for k in pos:
        if k in free_drop:
            continue
        info = parent.get(k)
        twin = unmap_twin.get(k)
        if twin is not None and twin in new_pos:
            new_pos[k] = new_pos[twin]
        elif info is None or info[0] not in new_pos:
            p = pos[k]
            new_pos[k] = ((p[0] - bcx) * s + cx_t, (p[1] - bcy) * s + cy_t)
        else:
            idx = info[1]
            cls = classify(real[idx].type, real[idx].skey)
            f = s if (not rigid_symbols or cls in flex_cls) else 1.0
            base = new_pos[info[0]]
            src = pos[info[0]]
            p = pos[k]
            new_pos[k] = (base[0] + (p[0] - src[0]) * f,
                          base[1] + (p[1] - src[1]) * f)
    # 贴附件二次吸附（最终空间）：按世界比例 t 插值到管线段的最终图面
    # 位置——贴附点沿用打包后旧位置会被 rebuild 弹性拉伸撕离管线，整组平移归位。
    for keys, k, a, b, t in to_snap:
        if a not in new_pos or b not in new_pos or k not in new_pos:
            continue
        fa, fb = new_pos[a], new_pos[b]
        tgt = (fa[0] + (fb[0] - fa[0]) * t, fa[1] + (fb[1] - fa[1]) * t)
        d = (tgt[0] - new_pos[k][0], tgt[1] - new_pos[k][1])
        for kk in keys:
            if kk in new_pos:
                new_pos[kk] = (new_pos[kk][0] + d[0], new_pos[kk][1] + d[1])
    # 派生接点不在包盒 keys 中，贴附平移后必须再次跟随其映射接点，
    # 否则同一支架的近重合点会一个吸附到管线、另一个留在原点附近。
    for k, twin in unmap_twin.items():
        if k in new_pos and twin in new_pos:
            new_pos[k] = new_pos[twin]
    out: dict[Vec3, Vec2] = {}
    for k, tgt in new_pos.items():
        base = _page(k)
        d = (tgt[0] - base[0], tgt[1] - base[1])
        if _v2_len(d) > 1e-6:
            out[k] = d
    if collect is not None:
        collect["pos"] = dict(new_pos)
    return out, warn, s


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
                       "INSTRUMENT", "MULTIPORT"):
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
    try:
        from .asc_symbols import find_symbol_full
    except Exception:
        return out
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
        canvas.pdf.set_line_width(0.25)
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
    ends: list[tuple[Vec2, Vec2, Vec3, Vec3]] = []   # (端点, 来向, 3D 端, 3D 来向)
    for comp, _ref in comps:
        ep3 = comp.end_points
        if len(ep3) < 2:
            continue
        e0, e1 = proj.page(ep3[0].xyz), proj.page(ep3[1].xyz)
        ends.append((e0, e1, ep3[0].xyz, ep3[1].xyz))
        ends.append((e1, e0, ep3[1].xyz, ep3[0].xyz))
    for rec in equip_recs:
        pts = rec.co_ords
        if not pts:
            continue
        nz = proj.page(pts[0].xyz)
        best = None
        for pe, ps, we, ws in ends:
            d2 = (pe[0] - nz[0]) ** 2 + (pe[1] - nz[1]) ** 2
            if best is None or d2 < best[0]:
                best = (d2, pe, ps, we, ws)
        if best is None:
            continue
        _, pe, ps, we, ws = best
        dx, dy = pe[0] - nz[0], pe[1] - nz[1]
        gap = (dx * dx + dy * dy) ** 0.5
        if gap > 1e-6:
            u = (dx / gap, dy / gap)     # 管口 → 管线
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
            from .asc_symbols import find_symbol_full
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
                          _v2_sub(nz, _v2_scale(across, h / 2)), width=0.3)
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
                         width=0.3, dashed=True)
        # 管口信息块：锚在设备侧颈端，引线指向管口本体；坐标取管口世界点
        if ref:
            _draw_nozzle_tag(canvas, p0, ref, draw_centre,
                             pts[0].xyz, doc, options)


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
                    ) -> Vec2 | None:
    """Draw one component: symbol dispatch (SKEY library first, hand-drawn
    fallback) plus its special-cased families (flanges, reducers, instruments).

    Returns the page anchor other passes (welds, callouts, dims) key on, or
    None for components that deliberately draw nothing (empty SKEYs).
    Collector lists (instrument/bore tags, gasket tasks) defer those marks
    to the late-placement passes in the main render loop.
    """
    # 空 skey（数据驱动，见 _skey_draws_nothing）：查到空符号=有意不画，
    # 与"查不到符号回退手绘"分流。连接点仍留在模型：布局走链/连通/幻影/
    # 尺寸锚照常。
    if comp.skey and _skey_draws_nothing(comp.skey):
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
    # 对侧边界件副本（CONTINUATION）：整件画虚线示意（ISOGEN 客侧边界画法）
    cont_copy = comp.is_continuation_copy()
    # 链式布局整图缩放：示意腿长同乘 schematic_scale（位置表已缩放）
    leg_mm = _SCHEMATIC_LEG_MM * getattr(proj, "schematic_scale", 1.0)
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
                "INSTRUMENT", "MULTIPORT", "OLET") or sym_first) \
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
        # 角式仪表件（带 CENTRE-POINT 的 INSTRUMENT）柄锚拐点。柄的存在性
        # 统一按两个客观信号：skey 有柄配对（_OP_PAIRS）且 PCF 给了
        # SPINDLE-DIRECTION 字段——缺字段不画柄、不回退默认方向，普通阀
        # 与直通型仪表同规则。
        angle_inst = cls == "INSTRUMENT" and bool(cps) and len(eps) >= 2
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
                    r3 = tuple(ep3[-1].xyz[i] - c3[i] for i in range(3))
                    rl = math.sqrt(r3[0] ** 2 + r3[1] ** 2 + r3[2] ** 2)
                    if rl > 1e-9:
                        r3 = (r3[0] / rl, r3[1] / rl, r3[2] / rl)
                        dt = (r3[0] * sd3[0] + r3[1] * sd3[1]
                              + r3[2] * sd3[2])
                        w3 = (r3[0] - dt * sd3[0], r3[1] - dt * sd3[1],
                              r3[2] - dt * sd3[2])
                        lnw = math.sqrt(
                            w3[0] ** 2 + w3[1] ** 2 + w3[2] ** 2)
                        if lnw > 1e-9:
                            pw = proj.page(
                                tuple(c3[i] + w3[i] / lnw for i in range(3)),
                                apply_offset=False)
                            dw = _v2_sub(pw, pa)
                            lw = _v2_len(dw)
                            if lw > 1e-9:
                                ey = (dw[0] / lw, dw[1] / lw)
                                # 臂朝页面上方（水平时朝左），方向定则
                                if ey[1] > 1e-9 or (abs(ey[1]) <= 1e-9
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
        # 角式仪表件按腿盖章（RA** 两三角、C3** 三三角、H3** 两三角——符号
        # 库只定义一个三角：底边中点=START 连接点、锥顶=收笔点）。每条腿
        # （END-POINT→CENTRE）盖一次：START 锚腿端管线接点、锥顶拉到
        # CENTRE 拐点，N 条腿 N 个三角角对角顶在拐点、底边中点分别落在
        # 管线上；阀柄只盖一次，锚在拐点。查不到符号仍走下方直通单画+
        # 手绘回退。
        if angle_inst:
            from .asc_symbols import find_symbol_full as _fsf
            # flanged end（mirror==3）权威门 + 中心点离线几何门双保险：
            # 直通型仪表（SV**/II** 等，中心点恰在 EP 连线上）不是拐点式
            # 件——回落常规 2pt 直通画法，端面消化/尺寸配档不动；只有
            # mirror 表标 3（或库缺该符号回退几何判定）且中心点离线
            # （真拐点，如 RA** 折返双三角）才按腿盖章。
            corner3 = comp.centre_points[0].xyz
            if (_mir is None or _mir == 3) \
                    and _centre_off_line(corner3, ep3[0].xyz, ep3[1].xyz) > 1.0 \
                    and _fsf(comp.skey or ""):
                # 折返画法随腿伸缩（pin_exit），不需要旧 2pt 符号的端面消化
                # ——清掉布局按对角线符号算出的 EP/拐点端面偏移：全部回原始
                # 投影。管线/法兰/焊点同键同步回位，三角底边中点正好接管线、
                # 锥顶精确顶在拐点；每条腿随各自管向（水平腿三角斜置、竖直
                # 腿三角正置——两个三角不共面，只在拐点相连）。
                for w in (*comp.centre_points, *comp.end_points):
                    proj.point_offsets.pop(w.xyz, None)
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
                        width=0.3 if cont_copy else 0.4,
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
                            width=0.3 if cont_copy else 0.4,
                            width_mm=sym_w,
                            flip_x=flip_x,
                            ecc_dir=ecc_dir, **op_kw, **prop_kw):
            if cls == "REDUCER" and len(eps) >= 2 and not cont_copy \
                    and not proj.proportional:
                tag = _bore_tag_text((comp.end_points[0].bore,
                                      comp.end_points[-1].bore))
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
                    from .asc_symbols import find_symbol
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
                            width=0.3)
                else:
                    length, width = 2.0, 1.2
                    tip = (at[0] + u[0] * length / 2, at[1] + u[1] * length / 2)
                    b1 = (at[0] - u[0] * length / 2 + v[0] * width / 2,
                          at[1] - u[1] * length / 2 + v[1] * width / 2)
                    b2 = (at[0] - u[0] * length / 2 - v[0] * width / 2,
                          at[1] - u[1] * length / 2 - v[1] * width / 2)
                    canvas.pdf.polygon([tip, b1, b2], style="F")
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
                canvas.dashed(a, b, width=0.35)
            else:
                canvas.line(a, b, width=0.55)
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
            if cont_copy:
                for p, q in zip(chain, chain[1:]):
                    canvas.dashed(p, q, width=0.3)
            else:
                canvas.polyline(chain, width=0.55)
            branch = b_end
            if branch is not None and corners:
                if cont_copy:
                    canvas.dashed(corners[0], branch, width=0.3)
                else:
                    canvas.line(corners[0], branch, width=0.55)
            return corners[0]

    elif cls == "TEE":
        anchor = None
        centre = cps[0] if cps else None
        if cont_copy:
            def stroke(p, q, _w=0.3, **_kw):
                canvas.dashed(p, q, width=0.3)
        else:
            stroke = canvas.line
        if len(eps) >= 2:
            c0 = centre if centre is not None else _v2_mid(eps[0], eps[1])
            if proj.proportional:
                # 按比例：腿=真实端点（上游画法），不做示意腿长生长
                stroke(eps[0], eps[1], width=0.55)
            else:
                stroke(_grown_leg_end(eps[0], c0, natural=leg_mm,
                                      own_id=id(comp)),
                       _grown_leg_end(eps[1], c0, natural=leg_mm,
                                      own_id=id(comp)),
                       width=0.55)
            anchor = c0
        if centre is not None:
            # 变径三通就地标签：支管端旁标 '大X小'（主管口径取端点 bore）
            br_bores = ([p.bore for p in comp.branch1_points]
                        + [p.bore for p in comp.branch2_points])
            for leg_i, (branch, bb) in enumerate(zip((*b1s, *b2s), br_bores)):
                if proj.proportional:
                    stroke(centre, branch, width=0.55)
                    continue
                tip = _grown_leg_end(branch, centre, natural=leg_mm,
                                     own_id=id(comp))
                stroke(centre, tip, width=0.55)
                if not cont_copy:
                    run_bore = max((p.bore for p in comp.end_points),
                                   default=None)
                    tag = _bore_tag_text((run_bore, bb))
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
                                      if comp.branch1_points else None))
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
                                    width=0.3 if cont_copy else 0.4):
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
                                      comp.end_points[-1].bore))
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
                gasket_block_tasks.append((comp, eps, flange_bar, cont_copy))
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
        at = _rider_edge_anchor(comp, proj) or _rider_mid(cos, eps)
        if at is not None:
            _draw_support_symbol(canvas, at, comp, proj, doc)
            return at

    elif cls in ("INSTRUMENT", "FILTER", "MULTIPORT"):
        anchor = None
        if len(eps) >= 2:
            _draw_box_on_axis(canvas, proj, eps[0], eps[1], bore_in,
                              widen=flange_widen)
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
            canvas.dashed(eps[0], eps[1], width=0.3)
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
        # socket weld 变成"点上有线"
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
                     dashed: bool = False, width: float = 0.6) -> None:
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
    # 方块本体：4 边描边（同 FLSO 符号 stroke 形态）
    for i in range(4):
        canvas.line(corners[i], corners[(i + 1) % 4], width=width, record=False)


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
            d = min(geometry.dist(q.xyz, e3.xyz) for q in o.all_points())
            if mate is None or d < mate_d:
                mate, mate_d = o, d
        if mate is None or mate_d > tol or mate.is_continuation_copy():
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

_SCHEMATIC_LEG_MM = 6.75  # 弯头/三通腿外延目标（page mm，×1.5 管线放大）

# 管架链式占位链长（page mm）：示意模式两端 END-POINT 的骑管管架把两端
# 管口沿来向各自撑开一档空档给符号落位，防压弯头/阀符号或挤进短管；
# 比例/物理投影不经链式布局不受影响。取值与流向箭头默认占位一致。
_SUPPORT_CHAIN_MM = 6.0

# 骑管孤岛件（管架/流向箭头）链式撑长：语料实测两类件是单点 CO-ORDS
# 孤岛——骑在管线中部（垂距 0mm）但与管线不共点（最近管端上百 mm），
# 不进链式邻接图。改为链式布局前扫描骑管件，把所在直管的图面需求长度
# 撑长 _RIDER_EXTRA_MM（管线连续画满撑长段，符号落在撑长边 t 比例处）：
# 短管上符号有落位空间、不再与邻符号挤压；横跨/闭环场景由直管弹性自然
# 吸收。仅示意模式生效（链式只在示意路径调用）；每张图链式开头重置。
_RIDER_EXTRA_MM = 6.0
_RIDER_EXTRA: dict[int, float] = {}   # id(pipe 组件) → 撑长量 (page mm)
# id(骑管组件) → (管端点 s, f, 沿线比例 t)：绘制锚点 = proj.page 两端插值，
# 键用模型骑点坐标（跨图 id 复用安全），比例模式残留键永不命中。
_RIDER_EDGE: dict[Vec3, tuple[Vec3, Vec3, float]] = {}


def _plan_rider_support(real: list[Component], tol: float) -> None:
    """扫描骑管孤岛件并登记所在直管的撑长量与锚点边（模型空间匹配）。

    _chain_layout 开头调用；清空后重建两张表，非链式路径（比例/物理
    投影）不调用，残留键因模型坐标不撞而安全失效。
    """
    _RIDER_EXTRA.clear()
    _RIDER_EDGE.clear()
    riders = []
    for comp in real:
        cls = classify(comp.type, comp.skey)
        if cls == "SUPPORT" or (comp.type or "").upper().replace(
                "_", "-").startswith("FLOW-ARROW"):
            pts = ([p.xyz for p in comp.connection_points()]
                   or [p.xyz for p in comp.co_ords])
            if pts:
                riders.append((comp, pts[0]))
    if not riders:
        return
    pipes = [c for c in real
             if classify(c.type, c.skey) == "PIPE" and len(c.end_points) >= 2]
    for comp, q in riders:
        best = None   # (垂距, 沿线比例 t, 管组件)
        for pc in pipes:
            s3 = pc.end_points[0].xyz
            f3 = pc.end_points[1].xyz
            w = (f3[0] - s3[0], f3[1] - s3[1], f3[2] - s3[2])
            l2 = w[0] * w[0] + w[1] * w[1] + w[2] * w[2]
            if l2 < 1e-9:
                continue
            t = ((q[0] - s3[0]) * w[0] + (q[1] - s3[1]) * w[1]
                 + (q[2] - s3[2]) * w[2]) / l2
            if t < 0.0 or t > 1.0:
                continue
            foot = (s3[0] + w[0] * t, s3[1] + w[1] * t, s3[2] + w[2] * t)
            d = geometry.dist(q, foot)
            if d <= tol and (best is None or d < best[0]):
                best = (d, t, pc)
        if best is None or q in _RIDER_EDGE:
            continue   # 不骑管：照旧画在投影点；共点骑件对只算一次撑长
        _d, t, pc = best
        _RIDER_EXTRA[id(pc)] = _RIDER_EXTRA.get(id(pc), 0.0) + _RIDER_EXTRA_MM
        _RIDER_EDGE[q] = (pc.end_points[0].xyz, pc.end_points[1].xyz, t)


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
    from .asc_symbols import operator_skey_of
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
    if not skey:
        return False
    key = skey.strip().upper()
    hit = _EMPTY_SKEY_CACHE.get(key)
    if hit is None:
        from .asc_symbols import find_symbol_full
        found = find_symbol_full(key)
        sym = found[0] if found else None
        hit = bool(sym) and all(
            s[0] == s[2] and s[1] == s[3] for s in sym)
        _EMPTY_SKEY_CACHE[key] = hit
    return hit


_EMPTY_SKEY_CACHE: dict[str, bool] = {}


def _draw_symbol_2pt(canvas: _Canvas, skey: str | None, p0: Vec2, p1: Vec2,
                     proj: "Projector | None" = None,
                     run3: tuple | None = None, wp: tuple | None = None,
                     axis: Vec2 | None = None,
                     width: float = 0.4,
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
        from .asc_symbols import find_symbol_full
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
    draw = canvas.dashed if dashed else canvas.line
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
        from .asc_symbols import find_symbol_full
        op_sym = find_symbol_full(op_skey)[0] if op_skey else None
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
        canvas.polyline([a, mid, b, a], width=0.4)
    subtype = valve_subtype(comp.description, comp.skey)
    if subtype == "BALL":
        with canvas.pdf.local_context():
            canvas.pdf.set_fill_color(255, 255, 255)
            canvas.circle(mid, 1.1, width=0.35, fill=True)
    elif subtype == "GLOBE":
        canvas.dot(mid, r=1.0)
    elif subtype == "CHECK":
        axis = _v2_norm(_v2_sub(eps[1], eps[0])) if len(eps) > 1 else (1.0, 0.0)
        perp = _v2_perp(axis)
        tip = _v2_add(mid, _v2_scale(perp, -2.2))
        canvas.line(mid, tip, width=0.35)
        canvas.dot(tip, r=0.5)
    elif subtype == "BUTTERFLY":
        axis = _v2_norm(_v2_sub(eps[1], eps[0])) if len(eps) > 1 else (1.0, 0.0)
        perp = _v2_perp(axis)
        canvas.line(_v2_add(mid, _v2_scale(perp, 1.8)),
                    _v2_add(mid, _v2_scale(perp, -1.8)), width=0.7)
    elif subtype == "PLUG":
        canvas.polyline([
            (mid[0] - 1.1, mid[1] - 1.1), (mid[0] + 1.1, mid[1] - 1.1),
            (mid[0] + 1.1, mid[1] + 1.1), (mid[0] - 1.1, mid[1] + 1.1),
        ], width=0.35, close=True)
    elif subtype == "RELIEF":
        canvas.text((mid[0], mid[1] - 2.4), "PSV", size=5.0)


_FLAT_DIRECTIONS: dict[str, Vec3] = {
    "UP": (0, 0, 1), "DOWN": (0, 0, -1),
    "NORTH": (0, 1, 0), "SOUTH": (0, -1, 0),
    "EAST": (1, 0, 0), "WEST": (-1, 0, 0),
}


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


def _bore_tag_text(bores) -> str | None:
    """变径就地标签文本：'大X小'（降序）；等径、缺径或不足两口征返回 None。

    口径取 PCF 记录的原始数值（本语料为 mm/DN），整数省略小数位。
    """
    vals = [float(b) for b in bores if b]
    if len(vals) < 2:
        return None
    big, small = max(vals), min(vals)
    if big - small < 1e-9:
        return None

    def fmt(b: float) -> str:
        return str(int(round(b))) if abs(b - round(b)) < 1e-9 else f"{b:.1f}"

    return f"{fmt(big)}X{fmt(small)}"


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
        # 注意不可用网格预筛：_seg_hits_obb 是不完备 3 轴 SAT（故意宽
        # 松），True 不保证 AABB 重叠，AABB 预筛会漏段改变累加分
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
        canvas.circle(centre, r, width=0.35, fill=True)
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

_AXIS_VECS: tuple[Vec3, ...] = ((1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0))
_DIM_FONT = _SHEET_FONT
_DIM_CAP = _cap_height_mm(_DIM_FONT)

# Arrowhead: length tip-to-base and half the width across the barbs.
_ARROW_MM = 1.4
_ARROW_HALF_MM = 0.45
# A dimension line must be at least four arrowheads long before both arrows fit
# between its goalposts; under that the arrows go outside, opposing each other.
_MIN_ARROWS_INSIDE_MM = 4 * _ARROW_MM
# Clear space each side of a value that breaks the dimension line.
_DIM_TEXT_GAP_MM = 0.9
# How far a leadered value stands off the thing it points at.
_DIM_LEADER_MM = 4.0
# How far the arrow tails reach past the goalposts in the "outside" style.
_OUTSIDE_TAIL_MM = 3.6

# Whether an offset leg counts as "spanned" is decided on the page, not in the
# model: the leg must draw at least this many mm AND exceed a modelling artifact
# in the world. Model-diagonal thresholds made offset boxes vanish on large
# spools; page-space also accounts for the warp, which stretches those legs.
_MIN_LEG_MM = 1.5
_MIN_LEG_INCH = 0.25


def _axis_screen_dirs(proj: Projector) -> tuple[Vec2, Vec2, Vec2]:
    """Screen-space unit direction of each world axis (+X, +Y, +Z).

    Constant for a given projector once oriented, so the result is cached on
    it -- this sits inside the per-candidate planning loop. set_skew() drops
    the cache, being the one thing that moves the axes after init.
    """
    dirs = getattr(proj, "_axis_dirs_cache", None)
    if dirs is None:
        origin = proj.raw((0.0, 0.0, 0.0))
        dirs = tuple(_v2_norm(_v2_sub(proj.raw(v), origin)) for v in _AXIS_VECS)
        proj._axis_dirs_cache = dirs
    return dirs


def _segs_cross(a: Vec2, b: Vec2, c: Vec2, d: Vec2) -> bool:
    """Intersection test; shared endpoints do not count, but near-collinear
    overlap does (a dimension line lying along a parallel pipe run is a
    collision even though the segments never properly cross)."""
    def shrink(p: Vec2, q: Vec2) -> tuple[Vec2, Vec2]:
        return (_v2_add(p, _v2_scale(_v2_sub(q, p), 0.03)),
                _v2_add(q, _v2_scale(_v2_sub(p, q), 0.03)))

    def orient(p: Vec2, q: Vec2, r: Vec2) -> float:
        return (q[0] - p[0]) * (r[1] - p[1]) - (q[1] - p[1]) * (r[0] - p[0])

    a, b = shrink(a, b)
    c, d = shrink(c, d)
    o1, o2 = orient(a, b, c), orient(a, b, d)
    o3, o4 = orient(c, d, a), orient(c, d, b)
    if o1 * o2 < 0 and o3 * o4 < 0:
        return True
    ab = _v2_sub(b, a)
    ab_len = _v2_len(ab)
    if ab_len < 1e-9:
        return False
    # |orient| / ab_len is the point-to-line distance: both cd endpoints within
    # 0.3mm of ab's line = near-collinear; overlap iff cd's projection hits (0,1).
    if abs(o1) < 0.3 * ab_len and abs(o2) < 0.3 * ab_len:
        t1 = ((c[0] - a[0]) * ab[0] + (c[1] - a[1]) * ab[1]) / (ab_len * ab_len)
        t2 = ((d[0] - a[0]) * ab[0] + (d[1] - a[1]) * ab[1]) / (ab_len * ab_len)
        lo, hi = min(t1, t2), max(t1, t2)
        return hi > 0.0 and lo < 1.0
    return False


def _segs_close(a: Vec2, b: Vec2, c: Vec2, d: Vec2, tol: float = 0.35) -> bool:
    """True when the segments pass within ``tol`` mm of each other.

    ``_segs_cross`` misses the skew-past-an-endpoint case -- a goalpost
    whose tip grazes a nozzle stroke at 0.05mm without either segment
    crossing the other's line. This tests true minimum distance with a
    bounding-box prefilter, so the per-candidate cost stays bounded.
    """
    if (max(a[0], b[0]) + tol < min(c[0], d[0])
            or max(c[0], d[0]) + tol < min(a[0], b[0])
            or max(a[1], b[1]) + tol < min(c[1], d[1])
            or max(c[1], d[1]) + tol < min(a[1], b[1])):
        return False

    def pt_seg(p: Vec2, s: Vec2, e: Vec2) -> float:
        se = _v2_sub(e, s)
        length = _v2_len(se) or 1e-9
        v = _v2_sub(p, s)
        t = max(0.0, min(1.0, (v[0] * se[0] + v[1] * se[1]) / (length * length)))
        return _v2_len(_v2_sub(p, _v2_add(s, _v2_scale(se, t))))

    return (pt_seg(c, a, b) <= tol or pt_seg(d, a, b) <= tol
            or pt_seg(a, c, d) <= tol or pt_seg(b, c, d) <= tol)


def _seg_hits_box(p: Vec2, q: Vec2,
                  box: tuple[float, float, float, float]) -> bool:
    """Segment vs axis-aligned box overlap test (endpoint-in or edge cross)."""
    bx, by, bw, bh = box
    if (bx <= p[0] <= bx + bw and by <= p[1] <= by + bh) or \
       (bx <= q[0] <= bx + bw and by <= q[1] <= by + bh):
        return True
    corners = [(bx, by), (bx + bw, by), (bx + bw, by + bh), (bx, by + bh)]
    return any(_segs_cross(p, q, c1, c2)
               for c1, c2 in zip(corners, corners[1:] + corners[:1]))


def _text_aabb(centre: Vec2, w: float, h: float,
               angle_deg: float) -> tuple[float, float, float, float]:
    """AABB (x, y, w, h) of a rotated w-by-h text rectangle."""
    theta = math.radians(angle_deg)
    ww = abs(w * math.cos(theta)) + abs(h * math.sin(theta))
    hh = abs(w * math.sin(theta)) + abs(h * math.cos(theta))
    return (centre[0] - ww / 2, centre[1] - hh / 2, ww, hh)


def _seg_hits_obb(p: Vec2, q: Vec2, centre: Vec2, u: Vec2,
                  half_len: float, half_wid: float) -> bool:
    """线段是否穿过旋转矩形（OBB）：分离轴 SAT 五轴判定。

    变径标签沿管向倾斜，与邻管线常平行——AABB 会把平行紧邻线罩进框里
    误报压实，白挪标签；OBB 只在真穿过墨迹条带时命中。
    """
    v = (-u[1], u[0])
    corners = []
    for sx in (-half_len, half_len):
        for sy in (-half_wid, half_wid):
            corners.append((centre[0] + u[0] * sx + v[0] * sy,
                            centre[1] + u[1] * sx + v[1] * sy))
    axes = (u, v, (q[0] - p[0], q[1] - p[1]))
    for ax in axes:
        n = math.hypot(*ax)
        if n == 0:
            continue
        axu = (ax[0] / n, ax[1] / n)
        proj = [c[0] * axu[0] + c[1] * axu[1] for c in corners]
        pp = p[0] * axu[0] + p[1] * axu[1]
        qq = q[0] * axu[0] + q[1] * axu[1]
        if max(pp, qq) < min(proj) or min(pp, qq) > max(proj):
            return False
    return True


def _iso_text_frame(run: Vec2, offset: Vec2) -> tuple[Vec2, Vec2]:
    """Baseline and glyph-rise directions for text on a callout's own plane.

    A dimension's plane is spanned by the run it measures and the direction
    its goalposts are offset along -- both projected world axes -- so text
    belongs on that plane too, sheared onto it rather than merely rotated to
    the dimension line's angle. Rotated text keeps its glyphs square to the
    baseline and reads as a flat label pasted onto an isometric picture.

    Two orientations lie on any plane and only they: ``(along, up)`` and its
    negation -- anything else mirrors the letters. The one whose baseline
    reads left to right wins, and a dimension drawn dead vertical reads
    bottom to top, which is the same rule the trade applies to a plain
    orthographic vertical dimension.
    """
    along = run
    if run[0] < -1e-9 or (abs(run[0]) <= 1e-9 and run[1] > 0):
        along = _v2_scale(run, -1.0)
    up = offset
    # Positive determinant, i.e. cross(up, along) > 0, is what keeps the
    # glyphs the right way round rather than mirrored.
    if up[0] * along[1] - up[1] * along[0] <= 0:
        up = _v2_scale(offset, -1.0)
    return along, up


def _skew_text_box(baseline: Vec2, width: float, cap: float, along: Vec2,
                   up: Vec2) -> tuple[float, float, float, float]:
    """Upright bounding box of text drawn on an isometric plane."""
    corners = [
        _v2_add(baseline, _v2_add(_v2_scale(along, du), _v2_scale(up, dv)))
        for du in (-width / 2, width / 2) for dv in (0.0, cap)
    ]
    xs = [p[0] for p in corners]
    ys = [p[1] for p in corners]
    return (min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys))


def _plan_dim_geometry(canvas: _Canvas, a: Vec2, b: Vec2, direction: Vec2,
                       offset_mm: float, text: str, *,
                       text_pos: str = "near",
                       gap_shift: float = 0.0) -> dict:
    """Geometry for one dimension pushed off the measured segment along
    ``direction`` (a projected world-axis unit vector).

    The value is placed in one of the three ways the trade draws it, chosen
    by how much room the dimension has between its goalposts:

    ``inline``
        The text **breaks the dimension line** and sits in the gap, arrows
        pointing outwards at each end. The default whenever the span can
        carry the text and still leave an arrow's worth of line each side.

    ``leader``
        The line is drawn full length with both arrows, and the text stands
        off it with a **leader back to the middle of the double arrow**.
        Used when breaking the line would leave stubs too short to read as
        a dimension.

    ``outside``
        Below four arrowheads of span there is no room for arrows between
        the goalposts at all, so the two arrows go **outside them, opposing
        each other**, and the text is leadered off the base of one. This is
        the standard treatment of a short dimension and it is common on a
        fabrication iso: nipples, weld gaps and reducer offsets all land
        here.

    In every case the text lies on the isometric plane the goalposts define
    (see ``_iso_text_frame``), not flat on the page.
    """
    off = _v2_scale(direction, offset_mm)
    da, db = _v2_add(a, off), _v2_add(b, off)
    gap, over = _v2_scale(direction, 0.8), _v2_scale(direction, 1.2)
    ext = [(_v2_add(a, gap), _v2_add(da, over)),
           (_v2_add(b, gap), _v2_add(db, over))]
    axis = _v2_norm(_v2_sub(db, da))
    span = _v2_len(_v2_sub(db, da))
    mid = _v2_mid(da, db)
    back = _v2_scale(axis, -1.0)
    along, up = _iso_text_frame(axis, direction)
    canvas.pdf.set_font("Helvetica", size=_DIM_FONT)
    tw = canvas.pdf.get_string_width(text)
    stand_off = _v2_scale(direction, _DIM_LEADER_MM + _DIM_CAP / 2)

    leader: Vec2 | None = None
    if span < _MIN_ARROWS_INSIDE_MM:
        style = "outside"
        tail_a = _v2_add(da, _v2_scale(back, _OUTSIDE_TAIL_MM))
        tail_b = _v2_add(db, _v2_scale(axis, _OUTSIDE_TAIL_MM))
        segs = [(tail_a, da), (db, tail_b)]
        if span > 0.25:
            segs.append((da, db))
        arrows = [(da, back), (db, axis)]
        # 短跨（outside）文本站哪里看链上端点的实际自由端（用户定稿
        # 2026-12）：被邻档连接的端不再是本档"起点/末端"。near 站 a 端
        # 尾线外（a 端自由）；far 站 b 端尾线外（a 端被接、b 端自由）；
        # mid 站中点外侧引线（两端都被接，不占任何一端）。
        if text_pos == "mid":
            leader = mid
        else:
            leader = tail_b if text_pos == "far" else tail_a
        centre = _v2_add(leader, stand_off)
    elif span >= tw + 2 * (_ARROW_MM * 1.6 + _DIM_TEXT_GAP_MM):
        style = "inline"
        # 长档文本嵌线内缺口中点；gap_shift 沿轴滑动缺口（链档文本被引线
        # 等穿线时避让——线不动、缺口挪位），滑动量夹在缺口出界以内。
        room = max((span - tw - 2 * _DIM_TEXT_GAP_MM) / 2, 0.0)
        centre = _v2_add(mid, _v2_scale(
            axis, max(-room, min(room, gap_shift))))
        half = _v2_scale(axis, tw / 2 + _DIM_TEXT_GAP_MM)
        segs = [(da, _v2_sub(centre, half)), (_v2_add(centre, half), db)]
        arrows = [(da, axis), (db, back)]
    else:
        style = "leader"
        segs = [(da, db)]
        arrows = [(da, axis), (db, back)]
        leader = mid
        centre = _v2_add(mid, stand_off)

    baseline = _v2_sub(centre, _v2_scale(up, _DIM_CAP / 2))
    text_box = _skew_text_box(baseline, tw, _DIM_CAP, along, up)
    return {"da": da, "db": db, "axis": axis, "ext": ext, "style": style,
            "segs": segs, "arrows": arrows, "leader": leader,
            "text_centre": centre, "baseline": baseline, "along": along,
            "up": up, "text": text, "text_box": text_box,
            "a": a, "b": b,
            "direction": direction, "text_pos": text_pos}


def _dim_leader_edge(geom: dict) -> Vec2 | None:
    """Where a leadered dimension's line leaves its text box."""
    if geom["leader"] is None:
        return None
    _bx, _by, bw, bh = geom["text_box"]
    return _box_edge_toward(geom["text_centre"], geom["leader"],
                            bw + 0.8, bh + 0.8)


def _score_dim_geometry(canvas: _Canvas, geom: dict, away: Vec2, *,
                        ignore_ext: bool = False) -> float:
    """Collision cost of a candidate placement (lower is better).

    ``ignore_ext``：链连续候选（与相邻档同侧，prefer 命中）豁免延伸线碰撞
    ——共享 landmark 的相邻档延伸线必然共端点甚至重叠，那是正确的图面
    （一根延伸线两档共用），计碰撞会把链条挤到管线另一侧断开；尺寸线
    交叉、压文本框、压 label、出界等真碰撞照罚。
    """
    score = 0.0
    edge = _dim_leader_edge(geom)
    # 联合 AABB 预筛（_SegGrid）：geom 全部元素（尺寸线/文本框/延伸线/
    # 引线）的包围盒一次取近桶段——真相交必先 AABB 重叠不漏检；命中按
    # 原始段序，浮点累加与全量扫描逐位一致。
    xs: list[float] = []
    ys: list[float] = []
    for p, q in geom["segs"]:
        xs += (p[0], q[0])
        ys += (p[1], q[1])
    bx, by, bw, bh = geom["text_box"]
    xs += (bx, bx + bw)
    ys += (by, by + bh)
    for e in geom["ext"]:
        xs += (e[0][0], e[1][0])
        ys += (e[0][1], e[1][1])
    if edge is not None:
        lx, ly = geom["leader"]
        xs += (edge[0], lx)
        ys += (edge[1], ly)
    # 外扩 0.4mm：ext 罚用 _segs_close 默认容差 0.35——两段近距但 AABB
    # 恰不重叠时（0~0.35mm 缝）原版会罚 1.0，预筛不外扩会漏掉这批段
    for seg in canvas.segments_in(min(xs) - 0.4, min(ys) - 0.4,
                                  max(xs) + 0.4, max(ys) + 0.4):
        for p, q in geom["segs"]:
            if _segs_cross(p, q, seg[0], seg[1]):
                score += 3.0
        if _seg_hits_box(seg[0], seg[1], geom["text_box"]):
            score += 2.0
        if not ignore_ext:
            for e in geom["ext"]:
                if (_segs_cross(e[0], e[1], seg[0], seg[1])
                        or _segs_close(e[0], e[1], seg[0], seg[1])):
                    score += 1.0
        if edge is not None and _segs_cross(edge, geom["leader"], seg[0], seg[1]):
            score += 1.0
    for box in canvas.label_boxes:
        if _boxes_overlap(geom["text_box"], box, 0.3):
            score += 5.0
    if canvas.bounds is not None:
        bx, by, bw, bh = canvas.bounds
        tx, ty, tw, th = geom["text_box"]
        if tx < bx or ty < by or tx + tw > bx + bw or ty + th > by + bh:
            score += 10.0
    # Everything else equal, push towards the open side of the sheet.
    score -= 0.5 * (geom["direction"][0] * away[0] + geom["direction"][1] * away[1])
    return score


def _plan_best_dim(canvas: _Canvas, proj: Projector, p3a: Vec3, p3b: Vec3,
                   text: str, offset_mm: float, span_axes: list[int],
                   draw_centre: Vec2, *, coaxial: bool = False,
                   prefer: Vec2 | None = None,
                   chain_line: tuple[Vec2, Vec2] | None = None,
                   text_pos: str = "near") -> tuple[dict | None, float]:
    """Best-scoring placement for a dimension between two 3D points.

    Offset candidates are the world axes NOT spanned by the measured
    segment (both signs), so the leader bars and dimension line stay on an
    isometric plane. Falls back to the screen perpendicular only for fully
    skew segments (all three axes spanned, e.g. an overridden diagonal).

    ``prefer`` 是链上相邻档已选的偏移方向：命中它的候选小幅减分——压过
    "推向图面开阔侧"的 ±0.5 偏好、让共享端点的档落在同一条 offset 直线
    上（用户定稿：变径处链条分档、标注保持连续），但压不过任何实碰撞
    （延伸线近邻 +1.0 起步）。

    ``chain_line`` 是链线（锚点空间的 (锚点, 轴向)，链首档的实际线经链
    分组直接传递，见 _dim_chains）：NTS warp/符号布局逐世界点注册页面
    位移，同一条世界直线上的 landmark 页面点带 0.1-0.3mm 横向散布，逐
    档沿各自两点画线就出 0.6°-2.8° 小折角（15077 的 161/66/103/89 排）。
    链档端点投影归线后整条链严格共线共方向（用户定稿：链档必须共线
    共方向）；延伸线只挪亚毫米级、不可见。

    ``text_pos``：outside 短跨文本站位——near 站 a 端尾线外（默认）、
    far 站 b 端尾线外（a 端被接、b 端自由）、mid 站中点外侧引线（两端
    都被接，不占任何一端）；判定用链上端点的实际自由端，见调用循环。
    文本位置不参与偏移侧评分（会级联翻链），只随候选一同建形，硬碰撞
    仍由 _chain_text_alt 换位。
    """
    a, b = proj.page(p3a, snap_nearest=True), proj.page(p3b, snap_nearest=True)
    if coaxial:
        # 偏心变径的大小端在平行中心线上，符号布局给小端侧额外横向平移；
        # 尺寸不能直接连两个实际图面端点（会沿偏心斜弦画）——以大端为锚，
        # 小端投影回原始管轴：去横向位移、保留轴向位移。
        raw_a = proj.page(p3a, apply_offset=False)
        raw_b = proj.page(p3b, apply_offset=False)
        run = _v2_sub(raw_b, raw_a)
        run_len = _v2_len(run)
        if run_len > 1e-9:
            unit = _v2_scale(run, 1.0 / run_len)
            ab = _v2_sub(b, a)
            axial = ab[0] * unit[0] + ab[1] * unit[1]
            b = _v2_add(a, _v2_scale(unit, axial))
    if chain_line is not None:
        # 归线放 coaxial trim 之后：trim 出的端点一并投到链线上，链线
        # 不再吃符号横移/偏心弦的残余角度。只在本档方向与继承链线近平
        # 行（|cos|>0.99 ≈ 8°）时归线——拐角折线链跨方向共享端点，硬
        # 投影会把跨轴分离压缩 cos60°≈0.5，档被压扁改向。
        anchor, unit = chain_line
        own = _v2_norm(_v2_sub(b, a))
        if abs(own[0] * unit[0] + own[1] * unit[1]) > 0.99:
            ta = (a[0] - anchor[0]) * unit[0] + (a[1] - anchor[1]) * unit[1]
            tb = (b[0] - anchor[0]) * unit[0] + (b[1] - anchor[1]) * unit[1]
            a = _v2_add(anchor, _v2_scale(unit, ta))
            b = _v2_add(anchor, _v2_scale(unit, tb))
    screen_axis = _v2_norm(_v2_sub(b, a))
    if screen_axis == (0.0, 0.0):
        return None, 0.0
    dirs = _axis_screen_dirs(proj)
    cands = [_v2_scale(dirs[i], sign)
             for i in range(3) if i not in span_axes
             for sign in (1.0, -1.0)]
    cands = [d for d in cands
             if abs(d[0] * screen_axis[0] + d[1] * screen_axis[1]) < 0.95]
    if not cands:
        perp = _v2_perp(screen_axis)
        cands = [perp, _v2_scale(perp, -1.0)]
    away = _v2_norm(_v2_sub(_v2_mid(a, b), draw_centre))
    best, best_score = None, 0.0
    for direction in cands:
        geom = _plan_dim_geometry(canvas, a, b, direction, offset_mm, text,
                                  text_pos=text_pos)
        # 链连续命中：与相邻档同侧——延伸线重叠是正确图面（一根延伸线
        # 两档共用），豁免其碰撞。
        hit = prefer is not None and direction[0] * prefer[0] + direction[1] * prefer[1] > 0.99
        score = _score_dim_geometry(canvas, geom, away, ignore_ext=hit)
        if hit:
            # 用户定稿：链档必须共线共方向——prefer 位直接采用，不再与
            # 反侧比分（"开阔侧"偏好、延伸线/箭头相接的轻碰与断链相比
            # 都不值一提）；只有文字放不下（压 label 框/压已有线段）或
            # 出界这类不可读硬碰撞才回退普通评分。硬碰撞先试同线换位
            # （见 _chain_text_alt）：文本挪开即化解，不值得为此断链。
            if _dim_text_blocked(canvas, geom):
                alt = _chain_text_alt(canvas, geom, text, a, b, direction,
                                      offset_mm)
                if alt is not None:
                    geom = alt
                    score = _score_dim_geometry(canvas, alt, away,
                                                ignore_ext=True)
            if not _dim_text_blocked(canvas, geom):
                return geom, score - 0.75
            score -= 0.75
        if best is None or score < best_score:
            best, best_score = geom, score
    return best, best_score


def _chain_text_alt(canvas: _Canvas, geom: dict, text: str, a: Vec2, b: Vec2,
                    direction: Vec2, offset_mm: float) -> dict | None:
    """链档文本硬碰撞时的同线换位（不动尺寸线本体，共线不受影响）。

    outside：near/far 互换（落到空的尾线端）；mid（两端都被接站中点）
    被撞时先沿轴滑一个文本宽（引线斜连中点，仍不占任何一端——31051 的
    907|106 两个 mid 同线互撞），滑不动再依次退 far、near 兜底。
    leader：文本由引线连回线中点，中点处被邻档文本占住时沿轴滑一个
    文本宽，引线自然拉长（39003 的 229 与变径档 140 的文本同点互压）。
    inline：文本嵌线内缺口中点，被引线等穿线时缺口沿轴滑一个文本宽
    （39003 的 2382 文本被焊点引线穿过，滑动即避）。
    """
    canvas.pdf.set_font("Helvetica", size=_DIM_FONT)
    tw = canvas.pdf.get_string_width(text)
    if geom["style"] == "outside":
        cands: list[dict] = []
        if geom["text_pos"] == "mid":
            for sign in (1.0, -1.0):
                alt = dict(geom)
                centre = _v2_add(geom["text_centre"],
                                 _v2_scale(geom["axis"], sign * (tw + 2.5)))
                alt["text_centre"] = centre
                alt["baseline"] = _v2_sub(
                    centre, _v2_scale(geom["up"], _DIM_CAP / 2))
                alt["text_box"] = _skew_text_box(alt["baseline"], tw,
                                                 _DIM_CAP, geom["along"],
                                                 geom["up"])
                cands.append(alt)
        pos = {"near": ["far"], "far": ["near"],
               "mid": ["far", "near"]}[geom["text_pos"]]
        cands.extend(_plan_dim_geometry(canvas, a, b, direction, offset_mm,
                                        text, text_pos=p)
                     for p in pos)
        for alt in cands:
            if not _dim_text_blocked(canvas, alt):
                return alt
        return None
    if geom["style"] == "leader":
        for sign in (1.0, -1.0):
            alt = dict(geom)
            centre = _v2_add(geom["text_centre"],
                             _v2_scale(geom["axis"], sign * (tw + 2.5)))
            alt["text_centre"] = centre
            alt["baseline"] = _v2_sub(centre,
                                      _v2_scale(geom["up"], _DIM_CAP / 2))
            alt["text_box"] = _skew_text_box(alt["baseline"], tw, _DIM_CAP,
                                             geom["along"], geom["up"])
            if not _dim_text_blocked(canvas, alt):
                return alt
    if geom["style"] == "inline":
        for sign in (1.0, -1.0):
            alt = _plan_dim_geometry(canvas, a, b, direction, offset_mm, text,
                                     gap_shift=sign * (tw + 2.5))
            if not _dim_text_blocked(canvas, alt):
                return alt
    return None


def _dim_text_blocked(canvas: _Canvas, geom: dict) -> bool:
    """链档文本框是否硬碰撞：压 label 框、压已有线段或出界。

    线段判穿用文本自身平面 OBB（SAT）而非直立外接框：斜文本的直立框
    四角是空白区，邻档共线尾线伸进空角并未压到字——AABB 误判碰撞会把
    mid 文本逼离中位（15077 的 103 被 66 尾线逼到 near）。OBB 是 AABB
    的内接矩形，判穿只会更宽松，不会新增碰撞。
    """
    tb = geom["text_box"]
    for box in canvas.label_boxes:
        if _boxes_overlap(tb, box, 0.3):
            return True
    if canvas.segments:
        canvas.pdf.set_font("Helvetica", size=_DIM_FONT)
        tw = canvas.pdf.get_string_width(geom["text"])
        # 注意不可用网格预筛：_seg_hits_obb 是不完备 3 轴 SAT（故意宽
        # 松），True 不保证 AABB 重叠，AABB 预筛会漏段翻转 bool 结果
        for seg in canvas.segments:
            if _seg_hits_obb(seg[0], seg[1], geom["text_centre"],
                             geom["along"], tw / 2 + 0.2,
                             _DIM_CAP / 2 + 0.2):
                return True
    if canvas.bounds is not None:
        bx, by, bw, bh = canvas.bounds
        return (tb[0] < bx or tb[1] < by
                or tb[0] + tb[2] > bx + bw or tb[1] + tb[3] > by + bh)
    return False


# 偏心变径大小端同轴面对判定的距离上限：(D-D')/2 量级，DN600→DN150
# 也只到 225mm；取 150 覆盖常规口径跳档。
_ECC_ALIAS_MM = 150.0


def _ecc_same_face(a: Vec3, b: Vec3) -> bool:
    """两点是否为偏心变径的大小端同轴面对（非精确重合、距在偏心量级）。

    变径体长档（coaxial）的远端点取在大端轴上（轴向投影），远端腿档
    的地标在小端轴上：轴向位置相同、横向差一个偏心量。
    """
    return 1e-6 < geometry.dist(a, b) <= _ECC_ALIAS_MM


def _chain_reducer_groups(dims: list[Dimension]) -> list[Dimension]:
    """偏心变径链聚组重排：[近端腿档, 变径体长档, 远端腿档] 连续绘制。

    dims 按 spool 走，远端腿档常先于变径档生成（31051 分支 B 原序
    5699→124→127）。方向注册表是绘制序的函数：先画的远端腿档拿不到
    后画变径档注册的方向，链在变径处断开。聚组插到三档原序最早处：
    近端腿先定方向，变径档共享端点继承并向远端腿档注册（后者经偏心
    别名查到），链条连成一条线。孤立变径档（找不到腿档）保持原序。
    近端无腿档时反序 [远端腿, 变径档]：方向从链上经远端腿档流入本体档。
    """
    if not any(d.coaxial for d in dims):
        return dims
    pos_of = {id(d): i for i, d in enumerate(dims)}

    def key(p: Vec3) -> tuple:
        return tuple(round(v, 3) for v in p)

    def first_sharer(point: Vec3, skip: Dimension) -> Dimension | None:
        for d in dims:
            if d is skip:
                continue
            if key(d.p_from) == key(point) or key(d.p_to) == key(point):
                return d
        return None

    grouped: dict[int, list[Dimension]] = {}
    taken: set[int] = set()
    for c in dims:
        if not c.coaxial or id(c) in taken:
            continue
        near = first_sharer(c.p_from, c)
        far = first_sharer(c.p_to, c)
        if far is None:
            for d in dims:
                if d is c or d.coaxial:
                    continue
                if _ecc_same_face(c.p_to, d.p_from) \
                        or _ecc_same_face(c.p_to, d.p_to):
                    far = d
                    break
        group = [d for d in (near, c, far) if d is not None]
        if near is None and far is not None:
            # 近端无腿档（链在本档近端止步）：远端腿档先画——它从链上
            # 带着 prefer，本档经共享端点键（或端面反查）继承同一方向；
            # 本体档打头则无人可继承、自行翻边（15077 的 89 翻到链对侧）。
            group = [far, c]
        if len(group) < 2 or any(id(d) in taken for d in group):
            continue
        pos = min(pos_of[id(d)] for d in group)
        if pos in grouped:
            continue
        grouped[pos] = group
        taken.update(id(d) for d in group)
    if not grouped:
        return dims
    out: list[Dimension] = []
    emitted: set[int] = set()
    for i, d in enumerate(dims):
        for g in grouped.get(i, []):
            if id(g) not in emitted:
                out.append(g)
                emitted.add(id(g))
        if id(d) not in emitted:
            out.append(d)
            emitted.add(id(d))
    return out


def _dim_chains(dims: list[Dimension], proj: Projector,
                ecc_alias: dict[tuple, tuple]) -> list[list[Dimension]]:
    """把同一 leg 链上的档归组：组内保绘制序（先画者为首），组间按首档序。

    链是 dims.py 的世界性质——同一 leg 上相邻 landmark 对，世界端点严格
    共线，原始投影（无 snap、无符号位移，含 warp）方向近平行。分组判据：
    端点键（round-3，经偏心别名归一——变径体长档端面与腿档垂足在
    _ECC_ALIAS_MM 圈内合一）共享 + 原始投影方向近平行（|cos|>0.99）。
    拐角折线链（15077 的 193→820→1180）跨方向共享端点，被近平行测试排
    除、各自独立定线。组内先画成功的档定链线、后续成员直接继承（取代
    chain_lines 的跨档注册/查询传递）；_plan_best_dim 内的护栏继续兜底
    个别档 snap 位移过大（偏离链线 >8°）不归线的情形。
    """
    axes: list[Vec2 | None] = []
    keys: list[set[tuple]] = []
    for d in dims:
        ra = proj.page(d.p_from, apply_offset=False)
        rb = proj.page(d.p_to, apply_offset=False)
        u = _v2_norm(_v2_sub(rb, ra))
        axes.append(u if u != (0.0, 0.0) else None)
        ks = set()
        for p in (d.p_from, d.p_to):
            k = tuple(round(v, 3) for v in p)
            ks.add(ecc_alias.get(k, k))
        keys.append(ks)
    parent = list(range(len(dims)))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    by_key: dict[tuple, list[int]] = {}
    for i, ks in enumerate(keys):
        for k in ks:
            by_key.setdefault(k, []).append(i)
    for bucket in by_key.values():
        for i, j in zip(bucket, bucket[1:]):
            if axes[i] is None or axes[j] is None:
                continue
            if abs(axes[i][0] * axes[j][0]
                   + axes[i][1] * axes[j][1]) > 0.99:
                ri, rj = find(i), find(j)
                if ri != rj:
                    # 并查集根恒取小号：组首 = 绘制序最先的成员
                    parent[max(ri, rj)] = min(ri, rj)
    groups: dict[int, list[int]] = {}
    for i in range(len(dims)):
        groups.setdefault(find(i), []).append(i)
    return [[dims[i] for i in idxs] for _r, idxs in sorted(groups.items())]


def _goalpost_pieces(a: Vec2, b: Vec2,
                     segments: list[tuple[Vec2, Vec2]]) -> list[tuple[Vec2, Vec2]]:
    """Trim a goalpost against near-parallel strokes it would duplicate.

    An equipment nozzle's face bar is centred on the gasket face -- exactly
    where a "to equipment face" dimension's endpoint sits -- and often runs
    the same direction as that end's goalpost. Drawing both puts two lines
    0.05mm apart on the sheet. The bar already serves as the extension
    line, so the goalpost draws only the part the bar does not cover.
    Perpendicular structures (pipes, elbow legs) are never parallel enough
    to trim, so ordinary goalposts pass through untouched.
    """
    ab = _v2_sub(b, a)
    length = _v2_len(ab)
    if length <= 1e-6:
        return [(a, b)]
    u = (ab[0] / length, ab[1] / length)
    cuts: list[tuple[float, float]] = []
    for s, e in segments:
        se = _v2_sub(e, s)
        sl = _v2_len(se)
        if sl <= 1e-6:
            continue
        v = (se[0] / sl, se[1] / sl)
        if abs(u[0] * v[0] + u[1] * v[1]) < 0.98:
            continue                      # not near-parallel
        if not _segs_close(a, b, s, e, 0.3):
            continue                      # not alongside it
        t1 = (s[0] - a[0]) * u[0] + (s[1] - a[1]) * u[1]
        t2 = (e[0] - a[0]) * u[0] + (e[1] - a[1]) * u[1]
        lo, hi = min(t1, t2), max(t1, t2)
        if hi > 0.1 and lo < length - 0.1:
            cuts.append((max(lo, 0.0), min(hi, length)))
    if not cuts:
        return [(a, b)]
    cuts.sort()
    pieces: list[tuple[Vec2, Vec2]] = []
    start = 0.0
    for lo, hi in cuts:
        if lo > start + 0.1:
            pieces.append((_v2_add(a, _v2_scale(u, start)),
                           _v2_add(a, _v2_scale(u, lo))))
        start = max(start, hi)
    if start < length - 0.1:
        pieces.append((_v2_add(a, _v2_scale(u, start)), b))
    return pieces


def _render_dim(canvas: _Canvas, geom: dict) -> None:
    """Draw one planned dimension: goalposts, line, arrows, leader, text.

    Extension bars and leader use ``record=False`` (they lie along the run);
    the measured line and text box are recorded so later labels avoid them.
    """
    for e in geom["ext"]:
        # 近旁段预筛（_SegGrid，AABB 外扩 trim 容差 0.3mm）：近平行剪除只
        # 发生在延伸线两侧 0.3mm 内；命中按原始段序，cuts 顺序不变
        ex0 = min(e[0][0], e[1][0]) - 0.5
        ey0 = min(e[0][1], e[1][1]) - 0.5
        ex1 = max(e[0][0], e[1][0]) + 0.5
        ey1 = max(e[0][1], e[1][1]) + 0.5
        for p, q in _goalpost_pieces(e[0], e[1],
                                     canvas.segments_in(ex0, ey0, ex1, ey1)):
            canvas.line(p, q, width=0.15, record=False)
    for p, q in geom["segs"]:
        canvas.line(p, q, width=0.2)  # recorded: later dims avoid it
    for tip, direction in geom["arrows"]:
        _draw_arrowhead(canvas, tip, direction)
    edge = _dim_leader_edge(geom)
    if edge is not None and _v2_len(_v2_sub(geom["leader"], edge)) > 0.6:
        canvas.line(edge, geom["leader"], width=0.15, record=False)
    canvas.iso_text(geom["baseline"], geom["text"], _DIM_FONT,
                    geom["along"], geom["up"])
    canvas.label_boxes.append(geom["text_box"])


def _span_axes(proj: Projector, p_from: Vec3, delta: Vec3,
               inch_factor: float) -> list[int]:
    """World axes this dimension genuinely travels along.

    An axis counts when its leg is both a real distance in the model (past
    the modelled-root-gap floor) and long enough on the page to be drawn and
    labelled. The page test uses the projector as-is, so the not-to-scale
    warp is included -- it stretches short legs to at least nts_min_mm, which
    is exactly when an offset box becomes worth drawing.
    """
    base = proj.page(p_from)
    axes: list[int] = []
    for i in range(3):
        if abs(delta[i]) * inch_factor < _MIN_LEG_INCH:
            continue
        leg_end = list(p_from)
        leg_end[i] += delta[i]
        if _v2_len(_v2_sub(proj.page(tuple(leg_end)), base)) >= _MIN_LEG_MM:
            axes.append(i)
    return axes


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
    root -- and the weld pass stamps a 0.9 mm *filled* dot at that same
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
    # 0.9 mm filled dot there, and a box sharing that edge is half swallowed.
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


_SW_SPINE_MM = 2.6      # across the run: the socket shoulder
_SW_ARM_MM = 1.3        # along the run: the socket depth


def _draw_weld_symbol(canvas: _Canvas, proj: Projector, weld: Weld,
                      dot: Vec2, dashed: bool = False) -> None:
    """The symbol for one weld, chosen by joint type.

    A butt weld is a filled dot (the whole joint is the circumference); a
    **socket** weld is a square bracket opening towards the inserted member.
    ``dashed``（空 skey 挂点处的连接焊，用户定稿 2026-12）改画虚线圆环：
    支管焊到主管、模型无主管侧 WELD 记录的示意焊，跨图双写两侧各自编号
    照常。环用 8 段虚线弦近似（dashed 线段通道 PDF/场景/GUI 回放通用，
    ellipse 图元无 dash）。Drawn with ``record=False``: weld symbols sit
    on the run and must not perturb dimension placement.
    """
    if dashed:
        r = 0.9
        n = 8
        pts = [(dot[0] + r * math.cos(2 * math.pi * i / n),
                dot[1] + r * math.sin(2 * math.pi * i / n)) for i in range(n)]
        for a, b in zip(pts, pts[1:] + pts[:1]):
            canvas.dashed(a, b, width=0.4, dash=0.45, record=False)
        return
    if weld.joint != "SW" or weld.insert_toward is None:
        canvas.dot(dot, r=0.9)
        return

    # Along-run direction, measured on the page so the NTS warp and skew are
    # already baked in, pointing at the member that goes into the socket.
    along = _v2_norm(_v2_sub(proj.page(weld.insert_toward), dot))
    if along == (0.0, 0.0):
        canvas.dot(dot, r=0.9)
        return
    across = _iso_cross_dir(proj, along)
    half = _SW_SPINE_MM / 2
    spine_a = _v2_add(dot, _v2_scale(across, half))
    spine_b = _v2_add(dot, _v2_scale(across, -half))
    arm = _v2_scale(along, _SW_ARM_MM)
    canvas.polyline([_v2_add(spine_a, arm), spine_a, spine_b,
                     _v2_add(spine_b, arm)], width=0.5, record=False)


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
        from .asc_symbols import find_symbol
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


def _draw_dimension(canvas: _Canvas, proj: Projector, dim: Dimension,
                    units_coords: str, draw_centre: Vec2, *,
                    prefer: Vec2 | None = None,
                    chain_line: tuple[Vec2, Vec2] | None = None,
                    text_pos: str = "near") -> tuple[bool, Vec2 | None,
                                                     tuple[Vec2, Vec2] | None]:
    """Draw one dimension. False when it was inferred but could not be drawn.

    A dropped dimension used to be a bare `return`. It still went into
    `RenderResult.dimensions` and still got written to the sidecar with a
    real value, so the only evidence that a number was missing from the sheet
    was noticing the gap by eye. The caller now turns a False into a warning.

    返回 (是否画出, 实际选用的偏移方向, 链线)。偏移盒档无单一方向，后两者
    返回 None。调用循环把方向注册到共享端点上（相邻档经端点键继承同侧，
    拐角处也传递）；链线由链分组消费——组内先画成功的档定线，后续成员
    直接继承归线（见 _dim_chains），链条在图面上是连续共线的一串（用户
    定稿：变径处链条分档、标注保持连续；链档必须共线共方向），而不是
    逐档各自选边。``chain_line``：继承的链线（锚点空间的 (锚点, 轴向)），
    传给 _plan_best_dim 做端点归线投影。``text_pos``：outside 短跨文本
    站位（near/far/mid），见 _plan_best_dim。
    """
    delta = tuple(t - f for f, t in zip(dim.p_from, dim.p_to))
    span_axes = _span_axes(proj, dim.p_from, delta,
                           coord_to_inch_factor(units_coords))
    if not span_axes:
        return False, None, None  # nothing measurable at this scale
    # Magnitude only: the side is chosen by collision scoring, and an
    # explicit sidecar offset_mm of 0 (flush on the run) is honoured.
    offset_mm = abs(dim.offset_mm)
    if len(span_axes) >= 2 and not dim.text:
        _draw_offset_box(canvas, proj, dim, delta, span_axes,
                         units_coords, draw_centre, offset_mm)
        return True, None, None
    # Axis-aligned (or overridden-text) segment: one dimension.
    geom, _ = _plan_best_dim(canvas, proj, dim.p_from, dim.p_to,
                             dim.computed_text(units_coords),
                             offset_mm, span_axes, draw_centre,
                             coaxial=dim.coaxial, prefer=prefer,
                             chain_line=chain_line, text_pos=text_pos)
    if geom is None:
        return False, None, None  # both ends project to the same page point
    _render_dim(canvas, geom)
    # 链线用锚点空间（未加 offset）的 a——后档端点投影归线后再各自加
    # offset，档线才落在同一条直线上。
    return True, geom["direction"], (geom["a"], geom["axis"])


def _offset_box_corners(p_from: Vec3, delta: Vec3,
                        axes: list[int]) -> dict[frozenset, Vec3]:
    """Corners of the offset rectangle/cuboid, keyed by the set of axes
    already applied: 4 corners for two axes, 8 for three."""
    corners: dict[frozenset, Vec3] = {}
    for bits in range(1 << len(axes)):
        applied = frozenset(ax for n, ax in enumerate(axes) if bits >> n & 1)
        pt = list(p_from)
        for ax in applied:
            pt[ax] += delta[ax]
        corners[applied] = tuple(pt)
    return corners


def _offset_box_edges(corners: dict[frozenset, Vec3]) -> list[tuple[Vec3, Vec3]]:
    """Box edges connect corners whose applied-axis sets differ by one axis."""
    keys = list(corners)
    return [(corners[ka], corners[kb])
            for i, ka in enumerate(keys) for kb in keys[i + 1:]
            if len(ka ^ kb) == 1]


def _gauss_solve(m: list[list[float]], v: list[float]) -> list[float]:
    """Gaussian elimination with partial pivoting; singular columns give 0."""
    n = len(v)
    for col in range(n):
        piv = max(range(col, n), key=lambda r: abs(m[r][col]))
        m[col], m[piv] = m[piv], m[col]
        v[col], v[piv] = v[piv], v[col]
        if abs(m[col][col]) < 1e-12:
            continue
        for r in range(col + 1, n):
            f = m[r][col] / m[col][col]
            for c in range(col, n):
                m[r][c] -= f * m[col][c]
            v[r] -= f * v[col]
    x = [0.0] * n
    for r in range(n - 1, -1, -1):
        s = v[r] - sum(m[r][c] * x[c] for c in range(r + 1, n))
        x[r] = s / m[r][r] if abs(m[r][r]) > 1e-12 else 0.0
    return x


def _register_offset_box_pages(proj: Projector, p_from: Vec3, delta: Vec3,
                               axes: list[int], corners: dict) -> dict:
    """offset 盒统一角点映射，注册进 point_offsets 并返回旧值供恢复。

    派生角点各自走 offset_nearest 回退时最近点/σ 基准不一，虚线矩形会
    变梯形（一条边不沿轴测方向）。改为以实际两端页面位置 A/B 为锚，
    把 B-A 按各轴 raw 投影向量最小二乘分解（2 轴不共线即精确解），
    角点 = A + 已施轴分量之和——盒边严格沿轴测方向且两端贴实际点。
    按比例/无变形时分解精确（系数全 1），注册 offset 为 0，行为不变。
    """
    p_to = tuple(p_from[k] + delta[k] for k in range(3))
    a, b = proj.page(p_from), proj.page(p_to)
    r0 = proj.raw(p_from)
    basis = []
    for ax in axes:
        p1 = list(p_from)
        p1[ax] += delta[ax]
        r1 = proj.raw(tuple(p1))
        basis.append(((r1[0] - r0[0]) * proj.scale,
                      (r1[1] - r0[1]) * proj.scale))
    d = _v2_sub(b, a)
    n = len(axes)
    ata = [[sum(basis[i][k] * basis[j][k] for k in range(2))
            for j in range(n)] for i in range(n)]
    atd = [sum(basis[i][k] * d[k] for k in range(2)) for i in range(n)]
    for i in range(n):
        ata[i][i] += 1e-9
    coeff = _gauss_solve(ata, atd)
    saved = {}
    for key, w in corners.items():
        target = a
        for i, ax in enumerate(axes):
            if ax in key:
                target = _v2_add(target, _v2_scale(basis[i], coeff[i]))
        rp = proj.raw(w)
        raw_page = (rp[0] * proj.scale + proj.offset[0],
                    rp[1] * proj.scale + proj.offset[1])
        saved[w] = proj.point_offsets.get(w)
        proj.point_offsets[w] = (target[0] - raw_page[0],
                                 target[1] - raw_page[1])
    return saved


def _draw_offset_box(canvas: _Canvas, proj: Projector, dim: Dimension,
                     delta: Vec3, axes: list[int], units_coords: str,
                     draw_centre: Vec2, offset_mm: float) -> None:
    """Skew dimension: dashed offset rectangle (2 axes) or cuboid (3 axes),
    dimensioning each axis-aligned leg of the least-collision corner path.

    The box is the whole point of the callout -- it is what tells a fitter
    the run rolls -- so it is drawn before anything can fail, and every leg
    of the winning corner path is dimensioned even if one of them ends up
    crowded. ``axes`` has already been vetted for page-visible length, so
    no edge here is a hairline.
    """
    corners = _offset_box_corners(dim.p_from, delta, axes)
    saved = _register_offset_box_pages(proj, dim.p_from, delta, axes, corners)
    try:
        for e3a, e3b in _offset_box_edges(corners):
            a, b = proj.page(e3a), proj.page(e3b)
            if _v2_len(_v2_sub(b, a)) > 0.4:
                canvas.dashed(a, b, width=0.22, dash=1.4, record=True)

        def leg_text(ax: int) -> str:
            return format_length(abs(delta[ax]), units_coords)

        best_order: tuple[int, ...] | None = None
        best_cost = 0.0
        for order in permutations(axes):
            cost, applied, prev = 0.0, frozenset(), dim.p_from
            for ax in order:
                nxt = corners[applied | {ax}]
                _, leg_score = _plan_best_dim(canvas, proj, prev, nxt, leg_text(ax),
                                              offset_mm, [ax], draw_centre)
                cost += leg_score
                applied, prev = applied | {ax}, nxt
            if best_order is None or cost < best_cost:
                best_order, best_cost = order, cost

        # Draw the winning path leg by leg, re-picking each leg's side so a leg
        # also avoids the legs already drawn before it.
        applied, prev = frozenset(), dim.p_from
        for ax in best_order or ():
            nxt = corners[applied | {ax}]
            geom, _ = _plan_best_dim(canvas, proj, prev, nxt, leg_text(ax),
                                     offset_mm, [ax], draw_centre)
            if geom is not None:
                _render_dim(canvas, geom)
            applied, prev = applied | {ax}, nxt
    finally:
        for w, old in saved.items():
            if old is None:
                proj.point_offsets.pop(w, None)
            else:
                proj.point_offsets[w] = old


def _draw_arrowhead(canvas: _Canvas, tip: Vec2, direction: Vec2) -> None:
    """An arrowhead at ``tip`` whose barbs run back along ``direction``."""
    perp = _v2_perp(direction)
    base = _v2_add(tip, _v2_scale(direction, _ARROW_MM))
    canvas.polyline([
        _v2_add(base, _v2_scale(perp, _ARROW_HALF_MM)), tip,
        _v2_add(base, _v2_scale(perp, -_ARROW_HALF_MM)),
    ], width=0.2, record=False)


# ---------------------------------------------------------------------------
# BOM / tables / furniture


def _bom_class(comp: Component) -> str:
    """Material class for accounting: the record type, except that a flange
    shipped as a COUPLING/OTHER record is counted as the flange it is."""
    if looks_like_flange(comp.type, comp.description, comp.skey):
        return "FLANGE"
    return classify(comp.type, comp.skey)


def _bom_key(comp: Component, cls: str | None = None) -> tuple:
    """BOM aggregation key: (class, item-code, lowercase description)."""
    if cls is None:
        cls = _bom_class(comp)
    return (cls, comp.item_code or "?",
            (comp.description or "").strip().lower())


def _bom_row_key(comp: Component, materials: dict[str, str],
                 pipe_codes: set[str] | None = None) -> tuple | None:
    """该组件是否进 BOM；进则返回行 key，不进返回 None。

    与 _build_bom 同一过滤（单一来源），分页装箱也用它估每页行数。
    pipe_codes：本文档作管道计的 ITEM-CODE 集——弯制整管的弯段记录
    （ELBOW 类、料号属管材）按 PIPE 重分类并入管材行。
    """
    cls = _bom_class(comp)
    if cls in ("CONNECTION", "MESSAGE", "GAP"):
        return None
    if comp.material_excluded():
        return None  # 双写边界段的对侧副本（CONTINUATION 件及其副料）：画但不计料
    if is_weld_coupling(comp.type, comp.description, comp.skey):
        return None  # welds are counted in the weld table, not the BOM
    if cls == "WELD" and not comp.item_code:
        return None  # 焊缝记录无料号时不进 BOM（避免图面/材料表出现 "?" 气球）
    _cu = comp.type.upper().replace("_", "-")
    if _cu.startswith("FLOW-ARROW") or (
            (comp.skey or "").upper() == "FLOW" and cls == "OTHER"):
        return None  # 流向箭头是图面符号（SKEY FLOW 曾被 FL 前缀误判为法兰），不进 BOM
    # Resolved the same way the row's own description is, below: plenty of
    # exports name the part only in the MATERIALS table.
    desc = comp.description or materials.get(comp.item_code or "", "")
    if is_annotation_symbol(comp.type, desc, comp.skey):
        return None  # a slope arrow is a drawing mark, not material
    if cls == "ELBOW" and pipe_codes and comp.item_code in pipe_codes:
        cls = "PIPE"  # 弯制整管的弯段：并入同料号管材行，不单列弯头
    return _bom_key(comp, cls)


def _build_bom(doc: PcfDocument, comps: list[tuple[Component, str]]) -> dict:
    """Aggregate the material list: one row per (_bom_key, code, description).

    Bent-pipe elbow records fold into the matching pipe row; row order is
    document order (balloons number rows 1..N, see _bom_row_key for the
    full admission rules).
    """
    inch_factor = coord_to_inch_factor(doc.units_coords)
    materials = doc.materials_descriptions()
    # 弯制整管：弯段记录（ELBOW 类）的料号与直管相同 → 并入管材行
    pipe_codes = {c.item_code for c, _ in comps
                  if c.item_code and _bom_class(c) == "PIPE"}
    rows: dict[tuple, dict] = {}
    order = 0
    for idx, (comp, _ref) in enumerate(comps):
        cls = _bom_class(comp)
        merged_bend = cls == "ELBOW" and comp.item_code in pipe_codes
        if merged_bend:
            cls = "PIPE"
        if _bom_row_key(comp, materials, pipe_codes) is None:
            continue
        key = _bom_key(comp, cls)
        row = rows.get(key)
        if row is None:
            bore = comp.bore
            nps = format_bore(bore, doc.units_bore) if bore else ""
            description = comp.description or materials.get(comp.item_code or "", "") \
                or comp.type
            row = rows[key] = {
                # 气球/BOM 项号固定用行顺序号（Isogen 惯例），料号存入 code 列
                "order": order, "item": str(order + 1), "code": comp.item_code or "",
                "description": description, "nps": nps, "class": cls,
                "qty": 0, "length_in": 0.0, "weight": 0.0,
                "_callout_ids": set(), "_ucis": set(),
            }
            order += 1
        if not merged_bend:
            row["qty"] += 1  # 弯段是整管的弧段不是独立件：不增数量
        row["_callout_ids"].add(idx)
        if comp.uci:
            row["_ucis"].add(comp.uci)
        if comp.weight:
            row["weight"] += comp.weight
        if cls == "PIPE":
            if merged_bend:
                # 弯段按弧长入账（R·θ），端点弦距会低估材料
                row["length_in"] += bend_arc_len(comp) * inch_factor
            else:
                eps = comp.end_points
                if len(eps) >= 2:
                    row["length_in"] += eps[0].distance_to(eps[1]) * inch_factor
    return rows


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
                      occupied: list[Vec2] | None = None) -> tuple[Vec2, Vec2]:
    """One square or rectangular callout box with a leader to the run.

    The single style for **everything the shop has to identify** -- a fitting's
    item number and a cut piece's label alike: same kind of mark, one convention.
    Every callout stands clear of the centreline and points at its run -- bare
    labels force proximity-inference, which fails on busy sheets or wherever
    the warp brings two runs close.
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
            anchor_cost=lambda p: _crowding_cost(p, occupied or []))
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
        canvas.pdf.set_line_width(0.3)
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
        occupied = [p for i, p in anchors.items() if i != idx] + dots
        with canvas.tagged("callout", label):
            anchor, pos = _draw_callout_box(
                canvas, anchor, label, draw_centre,
                options=_pipe_anchor_options(comp, proj) or [anchor],
                occupied=occupied)
        callouts.append(Callout(
            item=label, kind="pipe", x_mm=round(pos[0], 2), y_mm=round(pos[1], 2),
            anchor_x_mm=round(anchor[0], 2), anchor_y_mm=round(anchor[1], 2),
            leadered=True))

    # -- pass 2: material item-number callouts ------------------------------
    # 垫片/螺栓优先并入任一端实际相邻的法兰（顺序“法兰/螺栓/垫片”）；两端都
    # 没有法兰时不并入阀门、三通等父件，单独出“螺栓/垫片”球标。
    flanges = [(i, comp) for i, (comp, _ref) in enumerate(comps)
               if looks_like_flange(comp.type, comp.description, comp.skey)]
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
        near_flange = next((
            i for i, flange in flanges
            if any(geometry.dist(p.xyz, q.xyz) <= tolerance
                   for p in child_points for q in flange.all_points())
        ), None)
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
            anchor_x_mm=round(anchor[0], 2), anchor_y_mm=round(anchor[1], 2),
            leadered=True))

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
            anchor_x_mm=round(anchor[0], 2), anchor_y_mm=round(anchor[1], 2),
            leadered=True))

    return callouts


def _draw_notes(canvas: _Canvas, notes: list[str], region: tuple) -> None:
    """Numbered NOTES block, top-left of the drawing region (under the north
    arrow). Its box is registered so dimensions and callouts route around it."""
    rx, ry, _rw, _rh = region
    x, y = rx + 2.0, ry + 22.0
    pdf = canvas.pdf
    pdf.set_font("Helvetica", style="B", size=6.5)
    pdf.text(x, y, "NOTES:")
    width = pdf.get_string_width("NOTES:")
    line_h = 3.0
    pdf.set_font("Helvetica", size=6.0)
    for n, note in enumerate(notes, start=1):
        text = f"{n}. {note}"[:70]
        pdf.text(x, y + n * line_h, text)
        width = max(width, pdf.get_string_width(text))
    canvas.label_boxes.append(
        (x - 1.0, y - 2.6, width + 2.0, line_h * len(notes) + 3.6))


def _draw_nts_stamp(canvas: _Canvas, region: tuple) -> None:
    """Bold NOT TO SCALE stamp, bottom-left of the drawing area. Its box is
    registered so callouts and dimensions route around it."""
    rx, ry, _rw, rh = region
    pdf = canvas.pdf
    text = "NOT TO SCALE"
    pdf.set_font("Helvetica", style="B", size=8.5)
    width = pdf.get_string_width(text)
    x, y = rx + 2.0, ry + rh - 2.5
    pdf.text(x, y, text)
    canvas.label_boxes.append((x - 1.0, y - 4.0, width + 2.0, 5.5))


def _draw_overflow_warning(canvas: _Canvas, draw_region: tuple, which: str) -> None:
    """Loud banner: a table was cut off, so the sheet must be split."""
    pdf = canvas.pdf
    rx, ry, rw, rh = draw_region
    text = f"{which} CUT OFF - SPLIT THIS SHEET"
    box_w, box_h = 100.0, 8.5
    bx = rx + (rw - box_w) / 2
    by = ry + 1.5
    with pdf.local_context():
        pdf.set_fill_color(214, 40, 40)
        pdf.set_draw_color(150, 0, 0)
        pdf.set_line_width(0.7)
        pdf.rect(bx, by, box_w, box_h, style="DF")
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", style="B", size=10.0)
        tw = pdf.get_string_width(text)
        pdf.text(bx + (box_w - tw) / 2, by + box_h / 2 + 1.6, text)


def _draw_border(canvas: _Canvas, page_w: float, page_h: float, border: float) -> None:
    """Sheet frame: inner border plus its outer trim line."""
    pdf = canvas.pdf
    pdf.set_line_width(0.7)
    pdf.rect(border, border, page_w - 2 * border, page_h - 2 * border)
    pdf.set_line_width(0.25)
    pdf.rect(border - 1.6, border - 1.6, page_w - 2 * border + 3.2,
             page_h - 2 * border + 3.2)


def _draw_north_arrow(canvas: _Canvas, proj: Projector, at: Vec2) -> None:
    """North arrow: shaft along the projected north, "N" beyond the tip."""
    angle = math.radians(proj.north_arrow_angle())
    tip = (at[0] + 6.0 * math.cos(angle), at[1] - 6.0 * math.sin(angle))
    canvas.line(at, tip, width=0.4)
    direction = _v2_norm(_v2_sub(tip, at))
    _draw_arrowhead(canvas, tip, _v2_scale(direction, -1.0))
    canvas.text((tip[0] + direction[0] * 3, tip[1] + direction[1] * 3 + 1.0), "N", size=8.0)


# BOM 面板几何（与 _draw_bom_panel 内的魔数一一对应，装箱容量估算共用）
_BOM_ROW_MM = 3.0        # BOM/切割表行高
_BOM_HEAD_MM = 9.4       # 面板头(cursor=y+4,+2.0)+表头(+3.4)
_BOM_TAIL_MM = 8.0       # 无切割表时行区底部保留
_CUT_HEAD_MM = 10.2      # CUT LIST 标题(+3.0+4.0)+表头(+3.2)
_CUT_TAIL_MM = 12.0      # 切割表行区底部保留（含 WELDS 摘要）
_CUT_BAND_MM = 30.0      # 带切割表时 BOM 行区的底部总预留（旧版魔数 30）


def _bom_capacity(region_h: float, show_cut_table: bool) -> int:
    """单页 BOM 行容量估算（分页装箱约束，取整保守）。"""
    head = _BOM_HEAD_MM + (_CUT_HEAD_MM if show_cut_table else 0.0)
    tail = _CUT_TAIL_MM if show_cut_table else _BOM_TAIL_MM
    return max(4, int((region_h - head - tail) / _BOM_ROW_MM))


def _bom_panel_pages(n_rows: int, n_cuts: int, h: float,
                     show_cut_table: bool) -> list[tuple[int, int, int, int]]:
    """BOM 面板行分片的唯一权威：材料表满自动续页的预判与绘制共用。

    返回 [(bom_lo, bom_hi, cut_lo, cut_hi), ...]——第 0 片对应主图页面板，
    其后每片对应一张"材料表续"页（同面板几何，从上片截断处继续）。
    精确模拟旧版逐行绘制的 cursor 判定（含截断时 "..." 占 3mm 挤压后续
    切割行空间的效果），保证分片边界与实际绘制完全一致。
    """
    tail = _CUT_BAND_MM if show_cut_table else _BOM_TAIL_MM
    pages: list[tuple[int, int, int, int]] = []
    bom_lo = cut_lo = 0
    for _ in range(10000):
        slots_bom = max(0, int((h - _BOM_HEAD_MM - tail) // _BOM_ROW_MM) + 1)
        bom_hi = min(bom_lo + slots_bom, n_rows)
        bom_trunc = bom_hi < n_rows
        cursor = _BOM_HEAD_MM + _BOM_ROW_MM * (bom_hi - bom_lo)
        if bom_trunc:
            cursor += _BOM_ROW_MM       # "..." 占位，挤压后续切割行空间
        cut_hi = cut_lo
        if show_cut_table and n_cuts:
            slots_cut = int((h - _CUT_TAIL_MM - cursor - _CUT_HEAD_MM)
                            // _BOM_ROW_MM) + 1
            cut_hi = min(cut_lo + max(0, slots_cut), n_cuts)
        if (n_rows or n_cuts) and bom_hi == bom_lo and cut_hi == cut_lo:
            # 病态小面板（一行都装不下）防死循环：该片强制各含 1 行不丢行；
            # 正常面板 BOM 满页挤压切割行 0 行属真实语义，不受影响
            bom_hi = bom_lo + 1
            if cut_lo < n_cuts:
                cut_hi = cut_lo + 1
        pages.append((bom_lo, bom_hi, cut_lo, cut_hi))
        if bom_hi >= n_rows and cut_hi >= n_cuts:
            return pages
        bom_lo, cut_lo = bom_hi, cut_hi
    return pages


def _ratio_anchors(x: float, w: float, ratios: list[float]) -> list[float]:
    """列宽比例（各列占比、和=1）→ 各列文字锚点。

    首列锚固定 1.5mm 左边距（项号极短，边距不随比例缩放），其余列锚 =
    左分割线 + 0.8mm 内边距——分区条拖出的布局按边界对齐文本。
    """
    anchors = [x + 1.5]
    acc = 0.0
    for r in ratios[:-1]:
        acc += r
        anchors.append(x + acc * w + 0.8)
    return anchors


def _draw_bom_panel(canvas: _Canvas, bom_rows: dict, cut_pieces: list[CutPiece],
                    welds: list[Weld], doc: PcfDocument,
                    x: float, y: float, w: float, h: float,
                    show_cut_table: bool,
                    bom_ratios: list[float] | None = None,
                    cut_ratios: list[float] | None = None,
                    part: int = 0) -> tuple[bool, bool]:
    """Draw the BOM/cut-list panel; return (bom_truncated, cut_truncated).

    ``part`` selects which slice of ``_bom_panel_pages`` to draw: 0 = the
    on-drawing panel, >=1 = a "material list continued" page that resumes
    from the previous slice's truncation point.
    """
    bom_truncated = False
    cut_truncated = False
    pdf = canvas.pdf
    pdf.set_line_width(0.3)
    pdf.line(x, y, x, y + h)

    cursor = y + 4
    metric_qty = is_metric_units(doc.units_coords)
    canvas.text((x + w / 2, cursor), "BILL OF MATERIALS", size=7.5)
    cursor += 2.0

    if bom_ratios and len(bom_ratios) == 4:
        col_item, col_desc, col_nps, col_qty = _ratio_anchors(x, w, bom_ratios)
    else:
        col_item = x + 1.5
        col_desc = x + 9
        col_nps = x + w - 22
        col_qty = x + w - 9

    pdf.set_font("Helvetica", size=5.5)
    pdf.text(col_item, cursor + 2.4, "PC")
    pdf.text(col_desc, cursor + 2.4, "DESCRIPTION")
    pdf.text(col_nps, cursor + 2.4, "NPS")
    pdf.text(col_qty, cursor + 2.4, "QTY")
    cursor += 3.4
    pdf.line(x, cursor, x + w, cursor)

    rows = sorted(bom_rows.values(), key=lambda r: _item_sort_key(r["item"]))
    cuts_sorted = sorted(cut_pieces, key=lambda p: -p.cut_length)
    bom_lo, bom_hi, cut_lo, cut_hi = _bom_panel_pages(
        len(rows), len(cuts_sorted), h, show_cut_table)[part]
    max_desc_chars = max(int((col_nps - col_desc) / 1.55), 8)
    for row in rows[bom_lo:bom_hi]:
        if row["class"] == "PIPE":
            qty = (format_mm(row["length_in"] * 25.4) if metric_qty
                   else format_feet_inches(row["length_in"]))
        else:
            qty = str(row["qty"])
        # 图面 BOM：描述前带料号（项号列已是顺序号）
        desc = row["description"]
        if row["code"]:
            desc = f"{row['code']}  {desc}"
        desc = desc[:max_desc_chars]
        pdf.set_font("Helvetica", size=5.5)
        pdf.text(col_item, cursor + 2.6, str(row["item"]))
        pdf.text(col_desc, cursor + 2.6, desc)
        pdf.text(col_nps, cursor + 2.6, row["nps"])
        pdf.text(col_qty, cursor + 2.6, qty)
        cursor += 3.0
    if bom_hi < len(rows):
        pdf.set_font("Helvetica", size=5.5)
        pdf.text(col_item, cursor + 2.6, "...")
        bom_truncated = True

    if show_cut_table and cut_pieces:
        # 切管表 3 列独立锚点组（默认沿用 BOM 前三列锚，比例给定时解耦）
        if cut_ratios and len(cut_ratios) == 3:
            cut_item, cut_nps, cut_len = _ratio_anchors(x, w, cut_ratios)
        else:
            cut_item, cut_nps, cut_len = col_item, col_desc, col_nps
        cursor += 3.0
        canvas.text((x + w / 2, cursor + 2), "CUT LIST", size=7.0)
        cursor += 4.0
        pdf.set_font("Helvetica", size=5.5)
        pdf.text(cut_item, cursor + 2.4, "CUT")
        pdf.text(cut_nps, cursor + 2.4, "NPS")
        pdf.text(cut_len, cursor + 2.4, "LENGTH")
        cursor += 3.2
        pdf.line(x, cursor, x + w, cursor)
        for piece in cuts_sorted[cut_lo:cut_hi]:
            pdf.text(cut_item, cursor + 2.6, piece.label)
            pdf.text(cut_nps, cursor + 2.6, piece.nps)
            pdf.text(cut_len, cursor + 2.6, piece.cut_length_text(doc.units_coords))
            cursor += 3.0
        if cut_hi < len(cuts_sorted):
            pdf.set_font("Helvetica", size=5.5)
            pdf.text(col_item, cursor + 2.6, "...")
            cut_truncated = True

    # Weld summary at panel bottom.
    counts: dict[str, int] = {}
    for weld in welds:
        counts[weld.label] = counts.get(weld.label, 0) + 1
    if counts:
        summary = "  ".join(f"{label}: {n}" for label, n in sorted(counts.items()))
        canvas.text((x + w / 2, y + h - 2.0), f"WELDS - {summary}", size=6.0)

    return bom_truncated, cut_truncated


def _item_sort_key(item: str):
    """Sort key putting numeric item numbers before anything else."""
    try:
        return (0, int(item), item)
    except (TypeError, ValueError):
        return (1, 0, str(item))


# Field *labels* in the title block stay a step below their values -- the
# hierarchy the block already read with; only values are held to _SHEET_FONT.
_TITLE_LABEL_FONT = 6.5


def _fit_text(pdf, text: str, width_mm: float) -> str:
    """``text`` trimmed to fit ``width_mm`` at the current font, with an ellipsis.

    A fixed character count cannot do this job: it was 52 characters, chosen
    against a 6.5 pt font, and it cut every real drawing number mid-word
    ("...COOLING TOWER-01 02-16-2") while leaving most of the column empty.
    The column is wide; measure it.
    """
    if pdf.get_string_width(text) <= width_mm:
        return text
    ellipsis = "..."
    room = max(0.0, width_mm - pdf.get_string_width(ellipsis))
    cut = text
    while cut and pdf.get_string_width(cut) > room:
        cut = cut[:-1]
    return cut + ellipsis if cut else ""


def _draw_title_block(canvas: _Canvas, doc: PcfDocument, options: RenderOptions,
                      x: float, y: float, w: float, h: float,
                      sheet: tuple[int, int] | None = None) -> None:
    """sheet=(n, m) 时追加 SHEET n/m 字段（NTS 1:1 多页输出），字段网格
    按实际字段数自动分行。"""
    pdf = canvas.pdf
    pdf.set_line_width(0.4)
    pdf.line(x, y, x + w, y)

    logo_w = w * 0.18
    fields_x = x + logo_w + 2

    if options.logo_path and Path(options.logo_path).is_file():
        try:
            pdf.image(options.logo_path, x + 2, y + 2, w=logo_w - 4, h=h - 4,
                      keep_aspect_ratio=True)
        except Exception:
            canvas.text((x + logo_w / 2, y + h / 2), "LOGO", size=8)
    elif options.company_lines:
        for n, line in enumerate(options.company_lines[:4]):
            canvas.text((x + logo_w / 2, y + 5 + n * 4), line, size=6.5)
    pdf.line(x + logo_w, y, x + logo_w, y + h)

    pipeline_refs = ", ".join(p.reference for p in doc.pipelines[:3])
    if len(doc.pipelines) > 3:
        pipeline_refs += f" (+{len(doc.pipelines) - 3})"

    printed_date = options.date or _date.today().isoformat()
    fields = [
        ("PROJECT", options.project), ("JOB", options.job),
        ("LINE", pipeline_refs),
        ("DRAWING NO.", options.drawing_no or (Path(doc.source_path).stem
                                               if doc.source_path else "")),
        ("DATE", printed_date), ("REV", options.revision),
    ]
    if sheet is not None:
        fields.append(("SHEET", f"{sheet[0]}/{sheet[1]}"))
    n_field_rows = max(1, math.ceil(len(fields) / 2))
    # Split the width right of the logo between the two field columns and the
    # optional DRAWING PROPERTIES / REQUIREMENTS list columns.
    avail_w = w - logo_w - 4
    n_lists = (1 if options.properties else 0) + (1 if options.requirements else 0)
    fields_frac = {0: 1.0, 1: 0.64, 2: 0.5}[n_lists]
    col_w = avail_w * fields_frac / 2
    list_w = (avail_w * (1 - fields_frac) / n_lists) if n_lists else 0.0
    for n, (label, value) in enumerate(fields):
        col = n % 2
        row = n // 2
        fx = fields_x + col * col_w
        fy = y + 4 + row * (h - 6) / n_field_rows
        pdf.set_font("Helvetica", size=_TITLE_LABEL_FONT)
        pdf.text(fx, fy, label)
        pdf.set_font("Helvetica", size=_SHEET_FONT)
        pdf.text(fx, fy + 3.4, _fit_text(pdf, str(value), col_w - 4))

    # Drawing properties and requirements / quality notes on the right end.
    list_x = fields_x + 2 * col_w + 4
    if options.properties:
        _draw_title_list(pdf, list_x, y, h, "DRAWING PROPERTIES",
                         [f"{k}: {v}" for k, v in options.properties.items()])
        list_x += list_w
    if options.requirements:
        _draw_title_list(pdf, list_x, y, h, "REQUIREMENTS", options.requirements)

    if options.not_to_scale:
        canvas.text((x + w - 18, y + h - 2.0), "NOT TO SCALE", size=5.5)


def _draw_title_list(pdf, x: float, y: float, h: float, heading: str,
                     lines: list[str]) -> None:
    """One headed list column in the title block (properties, requirements)."""
    pdf.line(x - 2, y, x - 2, y + h)
    pdf.set_font("Helvetica", size=5.0)
    pdf.text(x, y + 4, heading)
    pdf.set_font("Helvetica", size=5.2)
    for n, line in enumerate(lines[:6]):
        pdf.text(x, y + 7.5 + n * 3.0, str(line)[:60])

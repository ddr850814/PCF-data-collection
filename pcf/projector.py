"""Model -> page projection: orientation, NTS warp, plan shear and fit.

Split out of render.py so renderer submodules can build and drive a
Projector without circular imports. The projector owns every page-space
derived view (raw/page/point_offsets/nearest fallbacks), so rendering and
page-space measurement stay consistent; the NTS warp and the flat-run
skew live beside it as the only things that reshape the projection after
construction.
"""

from __future__ import annotations

import math
from typing import TYPE_CHECKING

from . import geometry
from .draw_geom import Vec2, Vec3
from .model import Component, PcfDocument
from .skeys import classify

if TYPE_CHECKING:
    from .render import RenderOptions

_COS30 = math.cos(math.radians(30))
_SIN30 = math.sin(math.radians(30))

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
# 贴管 landmark 短路阈值：尺寸端点 landmark（FLG FACE/VALVE CL/BRANCH
# CL…）与最近注册点只差半径量级的建模口径差（管底注册标高 vs 中心线
# landmark、坡度轴，31016 实锤 ≤9.2mm）——σ 会把这点小差放大甩离管线。
# 尺寸盒角点等页面 mm 定义的偏移派生点世界差 ≥100mm 不会误短路。
_LANDMARK_SNAP_MM = 10.0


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


class _OffsetTable(dict):
    """point_offsets 专用 dict：写入自增版本号（外部代码零改动透明跟踪）。

    Projector.page() 的最近点回退扫描按 (查询点, 表版本) 记忆化——表在
    渲染期间被 render/dimensions_draw 多处就地改写（链式增量、尺寸盒角
    点临时注册/恢复、整表替换），朴素缓存会读到过期邻居；任何写操作
    （含纯值变更）都自增 _ver，page() 懒比对版本清缓存，结果始终与表
    内容一致。
    """

    __slots__ = ("_ver",)

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._ver = 0

    def __setitem__(self, key, value):
        super().__setitem__(key, value)
        self._ver += 1

    def __delitem__(self, key):
        super().__delitem__(key)
        self._ver += 1

    def update(self, *args, **kwargs):
        super().update(*args, **kwargs)
        self._ver += 1

    def pop(self, *args):
        out = super().pop(*args)
        self._ver += 1
        return out

    def popitem(self):
        out = super().popitem()
        self._ver += 1
        return out

    def clear(self):
        super().clear()
        self._ver += 1

    def setdefault(self, key, default=None):
        out = super().setdefault(key, default)
        self._ver += 1        # 未写入也自增：误失效只多算一次，方向安全
        return out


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
        # 局部 shear（用户定稿 2026-12-16「局部掰开」取代全局 set_skew）：
        # 世界点 → 页面二维位移（mm）。含 Z 竖直族（真与立管同竖直线叠画
        # 的反对角斜链，页面 x 位移）与 X/Y 轴投影族（30°/150° 线上投影
        # 共线的分支腿/斜链，沿页面法向位移）；接点端锚 0，链上管段/法兰/
        # 阀/仪表同角倾斜对齐，其余点不动——轴投影恒 30/90/150，链式方向/
        # 尺寸/接图经 raw 自动消费。
        self.skew_shifts: dict[Vec3, Vec2] = {}
        # skew_shifts 插值回退：位移表只有连接/中心点，符号绘制与尺寸用
        # 的派生点（法兰配合面、承插锚点、分解盒角点、投影垂足等）常落表
        # 外，查表 miss 得 0 会让方向向量两端位移不等、符号/尺寸画歪。miss
        # 时按最近两表点投影插值继承（见 _skew_shift_for），惰性缓存，表重
        # 建时失效。
        self._skew_shift_cache: dict[Vec3, Vec2 | None] = {}
        # Page transform, set by fit():
        self.scale = 1.0
        self.offset = (0.0, 0.0)
        # 偏心变径正算出口带动小端侧管线的图面平移（世界坐标键）。
        # 经 property 存取：赋值侧（render 整表替换）自动包成 _OffsetTable
        # 保版本跟踪，同时清最近点扫描缓存
        self._point_offsets = _OffsetTable()
        self._nn_cache: dict[Vec3, tuple] = {}
        self._nn_cache_ver: int | None = None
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

    @property
    def point_offsets(self) -> "_OffsetTable":
        return self._point_offsets

    @point_offsets.setter
    def point_offsets(self, table) -> None:
        # 整表替换（render._eccentric_small_side_offsets 等赋值侧）：包成
        # 版本化表；新表版本号可能恰好等于旧缓存版本号，必须同步清缓存
        self._nn_cache.clear()
        self._nn_cache_ver = None
        self._point_offsets = table if isinstance(table, _OffsetTable) \
            else _OffsetTable(table or {})

    def _project(self, e: float, n: float, z: float) -> Vec2:
        """Isometric projection of (east, north, elevation), skew applied."""
        if self.skew:
            shift = self.skew * (e - n) / 2
            e, n = e + shift, n + shift
        return ((e + n) * _COS30, (e - n) * _SIN30 - z)

    def raw(self, p: Vec3) -> Vec2:
        """Orient + warp a model point into unscaled iso page coordinates.

        局部 shear 位移（skew_shifts，世界键→页面二维位移）在投影后叠加——
        方向计算（apply_offset=False 的 _pdir/_sym_dir）与最终落位同享，
        链式摆位据此把叠画 45° 段/斜管支腿沿掰开方向摆。
        """
        shift = self._skew_shift_for(p)
        if self.warp is not None:
            p = self.warp(p)
        e, n = _orient_plan(p[0], p[1], self.north_axis)
        e, n = _rotate_quadrant(e, n, self.quadrant)
        xy = self._project(e, n, p[2])
        if shift:
            xy = (xy[0] + shift[0], xy[1] + shift[1])
        return xy

    def _skew_shift_for(self, p: Vec3) -> Vec2 | None:
        """Skew displacement for a world point, 2-nearest interpolation fallback.

        表内命中直接返回；miss（派生点：符号锚点、斜段分解盒角点、投影垂足
        等）取最近两表点沿连线按投影比例插值——与 page() 的 offset_nearest
        同口径：对角斜链上（线性场）插值精确，链外常量区一致继承、方向差
        自洽。曾用 6mm 限幅回退：离表点 >6mm 的派生点（31016 斜段盒角点
        距最近表点 150mm）丢常量偏移，与邻近映射点差 22mm，尺寸线歪 4~11°。
        """
        s = self.skew_shifts.get(p)
        if s is not None or not self.skew_shifts:
            return s
        if p in self._skew_shift_cache:
            return self._skew_shift_cache[p]
        best_d = second_d = None
        best_k = second_k = None
        for k in self.skew_shifts:
            dd = ((k[0] - p[0]) ** 2 + (k[1] - p[1]) ** 2
                  + (k[2] - p[2]) ** 2)
            if best_d is None or dd < best_d:
                second_d, second_k = best_d, best_k
                best_d, best_k = dd, k
            elif second_d is None or dd < second_d:
                second_d, second_k = dd, k
        out: Vec2 | None = None
        if best_k is not None:
            v1 = self.skew_shifts[best_k]
            out = v1
            if second_k is not None and second_d <= best_d * 25.0 + 1e-9:
                v2 = self.skew_shifts[second_k]
                seg = (second_k[0] - best_k[0], second_k[1] - best_k[1],
                       second_k[2] - best_k[2])
                denom = seg[0] ** 2 + seg[1] ** 2 + seg[2] ** 2
                if denom > 1e-12:
                    rel = ((p[0] - best_k[0]) * seg[0]
                           + (p[1] - best_k[1]) * seg[1]
                           + (p[2] - best_k[2]) * seg[2]) / denom
                    rel = max(0.0, min(1.0, rel))
                    out = (v1[0] + (v2[0] - v1[0]) * rel,
                           v1[1] + (v2[1] - v1[1]) * rel)
        self._skew_shift_cache[p] = out
        return out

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
                # 扫描按 (查询点, 表版本) 记忆化：同一派生点在尺寸规划/绘制中反复
                # 查询（每档最多 6-8 次），原每次 O(表长) 全扫；表任何写入自增
                # 版本（见 _OffsetTable），懒清缓存保证与表内容严格一致
                tbl = self._point_offsets
                if self._nn_cache_ver != tbl._ver:
                    self._nn_cache.clear()
                    self._nn_cache_ver = tbl._ver
                hit = self._nn_cache.get(p)
                if hit is not None:
                    best, second = hit
                else:
                    best: tuple[float, Vec3, Vec2] | None = None
                    second: tuple[float, Vec3, Vec2] | None = None
                    for k, d in tbl.items():
                        dd = ((k[0] - p[0]) ** 2 + (k[1] - p[1]) ** 2
                              + (k[2] - p[2]) ** 2)
                        if best is None or dd < best[0]:
                            second = best
                            best = (dd, k, d)
                        elif second is None or dd < second[0]:
                            second = (dd, k, d)
                    self._nn_cache[p] = (best, second)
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
                    _dd1, k1, d1 = best
                    r1 = self.raw(k1)
                    base1 = (r1[0] * self.scale + self.offset[0] + d1[0],
                             r1[1] * self.scale + self.offset[1] + d1[1])
                    # 贴管 landmark 短路：与最近注册点 ≤ 半径量级建模差的
                    # 派生点（尺寸端点 landmark）位移≈注册点位移，直接落
                    # 注册点页面位——σ（打包距/raw距，NTS 摆位下可达 ≈9）
                    # 会把这点建模差放大甩离管线 8mm、把尺寸线拧歪
                    # （2105-DWC-31016 22°/27°/43° 档实锤）。
                    if math.sqrt(best[0]) <= _LANDMARK_SNAP_MM:
                        return base1
                    # 分页 1:1：以最近两点的 打包距/raw距 估局部压缩比 σ，把
                    # 派生点的 raw 差量缩到打包尺度（方向沿用 raw 轴测方向）。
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
# X/Y 轴投影族（页面 30°/150° 线）判定容差：方向夹角 sin ≤ 0.05（约 2.9°）。
_SKEW_AXIS_TOL = 0.05


def _apply_view_skew(projector: "Projector",
                     comps: list[tuple[Component, str]],
                     options: RenderOptions,
                     doc: "PcfDocument | None" = None) -> None:
    """叠画 45° 平面管的局部掰开（用户定稿 2026-12-16「局部 shear」）。

    旧全局 set_skew 把整个投影矩阵斜切（全图 X 轴 30°→32.7°、Y 轴
    150°→152°——2105-DWC-31016 尺寸链歪实锤，且触发条件只看"有竖直
    平面管"不管是否真与立管同带）。局部版：只有**真与立管同竖直线
    叠画**（页面 x 带 |dx|<3 投影单位）的反对角管，以及**投影落在
    30°/150° 轴线上并与主轴投影共线的多口件支腿**（例如 45° 斜管
    上的三通支管，用户定稿 2026-12-21 增补 X/Y 方向族）才获得**远端
    相对页面位移**（叠画端=接点原位不动，邻段零污染），其余全图点
    纯等轴测——链式方向（_pdir/_sym_dir）、尺寸、接图经 raw 自动消费
    同一位移，轴管恒 30/90/150。测量遍与页遍两遍同条件调用（每次从
    空表重建，幂等）；SI-14011 类叠画同样消解。
    """
    skew_deg = max(0.0, min(20.0, options.skew_deg))
    if not skew_deg:
        return
    # 两遍调用（测量遍/页遍）从空表重建，避免带着上次位移重复累加。
    projector.skew_shifts.clear()
    projector._skew_shift_cache = {}
    k = math.tan(math.radians(skew_deg)) / math.sqrt(3.0)
    # 综合方向族位移的斜率比：与旧竖直族一致（t = tan(skew)/2，
    # 视觉倾斜角 about 5°）；沿轴线的页面投影长度 × t → 法向位移。
    t_axis = math.tan(math.radians(skew_deg)) / 2.0
    runs = _straight_runs(comps)
    verticals: list[tuple[Vec3, Vec3, float]] = []   # (a, b, 页面 x)
    riser_x: list[float] = []
    for a, b in runs:
        d = geometry.sub(b, a)
        world_len = geometry.length(d)
        if world_len < 1e-9:
            continue
        pa, pb = projector.raw(a), projector.raw(b)
        if abs(d[2]) > _SKEW_FLAT_FRACTION * world_len:
            riser_x.append((pa[0] + pb[0]) / 2)     # riser：竖直恒真
            continue
        dx, dy = pb[0] - pa[0], pb[1] - pa[1]
        if abs(dy) > 1e-9 and abs(dx) <= _SKEW_VERTICAL_TAN * abs(dy):
            # 竖直平面管（45° 反对角）：投影 x 恒定，取任一端
            verticals.append((a, b, pa[0]))
    _COS30 = math.sqrt(3.0) / 2.0
    # riser 端点世界集：判定叠画段的哪端是接点（与 riser 端共点→不动，
    # 另一端获得位移）
    riser_ends: list[Vec3] = []
    for a, b in runs:
        d = geometry.sub(b, a)
        world_len = geometry.length(d)
        if world_len < 1e-9:
            continue
        if abs(d[2]) > _SKEW_FLAT_FRACTION * world_len:
            riser_ends.extend((a, b))

    def _base_e_n(p: Vec3) -> tuple[float, float]:
        if projector.warp is not None:
            p = projector.warp(p)
        e, n = _orient_plan(p[0], p[1], projector.north_axis)
        return _rotate_quadrant(e, n, projector.quadrant)

    def _base_raw(p: Vec3) -> Vec2:
        e, n = _base_e_n(p)
        return projector._project(e, n, p[2])

    def _diag_u(p: Vec3) -> float:
        e, n = _base_e_n(p)
        return e - n

    def _is_diag_edge(u: Vec3, v: Vec3) -> bool:
        # 反对角平段（基础投影页面竖直）才算 shear 场的作用方向：沿它
        # 位移按 e-n 线性累积；轴向管/立管/分支方向（非该对角线族）不
        # 累积，常量偏移随上游——轴管恒 30/90/150 的保证。
        d = geometry.sub(v, u)
        wlen = geometry.length(d)
        if wlen < 1e-9 or abs(d[2]) > _SKEW_FLAT_FRACTION * wlen:
            return False
        pa, pb = _base_raw(u), _base_raw(v)
        dx, dy = pb[0] - pa[0], pb[1] - pa[1]
        return abs(dy) > 1e-9 and abs(dx) <= _SKEW_VERTICAL_TAN * abs(dy)

    # 真叠画的反对角段（页面 x 带与立管同带）：位移锚定在接点端
    collided: list[tuple[Vec3, Vec3, bool, bool]] = []
    for a, b, mx in verticals:
        if not any(abs(mx - rx) < 3.0 for rx in riser_x):
            continue        # 无 riser 同带：不掰（局部化的意义所在）
        # 接点端=与某 riser 端世界共点（1.0mm 容差：模型接点本应精确
        # 共点，导出常带亚毫米尾差）；两端都不共点时以 a 为参考（保底）
        a_is_joint = any(geometry.dist(a, r) <= 1.0 for r in riser_ends)
        b_is_joint = any(geometry.dist(b, r) <= 1.0 for r in riser_ends)
        if a_is_joint and b_is_joint:
            continue        # 两端都是立管接点（之字形对角串）：整体不动
        collided.append((a, b, a_is_joint, b_is_joint))

    # X/Y 轴投影族（页面 30°/150° 线）：多口件（三通/四通阀/三通仪表…）
    # 的支腿与主轴投影共线叠画时（如 45° 斜管上的三通，主管与支管在
    # 默认等轴测下都投影到 30° 线），把支腿一侧沿页面法向掰开。
    # 与竖直族独立：主轴方向须落在 30°/150° 轴线上；支腿投影须与主轴
    # 共线；3D 真直通（方向平行）不掰。
    _AXIS_DIRS = ((_COS30, 0.5), (_COS30, -0.5))
    from .symbols_draw import _stub_anchor_component
    tol = geometry.model_tolerance(doc) if doc is not None else 1.0

    def _olet_host_axis(centre: Vec3) -> tuple[Vec3, Vec3] | None:
        """支管台所坐母管的轴向（从同图端点贴合的直段取，口径同
        _olet_header_points）：OLET 记录自身只有 CENTRE/BRANCH 点、
        没有母管 END-POINT。"""
        best: tuple[float, Vec3, Vec3] | None = None
        for other, _r in comps:
            if other is comp:
                continue
            oe = [p.xyz for p in other.end_points]
            if len(oe) < 2:
                continue
            a, b = oe[0], oe[-1]
            axis = geometry.sub(b, a)
            length = geometry.length(axis)
            if length <= 1e-9:
                continue
            t = geometry.dot(geometry.sub(centre, a), axis) / (length * length)
            if not (-0.01 <= t <= 1.01):
                continue
            foot = tuple(a[i] + t * axis[i] for i in range(3))
            d = geometry.dist(centre, foot)
            if d <= tol * 4 and (best is None or d < best[0]):
                best = (d, a, b)
        return (best[1], best[2]) if best else None

    branch_events: list[tuple[Vec3, Vec3, Vec2, Vec2]] = []
    for comp, _ref in comps:
        cls = classify(comp.type, comp.skey)
        eps = [p.xyz for p in comp.end_points]
        if _stub_anchor_component(comp):
            continue
        if cls == "OLET":
            # 支管台：CENTRE（母管上）→ 各 BRANCH（支腿端）与三通支腿同规则
            # 纳入轴族叠画检查（空符号挂点 TESO 不画，跳过）。
            corner = (comp.centre_points[0].xyz if comp.centre_points
                      else (eps[0] if eps else None))
            branch_pts = _branch_leg_points(comp, eps)
            if not branch_pts and len(eps) > 1:
                branch_pts = [eps[1]]
            if corner is None or not branch_pts:
                continue
            host = _olet_host_axis(corner)
            if host is None and len(eps) >= 2:
                host = (eps[0], eps[1])
            if host is None:
                continue
            main_a, main_b = host
        else:
            # 任意带 BRANCH1/2（或额外端口）的元件都纳入支腿检查，不再限
            # TEE/直通件白名单（用户 2026-12-21「不只支管台，branch 都需要」）；
            # 弯曲件无单一主轴，跳过。
            if cls == "ELBOW" or "ANGLE" in comp.type.upper():
                continue
            if len(eps) < 2 or not comp.centre_points:
                continue
            branch_pts = _branch_leg_points(comp, eps)
            if not branch_pts:
                continue
            corner = comp.centre_points[0].xyz
            main_a, main_b = eps[0], eps[1]
        pa, pb = _base_raw(main_a), _base_raw(main_b)
        mdx, mdy = pb[0] - pa[0], pb[1] - pa[1]
        mlen = math.hypot(mdx, mdy)
        if mlen < 1e-9:
            continue
        u_line = (mdx / mlen, mdy / mlen)
        if min(abs(u_line[0] * ax[1] - u_line[1] * ax[0])
               for ax in _AXIS_DIRS) > _SKEW_AXIS_TOL:
            continue
        d_main3 = geometry.sub(main_b, main_a)
        l_main3 = geometry.length(d_main3)
        if l_main3 < 1e-9:
            continue
        pc = _base_raw(corner)
        seen_bp: set[Vec3] = set()
        for q in branch_pts:
            if q == corner or q in seen_bp:
                continue
            seen_bp.add(q)
            pq = _base_raw(q)
            bdx, bdy = pq[0] - pc[0], pq[1] - pc[1]
            blen = math.hypot(bdx, bdy)
            if blen < 1e-9:
                continue
            ub = (bdx / blen, bdy / blen)
            if abs(ub[0] * u_line[1] - ub[1] * u_line[0]) > _SKEW_AXIS_TOL:
                continue
            d_br3 = geometry.sub(q, corner)
            l_br3 = geometry.length(d_br3)
            if l_br3 < 1e-9:
                continue
            cos3 = abs(geometry.dot(d_main3, d_br3) / (l_main3 * l_br3))
            if cos3 >= 0.999:
                continue        # 3D 真直通，不算叠画
            branch_events.append((corner, q, u_line,
                                  (u_line[1], -u_line[0])))
    if not collided and not branch_events:
        return
    # 位移 = 锚点位移 + c·Δ(e−n)（c=k·cos30/2）或轴族法向线性累积：
    # 沿整条叠画斜链（短管、弯头腿、法兰、阀门、仪表、斜三通支腿……）
    # 线性累积，链上每个零件两端位移差与所在段长成正比——整条链同角
    # 倾斜、零件对齐；接点（立管/三通中心端）锚定 0 不动。旧法只登记
    # run 远端单点：符号件端点查表 miss 得 0，链内各段被摆成各画各的
    # （2105-PL-31109 斜链错位实锤）。非作用方向走常量差 0 继承上游。
    c = k * _COS30 / 2.0
    nodes: list[Vec3] = []
    for comp, _ref in comps:
        for p in list(comp.connection_points()) + list(comp.centre_points):
            nodes.append(p.xyz)
    if not nodes:
        return
    adj, rep = _co_point_graph(nodes)
    # run 线段补边：ELBOW 的 corner 是弧心构造点，与端点差一个弧半径、
    # 与谁都不共点——纯共点图在弯头内部断链，场传不到下游。绘制线段
    # 内部位移连续，两端必须连边。
    for a, b in runs:
        ra, rb = rep.get(a), rep.get(b)
        if ra is None or rb is None or ra == rb:
            continue
        if rb not in adj[ra]:
            adj[ra].append(rb)
            adj[rb].append(ra)
    # 组件内补边：法兰/阀/仪表/三通等符号件不在 runs，链路却经它们连续
    # （31109：弯头→仪表→短管→法兰→阀→法兰→短管→斜三通）。有中心点
    # 的件（弯头/三通/仪表/阀）按「中心—各接口」腿拓扑成星，不能做全
    # 互连团——弯头两端 ep 的长弦是空间斜线，会被当非对角边走成零差近
    # 路（ep0 先被弦边置 0、对角腿的位移灌不进去，31109 弯头出口腿又
    # 画回 90° 实锤）；无中心点的直通符号件两端点成一条边。
    for comp, _ref in comps:
        cps = [rep[p.xyz] for p in comp.connection_points()
               if p.xyz in rep]
        mps = [rep[p.xyz] for p in comp.centre_points if p.xyz in rep]
        edges: list[tuple[Vec3, Vec3]] = []
        if mps:
            for m in mps:
                for p in cps:
                    if p != m:
                        edges.append((m, p))
        else:
            for i in range(len(cps)):
                for j in range(i + 1, len(cps)):
                    if cps[i] != cps[j]:
                        edges.append((cps[i], cps[j]))
        for u, v in edges:
            if v not in adj[u]:
                adj[u].append(v)
                adj[v].append(u)

    # 唯一无向边集 + 基础页面坐标：供自适应选向做碰撞评分。节点图已把
    # 管段、弯头腿、多口件星形腿连成线框，未位移边即当前图面障碍。
    edges: list[tuple[Vec3, Vec3]] = []
    seen_edges: set[tuple[Vec3, Vec3]] = set()
    for u, nbrs in adj.items():
        for v in nbrs:
            key = (u, v) if u <= v else (v, u)
            if key not in seen_edges:
                seen_edges.add(key)
                edges.append(key)
    base_page = {r: _base_raw(r) for r in adj}
    # 页面碰撞带（raw 投影单位，与既有 3.0 叠画带同量级）：位移后斜链
    # 采样点落在障碍管线该带内按 (band−d)^2 计分，并罚真正交叉。
    _AVOID_BAND = 4.0
    _CROSS_PENALTY = 25.0

    def _pt_seg_d2(px: float, py: float, ax: float, ay: float,
                   bx: float, by: float) -> float:
        vx, vy = bx - ax, by - ay
        ll = vx * vx + vy * vy
        t = 0.0 if ll <= 1e-18 else max(
            0.0, min(1.0, ((px - ax) * vx + (py - ay) * vy) / ll))
        qx, qy = ax + vx * t, ay + vy * t
        return (px - qx) ** 2 + (py - qy) ** 2

    def _seg_cross(ax: float, ay: float, bx: float, by: float,
                   cx: float, cy: float, dx: float, dy: float) -> bool:
        o1 = (bx - ax) * (cy - ay) - (by - ay) * (cx - ax)
        o2 = (bx - ax) * (dy - ay) - (by - ay) * (dx - ax)
        o3 = (dx - cx) * (ay - cy) - (dy - cy) * (ax - cx)
        o4 = (dx - cx) * (by - cy) - (dy - cy) * (bx - cx)
        return ((o1 > 1e-9 and o2 < -1e-9)
                or (o1 < -1e-9 and o2 > 1e-9)) and (
                    (o3 > 1e-9 and o4 < -1e-9)
                    or (o3 < -1e-9 and o4 > 1e-9))

    def _collision_score(base_delta: dict[Vec3, Vec2], sign: int) -> float:
        active = {r: (d[0] * sign, d[1] * sign)
                  for r, d in base_delta.items()
                  if abs(d[0]) > 1e-12 or abs(d[1]) > 1e-12}
        if not active:
            return 0.0
        obstacles: list[tuple[float, float, float, float,
                              float, float, float, float]] = []
        for a, b in edges:
            if a in active or b in active:
                continue
            pa, pb = base_page[a], base_page[b]
            sa = shift_by_rep.get(a, (0.0, 0.0))
            sb = shift_by_rep.get(b, (0.0, 0.0))
            ax, ay = pa[0] + sa[0], pa[1] + sa[1]
            bx, by = pb[0] + sb[0], pb[1] + sb[1]
            obstacles.append((min(ax, bx) - _AVOID_BAND,
                              min(ay, by) - _AVOID_BAND,
                              max(ax, bx) + _AVOID_BAND,
                              max(ay, by) + _AVOID_BAND,
                              ax, ay, bx, by))
        score = 0.0
        band2 = _AVOID_BAND * _AVOID_BAND
        for u, v in edges:
            if u not in active and v not in active:
                continue
            # 一端不动的（接点/锚）放 t=0，采样避开锚点近旁，只看斜出段
            if u not in active and v in active:
                s, t = u, v
            elif v not in active and u in active:
                s, t = v, u
            else:
                s, t = u, v
            ps, pt = base_page[s], base_page[t]
            ss = shift_by_rep.get(s, (0.0, 0.0))
            st = shift_by_rep.get(t, (0.0, 0.0))
            ds = active.get(s, (0.0, 0.0))
            dt = active.get(t, (0.0, 0.0))
            sx, sy = ps[0] + ss[0] + ds[0], ps[1] + ss[1] + ds[1]
            tx, ty = pt[0] + st[0] + dt[0], pt[1] + st[1] + dt[1]
            mbox = (min(sx, tx) - _AVOID_BAND, min(sy, ty) - _AVOID_BAND,
                    max(sx, tx) + _AVOID_BAND, max(sy, ty) + _AVOID_BAND)
            for frac in (0.25, 0.5, 0.75, 1.0):
                mx = sx + (tx - sx) * frac
                my = sy + (ty - sy) * frac
                for x0, y0, x1, y1, ax, ay, bx, by in obstacles:
                    if mx < x0 or mx > x1 or my < y0 or my > y1:
                        continue
                    d2 = _pt_seg_d2(mx, my, ax, ay, bx, by)
                    if d2 < band2:
                        score += (_AVOID_BAND - math.sqrt(d2)) ** 2
            for x0, y0, x1, y1, ax, ay, bx, by in obstacles:
                if (max(sx, tx) < x0 or min(sx, tx) > x1
                        or max(sy, ty) < y0 or min(sy, ty) > y1):
                    continue
                if _seg_cross(sx, sy, tx, ty, ax, ay, bx, by):
                    score += _CROSS_PENALTY
        return score

    def _choose_skew_sign(base_delta: dict[Vec3, Vec2]) -> int:
        """± 两个偏移方向里选碰撞少的一侧；同分/无碰撞保持原 + 向。

        完整挪开可能撞别的管/穿别的线：旧实现方向写死，可能把支管掰到
        有管线一侧。评分用当前累计位移下未移动线框作障碍，两候选都算
        贴近带内罚分与交叉罚分；负向明显更干净才翻面，零碰撞不变。
        """
        if not base_delta:
            return 1
        pos = _collision_score(base_delta, 1)
        neg = _collision_score(base_delta, -1)
        return -1 if neg < pos - 1e-6 else 1

    shift_by_rep: dict[Vec3, Vec2] = {}

    # ---- 竖直 Z 族位移场（原有逻辑 + 方向自适应） ----
    seen: set[Vec3] = set()
    for r0 in adj:
        if r0 in seen:
            continue
        cset: set[Vec3] = {r0}
        stack = [r0]
        while stack:
            x = stack.pop()
            for y in adj[x]:
                if y not in cset:
                    cset.add(y)
                    stack.append(y)
        seen |= cset
        hits = [(a, b, aj, bj) for a, b, aj, bj in collided
                if rep[a] in cset]
        if not hits:
            continue
        # 锚点=碰撞段自己的接点端（与立管端共点的那头）原位不动；整个
        # 连通分量里其他立管端（远端别的立管/下降段）不做零源——它们
        # 跟随链上常量偏移，否则链两端各被钉 0、对角段被夹成歪斜
        # （2105-DWC-31016 端部弯头腿 103.45° 实锤）。无接点端保底：
        # 首个碰撞段 a 端不动（旧语义）。
        srcs = list(dict.fromkeys(
            rep[q] for a, b, aj, bj in hits
            for q, is_j in ((a, aj), (b, bj)) if is_j))
        if not srcs:
            srcs = [rep[hits[0][0]]]
        field: dict[Vec3, float] = {s0: 0.0 for s0 in srcs}
        stack = list(srcs)
        while stack:
            u = stack.pop()
            base = field[u]
            for v in adj[u]:
                if v in field:
                    continue        # 闭环：先到先得，断差接受
                reg = c * (_diag_u(v) - _diag_u(u)) \
                    if _is_diag_edge(u, v) else 0.0
                field[v] = base + reg
                stack.append(v)
        base_delta = {r: (val, 0.0) for r, val in field.items()
                      if abs(val) > 1e-12}
        sign = _choose_skew_sign(base_delta)
        for r, val in field.items():
            if abs(val) > 1e-12:
                old = shift_by_rep.get(r, (0.0, 0.0))
                shift_by_rep[r] = (old[0] + val * sign, old[1])

    # ---- X/Y 轴族支腿位移场：以多口件中心为锚，沿支腿下游链传播 ----
    # 位移增量 = t·(页面向量在主轴方向上的投影长度)·法向；只对投影与
    # 主轴共线的边累积，偏折段常量偏移继承，保证支腿整链同角斜出、
    # 主管一侧完全不动（中心节点不从 uptream 侧穿过）。每事件 ± 两向
    # 评分择碰撞少者。
    for corner, branch_pt, u_line, n_line in branch_events:
        rc = rep.get(corner)
        rp = rep.get(branch_pt)
        if rc is None or rp is None or rc == rp:
            continue
        dc = _base_raw(branch_pt)
        a0 = _base_raw(corner)
        seed_len = (dc[0] - a0[0]) * u_line[0] \
            + (dc[1] - a0[1]) * u_line[1]
        local: dict[Vec3, Vec2] = {
            rp: (t_axis * seed_len * n_line[0],
                 t_axis * seed_len * n_line[1])}
        stack = [rp]
        while stack:
            u = stack.pop()
            basev = local[u]
            ru = rep[u]
            pu = _base_raw(ru)
            for v in adj[u]:
                if v == rc or v in local:
                    continue
                pv = _base_raw(rep[v])
                dx, dy = pv[0] - pu[0], pv[1] - pu[1]
                dlen = math.hypot(dx, dy)
                if dlen > 1e-9 and abs(dx * u_line[1] - dy * u_line[0]) \
                        <= _SKEW_AXIS_TOL * dlen:
                    along = dx * u_line[0] + dy * u_line[1]
                    reg = (t_axis * along * n_line[0],
                           t_axis * along * n_line[1])
                else:
                    reg = (0.0, 0.0)
                local[v] = (basev[0] + reg[0], basev[1] + reg[1])
                stack.append(v)
        base_delta = {r: v for r, v in local.items()
                      if abs(v[0]) > 1e-12 or abs(v[1]) > 1e-12}
        sign = _choose_skew_sign(base_delta)
        for r, v in local.items():
            if abs(v[0]) > 1e-12 or abs(v[1]) > 1e-12:
                old = shift_by_rep.get(r, (0.0, 0.0))
                shift_by_rep[r] = (old[0] + v[0] * sign,
                                   old[1] + v[1] * sign)

    # 全节点入表（未位移点显式记 0）：_skew_shift_for 对表外派生点按最近
    # 表点插值继承，若主管等不动点不在表内，会被支管位移点的最近邻污染，
    # 主管也跟着歪。
    for orig in dict.fromkeys(nodes):
        projector.skew_shifts[orig] = shift_by_rep.get(rep[orig],
                                                       (0.0, 0.0))
    # 表已重建：派生点插值缓存随之失效
    projector._skew_shift_cache = {}


def _co_point_graph(nodes: list[Vec3]) -> tuple[dict[Vec3, list[Vec3]],
                                                dict[Vec3, Vec3]]:
    """Merge same-place points (1.0 mm tolerance) into an adjacency map.

    Returns (adjacency, representative): keys and values are merged
    representatives; rep maps every original point to its representative.
    """
    reps: list[Vec3] = []
    rep: dict[Vec3, Vec3] = {}
    buckets: dict[tuple[int, int, int], list[Vec3]] = {}

    def _cell(p: Vec3) -> tuple[int, int, int]:
        return (math.floor(p[0]), math.floor(p[1]), math.floor(p[2]))

    for p in nodes:
        cx, cy, cz = _cell(p)
        r = None
        for dx in (-1, 0, 1):
            for dy in (-1, 0, 1):
                for dz in (-1, 0, 1):
                    for q in buckets.get((cx + dx, cy + dy, cz + dz), ()):
                        if geometry.dist(p, q) <= 1.0:
                            r = rep[q]
                            break
                    if r is not None:
                        break
                if r is not None:
                    break
            if r is not None:
                break
        if r is None:
            reps.append(p)
            r = p
            buckets.setdefault((cx, cy, cz), []).append(p)
        rep[p] = r
    adj: dict[Vec3, list[Vec3]] = {q: [] for q in reps}
    for p in nodes:
        cx, cy, cz = _cell(p)
        for dx in (-1, 0, 1):
            for dy in (-1, 0, 1):
                for dz in (-1, 0, 1):
                    for q in buckets.get((cx + dx, cy + dy, cz + dz), ()):
                        if q == p or geometry.dist(p, q) > 1.0:
                            continue
                        a, b = rep[p], rep[q]
                        if a != b and b not in adj[a]:
                            adj[a].append(b)
                            adj[b].append(a)
    return adj, rep


# 直通件本体：两端 END-POINT 即轴向直线。叠画掰开（_apply_view_skew）里
# 立管列可能整段由三通/变径/阀/仪表叠焊而成、一根 PIPE 都没有（2105-VT-11655
# 三通叠成 A 型立管），只认 PIPE+弯头腿会让这类立管列不出现在 riser_x 里，
# 贴着它的 45° 斜支管挤在一竖线上却检测不到叠画、不掰开。
_INLINE_BODY_CLASSES = ("TEE", "REDUCER", "VALVE", "INSTRUMENT", "FILTER",
                        "FLANGE", "COUPLING", "GASKET")


def _branch_leg_points(comp: Component, eps: list[Vec3]) -> list[Vec3]:
    """任意件的支腿端点：BRANCH1/2-POINT + 第 3 个起的额外 END-POINT；
    无两端点件的 PORT-POINT（多口集合管 centre→port 星形画法）也算。"""
    pts = ([p.xyz for p in comp.branch1_points]
           + [p.xyz for p in comp.branch2_points])
    if len(eps) >= 2:
        pts += eps[2:]
    else:
        pts += [p.xyz for p in comp.port_points]
    return pts


def _straight_runs(comps: list[tuple[Component, str]]) -> list[tuple[Vec3, Vec3]]:
    """The straight pipe centrelines the sheet draws, in world coordinates.

    Pipe bodies, straight inline fitting bodies (tee run / reducer / valve /
    instrument / ...) plus each leg of an elbow / angle valve / multi-port
    body -- an elbow's or angle body's end-to-end chord is deliberately
    excluded, since on a 90 it is a plan diagonal that is never drawn (the
    symbol turns at the corner).  Every component's branch legs
    (BRANCH1/2-POINT, extra END-POINTs, centre-to-PORT-POINT star) are kept so
    a flat 45° branch leg projecting vertical and colliding with a riser can
    be sheared too (2105-VT-11655); this is not limited to TEE/OLET classes.
    """
    runs: list[tuple[Vec3, Vec3]] = []
    for comp, _ref in comps:
        cls = classify(comp.type, comp.skey)
        eps = [p.xyz for p in comp.end_points]
        corner = comp.centre_points[0].xyz if comp.centre_points else None
        if cls == "OLET":
            # 支管台：母管上 CENTRE → 各支腿端 BRANCH 是可叠画的支腿轴线
            # （兜底同 OLET 手绘分支：无 CENTRE 取 eps[0]，无 BRANCH 取 eps[1]）。
            # 挂点类（TESO 空符号 / TEE-SET-ON 类型）不画，不纳入。
            from .symbols_draw import _stub_anchor_component
            if _stub_anchor_component(comp):
                continue
            centre = corner if corner is not None else (eps[0] if eps else None)
            branch_pts = _branch_leg_points(comp, eps)
            if not branch_pts and len(eps) > 1:
                branch_pts = [eps[1]]
            if centre is not None:
                for q in branch_pts:
                    if q != centre:
                        runs.append((centre, q))
            continue
        if cls == "ELBOW":
            if corner is not None and len(eps) >= 2:
                runs.append((eps[0], corner))
                runs.append((corner, eps[1]))
            if corner is not None:
                for q in _branch_leg_points(comp, eps):
                    if q != corner:
                        runs.append((corner, q))
            continue
        # 本体直段：PIPE + 直通件；角式件按拐角中心拆两腿（不连弦）。
        if cls == "PIPE" or cls in _INLINE_BODY_CLASSES:
            if "ANGLE" in comp.type.upper():
                if corner is not None and len(eps) >= 2:
                    runs.append((corner, eps[0]))
                    runs.append((corner, eps[1]))
            else:
                if len(eps) >= 2:
                    runs.append((eps[0], eps[1]))
                elif len(eps) == 1 and corner is not None:
                    runs.append((corner, eps[0]))
        # 任意件的支腿（BRANCH1/2 与额外端口）统一入候选，不再限 TEE/直通件
        # /OLET 白名单（用户 2026-12-21「不只支管台，branch 都需要」）。
        if corner is not None:
            for q in _branch_leg_points(comp, eps):
                if q != corner:
                    runs.append((corner, q))
    return runs



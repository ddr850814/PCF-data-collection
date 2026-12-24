"""Dimension planning and drawing (split out of render.py).

Dimension lines and extension bars run along projected world-axis directions
(isometric skew), so callouts lie on an iso plane instead of screen-
perpendicular. Point pairs that are not axis-aligned get an *offset box*: a
dashed rectangle (two axes differ) or cuboid (all three) whose axis-aligned
legs are dimensioned individually, each on the side that collides least.

Candidate placements are scored against the drawn scene through the canvas
(``_score_dim_geometry``); chain members inherit their offset side and line
from neighbours sharing an endpoint (``_dim_chains``, ``_plan_best_dim``).
"""

from __future__ import annotations

import math
from itertools import permutations
from typing import TYPE_CHECKING

from . import geometry
from .dims import Dimension
from .draw_geom import (Vec2, Vec3, _box_edge_toward, _boxes_overlap,
                        _cap_height_mm, _seg_hits_box, _seg_hits_obb,
                        _segs_close, _segs_cross, _v2_add, _v2_len,
                        _v2_mid, _v2_norm, _v2_perp, _v2_scale, _v2_sub)
from .projector import _LANDMARK_SNAP_MM
from .units import coord_to_inch_factor, format_length

if TYPE_CHECKING:
    from .render import Projector, _Canvas

_AXIS_VECS: tuple[Vec3, ...] = ((1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0))
_DIM_FONT = 8.0   # = render._SHEET_FONT（图纸基准字号，标题栏/件号同源）

# 尺寸文本宽度 memo：同一文本在 _plan_dim_geometry（177）/链换位（457）/
# 碰撞判定（517）三处反复 set_font+量宽——每档候选方向×三环节最多 6-8
# 次；Helvetica 度量与渲染后端无关（场景端同走 _metrics 度量），按文本
# 缓存一次即可
_DIM_TEXT_WIDTHS: dict[str, float] = {}


def _dim_text_width(pdf, text: str) -> float:
    w = _DIM_TEXT_WIDTHS.get(text)
    if w is None:
        pdf.set_font("Helvetica", size=_DIM_FONT)
        w = pdf.get_string_width(text)
        _DIM_TEXT_WIDTHS[text] = w
    return w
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

# 坡度管判定（用户定稿 2026-12-24「坡度在坡度管判定范围的 只有 z 向角度
# 的这些 不需要再标虚线或者分解盒」）：唯一显著非主轴分量是 Z（高程）且
# 坡度比 ≤ 上限（50‰——VE 17‰/BR2S 5‰/VT 3‰ 实测族内，真斜管 45°=1000‰
# 远在外）。纯 X/Y 平面偏移不是坡度（平面斜管照旧画盒），三轴斜管不塌缩。
_SLOPE_PIPE_MAX = 0.05


def is_slope_pipe(delta: Vec3) -> bool:
    """方向+角度像坡度定义：主轴为水平轴（X/Y）、副轴仅 Z 且 |dz|/主 ≤ 50‰。"""
    main = max(range(3), key=lambda i: abs(delta[i]))
    if main == 2:
        return False                       # 主轴即 Z：竖直管无坡度语义
    noise = max(abs(delta[main]) * 1e-4, 1e-6)
    for i in (0, 1):
        if i != main and abs(delta[i]) > noise:
            return False                   # 平面内第二水平轴分量：平面斜管
    return abs(delta[2]) / max(abs(delta[main]), 1e-9) <= _SLOPE_PIPE_MAX
# 引导边扎进所连管件腿方向的罚分权重（用户定稿 2026-12-13）：腿碰撞
# 代价量级 0~20（_score_dim_geometry 单类 1~10），×1000 让"弯头外"几乎
# 绝对胜出；端点没贴管件（avoid 为空）罚分为 0，退回纯碰撞选边。
_AVOID_PENALTY = 1000.0
# 与 symbols_draw._ISO_CROSS_TIE_BAND 同值同义：斜向档延伸线按法兰杠
# 同规则选「与被测方向叉积最大的轴测轴」，此为判平带（不是浮点 epsilon）。
_ISO_CROSS_TIE_BAND = 1e-3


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
    tw = _dim_text_width(canvas.pdf, text)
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
    isometric plane. Non-axis (skew in-plane) runs pick the projected axis
    most nearly perpendicular to the run -- the flange-bar rule
    (symbols_draw._iso_cross_dir), elevation first -- so extension bars
    parallel the flange's upright bar instead of the screen perpendicular,
    which lies on no iso plane (isometrics are not angle-preserving: the
    page-perpendicular of a 60-degree plan run lands 8.8 degrees off the
    flange bar). Screen-perpendicular survives only when no axis candidate
    remains (axis-aligned run whose other axes are all spanned).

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
    # raw 方向归线（涵盖原 coaxial trim）：尺寸线方向取两端点 raw 投影
    # （无 snap、无符号布局位移）的连线方向，b 沿该方向重投影（保留有符
    # 号轴向分量）。snap（含贴管短路）与符号布局逐点位移让实际页面点带
    # 0.1-0.3mm 横向散布，短档上两点连线被放大成 ~20° 歪角（H2 唯一
    # 28mm 档 171.2° 实锤）；raw 投影无这些位移，方向即被测线段的理想
    # 页面方向（尺寸线平行被测方向）。a 保持 snap 位（端点位置准），b
    # 只去横向散布。偏心变径（coaxial）原专属此逻辑：大小端中心线平行、
    # 符号横移致斜弦，重投影回管轴。
    #
    # 符号吸附门（T-3001/K2 实锤，2026-12-18）：仪表等符号布局会把跨
    # 度刻意吸附到轴测轴（纸面 a→b 恰 150°、与符号体精确平行），raw 投
    # 影却是 168.1°（世界斜向）——此时硬归线会把 b 拖离符号端点、尺寸
    # 线与画的符号不再平行。判定：raw 本身贴轴（轴族管，归线=纯去噪、
    # 方向不变）照旧归线；snap 的 a→b 已精确贴轴（|cos|>0.999 ≈2.6°，
    # 符号吸附是精确轴）= 纸面刻意对齐，尊重纸面位置；其余（NTS 散布/
    # 法兰修剪/偏心斜弦，均不贴轴）照旧归线。H2/K6 管件（画 raw、snap
    # 偏离轴 20°）与偏心变径不受影响。
    raw_a = proj.page(p3a, apply_offset=False)
    raw_b = proj.page(p3b, apply_offset=False)
    run = _v2_sub(raw_b, raw_a)
    run_len = _v2_len(run)
    if run_len > 1e-9:
        unit = _v2_scale(run, 1.0 / run_len)
        dirs = _axis_screen_dirs(proj)
        raw_on_axis = any(
            abs(unit[0] * d[0] + unit[1] * d[1]) > 0.999 for d in dirs)
        ab = _v2_sub(b, a)
        snap_on_axis = False
        if _v2_len(ab) > 1e-9:
            own = _v2_scale(ab, 1.0 / _v2_len(ab))
            snap_on_axis = any(
                abs(own[0] * d[0] + own[1] * d[1]) > 0.999 for d in dirs)
        if raw_on_axis or not snap_on_axis:
            axial = ab[0] * unit[0] + ab[1] * unit[1]
            b = _v2_add(a, _v2_scale(unit, axial))
    if chain_line is not None:
        # 归线放 raw 归线之后：链组先画档经 raw 归线定的链线方向精确，
        # 后画档先 raw 归线（与链线自然近平行）再归线到链线锚点空间，
        # 整链共线共方向。只在本档方向与继承链线近平行（|cos|>0.998
        # ≈ 3.6°）时归线——拐角折线链跨方向共享端点，硬投影会把跨轴分
        # 离压缩 cos60°≈0.5，档被压扁改向；局部 shear 下立管段（90°）
        # 与 45° 斜链（84.96°）同链时，原 0.99（≈8°）门槛把斜链尺寸也
        # 吸到 90° 竖线、不跟主管倾斜（31109 632+318 链实锤），3.6° 仍
        # 覆盖 NTS 散布 0.6~2.8° 的吸收需求。
        anchor, unit = chain_line
        own = _v2_norm(_v2_sub(b, a))
        if abs(own[0] * unit[0] + own[1] * unit[1]) > 0.998:
            ta = (a[0] - anchor[0]) * unit[0] + (a[1] - anchor[1]) * unit[1]
            tb = (b[0] - anchor[0]) * unit[0] + (b[1] - anchor[1]) * unit[1]
            a = _v2_add(anchor, _v2_scale(unit, ta))
            b = _v2_add(anchor, _v2_scale(unit, tb))
    screen_axis = _v2_norm(_v2_sub(b, a))
    if screen_axis == (0.0, 0.0):
        return None, 0.0
    dirs = _axis_screen_dirs(proj)
    on_axis = any(abs(screen_axis[0] * d[0] + screen_axis[1] * d[1]) > 0.99
                  for d in dirs)
    if on_axis:
        # 线方向在某轴测轴上（轴族档）：延伸线沿其余轴测轴（轴测图惯例，
        # 尺寸界线平行轴测轴），过滤掉与线近平行的候选。
        cands = [_v2_scale(dirs[i], sign)
                 for i in range(3) if i not in span_axes
                 for sign in (1.0, -1.0)]
        cands = [d for d in cands
                 if abs(d[0] * screen_axis[0] + d[1] * screen_axis[1]) < 0.95]
    else:
        # 线方向非轴族（斜向档）：延伸线沿「与被测方向最垂直的轴测轴」，
        # 与法兰杠横杠同规则（symbols_draw._iso_cross_dir：Z 优先、
        # 判平带内按固定序取 X/Y）。纸面垂直不在任何轴测平面内——等轴
        # 测非保角，世界 60° 斜管投到纸面 171.2°、Z 轴投影 90°，纸面垂
        # 直只有 81.2°：与法兰竖杠差 8.8°（H2/K6 实锤，用户定稿按法兰
        # 杠对齐）。斜线不与任何轴测轴平行（否则上面 on_axis 已命中），
        # 而三轴彼此 60° 均布，选中轴与线夹角必 ≥60°，不会近线扎管。
        cands = []
        best, best_score = None, 0.0
        for d in (dirs[2], dirs[0], dirs[1]):
            score = abs(d[0] * screen_axis[1] - d[1] * screen_axis[0])
            if score > best_score + _ISO_CROSS_TIE_BAND:
                best, best_score = d, score
        if best is not None:
            cands = [best, _v2_scale(best, -1.0)]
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
    tw = _dim_text_width(canvas.pdf, text)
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
        tw = _dim_text_width(canvas.pdf, geom["text"])
        # _seg_hits_obb 是三轴精确 SAT（OBB 两轴 + 线段法向）：命中即
        # 真穿过文本条带，不再有斜线擦边的假命中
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
    _ECC_ALIAS_MM 圈内合一）共享 + 3D 方向近平行 + 原始投影方向近平行
    （|cos|>0.99）。3D 方向门不可省：等轴测把平面 45° 斜管与 Z 竖直
    折到同一页面方向，BR4S-12007 的竖向档与平斜管档共享 ELL CENTER
    被误并入 skew_members，单档盒被抑制且整段盒沿 Z 投影塌成单轴漏画，
    斜管 708/708 分解盒消失。拐角折线链（15077 的 193→820→1180）跨
    方向共享端点，被近平行测试排除、各自独立定线。组内先画成功的档定
    链线、后续成员直接继承（取代 chain_lines 的跨档注册/查询传递）；
    _plan_best_dim 内的护栏继续兜底个别档 snap 位移过大（偏离链线 >8°）
    不归线的情形。
    """
    axes: list[Vec2 | None] = []
    dirs3: list[Vec3 | None] = []
    keys: list[set[tuple]] = []
    for d in dims:
        ra = proj.page(d.p_from, apply_offset=False)
        rb = proj.page(d.p_to, apply_offset=False)
        u = _v2_norm(_v2_sub(rb, ra))
        axes.append(u if u != (0.0, 0.0) else None)
        dv = tuple(t - f for f, t in zip(d.p_from, d.p_to))
        dl = math.sqrt(sum(v * v for v in dv))
        dirs3.append(tuple(v / dl for v in dv) if dl > 1e-9 else None)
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
            if dirs3[i] is None or dirs3[j] is None:
                continue
            if abs(sum(a * b for a, b in zip(dirs3[i], dirs3[j]))) <= 0.99:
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

    链式符号压缩门（T-3001/M4、N9 实锤，2026-12-18）：链式布局把符号件摆到
    符号自然长度（FLBL 盲板 0.82mm），placed 页测在压扁簇内是假信息。腿端
    页面位由注册点**直接决定**的两种情形都不可信 placed：①腿端本身已注册
    （M4 立档，46mm 被拒）；②腿端未注册但落在贴管短路半径 _LANDMARK_SNAP_MM
    内——page() 会把它短路到注册点页面位（N9 斜档腿端距 p_to 5.99 ≤ 10，
    placed=0.82 即档端距）。这两种都用 raw 投影距离定可见性。真插值的腿
    端（H2 腿端距注册点 14.22 > 10，placed 是双点平移混合的估计值）维持
    placed 判定。**raw 通道只在 placed 判定全灭（尺寸原本不可画）时启用**：
    已有可画轴的尺寸照旧 placed-only——首版对每条腿各自追加 raw 通道，把
    K2/K4/N522730001 已画出的单轴档升成双轴改走分解盒（K4 18→15+9），
    图面重构，禁。
    """
    base = proj.page(p_from)
    candidates: list[tuple[int, tuple[Vec3, float]]] = []
    placed_axes: list[int] = []
    for i in range(3):
        if abs(delta[i]) * inch_factor < _MIN_LEG_INCH:
            continue
        leg_end = list(p_from)
        leg_end[i] += delta[i]
        leg_end = tuple(leg_end)
        placed = _v2_len(_v2_sub(proj.page(leg_end), base))
        if placed >= _MIN_LEG_MM:
            placed_axes.append(i)
        else:
            candidates.append((i, (leg_end, placed)))
    if placed_axes:
        return placed_axes
    axes: list[int] = []
    for i, (leg_end, _placed) in candidates:
        if _nearest_registered_mm(proj, leg_end) <= _LANDMARK_SNAP_MM:
            raw = _v2_len(_v2_sub(
                proj.page(leg_end, apply_offset=False),
                proj.page(p_from, apply_offset=False)))
            if raw >= _MIN_LEG_MM:
                axes.append(i)
    return axes


def _nearest_registered_mm(proj: Projector, p: Vec3) -> float:
    """World-space distance from ``p`` to the closest chain-layout point."""
    return min((math.sqrt(sum((a - b) ** 2 for a, b in zip(k, p)))
                for k in proj.point_offsets), default=math.inf)


def _draw_dimension(canvas: _Canvas, proj: Projector, dim: Dimension,
                    units_coords: str, draw_centre: Vec2, *,
                    prefer: Vec2 | None = None,
                    chain_line: tuple[Vec2, Vec2] | None = None,
                    text_pos: str = "near",
                    avoid_from: list[Vec3] | None = None,
                    avoid_to: list[Vec3] | None = None,
                    box: bool = True) -> tuple[bool, Vec2 | None,
                                               tuple[Vec2, Vec2] | None]:
    """Draw one dimension. False when it was inferred but could not be drawn.

    A dropped dimension used to be a bare `return`. It still went into
    `RenderResult.dimensions` and still got written to the sidecar with a
    real value, so the only evidence that a number was missing from the sheet
    was noticing the gap by eye. The caller now turns a False into a warning.

    ``box=False``：斜管段模式（用户定稿 2026-12-12）——共线 off-axis 档
    组的成员不再逐档画正投影分解盒，改走 _plan_best_dim 沿线连续标注；
    整段端点的分解盒由调用方在档位画完后统一画一次（整段一个盒）。

    ``avoid_from/avoid_to``：两端所连管件离开端点的腿方向（世界单位向
    量表，render._fitting_avoid_dirs）——正投影盒的虚线引导边固定画在
    弯头外那侧（用户定稿 2026-12-13），空表回退纯碰撞选边。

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
    if len(span_axes) >= 2 and is_slope_pipe(delta):
        # 坡度管塌缩为主轴单轴：不画分解盒（用户定稿 2026-12-24），
        # 走普通单轴标注——Z 向微坡 ≤50‰ 不值得拆轴
        span_axes = [max(range(3), key=lambda i: abs(delta[i]))]
    # Magnitude only: the side is chosen by collision scoring, and an
    # explicit sidecar offset_mm of 0 (flush on the run) is honoured.
    offset_mm = abs(dim.offset_mm)
    if len(span_axes) >= 2 and not dim.text and box:
        _draw_offset_box(canvas, proj, dim, delta, span_axes,
                         units_coords, draw_centre, offset_mm,
                         avoid_from=avoid_from, avoid_to=avoid_to)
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


def _wedge_penalty(g: Vec2, a: Vec2, b: Vec2) -> float:
    """1.0 when page direction ``g`` points into the sector a..b (+10 deg).

    The smaller angle between a and b is the sector; at exactly 180 deg both
    sides count as inside (the guide edge has nowhere to go).
    """
    if g == (0.0, 0.0) or a == (0.0, 0.0) or b == (0.0, 0.0):
        return 0.0
    ga = math.degrees(math.atan2(a[1], a[0]))
    span = (math.degrees(math.atan2(b[1], b[0])) - ga) % 360.0
    off = (math.degrees(math.atan2(g[1], g[0])) - ga) % 360.0
    if span > 180.0:
        span, off = 360.0 - span, (off - span) % 360.0
    return 1.0 if off <= span + 10.0 or off >= 350.0 else 0.0


def _draw_offset_box(canvas: _Canvas, proj: Projector, dim: Dimension,
                     delta: Vec3, axes: list[int], units_coords: str,
                     draw_centre: Vec2, offset_mm: float,
                     avoid_from: list[Vec3] | None = None,
                     avoid_to: list[Vec3] | None = None) -> None:
    """Skew dimension: dashed corner path along the least-collision axis
    order, dimensioning each axis-aligned leg of that path.

    Only the edges the legs travel (2 of the rectangle, 3 of the cuboid) are
    dashed -- the rest of the full box is noise, the dimensioned path already
    tells the whole story (用户定稿 2026-12-12：多余虚线不画). Every leg of
    the winning corner path is dimensioned even if one of them ends up
    crowded. ``axes`` has already been vetted for page-visible length, so
    no edge here is a hairline.

    ``avoid_from/avoid_to``: world unit directions of other legs leaving
    fittings at each end -- the end guide edges are pinned to the side away
    from them (弯头外，用户定稿 2026-12-13); empty lists fall back to pure
    collision scoring.
    """
    corners = _offset_box_corners(dim.p_from, delta, axes)
    saved = _register_offset_box_pages(proj, dim.p_from, delta, axes, corners)
    try:
        def leg_text(ax: int) -> str:
            return format_length(abs(delta[ax]), units_coords)

        # 弯头外固定侧（用户定稿 2026-12-13）：轴序此前由纯碰撞代价挑，
        # 2 轴序互为镜像两侧、与弯头无关，引导边常扎进所连弯头/支管的
        # 腿里。把两端 avoid 腿方向探到页面空间（raw 同向），按"扇形
        # 楔"罚分：弯头本体画在拐点两腿之间的扇形里，从盒端点（=腿端
        # 切点）看恰是 -管腿方向（指向拐点）到 avoid 腿方向（EP2-端点
        # 对角线，90° 弯头弧上各点从端点看都落在这条方向上）的小夹角
        # 扇形。引导边离开方向落进该扇形（±10° 裕量）即按大权重罚——
        # 起初用点积对齐度量，2105-DWH-31052 实锤漏罚：p_to 端引导边与
        # avoid 腿点积为负、却落在两腿夹角扇形内，虚线仍穿弯头本体。
        # avoid 为空（端点不贴管件、直管延续）罚 0，退回旧行为。罚分只
        # 挑轴序（虚线走向），各腿尺寸线照旧在画时按碰撞自行选边。
        span = max((abs(delta[i]) for i in axes), default=1.0) or 1.0

        def page_avoid(p3: Vec3, dirs: list[Vec3] | None) -> list[Vec2]:
            out: list[Vec2] = []
            if not dirs:
                return out
            base = proj.raw(p3)
            for w in dirs:
                d = _v2_sub(proj.raw(tuple(p3[i] + w[i] * span
                                           for i in range(3))), base)
                n = _v2_len(d)
                if n > 1e-9:
                    out.append(_v2_scale(d, 1.0 / n))
            return out

        avoid_a = page_avoid(dim.p_from, avoid_from)
        avoid_b = page_avoid(dim.p_to, avoid_to)
        full = frozenset(axes)
        best_order: tuple[int, ...] | None = None
        best_cost = 0.0
        u_back = (None if not (avoid_a or avoid_b)
                  else _v2_scale(
                      _v2_norm(_v2_sub(proj.page(dim.p_to),
                                       proj.page(dim.p_from))), -1.0))
        for order in permutations(axes):
            cost, applied, prev = 0.0, frozenset(), dim.p_from
            for ax in order:
                nxt = corners[applied | {ax}]
                _, leg_score = _plan_best_dim(canvas, proj, prev, nxt, leg_text(ax),
                                              offset_mm, [ax], draw_centre)
                cost += leg_score
                applied, prev = applied | {ax}, nxt
            if avoid_a:
                g = _v2_norm(_v2_sub(proj.page(corners[frozenset({order[0]})]),
                                     proj.page(dim.p_from)))
                if g != (0.0, 0.0):
                    cost += _AVOID_PENALTY * max(
                        _wedge_penalty(g, u_back, w) for w in avoid_a)
            if avoid_b:
                s = _v2_norm(_v2_sub(proj.page(dim.p_to),
                                     proj.page(corners[full - {order[-1]}])))
                if s != (0.0, 0.0):
                    # p_to 端虚线边从角点指向端点，离开方向取其反向。
                    g = _v2_scale(s, -1.0)
                    cost += _AVOID_PENALTY * max(
                        _wedge_penalty(g, u_back, w) for w in avoid_b)
            if best_order is None or cost < best_cost:
                best_order, best_cost = order, cost

        # Draw the winning path leg by leg, re-picking each leg's side so a leg
        # also avoids the legs already drawn before it. Only the path edges are
        # dashed (2/3 of the box): the rest of the full rectangle/cuboid is
        # noise the dimensioned path already tells the whole story of
        # (用户定稿 2026-12-12：多余虚线不画). Each edge is drawn before its
        # leg so the leg's placement scoring can see it.
        applied, prev = frozenset(), dim.p_from
        for ax in best_order or ():
            nxt = corners[applied | {ax}]
            a, b = proj.page(prev), proj.page(nxt)
            if _v2_len(_v2_sub(b, a)) > 0.4:
                canvas.dashed(a, b, width=0.22, dash=1.4, record=True)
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



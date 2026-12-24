"""Shared page-space geometry helpers for the render pipeline.

Pure 2D/3D value tools with no render-module dependencies, so renderer
submodules (dimensions, symbols, tables) can import them without circular
imports. Everything here was moved verbatim out of render.py:

- ``Vec2``/``Vec3`` aliases and the ``_v2_*`` tuple arithmetic;
- text metrics (``_cap_height_mm``) and box/ray helpers
  (``_boxes_overlap``, ``_box_edge_toward``);
- segment-vs-segment/box collision predicates used both by collision
  scoring on the canvas and by dimension/label placement.
"""

from __future__ import annotations

import math

Vec2 = tuple[float, float]
Vec3 = tuple[float, float, float]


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


def _v2_mid(a: Vec2, b: Vec2) -> Vec2:
    return ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2)


def _cap_height_mm(font_pts: float) -> float:
    """Helvetica digit cap-height in mm (pt -> mm is 0.3528)."""
    return font_pts * 0.3528 * 0.72


def _boxes_overlap(a: tuple[float, float, float, float],
                   b: tuple[float, float, float, float],
                   pad: float = 0.6) -> bool:
    """AABB overlap test (x, y, w, h boxes) with a breathing ``pad``."""
    return not (
        a[0] + a[2] + pad < b[0] or b[0] + b[2] + pad < a[0]
        or a[1] + a[3] + pad < b[1] or b[1] + b[3] + pad < a[1]
    )


def _box_edge_toward(pos: Vec2, target: Vec2, w: float, h: float) -> Vec2:
    """Where the ray pos->target crosses the w x h box centred on pos."""
    d = _v2_sub(target, pos)
    tx = (w / 2) / abs(d[0]) if abs(d[0]) > 1e-9 else float("inf")
    ty = (h / 2) / abs(d[1]) if abs(d[1]) > 1e-9 else float("inf")
    return _v2_add(pos, _v2_scale(d, min(tx, ty, 1.0)))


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
    px, py = p
    qx, qy = q
    # AABB 快拒（保守外扩，精确不漏）：_seg_hits_box 的命中区 ⊆ 线段
    # AABB 的 0.3mm Chebyshev 膨胀——端点入盒与真交都在两 AABB 内，近
    # 共线分支的 ±0.3mm 是绕线段线的垂直带且投影落 shrunk 段上（端点 =
    # 段上垂足 ⊕ ≤0.3mm 垂直偏移）。95% 的近邻段（render._best_placement
    # 件号摆放 15 万次/图）在这 4 次比较后出局，省掉角点表与最多 4 次
    # _segs_cross。外扩 +1e-9 且严格不等：恰在 0.3mm 容差边的情形全部
    # 落回精确判定，命中结果与评分浮点累加逐位不变。
    band = 0.3000001
    if (max(px, qx) + band < bx or min(px, qx) > bx + bw + band
            or max(py, qy) + band < by or min(py, qy) > by + bh + band):
        return False
    if (bx <= px <= bx + bw and by <= py <= by + bh) or \
       (bx <= qx <= bx + bw and by <= qy <= by + bh):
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
    """线段是否穿过旋转矩形（OBB）：分离轴 SAT 三轴精确判定。

    变径标签沿管向倾斜，与邻管线常平行——AABB 会把平行紧邻线罩进框里
    误报压实，白挪标签；OBB 只在真穿过墨迹条带时命中。
    第三轴必须是线段法向（垂直于线段）：凸形 vs 线段的分离轴只有 OBB
    两轴与线段法向三条，拿线段方向本身当轴时不完备——斜走的线三个投影
    都重叠就假命中（VT522730011 的 466 文字被 4mm 外的链线假判穿滑位）。
    """
    v = (-u[1], u[0])
    corners = []
    for sx in (-half_len, half_len):
        for sy in (-half_wid, half_wid):
            corners.append((centre[0] + u[0] * sx + v[0] * sy,
                            centre[1] + u[1] * sx + v[1] * sy))
    dx, dy = q[0] - p[0], q[1] - p[1]
    axes = (u, v, (-dy, dx))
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



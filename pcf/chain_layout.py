"""Chain layout: schematic-mode run placement in page space.

Split out of render.py so the schematic layout engine lives beside its
length helpers without dragging the whole renderer in (and so later
splits can import it freely). ``_chain_layout`` walks each pipeline's
component graph from its start point, compressing/stretching runs so
spans land in the NTS window; isolated on-pipe riders (supports, flow
arrows) extend their host pipe first via ``_plan_rider_support``. Debug
lists (``_chain_debug``/``_chain_qa``) and the rider tables are module
state reset per sheet.
"""

from __future__ import annotations

import math
from collections import deque
from typing import TYPE_CHECKING

from . import geometry
from .draw_geom import (Vec2, Vec3, _v2_add, _v2_len, _v2_mid,
                        _v2_scale, _v2_sub)
from .model import Component, PcfDocument
from .skeys import classify, reducer_is_eccentric

if TYPE_CHECKING:
    from .render import Projector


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

# 点件（WELD/BOLT/MESSAGE）端距分档阈值（世界 mm）：>阈值=跨管线接缝
# 坐标错位（500mm 系，断口如实就位）；≤阈值=正常焊缝几何（承插入深
# 9~16、坡口 gap、联管节 ≤146），折叠回入口位不产生位错。全语料
# 412 图实测分布：105~146 与 500 之间中空，阈值取 300。
_WELD_GAP_BREAK_MM = 300.0

# 微斜噪声吸附阈值（用户定稿 2026-12-18「真斜管按真实投影角画」）：
# _sym_dir 主轴占比 ≥ 阈值 = 近轴微斜（建模尾差/坐标舍入/3° 级网格旋转），
# 吸附轴投影防微斜分量灌进链向拉歪尺寸线（2105-DWC-31016 阀组尺寸链
# 33°/152° 实锤，2026-12-16「图形要对」）；< 阈值 = 真斜跑，按弦线真实
# 投影角画、不再掰正到正交轴（39005 N4 20° 斜跑 0.9396 实锤）。全语料
# 366 图实测分布：真斜簇 ≤0.985（0.866/0.908/0.9218/0.9396/0.9848 同文
# 件成组出现=真实管线斜向），噪声簇 ≥0.9939，(0.985,0.994) 中空——
# 0.99 落在空档。偏心变径例外（_sym_dir ecc=True 通道）：两端点自带垂
# 直偏心量、弦线歪斜不是真走向，沿用 0.9 宽吸附画回主轴。
_SKEW_SNAP_RATIO = 0.99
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


def _centre_off_line(comp: Component) -> float:
    """组件 CENTRE-POINT 到两 END-POINT 连线的距离（mm）——真拐点判定，
    与 symbols_draw._centre_off_line 同口径（本地实现避免循环 import）。"""
    eps = comp.end_points[:2]
    if len(eps) < 2 or not comp.centre_points:
        return 0.0
    a, b, p = eps[0].xyz, eps[1].xyz, comp.centre_points[0].xyz
    ab = [b[i] - a[i] for i in range(3)]
    ap = [p[i] - a[i] for i in range(3)]
    cr = (ap[1] * ab[2] - ap[2] * ab[1],
          ap[2] * ab[0] - ap[0] * ab[2],
          ap[0] * ab[1] - ap[1] * ab[0])
    n = (ab[0] ** 2 + ab[1] ** 2 + ab[2] ** 2) ** 0.5
    if n < 1e-9:
        return 0.0
    return (cr[0] ** 2 + cr[1] ** 2 + cr[2] ** 2) ** 0.5 / n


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
    永不断开；每段方向 = 该管段世界方向的无 warp 投影（轴向段为轴测
    30° 族；真斜跑按真实投影角画、微斜噪声吸轴，见 _SKEW_SNAP_RATIO），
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

    def _sym_dir(a: Vec3, b: Vec3, ecc: bool = False) -> Vec2 | None:
        # 走向 = 主轴投影（吸附）或弦线投影（真斜跑按真实投影角画，阈值
        # 与语料分布依据见 _SKEW_SNAP_RATIO）。偏心变径（ecc=True）两端
        # 点带垂直偏心量——弦线歪斜不是真走向，沿用 0.9 宽吸附摆回主轴
        # （偏心量由 _eccentric_small_side_offsets 通道另补）；阀/法兰/同心
        # 变径等直通件 EP 与管严格共线，弦线即真方向不受影响。
        w = (b[0] - a[0], b[1] - a[1], b[2] - a[2])
        ln = math.sqrt(w[0] * w[0] + w[1] * w[1] + w[2] * w[2])
        if ln <= 1e-9:
            return None
        k = max(range(3), key=lambda i: abs(w[i]))
        if abs(w[k]) / ln < (0.9 if ecc else _SKEW_SNAP_RATIO):
            return _pdir(a, b)
        b2 = list(a)
        b2[k] += w[k]
        return _pdir(a, (b2[0], b2[1], b2[2]))

    def _seam_corner(p: Vec2, u: Vec2, q: Vec2, v: Vec2) -> Vec2 | None:
        """相遇缝合拐点：入口行进线（过 p 沿 u）与出口腿线（过 q 沿 v）的交点。

        两线共点/近平行（弯头转角贴 0°/180° 的退化）回 None 走弹性闭合；
        交点须在入口行进前方（t>0）且离占位点 0.5mm 以上（腿长非零）。
        """
        det = u[0] * v[1] - u[1] * v[0]
        if abs(det) < 1e-6:
            return None
        dx, dy = q[0] - p[0], q[1] - p[1]
        t = (dx * v[1] - dy * v[0]) / det
        if t <= 0.0:
            return None
        hit = (p[0] + t * u[0], p[1] + t * u[1])
        if _v2_len(_v2_sub(q, hit)) < 0.5:
            return None
        return hit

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
            # 零长垫片（ga≈gb）没有"两侧"可跨：拒边会把垫片自身邻边也
            # 全部拒掉（垫片两端同点，任何经过该点的对都匹配），链式
            # 在此断组——TV/XV 各成一带、法兰两端分落两带画出跨页巨线
            # （SL5-22221 TV-22221↔XV-22225 实锤）。放行，BFS 正常穿垫片。
            if geometry.dist(ga, gb) <= 1e-6:
                continue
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
        # 长跨焊缝不摆直（定稿 2026-12 两版返工）：两端相距远超容差的
        # WELD 记录（PHWR-22915 实锤：立管端到三通支管 500mm）是坐标错
        # 位标记，不是缺失直管段——焊点下面直接连三通，中间没有管子。
        # 照弦线摆=发明无弯头记录的拐角，顺来向摆=发明不存在的直管，
        # 都是无中生有；走下面点件折叠回接头点才是事实。焊点圆心取第
        # 一端点在 render.py 焊点阶段处理（世界中点最近点回退会被无关
        # 近邻抢锚浮空）。
        if cls == "PIPE" and not others:
            # 短管拯救：两端距在 tol 内的短管也要占住图面档位长度，否则远端被吸回
            # 近端画成零长度；只写占位不延伸 frontier——短管不做走链通道（防闭合差连锁）。
            exact = [c for c in _cps(comp) if geometry.dist(c, s) > 1e-6]
            if exact:
                far = max(exact, key=lambda c: geometry.dist(s, c))
                # 同 PIPE 分支：微斜吸附轴投影（防微斜分量灌进链向）
                d = _sym_dir(s, far) or _pdir(s, far) or din
                # 骑管撑长计入需求长度（用户定稿：撑长目的就是占真实链长，
                # 分页测量遍同样计入——放不下就随正常装箱拆页）
                _write(idx, far, _v2_add(p_in, _v2_scale(
                    d, _chain_pipe_len(geometry.dist(s, far), pipe_scale)
                    + _RIDER_EXTRA.get(id(comp), 0.0))), s)
            return
        if cls == "PIPE" and others:
            far = max(others, key=lambda c: geometry.dist(s, c))
            # 同 _sym_dir 分层语义（阈值与依据见 _SKEW_SNAP_RATIO）：微斜噪
            # 声（占比 ≥0.99）吸附轴投影，防 8% 级微斜分量灌进链向拉歪尺寸
            # 线（31016 阀组 33°/152° 实锤）；真斜跑（<0.99）保留弦线——按
            # 真实投影角画、不再掰正到正交轴（用户定稿 2026-12-18，39005
            # N4 20° 斜跑实锤）。
            d = _sym_dir(s, far) or _pdir(s, far) or din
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
                span = (pos[far][0] - pos[s][0]) * d[0] \
                    + (pos[far][1] - pos[s][1]) * d[1]
                if span < 2.0:
                    # 对接位过近/反向：相向两链走过头，far 的占用位落在
                    # 入口 s 的反向侧（或不足最小可画跨距）。管长恒正无
                    # 法表达负跨距，横跨画线必然反向、插进对侧符号里
                    # （HOS-12004 旁路管 52 插进阀门、CAT1-12001 管45
                    # 反向画 54.9mm 实锤）。按全量 gapv 登记闭环，补偿
                    # 链把 far 侧支链拉回正向对接位（弹性两臂吃不满时
                    # joint-ext 延长对面直管去接）；正向远距 gap 才是直
                    # 管弹性，保持横跨不修。判定必须先于 perp 分支：
                    # 反向脱开常伴随横向错位（perp>2），原顺序会被 perp
                    # 分支截胡只修横向，反向大脱开留给横跨管画反向超长
                    # 线（CAT1-12001 实锤）。
                    closures.append((far, s, _v2_sub(req, pos[s])))
                    _chain_qa.append(
                        f"QA chord overlap: far={far} frm={s} "
                        f"gap={_v2_len(gapv):.2f}")
                elif perp > 2.0:
                    # 横向错位超阈（正向对接）：两端点分属两条链、写入位
                    # 置横向脱开，直接横跨会把本该沿 d 的直管画成斜线。
                    # 登记闭环把 far 侧拉回 d 轴线；轴向差仍是直管弹性，
                    # 保持横跨。
                    closures.append((far, s, _v2_add(
                        perp_v, _v2_sub(pos[far], pos[s]))))
                    _chain_qa.append(
                        f"QA chord fix: far={far} frm={s} perp={perp:.2f}")
                else:
                    _chain_qa.append(
                        f"QA chord: far={far} frm={s} "
                        f"gap={_v2_len(gapv):.2f}")
        elif comp.centre_points and len(comp.end_points) >= 2 \
                and _centre_off_line(comp) > 1.0 \
                and cls not in ("ELBOW", "TEE", "SUPPORT",
                                "OLET", "REDUCER", "MULTIPORT"):
            # 真拐点件按拐点摆位（同 ELBOW corner 口径）——纯几何门，类别
            # 无关（用户定稿「拐点是端口镜像，与仪表没有本质关系」：角式
            # 仪表 RA**、角阀 AV** 同覆盖）。排除表是语义保护不是类别定义：
            # ELBOW/TEE 拐点数学有专属分支（本分支在其前，不挡会被吞）；
            # SUPPORT 底座/OLET 宿管贴附点/REDUCER 偏心中面/MULTIPORT 集
            # 合管的中心点不是流道拐点。若按双端对角线摆位，绘制端按腿盖
            # 章的拐点几何与链式系形状不同：不 POP 则腿向错、POP 则下游
            # 管失位，两轮返工（PL-22241 CA** 立管画水平/符号脱开实锤）。
            # 拐点摆位让符号两腿与上下游管同在链式系，绘制直接用链式位。
            c3 = comp.centre_points[0].xyz
            # 拐点沿真实入口腿向（s→中心的世界投影）摆——同 ELBOW 口径：
            # 拐点本质是端口镜像（两端口各沿自身腿向等距汇于拐点），入口
            # 腿向只取决于 s→中心的世界几何，不信上游/起步传来的 din
            # （种子起步方向曾是相距最远两点对的弦线，PSV-16071 EP1 腿
            # 被对角弦带成 58.6° 实锤）。
            din_real = _sym_dir(s, c3) or _pdir(s, c3) or din
            corner = _v2_add(p_in, _v2_scale(din_real, _SCHEMATIC_LEG_MM))
            if not _write(idx, c3, corner, s):
                _chain_debug.append(
                    f"CORNER centre occupied: idx={idx} "
                    f"existing={pos[c3]} corner={corner}")
            far = max((c for c in others if c != c3),
                      key=lambda c: geometry.dist(c3, c), default=None)
            if far is not None:
                d = _sym_dir(c3, far) or _pdir(c3, far) or _pdir(s, far) or din
                req = _v2_add(corner, _v2_scale(d, _SCHEMATIC_LEG_MM))
                if _write(idx, far, req, c3):
                    frontier.append((far, d))
                else:
                    closures.append((far, c3, _v2_sub(req, pos[c3])))
            for c in others:
                if c not in (c3, far) and not _write(idx, c, corner, s) \
                        and _v2_len(_v2_sub(pos[c], corner)) > 0.4:
                    closures.append((c, s, (0.0, 0.0)))
        elif cls == "ELBOW" and others:
            far = others[0]
            # 出口腿方向 = 中心→出口的世界轴投影；用 s→far 弦线会把 90°
            # 弯头画成 30°/72° 等错误转角（弦线是两腿对角线）
            c3 = comp.centre_points[0].xyz if comp.centre_points else s
            # 拐点沿真实入口腿方向（s→中心的世界投影）摆——不信上游
            # frontier 传来的 din：链式入口方向带数据噪声时（PL-22111
            # 弯头3 上游 WELD 两端 3.49mm 坐标错位给假 x 向）拐点会脱
            # 离真实管向，出口腿与下游断向（"折了一下再向下"）；正常链
            # din 与真实腿向一致不受影响（搭积木：交接处按自己的几何摆）。
            din_real = _sym_dir(s, c3) or _pdir(s, c3) or din
            corner = _v2_add(p_in, _v2_scale(din_real, _SCHEMATIC_LEG_MM))
            d = _sym_dir(c3, far) or _pdir(c3, far) or _pdir(s, far) or din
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
                # 相遇缝合（用户定稿 2026-12-16「图形要对，图变大就多分
                # 一页」）：出口端被对侧链占位时，拐点改取入口行进线与出
                # 口腿线（过占位沿腿向）的交点——两腿各沿真实方向、腿长
                # 自然伸缩。旧法画两占位 pos 的连线，方向两边都不贴
                # （PL-22111 斜管下端 90° 弯头实锤：斜管 56.6° → 30° 缝
                # 合线 → 竖直，多折一下读作 135° 弯头）。
                seam = _seam_corner(p_in, din, pos[far], d)
                if seam is not None:
                    delta = _v2_sub(seam, corner)
                    _shift_subtree(c3, delta, set())
                    _chain_debug.append(
                        f"ELBOW seam: idx={idx} delta="
                        f"({delta[0]:.1f},{delta[1]:.1f})")
                else:
                    closures.append((far, anchor,
                                     _v2_sub(req, pos[anchor])))
                    _chain_debug.append(
                        f"ELBOW closure: idx={idx} "
                        f"err={_v2_sub(req, pos[far])}")
            _chain_debug.append(
                f"ELBOW placed: idx={idx} "
                f"leg0={_v2_len(_v2_sub(pos[c3], pos[s])):.2f} "
                f"leg1={_v2_len(_v2_sub(pos[far], pos[c3])):.2f} "
                f"far_owner={parent.get(far)}")
        elif cls == "TEE":
            c3 = (comp.centre_points[0].xyz if comp.centre_points else s)
            # 中心点沿入口点→中心的世界方向落位：从支管侧进入时 din 是
            # 来向管轴而非支管轴（PHWR-22915 实锤：长跨焊缝摆直后 tee
            # 从支管端进入，din=横管向、支管真实朝下）；从主管侧进入时
            # s→c3 沿主管轴，与旧 din 等价且始终贴几何。
            centre = _v2_add(p_in, _v2_scale(_pdir(s, c3) or din,
                                             _SCHEMATIC_LEG_MM))
            if comp.centre_points:
                _write(idx, c3, centre, s)
            for c in others:
                d = _sym_dir(c3, c) or _pdir(c3, c) or _pdir(s, c) or din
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
            # 点件：直通。进 others 的接点必是拉开端（重合端已被 point_tol
            # 过滤、经共享点 BFS 续链）。按端距分两档（全语料 412 图实测
            # 双峰：≤300 全是正常焊缝几何——承插入深 9~16mm、联管节 gap
            # 105~146mm；>300 全是 500mm 系跨管线接缝坐标错位，中空区
            # 300~500 无样本，阈值取 300）：
            # · gap > 阈值 = 坐标错位标记：按「入口图面位 + 真实位移方向 ×
            #   链比例档长」就位、断口距离如实呈现（PHWS-22915 实锤：500mm
            #   错位被旧「吸附同位」压到横管端页面点、立管画成 105° 斜线；
            #   只有幻影件允许平移拉齐——2026-12 用户定稿）。
            # · gap ≤ 阈值 = 正常焊缝几何（承插/坡口/联管节）：折叠回入口位。
            #   若也按真实位移摆，承插焊（WELD 两端=插入深度，方向指向管内）
            #   会把对侧件反向拉回焊缝内叠画——SL5-22221 变径与 100mm 管
            #   完全重叠实锤（WS 9.07mm 把变径小端拖回管内 12mm 档位）。
            for c in others:
                gap = geometry.dist(c, s)
                if gap > _WELD_GAP_BREAK_MM:
                    d = _sym_dir(s, c) or _pdir(s, c) or din
                    req = _v2_add(p_in, _v2_scale(
                        d, _chain_pipe_len(gap, pipe_scale)))
                else:
                    req = p_in
                if not _write(idx, c, req, s):
                    closures.append((c, s, _v2_sub(req, p_in)))
            if others:
                c0 = others[0]
                frontier.append((c0, _sym_dir(s, c0) or _pdir(s, c0) or din))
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
            # _sym_dir 分层吸附（阈值见 _SKEW_SNAP_RATIO）；偏心变径走
            # ecc=True 宽吸附——两端点自带垂直偏心量、弦线歪斜不是真走
            # 向，摆回主轴后偏心量由 _eccentric_small_side_offsets 通道补
            # （阀/法兰/同心变径弦线即真方向，微斜噪声吸轴、真斜按真实
            # 投影角画）。
            d = _sym_dir(s, far, reducer_is_eccentric(comp.type,
                                                      comp.skey)) \
                or _pdir(s, far) or din
            req = _v2_add(p_in, _v2_scale(d, natural))
            if _write(idx, far, req, s):
                if comp.centre_points:
                    cp = comp.centre_points[0].xyz
                    # OLET 贴附中心点常与宿主管端建模尾差共点（≤tol 双键，
                    # 1000-CWR-10006 实锤：主管端 z=.163、中心点/WELD
                    # z=.162，尾差 1μm）。中心点经 centre_points 通道写位，
                    # 不走 others 的 tol 过滤，中点落位会把它摆上支管方向
                    # （世界 +Z=页面竖直）浮离主管链线——尺寸端点读这个键
                    # 整档歪斜且两侧反向（387 档 -34.8°、2135 档 -27.7°，
                    # 后续档两端全在链线保持 -30°，同一串链两组角度不一）。
                    # 有共点已摆键即吸附其图面位，无才落支管方向中点。
                    near = next((k for k in pos
                                 if geometry.dist(k, cp) <= tol), None)
                    _write(idx, cp, pos[near] if near is not None
                           else _v2_mid(p_in, pos[far]), s)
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

            def _commit_arm(pts: list[Vec3], picked: dict[int, Vec2],
                            target: Vec2, root: Vec3) -> None:
                """落盘臂伸缩：w(j) = target - Σ_{k<j} Δ_k 逐区间平移。

                段 j 净伸缩恰为 Δ_j、root 端位移恰为 target，stop（分叉
                点，pts[-1]）不动，臂外侧枝随挂点刚性跟随。
                """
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

            def _arm_shift(root: Vec3, target: Vec2,
                           stop: Vec3 | None) -> bool:
                """沿 root→stop 谱系臂贪心伸缩各段吃满 target。

                每段两种操作：延长（沿段轴正放）或缩短（反向收），容量
                按段类型：直管延到 400 / 缩到余 3；弯头三通腿当短管
                ±腿长；刚性符号段不进池（零挪动，见池构建注释）。段类
                别分优先级（直管 >
                腿）、同档内取投影最大的操作吃 min(投影, 容
                量)，容量随吃递减、未耗尽可复用（等轴测两轴互成 60°，
                单方向吃分量会再引入正交残差、需回头续吃，一次性移除
                操作会饿死），吃满（remain < 0.4）才落盘返回 True；吃
                不满不落盘返回 False，交下一级兜底。落盘按
                w(j) = target - Σ_{k<j} Δ_k 逐区间平移（_commit_arm）。
                """
                pts = _anc(root)
                if stop is not None and stop in pts:
                    pts = pts[:pts.index(stop) + 1]
                if len(pts) < 2:
                    _chain_debug.append(f"arm fail: short arm root={root}")
                    return False
                pool: list[list] = []
                # 段优先级：0 直管（弹性件，闭差首选） / 1 弯头三通腿 /
                # 刚性符号段不进池（零挪动）。同档内才比投影——纯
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
                        # 刚性符号段不进池（与 _joint_ext_solve「符号段
                        # 不伸缩」同一定稿：符号恒等比，占位压到本体自
                        # 然宽以下符号必向两侧溢出盖邻件——17016 PCV
                        # 占位压 3.47 低于 CV 本体自然宽 13.86、阀体两
                        # 侧各伸 ~1.7mm 盖住垫片缝直打法兰杠实锤；延长
                        # 向也弃——占位拉开会把端面接缝拉断（OLET 断口
                        # 0.9mm 实锤）。臂上直管/腿吃不满时零落盘交②级
                        # 锚臂，锚臂也无容量再落 joint-ext/box-shift。
                        continue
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
                        break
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
                        break
                    i, u, cap = best[0], best[1], best[2]
                    take = min(best_p, cap)
                    step = (u[0] * take, u[1] * take)
                    picked[i] = _v2_add(picked.get(i, (0.0, 0.0)), step)
                    remain = _v2_sub(remain, step)
                    best[2] = cap - take
                    if best[2] <= 1e-9:
                        pool.remove(best)
                if _v2_len(remain) >= 0.4:
                    # 严格模式吃不满零落盘（先算后动，交下一级兜底）。
                    return False
                _commit_arm(pts, picked, target, root)
                return True

            def _joint_ext_solve(q: Vec3, anchor: Vec3,
                                 fork: Vec3 | None, gap: Vec2) -> None:
                """组内闭环兜底：两臂"只延长"联合贪心吃 gap。

                严格双臂伸缩死于方向锥死区后，单臂自己的延长方向族张
                不出残差方向（q 臂只剩反向压缩、anchor 臂腿不可压），
                但两臂延长向合起来通常能张满平面（等轴测两轴互成 60°，
                单臂死区恰是另一臂的延长锥）。联合池只取延长向、符号
                段不进池：符号恒等比，跨段伸缩必溢出/留缝（1000-PL-
                12001 旁路 5 处符号溢出 2.2~3.5mm、管压到 7.2mm 实
                锤）；直管/腿延长=多画管线，视觉无害——闭环按"长的一
                条路"画，短的一边延长去接（用户定稿 2026-12）。q 侧
                op 使 gap += d·take、anchor 侧使 gap -= d·take，统一
                gap -= v·take（v = ±d）后共池贪心；各自 Σpicked 落盘
                （残差不灌 fork 邻段）。吃不动即止，剩余交弦线弹性/
                腿端豁免。
                """
                arms: list[tuple[Vec3, list[Vec3], float]] = []
                for root, sign in ((q, -1.0), (anchor, 1.0)):
                    pts = _anc(root)
                    if fork is not None and fork in pts:
                        pts = pts[:pts.index(fork) + 1]
                    if len(pts) >= 2:
                        arms.append((root, pts, sign))
                pool: list[list] = []
                for _root, pts, sign in arms:
                    for i in range(len(pts) - 1):
                        pq, pi = pts[i], pts[i + 1]
                        if pq not in pos or pi not in pos:
                            continue
                        seg = _v2_sub(pos[pq], pos[pi])
                        n = _v2_len(seg)
                        if n < 1e-6:
                            continue
                        cls = classify(real[parent[pq][1]].type,
                                       real[parent[pq][1]].skey)
                        if cls == "PIPE":
                            tier = 0
                        elif cls in ("ELBOW", "TEE"):
                            tier = 1
                        else:
                            continue        # 符号段不伸缩（恒等比）
                        d = (seg[0] / n, seg[1] / n)
                        v = (sign * d[0], sign * d[1])
                        pool.append([pts, i, v, 400.0, tier, sign])
                remain = gap
                picked: dict[int, dict[int, Vec2]] = {}
                rounds = 0
                while _v2_len(remain) >= 0.4:
                    rounds += 1
                    if rounds > 400:
                        break
                    best, best_p, best_t = None, 0.05, 3
                    for op in pool:
                        proj = remain[0] * op[2][0] + remain[1] * op[2][1]
                        if proj <= 0.05:
                            continue
                        if op[4] < best_t or (op[4] == best_t
                                              and proj > best_p):
                            best, best_p, best_t = op, proj, op[4]
                    if best is None:
                        break
                    take = min(best_p, best[3])
                    pts, i, v, sign = best[0], best[1], best[2], best[5]
                    step = (v[0] * take, v[1] * take)
                    # 段净伸缩 Δ = d·take = sign·step（延长向落盘）
                    dq = (sign * step[0], sign * step[1])
                    arm_pk = picked.setdefault(id(pts), {})
                    arm_pk[i] = _v2_add(arm_pk.get(i, (0.0, 0.0)), dq)
                    remain = _v2_sub(remain, step)
                    best[3] -= take
                    if best[3] <= 1e-9:
                        pool.remove(best)
                for root, pts, _sign in arms:
                    pk = picked.get(id(pts))
                    if not pk:
                        continue
                    eff = (0.0, 0.0)
                    for vv in pk.values():
                        eff = _v2_add(eff, vv)
                    _chain_debug.append(
                        f"joint ext: root={root} "
                        f"eff=({eff[0]:.1f},{eff[1]:.1f}) "
                        f"left={_v2_len(remain):.1f}")
                    _commit_arm(pts, pk, eff, root)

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
                    # 组内闭环（两侧包盒均未登记）：两臂严格伸缩死于方向
                    # 锥死区后，先两臂"只延长"联合贪心吃残差（_joint_
                    # ext_solve：符号零伸缩、管/腿只画长不画短——旁路保
                    # 持自然长度不被挤压，短的一边延长去接）；仍闭合不
                    # 上且闭合点为弯头/三通腿端时，子树平移会把剩余残差
                    # 整段灌进腿——6.75mm 腿横拉成 30mm+ 歪腿（77.8°
                    # QA skew，1000-PL-12001 "弯头折过来"实锤）——腿端
                    # 保持错位交直管弹性横跨（直管闭环不修的同一设计行
                    # 为）；非腿端闭合仍按原子树平移接上。
                    _joint_ext_solve(q, anchor, fork, resid_v)
                    req = _v2_add(pos[anchor], off)
                    resid_v = _v2_sub(pos[q], req)
                    hit = parent.get(q)
                    comp = real[hit[1]] if hit is not None else None
                    is_leg = comp is not None and classify(
                        comp.type, comp.skey) in ("ELBOW", "TEE") and (
                        not comp.centre_points
                        or all(geometry.dist(q, p.xyz) > 1e-6
                               for p in comp.centre_points))
                    if not is_leg:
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
            # 起步方向：偏心变径走 ecc 宽吸附主轴（弦线含偏心歪斜、回走会把
            # 歪方向传给挂在组根上的三通/弯头入口腿）；微斜吸附与真斜回弦
            # 同 _sym_dir 分层（阈值见 _SKEW_SNAP_RATIO）。
            if others0:
                tgt = max(others0, key=lambda c: geometry.dist(anchor0, c))
                din = (_sym_dir(anchor0, tgt,
                                reducer_is_eccentric(comp.type, comp.skey))
                       or _pdir(anchor0, tgt))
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
            # 同上：微斜吸附起步，真斜回弦
            din = (_sym_dir(s, f, reducer_is_eccentric(comp.type, comp.skey))
                   or _pdir(s, f)
                   if f is not None else (1.0, 0.0))
        # 拐点件起步：行进方向取 s→中心（s→f 是弦线，方向错）；微斜吸附
        # （真斜腿回弦）。拐点本质是端口镜像——两端口各沿自身腿向等距汇
        # 于拐点，与组件类别无关（用户定稿）：弯头/三通无条件；其余凡真
        # 拐点（中心离 EP 连线 >1mm）——角式仪表 RA**、角阀 AV** 同覆盖；
        # 排除表同摆位分支：中心点语义不是流道拐点的类别（SUPPORT 底座/
        # OLET 宿管贴附点/REDUCER 偏心中面/MULTIPORT 集合管）。
        cls0 = classify(comp.type, comp.skey)
        if comp.centre_points and (
                cls0 in ("ELBOW", "TEE")
                or (_centre_off_line(comp) > 1.0
                    and cls0 not in ("SUPPORT", "OLET", "REDUCER",
                                     "MULTIPORT"))):
            din = (_sym_dir(s, comp.centre_points[0].xyz)
                   or _pdir(s, comp.centre_points[0].xyz)) or din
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

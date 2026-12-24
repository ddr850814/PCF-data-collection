"""NTS 1:1 自动分页装箱（纯数据规划，不依赖渲染器）。

分页优先沿管线邻接链划分连续区间：每页是链上连续的一段，小支路跟随
主链节点、超窗长支路拆成独立连续链，页联合盒不得超过可用窗口；在最少
可行页数下用动态规划使各页零件数尽量均匀。单件自身超窗等不能按整件
划分的情形，回退到窗口网格切片（长直管可在穿越点切开）。链式区间 DP
的页可行性同时受图幅窗口与 BOM 行容量约束（材料表满的页自动再拆，
单链节点自身超容量的保底整页塞、由绘制侧截断+警告兜底；网格回退路径
BOM 行数仅警告）。
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from itertools import product

Vec3 = tuple[float, float, float]

# 打包图面上的最小切分段长：小于它的段不切管（避免 12mm 碎段两头挂满
# 接续标注/尺寸），跨格接头改走组件接续（outs 里 pipe_idx=-1 的条目）。
_MIN_SEG_MM = 18.0

# 链式塌缩叠画判定阈值（打包图面 mm）：平行线段页距与投影重叠长度同时
# 越限才判叠画对——法兰/焊缝两侧相邻共线段重叠长度为 0，不会误伤。
# <0.8 精确塌缩叠画；0.8~3.5 并排过近，尺寸标注在两线间放不下也拆
# （全语料实测 0.8~3.5 带 24 对，3.5 以上标注放得下不拆）。
_COLLAPSE_DIST_MM = 0.8
_COLLAPSE_NEAR_MM = 3.5
_COLLAPSE_OVERLAP_MM = 1.0
_COLLAPSE_MIN_SEG_MM = 2.0


def _seg_gap(sa, sb):
    """两条线段的最小距离（页面 mm）。"""
    def pt_seg(p, a, b):
        abx, aby = b[0] - a[0], b[1] - a[1]
        apx, apy = p[0] - a[0], p[1] - a[1]
        l2 = abx * abx + aby * aby
        t = max(0.0, min(1.0, (apx * abx + apy * aby) / l2)) if l2 > 1e-18 else 0.0
        return math.hypot(apx - abx * t, apy - aby * t)
    return min(pt_seg(sa[0], sb[0], sb[1]), pt_seg(sa[1], sb[0], sb[1]),
               pt_seg(sb[0], sa[0], sa[1]), pt_seg(sb[1], sa[0], sa[1]))


def _seg_overlap(sa, sb, unit_a):
    """平行两段沿 unit_a 方向的投影重叠长度（页面 mm）。"""
    def along(p):
        return p[0] * unit_a[0] + p[1] * unit_a[1]
    ta = sorted((along(sa[0]), along(sa[1])))
    tb = sorted((along(sb[0]), along(sb[1])))
    return max(0.0, min(ta[1], tb[1]) - max(ta[0], tb[0]))


def collapse_pairs(info: SheetInfo, skip: frozenset[int] = frozenset()
                   ) -> list[tuple[int, int]]:
    """打包位表上检测"链式塌缩叠画"的平行线段对，返回 (i, j) 组件列表。

    两条平行线之间的连接腿被链式布局压到符号最小腿长后，原始投影本不
    重叠的两条管会精确叠画（页距≈0，如 BR4S-39001 旁路平行段）；页距
    0.8~3.5mm 的并排过近对（两线间放不下尺寸标注）一并强拆。判定线段
    = 直管轴 + 符号件腿段（弯头/三通/真拐点件/支管台的接点↔拐点中心，
    由 _measure_chain 建入 leg_axes），弯头腿贴直管这类叠画同样命中。
    分页规划据此把重叠对强制拆到不同页（分图避让）。skip：双写副本/
    排除件等画虚线的组件索引，不参与判定。
    """
    leg_axes = info.leg_axes
    segs_by_comp: dict[int, list] = {}
    for i, axis in enumerate(info.pipe_axes):
        if i in skip:
            continue
        segs: list = []
        if axis is not None and info.pipes[i]:
            pa, pb = info.pos.get(axis[0]), info.pos.get(axis[1])
            if pa is not None and pb is not None and \
                    math.hypot(pb[0] - pa[0], pb[1] - pa[1]) >= _COLLAPSE_MIN_SEG_MM:
                segs.append((pa, pb))
        if leg_axes is not None:
            for a, b in leg_axes[i] or ():
                pa, pb = info.pos.get(a), info.pos.get(b)
                if pa is None or pb is None:
                    continue
                if math.hypot(pb[0] - pa[0], pb[1] - pa[1]) < _COLLAPSE_MIN_SEG_MM:
                    continue
                segs.append((pa, pb))
        if segs:
            segs_by_comp[i] = segs

    def _hit(seg_a, seg_b):
        (pa, pb), (pc, pd) = seg_a, seg_b
        dxa, dya = pb[0] - pa[0], pb[1] - pa[1]
        dxc, dyc = pd[0] - pc[0], pd[1] - pc[1]
        la = math.hypot(dxa, dya)
        lc = math.hypot(dxc, dyc)
        ua = (dxa / la, dya / la)
        ub = (dxc / lc, dyc / lc)
        if abs(ua[0] * ub[0] + ua[1] * ub[1]) < 0.999:
            return False
        return (_seg_gap(seg_a, seg_b) < _COLLAPSE_NEAR_MM
                and _seg_overlap(seg_a, seg_b, ua) >= _COLLAPSE_OVERLAP_MM)

    ids = sorted(segs_by_comp)
    # 包盒粗筛（原组件两两 any(_hit) 是 O(n²)×段对精判）：两组件段集的
    # AABB 间距 > _COLLAPSE_NEAR_MM 时任何段对都不可能近到阈值内，直接
    # 跳过精判——平行/重叠判定阈值不变，只省掉远距对的空转
    boxes_c: dict[int, tuple[float, float, float, float]] = {}
    for i in ids:
        xs, ys = [], []
        for a, b in segs_by_comp[i]:
            xs.extend((a[0], b[0]))
            ys.extend((a[1], b[1]))
        boxes_c[i] = (min(xs), min(ys), max(xs), max(ys))
    pairs: set[tuple[int, int]] = set()
    for x, i in enumerate(ids):
        bi = boxes_c[i]
        for j in ids[x + 1:]:
            bj = boxes_c[j]
            if (max(bi[0] - bj[2], bj[0] - bi[2], 0.0) ** 2
                    + max(bi[1] - bj[3], bj[1] - bi[3], 0.0) ** 2) \
                    >= _COLLAPSE_NEAR_MM ** 2:
                continue
            if any(_hit(sa, sb) for sa in segs_by_comp[i]
                   for sb in segs_by_comp[j]):
                pairs.add((i, j))
    return sorted(pairs)


@dataclass
class SheetInfo:
    """测量遍产物（由 render._measure_chain 构建），对齐组件文档序。"""
    boxes: list[tuple[float, float, float, float] | None]  # 打包图面盒(含余量)
    pts: list[list[Vec3]]          # 每件已映射世界点
    pipes: list[bool]              # 直管切点候选
    pipe_axes: list[tuple[Vec3, Vec3] | None]  # 直管轴向两端(世界坐标)
    bom_keys: list[tuple | None]   # BOM 行 key（None=不进 BOM）
    pos: dict[Vec3, tuple[float, float]] = field(default_factory=dict)  # 打包位表
    riders: frozenset[int] = frozenset()  # 管架/流向箭头索引（归页跟随依附管段）
    leg_axes: list[list[tuple[Vec3, Vec3]] | None] | None = None
    # 符号件流道腿段（接点↔拐点中心，世界坐标），与组件索引对齐；None=旧调用方未建


@dataclass
class PagePlan:
    """One planned sheet: components, cut pipe pieces, and boundary gaps."""
    cell: tuple[int, int]         # 唯一页标签：网格坐标或链式页序 (page, 0)
    # 本页组件原索引（文档序）；被切管可出现在多页，未切件只出现一次
    comp_ids: list[int] = field(default_factory=list)
    # 本页内的被切管段：(pipe_idx, 段端 a, 段端 b)（世界坐标）
    pieces: list[tuple[int, Vec3, Vec3]] = field(default_factory=list)
    # 本页边界断口：(切点, 邻格 cell, pipe_idx, inboard 本侧段另一端世界点)
    outs: list[tuple[Vec3, tuple[int, int], int, Vec3]] = field(default_factory=list)


def _union(a, b):
    """Union of two plan boxes; either side may be None."""
    if a is None:
        return b
    if b is None:
        return a
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def _point_clusters(entries: list[tuple[int, Vec3]], tol: float
                    ) -> list[list[int]]:
    """连接点容差聚类：容差桶 + 3×3×3 邻域把彼此距离 ≤ tol 的点归簇，
    返回簇 → entry 索引列表。"""
    buckets: dict[tuple[int, int, int], list[int]] = {}
    cluster_of: dict[int, int] = {}
    clusters: list[list[int]] = []
    for ei, (_i, w) in enumerate(entries):
        bk = tuple(math.floor(v / tol) for v in w)
        cid = None
        for dk in product((-1, 0, 1), repeat=3):
            nb = (bk[0] + dk[0], bk[1] + dk[1], bk[2] + dk[2])
            for ej in buckets.get(nb, []):
                if math.dist(entries[ej][1], w) <= tol:
                    cid = cluster_of[ej]
                    break
            if cid is not None:
                break
        if cid is None:
            cid = len(clusters)
            clusters.append([])
        clusters[cid].append(ei)
        cluster_of[ei] = cid
        buckets.setdefault(bk, []).append(ei)
    return clusters


def _fits(box: tuple[float, float, float, float], uw: float, uh: float) -> bool:
    """页联合盒能否原样装入可用窗口。"""
    return box[2] - box[0] <= uw + 1e-6 and box[3] - box[1] <= uh + 1e-6


def _main_chain_groups(members: set[int], adj: dict[int, set[int]]) -> list[list[int]]:
    """取一棵确定性生成树的长链，支路子树整体并入最近的主链节点。

    即使法兰/垫片/焊点在同一接点形成小环，生成树边也都是真实连接；
    因此主链的任意连续区间连同随附支路，在原件邻接图上仍是一整段。
    """
    def bfs(seed: int):
        dist = {seed: 0}
        parent = {seed: None}
        queue = [seed]
        for cur in queue:
            for nb in sorted(adj[cur]):
                if nb not in members or nb in dist:
                    continue
                dist[nb] = dist[cur] + 1
                parent[nb] = cur
                queue.append(nb)
        return dist, parent

    # 双 BFS 取长链。并列时取文档序较小者，保证每次出图顺序稳定。
    first = min(members)
    dist0, _ = bfs(first)
    a = max(members, key=lambda i: (dist0[i], -i))
    dist_a, parent = bfs(a)
    b = max(members, key=lambda i: (dist_a[i], -i))
    path = []
    cur = b
    while cur is not None:
        path.append(cur)
        cur = parent[cur]
    path.reverse()                       # a → b
    on_path = set(path)

    children = {i: [] for i in members}
    for i, p in parent.items():
        if p is not None:
            children[p].append(i)

    groups: list[list[int]] = []
    for main in path:
        group = [main]
        stack = [i for i in children[main] if i not in on_path]
        while stack:
            cur = stack.pop()
            group.append(cur)
            stack.extend(children[cur])
        groups.append(sorted(group))
    return groups


def _decompose_groups(groups: list[list[int]], adj: dict[int, set[int]],
                      boxes: list, uw: float, uh: float):
    """支路自身超窗时拆成独立连续链，主链两侧也分别成段。

    返回若干条可独立做区间 DP 的链。若只含一个超窗单件，则无法靠
    整件重排解决，返回 None 让网格路径在直管内部落刀。
    """
    def group_box(group):
        box = None
        for i in group:
            box = _union(box, boxes[i])
        return box

    oversized = next((gi for gi, group in enumerate(groups)
                      if not _fits(group_box(group), uw, uh)), None)
    if oversized is None:
        return [groups]

    nodes = set(groups[oversized])
    rebuilt = _main_chain_groups(nodes, adj)
    if len(rebuilt) == 1 and set(rebuilt[0]) == nodes:
        return None             # 单件/不可再分结构，避免无进展递归
    if min(rebuilt[0]) > min(rebuilt[-1]):
        rebuilt.reverse()

    sequences = []
    for part in (groups[:oversized], rebuilt, groups[oversized + 1:]):
        if not part:
            continue
        split = _decompose_groups(part, adj, boxes, uw, uh)
        if split is None:
            return None
        sequences.extend(split)
    return sequences


def _partition_groups(groups: list[list[int]], boxes: list,
                      uw: float, uh: float,
                      info: SheetInfo | None = None,
                      capacity_rows: int | None = None,
                      show_cut_table: bool = True,
                      bounds: set[int] | None = None
                      ) -> list[tuple[int, int]] | None:
    """连续区间 DP：先用最少页数装下，再最小化各页零件数方差。

    info/capacity_rows 给定时，页 BOM 行数（unique 行 key + 切割表行数）
    超容量的多节点区间不可行——材料表满的页自动再拆；单节点区间不受
    BOM 约束（单节点自身超容量无法靠整件划分解决，保底整页塞，由绘制
    侧截断兜底），避免把链式整体打回网格回退。

    bounds：强制分界位置集合——位置 p 表示组 p-1 与组 p 之间必须断页
    （塌缩叠画对的分图避让）。任何区间不得跨越分界，页数下限随之抬高。
    """
    weights = [len(g) for g in groups]
    m = len(groups)
    group_boxes = []
    group_keys: list[set] = []
    group_pipes: list[int] = []
    for group in groups:
        box = None
        keys: set = set()
        npipes = 0
        for i in group:
            box = _union(box, boxes[i])
            if info is not None and info.bom_keys[i] is not None:
                keys.add(info.bom_keys[i])
            if info is not None and info.pipes[i]:
                npipes += 1
        if box is not None and not _fits(box, uw, uh):
            return None             # 单节点连同其支路已超窗，交给切管回退
        group_boxes.append(box)
        group_keys.append(keys)
        group_pipes.append(npipes)

    # ends[i] = 从第 i 组开始且装得进一页的所有右端点（左闭右开）。
    ends: dict[int, list[int]] = {}
    for i in range(m):
        box = None
        keys: set = set()
        npipes = 0
        # 区间不得跨越强制分界：右端最多到 i 之后最近的分界位置
        limit = min((f for f in bounds or () if f > i), default=m)
        for j in range(i + 1, limit + 1):
            box = _union(box, group_boxes[j - 1])
            keys |= group_keys[j - 1]
            npipes += group_pipes[j - 1]
            if box is not None and not _fits(box, uw, uh):
                break               # 区间再向右扩，联合盒不可能重新变小
            if (info is not None and capacity_rows is not None
                    and j > i + 1
                    and len(keys) + (npipes if show_cut_table else 0)
                    > capacity_rows):
                break               # 区间再向右扩，BOM 行数只增不减
            ends.setdefault(i, []).append(j)
        if i not in ends:
            return None

    prefix = [0]
    for weight in weights:
        prefix.append(prefix[-1] + weight)
    total = prefix[-1]

    for page_count in range(1, m + 1):
        target = total / page_count
        # end -> (累计方差, 区间路径)；按层迭代可控制恰好 page_count 页。
        previous = {0: (0.0, ())}
        for page_no in range(page_count):
            remaining = page_count - page_no - 1
            current = {}
            for start, (cost, route) in previous.items():
                max_end = m - remaining
                for end in ends.get(start, []):
                    if end > max_end:
                        break
                    count = prefix[end] - prefix[start]
                    new_cost = cost + (count - target) ** 2
                    new_route = route + ((start, end),)
                    old = current.get(end)
                    if old is None or new_cost < old[0] - 1e-9:
                        current[end] = (new_cost, new_route)
            previous = current
            if not previous:
                break
        if m in previous:
            return list(previous[m][1])
    return None


def _chain_plan(info: SheetInfo, usable: tuple[float, float, float, float],
                conn_tol: float, capacity_rows: int | None = None,
                show_cut_table: bool = True,
                must_separate: list[tuple[int, int]] = ()):
    """链式连续均匀分页；不能按整件划分时返回 None，由网格切片兜底。

    capacity_rows 给定时区间 DP 同时受 BOM 行容量约束（_partition_groups）。
    must_separate：必须拆到不同页的组件对（塌缩叠画对）——整图本装得进
    一页时也照常走分页，把重叠对翻译成组间强制分界；同组/异链等无法
    用整件分界满足的对记 note 放行。
    """
    if conn_tol <= 1e-9:
        return None
    boxes = info.boxes
    n = len(boxes)
    present = [i for i in range(n) if boxes[i] is not None]
    if not present:
        return None
    _, _, uw, uh = usable
    notes: list[str] = []
    whole = None
    for i in present:
        whole = _union(whole, boxes[i])
    if whole is not None and _fits(whole, uw, uh) and not must_separate:
        return None                 # 单页路径保持不变

    adj: dict[int, set[int]] = {i: set() for i in present}
    entries = [(i, w) for i in present for w in info.pts[i]]
    for cluster in _point_clusters(entries, conn_tol):
        members = sorted({entries[e][0] for e in cluster})
        for a in members:
            adj[a].update(b for b in members if b != a)

    # 连通分量分别分页，绝不把两条原本不相连的管线拼成一页。
    components: list[set[int]] = []
    rest = set(present)
    while rest:
        seed = min(rest)
        members = {seed}
        queue = [seed]
        rest.remove(seed)
        for cur in queue:
            for nb in adj[cur]:
                if nb not in rest:
                    continue
                rest.remove(nb)
                members.add(nb)
                queue.append(nb)
        components.append(members)

    # 支架等不与管端共点的独立小件不另起一页，而是跟随最近的管线节点；
    # 它们不参与"管线是否连续"的判定，但计入各页零件数。
    main_components = [c for c in components
                       if any(info.pipe_axes[i] is not None for i in c)]
    rider_components = [c for c in components if c not in main_components]
    if not main_components:
        return None
    component_groups: list[list[list[int]]] = []
    node_group: dict[tuple[int, int], int] = {}
    for ci, members in enumerate(main_components):
        groups = _main_chain_groups(members, adj)
        # 主链方向也按两端文档序稳定化，避免每次运行首页对调。
        if min(groups[0]) > min(groups[-1]):
            groups.reverse()
        component_groups.append(groups)
        for gi, group in enumerate(groups):
            for i in group:
                node_group[(ci, i)] = gi

    def members_box(members) -> tuple | None:
        box = None
        for i in members:
            box = _union(box, boxes[i])
        return box

    for riders in sorted(rider_components, key=lambda c: min(c)):
        rider_box = members_box(riders)
        candidates = []
        for ci, members in enumerate(main_components):
            for i in members:
                # 同一组件的所有点都参与距离判断，避免支架对偏心吸附。
                distance = min(math.dist(w, v)
                               for r in riders for w in info.pts[r]
                               for v in info.pts[i])
                candidates.append((distance, ci, i))
        # 管内独立点（流向箭头/支架）优先跟随宿主直管：管中点到两端
        # 等距时，单按最近节点会被页号较小的邻件抢去邻页。
        host_nodes: set[tuple[int, int]] = set()
        if len(riders) == 1 and len(info.pts[next(iter(riders))]) == 1:
            p = info.pts[next(iter(riders))][0]
            for ci, members in enumerate(main_components):
                for i in members:
                    if info.pipe_axes[i] is None or len(info.pts[i]) < 2:
                        continue
                    a, b = info.pts[i][0], info.pts[i][-1]
                    axis = tuple(b[k] - a[k] for k in range(3))
                    lab2 = sum(v * v for v in axis)
                    if lab2 <= 1e-12:
                        continue
                    lab = math.sqrt(lab2)
                    t = sum((p[k] - a[k]) * axis[k]
                            for k in range(3)) / lab2
                    projected = tuple(a[k] + t * axis[k] for k in range(3))
                    if (conn_tol / lab < t < 1 - conn_tol / lab
                            and math.dist(p, projected) <= conn_tol):
                        host_nodes.add((ci, i))
        ordered = sorted(candidates,
                         key=lambda c: ((c[1], c[2]) not in host_nodes,
                                        c[0], c[1], c[2]))
        target = None
        if host_nodes:
            # 宿主直管无条件跟随：宿主组超窗时若沿距离表另找「联合盒装得
            # 下」的组，支架会挂到页面上几何位置很远的小组——联合盒按绝对
            # 位置取并，9x9 支架能把 13x11 阀组法兰组撑到 240x163「恰好装
            # 下」（CWS-30002：支架168挂上阀组入口法兰组，阀组被迫单独成
            # 页）。超窗宿主组随后沿链分解重建，挂载边保证支架随宿主走，
            # 页面里自然贴近宿主管线
            _distance, ci, i = ordered[0]
            target = (ci, i)
        else:
            for _distance, ci, i in ordered:
                gi = node_group[(ci, i)]
                group = component_groups[ci][gi]
                candidate = _union(members_box(group), rider_box)
                if candidate is None or _fits(candidate, uw, uh):
                    target = (ci, i)
                    break
            if target is None:
                # 没有可直接装下的节点时仍跟随最近管线，超窗组随后沿链分解；
                # 不能在此直接退回网格，否则支架会把连续主管线重新拆断。
                _distance, ci, i = ordered[0]
                target = (ci, i)
        ci, i = target
        gi = node_group[(ci, i)]
        component_groups[ci][gi].extend(sorted(riders))
        # 支架不是实际管件，原邻接图中没有边；补一条仅用于分解的挂载边，
        # 保证超窗组重建主链时支架仍随宿主移动，不会成为断开的孤立节点。
        rider_root = min(riders)
        adj[i].add(rider_root)
        adj[rider_root].add(i)

    comp_cell: list[tuple[int, int]] = [(-1, -1)] * n
    pages: list[PagePlan] = []
    seqs_by_comp: list[list[list[list[int]]]] = []
    comp_pos: dict[int, tuple[tuple[int, int], int]] = {}
    for ci, groups in enumerate(component_groups):
        sequences = _decompose_groups(groups, adj, boxes, uw, uh)
        if sequences is None:
            if must_separate:
                notes.append(
                    "collapsed overlap pair needs pipe-cut fallback; "
                    "split skipped")
            return None
        seqs_by_comp.append(sequences)
        for si, sequence in enumerate(sequences):
            for gi, group in enumerate(sequence):
                for i in group:
                    comp_pos[i] = ((ci, si), gi)

    # 重叠对翻译成序列内强制分界：异链/异分量已天然异页，直接跳过；
    # 同组无法靠整件分界满足，记 note 放行。同序列的多条对区间做最少
    # 刀覆盖（贪心 stabbing）：维持当前刀的可行窗 = 已收区间的位置交
    # 集，与新区间无交时在窗内取中点放刀再开新窗——刀落在冲突区中部
    # 而不是每对一个刀位，分页边界呈路线级整段拆分
    by_seq: dict[tuple[int, int], list[tuple[int, int]]] = {}
    for i, j in must_separate:
        pi = comp_pos.get(i)
        pj = comp_pos.get(j)
        if pi is None or pj is None or pi[0] != pj[0]:
            continue
        ki, gi = pi
        gj = pj[1]
        lo, hi = (gi, gj) if gi < gj else (gj, gi)
        if lo == hi:
            notes.append(
                "collapsed overlap pair shares one chain node; split skipped")
            continue
        by_seq.setdefault(ki, []).append((lo, hi))
    bounds_by_seq: dict[tuple[int, int], set[int]] = {}
    for ki, spans in by_seq.items():
        spans.sort()
        window: list[int] | None = None   # 刀位可行窗 [wlo, whi]，放刀位取中点
        for lo, hi in spans:
            if window is None:
                window = [lo, hi]
                continue
            wlo = max(window[0], lo)
            whi = min(window[1], hi)
            if wlo <= whi:
                window = [wlo, whi]
                continue
            bounds_by_seq.setdefault(ki, set()).add(
                (window[0] + window[1] + 1) // 2)
            window = [lo, hi]
        if window is not None:
            bounds_by_seq.setdefault(ki, set()).add(
                (window[0] + window[1] + 1) // 2)

    for ci, sequences in enumerate(seqs_by_comp):
        for si, sequence in enumerate(sequences):
            seq_bounds = bounds_by_seq.get((ci, si))
            intervals = _partition_groups(sequence, boxes, uw, uh,
                                          info, capacity_rows, show_cut_table,
                                          bounds=seq_bounds)
            if intervals is None:
                if seq_bounds:
                    notes.append(
                        "forced sheet split infeasible for collapsed "
                        "overlap pair; split skipped")
                return None
            for start, end in intervals:
                ids = sorted(i for group in sequence[start:end] for i in group)
                cell = (len(pages), 0) # cell 只需唯一；渲染按本页联合盒落位
                for i in ids:
                    comp_cell[i] = cell
                pages.append(PagePlan(cell, ids))

    # 无图面盒的记录件跟随文档序最近的前置实件，与实际切片归属一致。
    last = (0, 0)
    for i in range(n):
        if boxes[i] is None:
            comp_cell[i] = last
        else:
            last = comp_cell[i]

    # 跨页组件接续。链式方案不切管，所有断点都是组件间的共同连接点。
    by_cell = {page.cell: page for page in pages}
    seen: set[tuple] = set()
    for cluster in _point_clusters(entries, conn_tol):
        members = sorted({entries[e][0] for e in cluster})
        if len(members) < 2:
            continue
        w0 = entries[cluster[0]][1]
        point_key = tuple(round(v, 4) for v in w0)
        for ai in range(len(members)):
            for bi in range(ai + 1, len(members)):
                i, j = members[ai], members[bi]
                ci, cj = comp_cell[i], comp_cell[j]
                if ci == cj:
                    continue
                for me, other, cell_me, cell_ot in (
                        (i, j, ci, cj), (j, i, cj, ci)):
                    key = (cell_me, cell_ot, point_key)
                    if key in seen:
                        continue
                    inb = max(info.pts[me], default=None,
                              key=lambda w: math.dist(w, w0))
                    if inb is None:
                        continue
                    seen.add(key)
                    by_cell[cell_me].outs.append((w0, cell_ot, -1, inb))

    return pages, [], comp_cell, {}, notes


def _move_riders(info: SheetInfo, comp_cell: list[tuple[int, int]],
                   pages: list[PagePlan]) -> None:
    """管架/流向箭头跟随依附管段：切格边界斜穿管线时，管段按连通簇归页、
    这类无端点标注件按盒中心独立归格，会落到无管页成图外漂浮符号
    （2105-CWS-30002 SHT2 管架 8/9、SHT6 流向箭头）。按 CO-ORDS 找最近
    直管轴的已归格组件取其格，并同步把它们挪进新页 comp_ids（页点位采集
    按 comp_ids 走，不同源会回退错位）。"""
    riders = info.riders
    if not riders:
        return
    for i in riders:
        if i >= len(comp_cell) or comp_cell[i][0] < 0 or not info.pts[i]:
            continue
        p = info.pts[i][0]
        best = None
        for j, ax in enumerate(info.pipe_axes):
            if ax is None or j >= len(comp_cell) or comp_cell[j][0] < 0:
                continue
            a, b = ax
            dx, dy, dz = b[0] - a[0], b[1] - a[1], b[2] - a[2]
            l2 = dx * dx + dy * dy + dz * dz
            t = 0.0 if l2 <= 1e-18 else (
                (p[0] - a[0]) * dx + (p[1] - a[1]) * dy
                + (p[2] - a[2]) * dz) / l2
            tc = max(0.0, min(1.0, t))
            q = (a[0] + dx * tc, a[1] + dy * tc, a[2] + dz * tc)
            d = math.dist(p, q)
            if best is None or d < best[0]:
                best = (d, comp_cell[j])
        if best is not None:
            comp_cell[i] = best[1]
    cell_to_page = {p.cell: p for p in pages}
    for i in riders:
        target = cell_to_page.get(comp_cell[i])
        if target is None:
            continue
        for page in pages:
            if page is target:
                continue
            if i in page.comp_ids:
                page.comp_ids.remove(i)
                target.comp_ids.append(i)
                page.comp_ids.sort()
                target.comp_ids.sort()


def plan(info: SheetInfo,
         usable: tuple[float, float, float, float],
         capacity_rows: int,
         show_cut_table: bool = True,
         conn_tol: float = 0.0,
         must_separate: list[tuple[int, int]] = (),
         ) -> tuple[list[PagePlan], list[tuple[Vec3, int, float]],
                    list[tuple[int, int]],
                    dict[int, list[tuple[float, float, tuple[int, int]]]],
                    list[str]]:
    """连续、不超框优先，零件数均匀次之；异常拓扑回退网格切片。

    链式路径把 capacity_rows 作为区间 DP 的 BOM 行容量约束（材料表满的
    页自动再拆）；超容量仅对单节点页等无法整件划分的情形兜底警告。
    must_separate：塌缩叠画对（collapse_pairs 产物），整件划分阶段强制
    拆到不同页（分图避让）。
    """
    chained = _chain_plan(info, usable, conn_tol, capacity_rows,
                          show_cut_table, must_separate)
    if chained is not None:
        pages, cuts, comp_cell, seg_cells, notes = chained
        _move_riders(info, comp_cell, pages)
        for page in pages:
            nkeys = len({info.bom_keys[j] for j in page.comp_ids
                         if info.bom_keys[j] is not None})
            npipe = sum(1 for j in page.comp_ids if info.pipes[j]) \
                if show_cut_table else 0
            if nkeys + npipe > capacity_rows:
                notes.append(
                    f"sheet {page.cell} holds {nkeys + npipe} BOM rows, over the "
                    f"{capacity_rows}-row capacity; table will be truncated")
        return pages, cuts, comp_cell, seg_cells, notes
    pages, cuts, comp_cell, seg_cells, notes = _plan_grid(
        info, usable, capacity_rows, show_cut_table, conn_tol)
    _move_riders(info, comp_cell, pages)
    return pages, cuts, comp_cell, seg_cells, notes


def _plan_grid(info: SheetInfo,
         usable: tuple[float, float, float, float],
         capacity_rows: int,
         show_cut_table: bool = True,
         conn_tol: float = 0.0,
         ) -> tuple[list[PagePlan], list[tuple[Vec3, int, float]],
                    list[tuple[int, int]],
                    dict[int, list[tuple[float, float, tuple[int, int]]]],
                    list[str]]:
    """网格切片 → (页计划(行优先), 切点列表[(世界点, pipe_idx, t)],
    comp_cell(每件归属格), seg_cells(被切管 pipe_idx → [(t0, t1, cell)]),
    notes)。条带装得下单窗口时 cuts/seg_cells 为空。

    conn_tol: 世界单位连接容差——落刀边距取 conn_tol*4（距管端小于它的
    格线穿越不切：端点贴格线切出碎段，且撞 splitmerge 端点容差拒判）；
    同时作为跨格组件接续判定的连接点容差。
    """
    cut_margin = conn_tol * 4
    _, _, uw, uh = usable
    boxes, keys, pipes = info.boxes, info.bom_keys, info.pipes
    pos = info.pos
    notes: list[str] = []
    n = len(boxes)
    present = [i for i in range(n) if boxes[i] is not None]
    if not present:
        return [PagePlan((0, 0), list(range(n)))], [], [(-1, -1)] * n, {}, notes

    x0 = min(boxes[i][0] for i in present)
    y0 = min(boxes[i][1] for i in present)
    x1 = max(boxes[i][2] for i in present)
    y1 = max(boxes[i][3] for i in present)
    ncol = max(1, math.ceil((x1 - x0) / uw - 1e-9))
    nrow = max(1, math.ceil((y1 - y0) / uh - 1e-9))

    def cell_of(px: float, py: float) -> tuple[int, int]:
        c = min(ncol - 1, max(0, int((px - x0) // uw)))
        r = min(nrow - 1, max(0, int((py - y0) // uh)))
        return (r, c)

    # 直管图面/世界两端
    pipe_pp: dict[int, tuple] = {}
    for i in present:
        if pipes[i] and info.pipe_axes[i] is not None:
            pts = info.pts[i]
            if len(pts) >= 2 and pts[0] in pos and pts[1] in pos:
                pipe_pp[i] = (pos[pts[0]], pos[pts[1]], *info.pipe_axes[i])

    # 每根直管按格线切参数区间
    cuts: list[tuple[Vec3, int, float]] = []       # (世界切点, pipe_idx, t)
    # pipe_idx -> [(t0, t1, wa, wb, cell)]
    pipe_segs: dict[int, list[tuple[float, float, Vec3, Vec3, tuple[int, int]]]] = {}
    for i, (pa, pb, a, b) in pipe_pp.items():
        # 边距换算成参数域：距管端 < cut_margin（世界）的穿越不切
        axis_w = math.dist(a, b)
        t_lo = cut_margin / axis_w if axis_w > 1e-12 else 1.0
        ts = {0.0, 1.0}
        for c in range(1, ncol):
            ex = x0 + c * uw
            d = pb[0] - pa[0]
            if abs(d) > 1e-12:
                t = (ex - pa[0]) / d
                if t_lo < t < 1 - t_lo:
                    ts.add(t)
        for r in range(1, nrow):
            ey = y0 + r * uh
            d = pb[1] - pa[1]
            if abs(d) > 1e-12:
                t = (ey - pa[1]) / d
                if t_lo < t < 1 - t_lo:
                    ts.add(t)
        ts_sorted = sorted(ts)
        # 碎段剪枝：打包长 < _MIN_SEG_MM 的段并入邻段（删分界），
        # 整根短管（打包全长不足）自然不切
        pl = math.dist(pa, pb)
        while len(ts_sorted) > 2:
            lens = [(t1 - t0) * pl
                    for t0, t1 in zip(ts_sorted, ts_sorted[1:])]
            k = min(range(len(lens)), key=lambda m: lens[m])
            if lens[k] >= _MIN_SEG_MM:
                break
            if k == 0:
                del ts_sorted[1]
            elif k == len(lens) - 1:
                del ts_sorted[-2]
            elif lens[k - 1] >= lens[k + 1]:
                del ts_sorted[k]       # 并入左邻
            else:
                del ts_sorted[k + 1]   # 并入右邻
        segs = []
        for t0, t1 in zip(ts_sorted, ts_sorted[1:]):
            wa = tuple(a[k] + t0 * (b[k] - a[k]) for k in range(3))
            wb = tuple(a[k] + t1 * (b[k] - a[k]) for k in range(3))
            tm = (t0 + t1) / 2
            cell = cell_of(pa[0] + tm * (pb[0] - pa[0]),
                           pa[1] + tm * (pb[1] - pa[1]))
            segs.append((t0, t1, wa, wb, cell))
        pipe_segs[i] = segs

    # 组件归格
    comp_cell: list[tuple[int, int]] = [(-1, -1)] * n
    for i in present:
        b = boxes[i]
        comp_cell[i] = cell_of((b[0] + b[2]) / 2, (b[1] + b[3]) / 2)

    # 连接簇整体归页：实际相接的组件尽量不跨页——簇的联合盒装得进一格
    # 时整簇归联合盒中心所在格；装不下的大簇保持盒中心归格（由切管 +
    # 接续标注处理跨格）。一件组件常属于多个簇（如弯头/直管两端各接
    # 一串），多簇争抢时按"移动成本"（需改变盒中心归属的成员数）升序
    # 归页且归页即锁定：后续簇的 target 与锁定成员冲突时整簇跳过。
    # 成本低的簇与盒中心默认归属最一致，避免后处理的簇把已归页成员
    # 拉走（BR3R-30001 弯头 68 被含长管 70 的簇以 0.13mm 擦边 target
    # 拉回邻页；西管 52 被西端 2 件小簇抢先锁到邻页）。
    if conn_tol > 1e-9:
        entries = [(i, w) for i in present for w in info.pts[i]]
        origin = comp_cell[:]
        cand: list[tuple[int, int, list[int], tuple[int, int]]] = []
        for cluster in _point_clusters(entries, conn_tol):
            members = sorted({entries[e][0] for e in cluster})
            if len(members) < 2:
                continue
            bx = None
            for m in members:
                bx = _union(bx, boxes[m])
            if bx[2] - bx[0] > uw or bx[3] - bx[1] > uh:
                continue
            target = cell_of((bx[0] + bx[2]) / 2, (bx[1] + bx[3]) / 2)
            cost = sum(1 for m in members if origin[m] != target)
            cand.append((cost, len(members), members, target))
        locked: dict[int, tuple[int, int]] = {}
        for _cost, _sz, members, target in sorted(cand, key=lambda c: (c[0], c[1], c[2])):
            if any(m in locked and locked[m] != target for m in members):
                continue
            for m in members:
                comp_cell[m] = target
                locked[m] = target

    # 无盒件跟随文档序最近的有盒件
    last = (0, 0)
    for i in range(n):
        if boxes[i] is not None:
            last = comp_cell[i]
        else:
            comp_cell[i] = last

    # 空格并段：一格若只装被切管的管段而没有任何完整组件，孤立成页
    # 毫无意义（一段孤管两头挂接续标注）——删分界把空格段并回邻段
    # 所在格。DWC-32165：13.1m 长管中段跨行界，下段 31mm 独占一页。
    if pipe_segs:
        solid = {comp_cell[j] for j in present
                 if len(pipe_segs.get(j, [])) <= 1}
        empty = {s[4] for segs in pipe_segs.values()
                 for s in segs if len(segs) > 1} - solid
        for i in pipe_segs:
            segs = pipe_segs[i]
            if len(segs) < 2:
                continue   # 未跨格管的 comp_cell 已由簇归页定，不碰
            while len(segs) > 1:
                k = next((m for m, s in enumerate(segs)
                          if s[4] in empty), None)
                if k is None:
                    break
                # 并入邻段：端段只有唯一邻；中段优先非空格邻，空格互并
                if k == 0:
                    into = 1
                elif k == len(segs) - 1:
                    into = k - 1
                elif segs[k - 1][4] not in empty:
                    into = k - 1
                elif segs[k + 1][4] not in empty:
                    into = k + 1
                else:
                    into = k - 1
                lo, hi = min(k, into), max(k, into)
                t0, wa = segs[lo][0], segs[lo][2]
                t1, wb = segs[hi][1], segs[hi][3]
                segs[lo:hi + 1] = [(t0, t1, wa, wb, segs[into][4])]
            if len(segs) == 1:
                comp_cell[i] = segs[0][4]   # 整管不再切，归唯一段所在格
        # 段划分已定，统一生成切点
        for i, segs in pipe_segs.items():
            a, b = pipe_pp[i][2], pipe_pp[i][3]
            for si in range(1, len(segs)):
                t = segs[si][0]
                wp = tuple(round(a[k] + t * (b[k] - a[k]), 4)
                           for k in range(3))
                cuts.append((wp, i, t))

    # 每页链连续修复：网格按图面位置分组，U 形回折会把去程+回程留在
    # 一页、连接它们的回折段切到另一页——同页两截互不相连（用户要求
    # 每页只允许连续的一段）。诱导子图恰断成两截、且经另一页完整组件
    # 连接的页，把其中一截并入中介页（联合盒装得进窗口才并）。
    # 跨格被切管视为各段所在页共有，合法切管分页不触发本修复。
    if conn_tol > 1e-9 and (ncol > 1 or nrow > 1):
        adj: dict[int, set[int]] = {i: set() for i in present}
        entries = [(i, w) for i in present for w in info.pts[i]]
        for cluster in _point_clusters(entries, conn_tol):
            mem = sorted({entries[e][0] for e in cluster})
            for a in mem:
                adj[a].update(b for b in mem if b != a)

        def _induced_parts(members: set[int]) -> list[set[int]]:
            parts, rest = [], set(members)
            while rest:
                seed = rest.pop()
                part, stack = {seed}, [seed]
                while stack:
                    for nb in adj[stack.pop()]:
                        if nb in rest:
                            rest.discard(nb)
                            part.add(nb)
                            stack.append(nb)
                parts.append(part)
            return parts

        for _round in range(4):      # 修复可能连锁，限轮次防死循环
            by_cell: dict[tuple[int, int], set[int]] = {}
            for i in present:
                segs = pipe_segs.get(i, [])
                if len(segs) > 1:
                    for s in segs:               # 跨格管各段所在页共有
                        by_cell.setdefault(s[4], set()).add(i)
                else:
                    by_cell.setdefault(comp_cell[i], set()).add(i)
            fixed = False
            for cell, members in sorted(by_cell.items()):
                parts = _induced_parts(members)
                # 只把含直管的分量算作"截"：支架对/孤立符号不接管，
                # 既不计数也不迁移（留在原页）
                main = [p for p in parts
                        if any(info.pipe_axes[j] is not None for j in p)]
                if len(main) != 2:
                    continue
                c1, c2 = main
                # 多源 BFS 找两截间的全图连接路径，取页外中介组件
                prev = {s: None for s in c1}
                queue, qi, target = list(c1), 0, None
                while qi < len(queue) and target is None:
                    cur = queue[qi]
                    qi += 1
                    for nb in adj[cur]:
                        if nb in prev:
                            continue
                        prev[nb] = cur
                        if nb in c2:
                            target = nb
                            break
                        queue.append(nb)
                if target is None:
                    continue        # 两截本就不连通（独立管段组），合法
                path, w = [], target
                while w is not None:
                    path.append(w)
                    w = prev[w]
                mid = [j for j in path if j not in members]
                mid_cells = {comp_cell[j] for j in mid}
                if not mid or len(mid_cells) != 1:
                    continue        # 无中介，或中介跨多页（复杂情形不动）
                mid_cell = next(iter(mid_cells))
                if mid_cell == cell:
                    continue
                # 候选：截 + 中介整页（含支架等叶件），fits 且面积小者优先
                best = None
                for part in (c1, c2):
                    moved = part | by_cell.get(mid_cell, set())
                    bx = None
                    for j in moved:
                        if boxes[j] is not None:
                            bx = _union(bx, boxes[j])
                    if bx is None:
                        continue
                    if bx[2] - bx[0] > uw or bx[3] - bx[1] > uh:
                        continue
                    area = (bx[2] - bx[0]) * (bx[3] - bx[1])
                    if best is None or area < best[0]:
                        best = (area, part)
                if best is None:
                    continue
                for j in best[1]:
                    comp_cell[j] = mid_cell
                fixed = True
                break               # comp_cell 已变，重建分组进入下一轮
            if not fixed:
                break

    if ncol == 1 and nrow == 1:
        page = PagePlan((0, 0), list(range(n)))
        return [page], [], comp_cell, {}, notes

    # 组页
    cells: dict[tuple[int, int], PagePlan] = {}
    for i in range(n):
        if boxes[i] is None:
            continue
        page = cells.setdefault(comp_cell[i], PagePlan(comp_cell[i]))
        page.comp_ids.append(i)
    seg_cells: dict[int, list[tuple[float, float, tuple[int, int]]]] = {}
    for i, segs in pipe_segs.items():
        if len(segs) < 2:
            continue
        seg_cells[i] = [(t0, t1, cell) for t0, t1, _wa, _wb, cell in segs]
        for t0, t1, wa, wb, cell in segs:
            page = cells.setdefault(cell, PagePlan(cell))
            if i not in page.comp_ids:
                page.comp_ids.append(i)
            page.pieces.append((i, wa, wb))
        for si in range(1, len(segs)):
            t = segs[si][0]
            wp = tuple(round(pipe_pp[i][2][k] + t * (pipe_pp[i][3][k] - pipe_pp[i][2][k]), 4)
                       for k in range(3))
            ca, cb = segs[si - 1][4], segs[si][4]
            # inboard = 本侧段的另一端：箭头/幻影以此定向（中段两侧都是切点）
            cells[ca].outs.append((wp, cb, i, segs[si - 1][2]))
            cells[cb].outs.append((wp, ca, i, segs[si][3]))

    pages = [cells[c] for c in sorted(cells)]

    # 跨格组件接续：同一点（连接容差聚类）相接、但 presence 集（归属格
    # + 管段落格）不相交的组件对，两侧页各挂一条 outs（pipe_idx=-1，
    # 无管径/线号引用）——这是短管不切后跨格接头的兜底标注。
    if conn_tol > 1e-9 and len(cells) > 1:
        def presence(i: int) -> set[tuple[int, int]]:
            s = {comp_cell[i]}
            for _t0, _t1, c in seg_cells.get(i, []):
                s.add(c)
            return s

        entries = [(i, w) for i in present for w in info.pts[i]]
        seen: set[tuple] = set()
        for cluster in _point_clusters(entries, conn_tol):
            members = sorted({entries[e][0] for e in cluster})
            if len(members) < 2:
                continue
            w0 = entries[cluster[0]][1]
            pp = pos.get(w0)
            gamma = cell_of(*pp) if pp is not None else None
            for ai in range(len(members)):
                for bi in range(ai + 1, len(members)):
                    i, j = members[ai], members[bi]
                    pi, pj = presence(i), presence(j)
                    if pi & pj:
                        continue
                    for me, other, pme, pother in (
                            (i, j, pi, pj), (j, i, pj, pi)):
                        cell_me = gamma if gamma in pme else comp_cell[me]
                        cell_ot = gamma if gamma in pother else comp_cell[other]
                        if cell_me == cell_ot:
                            continue
                        page = cells.get(cell_me)
                        if page is None:
                            continue
                        # 同页同断点同邻格只挂一条（同一点接多件时
                        # 标注文字相同，重复挂只会叠盒子）
                        key = (cell_me, cell_ot,
                               tuple(round(v, 4) for v in w0))
                        if key in seen:
                            continue
                        seen.add(key)
                        inb = max(info.pts[me], default=None,
                                  key=lambda w: math.dist(w, w0))
                        if inb is None:
                            continue
                        page.outs.append((w0, cell_ot, -1, inb))

    # BOM 行容量检查（仅警告；绘制侧截断兜底）
    for page in pages:
        nkeys = len({keys[j] for j in page.comp_ids if keys[j] is not None})
        npipe = sum(1 for j in page.comp_ids if pipes[j]) if show_cut_table else 0
        if nkeys + npipe > capacity_rows:
            notes.append(
                f"sheet {page.cell} holds {nkeys + npipe} BOM rows, over the "
                f"{capacity_rows}-row capacity; table will be truncated")
    return pages, cuts, comp_cell, seg_cells, notes

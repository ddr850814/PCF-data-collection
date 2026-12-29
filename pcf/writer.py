"""建模链 → 合成 PCF 文档（writer）。

现有 parser.save() 是 raw 逐字回放式（write_document 直接重放 AttrLine.raw），
合成文档没有原始行可回放，必须在此按语料方言（S3D 导出样本）构造完整行：

- 头段次序：ISOGEN-FILES → UNITS 五件套（BORE/CO-ORDS/BOLT-LENGTH/BOLT-DIA/
  WEIGHT 全 MM/KGS）→ PIPELINE-REFERENCE → 缩进管线属性
- 组件结构对齐语料（2105-* 实测）：
  PIPE 双 EP+CUT-PIECE-LENGTH；ELBOW 双 EP+CENTRE-POINT；FLANGE/VALVE/
  GASKET/FLANGE-BLIND/CAP 双 EP（VALVE 加 CENTRE-POINT 中点）；REDUCER
  双 EP 两端异径 bore（偏心加 FLAT-DIRECTION，落差已含在 P2 坐标）；
  TEE 双 EP+CENTRE-POINT+BRANCH1-POINT；OLET 无 EP，CENTRE-POINT
  （宿主径）+BRANCH1-POINT（支径）
- 自动焊缝落库（2026-12-28 定稿「两边都能焊接才有焊点」）：相邻两实体
  元件的接头，两端端面码都属可焊集合（BW/SW/PE/PL）才自动插一条 WELD
  组件，形态对齐 S3D 语料（插在元件序列中、双 EP 共点、SKEY WS=现场
  焊、REPEAT-WELD-IDENTIFIER 0=渲染端自动编号）；空端面与机械端面
  （FL/WA/SC/THD/CP/PF）不放。挂件 OLET 的贴主管挂点焊不落库（三态表
  现归渲染端，支管口侧接头照放）。法兰端面分端取值（根部端面存元件库
  root_conn、密封面恒 FL）：管件×法兰根部接头出焊，法兰×垫片/法兰/
  对夹=密封侧天然无焊
- 法兰 END-POINT 分端写码（对齐语料）：根端=root_conn（BW/SW）、密
  封端=FL；root_conn 空=未录入退回引用行端面双端同码
- 自动螺栓落库（2026-12-28 定稿）：法兰对接组（法兰→任意多垫片/对夹
  阀→法兰）自动写 BOLT 记录（MASTER=首法兰、CO-ORDS=对接点、数量=
  法兰孔数、长度=两侧盘厚+面间总距离+2×螺母+外露→按表圆整向上取）；
  任意两法兰都验证两边螺栓直径与数量一致（缺数据/不一致/等级没命中
  该孔径 → 跳过）；bolt_lookup 空（等级没配）→ 全跳过。图面零绘制
  （渲染端既有定稿），建模预览另画字母 B 标记。编号/BOM 聚合仍不预写
"""

from __future__ import annotations

from . import geometry
from .editor import (DEFAULT_SKEYS, ChainModel, bolt_len_description,
                     build_chain, cap_point, round_up_len)
from .skeys import connection_from_skey
from .model import AttrLine, Component, PcfDocument, Pipeline

_INDENT = "    "

# SPINDLE-DIRECTION 可表达的世界方向（渲染端 _FLAT_DIRECTIONS 同表）
_STEM_DIRS: tuple[str, ...] = ("UP", "DOWN", "NORTH", "SOUTH", "EAST",
                               "WEST")


def _fmt_coord(v) -> str:
    return f"{float(v):.3f}"


def _fmt_bore(v) -> str:
    return f"{float(v):g}"


def _end_point_line(p, bore, conn: str = "") -> str:
    """对齐样本：`    END-POINT    x    y    z     150    BW`（无码行尾留空）。"""
    tail = f"     {_fmt_bore(bore)}    "
    if conn:
        tail += conn
    return (f"{_INDENT}END-POINT    {_fmt_coord(p[0])}    "
            f"{_fmt_coord(p[1])}    {_fmt_coord(p[2])}{tail}")


def _centre_point_line(p, bore=None) -> str:
    """中心点行：OLET 带宿主 bore，其余不带（样本：尾随空格占位）。"""
    tail = f"     {_fmt_bore(bore)}" if bore is not None else "        "
    return (f"{_INDENT}CENTRE-POINT    {_fmt_coord(p[0])}    "
            f"{_fmt_coord(p[1])}    {_fmt_coord(p[2])}{tail}")


def _branch1_point_line(p, bore, conn: str = "") -> str:
    tail = f"     {_fmt_bore(bore)}    "
    if conn:
        tail += conn
    return (f"{_INDENT}BRANCH1-POINT    {_fmt_coord(p[0])}    "
            f"{_fmt_coord(p[1])}    {_fmt_coord(p[2])}{tail}")


def _attr(key: str, value: str) -> AttrLine:
    return AttrLine(f"{_INDENT}{key}    {value}")


# 可焊接端面码（2026-12-28 定稿「两边都能焊接才有焊点」）：BW 对焊、
# SW 承插焊、PE/PL 平端（平端对碰即对焊）。两端都必须在此集合才放自动
# 焊；空端面（未声明）与机械端（FL/WA/SC/THD/CP/PF）不放
_WELDABLE_END_CONNS = frozenset(("BW", "SW", "PE", "PL"))
_AUTO_WELD_SKEY = "WS"    # 现场焊（渲染端 weld_label_from_skey: WS→FW）


def _joint_weldable(conn_a: str, conn_b: str) -> bool:
    a = (conn_a or "").strip().upper()
    b = (conn_b or "").strip().upper()
    return a in _WELDABLE_END_CONNS and b in _WELDABLE_END_CONNS


def _end_bore(pi, at_p1: bool) -> float:
    """接头端口径：变径按端序取大小端（flip 对调），其余同径。"""
    mi = pi.item.material
    if mi.category.startswith("REDUCER") and mi.bore2:
        big_at_p1 = not pi.item.flip     # 未翻转：p1=大端
        return mi.bore if (at_p1 == big_at_p1) else mi.bore2
    return mi.bore


def _auto_welds(placed, chain=None) -> dict[int, list[tuple]]:
    """接头自动焊点预计算：{peer 在 placed 中的序号: [(焊点坐标, 口径)]}。

    与 build_chain 接驳分派同构：指定父件/支管接驳/顺延链尾三种接法各
    产生一个接头；挂件（OLET 贴主管）不放焊。机械连接不放，其余接头
    （对焊/承插/平端对碰）各放一道，焊点坐标=接驳点（父件端与子件起点
    共点），口径取两端较小值。

    管口焊（2026-12-28 定稿「管口端面自动镜像」）：起点/开放端挂管口
    （nozzle）时按对侧零件端自动判断——零件端可焊（BW/SW/PE/PL）即焊
    接管口、起点/末端焊照放；法兰面（FL）=法兰管口不出焊。接图线
    （pipeline）不判焊（跨图续接归邻图三态）。"""
    nozzle_ends: set[tuple[int, bool]] = set()
    if chain is not None:
        for cap in chain.caps:
            if cap.kind == "nozzle":
                nozzle_ends.add((cap.owner, cap.on_branch))

    out: dict[int, list[tuple]] = {}
    last_chain = -1
    for i, pi in enumerate(placed):
        it = pi.item
        if it.host >= 0:
            continue                     # 挂件不占链节点、不产生对接焊
        if it.on_branch:
            peer = it.parent
        elif it.parent >= 0:
            peer = it.parent
        else:
            peer = last_chain            # -1=链起点
        last_chain = i
        # 链起点：挂焊接管口（对侧=首件入端可焊）→ 起点焊（master=首件）
        if peer < 0:
            if ((-1, False) in nozzle_ends
                    and _weld_conn(pi, True) in _WELDABLE_END_CONNS):
                out.setdefault(0, []).append(
                    (pi.p1, _end_bore(pi, at_p1=True)))
            continue
        if peer >= len(placed):
            continue
        # 焊缝端面判定分端取值：parent 出端 × child 入端（法兰按根端/
        # 密封端，见 _weld_conn——管件×法兰根部接头出焊，密封侧接头
        # （×垫片/法兰/对夹）天然无焊）
        if not _joint_weldable(_weld_conn(placed[peer], False),
                               _weld_conn(pi, True)):
            continue
        pmi = placed[peer].item.material
        if it.on_branch:
            pb = pmi.bore2 or pmi.bore   # 支管口口径（TEE/OLET/三通阀）
        else:
            pb = _end_bore(placed[peer], at_p1=False)
        bore = min(pb, _end_bore(pi, at_p1=True))
        out.setdefault(peer, []).append((pi.p1, bore))

    # 链件开放端挂焊接管口（与起点对称，对侧端可焊即出）：主端焊点=
    # 出端 p2、支端=支口（起点 owner=-1 已在主循环处理）
    for owner, on_br in nozzle_ends:
        if owner < 0 or owner >= len(placed):
            continue
        pj = placed[owner]
        if on_br:
            pt = pj.branch_point
            bore = pj.item.material.bore2 or pj.item.material.bore
        else:
            pt = pj.p2
            bore = _end_bore(pj, at_p1=False)
        if pt is None:
            continue
        if _weld_conn(pj, False) in _WELDABLE_END_CONNS:
            out.setdefault(owner, []).append((pt, bore))
    return out


def _weld_component(no: int, master: int, p, bore: float) -> Component:
    """自动焊缝记录（对齐 S3D 语料：双 EP 共点、SKEY WS、REPEAT 0）。"""
    comp = Component(type="WELD")
    comp.attributes.append(_attr("COMPONENT-IDENTIFIER", str(no)))
    comp.attributes.append(_attr("MASTER-COMPONENT-IDENTIFIER", str(master)))
    comp.attributes.append(AttrLine(_end_point_line(p, bore)))
    comp.attributes.append(AttrLine(_end_point_line(p, bore)))
    comp.attributes.append(_attr("SKEY", _AUTO_WELD_SKEY))
    comp.attributes.append(_attr("REPEAT-WELD-IDENTIFIER", "0"))
    return comp


# ---- 法兰对接自动螺栓（2026-12-28 定稿） ----------------------------------
# 螺栓不手动放置：写 PCF 时按法兰对接组自动落库。图面零绘制是既有定稿
# （渲染端 BOLT 分支 return None，语料同款），BOM/气球分组/材料清单现成；
# 建模预览另画字母 B 标记（RenderOptions.bolt_marks，出图不画）。

_FLANGE_CATS = ("FLANGE", "FLANGE-BLIND")


# 管件类别默认端面（2026-12-28 定稿「零件默认端口类型」）：端面码未配
# 时的兜底链 = 引用行显式端面 → SKEY 尾码推导（ELBW→BW、RCBW→BW）→
# 类别默认。只有直管/弯管（BEND 同为 PIPE 类别）默认 PE（平端），其余
# 管件（弯头/三通/变径/管帽/支管台）默认 BW；GASKET 属对夹件、默认 FL
# 挡焊（螺栓计算按类别扫描不走端面，不受影响）；VALVE/INSTRUMENT/MISC
# 无默认（端面多样，保守不判焊）。法兰不走兜底（分端语义见 _weld_conn，
# root_conn 空时保守用引用行端面）。PE/BW 同属可焊集合，判定行为等价
_DEFAULT_PE_CATS = ("PIPE",)
_DEFAULT_BW_CATS = ("ELBOW", "TEE", "REDUCER-CONCENTRIC",
                    "REDUCER-ECCENTRIC", "CAP", "OLET")


def _weld_conn(pi, at_p1: bool) -> str:
    """接头端面码：法兰分端（2026-12-28 定稿「根部端面入元件库」）——
    根端（接管焊接端）在几何上的位置随 flip：未翻转=p1（贴点端），
    翻转=p2（对接组第二片法兰：密封面朝垫片、根部朝出端接管）；另一
    端恒为 FL（密封面）。法兰 root_conn 空=未录入，退回引用行端面（保守
    不出焊）。其余零件端面三级兜底：引用行显式端面 → SKEY 尾码推导 →
    类别默认（管件 BW/垫片 FL/其余无）。"""
    mi = pi.item.material
    if mi.category in _FLANGE_CATS:
        if (mi.root_conn or "").strip():
            root_at_p1 = not pi.item.flip
            is_root = (at_p1 == root_at_p1)
            return (mi.root_conn if is_root else "FL").strip().upper()
        return (mi.connection or "").strip().upper()
    conn = (mi.connection or "").strip().upper()
    if conn:
        return conn
    if (mi.skey or "").strip():
        c = connection_from_skey(mi.skey)
        if c:
            return c
    if mi.category in _DEFAULT_PE_CATS:
        return "PE"
    if mi.category in _DEFAULT_BW_CATS:
        return "BW"
    if mi.category == "GASKET":
        return "FL"
    return ""


def _pair_bolt(fa, fb, gap: float, bolt_lookup: dict):
    """法兰对 → 螺栓规格；两边不一致/缺数据 → None（定稿：跳过）。

    定稿（2026-12-28，取代「按等级比对」）：任意两个法兰都验证两边的
    螺栓直径与数量——bolt_hole_dia / bolt_holes 必须一致（±0.05 容差），
    直径一致即查同一行，料号/螺母/圆整天然一致。法兰行没配孔数/孔径、
    等级螺栓表没这个孔径 → None。长度 = 盘厚A + 两法兰面间总距离（几
    何实测，涵盖垫片/对夹阀体）+ 盘厚B + 2×螺母长 + 外露量 → 按表圆整
    值向上圆整，两侧厚度按各自的算。"""
    mfa, mfb = fa.item.material, fb.item.material
    dia_a = float(mfa.bolt_hole_dia or 0)
    dia_b = float(mfb.bolt_hole_dia or 0)
    holes_a = int(mfa.bolt_holes or 0)
    holes_b = int(mfb.bolt_holes or 0)
    if dia_a <= 0 or holes_a <= 0:
        return None
    if abs(dia_a - dia_b) > 0.05 or holes_a != holes_b:
        return None                # 两边螺栓直径/数量不一致
    row = (bolt_lookup.get(round(mfa.bore, 1))
           or {}).get(round(dia_a, 1))
    if not row:
        return None                # 等级螺栓表没这个孔径
    code, desc, nut, exp, rounding = row
    hold = (float(mfa.flange_thickness or 0) + gap
            + float(mfb.flange_thickness or 0))
    length = round_up_len(hold + 2 * float(nut) + float(exp),
                          float(rounding or 0))
    return (dia_a, length, holes_a, code, desc)


def _auto_bolts(placed, bolt_lookup: dict) -> list[tuple]:
    """法兰对接组自动螺栓预计算：[(首法兰 placed 序号, 对接点, dia,
    length, qty, code, desc)]。

    沿 p2 后继链扫描：法兰 →（任意多夹持件：垫片/对夹阀）→ 法兰 = 一组
    （B 标记打在第一片法兰出端）；中间遇其他类别断开。bolt_lookup 为
    空（等级没配螺栓表引用）→ 全跳过。"""
    # p2 后继映射（与 build_chain 接驳分派同构）：顺延=上一链节点、
    # 显式 parent=指定件；支管接驳不占 p2
    succ: dict[int, int] = {}
    last_chain = -1
    for j, pj in enumerate(placed):
        it = pj.item
        if it.host >= 0:
            continue
        if it.on_branch:
            pass
        elif it.parent >= 0:
            succ[it.parent] = j
        elif last_chain >= 0:
            succ[last_chain] = j
        last_chain = j

    out: list[tuple] = []
    for i, pi in enumerate(placed):
        if pi.item.material.category not in _FLANGE_CATS:
            continue
        j = succ.get(i)
        while j is not None:
            pj = placed[j]
            mj = pj.item.material
            if mj.category in _FLANGE_CATS:
                bolt = _pair_bolt(pi, pj,
                                  geometry.dist(pi.p2, pj.p1), bolt_lookup)
                if bolt:
                    out.append((i, pi.p2) + bolt)
                break
            if mj.category == "GASKET" or (
                    mj.category == "VALVE"
                    and (mj.connection or "").strip().upper() == "WA"):
                j = succ.get(j)     # 夹持件：垫片/对夹阀，继续找对侧法兰
                continue
            break
    return out


def _bolt_component(no: int, master: int, pt, dia: float, length: float,
                    qty: int, code: str, desc: str) -> Component:
    """自动螺栓记录（对齐 S3D 语料：MASTER=首法兰、CO-ORDS=对接点、
    描述拼长度尾巴；不带 MATERIAL-LIST EXCLUDE → 进 BOM 材料清单）。"""
    comp = Component(type="BOLT")
    comp.attributes.append(_attr("COMPONENT-IDENTIFIER", str(no)))
    comp.attributes.append(_attr("MASTER-COMPONENT-IDENTIFIER", str(master)))
    comp.attributes.append(AttrLine(
        f"{_INDENT}CO-ORDS    {_fmt_coord(pt[0])}    "
        f"{_fmt_coord(pt[1])}    {_fmt_coord(pt[2])}"))
    comp.attributes.append(_attr("BOLT-DIA", f"{dia:g}"))
    comp.attributes.append(_attr("BOLT-LENGTH", f"{length:g}"))
    comp.attributes.append(_attr("BOLT-QUANTITY", str(qty)))
    if code:
        comp.attributes.append(_attr("BOLT-ITEM-CODE", code))
    tail = bolt_len_description(desc, length)
    if tail:
        comp.attributes.append(_attr("BOLT-ITEM-DESCRIPTION", tail))
    return comp


def build_document(chain: ChainModel, reference: str,
                   piping_spec: str = "",
                   units_bore: str = "MM",
                   bolt_lookup: dict | None = None) -> PcfDocument:
    """校验拼装链并构造完整 PcfDocument（非法链抛 editor.ChainError）。

    ``units_bore``：UNITS-BORE 头声明（英制元件库的 bore 数值即英寸）；
    坐标恒 mm——建模几何全部 mm 语义。
    ``bolt_lookup``：等级螺栓行映射 {法兰口径: {孔径: (料号, 描述主干,
    螺母长, 外露长, 圆整值)}}（调用方按等级 bolt_refs 解析传入）；None/
    空 = 全部法兰对接跳过螺栓。"""
    placed = build_chain(chain)
    auto_bolts = _auto_bolts(placed, bolt_lookup or {})
    welds_after = _auto_welds(placed, chain)
    doc = PcfDocument(newline="\r\n")
    doc.header_lines = [
        "ISOGEN-FILES         ISOGEN.FLS",
        f"UNITS-BORE           {units_bore}",
        "UNITS-CO-ORDS         MM",
        "UNITS-BOLT-LENGTH     MM",
        "UNITS-BOLT-DIA        MM",
        "UNITS-WEIGHT          KGS",
    ]
    pl = Pipeline(reference=reference)
    pl.raw_line = f"PIPELINE-REFERENCE   {reference}"
    if piping_spec:
        pl.header_lines.append(_attr("PIPING-SPEC", piping_spec))
    pl.header_lines.append(_attr("HIGHEST-WELD-NUMBER", "1    1024"))
    doc.pipelines.append(pl)

    n = 0
    comp_no: dict[int, int] = {}     # placed 序号 → 组件序号（BOLT MASTER 用）
    for idx, pi in enumerate(placed, 1):
        n += 1
        comp_no[idx - 1] = n
        mi = pi.item.material
        cat = mi.category
        is_bend = cat == "PIPE" and pi.item.bend_radius > 0
        comp = Component(type="BEND" if is_bend else cat)
        comp.attributes.append(_attr("COMPONENT-IDENTIFIER", str(n)))
        if is_bend:
            # 语料方言：ANGLE=度×100、BEND-RADIUS=D 倍数、CUT-PIECE-LENGTH
            # 为下料长（用户输入 length）
            comp.attributes.append(_attr("ANGLE", f"{pi.turn_angle * 100:g}"))
            comp.attributes.append(_attr(
                "BEND-RADIUS",
                f"{pi.item.bend_radius / mi.bore:g}D"))
            comp.attributes.append(AttrLine(_centre_point_line(pi.centre)))
        if cat == "OLET":
            # 语料：OLET 无 END-POINT，CENTRE-POINT 带宿主径 + BRANCH1
            comp.attributes.append(AttrLine(
                _centre_point_line(pi.centre, bore=mi.bore)))
            comp.attributes.append(AttrLine(_branch1_point_line(
                pi.branch_point, mi.bore2 or mi.bore, mi.connection)))
        else:
            # 两端 bore：变径小端用 bore2，其余同径。flip（零件终点贴
            # 放置点）=数据端互换 → 输出端序对调：渲染端流向箭头（阀）、
            # 密封面朝向（WN 法兰）、大小端（变径）等语义全按端序走，
            # 坐标/中心/支点不变（占位几何相同）
            b1, b2 = mi.bore, mi.bore
            if cat.startswith("REDUCER") and mi.bore2:
                b1, b2 = mi.bore, mi.bore2
            # TEE/三通式阀腿3（支管口贴点）模式：EP 写主管两端（EP1=腿1
            # =branch_point、EP2=腿2=p2），BRANCH1=腿3=p1（贴点端）
            _tee_leg3 = (pi.item.ref_leg == 3
                         and ((cat == "TEE" and pi.centre is not None)
                              or (cat == "VALVE" and pi.item.leg == "tee")))
            if _tee_leg3:
                qa, qb = pi.branch_point, pi.p2
            else:
                qa, qb = (pi.p2, pi.p1) if pi.item.flip else (pi.p1, pi.p2)
            # 法兰端面分端写出（对齐 S3D 语料：根端 BW/SW、密封端 FL）。
            # 根端几何位置随 flip：未翻转=p1（贴点端）、翻转=p2（对接组
            # 第二片法兰）；root_conn 空=未录入退回引用行端面双端同码
            conn_p1 = conn_p2 = (mi.connection or "").strip().upper()
            if cat in _FLANGE_CATS and (mi.root_conn or "").strip():
                root = (mi.root_conn or "").strip().upper()
                if pi.item.flip:
                    conn_p1, conn_p2 = "FL", root      # 根端在 p2
                else:
                    conn_p1, conn_p2 = root, "FL"      # 根端在 p1
            ca = conn_p2 if pi.item.flip else conn_p1
            cb = conn_p1 if pi.item.flip else conn_p2
            comp.attributes.append(
                AttrLine(_end_point_line(qa, b1, ca)))
            comp.attributes.append(
                AttrLine(_end_point_line(qb, b2, cb)))
            if cat == "ELBOW" and pi.centre is not None:
                comp.attributes.append(AttrLine(_centre_point_line(pi.centre)))
                # 语料惯例：45° 弯头带 ANGLE=度×100，90° 缺省不写行
                # （弯头 turn_angle=元件库弯曲角 θ，不是放置方位角）
                if abs(pi.turn_angle - 90.0) > 0.5:
                    comp.attributes.append(
                        _attr("ANGLE", f"{pi.turn_angle * 100:g}"))
            if cat == "VALVE":
                leg = pi.item.leg
                if leg == "angle":
                    # 角式阀：CENTRE=拐点（双 EP 垂直，链几何已算好）
                    comp.attributes.append(
                        AttrLine(_centre_point_line(pi.centre)))
                else:
                    mid = tuple((a + b) / 2 for a, b in zip(pi.p1, pi.p2))
                    comp.attributes.append(AttrLine(_centre_point_line(mid)))
                    if leg == "tee":
                        # 三通式阀：直通 + 支管端（支径=bore2 or bore，
                        # 与 TEE 同构；下游按 VALVE+BRANCH1 表达三通阀；
                        # 腿3 模式支管口=贴点端 p1）
                        b1pt = pi.p1 if pi.item.ref_leg == 3 \
                            else pi.branch_point
                        comp.attributes.append(AttrLine(_branch1_point_line(
                            b1pt, mi.bore2 or mi.bore, mi.connection)))
                # 阀柄方向：用户直接选 PCF 方向名（不换算）。未选（None）
                # 不出行=渲染不画柄
                sd = (pi.item.stem_dir or "").strip().upper()
                if sd in _STEM_DIRS:
                    comp.attributes.append(_attr("SPINDLE-DIRECTION", sd))
            if cat == "TEE" and pi.centre is not None:
                comp.attributes.append(AttrLine(_centre_point_line(pi.centre)))
                # 腿3 模式：腿3（支管口）=贴点端 p1；其余模式腿3=支管口
                # branch_point
                b1pt = pi.p1 if _tee_leg3 else pi.branch_point
                comp.attributes.append(AttrLine(_branch1_point_line(
                    b1pt, mi.bore2 or mi.bore, mi.connection)))
            if cat == "REDUCER-ECCENTRIC":
                # 平侧朝向是放置参数（ChainItem.flat_dir，2026-12-29 定稿
                # 「放置方向与尺寸无关」），不是元件库数据
                flat = (pi.item.flat_dir or "DOWN").upper()
                if flat in ("DOWN", "UP"):
                    comp.attributes.append(_attr("FLAT-DIRECTION", flat))
        # SKEY：等级引用行配；全元件/自由等级名路径元件库不存 SKEY，
        # 统一按类别缺省兜底（PIPE/VALVE/OLET/GASKET 无缺省=不写行）
        skey = mi.skey or DEFAULT_SKEYS.get(cat, "")
        if skey:
            comp.attributes.append(_attr("SKEY", skey))
        if mi.item_code:
            comp.attributes.append(_attr("ITEM-CODE", mi.item_code))
        if mi.description:
            comp.attributes.append(_attr("ITEM-DESCRIPTION", mi.description))
        if piping_spec:
            comp.attributes.append(_attr("PIPING-SPEC", piping_spec))
        comp.attributes.append(AttrLine(f"{_INDENT}FABRICATION-ITEM"))
        if mi.weight:
            comp.attributes.append(_attr("WEIGHT", f"{mi.weight:g}"))
        if cat == "PIPE":
            comp.attributes.append(
                _attr("CUT-PIECE-LENGTH", f"{pi.item.length:.2f}"))
        peer_no = n       # 本件组件序号：随后的焊缝 MASTER 都指向它
        pl.components.append(comp)
        # 该件带出的对接焊缝（peer=本件）：紧跟本件记录写 WELD
        for wpt, wbore in welds_after.get(idx - 1, ()):
            n += 1
            pl.components.append(_weld_component(n, peer_no, wpt, wbore))

    # 自动螺栓：紧跟全部实体/焊缝记录后写（占独立序号；MASTER=首法兰）
    for fi, pt, dia, length, qty, code, desc in auto_bolts:
        n += 1
        pl.components.append(_bolt_component(
            n, comp_no.get(fi, n), pt, dia, length, qty, code, desc))

    # 端点装饰（管口/接图线）：伪组件追加在实体组件后，渲染端
    # _draw_equipment_connections / continuations 按声明画虚线与信息块
    for cap in chain.caps:
        pt = cap_point(placed, cap, chain)
        ctype = ("END-CONNECTION-EQUIPMENT" if cap.kind == "nozzle"
                 else "END-CONNECTION-PIPELINE")
        cap_comp = Component(type=ctype)
        cap_comp.attributes.append(AttrLine(
            f"{_INDENT}CO-ORDS    {_fmt_coord(pt[0])}    "
            f"{_fmt_coord(pt[1])}    {_fmt_coord(pt[2])}"))
        if cap.ref:
            cap_comp.attributes.append(_attr("CONNECTION-REFERENCE",
                                             cap.ref))
        pl.components.append(cap_comp)
    return doc


def save_chain(chain: ChainModel, path, reference: str,
               piping_spec: str = "", units_bore: str = "MM",
               bolt_lookup: dict | None = None):
    """落盘（经 parser.save 原子写，UTF-8）。"""
    from .parser import save
    return save(build_document(chain, reference, piping_spec, units_bore,
                               bolt_lookup=bolt_lookup), path)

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
  元件的接头，两端端面码都属可焊集合（BW/SW/PL）才自动插一条 WELD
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

from uuid import uuid4

import math

from . import geometry
from .editor import (DEFAULT_SKEYS, ChainModel, bolt_len_description,
                     build_chain, cap_point, open_ends, round_up_len)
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


def _new_uci() -> str:
    """S3D 风格唯一构件号 UCI（大写 GUID，8-4-4-4-12）；每件独立。"""
    return str(uuid4()).upper()


# 可焊接端面码（2026-12-28 定稿「两边都能焊接才有焊点」）：BW 对焊、
# SW 承插焊、PL 平端（平端对碰即对焊）。两端都必须在此集合才放自动
# 焊；空端面（未声明）与机械端（FL/WA/SC/THD/CP/PF）不放
_WELDABLE_END_CONNS = frozenset(("BW", "SW", "PL"))
_AUTO_WELD_SKEY = "WS"    # 现场焊（渲染端 weld_label_from_skey: WS→FW）


def _joint_weldable(conn_a: str, conn_b: str) -> bool:
    a = (conn_a or "").strip().upper()
    b = (conn_b or "").strip().upper()
    return a in _WELDABLE_END_CONNS and b in _WELDABLE_END_CONNS


def _end_bore(pi, at_p1: bool) -> float:
    """接头端口径：变径按端序取大小端（flip 对调），其余同径。

    角式仪表（INSTRUMENT-ANGLE 异径 150→100）：p1 恒为大端（角式几何
    不支持翻转——链在件处转向，进端固定），无 flip 语义。"""
    mi = pi.item.material
    if mi.category.startswith("REDUCER") or mi.category == "COUPLING":
        if mi.bore2:
            big_at_p1 = not pi.item.flip     # 未翻转：p1=大端
            return mi.bore if (at_p1 == big_at_p1) else mi.bore2
    elif (mi.category == "INSTRUMENT" and pi.item.leg == "angle"
          and mi.bore2):
        return mi.bore if at_p1 else mi.bore2
    return mi.bore


def _pipe_body(pi) -> bool:
    """管身件（PIPE 直管/弯管）：S3D 切段成员。PIPE-FIXED 是定尺独立
    件不并段；挂件/TAP 引管由调用方另行排除。"""
    return pi.item.material.category == "PIPE"


def _pipe_segments(placed) -> tuple[dict[int, int], dict[int, float]]:
    """S3D 切段（2027-01-01 定稿「弯管直管接头不出焊，段内共享 CUT」）：
    管身件（PIPE 直/弯）被无焊接头串成一根下料管——弯管×管身接头无焊
    （同一根管弯制），直管×直管有焊=两根料分段，分支/元件/挂件/TAP 引
    管是段边界。返回 (管身链节点序号→段号, 段号→段总长)；段总长=
    Σ直管长+Σ弧长 R·θ，段内全部件写出时共享同一 UCI 与同一
    CUT-PIECE-LENGTH（语料实证 371 条 BEND 段内 UCI/CUT 双共享，
    切管表 cutlist 按「同 UCI+同 CUT」归组）。"""
    seg_of: dict[int, int] = {}
    last_chain = -1
    nseg = -1
    for i, pi in enumerate(placed):
        it = pi.item
        if it.host >= 0:
            continue                     # 挂件不占链节点
        if it.tap_host >= 0:
            last_chain = i               # TAP 引管独立段（不并段）
            continue
        if _pipe_body(pi):
            peer = (it.parent if not it.on_branch and it.parent >= 0
                    else (-1 if it.on_branch else last_chain))
            join = (peer >= 0 and peer in seg_of
                    and (it.bend_radius > 0
                         or placed[peer].item.bend_radius > 0))
            if join:
                seg_of[i] = seg_of[peer]
            else:
                nseg += 1
                seg_of[i] = nseg
        last_chain = i
    seg_len: dict[int, float] = {}
    for i, s in seg_of.items():
        pi = placed[i]
        arc = (pi.item.bend_radius * math.radians(pi.turn_angle)
               if pi.item.bend_radius > 0 else pi.item.length)
        seg_len[s] = seg_len.get(s, 0.0) + arc
    return seg_of, seg_len


def _auto_welds(placed, chain=None) -> dict[int, list[tuple]]:
    """接头自动焊点预计算：{peer 在 placed 中的序号: [(焊点坐标, 口径)]}。

    与 build_chain 接驳分派同构：指定父件/支管接驳/顺延链尾三种接法各
    产生一个接头；挂件（OLET 贴主管）不放焊。机械连接不放，其余接头
    （对焊/承插/平端对碰）各放一道，焊点坐标=接驳点（父件端与子件起点
    共点），口径取两端较小值。

    管口焊（2026-12-28 定稿「管口端面自动镜像」）：起点/开放端挂管口
    （nozzle）时按对侧零件端自动判断——零件端可焊（BW/SW/PL）即焊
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
        if it.tap_host >= 0:
            last_chain = i               # TAP 起点磨平连接不放焊（连接
            continue                     # 由 TAP-CONNECTION 记录声明）；
                                         # 末端照常占链、出端接头照常判焊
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
        # 弯管×管身接头不出焊（2027-01-01 S3D 切段定稿）：弯管与相邻直
        # 管/弯管是同一根下料管（无焊口、共享 UCI+CUT）；直管×直管照
        # 出焊（两根管对焊），分支接驳/元件接头不属切段照常判焊。
        # TAP 引管出端接头照常（TAP 链独立段）
        if not it.on_branch and it.tap_host < 0 and _pipe_body(pi) \
                and _pipe_body(placed[peer]) \
                and (it.bend_radius > 0
                     or placed[peer].item.bend_radius > 0):
            continue
        # 焊缝端面判定分端取值：parent 出端 × child 入端（法兰按根端/
        # 密封端，见 _weld_conn——管件×法兰根部接头出焊，密封侧接头
        # （×垫片/法兰/对夹）天然无焊）
        if not _joint_weldable(
                _branch_weld_conn(placed[peer]) if it.on_branch
                else _weld_conn(placed[peer], False),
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
        if ((_branch_weld_conn(pj) if on_br
             else _weld_conn(pj, False)) in _WELDABLE_END_CONNS):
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
    comp.attributes.append(_attr("UCI", _new_uci()))
    return comp


# ---- 法兰对接自动螺栓（2026-12-28 定稿） ----------------------------------
# 螺栓不手动放置：写 PCF 时按法兰对接组自动落库。图面零绘制是既有定稿
# （渲染端 BOLT 分支 return None，语料同款），BOM/气球分组/材料清单现成；
# 建模预览另画字母 B 标记（RenderOptions.bolt_marks，出图不画）。

_FLANGE_CATS = ("FLANGE", "FLANGE-BLIND")


# 管件类别默认端面（2026-12-28 定稿「零件默认端口类型」）：端面码未配
# 时的兜底链 = 引用行显式端面 → SKEY 尾码推导（ELBW→BW、RCBW→BW）→
# 类别默认。只有直管/弯管（BEND 同为 PIPE 类别）默认 PL（平端），其余
# 管件（弯头/三通/变径/管帽/支管台）默认 BW；GASKET 属对夹件、默认 FL
# 挡焊（螺栓计算按类别扫描不走端面，不受影响）；VALVE/INSTRUMENT/MISC
# 无默认（端面多样，保守不判焊）。法兰不走兜底（分端语义见 _weld_conn，
# root_conn 空时保守用引用行端面）。PL/BW 同属可焊集合，判定行为等价
_DEFAULT_PL_CATS = ("PIPE", "PIPE-FIXED")
_DEFAULT_BW_CATS = ("ELBOW", "TEE", "REDUCER-CONCENTRIC",
                    "REDUCER-ECCENTRIC", "CAP", "OLET", "TEE-STUB")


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
    if (mi.skey or "").strip() and mi.category != "TEE-STUB":
        # TEE-STUB 例外（复查修复）：其 SKEY 是形状符号（TESO/TERF），
        # 尾码 SO 会被误判成法兰面（skeys: SO→FL）→ 支管口焊全部漏判；
        # OLET 语料尾码是真实端面（WTBW/HCSW），不在例外内
        c = connection_from_skey(mi.skey)
        if c:
            return c
    if mi.category in _DEFAULT_PL_CATS:
        return "PL"
    if mi.category in _DEFAULT_BW_CATS:
        return "BW"
    if mi.category == "GASKET":
        return "FL"
    return ""


def _branch_weld_conn(pi) -> str:
    """支管口端面码（复查修复）：branch_conn 优先（语料三通主支异码
    FL×SW），空回退主端判定链 _weld_conn。"""
    mi = pi.item.material
    c = (mi.branch_conn or "").strip().upper()
    if c:
        return c
    return _weld_conn(pi, False)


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
    # 显式 parent=指定件；支管接驳不占 p2；TAP 引管不接父件 p2（磨平
    # 连接），只占链节点供后续顺延（同 _auto_welds/open_ends）
    succ: dict[int, int] = {}
    last_chain = -1
    for j, pj in enumerate(placed):
        it = pj.item
        if it.host >= 0:
            continue
        if it.tap_host >= 0:
            last_chain = j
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
    comp.attributes.append(_attr("UCI", _new_uci()))
    return comp


def _message_component(no: int, pt, text: str) -> Component:
    """MESSAGE 纯标注记录（语料形态：CO-ORDS+TEXT 两行；渲染端画文字
    不占位）。锚点由调用方按零件点偏移给出。"""
    comp = Component(type="MESSAGE")
    comp.attributes.append(_attr("COMPONENT-IDENTIFIER", str(no)))
    comp.attributes.append(AttrLine(
        f"{_INDENT}CO-ORDS    {_fmt_coord(pt[0])}    "
        f"{_fmt_coord(pt[1])}    {_fmt_coord(pt[2])}"))
    comp.attributes.append(_attr("TEXT", text))
    return comp


def build_document(chain: ChainModel, reference: str,
                   piping_spec: str = "",
                   units_bore: str = "MM",
                   bolt_lookup: dict | None = None,
                   spec_group: dict | None = None,
                   include_notes: bool = True) -> PcfDocument:
    """校验拼装链并构造完整 PcfDocument（非法链抛 editor.ChainError）。

    ``units_bore``：UNITS-BORE 头声明（英制元件库的 bore 数值即英寸）；
    坐标恒 mm——建模几何全部 mm 语义。
    ``bolt_lookup``：等级螺栓行映射 {法兰口径: {孔径: (料号, 描述主干,
    螺母长, 外露长, 圆整值)}}（调用方按等级 bolt_refs 解析传入）；None/
    空 = 全部法兰对接跳过螺栓。
    ``spec_group``：规格组（动态字段集 {KEY: value}，键集由调用方按图框
    设置标题栏管线级字段给出，如 {"INSULATION-SPEC": "C", ...}）：值=
    管线默认（写管线头+每件兜底），每件可被 ChainItem.spec_overrides
    非空值覆盖；该件生效的 INSULATION-SPEC 非空（字面 None 也算）自动
    附写裸 INSULATION ON 行（2026-12-30 定稿「选了自动带 ON」，无独立
    开关）。空值不写行。"""
    placed = build_chain(chain)
    auto_bolts = _auto_bolts(placed, bolt_lookup or {})
    welds_after = _auto_welds(placed, chain)
    sg = spec_group or {}
    # 接图线 cap 所属组件写 CONTINUATION（语料裸标记：跨图续接点）。
    # 复查修复：支口接图线（on_branch）是支链跨界——本身仍是本图件，
    # 不能给三通/支管台本体盖 CONTINUATION（渲染端按整件画边界虚线）
    cont_owners = {cap.owner for cap in chain.caps
                   if cap.kind == "pipeline" and not cap.on_branch}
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
    # 规格组（动态字段集，2026-12-29 改造：键集由调用方按图框设置标题栏
    # 管线级字段动态给出，值=管线默认；对齐语料管线头次序——PIPING-SPEC
    # 之后；空值不写行）
    for skey, sval in sg.items():
        sval = (sval or "").strip()
        if skey and sval:
            pl.header_lines.append(_attr(str(skey), sval))
    pl.header_lines.append(_attr("HIGHEST-WELD-NUMBER", "1    1024"))
    doc.pipelines.append(pl)

    n = 0
    comp_no: dict[int, int] = {}     # placed 序号 → 组件序号（BOLT MASTER 用）
    flow_arrows: list[tuple[tuple, str]] = []   # 流向箭头锚（循环后写）
    # S3D 切段（2027-01-01 定稿）：段内管身件共享同一 UCI 与同一
    # CUT-PIECE-LENGTH（段总长=Σ直管+Σ弧）
    seg_of, seg_len = _pipe_segments(placed)
    seg_uci: dict[int, str] = {}
    for idx, pi in enumerate(placed, 1):
        n += 1
        comp_no[idx - 1] = n
        mi = pi.item.material
        cat = mi.category
        is_bend = cat == "PIPE" and pi.item.bend_radius > 0
        # 出腿变体类型名（语料实测：VALVE-ANGLE/INSTRUMENT-ANGLE/
        # INSTRUMENT-3WAY 为独立记录类型；几何同直通/三通，类别仍归
        # VALVE/INSTRUMENT——渲染端 classify 前缀归类全覆盖）
        type_name = "BEND" if is_bend else cat
        if cat == "VALVE" and pi.item.leg == "angle":
            type_name = "VALVE-ANGLE"
        elif cat == "INSTRUMENT" and pi.item.leg == "angle":
            type_name = "INSTRUMENT-ANGLE"
        elif cat == "INSTRUMENT" and pi.item.leg == "tee":
            type_name = "INSTRUMENT-3WAY"
        comp = Component(type=type_name)
        comp.attributes.append(_attr("COMPONENT-IDENTIFIER", str(n)))
        if is_bend:
            # 语料方言：ANGLE=度×100、BEND-RADIUS=D 倍数（D 分母=实际外径
            # ——语料实测 DN20 弯 R80.01=3D(80.01÷26.9Ø)，旧代码除 DN 得
            # 4D 系分母错误，2027-01-01 修正）：倍率原值直接写（放置输入
            # 即倍率）；旧档无倍率（ratio=0）回退 R/DN 算法。下料长程序
            # 算（弧长 R·θ）；切段共享见 _pipe_segments
            comp.attributes.append(_attr("ANGLE", f"{pi.turn_angle * 100:g}"))
            br = (f"{pi.item.bend_ratio:g}D" if pi.item.bend_ratio > 0
                  else f"{pi.item.bend_radius / mi.bore:g}D")
            comp.attributes.append(_attr("BEND-RADIUS", br))
            comp.attributes.append(AttrLine(_centre_point_line(pi.centre)))
        if cat in ("OLET", "TEE-STUB"):
            # 语料：OLET/TEE-STUB 无 END-POINT，CENTRE-POINT（TEE-STUB
            # 语料 CENTRE 无尾随 bore，OLET 带宿主径）+ BRANCH1（TEE-STUB
            # 语料支口无端面码）
            comp.attributes.append(AttrLine(_centre_point_line(
                pi.centre, bore=mi.bore if cat == "OLET" else None)))
            comp.attributes.append(AttrLine(_branch1_point_line(
                pi.branch_point, mi.bore2 or mi.bore,
                mi.connection if cat == "OLET" else "")))
        else:
            # 两端 bore：变径小端用 bore2，其余同径。flip（零件终点贴
            # 放置点）=数据端互换 → 输出端序对调：渲染端流向箭头（阀）、
            # 密封面朝向（WN 法兰）、大小端（变径）等语义全按端序走，
            # 坐标/中心/支点不变（占位几何相同）
            b1, b2 = mi.bore, mi.bore
            if (cat.startswith("REDUCER") or cat == "COUPLING"
                    or (cat == "INSTRUMENT" and pi.item.leg == "angle")) \
                    and mi.bore2:
                # 变径类与角式仪表（语料 INSTRUMENT-ANGLE 150 FL→100 FL
                # 异径）：EP1 大端、EP2 小端
                b1, b2 = mi.bore, mi.bore2
            # TEE/三通式阀腿3（支管口贴点）模式：EP 写主管两端（EP1=腿1
            # =branch_point、EP2=腿2=p2），BRANCH1=腿3=p1（贴点端）
            _tee_leg3 = (pi.item.ref_leg == 3
                         and ((cat == "TEE" and pi.centre is not None)
                              or (cat in ("VALVE", "INSTRUMENT")
                                  and pi.item.leg == "tee")))
            # flip（零件终点贴点）=数据端互换 → 输出端序对调。角式
            # 出腿件例外（复查修复）：build_chain 角式几何不实现翻转
            # （p1 恒=进端），写出端序必须跟随几何——否则 EP1（大端
            # 口径）落到 p2 出端，几何/数据错位
            _flip = pi.item.flip and not (
                cat in ("VALVE", "INSTRUMENT")
                and pi.item.leg == "angle")
            if _tee_leg3:
                qa, qb = pi.branch_point, pi.p2
            else:
                qa, qb = (pi.p2, pi.p1) if _flip else (pi.p1, pi.p2)
            # 法兰端面分端写出（对齐 S3D 语料：根端 BW/SW、密封端 FL）。
            # 根端几何位置随 flip：未翻转=p1（贴点端）、翻转=p2（对接组
            # 第二片法兰）；root_conn 空=未录入退回引用行端面双端同码
            conn_p1 = conn_p2 = (mi.connection or "").strip().upper()
            if cat == "GASKET":
                # 垫片端面码 WA 是建模内部码（PCF 标准端面集 BW/CP/FL/
                # PL/SC/SW/LN/MP/LC/LR 无 WA）：语料 GASKET 的 END-POINT
                # 不带尾码，写出同样不写——焊缝判定走 _weld_conn（WA 属
                # 机械端不放焊），不受影响
                conn_p1 = conn_p2 = ""
            if cat in _FLANGE_CATS and (mi.root_conn or "").strip():
                root = (mi.root_conn or "").strip().upper()
                if pi.item.flip:
                    conn_p1, conn_p2 = "FL", root      # 根端在 p2
                else:
                    conn_p1, conn_p2 = root, "FL"      # 根端在 p1
            ca = conn_p2 if _flip else conn_p1
            cb = conn_p1 if _flip else conn_p2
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
            if cat in ("VALVE", "INSTRUMENT"):
                leg = pi.item.leg
                if leg == "angle":
                    # 角式（VALVE-ANGLE/INSTRUMENT-ANGLE）：CENTRE=拐点
                    # （双 EP 垂直，链几何已算好）
                    comp.attributes.append(
                        AttrLine(_centre_point_line(pi.centre)))
                else:
                    mid = tuple((a + b) / 2 for a, b in zip(pi.p1, pi.p2))
                    comp.attributes.append(AttrLine(_centre_point_line(mid)))
                    if leg == "tee":
                        # 三通式：直通 + 支管端（支径=bore2 or bore，与
                        # TEE 同构；腿3 模式支管口=贴点端 p1）。三通仪表
                        # 写第三 END-POINT（语料 EP×3+CENTRE 无 BRANCH1），
                        # 三通阀写 BRANCH1-POINT
                        b1pt = pi.p1 if pi.item.ref_leg == 3 \
                            else pi.branch_point
                        if cat == "INSTRUMENT":
                            # 支口端面（复查修复）：语料三通仪表主端 FL×
                            # 支口 SW 异码——branch_conn 优先，空=主端码
                            comp.attributes.append(AttrLine(_end_point_line(
                                b1pt, mi.bore2 or mi.bore,
                                (mi.branch_conn or "").strip().upper()
                                or mi.connection)))
                        else:
                            comp.attributes.append(AttrLine(
                                _branch1_point_line(
                                    b1pt, mi.bore2 or mi.bore,
                                    mi.connection)))
                # 阀柄方向：用户直接选 PCF 方向名（不换算）。未选（None）
                # 不出行=渲染不画柄
                sd = (pi.item.stem_dir or "").strip().upper()
                if sd in _STEM_DIRS:
                    comp.attributes.append(_attr("SPINDLE-DIRECTION", sd))
            if cat == "TEE" and pi.centre is not None:
                comp.attributes.append(AttrLine(_centre_point_line(pi.centre)))
                # 腿3 模式：腿3（支管口）=贴点端 p1；其余模式腿3=支管口
                # branch_point。支口端面 branch_conn 优先（空=主端码）
                b1pt = pi.p1 if _tee_leg3 else pi.branch_point
                comp.attributes.append(AttrLine(_branch1_point_line(
                    b1pt, mi.bore2 or mi.bore,
                    (mi.branch_conn or "").strip().upper()
                    or mi.connection)))
            if cat == "REDUCER-ECCENTRIC" and mi.ecc_drop:
                # 平侧朝向是放置参数（ChainItem.flat_dir，2026-12-29 定稿
                # 「放置方向与尺寸无关」），不是元件库数据；无落差（ecc_drop=0）
                # 几何同心不写 FLAT-DIRECTION（复查修复）
                flat = (pi.item.flat_dir or "DOWN").upper()
                if flat in ("DOWN", "UP"):
                    comp.attributes.append(_attr("FLAT-DIRECTION", flat))
        # SKEY：等级引用行配；全元件/自由等级名路径元件库不存 SKEY，
        # 统一按类别缺省兜底（PIPE/VALVE/OLET/GASKET 无缺省=不写行）。
        # 出腿变体再按语料主流符号兜底（AV**=角阀全 348、CA**=角式
        # 仪表全 30、S3**=三通仪表全 22）
        skey = mi.skey or DEFAULT_SKEYS.get(cat, "")
        if not skey and cat == "VALVE" and pi.item.leg == "angle":
            skey = "AV**"
        elif not skey and cat == "INSTRUMENT" and pi.item.leg == "angle":
            skey = "CA**"
        elif not skey and cat == "INSTRUMENT" and pi.item.leg == "tee":
            skey = "S3**"
        if skey:
            comp.attributes.append(_attr("SKEY", skey))
        if mi.item_code:
            comp.attributes.append(_attr("ITEM-CODE", mi.item_code))
        if mi.description:
            comp.attributes.append(_attr("ITEM-DESCRIPTION", mi.description))
        if cat == "INSTRUMENT" and mi.item_code:
            # 语料：仪表带独立 TAG 行（建模里位号即 item_code）
            comp.attributes.append(_attr("TAG", mi.item_code))
        if pi.item.flow:
            comp.attributes.append(_attr("FLOW", pi.item.flow))
            # 流向箭头锚（2026-12-31 补真缺口③）：渲染端箭头只认独立
            # FLOW-ARROW 组件记录（件上 FLOW 行只管 FLOW=2 符号镜像），
            # 面向循环后统一写——锚=该件中点（语料 SC-00400 实测管中点）
            _mid = pi.centre or tuple(
                (pi.p1[k] + pi.p2[k]) / 2 for k in range(3))
            flow_arrows.append((_mid, pi.item.flow))
        if pi.item.direction:
            comp.attributes.append(_attr("DIRECTION", pi.item.direction))
        # UCI：切段件共享同一号（S3D 一根下料管多段记录同 UCI，切管表
        # 按此归组）；其余件每件独立
        _seg = seg_of.get(idx - 1)
        if _seg is not None:
            uci = seg_uci.setdefault(_seg, _new_uci())
        else:
            uci = _new_uci()
        comp.attributes.append(_attr("UCI", uci))
        # 规格组（动态字段集+件级覆盖，2026-12-29 语料实锤改零件级：五个
        # SPEC 每件一行且同管线内值变化——件级 spec_overrides 非空值优先
        # 于管线默认，None/UNDEFINED 等显式值照写；空值不写行）
        _ov = pi.item.spec_overrides or {}
        # 键集=管线默认 ∪ 本件覆盖（只覆盖的键也写行——管线默认留空、
        # 个别件自己有规格是语料常态）
        for skey in dict.fromkeys(
                list(sg) + [k for k in _ov if k not in sg]):
            # 空白覆盖=回管线默认（与 set_flags 清除语义一致）
            val = ((_ov.get(skey) or "").strip()
                   or (sg.get(skey) or "").strip())
            if skey and val:
                comp.attributes.append(_attr(str(skey), val))
        # 保温层随规格（2026-12-30 定稿「选了自动带 ON」）：该件生效的
        # INSULATION-SPEC 非空（管线默认或本件覆盖，字面 None 也算有
        # 值）即写裸 INSULATION ON——不再有独立开关字段
        _ins_val = ((_ov.get("INSULATION-SPEC") or "").strip()
                    or (sg.get("INSULATION-SPEC") or "").strip())
        if _ins_val:
            comp.attributes.append(AttrLine(f"{_INDENT}INSULATION ON"))
        if piping_spec:
            comp.attributes.append(_attr("PIPING-SPEC", piping_spec))
        if pi.item.erection:
            comp.attributes.append(AttrLine(f"{_INDENT}ERECTION-ITEM"))
        else:
            comp.attributes.append(AttrLine(f"{_INDENT}FABRICATION-ITEM"))
        if (idx - 1) in cont_owners or (idx - 1 == 0 and -1 in cont_owners):
            comp.attributes.append(AttrLine(f"{_INDENT}CONTINUATION"))
        if mi.weight:
            comp.attributes.append(_attr("WEIGHT", f"{mi.weight:g}"))
        if cat == "PIPE":
            # 下料长（S3D 切段，2027-01-01 定稿）：切段件共享段总长
            # （Σ直管+Σ弧）；段外直管=自己长；弯管段=弧长 R·θ 程序算
            # （弯管件 length 恒 0）
            if _seg is not None:
                cut = seg_len[_seg]
            else:
                cut = (pi.item.bend_radius * math.radians(pi.turn_angle)
                       if is_bend else pi.item.length)
            comp.attributes.append(
                _attr("CUT-PIECE-LENGTH", f"{cut:.2f}"))
        peer_no = n       # 本件组件序号：随后的焊缝 MASTER 都指向它
        pl.components.append(comp)
        # 补板圈（语料 74 例全部 MASTER 指向 TEE-STUB）：跟随挂件记录
        # 写独立组件（占号），CO-ORDS=挂点+宿主径；MATERIAL-LIST
        # EXCLUDE 排出 BOM、CONTINUATION 裸标记（语料逐例同款）
        if cat in ("OLET", "TEE-STUB") and pi.item.pad \
                and pi.centre is not None:
            n += 1
            pc = Component(type="REINFORCEMENT-PAD")
            pc.attributes.append(_attr("COMPONENT-IDENTIFIER", str(n)))
            pc.attributes.append(_attr("MASTER-COMPONENT-IDENTIFIER",
                                       str(peer_no)))
            pc.attributes.append(AttrLine(
                f"{_INDENT}CO-ORDS    {_fmt_coord(pi.centre[0])}    "
                f"{_fmt_coord(pi.centre[1])}    {_fmt_coord(pi.centre[2])}"
                f"     {_fmt_bore(mi.bore)}"))
            pc.attributes.append(_attr("UCI", _new_uci()))
            pc.attributes.append(AttrLine(f"{_INDENT}FABRICATION-ITEM"))
            pc.attributes.append(
                AttrLine(f"{_INDENT}MATERIAL-LIST    EXCLUDE"))
            pc.attributes.append(AttrLine(f"{_INDENT}CONTINUATION"))
            pc.attributes.append(AttrLine(
                f"{_INDENT}WEIGHT    {pi.item.pad_weight:.3f}"))
            pl.components.append(pc)
        # 零件注释（语料惯例：MESSAGE 紧跟所属组件，锚点=零件点下偏
        # 95mm 避免压管线；建模预览经 include_notes=False 剥掉不显示）
        note = (pi.item.note or "").strip()
        if include_notes and note:
            c3 = pi.centre if pi.centre is not None \
                else tuple((a + b) / 2 for a, b in zip(pi.p1, pi.p2))
            n += 1
            pl.components.append(_message_component(
                n, (c3[0], c3[1], c3[2] - 95.0), note))
        # 该件带出的对接焊缝（peer=本件）：紧跟本件记录写 WELD
        for wpt, wbore in welds_after.get(idx - 1, ()):
            n += 1
            pl.components.append(_weld_component(n, peer_no, wpt, wbore))

    # TAP 连接声明（2026-12-30 定稿「宿主不限于支管台」）：磨平焊接
    # 连接点——挂点=TAP 件的起点 p1（=build_chain 算出的基准点：支管台/
    # 三通短节根部 centre、直管=沿轴 tap_pos 夹紧+垂向偏移 tap_off、其
    # 他有中心点零件=中心点、占距件=两端中点——恒与链几何一致，偏移自
    # 动跟随）；独立记录声明（对齐语料形态 CO-ORDS 带口径+端面 PL + 规
    # 格组 + PIPING-SPEC + FABRICATION-ITEM + WEIGHT + UCI；无
    # COMPONENT-IDENTIFIER 不占组件序号）。放在实体组件流之后、螺栓之
    # 前；渲染端 classify 不占位，BOM 不受影响
    for k, pi in enumerate(placed):
        if pi.item.tap_host < 0 or pi.item.tap_host >= len(placed):
            continue
        tpt = pi.p1
        tb = pi.item.material.bore
        tend = (pi.item.tap_conn or "PL").strip().upper() or "PL"
        tc = Component(type="TAP-CONNECTION")
        tc.attributes.append(AttrLine(
            f"{_INDENT}CO-ORDS    {_fmt_coord(tpt[0])}    "
            f"{_fmt_coord(tpt[1])}    "
            f"{_fmt_coord(tpt[2])}     {_fmt_bore(tb)}    {tend}"))
        for skey, sval in sg.items():
            sval = (sval or "").strip()
            if skey and sval:
                tc.attributes.append(_attr(str(skey), sval))
        if piping_spec:
            tc.attributes.append(_attr("PIPING-SPEC", piping_spec))
        tc.attributes.append(AttrLine(f"{_INDENT}FABRICATION-ITEM"))
        tc.attributes.append(AttrLine(f"{_INDENT}WEIGHT    0.000"))
        tc.attributes.append(_attr("UCI", _new_uci()))
        pl.components.append(tc)

    # 端点声明（语料顶层块 END-POSITION-OPEN/CLOSED，无组件号）：开放
    # 端 OPEN（open_ends 与预览橙圈同一份数据；挂件贴主管中心不是端）、
    # 拓扑封死件端点 CLOSED（CAP/盲板）；管口/接图线占用的端不写
    # （END-CONNECTION 已表达该端）。放在实体组件流之后、螺栓之前
    cap_taken = {(cap.owner, cap.on_branch) for cap in chain.caps
                 if cap.kind in ("nozzle", "pipeline")}
    closed_caps = {(cap.owner, cap.on_branch) for cap in chain.caps
                   if cap.kind == "closed"}
    if (-1, False) in closed_caps:
        ep_c = Component(type="END-POSITION-CLOSED")
        ep_c.attributes.append(AttrLine(
            f"{_INDENT}CO-ORDS    {_fmt_coord(chain.start[0])}    "
            f"{_fmt_coord(chain.start[1])}    {_fmt_coord(chain.start[2])}"))
        pl.components.append(ep_c)
    elif not any(o == -1 for o, _b in cap_taken):
        # 起点物理开放（无管口/接图线占用）→ OPEN@链起点。open_ends 的
        # 起点端是「可放置」语义（被首件接驳即占用），END-POSITION 按
        # 物理端声明，两者独立
        ep_c = Component(type="END-POSITION-OPEN")
        ep_c.attributes.append(AttrLine(
            f"{_INDENT}CO-ORDS    {_fmt_coord(chain.start[0])}    "
            f"{_fmt_coord(chain.start[1])}    {_fmt_coord(chain.start[2])}"))
        pl.components.append(ep_c)
    for e in open_ends(chain, placed):
        if e.owner < 0:
            continue     # 起点已在上面按物理端处理
        if (e.owner, e.kind == "branch") in cap_taken:
            continue
        if e.kind == "end" and 0 <= e.owner < len(placed) \
                and placed[e.owner].item.host >= 0:
            continue     # 挂件贴主管中心：不是管线端点
        ep_c = Component(
            type="END-POSITION-CLOSED"
            if (e.owner, e.kind == "branch") in closed_caps
            else "END-POSITION-OPEN")
        ep_c.attributes.append(AttrLine(
            f"{_INDENT}CO-ORDS    {_fmt_coord(e.pos[0])}    "
            f"{_fmt_coord(e.pos[1])}    {_fmt_coord(e.pos[2])}"))
        pl.components.append(ep_c)
    for p in placed:
        if p.end_closed and p.item.host < 0:
            ep_c = Component(type="END-POSITION-CLOSED")
            ep_c.attributes.append(AttrLine(
                f"{_INDENT}CO-ORDS    {_fmt_coord(p.p2[0])}    "
                f"{_fmt_coord(p.p2[1])}    {_fmt_coord(p.p2[2])}"))
            pl.components.append(ep_c)

    # 流向箭头（2026-12-31 补真缺口③）：FLOW 值独立 FLOW-ARROW 记录
    # （渲染端只认独立组件：CO-ORDS 锚+FLOW 值+SKEY FLOW；语料 SC-00400
    # 形态，锚=件中点）
    for fa_pt, fa_flow in flow_arrows:
        fc = Component(type="FLOW-ARROW")
        fc.attributes.append(AttrLine(
            f"{_INDENT}CO-ORDS    {_fmt_coord(fa_pt[0])}    "
            f"{_fmt_coord(fa_pt[1])}    {_fmt_coord(fa_pt[2])}"))
        fc.attributes.append(_attr("FLOW", fa_flow))
        fc.attributes.append(_attr("SKEY", "FLOW"))
        pl.components.append(fc)

    # 自动螺栓：紧跟全部实体/焊缝记录后写（占独立序号；MASTER=首法兰）
    for fi, pt, dia, length, qty, code, desc in auto_bolts:
        n += 1
        pl.components.append(_bolt_component(
            n, comp_no.get(fi, n), pt, dia, length, qty, code, desc))

    # 端点装饰（管口/接图线/支撑点）：伪组件追加在实体组件后，渲染端
    # _draw_equipment_connections / continuations 按声明画虚线与信息块
    for cap in chain.caps:
        pt = cap_point(placed, cap, chain)
        if cap.kind == "closed":
            continue        # 纯声明封死：只写 END-POSITION-CLOSED（上方段）
        if cap.kind == "support":
            # 支撑点（2026-12-29）：完整 SUPPORT 记录对齐语料 3010 条
            # 形态（PIPE 本身无 tap 字段，支撑=独立记录锚 CO-ORDS）。
            # 注释内嵌 MESSAGE/TEXT 缩进行（语料 36 条先例）；非六向
            # 方向兜底 DOWN。owner=-1 无插值对象，跳过。
            if cap.owner < 0:
                continue
            mi_s = placed[cap.owner].item.material
            sdir = (cap.sup_dir or "").strip().upper()
            if sdir not in ("UP", "DOWN", "NORTH", "SOUTH", "EAST",
                            "WEST"):
                sdir = "DOWN"
            code = (cap.item_code or "").strip() or "Pipe Support"
            sc = Component(type="SUPPORT")
            sc.attributes.append(AttrLine(
                f"{_INDENT}CO-ORDS    {_fmt_coord(pt[0])}    "
                f"{_fmt_coord(pt[1])}    {_fmt_coord(pt[2])}    "
                f"{_fmt_bore(mi_s.bore)}"))
            sc.attributes.append(_attr("SUPPORT-DIRECTION", sdir))
            if cap.skey.strip():
                sc.attributes.append(_attr("SKEY", cap.skey.strip()))
            sc.attributes.append(_attr("ITEM-CODE", code))
            if cap.desc.strip():
                sc.attributes.append(_attr("ITEM-DESCRIPTION",
                                           cap.desc.strip()))
            sc.attributes.append(_attr("SUPPORT-TYPE", code))
            sc.attributes.append(AttrLine(
                f"{_INDENT}WEIGHT    {cap.weight:.3f}"))
            sc.attributes.append(_attr("UCI", _new_uci()))
            sc.attributes.append(_attr("NAME", code))
            note_s = (cap.note or "").strip()
            if note_s:
                sc.attributes.append(AttrLine(f"{_INDENT}MESSAGE"))
                sc.attributes.append(_attr("TEXT", note_s))
            pl.components.append(sc)
            continue
        ctype = ("END-CONNECTION-EQUIPMENT" if cap.kind == "nozzle"
                 else "END-CONNECTION-PIPELINE")
        # 接图边界焊（2026-12-31 补真缺口④）：cap.weld=True 附写一条
        # WELD（语料 BR3S 实测接续线端带焊：双 EP 共点+SKEY WS；渲染画
        # 点不编号不进表）；MASTER=接续端所属链件
        if cap.kind == "pipeline" and cap.weld:
            n += 1
            master = comp_no.get(max(cap.owner, 0), n)
            # 边界焊口径（复查修复）：支口取支径、起点取首件入端径
            # （原为 0）、主端按端序取（变径小端）
            if 0 <= cap.owner < len(placed):
                pmi_w = placed[cap.owner].item.material
                wbore = ((pmi_w.bore2 or pmi_w.bore) if cap.on_branch
                         else _end_bore(placed[cap.owner], at_p1=False))
            elif placed:
                wbore = _end_bore(placed[0], at_p1=True)
            else:
                wbore = 0.0
            pl.components.append(_weld_component(n, master, pt, wbore))
        cap_comp = Component(type=ctype)
        cap_comp.attributes.append(AttrLine(
            f"{_INDENT}CO-ORDS    {_fmt_coord(pt[0])}    "
            f"{_fmt_coord(pt[1])}    {_fmt_coord(pt[2])}"))
        if cap.ref:
            cap_comp.attributes.append(_attr("CONNECTION-REFERENCE",
                                             cap.ref))
        pl.components.append(cap_comp)

    # 文件内 BOM（MATERIALS 段，2026-12-29）：实体件+自动螺栓料号聚合
    # （首见描述，保序），形态对齐语料 ITEM-CODE/DESCRIPTION 交替；
    # parser 原生把该段逐字保留不进组件，回读对拍不受影响
    mat: dict[str, str] = {}
    for pi in placed:
        mi = pi.item.material
        if mi.item_code:
            mat.setdefault(mi.item_code, mi.description or "")
    for _fi, _pt, _dia, length, _qty, code, desc in auto_bolts:
        if code:
            mat.setdefault(code, bolt_len_description(desc, length) or "")
    lines = ["MATERIALS"]
    for code, desc in mat.items():
        lines.append(f"ITEM-CODE    {code}")
        lines.append(f"{_INDENT}DESCRIPTION    {desc}" if desc
                     else f"{_INDENT}DESCRIPTION")
    doc.materials_lines = lines
    return doc


def save_chain(chain: ChainModel, path, reference: str,
               piping_spec: str = "", units_bore: str = "MM",
               bolt_lookup: dict | None = None,
               spec_group: dict | None = None,
               include_notes: bool = True):
    """落盘（经 parser.save 原子写，UTF-8）。"""
    from .parser import save
    return save(build_document(chain, reference, piping_spec, units_bore,
                               bolt_lookup=bolt_lookup,
                               spec_group=spec_group,
                               include_notes=include_notes), path)

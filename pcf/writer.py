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
- 焊点/UCI/编号/BOM 一概不预写：现有管线由渲染端自动派生（「编号不落库」）
"""

from __future__ import annotations

from .editor import (DEFAULT_SKEYS, ChainModel, build_chain, cap_point)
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


def build_document(chain: ChainModel, reference: str,
                   piping_spec: str = "",
                   units_bore: str = "MM") -> PcfDocument:
    """校验拼装链并构造完整 PcfDocument（非法链抛 editor.ChainError）。

    ``units_bore``：UNITS-BORE 头声明（英制元件库的 bore 数值即英寸）；
    坐标恒 mm——建模几何全部 mm 语义。"""
    placed = build_chain(chain)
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

    for idx, pi in enumerate(placed, 1):
        mi = pi.item.material
        cat = mi.category
        is_bend = cat == "PIPE" and pi.item.bend_radius > 0
        comp = Component(type="BEND" if is_bend else cat)
        comp.attributes.append(_attr("COMPONENT-IDENTIFIER", str(idx)))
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
            qa, qb = (pi.p2, pi.p1) if pi.item.flip else (pi.p1, pi.p2)
            comp.attributes.append(
                AttrLine(_end_point_line(qa, b1, mi.connection)))
            comp.attributes.append(
                AttrLine(_end_point_line(qb, b2, mi.connection)))
            if cat == "ELBOW" and pi.centre is not None:
                comp.attributes.append(AttrLine(_centre_point_line(pi.centre)))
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
                        # 与 TEE 同构；下游按 VALVE+BRANCH1 表达三通阀）
                        comp.attributes.append(AttrLine(_branch1_point_line(
                            pi.branch_point, mi.bore2 or mi.bore,
                            mi.connection)))
                # 阀柄方向：用户直接选 PCF 方向名（不换算）。未选（None）
                # 不出行=渲染不画柄
                sd = (pi.item.stem_dir or "").strip().upper()
                if sd in _STEM_DIRS:
                    comp.attributes.append(_attr("SPINDLE-DIRECTION", sd))
            if cat == "TEE" and pi.centre is not None:
                comp.attributes.append(AttrLine(_centre_point_line(pi.centre)))
                comp.attributes.append(AttrLine(_branch1_point_line(
                    pi.branch_point, mi.bore2 or mi.bore, mi.connection)))
            if cat == "REDUCER-ECCENTRIC":
                flat = (mi.flat_dir or "DOWN").upper()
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
        pl.components.append(comp)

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
               piping_spec: str = "", units_bore: str = "MM"):
    """落盘（经 parser.save 原子写，UTF-8）。"""
    from .parser import save
    return save(build_document(chain, reference, piping_spec, units_bore),
                path)

"""建模链 → 合成 PCF 文档（writer）。

现有 parser.save() 是 raw 逐字回放式（write_document 直接重放 AttrLine.raw），
合成文档没有原始行可回放，必须在此按语料方言（S3D 导出样本）构造完整行：

- 头段次序：ISOGEN-FILES → UNITS 五件套（BORE/CO-ORDS/BOLT-LENGTH/BOLT-DIA/
  WEIGHT 全 MM/KGS）→ PIPELINE-REFERENCE → 缩进管线属性
- END-POINT 行：坐标 3 位小数 + bore + 尾连接码（无码留空，样本风格多空格）
- 弯头双 END-POINT + CENTRE-POINT（角点）；法兰双 END-POINT（面距为厚度）
- 焊点/UCI/编号/BOM 一概不预写：现有管线由渲染端自动派生（「编号不落库」定稿）
"""

from __future__ import annotations

from .editor import ChainModel, build_chain
from .model import AttrLine, Component, PcfDocument, Pipeline

_INDENT = "    "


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


def _centre_point_line(p) -> str:
    """角点行不带 bore（样本：尾随空格占位）。"""
    return (f"{_INDENT}CENTRE-POINT    {_fmt_coord(p[0])}    "
            f"{_fmt_coord(p[1])}    {_fmt_coord(p[2])}        ")


def _attr(key: str, value: str) -> AttrLine:
    return AttrLine(f"{_INDENT}{key}    {value}")


def build_document(chain: ChainModel, reference: str,
                   piping_spec: str = "") -> PcfDocument:
    """校验拼装链并构造完整 PcfDocument（非法链抛 editor.ChainError）。"""
    placed = build_chain(chain)
    doc = PcfDocument(newline="\r\n")
    doc.header_lines = [
        "ISOGEN-FILES         ISOGEN.FLS",
        "UNITS-BORE           MM",
        "UNITS-CO-ORDS         MM",
        "UNITS-BOLT-LENGTH     MM",
        "UNITS-BOLT-DIA        MM",
        "UNITS-WEIGHT          KGS",
    ]
    pl = Pipeline(reference=reference)
    pl.raw_line = f"PIPELINE-REFERENCE   {reference}"
    if piping_spec:
        pl.header_lines.append(_attr("PIPPING-SPEC", piping_spec))
    pl.header_lines.append(_attr("HIGHEST-WELD-NUMBER", "1    1024"))
    doc.pipelines.append(pl)

    for idx, pi in enumerate(placed, 1):
        mi = pi.item.material
        comp = Component(type=mi.category)
        comp.attributes.append(_attr("COMPONENT-IDENTIFIER", str(idx)))
        comp.attributes.append(
            AttrLine(_end_point_line(pi.p1, mi.bore, mi.connection)))
        comp.attributes.append(
            AttrLine(_end_point_line(pi.p2, mi.bore, mi.connection)))
        if pi.centre is not None:
            comp.attributes.append(AttrLine(_centre_point_line(pi.centre)))
        if mi.skey:
            comp.attributes.append(_attr("SKEY", mi.skey))
        if mi.item_code:
            comp.attributes.append(_attr("ITEM-CODE", mi.item_code))
        if mi.description:
            comp.attributes.append(_attr("ITEM-DESCRIPTION", mi.description))
        if piping_spec:
            comp.attributes.append(_attr("PIPPING-SPEC", piping_spec))
        comp.attributes.append(AttrLine(f"{_INDENT}FABRICATION-ITEM"))
        if mi.category == "PIPE":
            comp.attributes.append(
                _attr("CUT-PIECE-LENGTH", f"{pi.item.length:.2f}"))
        pl.components.append(comp)
    return doc


def save_chain(chain: ChainModel, path, reference: str,
               piping_spec: str = ""):
    """落盘（经 parser.save 原子写，UTF-8）。"""
    from .parser import save
    return save(build_document(chain, reference, piping_spec), path)

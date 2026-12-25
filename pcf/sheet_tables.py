"""Sheet furniture: BOM/cut-table panels, notes, stamps, title block.

Split out of render.py: everything drawn outside the piping picture --
the material-list and cut-table panels (with page capacity, column-ratio
anchors and item ordering), the numbered NOTES block, the NTS stamp, the
overflow warning, the border, the north arrow and the title block with its
configurable field slots (options.title_fields). Panel drawing receives the
canvas from the caller; the BOM aggregation helpers (``_bom_class``/
``_bom_key``/``_bom_row_key``/``_build_bom``) also serve render.py's callout
and measure paths.
"""

from __future__ import annotations

import math
from datetime import date as _date
from pathlib import Path
from typing import TYPE_CHECKING

from .cutlist import CutPiece, bend_arc_len
from .draw_geom import Vec2, _v2_norm, _v2_sub
from .model import Component, PcfDocument
from .skeys import (classify, is_annotation_symbol, is_weld_coupling,
                    looks_like_flange)
from .units import (coord_to_inch_factor, format_bore, format_feet_inches,
                    format_mm, format_nps, is_metric_units)
from .welds import Weld

if TYPE_CHECKING:
    from .render import Projector, RenderOptions, _Canvas

# 图纸基准字号落定（= render._SHEET_FONT = 8.0）：标题栏/表格文字与图面
# 同号，避免反向 import render 造成循环。
_SHEET_FONT = 8.0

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


def _bolt_dim(value: str | None, units: str) -> str:
    """BOLT-DIA 按 UNITS-BOLT-DIA 显示：MM 公制写法、英制分数英寸。"""
    if not value:
        return ""
    try:
        v = float(value)
    except ValueError:
        return value.strip()
    u = units.upper()
    if u == "MM":
        return f"M{round(v)}"
    inches = v / 16.0 if u == "INCH-SIXTEENTH" else v
    return format_nps(inches)


def _bolt_fields(comp: Component, materials: dict[str, str],
                 units_dia: str) -> tuple[str, str, str]:
    """BOLT 行的 (code, description, size)：专用键优先，回查 MATERIALS。

    BOLT 的料号/描述在 BOLT-ITEM-CODE / BOLT-ITEM-DESCRIPTION 专用键（可回
    查 MATERIALS 段），数量在 BOLT-QUANTITY（聚合处取）。四级全缺时如实
    显示类型名 "BOLT"，不拿规格拼描述（实事求是规则）。size 返回直径
    文本，进 NPS 列。
    """
    code = comp.get("BOLT-ITEM-CODE") or comp.item_code or ""
    desc = comp.get("BOLT-ITEM-DESCRIPTION") or ""
    if not desc and code:
        desc = materials.get(code, "")
    if not desc:
        desc = comp.description or materials.get(comp.item_code or "", "")
    dia = _bolt_dim(comp.get("BOLT-DIA"), units_dia)
    if not desc:
        desc = comp.type
    return code, desc, dia


def _bolt_bom_key(comp: Component, materials: dict[str, str],
                  units_dia: str) -> tuple:
    """BOLT 行聚合 key：有料号/描述按其分行，全缺的合为一行。"""
    code, desc, _ = _bolt_fields(comp, materials, units_dia)
    return ("BOLT", code or "?", desc.strip().lower())


def _bom_row_key(comp: Component, materials: dict[str, str],
                 pipe_codes: set[str] | None = None,
                 bolt_unit_dia: str | None = None) -> tuple | None:
    """该组件是否进 BOM；进则返回行 key，不进返回 None。

    与 _build_bom 同一过滤（单一来源），分页装箱也用它估每页行数。
    pipe_codes：本文档作管道计的 ITEM-CODE 集——弯制整管的弯段记录
    （ELBOW 类、料号属管材）按 PIPE 重分类并入管材行。
    bolt_unit_dia：UNITS-BOLT-DIA——与 _build_bom 同源，气球 key 才能对上。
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
    if cls == "BOLT":
        return _bolt_bom_key(comp, materials, bolt_unit_dia or "INCH")
    return _bom_key(comp, cls)


def _build_bom(doc: PcfDocument, comps: list[tuple[Component, str]]) -> dict:
    """Aggregate the material list: one row per (_bom_key, code, description).

    Bent-pipe elbow records fold into the matching pipe row; row order is
    document order (balloons number rows 1..N, see _bom_row_key for the
    full admission rules).
    """
    inch_factor = coord_to_inch_factor(doc.units_coords)
    materials = doc.materials_descriptions()
    bolt_unit_dia = doc.header_get("UNITS-BOLT-DIA") or "INCH"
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
        # 行 key 用 _bom_row_key 的返回值（内部已跑完整过滤链）：旧代码
        # 丢弃后 BOLT/非 BOLT 分支再各算一遍 key 是纯浪费
        key = _bom_row_key(comp, materials, pipe_codes, bolt_unit_dia)
        if key is None:
            continue
        bolt_qty = 1
        if cls == "BOLT":
            # 一条 BOLT 记录 = 一副法兰面的全部螺栓：数量按 BOLT-QUANTITY
            code, description, nps = _bolt_fields(comp, materials, bolt_unit_dia)
            try:
                bolt_qty = int(float(comp.get("BOLT-QUANTITY") or 1))
            except ValueError:
                bolt_qty = 1
        row = rows.get(key)
        if row is None:
            if cls != "BOLT":
                bore = comp.bore
                nps = format_bore(bore, doc.units_bore) if bore else ""
                code = comp.item_code or ""
                description = comp.description or materials.get(comp.item_code or "", "") \
                    or comp.type
            row = rows[key] = {
                # 气球/BOM 项号固定用行顺序号（Isogen 惯例），料号存入 code 列
                "order": order, "item": str(order + 1), "code": code,
                "description": description, "nps": nps, "class": cls,
                "qty": 0, "length_in": 0.0, "weight": 0.0,
                "_callout_ids": set(), "_ucis": set(),
            }
            order += 1
        if not merged_bend:
            row["qty"] += bolt_qty  # 弯段是整管的弧段不是独立件：不增数量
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


def _draw_frame_divider(canvas: _Canvas, page_w: float, page_h: float,
                        border: float) -> None:
    """图框右侧栏竖分隔线（属图框，固定默认 BOM 左边界，不随 BOM 面板移动）。

    默认幅面下与旧 _draw_bom_panel 的左边线逐毫米一致：x=页宽-边距-24%
    页宽、y 从内框上留 2mm 到标题栏上留 2mm。外部 DXF 图框模式不调用
    （分隔线由 DXF 图框实体自带）。"""
    pdf = canvas.pdf
    title_h = page_h * 0.16
    bom_w = page_w * 0.24
    x = page_w - border - bom_w
    pdf.set_line_width(0.3)
    pdf.line(x, border + 2.0, x, page_h - border - title_h - 2.0)


_N_SHAFT_MM = 10.0       # 箭杆长
_N_HEAD_MM = 3.0         # 实心三角箭头长（tip 往杆内回撤）
_N_HEAD_HALF_MM = 1.2    # 实心三角底边半宽
_N_TEXT_OFF_MM = 4.5     # N 基线锚点距尖端
_N_FONT_PT = 10.0


def _draw_north_arrow(canvas: _Canvas, proj: Projector,
                      region: tuple, margin: float = 4.0) -> None:
    """North arrow: shaft along the projected north, "N" beyond the tip.

    整体（箭杆+实心三角+ N 字形）按象限自适应贴角：先以锚点为原点算出
    全部端点的包围盒，再平移到距绘图区左/上边线 ``margin`` 处——朝左象限
    （SE/SW）N 不压边线，朝右象限（NE/NW）锚点不悬空，四象限整体恒
    钉在角落同一留白框内。固定角落偏移对朝左/朝右分别入不敷出/富余，
    顾此失彼（用户实锤：8mm 偏移 SE 压线、12mm 偏移 NE 左侧空 12mm）。

    箭头统一为实心三角（与管线预览 Tk arrow=LAST 同款：平底、填充），
    不再用开放两撇——两处北向标视觉一致（用户定稿）。
    """
    angle = math.radians(proj.north_arrow_angle())
    d = (math.cos(angle), -math.sin(angle))            # 页面 y 向下
    perp = (-d[1], d[0])
    tip = (d[0] * _N_SHAFT_MM, d[1] * _N_SHAFT_MM)
    # 实心三角底边两角：尖端沿 -d 回撤 _N_HEAD_MM，垂直 ±_N_HEAD_HALF_MM
    base = (tip[0] - d[0] * _N_HEAD_MM, tip[1] - d[1] * _N_HEAD_MM)
    corners = [(base[0] + perp[0] * s * _N_HEAD_HALF_MM,
                base[1] + perp[1] * s * _N_HEAD_HALF_MM)
               for s in (1.0, -1.0)]
    # N 基线锚点：尖端外 3mm，上移 1mm；量实际字宽
    pdf = canvas.pdf
    pdf.set_font("Helvetica", size=_N_FONT_PT)
    w = pdf.get_string_width("N")
    cap = _N_FONT_PT * 0.724 * 0.3528                  # Helvetica cap 高
    n_anchor = (tip[0] + d[0] * _N_TEXT_OFF_MM,
                tip[1] + d[1] * _N_TEXT_OFF_MM + 1.0)
    xs = [0.0, tip[0], n_anchor[0], n_anchor[0] + w,
          corners[0][0], corners[1][0]]
    ys = [0.0, tip[1], n_anchor[1] - cap, n_anchor[1],
          corners[0][1], corners[1][1]]
    at = (region[0] + margin - min(xs), region[1] + margin - min(ys))
    tip = (at[0] + tip[0], at[1] + tip[1])
    # 箭杆只画到三角底边中心：杆画到 tip 会穿过填充三角（三角先画后
    # 被杆覆盖出白缝、先画后杆横穿三角腹地，两种序都难看）。Tk 的
    # arrow=LAST 也是杆端即底边中心，视觉一致。
    shaft_end = (tip[0] - d[0] * _N_HEAD_MM, tip[1] - d[1] * _N_HEAD_MM)
    canvas.line(at, shaft_end, width=0.6)
    tri = [tip,
           (at[0] + corners[0][0], at[1] + corners[0][1]),
           (at[0] + corners[1][0], at[1] + corners[1][1])]
    pdf.set_fill_color(0, 0, 0)
    pdf.polygon(tri, style="F")
    direction = _v2_norm(_v2_sub(tip, at))
    canvas.text((tip[0] + direction[0] * _N_TEXT_OFF_MM,
                 tip[1] + direction[1] * _N_TEXT_OFF_MM + 1.0),
                "N", size=_N_FONT_PT)


# BOM 面板几何（与 _draw_bom_panel 内的魔数一一对应，装箱容量估算共用）
_BOM_ROW_MM = 3.0        # BOM/切割表单行高（折行后也是每行文字行距）
_BOM_FONT_PT = 5.5       # BOM/切割表正文字号
_BOM_HEAD_MM = 9.4       # 面板头(cursor=y+4,+2.0)+表头(+3.4)
_BOM_TAIL_MM = 8.0       # 无切割表时行区底部保留
_CUT_HEAD_MM = 10.2      # CUT LIST 标题(+3.0+4.0)+表头(+3.2)
_CUT_TAIL_MM = 12.0      # 切割表行区底部保留（含 WELDS 摘要）
_CUT_BAND_MM = 30.0      # 带切割表时 BOM 行区的底部总预留（旧版魔数 30）


def _bom_row_mm(font_pt: float = _BOM_FONT_PT) -> float:
    """材料表单行行高随正文字号等比缩放（默认 5.5pt → 3.0mm）。

    行高变→_bom_panel_pages 贪心分片与 _bom_capacity 容量预算随之变化，
    即改字号会重算翻页（续页张数）。"""
    return _BOM_ROW_MM * (font_pt / _BOM_FONT_PT)


def _set_cell_font(pdf, text: str, size: float) -> None:
    """表格单元格文字按内容选字体：CJK（cp1252 写不出，如材料描述
    「无缝钢管…」）切嵌入黑体，西文保持 Helvetica 版式不变。

    量宽（_wrap_lines/_fit_text 的 get_string_width）与绘制（pdf.text）
    必须同字体，否则折行宽度与实际渲染宽度分叉；两处都经本函数切换。
    延迟 import 防 render↔sheet_tables 循环（render 顶层已引用本模块）。"""
    from .render import _needs_cjk, _ensure_cjk, _CJK_FAMILY
    if _needs_cjk(text) and (_ensure_cjk(pdf) or not hasattr(pdf, "add_font")):
        # 场景后端（预览收集器）无 add_font：其 set_font 自带 CJK 度量
        # 处理，直接按 CJK 族切；真 FPDF 走 _ensure_cjk 注册判定
        pdf.set_font(_CJK_FAMILY, size=size)
    else:
        pdf.set_font("Helvetica", size=size)


def _wrap_lines(pdf, text: str, width_mm: float) -> list[str]:
    """按单元格文字字体把内容折成不超过列宽的多行（逐字符贪心，空串占一行）。"""
    if not text:
        return [""]
    if width_mm <= 0:
        return [text]
    # 中文列切黑体再量宽（Helvetica 量中文直接 UnicodeEncoding 崩渲染）
    _set_cell_font(pdf, text, pdf.font_size_pt)
    lines: list[str] = []
    cur = ""
    for ch in text:
        trial = cur + ch
        if cur and pdf.get_string_width(trial) > width_mm:
            lines.append(cur)
            cur = ch
        else:
            cur = trial
    lines.append(cur)
    return lines


def _bom_column_anchors(x: float, w: float,
                        ratios: list[float] | None) -> list[float]:
    """材料表 4 列文字锚点（PC/DESCRIPTION/NPS/QTY）。"""
    if ratios and len(ratios) == 4:
        return _ratio_anchors(x, w, ratios)
    return [x + 1.5, x + 9, x + w - 22, x + w - 9]


def _cut_column_anchors(x: float, w: float, bom_anchors: list[float],
                        ratios: list[float] | None) -> list[float]:
    """切管表 3 列文字锚点（CUT/NPS/LENGTH，默认沿用材料表前三列锚）。"""
    if ratios and len(ratios) == 3:
        return _ratio_anchors(x, w, ratios)
    return list(bom_anchors[:3])


def _column_widths(anchors: list[float], x: float, w: float) -> list[float]:
    """各列可用文字宽度：到下一列锚留 0.8mm 内边距，末列到面板右边 1.2mm。"""
    widths: list[float] = []
    for i, a in enumerate(anchors):
        right = anchors[i + 1] - 0.8 if i + 1 < len(anchors) else x + w - 1.2
        widths.append(max(right - a, 2.0))
    return widths


def _bom_row_cells(row: dict, metric_qty: bool) -> list[str]:
    """材料表一行四列显示文本（与列锚顺序一致）。"""
    if row["class"] == "PIPE":
        qty = (format_mm(row["length_in"] * 25.4) if metric_qty
               else format_feet_inches(row["length_in"]))
    else:
        qty = str(row["qty"])
    # 图面 BOM：描述前带料号（项号列已是顺序号）
    desc = row["description"]
    if row["code"]:
        desc = f"{row['code']}  {desc}"
    return [str(row["item"]), desc, row["nps"], qty]


def _cut_row_cells(piece: CutPiece, units_coords: str) -> list[str]:
    """切管表一行三列显示文本（CUT/NPS/LENGTH）。"""
    return [piece.label, piece.nps, piece.cut_length_text(units_coords)]


def _wrapped_row(pdf, cells: list[str],
                 widths: list[float]) -> list[list[str]]:
    """一行各列按列宽折行：返回与 cells 对齐的逐列折行文本。"""
    return [_wrap_lines(pdf, text, width) for text, width in zip(cells, widths)]


def _row_height(cell_lines: list[list[str]],
                row_mm: float = _BOM_ROW_MM) -> float:
    """折行后行高：取该行各列最多折行数 × 单行高（row_mm 随字号缩放）。"""
    return max(len(lines) for lines in cell_lines) * row_mm


def _bom_avg_row_height(pdf, rows, panel_w: float,
                        bom_ratios: list[float] | None,
                        metric_qty: bool,
                        font_pt: float = _BOM_FONT_PT) -> float:
    """材料表所有行按当前列宽折行后的平均行高（供 _bom_capacity 缩放容量）。

    font_pt 为正文字号（图幅设置可调），折行度量的字体与行高同源。"""
    row_mm = _bom_row_mm(font_pt)
    rows = list(rows)
    if not rows or panel_w <= 0:
        return row_mm
    anchors = _bom_column_anchors(0.0, panel_w, bom_ratios)
    widths = _column_widths(anchors, 0.0, panel_w)
    pdf.set_font("Helvetica", size=font_pt)
    total = sum(_row_height(_wrapped_row(pdf, _bom_row_cells(row, metric_qty),
                                         widths), row_mm)
                for row in rows)
    return total / len(rows)


def _bom_capacity(region_h: float, show_cut_table: bool,
                  avg_row_mm: float | None = None,
                  split_y: float | None = None,
                  font_pt: float = _BOM_FONT_PT) -> int:
    """单页 BOM 行容量估算（分页装箱约束，取整保守）。

    avg_row_mm 为材料表行平均行高（文字折行后可大于单行高）：容量按行高
    比例缩放，拆页预算与折行后的实际占用一致；缺省按单行高估算。
    split_y（图幅设置分割线，距面板顶 mm）给定时：BOM 行只装分割线以上
    区域（无尾部让位），切管区独立装行、互不挤压。
    font_pt 为材料表正文字号（图幅设置可调）：行高与表头/尾部保留均按
    font_pt/_BOM_FONT_PT 等比缩放，字号变大每页行数变少。
    """
    scale = font_pt / _BOM_FONT_PT
    row_mm = _BOM_ROW_MM * scale
    if split_y is not None and show_cut_table:
        slots = max(4, int((split_y - _BOM_HEAD_MM * scale) / row_mm))
        row = max(avg_row_mm or row_mm, row_mm)
        return max(4, int(slots * row_mm / row))
    head = (_BOM_HEAD_MM + (_CUT_HEAD_MM if show_cut_table else 0.0)) * scale
    tail = (_CUT_TAIL_MM if show_cut_table else _BOM_TAIL_MM) * scale
    slots = max(4, int((region_h - head - tail) / row_mm))
    row = max(avg_row_mm or row_mm, row_mm)
    return max(4, int(slots * row_mm / row))


def _bom_panel_pages(bom_heights: list[float], cut_heights: list[float],
                     h: float, show_cut_table: bool,
                     divider: float | None = None,
                     font_pt: float = _BOM_FONT_PT
                     ) -> list[tuple[int, int, int, int]]:
    """BOM 面板行分片的唯一权威：材料表满自动续页的预判与绘制共用。

    bom_heights/cut_heights 是逐行折行后的行高（单行 = row_mm，折行按行
    数倍增）。返回 [(bom_lo, bom_hi, cut_lo, cut_hi), ...]——第 0 片对应
    主图页面板，其后每片对应一张"材料表续"页（同面板几何，从上片截断处
    继续）。按行高贪心累加分片（全部单行高时与旧版固定槽位分片逐片等
    价），含截断时 "..." 占 row_mm 挤压后续切割行空间的效果，保证分片
    边界与实际绘制完全一致。

    divider（图幅设置分割线，距面板顶 mm）给定时：两区独立装行——BOM 区
    止于分割线（"..." 不再挤压），切管区自分割线以下固定起排。

    font_pt 为材料表正文字号（图幅设置可调）：行高/表头/尾部保留按
    font_pt/_BOM_FONT_PT 等比缩放，改字号即重算分片与续页张数。
    """
    scale = font_pt / _BOM_FONT_PT
    row_mm = _BOM_ROW_MM * scale
    tail = (_CUT_BAND_MM if show_cut_table else _BOM_TAIL_MM) * scale
    cut_bottom = h - _CUT_TAIL_MM * scale + row_mm
    if divider is not None and show_cut_table:
        bom_bottom = divider            # BOM 区止于分割线
        cut_start = divider             # 切管区自分割线下方起排
    else:
        # 行区底界沿用旧槽位公式的 1 行容差（h - tail + 1 行）
        bom_bottom = h - tail + row_mm
        cut_start = None                # 流式：跟随 BOM 游标
    n_bom, n_cut = len(bom_heights), len(cut_heights)
    pages: list[tuple[int, int, int, int]] = []
    bom_lo = cut_lo = 0
    for _ in range(10000):
        cursor = _BOM_HEAD_MM * scale
        bom_hi = bom_lo
        while (bom_hi < n_bom
               and cursor + bom_heights[bom_hi] <= bom_bottom + 1e-9):
            cursor += bom_heights[bom_hi]
            bom_hi += 1
        if bom_hi < n_bom and cut_start is None:
            cursor += row_mm            # "..." 占位，挤压后续切割行空间（仅流式）
        cut_hi = cut_lo
        if show_cut_table and n_cut:
            cut_cursor = (cursor if cut_start is None else cut_start) \
                + _CUT_HEAD_MM * scale
            while (cut_hi < n_cut
                   and cut_cursor + cut_heights[cut_hi] <= cut_bottom + 1e-9):
                cut_cursor += cut_heights[cut_hi]
                cut_hi += 1
        if ((n_bom or n_cut) and bom_hi == bom_lo and cut_hi == cut_lo):
            # 病态小面板（一行都装不下）防死循环：该片强制各含 1 行不丢行；
            # 正常面板 BOM 满页挤压切割行 0 行属真实语义，不受影响
            if bom_lo < n_bom:
                bom_hi = bom_lo + 1
            if cut_lo < n_cut:
                cut_hi = cut_lo + 1
        pages.append((bom_lo, bom_hi, cut_lo, cut_hi))
        if bom_hi >= n_bom and cut_hi >= n_cut:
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
                    part: int = 0,
                    divider: float | None = None,
                    font_pt: float = _BOM_FONT_PT,
                    bom_title_pt: float = 0.0,
                    cut_title_pt: float = 0.0) -> tuple[bool, bool, int]:
    """Draw the BOM/cut-list panel; return (bom_truncated, cut_truncated,
    n_parts).

    ``part`` selects which slice of ``_bom_panel_pages`` to draw: 0 = the
    on-drawing panel, >=1 = a "material list continued" page that resumes
    from the previous slice's truncation point.  单元格文字超过列宽自动折行，
    行高 = 最多折行数 × 单行高（单行与旧版 3mm 行高一致）；分页由
    _bom_panel_pages 按折行后的行高贪心累加决定，n_parts 为面板总片数
    （含主图页），续页循环直接使用。

    divider（图幅设置分割线，距面板顶 mm）给定时：BOM 区止于分割线并画出
    分割横线，切管区自分割线下方起排（两区独立装行，与分片算法同口径）。

    font_pt（图幅设置可调，默认 5.5）：正文/表头/行高/行距按
    font_pt/_BOM_FONT_PT 等比缩放，分片与容量同步重算（改字号影响翻页）。
    bom_title_pt/cut_title_pt（三档独立拆分，同正文档设计）：标题独立
    字号，0=各自默认（BOM 标题 7.5、CUT 标题 7.0 固定，WELDS 脚注
    6.0×(BOM标题/7.5) 同随 BOM 标题档）——不随正文档缩放；标题字号
    不参与行高分页（几何按正文档）。
    """
    bom_truncated = False
    cut_truncated = False
    scale = font_pt / _BOM_FONT_PT
    bom_title_sz = bom_title_pt if bom_title_pt > 0 else 7.5
    cut_title_sz = cut_title_pt if cut_title_pt > 0 else 7.0
    row_mm = _BOM_ROW_MM * scale
    base = row_mm - 0.4              # 行内基线：默认 5.5pt→3.0mm 行高时 2.6
    pdf = canvas.pdf
    pdf.set_line_width(0.3)

    cursor = y + 4
    metric_qty = is_metric_units(doc.units_coords)
    canvas.text((x + w / 2, cursor), "BILL OF MATERIALS", size=bom_title_sz)
    cursor += 2.0 * scale

    bom_anchors = _bom_column_anchors(x, w, bom_ratios)
    bom_widths = _column_widths(bom_anchors, x, w)
    col_item, col_desc, col_nps, col_qty = bom_anchors

    pdf.set_font("Helvetica", size=font_pt)
    pdf.text(col_item, cursor + 2.4 * scale, "PC")
    pdf.text(col_desc, cursor + 2.4 * scale, "DESCRIPTION")
    pdf.text(col_nps, cursor + 2.4 * scale, "NPS")
    pdf.text(col_qty, cursor + 2.4 * scale, "QTY")
    cursor += 3.4 * scale
    pdf.line(x, cursor, x + w, cursor)

    rows = sorted(bom_rows.values(), key=lambda r: _item_sort_key(r["item"]))
    cuts_sorted = sorted(cut_pieces, key=lambda p: -p.cut_length)
    # 折行度量与绘制共用同一份折行结果（正文字号已在表头前设好）
    bom_wrapped = [_wrapped_row(pdf, _bom_row_cells(row, metric_qty),
                                bom_widths) for row in rows]
    bom_heights = [_row_height(cells, row_mm) for cells in bom_wrapped]
    if show_cut_table and cut_pieces:
        cut_anchors = _cut_column_anchors(x, w, bom_anchors, cut_ratios)
        cut_widths = _column_widths(cut_anchors, x, w)
        cut_wrapped = [_wrapped_row(pdf, _cut_row_cells(piece,
                                                        doc.units_coords),
                                    cut_widths) for piece in cuts_sorted]
        cut_heights = [_row_height(cells, row_mm) for cells in cut_wrapped]
    else:
        cut_anchors = []
        cut_wrapped = []
        cut_heights = []
    pages = _bom_panel_pages(bom_heights, cut_heights, h, show_cut_table,
                             divider=divider, font_pt=font_pt)
    bom_lo, bom_hi, cut_lo, cut_hi = pages[part]

    for cell_lines in bom_wrapped[bom_lo:bom_hi]:
        n_lines = max(len(ls) for ls in cell_lines)
        for li in range(n_lines):
            for col_x, lines in zip(bom_anchors, cell_lines):
                if li < len(lines):
                    # 与 _wrap_lines 量宽同字体（中文格黑体/西文格 Helvetica）
                    _set_cell_font(pdf, lines[li], font_pt)
                    pdf.text(col_x, cursor + base + li * row_mm, lines[li])
        cursor += n_lines * row_mm
    if bom_hi < len(rows):
        bom_truncated = True
        # 分割线制："..." 须在线上方装得下才画（行顶满线时不越线溢写）
        if divider is None or cursor + row_mm <= y + divider + 1e-9:
            pdf.set_font("Helvetica", size=font_pt)
            pdf.text(col_item, cursor + base, "...")

    if show_cut_table and cut_pieces:
        cut_item, cut_nps, cut_len = cut_anchors
        if divider is not None:
            # 分割线制：从分割线起排并画横线（与 _bom_panel_pages 同口径）
            cursor = y + divider
            pdf.line(x, cursor, x + w, cursor)
        cursor += 3.0 * scale
        canvas.text((x + w / 2, cursor + 2 * scale), "CUT LIST",
                    size=cut_title_sz)
        cursor += 4.0 * scale
        pdf.set_font("Helvetica", size=font_pt)
        pdf.text(cut_item, cursor + 2.4 * scale, "CUT")
        pdf.text(cut_nps, cursor + 2.4 * scale, "NPS")
        pdf.text(cut_len, cursor + 2.4 * scale, "LENGTH")
        cursor += 3.2 * scale
        pdf.line(x, cursor, x + w, cursor)
        for cell_lines in cut_wrapped[cut_lo:cut_hi]:
            n_lines = max(len(ls) for ls in cell_lines)
            for li in range(n_lines):
                for col_x, lines in zip(cut_anchors, cell_lines):
                    if li < len(lines):
                        _set_cell_font(pdf, lines[li], font_pt)
                        pdf.text(col_x, cursor + base + li * row_mm,
                                 lines[li])
            cursor += n_lines * row_mm
        if cut_hi < len(cuts_sorted):
            pdf.set_font("Helvetica", size=font_pt)
            pdf.text(col_item, cursor + base, "...")
            cut_truncated = True

    # Weld summary at panel bottom.
    counts: dict[str, int] = {}
    for weld in welds:
        counts[weld.label] = counts.get(weld.label, 0) + 1
    if counts:
        summary = "  ".join(f"{label}: {n}" for label, n in sorted(counts.items()))
        canvas.text((x + w / 2, y + h - 2.0), f"WELDS - {summary}",
                    size=6.0 * (bom_title_sz / 7.5))

    return bom_truncated, cut_truncated, len(pages)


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
    _set_cell_font(pdf, text, pdf.font_size_pt)   # 中文值切黑体量宽
    if pdf.get_string_width(text) <= width_mm:
        return text
    ellipsis = "..."
    room = max(0.0, width_mm - pdf.get_string_width(ellipsis))
    cut = text
    while cut and pdf.get_string_width(cut) > room:
        cut = cut[:-1]
    return cut + ellipsis if cut else ""


# 标题栏活动字段（options.title_fields）自动值跳过项：无效值（占位
# 文本——CAD 没填的属性如实留空，不印 UNDEFINED 上图）
_PROP_SKIP_VALUES = {"", "UNDEFINED", "NONE", "-"}


def _field_font(f: dict, default: float) -> float:
    """标题栏字段行级字号回退：行 font（3-20pt，图幅设置逐字段独立设置）
    → 固定默认 8.0（属性字号无全局档）。"""
    v = f.get("font")
    if isinstance(v, (int, float)) and not isinstance(v, bool) \
            and 3.0 <= float(v) <= 20.0:
        return float(v)
    return default


def _auto_field_value(doc: PcfDocument, options: "RenderOptions",
                      sheet: tuple[int, int] | None, key: str) -> str:
    """标题栏字段自动值（字段 value 留空时的兜底）：LINE/DATE/SHEET/REV/
    PROJECT/JOB/DRAWING NO. 取渲染设置口径，其它键先匹配首管线
    PIPELINE-REFERENCE 块同名字段、再落顶级行（Isogen 常把 PIPING-SPEC/
    PAINTING-SPEC 等写在 PIPELINE-REFERENCE 之前的文件级头），找不到
    返回空串。"""
    key_u = (key or "").strip().upper()
    if key_u == "LINE":
        refs = [p.reference for p in doc.pipelines[:3] if p.reference]
        line = ", ".join(refs)
        if len(doc.pipelines) > 3 and line:
            line += f" (+{len(doc.pipelines) - 3})"
        return line
    if key_u == "DATE":
        return options.date or _date.today().isoformat()
    if key_u == "SHEET":
        return f"{sheet[0]}/{sheet[1]}" if sheet is not None else ""
    if key_u == "REV":
        return options.revision or ""
    if key_u == "PROJECT":
        return options.project or ""
    if key_u == "JOB":
        return options.job or ""
    if key_u == "DRAWING NO.":
        return options.drawing_no or (Path(doc.source_path).stem
                                      if doc.source_path else "")
    pipe = doc.pipelines[0] if doc.pipelines else None
    if pipe is not None:
        for attr in pipe.header_lines:
            if (attr.key or "").strip().upper() == key_u:
                val = str(attr.value or "").strip()
                if val.upper() not in _PROP_SKIP_VALUES:
                    return val
                break
    # 顶级行（PIPELINE-REFERENCE 之前的文件级属性）：KEY VALUE 按首空格切
    for raw in doc.header_lines:
        parts = raw.split(None, 1)
        if len(parts) == 2 and parts[0].strip().upper() == key_u:
            val = parts[1].strip()
            if val.upper() not in _PROP_SKIP_VALUES:
                return val
    return ""


def _draw_title_block(canvas: _Canvas, doc: PcfDocument, options: RenderOptions,
                      x: float, y: float, w: float, h: float,
                      sheet: tuple[int, int] | None = None,
                      border: float = 6.0) -> None:
    """标题栏：未配置 title_fields 时画现行默认字段（老图无感）；配置后
    逐字段画活动字段——value 空=自动值、非空=自填覆盖，visible=False 隐
    藏；键名恒留标题栏默认槽位（两列槽，第 7 个起落页右下瀑布位），
    pos=[x,y]（相对图框左上角 mm）只移动值（值画在固定位）。

    sheet=(n, m) 时 SHEET 自动值给出 n/m（NTS 1:1 多页输出）。
    属性字号无全局档（固定默认 8.0），行级字段 font（3-20pt）逐字段
    独立设置：键/值/值行距随该字段字号缩放（保持 6.5:8 层次）。
    """
    label_pt = _TITLE_LABEL_FONT
    line_gap = 3.4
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

    # Split the width right of the logo between the two field columns and the
    # optional REQUIREMENTS list column.
    n_lists = 1 if options.requirements else 0
    avail_w = w - logo_w - 4
    fields_frac = {0: 1.0, 1: 0.64}[n_lists]
    col_w = avail_w * fields_frac / 2

    if not options.title_fields:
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
        for n, (label, value) in enumerate(fields):
            col = n % 2
            row = n // 2
            fx = fields_x + col * col_w
            fy = y + 4 + row * (h - 6) / n_field_rows
            pdf.set_font("Helvetica", size=label_pt)
            pdf.text(fx, fy, label)
            pdf.set_font("Helvetica", size=_SHEET_FONT)
            pdf.text(fx, fy + line_gap, _fit_text(pdf, str(value), col_w - 4))
    else:
        entries: list[tuple[str, str, float | None, float | None]] = []
        for f in options.title_fields:
            if not isinstance(f, dict) or not f.get("visible", True):
                continue
            key = str(f.get("key") or "").strip()
            if not key:
                continue
            val = (str(f.get("value") or "").strip()
                   or _auto_field_value(doc, options, sheet, key))
            vx = vy = None
            pos = f.get("pos")
            if isinstance(pos, (list, tuple)) and len(pos) == 2:
                try:
                    vx, vy = border + float(pos[0]), border + float(pos[1])
                except (TypeError, ValueError):
                    vx = vy = None
            entries.append((key, val, vx, vy, _field_font(f, _SHEET_FONT)))
        n_rows = max(1, math.ceil(len(entries) / 2))
        cap_rows = max(1, int((h - 6.0) / 2.6))  # 标题栏最多容纳行数
        n_used = min(n_rows, cap_rows)
        page_w = x + w + border
        page_h = y + h + border
        for i, (key, val, vx, vy, fpt) in enumerate(entries):
            r, c = divmod(i, 2)
            if r < n_used:
                fx = fields_x + c * col_w
                fy = y + 4 + r * (h - 6.0) / n_used
            else:                       # 标题栏挤不下：页右下竖排瀑布位
                seq = i - n_used * 2
                fx = page_w - 6.0 - 70.0
                fy = page_h - 6.0 - h - 6.0 - seq * line_gap
            # 键名恒留标题栏槽位；pos 只移动值（键名不随值挪出图框）。
            # 行级字号（字段独立设置）：键/值/值行距随该字段字号缩放
            # （保持 6.5:8 层次），槽位几何按固定默认字号（布局稳定）
            pdf.set_font("Helvetica", size=_TITLE_LABEL_FONT * (fpt / _SHEET_FONT))
            pdf.text(fx, fy, key)
            pdf.set_font("Helvetica", size=fpt)
            if vx is not None:
                if val:
                    pdf.text(vx, vy, _fit_text(pdf, val, col_w - 4))
            elif val:
                pdf.text(fx, fy + 3.4 * (fpt / _SHEET_FONT),
                         _fit_text(pdf, val, col_w - 4))

    # REQUIREMENTS / quality notes column on the right end.
    list_x = fields_x + 2 * col_w + 4
    if options.requirements:
        _draw_title_list(pdf, list_x, y, h, "REQUIREMENTS", options.requirements)

    if options.not_to_scale:
        canvas.text((x + w - 18, y + h - 2.0), "NOT TO SCALE", size=5.5)


def _draw_title_list(pdf, x: float, y: float, h: float, heading: str,
                     lines: list[str]) -> None:
    """One headed list column in the title block (requirements)."""
    pdf.line(x - 2, y, x - 2, y + h)
    pdf.set_font("Helvetica", size=5.0)
    pdf.text(x, y + 4, heading)
    pdf.set_font("Helvetica", size=5.2)
    for n, line in enumerate(lines[:6]):
        pdf.text(x, y + 7.5 + n * 3.0, str(line)[:60])


def _draw_title_fields_only(canvas, doc, options, page_w: float,
                            page_h: float, sheet: tuple[int, int] | None,
                            border: float = 6.0) -> None:
    """外部 DXF 图框模式：只画活动字段，线框由 DXF 实体提供。

    **只画值不画键名**（DXF 标题栏格子自带标签）：无 pos 的值在页底 border
    内沿一行流式排布（超宽换行）；pos=[x,y]（页左上角 (border,border) 偏移）
    的值画在固定位。

    行级字段 font 独立字号；页底流式换行行距固定 4.5mm。
    """
    if not options.title_fields:
        return
    line_h = 4.5
    pdf = canvas.pdf
    entries: list[tuple[int, str, str, float | None, float | None, float]] = []
    for idx, f in enumerate(options.title_fields):
        if not isinstance(f, dict) or not f.get("visible", True):
            continue
        key = str(f.get("key") or "").strip()
        if not key:
            continue
        val = (str(f.get("value") or "").strip()
               or _auto_field_value(doc, options, sheet, key))
        vx = vy = None
        pos = f.get("pos")
        if isinstance(pos, (list, tuple)) and len(pos) == 2:
            try:
                vx, vy = border + float(pos[0]), border + float(pos[1])
            except (TypeError, ValueError):
                vx = vy = None
        entries.append((idx, key, val, vx, vy, _field_font(f, _SHEET_FONT)))
    x = border + 2.0
    y = page_h - border - 2.0
    anchors: list[tuple[str, float, float, int]] = []
    extents: list[tuple[int, float, float, float]] = []
    for idx, key, val, vx, vy, fpt in entries:
        pdf.set_font("Helvetica", size=fpt)
        if vx is not None:
            # 已拖位字段：只在落点画值（DXF 标题栏格子自带键名标签）
            txt = _fit_text(pdf, val, 70.0) if val else ""
            if txt:
                pdf.text(vx, vy, txt)
            w = pdf.get_string_width(txt) if txt else 0.0
            anchors.append((key, vx, vy, idx))
            extents.append((idx, vx, vx + w, vy))
            continue
        # 未拖位字段：值在页底流式一行（无键名），场景模式把锚点/值宽回传
        # 给布局编辑，_layout_rects 的拖拽热区才与图上逐毫米对齐
        disp = _fit_text(pdf, val, 60.0) if val else ""
        if disp:
            pdf.text(x, y, disp)
        w = pdf.get_string_width(disp) if disp else 0.0
        anchors.append((key, x, y, idx))
        extents.append((idx, x, x + w, y))
        x += w + 10.0
        if x > page_w - border - 30.0:
            x = border + 2.0
            y += line_h
    scene = getattr(pdf, "scene", None)
    if scene is not None:
        prev = getattr(scene, "title_field_anchors", None) or []
        scene.title_field_anchors = prev + anchors
        prev_e = getattr(scene, "title_field_extents", None) or []
        scene.title_field_extents = prev_e + extents

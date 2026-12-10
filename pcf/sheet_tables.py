"""Sheet furniture: BOM/cut-table panels, notes, stamps, title block.

Split out of render.py: everything drawn outside the piping picture --
the material-list and cut-table panels (with page capacity, column-ratio
anchors and item ordering), the numbered NOTES block, the NTS stamp, the
overflow warning, the border, the north arrow and the DRAWING PROPERTIES
title block. Panel drawing receives the canvas from the caller; the BOM
aggregation helpers (``_bom_class``/``_bom_key``/``_bom_row_key``/
``_build_bom``) also serve render.py's callout and measure paths.
"""

from __future__ import annotations

import math
from datetime import date as _date
from pathlib import Path
from typing import TYPE_CHECKING

from .cutlist import CutPiece, bend_arc_len
from .dimensions_draw import _draw_arrowhead
from .draw_geom import Vec2, _v2_norm, _v2_scale, _v2_sub
from .model import Component, PcfDocument
from .skeys import (classify, is_annotation_symbol, is_weld_coupling,
                    looks_like_flange)
from .units import (coord_to_inch_factor, format_bore, format_feet_inches,
                    format_mm, is_metric_units)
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


def _bom_row_key(comp: Component, materials: dict[str, str],
                 pipe_codes: set[str] | None = None) -> tuple | None:
    """该组件是否进 BOM；进则返回行 key，不进返回 None。

    与 _build_bom 同一过滤（单一来源），分页装箱也用它估每页行数。
    pipe_codes：本文档作管道计的 ITEM-CODE 集——弯制整管的弯段记录
    （ELBOW 类、料号属管材）按 PIPE 重分类并入管材行。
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
    return _bom_key(comp, cls)


def _build_bom(doc: PcfDocument, comps: list[tuple[Component, str]]) -> dict:
    """Aggregate the material list: one row per (_bom_key, code, description).

    Bent-pipe elbow records fold into the matching pipe row; row order is
    document order (balloons number rows 1..N, see _bom_row_key for the
    full admission rules).
    """
    inch_factor = coord_to_inch_factor(doc.units_coords)
    materials = doc.materials_descriptions()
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
        if _bom_row_key(comp, materials, pipe_codes) is None:
            continue
        key = _bom_key(comp, cls)
        row = rows.get(key)
        if row is None:
            bore = comp.bore
            nps = format_bore(bore, doc.units_bore) if bore else ""
            description = comp.description or materials.get(comp.item_code or "", "") \
                or comp.type
            row = rows[key] = {
                # 气球/BOM 项号固定用行顺序号（Isogen 惯例），料号存入 code 列
                "order": order, "item": str(order + 1), "code": comp.item_code or "",
                "description": description, "nps": nps, "class": cls,
                "qty": 0, "length_in": 0.0, "weight": 0.0,
                "_callout_ids": set(), "_ucis": set(),
            }
            order += 1
        if not merged_bend:
            row["qty"] += 1  # 弯段是整管的弧段不是独立件：不增数量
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


def _draw_north_arrow(canvas: _Canvas, proj: Projector, at: Vec2) -> None:
    """North arrow: shaft along the projected north, "N" beyond the tip."""
    angle = math.radians(proj.north_arrow_angle())
    tip = (at[0] + 6.0 * math.cos(angle), at[1] - 6.0 * math.sin(angle))
    canvas.line(at, tip, width=0.4)
    direction = _v2_norm(_v2_sub(tip, at))
    _draw_arrowhead(canvas, tip, _v2_scale(direction, -1.0))
    canvas.text((tip[0] + direction[0] * 3, tip[1] + direction[1] * 3 + 1.0), "N", size=8.0)


# BOM 面板几何（与 _draw_bom_panel 内的魔数一一对应，装箱容量估算共用）
_BOM_ROW_MM = 3.0        # BOM/切割表行高
_BOM_HEAD_MM = 9.4       # 面板头(cursor=y+4,+2.0)+表头(+3.4)
_BOM_TAIL_MM = 8.0       # 无切割表时行区底部保留
_CUT_HEAD_MM = 10.2      # CUT LIST 标题(+3.0+4.0)+表头(+3.2)
_CUT_TAIL_MM = 12.0      # 切割表行区底部保留（含 WELDS 摘要）
_CUT_BAND_MM = 30.0      # 带切割表时 BOM 行区的底部总预留（旧版魔数 30）


def _bom_capacity(region_h: float, show_cut_table: bool) -> int:
    """单页 BOM 行容量估算（分页装箱约束，取整保守）。"""
    head = _BOM_HEAD_MM + (_CUT_HEAD_MM if show_cut_table else 0.0)
    tail = _CUT_TAIL_MM if show_cut_table else _BOM_TAIL_MM
    return max(4, int((region_h - head - tail) / _BOM_ROW_MM))


def _bom_panel_pages(n_rows: int, n_cuts: int, h: float,
                     show_cut_table: bool) -> list[tuple[int, int, int, int]]:
    """BOM 面板行分片的唯一权威：材料表满自动续页的预判与绘制共用。

    返回 [(bom_lo, bom_hi, cut_lo, cut_hi), ...]——第 0 片对应主图页面板，
    其后每片对应一张"材料表续"页（同面板几何，从上片截断处继续）。
    精确模拟旧版逐行绘制的 cursor 判定（含截断时 "..." 占 3mm 挤压后续
    切割行空间的效果），保证分片边界与实际绘制完全一致。
    """
    tail = _CUT_BAND_MM if show_cut_table else _BOM_TAIL_MM
    pages: list[tuple[int, int, int, int]] = []
    bom_lo = cut_lo = 0
    for _ in range(10000):
        slots_bom = max(0, int((h - _BOM_HEAD_MM - tail) // _BOM_ROW_MM) + 1)
        bom_hi = min(bom_lo + slots_bom, n_rows)
        bom_trunc = bom_hi < n_rows
        cursor = _BOM_HEAD_MM + _BOM_ROW_MM * (bom_hi - bom_lo)
        if bom_trunc:
            cursor += _BOM_ROW_MM       # "..." 占位，挤压后续切割行空间
        cut_hi = cut_lo
        if show_cut_table and n_cuts:
            slots_cut = int((h - _CUT_TAIL_MM - cursor - _CUT_HEAD_MM)
                            // _BOM_ROW_MM) + 1
            cut_hi = min(cut_lo + max(0, slots_cut), n_cuts)
        if (n_rows or n_cuts) and bom_hi == bom_lo and cut_hi == cut_lo:
            # 病态小面板（一行都装不下）防死循环：该片强制各含 1 行不丢行；
            # 正常面板 BOM 满页挤压切割行 0 行属真实语义，不受影响
            bom_hi = bom_lo + 1
            if cut_lo < n_cuts:
                cut_hi = cut_lo + 1
        pages.append((bom_lo, bom_hi, cut_lo, cut_hi))
        if bom_hi >= n_rows and cut_hi >= n_cuts:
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
                    part: int = 0) -> tuple[bool, bool]:
    """Draw the BOM/cut-list panel; return (bom_truncated, cut_truncated).

    ``part`` selects which slice of ``_bom_panel_pages`` to draw: 0 = the
    on-drawing panel, >=1 = a "material list continued" page that resumes
    from the previous slice's truncation point.
    """
    bom_truncated = False
    cut_truncated = False
    pdf = canvas.pdf
    pdf.set_line_width(0.3)
    pdf.line(x, y, x, y + h)

    cursor = y + 4
    metric_qty = is_metric_units(doc.units_coords)
    canvas.text((x + w / 2, cursor), "BILL OF MATERIALS", size=7.5)
    cursor += 2.0

    if bom_ratios and len(bom_ratios) == 4:
        col_item, col_desc, col_nps, col_qty = _ratio_anchors(x, w, bom_ratios)
    else:
        col_item = x + 1.5
        col_desc = x + 9
        col_nps = x + w - 22
        col_qty = x + w - 9

    pdf.set_font("Helvetica", size=5.5)
    pdf.text(col_item, cursor + 2.4, "PC")
    pdf.text(col_desc, cursor + 2.4, "DESCRIPTION")
    pdf.text(col_nps, cursor + 2.4, "NPS")
    pdf.text(col_qty, cursor + 2.4, "QTY")
    cursor += 3.4
    pdf.line(x, cursor, x + w, cursor)

    rows = sorted(bom_rows.values(), key=lambda r: _item_sort_key(r["item"]))
    cuts_sorted = sorted(cut_pieces, key=lambda p: -p.cut_length)
    bom_lo, bom_hi, cut_lo, cut_hi = _bom_panel_pages(
        len(rows), len(cuts_sorted), h, show_cut_table)[part]
    max_desc_chars = max(int((col_nps - col_desc) / 1.55), 8)
    for row in rows[bom_lo:bom_hi]:
        if row["class"] == "PIPE":
            qty = (format_mm(row["length_in"] * 25.4) if metric_qty
                   else format_feet_inches(row["length_in"]))
        else:
            qty = str(row["qty"])
        # 图面 BOM：描述前带料号（项号列已是顺序号）
        desc = row["description"]
        if row["code"]:
            desc = f"{row['code']}  {desc}"
        desc = desc[:max_desc_chars]
        pdf.set_font("Helvetica", size=5.5)
        pdf.text(col_item, cursor + 2.6, str(row["item"]))
        pdf.text(col_desc, cursor + 2.6, desc)
        pdf.text(col_nps, cursor + 2.6, row["nps"])
        pdf.text(col_qty, cursor + 2.6, qty)
        cursor += 3.0
    if bom_hi < len(rows):
        pdf.set_font("Helvetica", size=5.5)
        pdf.text(col_item, cursor + 2.6, "...")
        bom_truncated = True

    if show_cut_table and cut_pieces:
        # 切管表 3 列独立锚点组（默认沿用 BOM 前三列锚，比例给定时解耦）
        if cut_ratios and len(cut_ratios) == 3:
            cut_item, cut_nps, cut_len = _ratio_anchors(x, w, cut_ratios)
        else:
            cut_item, cut_nps, cut_len = col_item, col_desc, col_nps
        cursor += 3.0
        canvas.text((x + w / 2, cursor + 2), "CUT LIST", size=7.0)
        cursor += 4.0
        pdf.set_font("Helvetica", size=5.5)
        pdf.text(cut_item, cursor + 2.4, "CUT")
        pdf.text(cut_nps, cursor + 2.4, "NPS")
        pdf.text(cut_len, cursor + 2.4, "LENGTH")
        cursor += 3.2
        pdf.line(x, cursor, x + w, cursor)
        for piece in cuts_sorted[cut_lo:cut_hi]:
            pdf.text(cut_item, cursor + 2.6, piece.label)
            pdf.text(cut_nps, cursor + 2.6, piece.nps)
            pdf.text(cut_len, cursor + 2.6, piece.cut_length_text(doc.units_coords))
            cursor += 3.0
        if cut_hi < len(cuts_sorted):
            pdf.set_font("Helvetica", size=5.5)
            pdf.text(col_item, cursor + 2.6, "...")
            cut_truncated = True

    # Weld summary at panel bottom.
    counts: dict[str, int] = {}
    for weld in welds:
        counts[weld.label] = counts.get(weld.label, 0) + 1
    if counts:
        summary = "  ".join(f"{label}: {n}" for label, n in sorted(counts.items()))
        canvas.text((x + w / 2, y + h - 2.0), f"WELDS - {summary}", size=6.0)

    return bom_truncated, cut_truncated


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
    if pdf.get_string_width(text) <= width_mm:
        return text
    ellipsis = "..."
    room = max(0.0, width_mm - pdf.get_string_width(ellipsis))
    cut = text
    while cut and pdf.get_string_width(cut) > room:
        cut = cut[:-1]
    return cut + ellipsis if cut else ""


def _draw_title_block(canvas: _Canvas, doc: PcfDocument, options: RenderOptions,
                      x: float, y: float, w: float, h: float,
                      sheet: tuple[int, int] | None = None) -> None:
    """sheet=(n, m) 时追加 SHEET n/m 字段（NTS 1:1 多页输出），字段网格
    按实际字段数自动分行。"""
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
    # Split the width right of the logo between the two field columns and the
    # optional DRAWING PROPERTIES / REQUIREMENTS list columns.
    avail_w = w - logo_w - 4
    n_lists = (1 if options.properties else 0) + (1 if options.requirements else 0)
    fields_frac = {0: 1.0, 1: 0.64, 2: 0.5}[n_lists]
    col_w = avail_w * fields_frac / 2
    list_w = (avail_w * (1 - fields_frac) / n_lists) if n_lists else 0.0
    for n, (label, value) in enumerate(fields):
        col = n % 2
        row = n // 2
        fx = fields_x + col * col_w
        fy = y + 4 + row * (h - 6) / n_field_rows
        pdf.set_font("Helvetica", size=_TITLE_LABEL_FONT)
        pdf.text(fx, fy, label)
        pdf.set_font("Helvetica", size=_SHEET_FONT)
        pdf.text(fx, fy + 3.4, _fit_text(pdf, str(value), col_w - 4))

    # Drawing properties and requirements / quality notes on the right end.
    list_x = fields_x + 2 * col_w + 4
    if options.properties:
        _draw_title_list(pdf, list_x, y, h, "DRAWING PROPERTIES",
                         [f"{k}: {v}" for k, v in options.properties.items()])
        list_x += list_w
    if options.requirements:
        _draw_title_list(pdf, list_x, y, h, "REQUIREMENTS", options.requirements)

    if options.not_to_scale:
        canvas.text((x + w - 18, y + h - 2.0), "NOT TO SCALE", size=5.5)


def _draw_title_list(pdf, x: float, y: float, h: float, heading: str,
                     lines: list[str]) -> None:
    """One headed list column in the title block (properties, requirements)."""
    pdf.line(x - 2, y, x - 2, y + h)
    pdf.set_font("Helvetica", size=5.0)
    pdf.text(x, y + 4, heading)
    pdf.set_font("Helvetica", size=5.2)
    for n, line in enumerate(lines[:6]):
        pdf.text(x, y + 7.5 + n * 3.0, str(line)[:60])

"""Rules-based single-line isometric PDF rendering with weld capture.

True isometric projection after north-axis/quadrant orientation, with
picture-only departures: not-to-scale warp, plan shear tilting flat
45-degree runs off vertical (RenderOptions.skew_deg / set_skew), and chain
layout in schematic mode. Welds draw as dots -- numbered balloons live in
the weld-tracking overlay -- with page positions captured in the same pass.
Callouts are one style for everything; continuation callouts mark every
declared sheet exit (see continuations.py); dimension lines and their text
lie on isometric planes (see _plan_dim_geometry()).
"""

from __future__ import annotations

import math
import os
import re
from contextlib import contextmanager, nullcontext
from dataclasses import dataclass, field, replace
from pathlib import Path

from . import geometry
from .continuations import Continuation, reference_names
from .cutlist import CutPiece, bend_arc_len, build_cutlist
from .dims import (DEFAULT_OFFSET_MM, Dimension, flange_face,
                   infer_dimensions, load_sidecar, merge_with_sidecar)
from .model import Component, PcfDocument, Point
from .sheetpack import (PagePlan, SheetInfo,
                        collapse_pairs as _collapse_pairs,
                        plan as _plan_sheets)
from .skeys import (classify, connection_from_skey, is_annotation_symbol,
                    is_slip_on_flange, is_weld_coupling, looks_like_flange,
                    mirror_from_skey, reducer_is_eccentric, type_from_skey,
                    valve_subtype)
from .splitmerge import split_pages
from .units import (coord_to_inch_factor, format_bore, format_feet_inches,
                    format_length, format_mm, is_metric_units)
from .welds import (GAP_COUPLING_MAX_INCHES, Weld, apply_number_overrides,
                    component_spools, derive_welds, weld_key,
                    weld_label_from_skey)

from .dimensions_draw import (_ECC_ALIAS_MM, _axis_screen_dirs,
                              _chain_reducer_groups, _dim_chains,
                              _draw_arrowhead, _draw_dimension,
                              _draw_offset_box, _span_axes, is_slope_pipe)
from .chain_layout import (_RIDER_EDGE, _RIDER_EXTRA, _WELD_GAP_BREAK_MM,
                           _SCHEMATIC_LEG_MM, _centre_off_line,
                           _chain_layout, _natural_run_length)
from .sheet_tables import (_bom_avg_row_height, _bom_capacity, _bom_class,
                           _bom_key, _bom_row_key,
                           _build_bom, _draw_bom_panel,
                           _draw_border, _draw_frame_divider, _draw_north_arrow,
                           _draw_notes, _draw_nts_stamp,
                           _draw_overflow_warning,
                           _draw_title_block, _draw_title_fields_only,
                           _item_sort_key)
from .symbols_draw import (Callout, _CALLOUT_CLEARANCE_MM, _FLANGE_BANDS,
                           _FLANGE_BAND_CACHE, _FLANGE_WELDS, _MSG_FONT,
                           _NONPIPE_PAGE_PTS, _PIPE_RUNS_CACHE, _SWF_MARKED,
                           _across_v, _bore_tag_text,
                           _continuation_eccentric_offsets,
                           _coordinate_lines, _coordinate_text,
                           _draw_bore_tag, _draw_callouts,
                           _draw_component, _draw_equipment_connections,
                           _draw_gasket_mate_blocks, _draw_instrument_tag,
                           _draw_spool_annotations, _draw_slope_tags,
                           _draw_spec_break_marks, _draw_spec_breaks,
                           _draw_swf_block, _draw_symbol_2pt,
                           _draw_weld_symbol, _eccentric_offset_pairs,
                           _eccentric_small_side_offsets,
                           _fitting_symbol_targets, _flange_faces,
                           _olet_branch_connected,
                           _olet_header_points, _reducer_runs,
                           _stub_anchor_component, _symbol_face_offsets)
from .projector import (Projector, _apply_view_skew, _build_nts_warp,
                        _NTS_ITERATIONS,
                        _NTS_TINY_INCHES, _orient_plan, _skew_rigid_spans,
                        _skew_segments, _straight_runs, _branch_leg_points)
from .draw_geom import (Vec2, Vec3, _boxes_overlap, _box_edge_toward,
                        _cap_height_mm, _seg_hits_box, _seg_hits_obb,
                        _text_aabb, _v2_add, _v2_len, _v2_mid,
                        _v2_norm, _v2_perp, _v2_scale, _v2_sub)

_PAPERS = {
    "tabloid": (431.8, 279.4),   # 11x17 - the industry standard iso sheet
    "a3": (420.0, 297.0),
    "letter": (279.4, 215.9),
    "a4": (297.0, 210.0),
    "a1": (841.0, 594.0),        # 合并总图固定幅面（横向）
}

# 自定义幅面键（GUI 图幅设置弹窗添加）：custom-宽x高，尺寸自带在键里，
# 渲染端无需额外传参——出图/预览/NTS 分页三条路径都过 paper_size()
_CUSTOM_PAPER_RE = re.compile(r"custom-(\d+(?:\.\d+)?)x(\d+(?:\.\d+)?)")


def paper_size(paper: str) -> tuple[float, float]:
    """幅面键 → (宽, 高) mm：内置表查不到时尝试 custom-WxH 自定义键
    （尺寸限 80..3000mm，出界按非法处理回退 tabloid）"""
    key = str(paper).strip().lower()
    m = _CUSTOM_PAPER_RE.fullmatch(key)
    if m:
        w, h = float(m.group(1)), float(m.group(2))
        if 80.0 <= w <= 3000.0 and 80.0 <= h <= 3000.0:
            return (w, h)
    return _PAPERS.get(key, _PAPERS["tabloid"])


@dataclass
class RenderOptions:
    """Every knob controlling one rendering pass (sheet, layout, tables)."""

    # 11x17 (tabloid/ledger) is the construction-industry standard iso sheet.
    paper: str = "tabloid"
    north_axis: str = "Y"            # Y | X | Y-decreasing | X-decreasing
    # ISOGEN 默认视角：北向标指向图面左上（西偏北 30°）——对照实测
    # 2105 参考图（Y/SE 组合：+Y→210°左上、+X→330°右上、EL→竖直）
    quadrant: str = "SE"             # NE | NW | SW | SE
    logo_path: str | None = None
    company_lines: list[str] = field(default_factory=list)
    project: str = ""
    job: str = ""
    drawing_no: str = ""
    revision: str = "0"
    date: str = ""
    requirements: list[str] = field(default_factory=list)
    # Numbered NOTES block on the drawing face, e.g. ["PWHT REQUIRED",
    # "CRITICAL CHECK VALVE INSPECTION REQUIRED"].
    notes: list[str] = field(default_factory=list)
    show_dimensions: bool = True
    # 焊点圆点/编号绘制开关（derive_welds 与 RenderResult.welds 数据不受
    # 影响）。合并总图只看走向/接图关系，关掉后图面不出焊点。
    show_welds: bool = True
    # 合并总图管线配色：{管线号: (r,g,b)}。设置后每条管线的管线/元件按线
    # 着色（接图块/图框等公共件保持黑色），原材料表栏位改画管线图例——
    # PDF 出带框面板，预览画同栏位的无框图例（版面与 PDF 一致）。
    pipeline_colors: dict[str, tuple[int, int, int]] | None = None
    # Page length (mm) of the bar drawn across a flange's gasket face; 按比例
    # 图按孔径拟合，此值仅在缺孔径时兜底。
    flange_bar_mm: float = 3.8
    show_bom: bool = True
    show_cut_table: bool = True
    # 材料表/切管表列宽比例（GUI 分区条拖出）：各列占比、和≈1，None=默认布局。
    # 面板宽随纸型变化，比例制跨纸型稳定且天然满足列宽总和=总宽。
    bom_col_ratios: list[float] | None = None
    cut_col_ratios: list[float] | None = None
    detect_ffw: bool = False
    dims_sidecar: str | None = None  # read overrides from here when set
    # Callout crowding: 1.0 default, 1.35 spread, 0.74 pack; clamped [0.4, 3.0]. Only
    # leadered material callouts move; weld dots and pipe labels are fixed to geometry.
    balloon_spread: float = 1.0
    # Balloon every instance of a material item so a fitter can identify each
    # fitting; False = one balloon per BOM row (quieter, fittings unidentified).
    balloon_every_instance: bool = True
    # Schematic drawing: runs compress/stretch so spans land in [nts_min_mm, nts_max_mm],
    # sheet stamped NOT TO SCALE. Warps ONLY the picture; lengths/BOM/dimension text stay true.
    not_to_scale: bool = True
    nts_min_mm: float = 8.0
    nts_max_mm: float = 70.0
    # Visual skew (degrees): tilts flat 45/135/225/315-degree runs off vertical (they would
    # project dead vertical like a riser). Only when such a run exists; picture-only. 0 disables.
    skew_deg: float = 10.0
    # Hybrid mode: grouping attribute naming the spools (e.g. SPOOL-IDENTIFIER). Spool regions
    # get labels; welds joining two spools become field welds ("F.W." tag, "Field Weld" CSV note).
    spool_key: str | None = None
    # 管线清单实时预览：只画图面内容（管线/符号/焊点/尺寸/注释/北向标/
    # NTS 戳），不出图框、标题栏、BOM/切割表等"图纸家具"。
    preview: bool = False
    # Sheet exits: one entry per END-CONNECTION-PIPELINE (point = CO-ORDS, name = reference),
    # built by continuations.build_continuation_map() over the rendered document set.
    continuations: list[Continuation] = field(default_factory=list)
    # 图名 → PcfDocument（批量渲染传入）：分图幻影件需邻图文档画断点对侧虚线幻影；
    # 单图渲染为空时幻影退化为只画接续标记。
    neighbour_docs: dict[str, PcfDocument] | None = None
    # 预览点击改号的编号覆盖表：{weld_key: 编号}，允许重复号，只动覆盖点；
    # 编号不落库（无 sidecar），GUI 经 render_preview_scene 传入。
    weld_number_overrides: dict[str, int] | None = None
    # 建模预览开放端口标记：[(世界坐标 mm, 标签, 是否活动点)]。活动点=
    # 当前放置目标（橙菱形+心点，下一零件落位指示）；其余开放端灰细菱
    # 形（与圆形焊点区分）。scene tags "openend"，GUI 预览点选弹动作菜
    # 单（继续画管/挂管口/挂接图线）。仅 builder 预览路径传入，出图不受
    # 影响。
    open_marks: list | None = None
    # 建模预览螺栓组标记：图面画字母 B 指示自动落库螺栓的位置（第一片
    # 法兰出端）。仅 builder 预览路径开启；出图 PDF 不画（BOLT 记录零
    # 绘制是既有定稿）。scene tags "boltmark"。
    bolt_marks: bool = False
    # ---- 图框布局设置（GUI「图幅设置」）：固定 mm 定位，None/默认 = 现行默认布局 ----
    # 材料表+切管表共框面板 (x, y, w, h)，页 mm；None=默认右侧栏。换纸型
    # 时 _sheet_layout 按页宽高 clamp，不溢出。
    bom_panel_rect: tuple[float, float, float, float] | None = None
    # BOM/切管区分割线：距面板顶 mm；None=现行流式布局（切管区随 BOM
    # 游标排布）。仅 show_cut_table 时生效。
    bom_cut_divider: float | None = None
    # 图面绘图区 (x, y, w, h)，页 mm；None=自动（内框减 BOM/标题栏外扩
    # 2mm 后的最大空白矩形）。只决定内容摆放范围，不缩放内容——超出
    # 即按既有 NTS 规划切更多页。_sheet_layout 会 clamp 回页框。
    draw_region: tuple[float, float, float, float] | None = None
    # ---- 标题栏活动字段（图幅设置）：[{key, value, visible, pos}, ...] ----
    # value 空=自动值（_auto_field_value）；非空=自填覆盖。visible=False 隐
    # 藏该字段；pos=[x,y] 相对图框左上角 mm（可拖到图面任意位置），None=
    # 标题栏默认槽位。None（未配置）=现行默认字段全画（老图无感）。
    title_fields: list | None = None
    # 外部 DXF 图框实体（当前幅面，read_frame 归一化输出）：非空时替代
    # 程序默认边框+标题栏线框，活动字段改走 _draw_title_fields_only。
    frame_entities: list | None = None
    # 材料表/切管表正文字号 pt（图幅设置，默认 5.5）：行高、表头/尾部
    # 保留、容量预算随字号等比缩放——改字号即重算翻页（续页张数）
    bom_font_pt: float = 5.5
    # 材料表标题独立档（三档拆分，图幅设置）：None=固定默认 7.5
    # （WELDS 脚注 6.0×(BOM标题/7.5) 同档），不随正文档缩放
    bom_title_font_pt: float | None = None
    # 切管表标题独立档：None=固定默认 7.0
    cut_title_font_pt: float | None = None


@dataclass
class WeldPosition:
    """One weld: page anchor, identity and neighbours for CSV/tracking."""

    number: int
    label: str
    joint: str | None
    nps: str
    x_mm: float          # weld dot, page mm (top-left origin) -- the anchor
    y_mm: float          # the weld-tracking overlay places its own balloon
    world_x: float
    world_y: float
    world_z: float
    pipeline: str
    description: str | None
    neighbors: str
    uci: str = ""        # UNIQUE-COMPONENT-IDENTIFIER of the weld record
    spool: str = ""      # spool value ("SP-1"; "SP-1 / SP-2" at a boundary)
    notes: str = ""      # "Field Weld" for inter-spool joints (hybrid mode)
    sheet: str = ""      # 分页页号（"p1"；单页输出为空）


@dataclass
class BomLine:
    """One material-list row aggregated per component kind + size."""

    item: str
    description: str
    nps: str
    cls: str             # component class (PIPE, VALVE, FLANGE, ...)
    qty: int
    length_in: float     # total length for PIPE rows (inches); 0 otherwise
    weight: float
    ucis: str = ""       # ";"-joined UNIQUE-COMPONENT-IDENTIFIERs in the row
    code: str = ""       # original ITEM-CODE (balloon uses sequential item no.)
    sheet: str = ""      # 分页页号（"p1"；单页输出为空）


@dataclass
class RenderResult:
    """What render_pdf hands back: the PDF plus per-sheet data for export."""

    pdf_path: Path
    page_width_mm: float
    page_height_mm: float
    welds: list[WeldPosition]
    dimensions: list[Dimension]
    cut_pieces: list[CutPiece]
    bom: list[BomLine] = field(default_factory=list)
    callouts: list[Callout] = field(default_factory=list)
    continuations: list[Continuation] = field(default_factory=list)
    bom_truncated: bool = False
    cut_truncated: bool = False
    warnings: list[str] = field(default_factory=list)
    pages: int = 1       # NTS 1:1 自动分页后的页数（单页恒 1）


# ---------------------------------------------------------------------------
# 2D helpers


class _FpdfBackend:
    """fpdf2 直通后端：全部调用原样转发给 FPDF 实例。"""

    def __init__(self, pdf):
        self._pdf = pdf

    def __getattr__(self, name):        # set_line_width/line/text/...
        return getattr(self._pdf, name)

    @contextmanager
    def tags(self, *tags_):
        """语义标签只属于矢量场景；PDF 出图时原样忽略。"""
        yield


# 字宽度量单例：布局决策（尺寸文字放线内/外、标签盒宽、_fit_text）依赖
# get_string_width，预览回放必须与 PDF 同一套 Helvetica 度量才能保证同版式。
# fpdf2 导入推迟到首次使用。
_metrics_fpdf = None

# ---------------------------------------------------------------------------
# CJK 文本通道：PCF（GBK 导出）的 MESSAGE/描述可含中文，内置 Helvetica 只
# 覆盖 cp1252，此前降级为 '?' 上图（PL-18008 "装 桶" 显示 ？? 实锤）。
# 需要时惰性嵌入 Windows 系统黑体（simhei.ttf 单 TTF 最稳，fpdf2 按用到的
# 字形子集嵌入）；纯西文保持 Helvetica——版式/度量零影响。字体缺失时回退
# 原 cp1252 降级（？保底），出图不中断。
_CJK_FAMILY = "CJK"
_cjk_font_path_cache: str | None | bool = False   # False=未探测


def _cjk_font_path() -> str | None:
    global _cjk_font_path_cache
    if _cjk_font_path_cache is False:
        _cjk_font_path_cache = None
        windir = Path(os.environ.get("WINDIR") or r"C:\Windows")
        for name in ("simhei.ttf", "simfang.ttf", "simkai.ttf"):
            p = windir / "Fonts" / name
            if p.is_file():
                _cjk_font_path_cache = str(p)
                break
    return _cjk_font_path_cache


def _needs_cjk(text: str) -> bool:
    """cp1252 写不出的字符（中文/希伯来等）需要 CJK 字体通道。"""
    try:
        text.encode("cp1252")
        return False
    except UnicodeEncodeError:
        return True


def _ensure_cjk(pdf) -> bool:
    """给 FPDF 实例惰性注册 CJK 字体族（幂等）。返回是否可用。"""
    if getattr(pdf, "_cjk_ready", False):
        return True
    p = _cjk_font_path()
    if p is None:
        return False
    try:
        pdf.add_font(_CJK_FAMILY, fname=p)
    except Exception:
        return False
    try:
        pdf._cjk_ready = True
    except Exception:
        pass
    return True


# DXF 图框文字按原样式还原系统字体。已知家族静态映射（提示 → Windows
# Fonts 文件名 + Tk 字体族名，族名权威）；映射外的提示按主干探测任意
# 已装字体（_font_assets，族名由 TTF name 表解析）。PDF 端 add_font
# 子集嵌入，预览端 Tk 直用族名、PIL 经 _FAMILY_PATH 反查路径；文件缺失
# 或注册失败 → 回退原链（中文黑体/西文 Helvetica，保底不缺字）。
_DXF_TTF_FILES = {
    "fangsong": "simfang.ttf", "kaiti": "simkai.ttf",
    "simsun": "simsun.ttc", "simhei": "simhei.ttf", "msyh": "msyh.ttc",
    "arial": "arial.ttf", "arialn": "arialn.ttf",
    "times": "times.ttf", "courier": "cour.ttf",
}
_DXF_TK_FAMILY = {
    "fangsong": "FangSong", "kaiti": "KaiTi", "simsun": "SimSun",
    "simhei": "SimHei", "msyh": "Microsoft YaHei",
    "arial": "Arial", "arialn": "Arial Narrow",
    "times": "Times New Roman", "courier": "Courier New",
}


def _font_dirs() -> list[str]:
    """字体安装目录：系统级 WINDIR\\Fonts + 用户级 LOCALAPPDATA（Win10
    1809 起按用户安装的字体落在后者，GDI 枚举合并两处，只扫前者会漏）。"""
    dirs = [os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")]
    local = os.environ.get("LOCALAPPDATA")
    if local:
        dirs.append(os.path.join(local, "Microsoft", "Windows", "Fonts"))
    return [d for d in dirs if os.path.isdir(d)]


def _windows_font_path(fname: str) -> str:
    """字体文件名 → 完整路径（系统级/用户级两个安装目录都探）。"""
    for d in _font_dirs():
        path = os.path.join(d, fname)
        if os.path.isfile(path):
            return path
    return ""


_REG_FONT_SUFFIXES = (" (truetype)", " (opentype)")
_REG_FONTS: dict | None = None


def _registry_fonts() -> dict:
    """注册表 HKLM+HKCU Fonts 键 → {小写字体名: 完整路径}（缓存）。

    注册表是「已安装字体」的权威清单（GDI 枚举合并两键）：键名=字体
    显示名（带 (TrueType)/(OpenType) 后缀），键值=路径——用户级与
    快捷方式安装是绝对路径、系统级是相对 WINDIR\\Fonts 的文件名。
    按文件主干探测目录猜不中的两类（文件在任意位置、文件主干≠字体
    名）只有这里查得到。"""
    global _REG_FONTS
    if _REG_FONTS is not None:
        return _REG_FONTS
    table = {}
    try:
        import winreg
    except ImportError:
        _REG_FONTS = table
        return table
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            key = winreg.OpenKey(
                root, r"Software\Microsoft\Windows NT"
                       r"\CurrentVersion\Fonts")
        except OSError:
            continue
        i = 0
        while True:
            try:
                name, val, _typ = winreg.EnumValue(key, i)
            except OSError:
                break
            i += 1
            if not isinstance(val, str) or not val:
                continue
            nm = name.strip().lower()
            for suf in _REG_FONT_SUFFIXES:
                if nm.endswith(suf):
                    nm = nm[:-len(suf)]
                    break
            path = ""
            if os.path.isabs(val) and os.path.isfile(val):
                path = val
            else:                    # 相对名或悬空绝对路径：按文件名探目录
                base = os.path.basename(val)
                for d in _font_dirs():
                    cand = os.path.join(d, base)
                    if os.path.isfile(cand):
                        path = cand
                        break
            if path:
                table.setdefault(nm, path)
        winreg.CloseKey(key)
    _REG_FONTS = table
    return table


def _register_ttf(pdf, family: str, path: str, style: str = "") -> bool:
    """给 fpdf 实例惰性注册字体文件（幂等；输出端与度量单例各注册一次）。

    幂等键含 style——同族名可并存 regular/italic 等风格文件（Arial 与
    ariali.ttf 同族 "Arial"，靠 style 区分注册互不挤掉）。"""
    ok = getattr(pdf, "_ttf_registered", None)
    if ok is None:
        try:
            pdf._ttf_registered = ok = set()
        except Exception:
            return False
    key = "%s|%s" % (family, style)
    if key in ok:
        return True
    try:
        pdf.add_font(family, style=style, fname=path)
    except Exception:
        return False
    ok.add(key)
    return True


# 提示主干 → 族名 → 字体完整路径（本进程已验证成功的产品，供预览 PIL
# 端按族名反查文件——SceneItem.font 只携带族名，路径由渲染时顺带记录）
_FAMILY_PATH = {}
_TTF_FAM_CACHE = {}


def _ttf_font_id(path: str):
    """手写解析 TTF/TTC/OTF name 表取 (族名, fpdf 风格)；零依赖。

    族名=nameID=1、风格=nameID=2（含 Italic→I、Bold→B，fpdf 用同族名
    不同 style 并存正体/斜体/粗体文件——族名冲突会让后注册的回退）。
    记录优先 Windows 平台 UTF-16BE（platform 3），回退 Unicode 平台 0、
    Mac roman latin-1；失败返回 ("", "")（该字体不可用）。"""
    hit = _TTF_FAM_CACHE.get(path)
    if hit is not None:
        return hit
    fam = sty = ""
    try:
        with open(path, "rb") as fh:
            data = fh.read()
        off = 0
        if data[:4] == b"ttcf":          # TTC 头：取第一个 face
            off = int.from_bytes(data[12:16], "big")
        num = int.from_bytes(data[off + 4:off + 6], "big")
        name_off = 0
        for i in range(num):
            rec = off + 12 + i * 16
            if data[rec:rec + 4] == b"name":
                name_off = int.from_bytes(data[rec + 8:rec + 12], "big")
                break
        if name_off:
            cnt = int.from_bytes(data[name_off + 2:name_off + 4], "big")
            soff = int.from_bytes(data[name_off + 4:name_off + 6], "big")

            def _pick(want):
                best = None              # (优先级, 原始串) 取最优记录
                for i in range(cnt):
                    r = name_off + 6 + i * 12
                    if int.from_bytes(data[r + 6:r + 8], "big") != want:
                        continue
                    pla = int.from_bytes(data[r:r + 2], "big")
                    enc = int.from_bytes(data[r + 2:r + 4], "big")
                    lang = int.from_bytes(data[r + 4:r + 6], "big")
                    ln = int.from_bytes(data[r + 8:r + 10], "big")
                    so = int.from_bytes(data[r + 10:r + 12], "big")
                    base = name_off + soff + so
                    raw = data[base:base + ln]
                    # 同 nameID 多语言并存（Cursiva/Italic…），英文优先
                    pri = 0 if (pla, enc, lang) == (3, 1, 0x409) else \
                        1 if (pla, enc) == (3, 1) else \
                        2 if pla == 3 else 3 if pla == 0 else 4
                    if best is None or pri < best[0]:
                        best = (pri, raw)
                    if best[0] == 0:
                        break
                if best is None:
                    return ""
                pri, raw = best
                return raw.decode("utf-16-be" if pri < 2 else "latin-1",
                                  "ignore").strip()[:64]

            fam = _pick(1)
            sub = _pick(2).lower()
            if "italic" in sub:
                sty = "BI" if "bold" in sub else "I"
            elif "bold" in sub:
                sty = "B"
    except Exception:
        fam = sty = ""
    _TTF_FAM_CACHE[path] = (fam, sty)
    return (fam, sty)


def _font_assets(hint: str):
    """字体提示主干 → (Tk 族名, fpdf 风格, 字体完整路径)；没有返回 None。

    ①已知家族走静态映射（族名权威，name 表解析都一致但省开销）；
    ②注册表按字体名查（权威清单，键名去 (TrueType) 后缀小写匹配——
    用户级安装/快捷方式安装/文件主干≠字体名都只有这里查得到）；
    ③按文件主干探测两个安装目录。命中后解析 TTF name 表拿族名与
    风格，没装回退原链。"""
    fname = _DXF_TTF_FILES.get(hint)
    if fname:
        path = _windows_font_path(fname)
        return (_DXF_TK_FAMILY[hint], "", path) if path else None
    path = _registry_fonts().get(hint.strip().lower())
    if not path:
        for ext in (".ttf", ".ttc", ".otf"):
            path = _windows_font_path(hint + ext)
            if path:
                break
    if path:
        fam, sty = _ttf_font_id(path)
        return (fam, sty, path) if fam else None
    return None


def _font_box_ratio(pdf) -> tuple[float, float]:
    """当前字体 (cap, desc) 比率（em=1）——DXF 图框字号补偿与 va 基线
    反推用（DXF 40 字高 = cap 大写字母高口径，AutoCAD/ezdxf 同语义）。

    TTF 注册字体读 fpdf 度量（desc.cap_height=OS/2 sCapHeight 真值、
    descent=hhea，per-1000 em）；core 字体（Helvetica 等）fpdf 不带度量
    按 AFM 717/207 兜底。场景后端无 current_font 走度量单例（其
    set_font 在 _SceneBackend.set_font 里同步设置）。"""
    fpdf = pdf if hasattr(pdf, "current_font") else _metrics()
    cap = desc = 0.0
    try:
        cf = fpdf.current_font
        d = getattr(cf, "desc", None) if cf is not None else None
        if d is not None:
            cap = float(getattr(d, "cap_height", 0) or 0) / 1000.0
            desc = abs(float(getattr(d, "descent", 0) or 0)) / 1000.0
    except Exception:
        cap = desc = 0.0
    if not (0.2 < cap < 1.1) or not (0.05 < desc < 0.6):
        cap, desc = 0.717, 0.207          # core/异常度量兜底（Helvetica AFM）
    return cap, desc


def _set_font_for(pdf, text: str, size: float, style: str = "",
                  hint: str = "") -> None:
    """按文本内容选字体：DXF 提示命中按原样式，其余中文黑体/西文 Helvetica。

    hint 为 DXF 图框文字字体提示（已装字体文件主干，或中文样式的规范
    词 fangsong/kaiti/simsun/simhei/msyh/arial/…）：`_font_assets` 命中
    （系统字体存在）则注册具名字体（PDF 子集嵌入、度量单例同步注册，
    风格 I/B/BI 按 TTF subfamily 判）并记录族名→路径供预览 PIL 反查
    ——中英文都还原（定稿 2026-12-22），任意系统已装字体通用；缺字体/
    无提示回退原链保底。场景后端没有 add_font，跳过输出端注册、只依
    赖度量单例。"""
    if hint:
        assets = _font_assets(hint)
        if assets:
            family, fstyle, path = assets
            if (not hasattr(pdf, "add_font")
                    or _register_ttf(pdf, family, path, fstyle)) \
                    and _register_ttf(_metrics(), family, path, fstyle):
                # 族名→路径供预览 PIL 反查；正体优先，斜粗只在缺正体时占位
                if fstyle:
                    _FAMILY_PATH.setdefault(family, path)
                else:
                    _FAMILY_PATH[family] = path
                pdf.set_font(family, style=fstyle, size=size)
                return
    if _needs_cjk(text) and _ensure_cjk(pdf):
        pdf.set_font(_CJK_FAMILY, style=style, size=size)
    else:
        pdf.set_font("Helvetica", style=style, size=size)


def _metrics():
    global _metrics_fpdf
    if _metrics_fpdf is None:
        from fpdf import FPDF
        _metrics_fpdf = FPDF(unit="mm")
        _metrics_fpdf.add_page()
    return _metrics_fpdf


def _metric_safe_text(text: str) -> str:
    """与 _Pdf.normalize_text 同款降级：cp1252 写不出的字符替换掉。"""
    try:
        text.encode("cp1252")
        return text
    except UnicodeEncodeError:
        return text.encode("cp1252", "replace").decode("cp1252")


def _mat_mul(a, b):
    """6 元组 PDF 矩阵复合 a·b（先作用 b 再作用 a）。"""
    a0, a1, a2, a3, a4, a5 = a
    b0, b1, b2, b3, b4, b5 = b
    return (a0 * b0 + a2 * b1,
            a1 * b0 + a3 * b1,
            a0 * b2 + a2 * b3,
            a1 * b2 + a3 * b3,
            a0 * b4 + a2 * b5 + a4,
            a1 * b4 + a3 * b5 + a5)


def _mat_apply(m, p):
    """矩阵 [a b c d e f] 作用于点：x' = a.x + c.y + e, y' = b.x + d.y + f."""
    x, y = p
    return (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])


@dataclass
class SceneItem:
    """矢量场景图元：坐标为页 mm（左上原点），绘制状态全部随项自带。

    ``matrix`` 是收集时的完整 CTM（已含 transform(...about x,y) 的平移
    合成）；回放端把图元局部坐标经它映射即可，无需理解状态机。
    """

    kind: str                                  # line|rect|ellipse|polygon|text
    pts: tuple[Vec2, ...] = ()                 # line(2 点)/polygon/text 锚点
    box: tuple[float, float, float, float] | None = None  # rect/ellipse: x,y,w,h
    text: str = ""                             # 文字内容
    size: float = 0.0                          # 字号 pt
    matrix: tuple[float, float, float, float, float, float] | None = None
    color: tuple[int, int, int] = (0, 0, 0)    # 描边/文字颜色
    fill: tuple[int, int, int] | None = None   # 填充色；None=不填充
    stroke: bool = True                        # fpdf style 含 D 才描边；纯 F 填充无边
    width: float = 0.4                         # 线宽 mm
    dash: float | None = None                  # 虚线周期 mm；None=实线
    bold: bool = False                         # 文字加粗（回放端字体权重）
    widths: tuple[float, ...] = ()             # 逐字符字宽 mm（斜切文字排布用）
    tags: tuple = ()                           # 语义标签 ("weld", 3) 等
    font: str = ""                             # DXF 具名字体（Tk 族名，""=默认）
    wf: float = 1.0                            # DXF 41 宽度因子（水平字符缩放）


@dataclass
class SceneModel:
    """一页图纸的矢量场景：渲染后台线程产出，GUI 主线程回放。

    ``pages``：NTS 多页时为全部页的场景列表（pages[0] 是 self），单页
    None——GUI 预览按页翻看（所见即 PDF 逐页）。
    """

    page_w_mm: float
    page_h_mm: float
    items: list[SceneItem] = field(default_factory=list)
    ink_bbox_mm: tuple[float, float, float, float] | None = None  # 墨迹范围
    pages: list["SceneModel"] | None = None

    def _grow_ink(self, x0: float, y0: float, x1: float, y1: float) -> None:
        if self.ink_bbox_mm is None:
            self.ink_bbox_mm = (x0, y0, x1, y1)
        else:
            bx0, by0, bx1, by1 = self.ink_bbox_mm
            self.ink_bbox_mm = (min(bx0, x0), min(by0, y0),
                                max(bx1, x1), max(by1, y1))


class _SceneBackend:
    """矢量场景后端：与 fpdf2 调用面同形的收集器。

    当前变换矩阵（CTM）统一处理 rotation/transform 上下文：线/多边形按
    点映射，矩形升格为映射后的多边形，文字则把 CTM 原样记进 SceneItem
    交给回放端（tk 对斜切文字用逐字符映射近似）。
    """

    def __init__(self, scene: SceneModel):
        self.scene = scene
        self._stroke = (0, 0, 0)
        self._fill = (0, 0, 0)
        self._text = (0, 0, 0)
        self._width = 0.4
        self._size = 8.0
        self._bold = False
        self._dash: float | None = None
        self._ctm = None
        self._tags: tuple = ()
        self._stretch = 1.0            # DXF 41 宽度因子（1.0=原宽）

    # ---- 状态设置（fpdf2 同名接口）-------------------------------------
    def set_draw_color(self, r, g, b):
        self._stroke = (r, g, b)

    def set_text_color(self, r, g, b):
        self._text = (r, g, b)

    def set_fill_color(self, r, g, b):
        self._fill = (r, g, b)

    def set_line_width(self, w):
        self._width = w

    def set_dash_pattern(self, dash=0, gap=0, **_):
        self._dash = None if not dash else float(dash)

    def set_font(self, family, style="", size=8.0):
        self._size = size
        self._bold = "B" in (style or "")
        # DXF 具名族（FangSong 等）记下来：text() 度量按原字形、
        # SceneItem.font 带给预览端选 Tk 字体
        self._cur_family = "" if family in ("Helvetica", _CJK_FAMILY) \
            else str(family)
        if family == _CJK_FAMILY and not _ensure_cjk(_metrics()):
            family = "Helvetica"   # 度量单例没有 CJK 字体：退西文度量
        _metrics().set_font(family, style=style, size=size)

    def set_stretching(self, percent):
        # fpdf2 同名接口（DXF 41 宽度因子）：场景端记录进文字条目，
        # 度量（widths/ink）按因子缩放——预览回放与 PDF 同宽
        self._stretch = max(0.01, float(percent) / 100.0)

    @property
    def font_size_pt(self):
        # fpdf2 同名接口（sheet_tables 列宽折行取当前字号用）：场景后端
        # 恒有（_size 初值即默认 8pt），避免预览路径 AttributeError
        return self._size

    def get_string_width(self, s):
        return _metrics().get_string_width(_metric_safe_text(s))

    # ---- 上下文（fpdf2 同名接口）----------------------------------------
    @contextmanager
    def local_context(self):
        snap = (self._stroke, self._fill, self._text, self._width,
                self._size, self._bold, self._dash, self._ctm, self._tags,
                self._stretch)
        try:
            yield self
        finally:
            (self._stroke, self._fill, self._text, self._width,
             self._size, self._bold, self._dash, self._ctm, self._tags,
             self._stretch) = snap

    @contextmanager
    def tags(self, *tags_):
        """上下文内收集的图元携带语义标签（焊点/管线/元件/标注）。"""
        prev = self._tags
        self._tags = tuple(tags_)
        try:
            yield
        finally:
            self._tags = prev

    @contextmanager
    def rotation(self, angle, x=None, y=None):
        with self.transform(_rot_matrix(angle, x or 0.0, y or 0.0)):
            yield self

    @contextmanager
    def transform(self, matrix):
        """matrix 为 fpdf Transform；about(x, y) 已由调用方合成进矩阵。"""
        m = (matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f) \
            if hasattr(matrix, "a") else tuple(matrix)
        prev = self._ctm
        self._ctm = m if prev is None else _mat_mul(m, prev)
        try:
            yield self
        finally:
            self._ctm = prev

    # ---- 图元 ------------------------------------------------------------
    def _ink(self, *args) -> None:
        # 图纸家具（指北针/NTS 戳）位置固定在页面角落、与管线内容无关，不计入
        # 墨迹范围——否则小图的 fit 居中基准被它们拉偏（管线主体偏右）。
        if "furniture" not in self._tags:
            self.scene._grow_ink(*args)

    def line(self, x1, y1, x2, y2):
        p, q = (x1, y1), (x2, y2)
        if self._ctm is not None:
            p, q = _mat_apply(self._ctm, p), _mat_apply(self._ctm, q)
        self.scene.items.append(SceneItem(
            "line", pts=(p, q), color=self._stroke,
            width=self._width, dash=self._dash, tags=self._tags))
        self._ink(min(p[0], q[0]), min(p[1], q[1]),
                             max(p[0], q[0]), max(p[1], q[1]))

    def ellipse(self, x, y, w, h, style="D", **_):
        fill = self._fill if "F" in style else None
        stroke = "D" in style
        if self._ctm is not None:
            # 变换下的椭圆按外接框四角映射后的包围盒近似（当前调用面
            # 没有这种情形，仅作保险）。
            corners = [_mat_apply(self._ctm, c)
                       for c in ((x, y), (x + w, y), (x, y + h), (x + w, y + h))]
            xs = [c[0] for c in corners]
            ys = [c[1] for c in corners]
            x, y = min(xs), min(ys)
            w, h = max(xs) - x, max(ys) - y
        self.scene.items.append(SceneItem(
            "ellipse", box=(x, y, w, h), color=self._stroke,
            fill=fill, stroke=stroke, width=self._width, tags=self._tags))
        self._ink(x, y, x + w, y + h)

    def rect(self, x, y, w, h, style="D", **_):
        fill = self._fill if "F" in style else None
        stroke = "D" in style
        if self._ctm is not None:
            # 斜切上下文中的矩形（iso_text 白底擦除）升格为映射后的多边形
            pts = tuple(_mat_apply(self._ctm, c)
                        for c in ((x, y), (x + w, y), (x + w, y + h), (x, y + h)))
            self.scene.items.append(SceneItem(
                "polygon", pts=pts, color=self._stroke,
                fill=fill, stroke=stroke, width=self._width, tags=self._tags))
            xs = [p[0] for p in pts]
            ys = [p[1] for p in pts]
            self._ink(min(xs), min(ys), max(xs), max(ys))
            return
        self.scene.items.append(SceneItem(
            "rect", box=(x, y, w, h), color=self._stroke,
            fill=fill, stroke=stroke, width=self._width, tags=self._tags))
        self._ink(x, y, x + w, y + h)

    def polygon(self, points, style="D", **_):
        pts = tuple((p[0], p[1]) for p in points)
        if self._ctm is not None:
            pts = tuple(_mat_apply(self._ctm, p) for p in pts)
        fill = self._fill if "F" in style else None
        stroke = "D" in style
        self.scene.items.append(SceneItem(
            "polygon", pts=pts, color=self._stroke, fill=fill,
            stroke=stroke, width=self._width, tags=self._tags))
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        self._ink(min(xs), min(ys), max(xs), max(ys))

    def image(self, name, x=None, y=None, w=0.0, h=0.0, **_):
        # 预览场景不渲染位图（logo 等图纸家具）；只登记范围供 fit 使用。
        if x is not None and y is not None and w and h:
            self._ink(x, y, x + w, y + h)

    def text(self, x, y, txt):
        fam = getattr(self, "_cur_family", "")
        met = _metrics()
        if fam:
            # DXF 具名字体：set_font 时度量单例已注册，按原字形度量
            met.set_font(fam, size=self._size)
        else:
            cjk = _needs_cjk(txt)
            if cjk and not _ensure_cjk(_metrics()):
                # 字体不可用：退回 cp1252 降级（？保底），出图不中断
                txt = _metric_safe_text(txt)
                cjk = False
            if cjk:
                met.set_font(_CJK_FAMILY, size=self._size)
        w = met.get_string_width(txt) * self._stretch
        widths = tuple(met.get_string_width(ch) * self._stretch
                       for ch in txt)
        cap = _cap_height_mm(self._size)
        self.scene.items.append(SceneItem(
            "text", pts=((x, y),), text=txt, size=self._size,
            color=self._text, bold=self._bold, matrix=self._ctm,
            widths=widths, tags=self._tags, font=fam, wf=self._stretch))
        corners = [(x, y - cap), (x + w, y - cap), (x, y), (x + w, y)]
        if self._ctm is not None:
            corners = [_mat_apply(self._ctm, c) for c in corners]
        xs = [c[0] for c in corners]
        ys = [c[1] for c in corners]
        self._ink(min(xs), min(ys), max(xs), max(ys))


def _rot_matrix(angle_deg: float, cx: float, cy: float):
    """绕 (cx, cy) 旋转 angle_deg 度，+角度视觉逆时针（与 fpdf2 出图一致）。

    场景/页面坐标 y 向下，视觉逆时针须取 (cos, -sin, sin, cos)；fpdf2 自己的
    (cos, sin, -sin, cos) 定义在 y 向上的内容空间，数值直接搬进 y 向下场景
    会视觉镜像——此前预览旋转文字（变径就地标签、F.W.）曾与出图反向即此因。
    """
    rad = math.radians(angle_deg)
    cos_a, sin_a = math.cos(rad), math.sin(rad)
    rot = (cos_a, -sin_a, sin_a, cos_a, 0.0, 0.0)
    t1 = (1.0, 0.0, 0.0, 1.0, cx, cy)
    t2 = (1.0, 0.0, 0.0, 1.0, -cx, -cy)
    return _mat_mul(t1, _mat_mul(rot, t2))


_SEG_GRID_MM = 16.0


class _SegGrid:
    """实线段空间网格（AABB 分桶）：碰撞评分的保守预筛。

    cProfile 实测单图渲染约一半时间耗在碰撞评分——place_label/_score_
    dim_geometry/变径标签对 canvas.segments 全量逐段测相交。真相交/穿
    盒之前两段 AABB 必先重叠、重叠必共桶，桶查询不漏检；命中集按原始
    段序返回——评分是浮点累加、_chain_text_alt 是短路 bool，遍历序与
    全量扫描逐位一致（被跳过的段贡献恰为 +0 或 False，不改变结果）。
    """

    __slots__ = ("cells",)

    def __init__(self) -> None:
        self.cells: dict[tuple[int, int], list[int]] = {}

    def add(self, idx: int, a: Vec2, b: Vec2) -> None:
        c = _SEG_GRID_MM
        x0, x1 = (a[0], b[0]) if a[0] <= b[0] else (b[0], a[0])
        y0, y1 = (a[1], b[1]) if a[1] <= b[1] else (b[1], a[1])
        for gx in range(math.floor(x0 / c), math.floor(x1 / c) + 1):
            for gy in range(math.floor(y0 / c), math.floor(y1 / c) + 1):
                cell = self.cells.get((gx, gy))
                if cell is None:
                    self.cells[(gx, gy)] = [idx]
                else:
                    cell.append(idx)

    def query(self, x0: float, y0: float, x1: float,
              y1: float) -> list[int]:
        """AABB 与查询盒重叠的段索引，按原始段序（加入序）排序去重。"""
        c = _SEG_GRID_MM
        seen: set[int] = set()
        for gx in range(math.floor(x0 / c), math.floor(x1 / c) + 1):
            for gy in range(math.floor(y0 / c), math.floor(y1 / c) + 1):
                bucket = self.cells.get((gx, gy))
                if bucket:
                    seen.update(bucket)
        return sorted(seen)


class _Canvas:
    """Thin drawing wrapper over fpdf2 with collision tracking for labels."""

    def __init__(self, pdf, bounds: tuple[float, float, float, float] | None = None,
                 spread: float = 1.0):
        self.pdf = pdf
        self.label_boxes: list[tuple[float, float, float, float]] = []
        # Solid geometry drawn so far; dimension placement scores candidate
        # positions against these segments to pick the least-colliding side.
        self.segments: list[tuple[Vec2, Vec2]] = []
        # 实线段的空间网格（同步于 segments，见 _SegGrid）：碰撞评分先取
        # 近桶段再精确测试，免去对全图段的全量扫描。
        self._grid = _SegGrid()
        # 虚线单独成集：变径标签评分里虚线罚 25 重于实线 8——接图/幻影
        # 虚线是跨图指示线，压上必躲；实线压碰一条可容忍保就地
        self.dashed_segments: list[tuple[Vec2, Vec2]] = []
        self.bounds = bounds  # labels are kept inside this (x, y, w, h)
        # Balloon crowding control: >1 pushes labels further apart with
        # longer leaders, <1 packs them tighter and tolerates near-touching.
        self.spread = spread
        self.pad = 0.6 * spread
        # 当前描边色：管线分色模式经 set_draw_color 改写；显式 color 笔画
        # （实线符号蓝/直管红）画完恢复到此色，管线分色不被一笔吃掉
        self._stroke_color = (0, 0, 0)

    def set_draw_color(self, r, g, b) -> None:
        """记录并设置描边色——显式 color 笔画结束恢复到这个色。"""
        self._stroke_color = (r, g, b)
        self.pdf.set_draw_color(r, g, b)

    def _record_segment(self, a: Vec2, b: Vec2) -> None:
        self.segments.append((a, b))
        self._grid.add(len(self.segments) - 1, a, b)

    def segments_in(self, x0: float, y0: float, x1: float,
                    y1: float) -> list[tuple[Vec2, Vec2]]:
        """AABB 邻域（x0,y0)-(x1,y1) 内的实线段，按原始绘制序。"""
        idxs = self._grid.query(min(x0, x1), min(y0, y1),
                                max(x0, x1), max(y0, y1))
        return [self.segments[i] for i in idxs]

    @contextmanager
    def tagged(self, *tags):
        """本上下文内画出的图元在场景后端携带语义标签；fpdf 后端忽略。"""
        with self.pdf.tags(*tags):
            yield

    def line(self, a: Vec2, b: Vec2, width: float = 0.4, record: bool = True,
             color: tuple[int, int, int] | None = None) -> None:
        if color is not None:
            self.pdf.set_draw_color(*color)
        self.pdf.set_line_width(width)
        self.pdf.line(a[0], a[1], b[0], b[1])
        if color is not None:
            self.pdf.set_draw_color(*self._stroke_color)
        if record:
            self._record_segment(a, b)

    def dashed(self, a: Vec2, b: Vec2, width: float = 0.2, dash: float = 1.2,
               record: bool = True,
               color: tuple[int, int, int] | None = None) -> None:
        if color is not None:
            self.pdf.set_draw_color(*color)
        self.pdf.set_line_width(width)
        with self.pdf.local_context():
            self.pdf.set_dash_pattern(dash=dash, gap=dash * 0.8)
            self.pdf.line(a[0], a[1], b[0], b[1])
        if color is not None:
            self.pdf.set_draw_color(*self._stroke_color)
        if record:
            # 双登记：segments 供 place_label/尺寸等通用评分看见虚线（否则
            # 接图盒子落虚线上白底盖线——34a6404 单集曾致回归）；dashed_
            # segments 供变径标签 OBB 评分重罚 25（接图指示压上必躲）
            self._record_segment(a, b)
            self.dashed_segments.append((a, b))

    def polyline(self, pts: list[Vec2], width: float = 0.4, close: bool = False,
                 record: bool = True,
                 color: tuple[int, int, int] | None = None) -> None:
        if color is not None:
            self.pdf.set_draw_color(*color)
        self.pdf.set_line_width(width)
        for p, q in zip(pts, pts[1:]):
            self.pdf.line(p[0], p[1], q[0], q[1])
        if close and len(pts) > 2:
            self.pdf.line(pts[-1][0], pts[-1][1], pts[0][0], pts[0][1])
        if color is not None:
            self.pdf.set_draw_color(*self._stroke_color)
        if record:
            for p, q in zip(pts, pts[1:]):
                self._record_segment(p, q)
            if close and len(pts) > 2:
                self._record_segment(pts[-1], pts[0])

    def circle(self, centre: Vec2, r: float, width: float = 0.3, fill: bool = False,
               color: tuple[int, int, int] | None = None) -> None:
        if color is not None:
            self.pdf.set_draw_color(*color)
        self.pdf.set_line_width(width)
        style = "DF" if fill else "D"
        self.pdf.ellipse(centre[0] - r, centre[1] - r, r * 2, r * 2, style=style)
        if color is not None:
            self.pdf.set_draw_color(*self._stroke_color)

    def dot(self, centre: Vec2, r: float = 0.8) -> None:
        self.pdf.ellipse(centre[0] - r, centre[1] - r, r * 2, r * 2, style="F")

    def text(self, pos: Vec2, message: str, size: float = 7.0, angle: float = 0.0,
             centred: bool = True, hint: str = "") -> None:
        # 中文（cp1252 外字符）切嵌入黑体；西文保持 Helvetica 版式不变；
        # hint 命中 DXF 样式提示时按原样式注册系统字体
        _set_font_for(self.pdf, message, size, hint=hint)
        width = self.pdf.get_string_width(message)
        x, y = pos
        if angle:
            with self.pdf.rotation(angle, x, y):
                self.pdf.text(x - (width / 2 if centred else 0), y, message)
        else:
            self.pdf.text(x - (width / 2 if centred else 0), y, message)

    def iso_text(self, baseline: Vec2, message: str, size: float,
                 along: Vec2, up: Vec2) -> None:
        """Draw text skewed onto an isometric plane, not merely rotated.
        
        ``along`` is the baseline direction and ``up`` the glyph-rise direction --
        two projected world axes -- so glyphs lie on the callout's plane (rotate
        + oblique, AutoCAD isometric-style). Text is centred on ``baseline``
        along it and knocked out white first in the same frame.
        """
        try:
            from fpdf.drawing_primitives import Transform
        except ImportError:  # fpdf2 < 2.8
            from fpdf.drawing import Transform

        self.pdf.set_font("Helvetica", size=size)
        width = self.pdf.get_string_width(message)
        cap = _cap_height_mm(size)
        x, y = baseline
        # PDF matrix [a b c d e f]: x' = a.x + c.y + e, y' = b.x + d.y + f. Text
        # space has x along the baseline and y *down*: (1,0) -> along, (0,1) -> -up.
        matrix = Transform(along[0], along[1], -up[0], -up[1], 0.0, 0.0)
        pad = 0.35
        with self.pdf.transform(matrix.about(x, y)):
            with self.pdf.local_context():
                self.pdf.set_fill_color(255, 255, 255)
                self.pdf.rect(x - width / 2 - pad, y - cap - pad,
                              width + 2 * pad, cap + 2 * pad, style="F")
            self.pdf.text(x - width / 2, y, message)

    def place_label(self, anchor: Vec2, w: float, h: float, away_from: Vec2,
                    min_leader: float = 5.0, avoid_geometry: bool = False,
                    clearance: float = 0.0,
                    max_radius: float | None = None) -> Vec2:
        """Find a label centre near ``anchor`` that avoids earlier labels.

        Candidates sweep rings of directions at increasing radius, natural
        placement (straight out from the drawing centre, shortest leader) first.
        With ``avoid_geometry``, drawn segments are scored too, so a label keeps
        off the centreline it names; ``clearance`` widens the box for that test
        (page mm, before spread). If nothing is clean the least-bad candidate
        wins; the anchor itself is never returned. ``max_radius`` 放宽环扫
        上限（页 mm，随 spread 缩放）：近环干净依旧提前返回，远环只在
        近环全脏时用——大件（接图盒）可拉长引线到空白处。
        """
        pos, box, _score = self._best_placement(
            anchor, w, h, away_from, min_leader, avoid_geometry, clearance,
            max_radius=max_radius)
        self.label_boxes.append(box)
        return pos

    def place_label_multi(self, anchors: list[Vec2], w: float, h: float,
                          away_from: Vec2, min_leader: float = 5.0,
                          avoid_geometry: bool = False, clearance: float = 0.0,
                          anchor_cost=None) -> tuple[Vec2, Vec2]:
        """Place one label, choosing among several places to point at.
        
        Scores each anchor's best placement (plus ``anchor_cost`` pricing a foot
        landing on a neighbour or weld dot) and takes the winning pair, so a
        callout can step along a run to somewhere clear. Anchors arrive
        best-first, so ties keep the caller's preferred anchor. Returns
        ``(anchor, position)``.
        """
        best: tuple[float, Vec2, Vec2, tuple] | None = None
        for anchor in anchors:
            pos, box, score = self._best_placement(
                anchor, w, h, away_from, min_leader, avoid_geometry, clearance)
            score += anchor_cost(anchor) if anchor_cost else 0.0
            if best is None or score < best[0]:
                best = (score, anchor, pos, box)
            if score <= 0.0:
                break       # the preferred anchor is clean; stop looking
        if best is None:
            # 候选环/锚点为空：assert 在 -O 下被剥离后 best[3] 是裸
            # TypeError，显式抛错保住两种模式同一失败口径
            raise ValueError("place_label: no anchors to place")
        self.label_boxes.append(best[3])
        return best[1], best[2]

    def _best_placement(self, anchor: Vec2, w: float, h: float, away_from: Vec2,
                        min_leader: float, avoid_geometry: bool,
                        clearance: float,
                        max_radius: float | None = None,
                        ) -> tuple[Vec2, tuple[float, float, float, float], float]:
        """The sweep behind ``place_label``, without committing the box.

        Split out so an anchor can be *scored* before it is chosen. Returns
        ``(position, box, score)``; a score of 0.0 means nothing was hit.
        """
        outward = _v2_norm(_v2_sub(anchor, away_from))
        if outward == (0.0, 0.0):
            outward = (0.7071, -0.7071)
        leader = min_leader * self.spread
        step = 2.5 * self.spread

        # Angular offsets from `outward`, nearest first, alternating sides.
        angles = [0.0]
        for k in range(1, 7):
            angles.extend((k * math.pi / 6, -k * math.pi / 6))
        # 环扫半径：默认 4 环（引线最长 ~19mm）；max_radius 放宽给大件
        # （接图盒）——环距不变，只是圈数加到上限，近环干净提前返回、
        # 远环只在近环全脏时才用
        ring_cap = ((max_radius * self.spread) if max_radius is not None
                    else leader + 3 * step * 1.6)
        rings: list[float] = []
        ring = leader
        while ring <= ring_cap + 1e-9:
            rings.append(ring)
            ring += step * 1.6

        # Cost of *wanting* a candidate, independent of what it collides with:
        # short leaders and small angles off outward are preferred.
        cands = sorted(
            ((dist, ang) for dist in rings for ang in angles),
            key=lambda da: 0.05 * da[0] + 0.4 * abs(da[1]),
        )

        grow = clearance * self.spread
        near = (self._segments_near(anchor, rings[-1] + max(w, h) + grow)
                if avoid_geometry else ())

        best: Vec2 | None = None
        best_box: tuple[float, float, float, float] | None = None
        best_score = 0.0
        for dist, ang in cands:
            ca, sa = math.cos(ang), math.sin(ang)
            direction = (outward[0] * ca - outward[1] * sa,
                         outward[0] * sa + outward[1] * ca)
            candidate = self._clamp(_v2_add(anchor, _v2_scale(direction, dist)), w, h)
            box = (candidate[0] - w / 2, candidate[1] - h / 2, w, h)
            score = 5.0 * sum(1 for other in self.label_boxes
                              if _boxes_overlap(box, other, self.pad))
            if near:
                # Graded so that when nothing is clean the least-bad candidate is the
                # roomiest rather than merely the shortest leader: crossing a line costs
                # twice crowding it. With no clearance the two boxes coincide.
                clear_box = (box[0] - grow, box[1] - grow,
                             box[2] + 2 * grow, box[3] + 2 * grow)
                for p, q in near:
                    if not _seg_hits_box(p, q, clear_box):
                        continue
                    score += 3.0 if _seg_hits_box(p, q, box) else 1.5
            # 罩住/贴住自己锚点的候选不配提前返回（见 _MIN_LEADER_GAP_MM）。
            if (_v2_len(_v2_sub(anchor,
                                _box_edge_toward(candidate, anchor, w, h)))
                    <= _MIN_LEADER_GAP_MM):
                score += 4.0
            if score <= 0.0:
                return candidate, box, 0.0
            score += 0.05 * dist + 0.4 * abs(ang)
            if best is None or score < best_score:
                best, best_box, best_score = candidate, box, score

        if best is None:
            raise ValueError("_best_placement: no placement candidates")
        return best, best_box, best_score

    def _segments_near(self, point: Vec2, radius: float) -> list[tuple[Vec2, Vec2]]:
        """Drawn segments whose bounding box comes within `radius` of `point`.

        Placement only ever moves a label a bounded distance from its anchor,
        so scoring it against every segment on the sheet is wasted work -- on
        a busy drawing that is thousands of segments per candidate position.
        """
        px, py = point
        near = []
        for p, q in self.segments_in(px - radius, py - radius,
                                     px + radius, py + radius):
            if (min(p[0], q[0]) - radius <= px <= max(p[0], q[0]) + radius
                    and min(p[1], q[1]) - radius <= py <= max(p[1], q[1]) + radius):
                near.append((p, q))
        return near

    def _clamp(self, pos: Vec2, w: float, h: float) -> Vec2:
        if self.bounds is None:
            return pos
        bx, by, bw, bh = self.bounds
        x = min(max(pos[0], bx + w / 2), bx + bw - w / 2)
        y = min(max(pos[1], by + h / 2), by + bh - h / 2)
        return (x, y)


# 布点下限：方块边缘到自身锚点距离低于此值时引线画不出（绘制端同为
# 0.8mm 门槛，且锚点被罩进方块时 _box_edge_toward 返回锚点本身），
# 白底方块直接压在图面上。接续示意短管/幻影线是 dashed(record=False)
# 不进避让集合，罩锚候选常得 0 分被提前返回——_best_placement 给这种
# 候选记 4.0 罚分（重于压线 3.0、轻于压标签 5.0）阻止其当选，只有所
# 有候选都无处安放时才允许 least-bad 落回这种位置。
_MIN_LEADER_GAP_MM = 0.8


def render_pdf(
    doc: PcfDocument,
    output_path: str | Path,
    options: RenderOptions | None = None,
) -> RenderResult:
    """Render one PCF document to a PDF and return captured sheet data.

    Entry point for both paths: NTS fixed 1:1 multi-sheet (auto pagination)
    and the plain single-sheet fallback; ``doc.warnings`` are merged in.
    """
    try:
        from fpdf import FPDF
        from fpdf.errors import FPDFUnicodeEncodingException
    except ImportError as exc:  # pragma: no cover
        raise ImportError(
            "fpdf2 is required for PDF rendering: pip install fpdf2"
        ) from exc

    class _Pdf(FPDF):
        """内置 helvetica 只支持 cp1252：PCF 文本经 errors=replace 读取可能
        混入 U+FFFD 等超范围字符，整张图会因此渲染失败。这里把写不出
        的字符降级为 '?'，保证出图不中断。"""

        def normalize_text(self, text: str) -> str:
            try:
                return super().normalize_text(text)
            except FPDFUnicodeEncodingException:
                return text.encode("cp1252", "replace").decode("cp1252")

    options = options or RenderOptions()
    output_path = Path(output_path)
    page_w, page_h = paper_size(options.paper)
    pdf = _Pdf(orientation="landscape" if page_w >= page_h else "portrait",
               unit="mm", format=(page_h, page_w) if page_w >= page_h else (page_w, page_h))
    pdf.set_auto_page_break(False)
    pdf.set_text_color(0, 0, 0)
    pdf.set_draw_color(0, 0, 0)
    backend = _FpdfBackend(pdf)
    if options.not_to_scale and not options.preview:
        # NTS 固定 1:1：超幅自动分页（测量遍装箱 → 逐页 preset 落位）
        result = _render_pdf_nts(doc, options, backend, pdf, page_w, page_h,
                                 output_path)
    else:
        pdf.add_page()
        result = _render_document(doc, options, backend, page_w, page_h,
                                  pdf_path=output_path)
    pdf.output(str(output_path))
    # 文档级告警（解析期收集，如未识别的单位声明）并入结果，排最前
    if doc.warnings:
        seen = set(result.warnings)
        for w in reversed(doc.warnings):
            if w not in seen:
                seen.add(w)
                result.warnings.insert(0, w)
    return result


_NTS_WINDOW_MARGIN = 0.82   # 与 fit()/链式打包同一标注带余量
_COMP_BOX_MARGIN_MM = 4.5   # 非 PIPE 件图面盒外扩（手轮/球标/法兰杠出头）

def _drawable_comps(doc: PcfDocument) -> list[tuple[Component, str]]:
    """Flat (component, pipeline-reference) list across every pipeline."""
    comps: list[tuple[Component, str]] = []
    for pipeline in doc.pipelines:
        for comp in pipeline.real_components():
            comps.append((comp, pipeline.reference))
    return comps


def _fitting_avoid_dirs(comps: list[tuple[Component, str]],
                        p: tuple[float, float, float],
                        u: tuple[float, float, float],
                        tol: float) -> list[tuple[float, float, float]]:
    """World unit directions of the other legs leaving fittings at ``p``.

    斜管分解盒虚线引导边固定画在弯头外（用户定稿 2026-12-13）的方向
    来源：扫描贴着 ``p`` 的组件（容差 ``tol``），收集它离开 p 的腿方向
    （归一化），排除与管轴 ``u`` 共线的腿本体（|cos|>0.9——直管延续和
    管自身），近平行去重。端点不贴任何带另一腿的组件（如法兰隔开的
    弯头、直管延续）返回空表——调用端回退纯碰撞选边，旧行为保留。
    """
    out: list[tuple[float, float, float]] = []
    for comp, _ref in comps:
        pts = comp.all_points()
        for pt in pts:
            if math.dist(pt.xyz, p) > tol:
                continue
            for q in pts:
                v = (q.x - pt.x, q.y - pt.y, q.z - pt.z)
                n = math.sqrt(v[0] ** 2 + v[1] ** 2 + v[2] ** 2)
                if n <= tol:
                    continue
                v = (v[0] / n, v[1] / n, v[2] / n)
                if abs(v[0] * u[0] + v[1] * u[1] + v[2] * u[2]) > 0.9:
                    continue
                if any(abs(v[0] * w[0] + v[1] * w[1] + v[2] * w[2]) > 0.99
                       for w in out):
                    continue
                out.append(v)
    return out


def _clamp_rect(rect, page_w: float, page_h: float,
                min_size: float = 20.0) -> tuple[float, float, float, float]:
    """图幅设置矩形夹回页内：尺寸下限保护 + 位置夹取，换纸型防溢出。"""
    x, y, w, h = (float(v) for v in rect)
    w = max(min_size, min(w, page_w - 12.0))
    h = max(min_size, min(h, page_h - 12.0))
    x = max(2.0, min(x, page_w - w - 2.0))
    y = max(2.0, min(y, page_h - h - 2.0))
    return (x, y, w, h)


def _largest_free_rect(inner: tuple, blockers: list[tuple]) -> tuple:
    """inner 内避开全部 blocker 的最大空白矩形（图面绘制区）。

    blocker 为已外扩的 (x0, y0, x1, y1)。候选 x 取 inner 边界与各 blocker
    左右边（夹进 inner），逐 x 对收集相交 blocker 的 y 区间合并后取最大
    空隙，按面积取最优——blocker ≤4 个穷举可忽略。无 blocker 时即 inner；
    默认布局（右栏面板+底栏标题栏）下与旧公式逐毫米一致。
    """
    x0, y0, x1, y1 = inner
    xs = [x0, x1]
    for (bx0, _by0, bx1, _by1) in blockers:
        for v in (bx0, bx1):
            if x0 < v < x1:
                xs.append(v)
    xs = sorted(set(xs))
    best = (x0, y0, x1 - x0, y1 - y0)
    best_area = -1.0
    for i in range(len(xs) - 1):
        for j in range(i + 1, len(xs)):
            cx0, cx1 = xs[i], xs[j]
            spans = sorted((max(by0, y0), min(by1, y1))
                           for (bx0, by0, bx1, by1) in blockers
                           if bx0 < cx1 and bx1 > cx0 and by1 > y0 and by0 < y1)
            cur = y0
            for (sy0, sy1) in spans:
                if sy0 - cur > 1e-9:
                    area = (cx1 - cx0) * (sy0 - cur)
                    if area > best_area:
                        best_area, best = area, (cx0, cur, cx1 - cx0,
                                                 sy0 - cur)
                cur = max(cur, sy1)
            if y1 - cur > 1e-9:
                area = (cx1 - cx0) * (y1 - cur)
                if area > best_area:
                    best_area, best = area, (cx0, cur, cx1 - cx0, y1 - cur)
    return best


def _clamp_draw_region(dr, page_w: float, page_h: float,
                       border: float = 6.0) -> tuple | None:
    """图面区用户值 clamp 回页框（渲染端 _sheet_layout 与 GUI 编辑层共用
    同一口径：内缩 border+1、最小 40×40）；非法输入返回 None。"""
    if not isinstance(dr, (list, tuple)) or len(dr) != 4:
        return None
    try:
        x, y, w, h = (float(v) for v in dr)
    except (TypeError, ValueError):
        return None
    if not all(math.isfinite(v) for v in (x, y, w, h)):
        return None
    lo = border + 1.0
    x = min(max(x, lo), page_w - border - 1.0)
    y = min(max(y, lo), page_h - border - 1.0)
    w = min(max(w, 40.0), page_w - 2 * border - 2.0)
    h = min(max(h, 40.0), page_h - 2 * border - 2.0)
    x = min(x, page_w - border - 1.0 - w)
    y = min(y, page_h - border - 1.0 - h)
    return (x, y, w, h)


def _sheet_layout(page_w: float, page_h: float,
                  options: "RenderOptions") -> tuple:
    """解析图框布局设置 → (border, bom_rect, title_rect, draw_region)。

    bom_rect 为 None=该块不画（存在条件=显示材料表或管线图例）。
    draw_region 是图面可用区：默认=内框减去外扩 2mm 的 BOM 面板/标题栏
    后的最大空白矩形；options.draw_region 提供合法值时 clamp 后覆盖
    （内容只落区内，超出走既有分页，不缩放）。标题栏活动字段落位在
    _draw_title_block 内解析（不占绘图区避让）。
    """
    border = 6.0
    title_h = page_h * 0.16
    title_rect = (border, page_h - border - title_h,
                  page_w - 2 * border, title_h)
    bom_rect = None
    if options.show_bom or options.pipeline_colors:
        if options.bom_panel_rect:
            bom_rect = _clamp_rect(options.bom_panel_rect, page_w, page_h)
        else:
            bom_w = page_w * 0.24
            bom_rect = (page_w - border - bom_w, border + 2,
                        bom_w - 2, page_h - 2 * border - title_h - 4)
    inner = (border + 2, border + 2, page_w - border - 2, page_h - border - 2)
    blockers = []
    if bom_rect:
        blockers.append((bom_rect[0] - 2, bom_rect[1] - 2,
                         bom_rect[0] + bom_rect[2] + 2,
                         bom_rect[1] + bom_rect[3] + 2))
    blockers.append((title_rect[0] - 2, title_rect[1] - 2,
                     title_rect[0] + title_rect[2] + 2,
                     title_rect[1] + title_rect[3] + 2))
    draw_region = _largest_free_rect(inner, blockers)
    if options.draw_region:
        dr = _clamp_draw_region(options.draw_region, page_w, page_h, border)
        if dr:
            draw_region = dr
    return border, bom_rect, title_rect, draw_region


def _usable_window(draw_region: tuple) -> tuple:
    """Draw region shrunk to the 0.82 margin actually usable for content."""
    rx, ry, rw, rh = draw_region
    m = _NTS_WINDOW_MARGIN
    uw, uh = rw * m, rh * m
    return (rx + (rw - uw) / 2, ry + (rh - uh) / 2, uw, uh)


def _measure_chain(doc: PcfDocument, comps: list[tuple[Component, str]],
                   draw_region: tuple, options: RenderOptions):
    """NTS 1:1 测量遍：跑一次 fit=False 链式布局产出装箱输入。

    返回 (全点平移表, SheetInfo) 或 None（链式失败 → 调用方回退 warp 整页）。
    测量投影只取方向（scale/offset 不影响链式几何），warp 必须为空。
    """
    proj = Projector(options)
    # 45° 平面管前置 shear（须在链式布局前：方向/deltas 以含 shear 投影
    # 为基准；与页遍同条件保证 preset 复用一致）
    _apply_view_skew(proj, comps, options, doc)
    info: dict = {}
    chain = _chain_layout(proj, doc, comps, draw_region, fit=False, collect=info)
    if chain is None or not chain[0]:
        return None
    delta = chain[0]
    pos = info["pos"]
    materials = doc.materials_descriptions()
    # 与 _build_bom 同一弯段合并口径（单一来源契约）
    pipe_codes = {c.item_code for c, _ in comps
                  if c.item_code and _bom_class(c) == "PIPE"}
    boxes: list = []
    pts_list: list = []
    pipes: list[bool] = []
    pipe_axes: list = []
    leg_axes: list = []
    bom_keys: list = []
    riders: set[int] = set()
    for ci, (comp, _ref) in enumerate(comps):
        pts = [p.xyz for p in (*comp.connection_points(), *comp.centre_points)
               if p.xyz in pos]
        pts_list.append(pts)
        cls = classify(comp.type, comp.skey)
        if cls == "SUPPORT" or comp.type.upper().replace("_", "-").startswith(
                "FLOW-ARROW"):
            riders.add(ci)
        # axis 直取 END-POINT（CO-ORDS 回退给不出稳定的管轴对）：残缺 PCF
        # 只有 CO-ORDS 时 connection_points 仍给 ≥2 点，但 end_points 为空
        # ——不判 len(eps) 会 IndexError 崩整链
        eps = comp.end_points
        is_pipe = cls == "PIPE" and len(eps) >= 2
        if is_pipe:
            axis = (eps[0].xyz, eps[1].xyz)
            # 零长/极短轴切不开（切点必须在管内部），不作为候选
            if geometry.dist(axis[0], axis[1]) <= 1e-3:
                is_pipe = False
        pipes.append(is_pipe)
        if is_pipe:
            pipe_axes.append(axis)
        else:
            pipe_axes.append(None)
        # 腿段表：统一支腿口径（与斜管倾斜检查共用 _branch_leg_points）。
        # ① 弯头/三通/四通/支管台/真拐点件的中心↔各接点流道腿（原有覆盖）；
        # ② 任意元件的 BRANCH1/2、第 3 个起 END-POINT、无两端点时的
        #    PORT-POINT 星形支腿（旧白名单外的阀/仪表/MISC/MULTIPORT 也纳入）；
        # ③ OLET 无 CENTRE 时兜底 eps[0]→支腿、无 BRANCH 兜底 eps[1]；
        # 空符号（TESO）与 TEE-SET-ON 类型不画，不建腿。
        legs: list[tuple[Vec3, Vec3]] = []
        eps_xyz = [p.xyz for p in eps]
        centre3 = comp.centre_points[0].xyz if comp.centre_points else None
        if not _stub_anchor_component(comp):
            body_legs = (cls in ("ELBOW", "TEE", "CROSS", "OLET")
                         or (len(eps) >= 2
                             and _centre_off_line(comp) > 1.0
                             and cls not in ("SUPPORT", "REDUCER",
                                             "MULTIPORT")))
            if centre3 is not None and body_legs:
                for ep in comp.connection_points():
                    if ep.xyz != centre3:
                        legs.append((ep.xyz, centre3))
            root = centre3
            if root is None and cls == "OLET":
                root = eps_xyz[0] if eps_xyz else None
            if root is not None:
                branch_pts = _branch_leg_points(comp, eps_xyz)
                if cls == "OLET" and not branch_pts and len(eps_xyz) > 1:
                    branch_pts = [eps_xyz[1]]
                for q in branch_pts:
                    if q != root:
                        legs.append((root, q))
        if legs:
            uniq: list[tuple[Vec3, Vec3]] = []
            seen_l: set[tuple[Vec3, Vec3]] = set()
            for a, b in legs:
                key = (a, b) if a <= b else (b, a)
                if key in seen_l:
                    continue
                seen_l.add(key)
                uniq.append((a, b))
            leg_axes.append(uniq)
        else:
            leg_axes.append(None)
        if pts:
            x0 = min(pos[k][0] for k in pts)
            x1 = max(pos[k][0] for k in pts)
            y0 = min(pos[k][1] for k in pts)
            y1 = max(pos[k][1] for k in pts)
            if cls not in ("PIPE", "WELD", "BOLT", "GASKET"):
                # 手轮/球标/法兰杠会伸出符号体，图面盒留出头余量
                x0 -= _COMP_BOX_MARGIN_MM
                x1 += _COMP_BOX_MARGIN_MM
                y0 -= _COMP_BOX_MARGIN_MM
                y1 += _COMP_BOX_MARGIN_MM
            boxes.append((x0, y0, x1, y1))
        else:
            boxes.append(None)
        bom_keys.append(_bom_row_key(
            comp, materials, pipe_codes,
            doc.header_get("UNITS-BOLT-DIA") or "INCH"))
    sheet_info = SheetInfo(boxes=boxes, pts=pts_list, pipes=pipes,
                           pipe_axes=pipe_axes, bom_keys=bom_keys, pos=pos,
                           riders=frozenset(riders), leg_axes=leg_axes)
    return delta, sheet_info


def _page_sheet_name(options: RenderOptions, doc: PcfDocument, n: int) -> str:
    """Sheet file name: drawing number (or source stem) + _SHT_<n>."""
    stem = options.drawing_no or (Path(doc.source_path).stem if doc.source_path
                                  else "drawing")
    return f"{stem}_SHT_{n}"


def _render_pdf_nts(doc: PcfDocument, options: RenderOptions, backend, pdf,
                    page_w: float, page_h: float, output_path: Path) -> RenderResult:
    """NTS 固定 1:1 输出编排：测量遍网格切片 →（需要时）切管分页 → 逐页落位。

    预览（render_scene）不受影响：仍走 fit 自适应缩放的整段路径。
    链式失败时回退旧整页路径（warp 兜底缩），保证出图不中断。
    """
    warnings: list[str] = []

    def _with_notes(res: RenderResult) -> RenderResult:
        """把分页规划层收集的告警并入结果——曾整体丢失（只聚合各页 result
        的 warnings，外层局部 warnings 被丢弃，规划/切管告警用户看不到）。"""
        if warnings:
            res.warnings = warnings + res.warnings
        return res

    # 图框布局统一解析（图幅设置：面板固定 mm 定位；None=默认布局）。
    # 标题栏活动字段不占绘图区避让，测量遍/绘制遍几何一致。
    border, bom_rect, title_rect, draw_region = _sheet_layout(
        page_w, page_h, options)
    comps = _drawable_comps(doc)
    if not comps:
        pdf.add_page()
        return _render_document(doc, options, backend, page_w, page_h,
                                pdf_path=output_path)
    try:
        measured = _measure_chain(doc, comps, draw_region, options)
    except Exception as exc:
        # 链式测量崩（残缺 PCF 等）：与"链式失败"同路回退整页（含 warp
        # 兜底缩），保证出图不中断；单页路径的回退在链式失败时已有先例
        warnings.append(f"chain measure error: {exc}")
        measured = None
    if measured is None:
        # 链式失败（极少数拓扑）：回退旧整页路径（含 warp 兜底缩）
        pdf.add_page()
        result = _render_document(doc, options, backend, page_w, page_h,
                                  pdf_path=output_path)
        result.warnings.append(
            "chain layout unavailable; sheet scaled to fit as before")
        return _with_notes(result)
    delta, info = measured
    usable = _usable_window(draw_region)
    # 材料表文字按列宽自动折行：容量预算按全图 BOM 行折行后的平均行高缩放，
    # 拆页规划与折行后的实际行占用一致（不折行时平均行高=单行高，结果不变）
    avg_row = None
    if options.show_bom and bom_rect:
        avg_row = _bom_avg_row_height(
            _metrics(), _build_bom(doc, comps).values(), bom_rect[2],
            options.bom_col_ratios, is_metric_units(doc.units_coords),
            font_pt=options.bom_font_pt)
        # 分割线制（图幅设置可拖）：BOM 行容量只装分割线以上区域
        capacity = _bom_capacity(bom_rect[3], options.show_cut_table, avg_row,
                                 split_y=options.bom_cut_divider,
                                 font_pt=options.bom_font_pt)
    else:
        capacity = _bom_capacity(draw_region[3], options.show_cut_table, avg_row,
                                 font_pt=options.bom_font_pt)
    tol = geometry.model_tolerance(doc)
    # 双写副本/排除件画虚线，塌缩叠画判定不看它们，避免对虚线件强拆
    skip = frozenset(i for i, (comp, _ref) in enumerate(comps)
                     if comp.is_continuation_copy() or comp.material_excluded())
    plans, cuts, comp_cell, seg_cells, notes = _plan_sheets(
        info, usable, capacity, options.show_cut_table, conn_tol=tol,
        must_separate=_collapse_pairs(info, skip))
    warnings.extend(notes)

    total = len(plans)
    page_names = [_page_sheet_name(options, doc, k + 1) for k in range(total)]
    sheet_no_of = {p.cell: k + 1 for k, p in enumerate(plans)}
    proj0 = Projector(options)   # 与测量遍同参投影（raw 基准一致）
    # 与测量遍同参 shear（同 comps 全集判定）：内部切点 delta 的 base 取
    # proj0.raw，不带 shear 会与链内基准错位；页遍 skew 也以此为准下发。
    _apply_view_skew(proj0, comps, options, doc)

    def pos_of(w: Vec3, pipe_idx: int) -> Vec2:
        """世界点 w（在 pipe_idx 轴上）的打包图面位：直查位表，否则轴向插值。"""
        if w in info.pos:
            return info.pos[w]
        a, b = info.pipe_axes[pipe_idx]
        pa, pb = info.pos.get(a), info.pos.get(b)
        if pa is None or pb is None:
            return proj0.raw(w)
        axis = geometry.sub(b, a)
        l2 = geometry.dot(axis, axis)
        t = 0.0 if l2 <= 1e-18 else max(0.0, min(1.0,
                geometry.dot(geometry.sub(w, a), axis) / l2))
        return (pa[0] + (pb[0] - pa[0]) * t, pa[1] + (pb[1] - pa[1]) * t)

    # （需要时）切管分页：页归属闭包按盒中心/管段轴向中点归格
    subdocs: list = []
    placed_cuts: list[Vec3] = []
    if total > 1:
        def page_of(comp: Component) -> tuple[int, int]:
            oidx = comp._orig_idx
            segs = seg_cells.get(oidx)
            if segs is None:
                if 0 <= oidx < len(comp_cell):
                    return comp_cell[oidx]
                return plans[0].cell
            eps = comp.end_points
            a, b = info.pipe_axes[oidx]
            axis = geometry.sub(b, a)
            l2 = geometry.dot(axis, axis)
            mid = geometry.scale(geometry.add(eps[0].xyz, eps[1].xyz), 0.5)
            t = 0.0 if l2 <= 1e-18 else geometry.dot(
                geometry.sub(mid, a), axis) / l2
            for t0, t1, cell in segs:
                if t0 - 1e-9 <= t <= t1 + 1e-9:
                    return cell
            return segs[-1][2] if t > 0.5 else segs[0][2]

        try:
            subdocs, cells, cut_notes, placed_cuts = split_pages(
                doc, [c[0] for c in cuts], page_of)
        except Exception as exc:
            # 切管执行崩（切点不落管内/子文档文本往返失败）：回退整页，
            # 出图不中断（与下方"归格不一致"回退同款）
            pdf.add_page()
            result = _render_document(doc, options, backend, page_w, page_h,
                                      pdf_path=output_path)
            result.warnings.append(
                f"page split error ({exc}); sheet rendered whole")
            return _with_notes(result)
        warnings.extend(f"page split: {n}" for n in cut_notes)
        if cells != [p.cell for p in plans]:
            # 归格与切片计划不一致（不应发生）：回退整页，保证出图不中断
            pdf.add_page()
            result = _render_document(doc, options, backend, page_w, page_h,
                                      pdf_path=output_path)
            result.warnings.append(
                "page grouping mismatch; sheet rendered whole")
            return _with_notes(result)
    else:
        subdocs = [doc]
    # 落刀点精确键（.4f 重写后的解析值）← (pipe_idx, 计划切点)
    placed_of: dict[tuple[int, Vec3], Vec3] = {}
    for (wp, pipe_idx, _t), placed in zip(cuts, placed_cuts):
        placed_of[(pipe_idx, wp)] = placed

    # 页间断点合成接续声明（声明驱动同通道：箭头 + SEE ISO / SHT n），
    # 幻影件经 neighbour_docs 指向相邻页子文档。
    neighbour_base = dict(options.neighbour_docs or {})
    for k, part in enumerate(subdocs):
        if part is not doc:
            neighbour_base[page_names[k]] = part

    results: list[RenderResult] = []
    for k in range(total):
        plan = plans[k]
        page_deltas: dict[Vec3, Vec2] = {}
        page_pts: set[Vec3] = set()
        cut_here = {pidx for pidx, _a, _b in plan.pieces}
        for cid in plan.comp_ids:
            if cid in cut_here:
                continue                # 被切管只带本页管段端点（下循环）
            for pt in info.pts[cid]:
                page_pts.add(pt)
                if pt in delta:
                    page_deltas[pt] = delta[pt]
        for pidx, wa, wb in plan.pieces:
            for w in (wa, wb):
                page_pts.add(w)
                if w in delta:
                    page_deltas[w] = delta[w]
                elif w not in info.pos:
                    # 内部切点：子文档端点是落刀精确键，显式补 delta（投影仿射）
                    wkey = (pidx, tuple(round(v, 4) for v in w))
                    placed = placed_of.get(wkey)
                    if placed is None:
                        continue
                    pp = pos_of(placed, pidx)
                    base = proj0.raw(placed)
                    page_deltas[placed] = (pp[0] - base[0], pp[1] - base[1])
                    page_pts.add(placed)

        # 页盒（未切件整盒 + 被切管本页段）中心 → 可用窗口中心 = 本页 offset；
        # 盒略超窗口时钳位贴边，防符号余量出界。
        box = None
        for cid in plan.comp_ids:
            if cid in cut_here:
                continue
            box = _union_box(box, info.boxes[cid])
        for pidx, wa, wb in plan.pieces:
            pa, pb = pos_of(wa, pidx), pos_of(wb, pidx)
            box = _union_box(box, (min(pa[0], pb[0]), min(pa[1], pb[1]),
                                   max(pa[0], pb[0]), max(pa[1], pb[1])))
        if box is None:
            box = (usable[0], usable[1], usable[0] + usable[2],
                   usable[1] + usable[3])
        ox = usable[0] + usable[2] / 2 - (box[0] + box[2]) / 2
        oy = usable[1] + usable[3] / 2 - (box[1] + box[3]) / 2
        lo, hi = usable[0] - box[0], usable[0] + usable[2] - box[2]
        if lo <= hi:
            ox = min(max(ox, lo), hi)
        lo, hi = usable[1] - box[1], usable[1] + usable[3] - box[3]
        if lo <= hi:
            oy = min(max(oy, lo), hi)
        offset = (ox, oy)

        conts = [c for c in options.continuations
                 if any(geometry.dist(c.point, pt) <= tol * 4 for pt in page_pts)]
        for wp, nb_cell, pidx, inb in plan.outs:
            nb_no = sheet_no_of.get(nb_cell)
            if nb_no is None:
                continue
            if pidx < 0:
                # 跨格组件接续（短管不切兜底）：无线号/管径引用
                conts.append(Continuation(
                    point=wp, drawing=page_names[nb_no - 1],
                    reference="", inboard=inb, bore=None,
                    sheets=[page_names[nb_no - 1]],
                    sheet_tag=f"SHT {nb_no}"))
                continue
            comp, ref = comps[pidx]
            eps = comp.end_points
            conts.append(Continuation(
                point=placed_of.get((pidx, wp), wp),
                drawing=page_names[nb_no - 1],
                reference=ref or "", inboard=inb,
                bore=eps[0].bore if eps else None,
                sheets=[page_names[nb_no - 1]], sheet_tag=f"SHT {nb_no}"))

        opt = replace(options, continuations=conts,
                      neighbour_docs=dict(neighbour_base))
        pdf.add_page()
        res = _render_document(subdocs[k], opt, backend, page_w, page_h,
                               pdf_path=output_path,
                               chain_preset={"deltas": page_deltas,
                                             "offset": offset,
                                             "skew": proj0.skew,
                                             "skew_shifts": proj0.skew_shifts},
                               sheet_no=k + 1, sheet_total=total)
        if total > 1:
            res.warnings = [f"[SHT {k + 1}] {w}" for w in res.warnings]
        results.append(res)
    return _with_notes(_merge_results(results, output_path))


def _union_box(a, b):
    """Join two (x0, y0, x1, y1) boxes; None passes the other through."""
    if a is None:
        return b
    if b is None:
        return a
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def _merge_results(results: list[RenderResult], output_path: Path) -> RenderResult:
    """Concatenate per-sheet results into one result over the merged PDF."""
    base = results[0]
    return RenderResult(
        pdf_path=output_path,
        page_width_mm=base.page_width_mm,
        page_height_mm=base.page_height_mm,
        welds=[w for r in results for w in r.welds],
        dimensions=[d for r in results for d in r.dimensions],
        cut_pieces=[c for r in results for c in r.cut_pieces],
        bom=[b for r in results for b in r.bom],
        callouts=[c for r in results for c in r.callouts],
        continuations=[c for r in results for c in r.continuations],
        bom_truncated=any(r.bom_truncated for r in results),
        cut_truncated=any(r.cut_truncated for r in results),
        warnings=[w for r in results for w in r.warnings],
        pages=sum(r.pages for r in results),
    )


def render_scene(
    doc: PcfDocument,
    options: RenderOptions | None = None,
) -> tuple[SceneModel, RenderResult]:
    """矢量场景渲染：几何与 render_pdf 同源（同管线同分页），内容层轻量。

    尺寸同源（用户定稿 2026-12-16「只把尺寸同源」）：NTS 模式走同一条
    _render_pdf_nts 1:1 分页管线——同链式布局、同尺寸链、同等级分界侧、
    同分页（多页由 _ScenePager 收集，scene=第 1 页、``pages`` 携带全集）；
    图面占位（BOM 栏 24%/标题栏 16%）不再被 preview 清零——占位即几何，
    清零会让 fit 布局与 PDF 分叉（同 PCF 预览 22037 vs PDF 21656 实锤）。
    preview 标志只控制内容层：预览不画 BOM 表/项号球标/图框/标题栏、
    不构建 BOM/切管数据（轻量纯管线图，fit 墨迹同旧行为）；按比例模式
    仍单页 _render_document（与 render_pdf 的 else 分支同一调用）。
    """
    options = options or RenderOptions()
    page_w, page_h = paper_size(options.paper)
    scene = SceneModel(page_w_mm=page_w, page_h_mm=page_h)
    backend = _SceneBackend(scene)
    if options.not_to_scale:
        pager = _ScenePager(backend, page_w, page_h)
        result = _render_pdf_nts(doc, options, backend, pager,
                                 page_w, page_h, None)
        scenes = pager.pages or [scene]
        if len(scenes) > 1:
            scenes[0].pages = scenes
        return scenes[0], result
    result = _render_document(doc, options, backend, page_w, page_h)
    return scene, result


class _ScenePager:
    """NTS 多页收集的 add_page 垫片：每次翻页新建 SceneModel 并重绑 backend。

    _render_pdf_nts 的翻页只调 ``pdf.add_page()``（绘制全走 backend），
    场景模式传本对象即与 PDF 同管线逐页收集；_SceneBackend 的方法体
    运行时查 ``self.scene``，重绑即时生效。
    """

    def __init__(self, backend: _SceneBackend, page_w: float, page_h: float):
        self._backend = backend
        self._w = page_w
        self._h = page_h
        self.pages: list[SceneModel] = []

    def add_page(self, *args, **kwargs) -> None:
        page = SceneModel(page_w_mm=self._w, page_h_mm=self._h)
        self.pages.append(page)
        self._backend.scene = page


def _draw_pipeline_legend(canvas: _Canvas, colors: dict,
                          x: float, y: float, w: float, h: float,
                          bordered: bool) -> None:
    """合并总图管线图例：色样 + 管线号，占用原材料表栏位。

    行序即管线在合并文档中的顺序（与配色调色板分配同序）。行数超出
    面板高度时截断（合并条数远超行容量时图例本身已失去对照意义）。
    """
    with canvas.tagged("legend"):
        if bordered:
            with canvas.pdf.local_context():
                canvas.pdf.set_line_width(0.3)
                canvas.pdf.rect(x, y, w, h, style="D")
        canvas.text((x + 4, y + 9), "PIPELINES", size=8.0, centred=False)
        row = y + 20
        row_h = 8.5
        for ref, rgb in colors.items():
            if row > y + h - 4:
                break
            with canvas.pdf.local_context():
                canvas.set_draw_color(*rgb)
                canvas.line((x + 4, row), (x + 24, row), width=1.1)
            canvas.text((x + 28, row + 1), ref, size=7.0, centred=False)
            row += row_h


# ---- 外部 DXF 图框 ------------------------------------------------------

_DXF_ACI_RGB = {0: (25, 25, 25), 1: (192, 0, 0), 2: (184, 134, 11),
                3: (0, 128, 0), 4: (0, 128, 128), 5: (0, 0, 205),
                6: (128, 0, 128), 7: (25, 25, 25), 8: (105, 105, 105),
                9: (154, 154, 154), 250: (176, 176, 176), 251: (160, 160, 160),
                252: (140, 140, 140), 253: (120, 120, 120), 254: (90, 90, 90),
                255: (60, 60, 60)}
# ACI 10-249 标准色板（AutoCAD 官方 256 色表，含历史遗留不规则值；
# 来源 ezdxf DXF_DEFAULT_COLORS / Purdue 色表）
_DXF_ACI_RGB.update({
    10: (255, 0, 0), 11: (255, 127, 127), 12: (165, 0, 0), 13: (165, 82, 82),
    14: (127, 0, 0), 15: (127, 63, 63), 16: (76, 0, 0), 17: (76, 38, 38),
    18: (38, 0, 0), 19: (38, 19, 19), 20: (255, 63, 0), 21: (255, 159, 127),
    22: (165, 41, 0), 23: (165, 103, 82), 24: (127, 31, 0), 25: (127, 79, 63),
    26: (76, 19, 0), 27: (76, 47, 38), 28: (38, 9, 0), 29: (38, 23, 19),
    30: (255, 127, 0), 31: (255, 191, 127), 32: (165, 82, 0), 33: (165, 124, 82),
    34: (127, 63, 0), 35: (127, 95, 63), 36: (76, 38, 0), 37: (76, 57, 38),
    38: (38, 19, 0), 39: (38, 28, 19), 40: (255, 191, 0), 41: (255, 223, 127),
    42: (165, 124, 0), 43: (165, 145, 82), 44: (127, 95, 0), 45: (127, 111, 63),
    46: (76, 57, 0), 47: (76, 66, 38), 48: (38, 28, 0), 49: (38, 33, 19),
    50: (255, 255, 0), 51: (255, 255, 127), 52: (165, 165, 0), 53: (165, 165, 82),
    54: (127, 127, 0), 55: (127, 127, 63), 56: (76, 76, 0), 57: (76, 76, 38),
    58: (38, 38, 0), 59: (38, 38, 19), 60: (191, 255, 0), 61: (223, 255, 127),
    62: (124, 165, 0), 63: (145, 165, 82), 64: (95, 127, 0), 65: (111, 127, 63),
    66: (57, 76, 0), 67: (66, 76, 38), 68: (28, 38, 0), 69: (33, 38, 19),
    70: (127, 255, 0), 71: (191, 255, 127), 72: (82, 165, 0), 73: (124, 165, 82),
    74: (63, 127, 0), 75: (95, 127, 63), 76: (38, 76, 0), 77: (57, 76, 38),
    78: (19, 38, 0), 79: (28, 38, 19), 80: (63, 255, 0), 81: (159, 255, 127),
    82: (41, 165, 0), 83: (103, 165, 82), 84: (31, 127, 0), 85: (79, 127, 63),
    86: (19, 76, 0), 87: (47, 76, 38), 88: (9, 38, 0), 89: (23, 38, 19),
    90: (0, 255, 0), 91: (127, 255, 127), 92: (0, 165, 0), 93: (82, 165, 82),
    94: (0, 127, 0), 95: (63, 127, 63), 96: (0, 76, 0), 97: (38, 76, 38),
    98: (0, 38, 0), 99: (19, 38, 19), 100: (0, 255, 63), 101: (127, 255, 159),
    102: (0, 165, 41), 103: (82, 165, 103), 104: (0, 127, 31), 105: (63, 127, 79),
    106: (0, 76, 19), 107: (38, 76, 47), 108: (0, 38, 9), 109: (19, 88, 23),
    110: (0, 255, 127), 111: (127, 255, 191), 112: (0, 165, 82), 113: (82, 165, 124),
    114: (0, 127, 63), 115: (63, 127, 95), 116: (0, 76, 38), 117: (38, 76, 57),
    118: (0, 38, 19), 119: (19, 88, 28), 120: (0, 255, 191), 121: (127, 255, 223),
    122: (0, 165, 124), 123: (82, 165, 145), 124: (0, 127, 95), 125: (63, 127, 111),
    126: (0, 76, 57), 127: (38, 76, 66), 128: (0, 38, 28), 129: (19, 88, 88),
    130: (0, 255, 255), 131: (127, 255, 255), 132: (0, 165, 165), 133: (82, 165, 165),
    134: (0, 127, 127), 135: (63, 127, 127), 136: (0, 76, 76), 137: (38, 76, 76),
    138: (0, 38, 38), 139: (19, 88, 88), 140: (0, 191, 255), 141: (127, 223, 255),
    142: (0, 124, 165), 143: (82, 145, 165), 144: (0, 95, 127), 145: (63, 111, 127),
    146: (0, 57, 76), 147: (38, 66, 126), 148: (0, 28, 38), 149: (19, 88, 88),
    150: (0, 127, 255), 151: (127, 191, 255), 152: (0, 82, 165), 153: (82, 124, 165),
    154: (0, 63, 127), 155: (63, 95, 127), 156: (0, 38, 76), 157: (38, 57, 126),
    158: (0, 19, 38), 159: (19, 28, 88), 160: (0, 63, 255), 161: (127, 159, 255),
    162: (0, 41, 165), 163: (82, 103, 165), 164: (0, 31, 127), 165: (63, 79, 127),
    166: (0, 19, 76), 167: (38, 47, 126), 168: (0, 9, 38), 169: (19, 23, 88),
    170: (0, 0, 255), 171: (127, 127, 255), 172: (0, 0, 165), 173: (82, 82, 165),
    174: (0, 0, 127), 175: (63, 63, 127), 176: (0, 0, 76), 177: (38, 38, 126),
    178: (0, 0, 38), 179: (19, 19, 88), 180: (63, 0, 255), 181: (159, 127, 255),
    182: (41, 0, 165), 183: (103, 82, 165), 184: (31, 0, 127), 185: (79, 63, 127),
    186: (19, 0, 76), 187: (47, 38, 126), 188: (9, 0, 38), 189: (23, 19, 88),
    190: (127, 0, 255), 191: (191, 127, 255), 192: (82, 0, 165), 193: (124, 82, 165),
    194: (63, 0, 127), 195: (95, 63, 127), 196: (38, 0, 76), 197: (57, 38, 126),
    198: (19, 0, 38), 199: (28, 19, 88), 200: (191, 0, 255), 201: (223, 127, 255),
    202: (124, 0, 165), 203: (145, 82, 165), 204: (95, 0, 127), 205: (111, 63, 127),
    206: (57, 0, 76), 207: (66, 38, 76), 208: (28, 0, 38), 209: (88, 19, 88),
    210: (255, 0, 255), 211: (255, 127, 255), 212: (165, 0, 165), 213: (165, 82, 165),
    214: (127, 0, 127), 215: (127, 63, 127), 216: (76, 0, 76), 217: (76, 38, 76),
    218: (38, 0, 38), 219: (88, 19, 88), 220: (255, 0, 191), 221: (255, 127, 223),
    222: (165, 0, 124), 223: (165, 82, 145), 224: (127, 0, 95), 225: (127, 63, 111),
    226: (76, 0, 57), 227: (76, 38, 66), 228: (38, 0, 28), 229: (88, 19, 88),
    230: (255, 0, 127), 231: (255, 127, 191), 232: (165, 0, 82), 233: (165, 82, 124),
    234: (127, 0, 63), 235: (127, 63, 95), 236: (76, 0, 38), 237: (76, 38, 57),
    238: (38, 0, 19), 239: (88, 19, 28), 240: (255, 0, 63), 241: (255, 127, 159),
    242: (165, 0, 41), 243: (165, 82, 103), 244: (127, 0, 31), 245: (127, 63, 79),
    246: (76, 0, 19), 247: (76, 38, 47), 248: (38, 0, 9), 249: (88, 19, 23),
})
_DXF_DASH_MM = {"CENTER": (3.6, 1.2), "DASHED": (2.4, 1.2),
                "HIDDEN": (2.4, 1.2), "PHANTOM": (3.2, 1.0),
                "DOT": (0.7, 1.2), "DASHDOT": (3.2, 1.0)}


def _draw_dxf_frame(canvas, entities: list, page_w: float,
                    page_h: float) -> None:
    """重放外部 DXF 图框实体（CAD y 向上 → 页面坐标 y 向下整体翻转）。

    线/圆/弧/折线/SOLID 填充照画；文字用 _set_font_for（CJK 自动切
    字体），DXF 基线锚与 fpdf text 基线锚一致，角度直接同值传入
    （DXF 与 fpdf rotation 视觉同为逆时针为正，无需 y 翻转补偿）。
    """
    pdf = canvas.pdf
    for ent in entities:
        t = ent.get("t")
        rgb = None
        raw_rgb = ent.get("rgb")
        if isinstance(raw_rgb, (list, tuple)) and len(raw_rgb) == 3:
            # 420 真彩（与 62 并存时优先）
            try:
                rgb = tuple(min(255, max(0, int(v))) for v in raw_rgb)
            except (TypeError, ValueError):
                rgb = None
        if rgb is None:
            try:
                rgb = _DXF_ACI_RGB.get(int(ent.get("c", 7) or 7),
                                       (25, 25, 25))
            except (TypeError, ValueError):
                rgb = (25, 25, 25)
        lt = str(ent.get("lt", "")).upper()
        dash_gap = _DXF_DASH_MM.get(lt)
        canvas.set_draw_color(*rgb)
        with (pdf.local_context() if dash_gap else nullcontext()):
            if dash_gap:
                pdf.set_dash_pattern(dash=dash_gap[0], gap=dash_gap[1])
            try:
                lw_mm = max(0.05, min(2.11,
                                       float(ent.get("lw", 0.25))))
            except (TypeError, ValueError):
                lw_mm = 0.25
            pdf.set_line_width(lw_mm)
            if t == "l":
                p = ent["p"]
                canvas.line((p[0], page_h - p[1]),
                            (p[2], page_h - p[3]), width=lw_mm)
            elif t == "c":
                cx, cy, r = ent["p"]
                if r > 0:
                    canvas.circle((cx, page_h - cy), r, width=lw_mm)
            elif t == "a":
                cx, cy, r, a0, a1 = ent["p"]
                if r > 0:
                    if a1 <= a0:
                        a1 += 360.0
                    n = max(6, min(96, int((a1 - a0) / 4.0) + 1))
                    prev = None
                    for k in range(n + 1):
                        ang = math.radians(a0 + (a1 - a0) * k / n)
                        pt = (cx + r * math.cos(ang),
                              cy + r * math.sin(ang))
                        if prev is not None:
                            canvas.line((prev[0], page_h - prev[1]),
                                        (pt[0], page_h - pt[1]), width=lw_mm)
                        prev = pt
            elif t == "p":
                v = ent.get("v", [])
                pts = [(v[k], page_h - v[k + 1])
                       for k in range(0, len(v) - 1, 2)]
                if len(pts) >= 2:
                    for qa, qb in zip(pts, pts[1:]):
                        canvas.line(qa, qb, width=lw_mm)
                    if ent.get("o"):
                        canvas.line(pts[-1], pts[0], width=lw_mm)
            elif t == "s":
                v = ent.get("v", [])
                pts = [(v[k], page_h - v[k + 1])
                       for k in range(0, len(v) - 1, 2)]
                if len(pts) >= 3:
                    if ent.get("w"):
                        pdf.set_fill_color(255, 255, 255)
                    else:
                        pdf.set_fill_color(*rgb)
                    pdf.polygon(pts, style="F")
            elif t == "t":
                s = str(ent.get("s", ""))
                if not s:
                    continue
                px, py = ent["p"][0], page_h - ent["p"][1]
                h_mm = float(ent.get("h", 2.5) or 2.5)
                rot = float(ent.get("r", 0.0) or 0.0)
                ha = int(ent.get("ha", 0) or 0)
                hint = str(ent.get("f", "") or "")
                pdf.set_text_color(*rgb)
                # DXF 41 宽度因子：水平字符缩放（percent）。fpdf 量宽不随
                # stretching 变，右对齐/居中退进按拉伸后宽度自算；画完还原
                # 100（fpdf 文字状态不随字体重置）。场景后端 set_stretching
                # 把因子记进 SceneItem.wf（widths/ink 同步缩放），预览回放
                # PIL 仿射真压缩、Tk 逐字符步进压缩间距（2026-12-24 定稿）。
                try:
                    wf = float(ent.get("wf", 1.0) or 1.0)
                except (TypeError, ValueError):
                    wf = 1.0
                stretch = 100.0 * wf if 0.1 <= wf <= 10.0 else 100.0
                can_stretch = hasattr(pdf, "set_stretching") and stretch != 100.0
                draw_scale = stretch / 100.0 if can_stretch else 1.0
                # DXF rotation 与 fpdf rotation 视觉同为逆时针为正（90°=
                # 从下往上读），直接同值传入；此前取负的"y 翻转补偿"把
                # 竖排文字调头了 180°。右对齐的宽度退进旋转坐标沿基线退。
                size = max(3.0, h_mm * 2.835)
                _set_font_for(pdf, s, size, hint=hint)
                # 字号 cap 语义补偿：DXF 40 字高=大写字母高（AutoCAD/
                # ezdxf 同口径 scale=字高/字体cap），fpdf 字号=em 全字格
                # → 按当前字体实际 cap 比率放大字号使大写字母≈字高
                # （曾直接 em=字高，全版文字系统性偏小 ~30%）
                cap_r, desc_r = _font_box_ratio(pdf)
                if 0.2 < cap_r < 1.05:
                    size = max(3.0, size / cap_r)
                    _set_font_for(pdf, s, size, hint=hint)
                em_mm = size / 2.835
                cap_mm = cap_r * em_mm
                desc_mm = desc_r * em_mm
                # va 基线反推：文字盒沿局部 up（字身升起方向）从基线延展
                # cap、反向延展 desc，valign 指盒贴对齐点的边——TOP 基线
                # 在点下方 cap、BOTTOM 上方 desc、MIDDLE 下移 cap/2（HQSH
                # 实测 dy=+0.5h=cap/2，非 (cap−desc)/2）；偏移量随 rot
                # 沿文字局部 up 旋转（HQSH 3 条 rot=90+TOP 竖排文字）。
                # 基线按当前字体实际度量；配合字号 cap 补偿后 TOP 基线
                # 恰落回 DXF 组码 10 的基线真值
                va = int(ent.get("va", 0) or 0)
                if va:
                    off = cap_mm if va == 3 else -desc_mm if va == 1 \
                        else cap_mm * 0.5
                    th = math.radians(rot)
                    px += math.sin(th) * off
                    py += math.cos(th) * off
                w0 = pdf.get_string_width(s)
                if can_stretch:
                    pdf.set_stretching(stretch)
                if ha == 2:
                    with pdf.rotation(rot, px, py):
                        pdf.text(px - w0 * draw_scale, py, s)
                else:
                    if ha == 1:
                        px -= w0 * (draw_scale - 1.0) / 2.0
                    canvas.text((px, py), s, size=size,
                                angle=rot, centred=(ha == 1), hint=hint)
                if can_stretch:
                    pdf.set_stretching(100.0)
                pdf.set_text_color(0, 0, 0)


def _render_document(
    doc: PcfDocument,
    options: RenderOptions,
    backend,
    page_w: float,
    page_h: float,
    pdf_path: Path | None = None,
    chain_preset: dict | None = None,
    sheet_no: int = 0,
    sheet_total: int = 0,
) -> RenderResult:
    """chain_preset（NTS 1:1 分页路径）：{"deltas": 全点平移表, "offset": 本页
    平移}。给定时跳过 fit/链式/warp，直接按测量遍结果摆件；sheet_no/total
    进标题栏 SHEET 字段并给焊点/BOM/切割件打页号。"""
    warnings: list[str] = []

    # ---- layout regions -------------------------------------------------
    # BOM 栏/标题栏占位不再受 preview 清零（用户定稿 2026-12-16「只把尺寸
    # 同源」）：占位即图面几何——清零会让预览的 fit 布局/尺寸链/等级分界
    # 侧与 PDF 分叉（同 PCF 预览 22037 vs PDF 21656 实锤）。预览仍不画
    # 表格/图框本体（绘制层照旧按 preview 跳过），只共享空间占位。
    # 图框布局统一解析（图幅设置：面板固定 mm 定位；None=默认布局）
    border, bom_rect, title_rect, draw_region = _sheet_layout(
        page_w, page_h, options)
    spread = max(0.4, min(3.0, options.balloon_spread))
    canvas = _Canvas(backend, bounds=draw_region, spread=spread)

    comps = _drawable_comps(doc)
    if not comps:
        raise ValueError("document contains no drawable components")

    all_points = [p.xyz for comp, _ in comps for p in comp.all_points()]

    # 设备管口（END-CONNECTION-EQUIPMENT 伪组件）：管口点属于本图画面，
    # 纳入投影范围；画法见 _draw_equipment_connections。
    equip_recs = [rec for pipeline in doc.pipelines
                  for rec in pipeline.components
                  if rec.type == "END-CONNECTION-EQUIPMENT"]
    all_points += [p.xyz for rec in equip_recs for p in rec.co_ords]

    # 分图幻影件：邻图断点紧邻零件的关键点纳入投影/NTS 变形范围，幻影与本图共用
    # 同一投影（含非比例伸缩）。只影响画面，不进 BOM/切割清单/避让集合。
    for pxyz in _phantom_points(doc, options):
        all_points.append(pxyz)

    projector = Projector(options)
    reducer_runs = _reducer_runs(doc)

    # 搭积木链式布局（示意模式）：位置由拓扑走链决定；失败回退 warp。
    # 分页路径（chain_preset）已带测量遍结果，这里只落位不再布局。
    # 45° 平面管前置视觉 shear：链式（preset/直接布局）两路都在布局前
    # 与测量遍同条件应用；非链式回退 warp 时走下方后置逻辑（含 warp 判定）。
    if options.not_to_scale:
        if chain_preset is not None:
            # 分页页遍：skew 基准必须与测量遍一致。45° 平面管被分到别页时，
            # 本页子文档 comps 判定不出 shear 条件——若跳过，raw 基准与 delta
            # 表错位，整段管线/符号/尺寸画到页外百万毫米（SL5-22221 XV-22225
            # 立管段实锤：skew 位移 169 万 mm）。preset 直接下发测量遍系数。
            # 局部 shear 版（2026-12-16）：全局 skew 恒 0，下发的是
            # skew_shifts（叠画 45° 段远端的相对位移表，世界键）。
            if chain_preset.get("skew"):
                projector.skew = chain_preset["skew"]
                projector._axis_dirs_cache = None
            if chain_preset.get("skew_shifts"):
                projector.skew_shifts.update(chain_preset["skew_shifts"])
                # 表变更：派生点插值缓存随之失效
                projector._skew_shift_cache = {}
        else:
            _apply_view_skew(projector, comps, options, doc)
    chain = None
    floored = False
    chain_on = False
    if chain_preset is not None:
        chain_on = True
        projector.scale = 1.0
        projector.offset = chain_preset["offset"]
        projector.point_offsets.update(chain_preset["deltas"])
        projector.offset_nearest = True
        projector.nearest_local_scale = True
    else:
        projector.fit(all_points, draw_region)
        if options.not_to_scale and len(all_points) > 1:
            try:
                # 超幅：直管/腿档位按缩放比收缩重摆（符号端点对刚性，打包层只压管线
                # 边），缩放比累计迭代到装得下；档位触底仍超幅时才整体兜底缩（含符号，
                # rigid off）。
                pipe_scale = 1.0
                chain = _chain_layout(projector, doc, comps, draw_region)
                for _ in range(4):
                    if chain is None or chain[2] >= 0.98:
                        break
                    pipe_scale *= chain[2]
                    if pipe_scale < 0.15:
                        pipe_scale = 0.15
                        floored = True
                    chain = _chain_layout(projector, doc, comps, draw_region,
                                          pipe_scale=pipe_scale,
                                          rigid_symbols=not floored)
                    if floored:
                        break
            except Exception as exc:
                # 失败必须可见：静默回退会让"链式没生效"伪装成布局缺陷
                chain = None
                warnings.append(f"chain layout failed ({exc}); fell back to warp")
        chain_on = chain is not None and bool(chain[0])
    if chain_on:
        if chain_preset is None:
            projector.point_offsets.update(chain[0])
            # 符号恒定：正常收敛（打包层只压管线边）时 schematic_scale=1.0，符号端点对
            # 不缩、绘制尺寸不变；仅触底兜底时整体同缩保持自洽。未映射派生点走最近点
            # 平移回退。
            projector.schematic_scale = chain[2] if floored else 1.0
            projector.offset_nearest = True
            # σ 回退与分页 preset 路径同开：纯平移插值下两个锚点各自沿不同
            # 最近点段插平移（水平管段 vs 立管段），平移差叠上 raw 干净方向
            # 会把尺寸线甩歪（PSV12012 预览 1021/76 甩 7~9°，PDF 因 preset
            # 路径 σ+snap 贴回管点而干净）。开 σ 后派生点同样能过 snap 三
            # 门槛贴回映射点，预览与 PDF 回退行为一致。
            projector.nearest_local_scale = True
            if chain[1]:
                warnings.append(chain[1])
        # 偏心变径：小端连通侧整体平移到符号出口（按 skey 正算的小端中点，与 warp
        # 通道同一机制）。链式只把变径两端摆上主轴，偏心量由这里叠加，下游管线从
        # 符号小端中点续走。
        for k, dv in _eccentric_small_side_offsets(
                projector, doc, comps, reducer_runs,
                proportional=False).items():
            prev = projector.point_offsets.get(k)
            if prev is not None:
                projector.point_offsets[k] = _v2_add(prev, dv)
    # 孤件图（非链式且内容只有一个跨度）：fit 会铺满图框把两端点拉开，
    # 用示意档位定下的缩放（single_span_scale）在收尾处重新居中
    single_span_scale = None

    def _recenter_at(scale):
        projected = [projector.raw(p) for p in all_points]
        xs_ = [p[0] for p in projected]
        ys_ = [p[1] for p in projected]
        cx_ = (max(xs_) + min(xs_)) / 2
        cy_ = (max(ys_) + min(ys_)) / 2
        rx_, ry_, rw_, rh_ = draw_region
        projector.scale = scale
        projector.offset = (rx_ + rw_ / 2 - cx_ * scale,
                            ry_ + rh_ / 2 - cy_ * scale)

    if chain_preset is None and not chain_on and options.not_to_scale and len(all_points) > 1:
        # Fixed-count iteration: warp targets depend on page scale and vice versa,
        # so refit a few times; deterministic for same model and options.
        tiny_world = _NTS_TINY_INCHES / coord_to_inch_factor(doc.units_coords)
        # 零件示意尺寸：直管件区间固定映射为符号自然图面长度，伸缩只由直管吸收
        # （见 _fitting_symbol_targets）；偏心变径的偏心量区间仍按真实比例保护。
        keep = _eccentric_offset_pairs(doc, reducer_runs)
        sym_targets = _fitting_symbol_targets(comps, min_mm=options.nts_min_mm)
        # 只有直管/短管参与非比例伸缩；弯头腿和其他零件保持刚性。
        centrelines = [(comp.end_points[0].xyz, comp.end_points[1].xyz)
                       for comp, _ref in comps
                       if classify(comp.type, comp.skey) == "PIPE" and len(comp.end_points) >= 2]
        skew_segments = _skew_segments(
            centrelines, all_points, geometry.model_tolerance(doc),
            coord_to_inch_factor(doc.units_coords))
        # 单跨度内容（孤立一个阀门/一根直管）：fit 会把整图放大铺满图框，
        # 符号是固定尺寸但两端点被拉到数百毫米开外（看起来"端点被拉开"）；
        # 而 warp 与 fit 互为输入还会几何发散（实测每迭代 ×4.2）。这类
        # 文档没有"段"可压伸——按示意档位把这一段定死，再用原缩放居中
        # （不放大），一次成型。
        n_spans = max(len({round(p[ax], 6) for p in all_points}) - 1
                      for ax in range(3))
        if n_spans < 2:
            rigid = _skew_rigid_spans(projector, skew_segments, tiny_world,
                                      options.nts_min_mm, options.nts_max_mm)
            s0 = projector.scale
            projector.warp = _build_nts_warp(
                all_points, s0, options.nts_min_mm, options.nts_max_mm,
                tiny_world, keep, rigid, sym_targets)
            single_span_scale = s0
            _recenter_at(s0)
        prev_scale = None
        for _ in range(_NTS_ITERATIONS if n_spans >= 2 else 0):
            rigid = _skew_rigid_spans(projector, skew_segments, tiny_world,
                                      options.nts_min_mm, options.nts_max_mm)
            projector.warp = _build_nts_warp(
                all_points, projector.scale,
                options.nts_min_mm, options.nts_max_mm, tiny_world, keep,
                rigid, sym_targets)
            projector.fit(all_points, draw_region)
            if prev_scale is not None and projector.scale > prev_scale * 4.0:
                # 兜底：仍有发散迹象（大于一倍档位跨度的孤立段）就彻底放弃
                # warp，宁可图示比例失真也不让图面被放大成灾
                projector.warp = None
                projector.fit(all_points, draw_region)
                break
            prev_scale = projector.scale

    # Flat 45-degree runs project vertical like a riser; tilt them off vertical so the
    # sheet reads (checked through the projector as configured, warp included). 链式
    # 布局已在上方前置应用（_apply_view_skew，布局前基准一致）；此处为非
    # 链式/按比例路径的后置应用——同走局部版（叠画 45° 段远端位移，
    # 全图轴恒正），位移注入后重 fit。
    skew_deg = max(0.0, min(20.0, options.skew_deg))
    if not chain_on and skew_deg:
        _apply_view_skew(projector, comps, options, doc)
        projector.fit(all_points, draw_region)
    if single_span_scale is not None:
        # 上面（或 skew 分支）的 fit 又把孤件铺满图框了：恢复示意档位缩放，
        # 否则符号虽不拉伸、两个端点仍被拉到一两百毫米开外
        _recenter_at(single_span_scale)

    draw_centre = (draw_region[0] + draw_region[2] / 2,
                   draw_region[1] + draw_region[3] / 2)

    flange_face_pts = _flange_faces(doc)
    if not chain_on and not projector.proportional:
        # 正算偏心变径后，小端连通侧整体接到符号 EXIT；变径自身不偏移。
        # 按比例模式不走 SKEY 符号（手绘梯形两端即真实端点），无需平移。
        projector.point_offsets = _eccentric_small_side_offsets(
            projector, doc, comps, reducer_runs,
            proportional=projector.proportional)
    if not projector.proportional:
        # 小端后直接出图时无下游管件携带平移，接续线也要从符号 EXIT 接出；只改
        # 图面锚点，标注仍打印 PCF 声明坐标（按比例下即声明坐标的真实投影）。
        projector.point_offsets.update(_continuation_eccentric_offsets(
            projector, doc, options.continuations, reducer_runs,
            proportional=projector.proportional))
    if not chain_on and not projector.proportional:
        # 等比符号端面带动连接点（仅示意模式）：管端修剪、焊点吸附、尺寸 goalpost
        # 都随符号实际端面走（端点/尺寸计算"考虑 skey"的统一通道）；按比例模式符号
        # 本就铺满端点无需平移；链式布局已产出全点位置表，二者取一。
        projector.point_offsets.update(_symbol_face_offsets(
            projector, doc, comps, reducer_runs, flange_face_pts))
    # 空 skey 支管挂点（TESO）：件不画，但支管端 BRANCH1-POINT 停在建模挂点
    # 偏距处（页面上约一个示意腿长）会悬空——把 BRANCH1 吸附到主管挂点
    # CENTRE-POINT 的图面位置：支管直接长到主管中心线，其上的焊点随同
    # 一世界点落到主管上（用户定稿 2026-12）。同点键在 point_offsets 通道
    # 上叠加（链式/按比例两路都走这段）。挂点处焊点画法走三态定稿（用户
    # 2026-12-18「按支管口一侧算」：本图实心/邻图空心环/全套无不画，见
    # 焊点循环与空心环段），跨图双写两侧各自编号照常，接图短管已由
    # _tie_in_geometry_present 因挂点件存在而省略。
    # (挂点 CENTRE, 支管端 BRANCH1) 世界点对：挂点焊双写去重与空心环三态
    # 判定用（焊点循环）
    stub_pairs: list[tuple[Vec3, Vec3]] = []
    # 断口分流判据（取代旧 200mm 距离门槛；用户定稿 2026-12-18「要确定
    # 不拉错，而不是设 200 保护」——双峰之间的 AA-36051 斜腿 341mm 曾
    # 漏网）。命中任一即断口/接缝如实画不吸附：①挂点件自身是接缝双写
    # 副本（CONTINUATION / MATERIAL-LIST EXCLUDE，PHWS-22915 三通指纹，
    # 本体材料归对侧）；②BRANCH1 命中长跨焊缝端点（两端距 >300 的 WELD
    # 记录=跨管线坐标系错位断口，412 图双峰定稿 _WELD_GAP_BREAK_MM）。
    # 其余挂点示意腿一律吸附拉到主管（吸附会把 BRANCH1 共享世界键上的
    # 真实管端连坐拖走，所以断口必须挡在键平移之前）。
    stub_break_pts: list[Vec3] = []
    for c, _r in comps:
        if classify(c.type, c.skey) != "WELD":
            continue
        w_ends = [p.xyz for p in c.end_points]
        if (len(w_ends) == 2
                and geometry.dist(w_ends[0], w_ends[1]) > _WELD_GAP_BREAK_MM):
            stub_break_pts.extend(w_ends)
    for comp, _ref in comps:
        if not _stub_anchor_component(comp):
            continue
        if not comp.centre_points or not comp.branch1_points:
            continue
        # stub_pairs 无条件收集（三态判定不受吸附分流影响）
        stub_pairs.extend((comp.centre_points[0].xyz, b.xyz)
                          for b in comp.branch1_points)
        if comp.is_continuation_copy() or comp.material_excluded():
            continue
        target = projector.page(comp.centre_points[0].xyz)
        for b in comp.branch1_points:
            if any(geometry.dist(b.xyz, p) <= 1e-6 for p in stub_break_pts):
                continue
            dv = _v2_sub(target, projector.page(b.xyz))
            if _v2_len(dv) <= 1e-6:
                continue
            prev = projector.point_offsets.get(b.xyz)
            projector.point_offsets[b.xyz] = (
                _v2_add(prev, dv) if prev is not None else dv)

    # ---- symbol pass -----------------------------------------------------
    _FLANGE_BANDS.clear()      # 每张图重置接带注册表（焊点吸附用）
    _FLANGE_WELDS.clear()
    _SWF_MARKED.clear()        # 每张图重置 SWF 承插标记去重集
    _FLANGE_BAND_CACHE.clear()  # 接带计算缓存同图失效（proj 偏移已定型）
    # 管架定向管段缓存按图重置：它以 id(proj) 为键，批量渲染时新 Projector 可能
    # 复用已释放对象的 id，命中残留缓存会把管架对到别的图的管段上。
    _PIPE_RUNS_CACHE.clear()
    # 符号生长避让：先登记所有非管件的页坐标占位点（含尚未绘制的），
    # 供 _growth_room 判断每个零件两端还有多少可生长空间。
    _NONPIPE_PAGE_PTS.clear()
    for comp, _ref in comps:
        if classify(comp.type, comp.skey) in ("PIPE", "WELD", "BOLT", "GASKET"):
            continue
        ecc = (classify(comp.type, comp.skey) == "REDUCER"
               and reducer_is_eccentric(comp.type, comp.skey))
        for p in comp.all_points():
            _NONPIPE_PAGE_PTS.append(
                (projector.page(p.xyz,
                                apply_offset=(not ecc) or getattr(
                                    projector, "offset_nearest", False)),
                 id(comp)))
    # 骑管撑长表已随链式布局消费完毕：清掉防跨图 id 复用误命中
    # （_RIDER_EDGE 键为模型坐标，残留永不误命中，留给绘制锚点查询）
    _RIDER_EXTRA.clear()
    olet_header_pts = _olet_header_points(doc)
    olet_branch_conn = _olet_branch_connected(doc)
    flange_bar_mm = max(1.0, options.flange_bar_mm)
    anchors: dict[int, Vec2] = {}
    # 仪表位号圈只在此收集，画在标注链最末（callouts 之后）统一放置
    instrument_tags: list[tuple[Vec2, Component]] = []
    gasket_block_tasks: list = []
    # SW 端口 SWF 承插标记任务同链收集：组件循环只收集，延后到垫片方块
    # 之后统一画（端口层是唯一贴 SWF 通道，端口/焊缝分离定稿
    # 2026-12-17）
    swf_tasks: list = []
    # 变径「大X小」就地标签同链收集：标注链最末统一避让放置
    bore_tags: list[tuple[Vec2, Vec2, str, float]] = []
    # 接图/终点坐标盒子（tags, 锚点, 文字行, 图心）同链收集：延后到
    # 全部幻影/示意虚线画完后统一 place（见 flush 处注释）
    junction_boxes: list[tuple[tuple[str, ...], Vec2, list[str], Vec2]] = []
    pcolors = options.pipeline_colors or {}
    # 管线分色开（合并图）时直管/符号跟随管线色，不染红蓝（用户定稿 2026-12-17）
    projector.pipeline_colors = bool(pcolors)
    for idx, (comp, ref) in enumerate(comps):
        # 语义标签：直管段按管线号（拆图/分图按 run 定位），其余元件按
        # UCI（缺省退回序号）。中间两位带 ITEM-CODE/描述：GUI 预览悬停
        # 提示用；末位带文档序号（0 基 enumerate）供建模预览点选零件定
        # 位（直管也要能拾取，故统一追加）；PDF 出图后端原样忽略。
        tag = (("pipe", ref) if classify(comp.type, comp.skey) == "PIPE"
               else ("component", comp.uci or str(idx)))
        tag = tag + (comp.item_code or "", comp.description or "", str(idx))
        try:
            with canvas.tagged(*tag):
                rgb = pcolors.get(ref or "")
                if rgb is not None:
                    canvas.set_draw_color(*rgb)
                    canvas.pdf.set_text_color(*rgb)
                anchor = _draw_component(canvas, projector, comp, doc,
                                         flange_face_pts, flange_bar_mm,
                                         olet_header_pts, olet_branch_conn,
                                         reducer_runs, instrument_tags,
                                         bore_tags, gasket_block_tasks,
                                         swf_tasks, task_rgb=rgb)
        except Exception as exc:  # defensive: a bad record must not kill the sheet
            warnings.append(f"component {idx} ({comp.type}): not drawn ({exc})")
            anchor = None
        if anchor is not None:
            anchors[idx] = anchor
    if pcolors:
        # 公共件（设备管口/接图块/图框/图例）恢复黑色
        canvas.set_draw_color(0, 0, 0)
        canvas.pdf.set_text_color(0, 0, 0)

    if equip_recs:
        _draw_equipment_connections(canvas, projector, equip_recs, comps,
                                    draw_centre, doc, options)

    if options.open_marks:
        # 建模预览开放端口标记（2026-12-28 定稿「改回圆、统一灰圆大小，
        # 去心点」）：活动点橙圆粗线（下一零件落位指示），其余开放端灰
        # 细圆；半径统一 1.5、不带心点（黑点与焊点同款极易混淆）。tags
        # ("openend", 标签, 序号) 供 GUI 点选。标记画在全部管件之后
        # （不被遮挡）；不进 segments（纯拾取点）
        for _oi, _mk in enumerate(options.open_marks):
            _pt, _label = _mk[0], _mk[1]
            _active = bool(_mk[2]) if len(_mk) > 2 else False
            pg = projector.page(tuple(_pt))
            with canvas.tagged("openend", str(_label), str(_oi)):
                if _active:
                    canvas.circle(pg, 1.5, width=0.4,
                                  color=(230, 126, 34))
                else:
                    canvas.circle(pg, 1.5, width=0.4,
                                  color=(150, 150, 150))

    # 缓坡管注释：图面按不斜画，管旁注坡度三角 + 实测比例（检测窗口
    # 1:1000~1:100，见 symbols_draw._draw_slope_tags 顶部注释）
    _draw_slope_tags(canvas, projector, comps)

    # 等级分界（仅非比例模式）：连接件（焊点/螺栓/垫片/管接）两侧
    # PIPING-SPEC 不同的接点，连接件处标尺寸界线式的长分界线 + 两侧等级号。
    # 示意模式下焊缝两侧本是同一根线，等级换了图上完全看不出来（用户
    # 定稿 2026-12-15）。这里只登记任务（定锚点/管轴/跨向）；落笔延后到
    # 尺寸与变径标签之后——分界线长度要按实测越过尺寸带的墨迹，等级号
    # 也要避让它们。
    spec_break_tasks = _draw_spec_breaks(projector, comps, doc)

    # MESSAGE 纯标注（不占位——不进组件集/分页规划/避让集合；分页由
    # splitmerge 记录件跟随最近实组件归页）：只收集，标注链最末统一
    # place 放置（见仪表圈后的绘制段）。
    message_notes: list[tuple[Vec2, list[str], str]] = []
    for pipeline in doc.pipelines:
        for comp in pipeline.components:
            if classify(comp.type, comp.skey) != "MESSAGE":
                continue
            text = (comp.get("TEXT") or comp.get("MESSAGE") or "").strip()
            if not text or not comp.co_ords:
                continue
            lines = [seg.strip() for seg in text.split("$") if seg.strip()]
            if lines:
                message_notes.append(
                    (projector.page(comp.co_ords[0].xyz), lines,
                     comp.uci or "message"))

    # ---- welds (dots only) ------------------------------------------------
    # Numbered balloons live in the weld-tracking overlay, not on the sheet; every
    # weld's page position is still captured here so the weld-map upload has an anchor.
    welds = derive_welds(doc, detect_ffw=options.detect_ffw,
                         spool_key=options.spool_key)
    # 自动号快照：GUI 改号/导入后就地刷 tags 时，用它还原未覆盖点
    auto_numbers = {weld_key(w): w.number for w in welds}
    # 编号覆盖（预览点击改号/导入 JSON）：就地替换编号，允许重复；
    # 未覆盖的焊点保持派生自动号 1..N
    apply_number_overrides(welds, options.weld_number_overrides)
    weld_positions: list[WeldPosition] = []
    weld_dots: list[Vec2] = []
    weld_tol = geometry.model_tolerance(doc)
    # TEE-STUB 挂点焊画法三态定稿（用户 2026-12-18「按支管口一侧算」，
    # 取代旧"CENTRE 侧画环/BRANCH1 侧跳环"规则）：挂点常双写两条 WELD
    # 记录（CENTRE/BRANCH1 各一，当一个算），画法只看支管口（BRANCH1）
    # 一侧——本图有记录 = BRANCH1 侧那条画实心；记录在邻图/全套没有时
    # CENTRE 侧记录也不画（画法交给焊点循环后的空心环段）。因此 CENTRE
    # 侧双写记录一律跳画；编号/焊点表/CSV 照常双记（定稿 2026-12-18）。
    stub_skip_keys: set[str] = set()
    if stub_pairs:
        stub_tol = weld_tol * 4
        for w in welds:
            for c, _b in stub_pairs:
                if geometry.dist(w.xyz, c) <= stub_tol:
                    stub_skip_keys.add(weld_key(w))
                    break
    for weld in welds:
        # 长跨焊缝（两端相距远超容差，PHWR-22915 实锤 500mm）圆心取第
        # 一端点——master 侧接头，焊点坐标本来就在立管上（用户定稿
        # 2026-12：焊点下面直接连三通，跨距是坐标错位不是直管）；世界
        # 中点走最近点回退会被无关近邻抢锚（弯头端点 239.66mm < 焊缝两
        # 端 250mm）插到离图面几何 17.5mm 的空中。链式折叠后第一端点恰
        # 在立管底。常规焊缝两端共点，退化为原行为。
        if (weld.end0 is not None and weld.end1 is not None
                and geometry.dist(weld.end0, weld.end1) > weld_tol):
            dot = projector.page(weld.end0)
        else:
            dot = projector.page(weld.xyz)
        # 焊点吸附：落在"端点重合法兰"接带簇里的焊点，吸附到法兰焊端
        # （模型上焊口与阀面挤在几毫米内，投影后落在空隙区——应落在带上）
        for top, exitp, uu in _FLANGE_BANDS:
            d = _v2_sub(dot, top)
            s = d[0] * uu[0] + d[1] * uu[1]
            lat = abs(d[0] * -uu[1] + d[1] * uu[0])
            band_len = _v2_len(_v2_sub(exitp, top))
            if -1.5 <= s <= band_len + 1.0 and lat < 2.0:
                dot = exitp
                break
        else:
            # 非重合法兰：焊点吸附到焊端锚点（与管端吸附同一焊接点）
            for w in _FLANGE_WELDS:
                if _v2_len(_v2_sub(dot, w)) < 1.5:
                    dot = w
                    break
        weld_dots.append(dot)
        wkey = weld_key(weld)
        # 标签附 weld_key：预览单击焊点改号按键定位，重复编号也能区分；
        # 尾附自动号——改号后 GUI 免重渲染即可还原/再改
        if options.show_welds and wkey not in stub_skip_keys:
            # 三态定稿（用户 2026-12-18「按支管口一侧算」）：挂点 CENTRE
            # 侧双写记录跳画（stub_skip_keys），BRANCH1 侧画实心；虚线
            # "示意焊"已废。weld_positions 双记不受影响（编号/焊点表/CSV
            # 照常）
            with canvas.tagged("weld", weld.number, wkey,
                               auto_numbers.get(wkey, weld.number)):
                _draw_weld_symbol(canvas, projector, weld, dot, doc)
        nps = format_bore(weld.bore, doc.units_bore) if weld.bore else "?"
        weld_positions.append(WeldPosition(
            number=weld.number, label=weld.label, joint=weld.joint, nps=nps,
            x_mm=round(dot[0], 2), y_mm=round(dot[1], 2),
            world_x=weld.x, world_y=weld.y, world_z=weld.z,
            pipeline=weld.pipeline, description=weld.description,
            neighbors=" | ".join(weld.neighbors),
            uci=weld.uci or "",
            spool=weld.spool, notes=weld.notes,
            sheet=f"p{sheet_no}" if sheet_no else "",
        ))

    # ---- 螺栓组标记（建模预览专用；出图不画）------------------------------
    # BOLT 记录图面零绘制是既有定稿（语料同款）：这里只在预览画字母 B
    # 指示自动落库螺栓的位置（第一片法兰出端，见 writer._auto_bolts），
    # 让建模时一眼看到等级螺栓命中的对接组。
    if options.bolt_marks:
        for comp in doc.real_components():
            if classify(comp.type, comp.skey) != "BOLT":
                continue
            cos = comp.co_ords
            if not cos:
                continue
            bpt = projector.page(cos[0].xyz)
            with canvas.tagged("boltmark",
                               comp.get("COMPONENT-IDENTIFIER") or ""):
                canvas.text(bpt, "B", size=7.0)

    # ---- 挂点焊空心环三态 --------------------------------------------------
    # 三态定稿（用户 2026-12-18「按支管口一侧算」）的后两态：本图 BRANCH1
    # 侧无 WELD 记录时——①记录在邻图（跨图双写，焊点的家在别处）画空心
    # 描边环提示：无编号、不进焊点表、不可点击；②邻图也都没有 = 不画。
    # 单图渲染拿不到整套文档（neighbour_docs 为空），无从判"没有"，保守
    # 画空心提示。环画在 BRANCH1 页面位（吸附后=主管挂点位，断口分流时
    # 留在真实支管位）；circle 不进评分集，不扰动布局。环与实心焊点同
    # 尺寸（r=0.7，1.4mm 直径）。
    if stub_pairs and options.show_welds:
        neighbour_weld_pts: list[Vec3] = []
        if options.neighbour_docs:
            for nd in options.neighbour_docs.values():
                if nd is doc:
                    continue
                for pipe in nd.pipelines:
                    for ncomp in pipe.real_components():
                        if classify(ncomp.type, ncomp.skey) != "WELD":
                            continue
                        neps = ncomp.end_points
                        if len(neps) >= 2:
                            neighbour_weld_pts.append(
                                geometry.midpoint(neps[0].xyz, neps[-1].xyz))
                        elif neps:
                            neighbour_weld_pts.append(neps[0].xyz)
                        elif ncomp.co_ords:
                            neighbour_weld_pts.append(ncomp.co_ords[0].xyz)
        for c, b in stub_pairs:
            if any(geometry.dist(w.xyz, b) <= stub_tol for w in welds):
                continue  # 本图支管口有记录：焊点循环已画实心，不画环
            # 记录存在性扩到挂点对两侧：S3D 有把挂点 WELD 写在主管贴点
            # （CENTRE）而非支管口的形态（500-FW-GPP1 实锤 17/20——只查
            # BRANCH1 会误判「整套无记录」，挂点焊图面空标记）。CENTRE 侧
            # 有记录=挂点焊存在，画环表达；两侧整套都无才不画
            if options.neighbour_docs:
                has = (any(geometry.dist(w.xyz, c) <= stub_tol
                           for w in welds)
                       or any(geometry.dist(p, b) <= stub_tol
                              or geometry.dist(p, c) <= stub_tol
                              for p in neighbour_weld_pts))
                if not has:
                    continue  # 整套文档两侧都无记录：不画
            canvas.circle(projector.page(b), 0.7, width=0.2)

    # ---- spool labels + field-weld tags (hybrid mode) ----------------------
    if options.spool_key:
        _draw_spool_annotations(canvas, projector, comps, anchors, doc,
                                options.spool_key, welds, draw_centre)

    # ---- notes (before dims/callouts so both route around the block) -------
    if options.notes:
        _draw_notes(canvas, options.notes, draw_region)

    # ---- NOT TO SCALE stamp (registered early so callouts route around) ----
    if options.not_to_scale:
        with canvas.tagged("furniture"):
            _draw_nts_stamp(canvas, draw_region)

    # ---- continuations (before dims/callouts: they are the bigger blocks) ---
    # 分图（同管线断开）→ 邻图紧邻零件虚线幻影 + SEE ISO/SHT/坐标标注；跨管线
    # 接点（不同线号）→ 虚线示意短管 + SEE ISO 对方线号/坐标标注。
    drawn_continuations: list[Continuation] = []
    for cont in options.continuations:
        if not cont.label:
            continue
        with canvas.tagged("cont", cont.reference):
            if _junction_kind(doc, cont, options) == "line":
                _draw_line_tie_in(canvas, projector, cont, doc, options,
                                  draw_centre, junction_boxes)
            else:
                _draw_continuation(canvas, projector, cont, doc, options,
                                   draw_centre, junction_boxes)
                _draw_phantom_mate(canvas, projector, doc, cont, options)
        drawn_continuations.append(cont)
        if not cont.resolved:
            names = " / ".join(reference_names(cont.reference)) or cont.reference
            warnings.append(
                f"continuation at {_coordinate_text(cont.point, doc, options)} "
                f"is labelled from the PCF's own reference ({names}) "
                "-- no drawing in this render set owns the other side of that "
                "joint")

    # ---- END-POSITION 终点坐标（纯声明驱动，无几何判断、无接续线）----------
    # PCF 用 END-POSITION-OPEN/CLOSED 声明终点：按声明点直接标坐标块；与接图点
    # 重合时不重复（接图块里已带同一份坐标行）。
    tol_end = geometry.model_tolerance(doc)
    for point in _declared_end_positions(doc):
        if any(geometry.dist(point, c.point) <= tol_end
               for c in drawn_continuations):
            continue
        _draw_end_position(canvas, projector, point, doc, options,
                           draw_centre, junction_boxes)

    # ---- dimensions --------------------------------------------------------
    dimensions: list[Dimension] = []
    if options.show_dimensions:
        # 接图点入链补桩（含分页接缝）：单页路径接点=开放端 LINE END 同点
        # 去重无副作用；NTS 分页路径接缝两侧子文档链在此闭合（用户定稿
        # 2026-12-17——连续标注跨页分段后接缝段落两页各配一档）。
        dimensions = infer_dimensions(
            doc, extra_ends=[c.point for c in options.continuations])
        if options.dims_sidecar:
            sidecar_entries, sidecar_err = load_sidecar(options.dims_sidecar)
            if sidecar_err:
                warnings.append(sidecar_err)
            dimensions, sidecar_warns = merge_with_sidecar(
                dimensions, sidecar_entries)
            warnings.extend(sidecar_warns)
        # 链连续：共享端点的相邻档继承同一偏移方向（_plan_best_dim 对该
        # 方向的候选直接采用），链条沿一条 offset 直线连续分档，不逐档各
        # 自选边。偏心变径两端地标分居大小端轴线（轴向同位、横向差一个
        # 偏心量），round-3 键对不上——ecc_alias 把腿档的键别名到变径档
        # 的端面（小端面/大端投影点），链在变径处不断；聚组重排让变径档
        # 先于共享端点的腿档绘制（见 _chain_reducer_groups）。

        def end_key(p: Vec3) -> tuple:
            return tuple(round(v, 3) for v in p)

        draw_dims = [d for d in dimensions if not d.suppressed]
        ecc_alias: dict[tuple, tuple] = {}
        ecc_face: dict[tuple, tuple] = {}
        for c in draw_dims:
            if not c.coaxial:
                continue
            for d in draw_dims:
                if d is c:
                    continue
                for end in (d.p_from, d.p_to):
                    # 同轴档两端面相距一个体长（轴向），同一腿端可能同时
                    # 落进两端面的别名圈——取最近端面；末位覆盖会把小端
                    # 腿端错归到大端面，本体档那头被当成自由端、文本错
                    # 站已连接端（PSV12012 的 76 站 RED SM 端）。
                    near_key, near_d = None, None
                    for face in (c.p_from, c.p_to):
                        dist = geometry.dist(face, end)
                        # dist=0（腿档端恰在端面上）也归到该端面自身：
                        # 排除它会把精确共面的端错归到另一端面，端点
                        # 共享计数失真（15077 的 89 自由端被当成被接）。
                        if dist <= _ECC_ALIAS_MM \
                                and (near_d is None or dist < near_d):
                            near_key, near_d = end_key(face), dist
                    if near_key is not None:
                        ecc_alias[end_key(end)] = near_key
                        # 反查：面键 → 腿端键。变径档自身绘制时据此查到
                        # 已画腿档注册的方向（landmark 分居大小端轴线、
                        # 键不精确相等时 kf/ckf/kt/ckt 全部落空）。
                        ecc_face.setdefault(near_key, end_key(end))
        chain_dirs: dict[tuple, Vec2] = {}
        # 链分组（共线档归组，见 _dim_chains）：同一 leg 的档共享端点（经
        # 偏心别名归一）且原始投影近平行，归为一组——组内先画成功者定链
        # 线，成员直接继承归线，不再经端点键跨档注册/查询；warp/符号布局
        # 逐点位移让 landmark 页面点带横向散布，归线后整条链严格共线共方
        # 向（15077 链排实测）。拐角折线链跨方向被近平行测试排除、独立
        # 定线。绘制序不变（扁平循环逐档画，画布墨迹演化与分组前一致）。
        ordered = _chain_reducer_groups(draw_dims)
        dim_group: dict[int, int] = {}
        # 斜管段模式（用户定稿 2026-12-12）：共线 off-axis 档组（≥2 档，
        # 2105-DWH-31052 实锤 8 档 45° 斜管每档一个分解盒堆满图面）改为
        # 整段画一个正投影盒（段端点分量），组内档位照常沿线连续标注
        # （链机制对斜向同样生效：共线组、prefer 同侧、链线归线）。单档
        # 斜管不是"段"——维持逐档分解盒现状，避免同跨度双重标注。
        skew_members: dict[int, list[Dimension]] = {}
        inch_f = coord_to_inch_factor(doc.units_coords)
        # 弯头外引导边（用户定稿 2026-12-13）：腿端与管件端点精确共享，
        # 匹配容差 = 模型容差 ×2，只兜浮点/别名圈。
        fit_tol = geometry.model_tolerance(doc) * 2.0
        for gi, members in enumerate(_dim_chains(ordered, projector,
                                                 ecc_alias)):
            for d in members:
                dim_group[id(d)] = gi
            if len(members) >= 2:
                # 链 off-axis 判定取组内任一成员（链共线，判定应一致；
                # 组首只是绘制序，小档首时轴分量投影低于可见阈值会把
                # 整组误踢出沿线模式——111 兜底档不再生成后 K6 组首换成
                # 18 小档、93 大档被踢去画单档盒实锤）。任一档跨 ≥2 轴
                # 即整组走沿线+整段盒。
                if any(
                        len(_span_axes(projector, m.p_from,
                                       tuple(t - f for f, t in
                                             zip(m.p_from, m.p_to)),
                                       inch_f)) >= 2
                        for m in members):
                    skew_members[gi] = members
        # 注：链组内不再按跨度重排。组内先画档经 _plan_best_dim 的 raw
        # 方向归线（尺寸线方向=被测线段理想投影方向，精确无散布），定出
        # 的链线天然精确，后画档归线即整链共线——谁先画方向都准，重排
        # 失去必要性（曾为小档先定歪线加过跨度降序重排，统一 raw 归线
        # 后删除）。
        group_line: dict[int, tuple[Vec2, Vec2]] = {}

        def canon(k: tuple) -> tuple:
            return ecc_alias.get(k, k)

        # 整段盒已表达跨度的沿线档抑制（用户定稿 2026-12-18）：斜管段组
        # 画整段正投影盒后，盒分量（X/Y/Z 各腿）即该跨度的完整标注；若
        # 组内某档两端恰=盒两端（典型=首尾总长档，trim-V11002B/L4 的 128
        # 与盒 37/53/111 同跨度并存实锤），沿线再标一遍是重复——从绘制
        # 与端点共享计数里剔除。分段档（端点各异）不受影响；单档斜管本
        # 就走逐档盒、不在 skew_members，天然不命中。匹配用原始 end_key
        #（盒端点=组内档端点）：过 canon 会被端面别名圈误归——仪表EP1
        # 距终点 22mm 落进总长档端面别名圈，106 档被误当成盒跨度而丢失
        #（FL4 实锤）。同一端点的多来源声明可差 ~0.0005mm（FL4 终点
        # 143/142 实锤），round(3) 键会失配——用 fit_tol 容差配对。
        box_spans: list[tuple[Vec3, Vec3]] = []
        for members in skew_members.values():
            d0 = members[0]
            u = tuple(t - f for f, t in zip(d0.p_from, d0.p_to))
            ul = math.sqrt(u[0] ** 2 + u[1] ** 2 + u[2] ** 2)
            if ul < 1e-9:
                continue
            u = (u[0] / ul, u[1] / ul, u[2] / ul)
            pts = [p for d in members for p in (d.p_from, d.p_to)]
            ts = [sum((p[i] - pts[0][i]) * u[i] for i in range(3))
                  for p in pts]
            p_lo = pts[ts.index(min(ts))]
            p_hi = pts[ts.index(max(ts))]
            delta = tuple(t - f for f, t in zip(p_lo, p_hi))
            if len(_span_axes(projector, p_lo, delta, inch_f)) < 2:
                continue  # 没画盒的组（跨轴不足）不抑制任何沿线档
            box_spans.append((p_lo, p_hi))

        def _same_pt(a: Vec3, b: Vec3) -> bool:
            return all(abs(x - y) <= fit_tol for x, y in zip(a, b))

        def _in_box_span(d: Dimension) -> bool:
            pf, pt = d.p_from, d.p_to
            return any((_same_pt(pf, lo) and _same_pt(pt, hi))
                       or (_same_pt(pt, lo) and _same_pt(pf, hi))
                       for lo, hi in box_spans)

        # outside 短跨文本站位（用户定稿 2026-12）：预扫描端点共享——
        # 经偏心别名归一后被 ≥2 档共享的端与邻档连接，不再是本档的
        # "起点/末端"。按实际自由端站位：a 端自由站 a 端（near）；a 端
        # 被接、b 端自由站 b 端（far）；两端都被接站中点外侧引线（mid，
        # 不占任何一端——连续链中间档惯例）。只影响 outside 形式，inline/
        # leader 文本本就嵌线中点不站端。文本位置不进偏移侧评分。
        end_use: dict[tuple, int] = {}
        for d in draw_dims:
            if _in_box_span(d):
                continue
            for k in (canon(end_key(d.p_from)), canon(end_key(d.p_to))):
                end_use[k] = end_use.get(k, 0) + 1

        for dim in ordered:
            kf, kt = end_key(dim.p_from), end_key(dim.p_to)
            ckf, ckt = canon(kf), canon(kt)
            if _in_box_span(dim):
                continue
            prefer = (chain_dirs.get(kf)
                      or chain_dirs.get(ckf)
                      or chain_dirs.get(kt)
                      or chain_dirs.get(ckt)
                      or chain_dirs.get(ecc_face.get(kf, kf))
                      or chain_dirs.get(ecc_face.get(kt, kt)))
            line = group_line.get(dim_group.get(id(dim), -1))
            free_from = end_use.get(ckf, 0) <= 1
            free_to = end_use.get(ckt, 0) <= 1
            text_pos = ("near" if free_from
                        else ("far" if free_to else "mid"))
            # 只有将走 _draw_offset_box 的档才算弯头外方向（用户定稿
            # 2026-12-13）：轴对齐档不进盒分支，不花全组件扫描。
            box = dim_group.get(id(dim), -1) not in skew_members
            d_delta = tuple(t - f for f, t in zip(dim.p_from, dim.p_to))
            avoid_from = avoid_to = None
            if (box and not dim.text
                    and len(_span_axes(projector, dim.p_from, d_delta,
                                       inch_f)) >= 2):
                ul = (d_delta[0] ** 2 + d_delta[1] ** 2
                      + d_delta[2] ** 2) ** 0.5
                if ul > 1e-9:
                    uf = tuple((dim.p_to[i] - dim.p_from[i]) / ul
                               for i in range(3))
                    avoid_from = _fitting_avoid_dirs(comps, dim.p_from, uf,
                                                     fit_tol)
                    avoid_to = _fitting_avoid_dirs(comps, dim.p_to,
                                                   tuple(-c for c in uf),
                                                   fit_tol)
            ok, direction, dim_line = _draw_dimension(
                canvas, projector, dim,
                doc.units_coords, draw_centre,
                prefer=prefer, chain_line=line, text_pos=text_pos,
                box=box, avoid_from=avoid_from, avoid_to=avoid_to)
            if not ok:
                warnings.append(
                    f"dimension {dim.landmark_from} -> {dim.landmark_to} "
                    f"({dim.computed_text(doc.units_coords)}) too small to draw "
                    f"-- it is in the sidecar but not on the sheet")
                continue
            if direction is not None:
                chain_dirs.setdefault(kf, direction)
                chain_dirs.setdefault(kt, direction)
                gi = dim_group.get(id(dim), -1)
                if gi >= 0 and dim_line is not None and gi not in group_line:
                    group_line[gi] = dim_line

        # 斜管段整段正投影盒：段端点 = 组首档起点 → 组末档终点（世界端
        # 点严格共线、各档同向叠加，段跨必然仍 off-axis）。档位先画完，
        # 盒腿评分看得见档位线/文本，避开它们；盒腿文本 = 段总分量。
        # 端点不取 members[0]/[-1]：_chain_reducer_groups 把变径档重排到
        # 组首，首档未必是链几何端点（DWH-31052 段盒从 RED LG 起步、丢
        # 掉 BRANCH CL→RED LG 的 52mm）——组内世界端点投影到链方向取
        # 两端极值，才是整段的真实边界。
        for members in skew_members.values():
            d0 = members[0]
            u = tuple(t - f for f, t in zip(d0.p_from, d0.p_to))
            ul = (u[0] ** 2 + u[1] ** 2 + u[2] ** 2) ** 0.5
            if ul < 1e-9:
                continue
            u = tuple(v / ul for v in u)
            pts = [p for d in members for p in (d.p_from, d.p_to)]
            ts = [sum((p[i] - pts[0][i]) * u[i] for i in range(3))
                  for p in pts]
            p_from = pts[ts.index(min(ts))]
            p_to = pts[ts.index(max(ts))]
            delta = tuple(t - f for f, t in zip(p_from, p_to))
            axes = _span_axes(projector, p_from, delta, inch_f)
            if len(axes) < 2 or is_slope_pipe(delta):
                # 坡度管（Z 向微坡 ≤50‰）不画整段分解盒（用户定稿
                # 2026-12-24）——成员照旧沿线连续标注
                continue
            seg = Dimension(id="", kind="auto", p_from=p_from, p_to=p_to,
                            landmark_from=members[0].landmark_from,
                            landmark_to=members[-1].landmark_to)
            # 段端点 = 腿端（与所连弯头/管件精确共点）：两端虚线引导边
            # 固定画在弯头外那侧（用户定稿 2026-12-13）。
            avoid_from = _fitting_avoid_dirs(comps, p_from, u, fit_tol)
            avoid_to = _fitting_avoid_dirs(comps, p_to,
                                           tuple(-c for c in u), fit_tol)
            _draw_offset_box(canvas, projector, seg, delta, axes,
                             doc.units_coords, draw_centre,
                             DEFAULT_OFFSET_MM,
                             avoid_from=avoid_from, avoid_to=avoid_to)

    # 等级分界落笔（优先级 = 尺寸后，用户定稿 2026-12-16「还是改成
    # 避让尺寸 优先级改到尺寸后」）：分界线长度按尺寸墨迹实测越过尺寸
    # 带；等级号避让尺寸线/数字（含变径标签前的全部墨迹），被占时沿
    # 管轴滑档。变径标签/球标在其后，避让等级号墨迹。
    _draw_spec_break_marks(canvas, spec_break_tasks)

    # ---- callouts -----------------------------------------------------------
    # 预览不出 BOM 表/切割表/球标，构建它们是纯浪费：整段短路
    if options.preview:
        bom_rows: dict = {}
        cut_pieces: list[CutPiece] = []
        pipe_labels: dict[int, str] = {}
    else:
        bom_rows = _build_bom(doc, comps)
        cut_pieces = build_cutlist(doc)
        if sheet_no:
            for piece in cut_pieces:
                piece.sheet = f"p{sheet_no}"
        pipe_labels = {c.comp_index: c.label
                       for c in cut_pieces if c.comp_index is not None}
    # 变径「大X小」就地标签：固定跨向抬 gap 原位绘制、登记墨迹框——
    # 位置权威，让后画的球标/仪表圈避它（用户定稿：不是标签避别人）；
    # 放在球标之前，球标 place_label 评分即见其框
    for tag_anchor, tag_along, tag_text, tag_gap in bore_tags:
        _draw_bore_tag(canvas, projector, tag_anchor, tag_along, tag_text,
                       gap=tag_gap)

    callouts: list[Callout] = []
    if options.show_bom and not options.preview:
        # 预览不出 BOM 表，项号球标无对照意义（管材切名/材料项号一并跳过）
        callouts = _draw_callouts(canvas, projector, comps, anchors,
                                  bom_rows, pipe_labels, draw_centre,
                                  every_instance=options.balloon_every_instance,
                                  weld_dots=weld_dots,
                                  tolerance=geometry.model_tolerance(doc) * 4)

    # 垫片接点 FLSO 方块统一延后画（白 wipe 退线必须压过全部组件本体）：
    # 文档序垫片先画时，后画的弯头/三通本体会把白 wipe 重绘盖掉，管线
    # 退到方块根部的间隙消失。
    for gtask_comp, gtask_eps, gtask_bar, gtask_cc, grgb in gasket_block_tasks:
        # 延后画在恢复黑色之后，按收集时的管线色重上色（否则端口方块
        # 在合并总图配色下恒黑，与本线断色）
        if pcolors:
            canvas.set_draw_color(*(grgb or (0, 0, 0)))
        if not gtask_cc:
            _draw_gasket_mate_blocks(canvas, projector, doc, gtask_comp,
                                     gtask_eps, gtask_bar)
    # SW 端口 SWF 承插标记统一延后画（组件循环只收集）。端口层是唯一
    # 贴 SWF 的通道（端口/焊缝分离定稿 2026-12-17，焊点路径只画焊点）；
    # 同一接缝双码贴由 _draw_swf_block 去重集兜底，一个承插接缝只贴一枚
    for swf_at, swf_u, swf_h, swf_run3, swf_wp, srgb in swf_tasks:
        if pcolors:
            canvas.set_draw_color(*(srgb or (0, 0, 0)))
        _draw_swf_block(canvas, projector, swf_at, swf_u, swf_h,
                        swf_run3, swf_wp)
    if pcolors:
        canvas.set_draw_color(0, 0, 0)

    # ---- 接图/终点盒子延后统一放置（球标后、仪表圈前）------------------------
    # 时序盲区修复：同 cont 循环内盒子先 place、幻影/示意虚线后画，评分时
    # 虚线不在集合里，盒子才"拉回来"压线（CWS-30002 19 处后画虚线穿盒实锤）。
    # 优先链（用户定稿）：材料球标 > 接图盒 > 仪表圈——盒子排球标后放，
    # 评分看全虚线/尺寸线段（尺寸线不避盒子，必须盒子避尺寸）与球标/变
    # 径标签框（label_boxes），无处干净时放宽窗拉长引线找空白。
    for tags, anchor, lines, dc in junction_boxes:
        with canvas.tagged(*tags):
            _place_box_callout(canvas, anchor, lines, dc)

    # 仪表位号圈统一延后放置（标注链最末，先于图框家具）：尺寸线/球标
    # 引线/接图虚线都已登记 segments 或 label_boxes，place_label 避让
    # 可见完整标注几何——随件绘制时只看得见文档序在前的线段，圈会叠上
    # 画在其后的阀体；尺寸线与球标引线也不避让已放圈，故须放最后
    for tag_anchor, tag_comp in instrument_tags:
        _draw_instrument_tag(canvas, tag_anchor, tag_comp)

    # MESSAGE 纯标注统一延后放置（标注链最末，仪表圈之后——优先级最低
    # 的纯注释）：尺寸线/球标引线/接图盒/仪表圈都已登记 segments 或
    # label_boxes，place_label 避让可见完整标注几何；引线从 CO-ORDS 锚
    # 点拉到文字盒边，白底垫底盖住线头。
    for note_anchor, note_lines, note_uci in message_notes:
        # 宽度度量按内容选字体（中文黑体），与绘制通道同源
        longest = max(note_lines, key=len)
        _set_font_for(canvas.pdf, longest, _MSG_FONT)
        text_w = max(canvas.pdf.get_string_width(s) for s in note_lines)
        cap = _cap_height_mm(_MSG_FONT)
        line_h = cap + 0.5
        w = text_w + 1.6
        h = len(note_lines) * line_h + 1.0
        # away_from 取锚点正下方虚拟点：自然方向即正上方（图纸惯例），
        # 拥挤时放置器自动换斜向/侧向
        centre = canvas.place_label(note_anchor, w, h,
                                    _v2_add(note_anchor, (0.0, 20.0)),
                                    # 文字盒宽（长注释可逾 20mm），下限必须
                                    # 盖过盒对角半径——否则锚点侧向落在盒
                                    # 内，引线无处可画（圈径小无此问题）
                                    min_leader=math.hypot(w / 2, h / 2) + 1.0,
                                    avoid_geometry=True,
                                    clearance=_CALLOUT_CLEARANCE_MM)
        d = _v2_sub(centre, note_anchor)
        ln = _v2_len(d)
        with canvas.tagged("component", note_uci):
            if ln > 1e-9:
                u = (d[0] / ln, d[1] / ln)
                t_x = (w / 2) / abs(u[0]) if abs(u[0]) > 1e-9 else math.inf
                t_y = (h / 2) / abs(u[1]) if abs(u[1]) > 1e-9 else math.inf
                t_edge = min(t_x, t_y)
                if ln > t_edge:
                    edge = _v2_add(centre, _v2_scale(u, -t_edge))
                    canvas.line(note_anchor, edge, width=0.15)
            with canvas.pdf.local_context():
                canvas.pdf.set_fill_color(255, 255, 255)
                canvas.pdf.polygon([(centre[0] - w / 2, centre[1] - h / 2),
                                    (centre[0] + w / 2, centre[1] - h / 2),
                                    (centre[0] + w / 2, centre[1] + h / 2),
                                    (centre[0] - w / 2, centre[1] + h / 2)],
                                   style="F")
            for i, s in enumerate(note_lines):
                y = centre[1] + (i - (len(note_lines) - 1) / 2) * line_h \
                    + cap / 2
                canvas.text((centre[0], y), s, size=_MSG_FONT)

    # ---- furniture ----------------------------------------------------------
    # 预览模式仍画北向标/注释/NTS 戳（图面内容），只跳过图框/BOM/切割表/标题栏
    # 等图纸家具。
    with canvas.tagged("furniture"):
        # _draw_north_arrow 内部按象限把整体包围盒平移贴角（四象限
        # 统一距绘图区左/上边线 4mm），朝左不压线、朝右不悬空
        _draw_north_arrow(canvas, projector, draw_region)
    # 合并总图管线图例：预览画在图例栏（无框，不进 furniture——GUI 回放
    # 只重画指北针/NTS，图例要作为普通图元随缩放走）；PDF 走下方带框面板
    if options.pipeline_colors and options.preview and bom_rect:
        with canvas.tagged("legend"):
            _draw_pipeline_legend(canvas, options.pipeline_colors,
                                  x=bom_rect[0] + 10, y=bom_rect[1] + 4,
                                  w=bom_rect[2] - 8, h=bom_rect[3] - 8,
                                  bordered=False)
    bom_truncated = cut_truncated = False
    bom_parts = 1                   # 面板总片数（含主图页），_draw_bom_panel 返回
    cont_pages = 0                  # 函数级初始化：预览跳过家具块也要算总页数
    if not options.preview:
        if options.frame_entities:
            _draw_dxf_frame(canvas, options.frame_entities, page_w, page_h)
        else:
            _draw_border(canvas, page_w, page_h, border)
            if options.show_bom and bom_rect:
                _draw_frame_divider(canvas, page_w, page_h, border)
        if options.show_bom and bom_rect:
            bom_truncated, cut_truncated, bom_parts = _draw_bom_panel(
                canvas, bom_rows, cut_pieces, welds, doc,
                x=bom_rect[0], y=bom_rect[1], w=bom_rect[2], h=bom_rect[3],
                show_cut_table=options.show_cut_table,
                bom_ratios=options.bom_col_ratios,
                cut_ratios=options.cut_col_ratios,
                divider=options.bom_cut_divider,
                font_pt=options.bom_font_pt,
                bom_title_pt=options.bom_title_font_pt or 0.0,
                cut_title_pt=options.cut_title_font_pt or 0.0)
        elif options.pipeline_colors and bom_rect:
            # 合并总图：原材料表栏位改画管线图例（带框面板，几何同 BOM 面板）
            _draw_pipeline_legend(canvas, options.pipeline_colors,
                                  x=bom_rect[0], y=bom_rect[1],
                                  w=bom_rect[2], h=bom_rect[3],
                                  bordered=True)
        if bom_truncated or cut_truncated:
            which = " & ".join(name for name, hit in
                               (("BOM", bom_truncated), ("CUT LIST", cut_truncated)) if hit)
            warnings.append(f"{which} truncated on the sheet -- continued on "
                            "the following sheet(s)")
            _draw_overflow_warning(canvas, draw_region, which)
        if options.frame_entities:
            _draw_title_fields_only(
                canvas, doc, options, page_w, page_h,
                (sheet_no, sheet_total) if sheet_total > 1 else None,
                border=border)
        else:
            _draw_title_block(canvas, doc, options, x=title_rect[0],
                              y=title_rect[1], w=title_rect[2],
                              h=title_rect[3], border=border,
                              sheet=(sheet_no, sheet_total)
                              if sheet_total > 1 else None)

        # 材料表满自动续页：图框/标题栏沿用本页 SHEET 号，图面区留白并标明
        # "材料表接上页"，BOM/切割面板从截断处继续画（项号/球标跨页对齐）
        if (bom_truncated or cut_truncated) and options.show_bom and bom_rect:
            pdf = canvas.pdf
            for j in range(1, bom_parts):
                pdf.add_page()
                if options.frame_entities:
                    _draw_dxf_frame(canvas, options.frame_entities,
                                    page_w, page_h)
                else:
                    _draw_border(canvas, page_w, page_h, border)
                    if options.show_bom and bom_rect:
                        _draw_frame_divider(canvas, page_w, page_h, border)
                canvas.text(((draw_region[0] + draw_region[2]) / 2,
                             (draw_region[1] + draw_region[3]) / 2),
                            "MATERIAL LIST CONTINUED FROM PREVIOUS SHEET",
                            size=8.0)
                _draw_bom_panel(
                    canvas, bom_rows, cut_pieces, welds, doc,
                    x=bom_rect[0], y=bom_rect[1], w=bom_rect[2], h=bom_rect[3],
                    show_cut_table=options.show_cut_table,
                    bom_ratios=options.bom_col_ratios,
                    cut_ratios=options.cut_col_ratios, part=j,
                    divider=options.bom_cut_divider,
                    font_pt=options.bom_font_pt,
                    bom_title_pt=options.bom_title_font_pt or 0.0,
                    cut_title_pt=options.cut_title_font_pt or 0.0)
                if options.frame_entities:
                    _draw_title_fields_only(
                        canvas, doc, options, page_w, page_h,
                        (sheet_no, sheet_total) if sheet_total > 1 else None,
                        border=border)
                else:
                    _draw_title_block(
                        canvas, doc, options, x=title_rect[0],
                        y=title_rect[1], w=title_rect[2], h=title_rect[3],
                        border=border,
                        sheet=(sheet_no, sheet_total)
                        if sheet_total > 1 else None)
            cont_pages = bom_parts - 1

    bom_lines = [
        BomLine(item=str(r["item"]), description=r["description"], nps=r["nps"],
                cls=r["class"], qty=r["qty"], length_in=round(r["length_in"], 3),
                weight=round(r["weight"], 3),
                ucis=";".join(sorted(r["_ucis"])), code=r["code"],
                sheet=f"p{sheet_no}" if sheet_no else "")
        for r in sorted(bom_rows.values(), key=lambda r: _item_sort_key(r["item"]))
    ]

    return RenderResult(
        pdf_path=pdf_path,
        page_width_mm=page_w,
        page_height_mm=page_h,
        welds=weld_positions,
        dimensions=dimensions,
        cut_pieces=cut_pieces,
        bom=bom_lines,
        callouts=callouts,
        continuations=drawn_continuations,
        bom_truncated=bom_truncated,
        cut_truncated=cut_truncated,
        warnings=warnings,
        # 本次调用的物理页数（图面页 1 + BOM 续页）——分页循环逐页调用时
        # sheet_total 是全局总页数，并入 pages 会被 _merge_results 求和成
        # total²（PSV12012 规划 3 页曾报 9 页）
        pages=1 + cont_pages,
    )


# ---------------------------------------------------------------------------
# Spool annotations (hybrid distance-split mode)


# The sheet's reading size, in points: set by the fab/spool label (the mark a fabricator
# must read first); dimension values and title-block entries held to the same size.
_SHEET_FONT = 8.0

# Whitespace a spool label must keep from any drawn line, in page mm before spread:
# not intersecting is not enough -- a box that grazes a centreline reads as crowded.
_CONT_FONT = 5.2
_CONT_CAP = _cap_height_mm(_CONT_FONT)
_CONT_STUB_MM = 5.5          # how far the run is carried past the hand-off
_CONT_PAD_MM = 1.1           # padding inside the block
_CONT_LINE_MM = 2.6          # line pitch inside the block
_CONT_CLEARANCE_MM = 1.6     # whitespace the block keeps from drawn geometry


def _place_box_callout(canvas: _Canvas, anchor: Vec2, lines: list[str],
                       draw_centre: Vec2) -> None:
    """接图/终点坐标盒子盒体共通绘制：place 选位→白底框→文字→引线。

    三处盒体（分图接续/跨管线接点/END-POSITION）原是同款代码；抽出
    供就地路径与主流程延后 flush 共用。max_radius=40 放宽环扫窗：
    这类白底大盒锚在管线端部（常是虚线密集区），默认 19mm 窗内躲不
    开时允许拉长引线到空白处，而不是选"最不坏"的压线位；材料号球
    标等其他标注不走此函数，仍维持默认 19mm 窗贴锚点。
    """
    canvas.pdf.set_font("Helvetica", size=_CONT_FONT)
    text_w = max(canvas.pdf.get_string_width(line) for line in lines)
    w = text_w + 2 * _CONT_PAD_MM
    h = len(lines) * _CONT_LINE_MM + 2 * _CONT_PAD_MM - (_CONT_LINE_MM - _CONT_CAP)
    pos = canvas.place_label(anchor, w, h, draw_centre, min_leader=7.0,
                             avoid_geometry=True, clearance=_CONT_CLEARANCE_MM,
                             max_radius=40.0)

    with canvas.pdf.local_context():
        canvas.pdf.set_fill_color(255, 255, 255)
        canvas.pdf.set_line_width(0.2)
        canvas.pdf.rect(pos[0] - w / 2, pos[1] - h / 2, w, h, style="DF")
    top = pos[1] - h / 2 + _CONT_PAD_MM + _CONT_CAP
    for n, line in enumerate(lines):
        canvas.text((pos[0], top + n * _CONT_LINE_MM), line, size=_CONT_FONT)

    edge = _box_edge_toward(pos, anchor, w, h)
    if _v2_len(_v2_sub(anchor, edge)) > 0.8:
        canvas.line(edge, anchor, width=0.15)


def _draw_continuation(canvas: _Canvas, proj: Projector, cont: Continuation,
                       doc: PcfDocument, options: RenderOptions,
                       draw_centre: Vec2,
                       junction_boxes: list | None = None) -> None:
    """分图接续标记：SEE ISO 管线号/SHT/坐标文字块（仅分图型）。

    断口处不再画箭头/短管——虚线幻影接续线已表达方向与对侧内容。
    junction_boxes 传入时只收集不绘制：盒子延后到全部幻影/示意虚线
    画完后统一 place（评分才看得见它们，见主流程 flush 处注释）。
    """
    at = proj.page(cont.point)
    lines = _cont_callout_lines(doc, cont, options)
    if junction_boxes is not None:
        junction_boxes.append((("cont", cont.reference), at, lines, draw_centre))
        return
    _place_box_callout(canvas, at, lines, draw_centre)


def _declared_end_positions(doc: PcfDocument) -> list[Vec3]:
    """END-POSITION-OPEN/CLOSED 声明的管线终点坐标。

    纯声明驱动：PCF 在哪声明终点，图面就在哪标坐标，不做任何几何
    判断（不查连通、不查是否管段中部）——用户定稿要求。
    """
    return [pt.xyz for comp in doc.all_components()
            if comp.type.upper().startswith("END-POSITION")
            for pt in comp.co_ords]


def _draw_end_position(canvas: _Canvas, proj: Projector, point: Vec3,
                       doc: PcfDocument, options: RenderOptions,
                       draw_centre: Vec2,
                       junction_boxes: list | None = None) -> None:
    """终点坐标标注：白底坐标块 + 引线钉在声明点上，不画接续线。

    junction_boxes 传入时只收集不绘制（同 _draw_continuation）。
    """
    at = proj.page(point)
    lines = _coordinate_lines(point, doc, options)
    if junction_boxes is not None:
        junction_boxes.append(
            (("endpos", _coordinate_text(point, doc, options)),
             at, lines, draw_centre))
        return
    _place_box_callout(canvas, at, lines, draw_centre)


_PHANTOM_STUB_MM = 10.0   # 幻影直管虚线延伸段的图面长度上限
_LINE_TIE_STUB_MM = 6.0   # 跨管线虚线示意短管的图面长度


def _sheet_line_refs(doc: PcfDocument) -> set[str]:
    """本图所有管线号（PIPELINE-REFERENCE 属性）。

    结果挂 doc 实例缓存（同 model_tolerance 模式）：接点类型判定每个
    接点都要问一遍，管线号解析后不变；splitmerge 复制式新文档天然新
    缓存，无需显式失效。
    """
    cached = getattr(doc, "_sheet_line_refs_cache", None)
    if cached is not None:
        return cached
    own = {p.reference.strip() for p in doc.pipelines
           if p.reference and p.reference.strip()}
    doc._sheet_line_refs_cache = own
    return own


def _junction_kind(doc: PcfDocument, cont: Continuation,
                   options: RenderOptions) -> str:
    """接点类型："split"=同管线分图断点（画幻影件），"line"=跨管线接点。

    两侧图纸共享任一管线号 → 分图幻影；否则是两条独立管线的对接 →
    画虚线短管 + SEE ISO 对方线号文字。未解析（对侧图不在渲染集）时
    用 PCF 自己声明的引用判断：引用里的线号不等于本图管线号 → 跨管线。
    """
    own = _sheet_line_refs(doc)
    if cont.sheet_tag is not None:
        return "split"    # 人工合成的页间断点，无需查邻图
    if cont.resolved:
        for name in cont.sheets:
            ndoc = (options.neighbour_docs or {}).get(name)
            if ndoc is None:
                continue
            if own & _sheet_line_refs(ndoc):
                return "split"
        return "line"
    nos = _cont_ref_nos(cont.reference)
    if nos and not (own & set(nos)):
        return "line"
    if not nos:
        return "line"    # 什么都不接 → 标注退化为只有坐标
    return "split"


def _sheet_tag(name: str) -> str:
    """邻图图名里的页号（SHT n）；取不到就退回图名本身。

    本工具的分图文件命名是 <母图>_SHT_<n> / <母图>_SPL_<值>
    （见 project.SHEET_RE / KEY_SHEET_RE），页号直接从图名提取。
    """
    m = re.search(r"[_\s-]SHT[_\s-]?(\d+)$", name, re.IGNORECASE)
    if m:
        return f"SHT {int(m.group(1))}"
    m = re.search(r"_SPL_(.+)$", name, re.IGNORECASE)
    if m:
        return f"SHT {m.group(1)}"
    return name


def _declared_ref_lines(ref: str) -> list[str]:
    """声明的 CONNECTION-REFERENCE 逐字成行：$ = 注释框内换行。

    ISOGEN 里 ``$`` 是打印字段内的换行符，所以 ``2105\\21053000$
    2105-BR3S-31051`` 在注释框里就是两行（每行按惯例去掉路径前缀）。
    同点重复声明以 ``" / "`` 合并时逐条展开，各占自己的行。
    """
    out: list[str] = []
    for part in ref.split(" / "):
        out.extend(reference_names(part))
    return out


def _cont_callout_lines(doc: PcfDocument, cont: Continuation,
                        options: RenderOptions) -> list[str]:
    """接点标注文字（图面规范）：

    SEE ISO 块逐字来自 PCF 声明（首行冠 SEE ISO，$ 起的段各占一行）；
    分图型再补 "SHT n" 页号行（页号按渲染实际情况取自图名）；末尾是
    声明 CO-ORDS 的坐标行。声明为空时退化为只有坐标。
    """
    coords = _coordinate_lines(cont.point, doc, options)
    names = _declared_ref_lines(cont.reference)
    lines = [f"SEE ISO {names[0]}", *names[1:]] if names else []
    if _junction_kind(doc, cont, options) == "split":
        if cont.sheet_tag is not None:
            tags = [cont.sheet_tag]
        else:
            tags = [_sheet_tag(n) for n in cont.sheets]
        if tags:
            tag_line = " / ".join(tags)
            # 无线号引用（跨格组件接续）时页号行冠 SEE ISO，与声明型同风格
            lines.append(tag_line) if lines else lines.append(
                f"SEE ISO {tag_line}")
    if not lines:
        return list(coords)    # 不接任何东西 → 只写坐标
    return [*lines, *coords]


def _neighbour_mates(doc: PcfDocument, cont: Continuation,
                     options: RenderOptions) -> list[Component]:
    """邻图在接点上的紧邻零件（分图幻影件的素材，每图至多一两件）。"""
    tol = geometry.model_tolerance(doc) * 4
    # 本图 CONTINUATION/EXCLUDE 副本（导出器双写的对侧边界件）：已按虚
    # 线画出，同 UCI 的邻图零件不再重复画幻影。副本 UCI 集是 doc 级不
    # 变量（每个接点重建全扫 real_components 是纯浪费），挂 doc 缓存
    local_copies = getattr(doc, "_local_copy_ucis_cache", None)
    if local_copies is None:
        local_copies = {c.uci for c in doc.real_components()
                        if (c.is_continuation_copy() or c.material_excluded())
                        and c.uci}
        doc._local_copy_ucis_cache = local_copies
    out: list[Component] = []
    seen: set[int] = set()
    for name in cont.sheets:
        ndoc = (options.neighbour_docs or {}).get(name)
        if ndoc is None:
            continue
        ncomps = ndoc.real_components()
        for idx in geometry.components_at_point(ncomps, cont.point, tol):
            comp = ncomps[idx]
            if comp.uci and comp.uci in local_copies:
                continue
            if id(ncomps[idx]) not in seen:
                seen.add(id(ncomps[idx]))
                out.append(ncomps[idx])
    return out


def _phantom_points(doc: PcfDocument, options: RenderOptions) -> list[Vec3]:
    """需要纳入本图投影范围的幻影件关键点（只统计分图型接点）。

    跨管线接点的对方几何一律不画，其坐标也不进投影范围。"""
    pts: list[Vec3] = []
    for cont in options.continuations:
        if not cont.label or not cont.resolved:
            continue
        if _junction_kind(doc, cont, options) != "split":
            continue
        for comp in _neighbour_mates(doc, cont, options):
            pts.extend(p.xyz for p in comp.all_points())
    return pts


def _draw_phantom_mate(canvas: _Canvas, proj: Projector, doc: PcfDocument,
                       cont: Continuation, options: RenderOptions) -> None:
    """分图幻影件：把邻图断点对侧的紧邻零件按虚线画进本图。

    直管 → 虚线延伸段；管件 → SKEY 符号虚线（幻影）；焊点 → 虚线小圆。
    纯画面元素：不进 BOM/切割清单、不注册避让集合、不产生气球/焊号。
    """
    at3 = cont.point
    at = proj.page(at3)
    base_raw = proj.raw(at3)
    # 幻影映射锚定断点：远端点不走 offset_nearest 回退（可能锚到世界
    # 最近但方向错误的点，把 raw 差量画歪——BR3R-30001 立管切点案例）；
    # σ 取断点→inboard 的页距/raw距局部压缩比，幻影按打包尺度贴断点展开。
    sigma = proj.scale
    if cont.inboard is not None:
        pg = proj.page(cont.inboard)
        pg_l = _v2_len(_v2_sub(pg, at))
        raw_l = _v2_len(_v2_sub(proj.raw(cont.inboard), base_raw))
        if pg_l > 1e-6 and raw_l > 1e-12:
            sigma = pg_l / raw_l

    def pmap(w: Vec3) -> Vec2:
        if w in proj.point_offsets:
            return proj.page(w)
        r = proj.raw(w)
        return (at[0] + (r[0] - base_raw[0]) * sigma,
                at[1] + (r[1] - base_raw[1]) * sigma)

    for comp in _neighbour_mates(doc, cont, options):
        cls = classify(comp.type, comp.skey)
        if cls in ("BOLT", "GASKET", "SUPPORT", "MESSAGE"):
            continue
        eps = comp.end_points
        if cls == "PIPE" and len(eps) >= 2:
            # 直管虚线延伸段：沿对方直管走向画示意（图面长度封顶），
            # 与本图断点处的实线端头相接
            near = 0 if (geometry.dist(eps[0].xyz, at3)
                         <= geometry.dist(eps[-1].xyz, at3)) else -1
            far = eps[1] if near == 0 else eps[-2]
            pa = pmap(eps[near].xyz)
            pb = pmap(far.xyz)
            d = _v2_sub(pb, pa)
            ln = _v2_len(d)
            if ln > 1e-6:
                end = _v2_add(at, _v2_scale(d, min(ln, _PHANTOM_STUB_MM) / ln))
                canvas.dashed(at, end, width=0.2)
            continue
        if cls == "WELD" or comp.type.upper().startswith("WELD"):
            # 幻影焊点：虚线小圆（ISOGEN 幻影焊缝画法）；erection 焊族
            # （WS/WO/WF，与实线 X 同判据）加虚线大叉（用户定稿
            # 2026-12-24「虚线焊点要加虚线X」）——X 顺断点管向
            # （at→inboard），±1.5mm 对角、与虚线圆同 0.9/0.7 点划同
            # 0.2 笔宽；pdf.line 直画不经 canvas.line→不注册避让集，
            # tagged("welderx") 与实线 X 同标（预览/拾取语义一致）
            canvas.pdf.set_line_width(0.2)
            with canvas.pdf.local_context():
                canvas.pdf.set_dash_pattern(dash=0.9, gap=0.7)
                canvas.pdf.ellipse(at[0] - 0.7, at[1] - 0.7, 1.4, 1.4, style="D")
                if weld_label_from_skey(comp.skey) != "SW":
                    # X = 符号式轴测投影（与实线 X 同构造）：u=断点管向、
                    # v=_across_v 跨轴投影，对角线 u±v 垂直不等臂
                    u = (1.0, 0.0)
                    v = None
                    if cont.inboard is not None:
                        d = _v2_sub(pmap(cont.inboard), at)
                        ln = _v2_len(d)
                        if ln > 1e-6:
                            u = (d[0] / ln, d[1] / ln)
                        run3 = tuple(cont.inboard[i] - at3[i]
                                     for i in range(3))
                        v = _across_v(proj, run3, at3, u)
                    if v is None:
                        v = (-u[1], u[0])
                    arms = ((u[0] + v[0], u[1] + v[1]),
                            (u[0] - v[0], u[1] - v[1]))
                    rr = 1.5
                    with canvas.tagged("welderx"):
                        for d in arms:
                            canvas.pdf.line(at[0] - rr * d[0], at[1] - rr * d[1],
                                            at[0] + rr * d[0], at[1] + rr * d[1])
            continue
        if len(eps) >= 2:
            # 幻影管件：SKEY 符号虚线，接缝侧端面对齐断点（法兰等符号按
            # 真实朝向落在幻影位置）。示意模式符号按自然长度从 START 锚
            # 伸出，σ 压缩端距小于自然长度时符号会画过断点压到接缝内侧
            # （BR3S-30001 SHT2 接缝变径管大端贴缝）——接缝侧是收笔端时
            # 改锚收笔点，符号主体退到断点外侧。
            near_last = (geometry.dist(eps[-1].xyz, at3)
                         < geometry.dist(eps[0].xyz, at3))
            e0 = pmap(eps[0].xyz)
            e1 = pmap(eps[-1].xyz)
            u = _v2_norm(_v2_sub(e1, e0))
            if u == (0.0, 0.0):
                continue
            run3 = tuple(eps[-1].xyz[i] - eps[0].xyz[i] for i in range(3))
            # 与实线 SKEY 符号/设备管口幻影同族：端面沿垂直于管轴的世界横
            # 轴投影（等轴测 30° 斜向族）。_iso_cross_dir 的竖直面杠语义是
            # 法兰标注杠专用——幻影符号用它会把端面画到与断点对侧实线法兰
            # 不同的 iso 平面（2105-DWC-31103 分页断点法兰幻影歪斜）。
            across = _across_v(proj, run3, at3, u) or _v2_perp(u)
            if _draw_symbol_2pt(canvas, comp.skey, e0, e1, proj=proj,
                                run3=run3, wp=at3, across=across,
                                proportional=proj.proportional,
                                width=0.2, dashed=True,
                                anchor_exit=near_last):
                continue
            # ASC 库缺符号时的手写虚线回退：弯头画两腿折线，三通/支管台
            # 画主管加支管腿，其余退化为两端虚线
            if cls == "ELBOW" and comp.centre_points:
                # 与三通同款恒定腿长：pmap σ 缩放真实几何会随断点压缩比漂移
                # （虚线弯头忽大忽小）。corner 锚断点外侧一腿长，朝断点腿
                # 精确落 at，出口腿保持真实投影方向、长度恒定。
                leg = _SCHEMATIC_LEG_MM * getattr(proj, "schematic_scale", 1.0)
                raw_c = pmap(comp.centre_points[0].xyz)
                ref = _v2_sub(raw_c, at)
                ln = _v2_len(ref)
                u_out = _v2_scale(ref, 1.0 / ln) if ln > 1e-9 else u
                corner = _v2_add(at, _v2_scale(u_out, leg))
                canvas.dashed(corner, at, width=0.2)
                far = (e0 if _v2_len(_v2_sub(e1, raw_c)) > _v2_len(_v2_sub(e0, raw_c))
                       else e1)
                d = _v2_sub(far, raw_c)
                bl = _v2_len(d)
                v = _v2_scale(d, 1.0 / bl) if bl > 1e-9 else (-u_out[1], u_out[0])
                canvas.dashed(corner, _v2_add(corner, _v2_scale(v, leg)),
                              width=0.2)
            elif cls in ("TEE", "OLET") and comp.centre_points:
                # 与实线同款自然腿长（恒定示意尺寸）：原回退直接画 σ 缩
                # 放真实几何，断点两侧压缩比 0.003~1.0 时虚线三通从不足
                # 1mm 漂到接近真实尺寸（TE** 库缺符号，幻影三通全走此回
                # 退）。中心锚在断点外侧一腿长处（EXIT 对齐断点，同变径
                # 管 anchor_exit 约定），腿不压接缝内侧实线。
                leg = _SCHEMATIC_LEG_MM * getattr(proj, "schematic_scale", 1.0)
                raw_c = pmap(comp.centre_points[0].xyz)
                ref = _v2_sub(raw_c, at)
                ln = _v2_len(ref)
                u_out = _v2_scale(ref, 1.0 / ln) if ln > 1e-9 else u
                centre = _v2_add(at, _v2_scale(u_out, leg))
                canvas.dashed(centre, at, width=0.2)
                canvas.dashed(centre,
                              _v2_add(centre, _v2_scale(u_out, leg)),
                              width=0.2)
                for bp in (*comp.branch1_points, *comp.branch2_points):
                    d = _v2_sub(pmap(bp.xyz), raw_c)
                    bl = _v2_len(d)
                    v = (_v2_scale(d, 1.0 / bl) if bl > 1e-9
                         else (-u_out[1], u_out[0]))
                    canvas.dashed(centre,
                                  _v2_add(centre, _v2_scale(v, leg)),
                                  width=0.2)
            else:
                canvas.dashed(e0, e1, width=0.2)


def _junction_out_dir(doc: PcfDocument, cont: Continuation,
                      proj: Projector, draw_centre: Vec2) -> Vec2:
    """跨管线虚线短管的延伸方向（图面向量，从接点指向外侧）。

    优先 inboard→接点；两者重合时（接点常落在场焊的两重合端点上）
    改用本图紧邻零件的本体点→接点方向（OLET 取支管腿、直管/弯头取
    远端→接点）；再退化才退回图心方向。
    """
    at = proj.page(cont.point)
    if cont.inboard is not None and geometry.dist(cont.inboard,
                                                  cont.point) > 1e-9:
        v = _v2_norm(_v2_sub(at, proj.page(cont.inboard)))
        if v != (0.0, 0.0):
            return v
    tol = geometry.model_tolerance(doc) * 4
    lcomps = doc.real_components()
    best: tuple[float, Vec3] | None = None
    for idx in geometry.components_at_point(lcomps, cont.point, tol):
        comp = lcomps[idx]
        body: Vec3 | None = None
        if comp.centre_points:
            body = comp.centre_points[0].xyz
        elif comp.branch1_points:
            body = comp.branch1_points[0].xyz
        elif len(comp.end_points) >= 2:
            near = min(comp.end_points,
                       key=lambda p: geometry.dist(p.xyz, cont.point))
            if geometry.dist(near.xyz, cont.point) > tol:
                body = near.xyz
        if body is None or geometry.dist(body, cont.point) <= tol:
            continue
        d = geometry.dist(body, cont.point)
        if best is None or d < best[0]:
            best = (d, body)
    if best is not None:
        v = _v2_norm(_v2_sub(at, proj.page(best[1])))
        if v != (0.0, 0.0):
            return v
    return _v2_norm(_v2_sub(at, draw_centre)) or (0.7071, -0.7071)


def _cont_ref_nos(ref: str) -> list[str]:
    """接点声明引用里的对方线号（引用串可能以 ' / ' 连接多条）。"""
    out: list[str] = []
    for part in ref.split(" / "):
        names = reference_names(part)
        if names:
            out.append(names[-1])
    return out


def _tie_in_geometry_present(doc: PcfDocument, cont: Continuation) -> bool:
    """跨管线接点上是否已有"延续示意"几何，接续短管可省。

    双写边界段（CONTINUATION 副本，已按虚线画出）或本图支管台/三通
    本身就说明"线从这里接出去"，再画示意短管就重复了。管端对管端的
    真对接（接点上只有管端/焊缝）没有这种示意，短管照画。匹配用
    all_points：支管台的接图点常是其 CENTRE-POINT（主管中心线），
    不在 connection_points 里。
    """
    tol = geometry.model_tolerance(doc) * 4
    # 候选件点集挂 doc 缓存（原每个跨管线接点全量扫 real_components×
    # all_points）：多页图按页数×接点数放大；判定只依赖文档内容，复制
    # 式新文档天然新缓存
    pts = getattr(doc, "_tie_in_pts_cache", None)
    if pts is None:
        pts = []
        for comp in doc.real_components():
            cls = classify(comp.type, comp.skey)
            if cls in ("WELD", "BOLT", "GASKET", "SUPPORT", "MESSAGE"):
                continue
            if not (comp.is_continuation_copy() or comp.material_excluded()
                    or cls in ("OLET", "TEE", "CROSS")):
                continue
            pts.extend(p.xyz for p in comp.all_points())
        doc._tie_in_pts_cache = pts
    return any(geometry.dist(p, cont.point) <= tol for p in pts)


def _draw_line_tie_in(canvas: _Canvas, proj: Projector, cont: Continuation,
                      doc: PcfDocument, options: RenderOptions,
                      draw_centre: Vec2,
                      junction_boxes: list | None = None) -> None:
    """跨管线延续：接点画虚线示意短管 + SEE ISO 对方线号文字。

    两条管线数据独立，对方管件一律不画——虚线沿本图管线在接点的
    逼近方向（inboard→接点，重合时用紧邻零件本体方向）延长，
    示意"线在那边继续"。接点上已有延续示意（双写副本/支管台/三通）
    时省略短管，文字块直接锚在接点，避免与边界几何重复。
    虚线短管就地先画；盒体 junction_boxes 传入时只收集不绘制（同
    _draw_continuation，anchor 用短管端 tip）。"""
    at = proj.page(cont.point)
    if _tie_in_geometry_present(doc, cont):
        tip = at
    else:
        out = _junction_out_dir(doc, cont, proj, draw_centre)
        tip = _v2_add(at, _v2_scale(out, _LINE_TIE_STUB_MM))
        canvas.dashed(at, tip, width=0.2)

    lines = _cont_callout_lines(doc, cont, options)
    if junction_boxes is not None:
        junction_boxes.append((("cont", cont.reference), tip, lines, draw_centre))
        return
    _place_box_callout(canvas, tip, lines, draw_centre)


# ---------------------------------------------------------------------------
# Component symbols

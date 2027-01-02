"""PCF 收集器 - 主 GUI 应用程序（Python 版本）

打开 PCF 文件夹直接列出管线清单，单线轴测图出图/预览、焊点编号、
导出 Excel 全部直接读取 PCF 文件，不依赖数据库。
"""

import json
import math
import os
import queue
import re
import threading
import time
import traceback
import webbrowser
import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, simpledialog

import ttkbootstrap as ttkb
from ttkbootstrap.constants import *
from pcf import __version__ as APP_VERSION
from pcf.dxf_frame import sanitize_entities as sanitize_frame_entities
from pcf.i18n import current_lang, detect_lang, set_lang, tr

# 关于弹窗展示的项目主页（与 git remote origin 一致）
GITHUB_URL = "https://github.com/ddr850814/PCF-data-collection"

try:
    from openpyxl import Workbook
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# _show_scene(path=...) 的"未传入"哨兵：显式 None 表示合并总图（禁改号），
# 与"调用点没传"区分开
_UNSET = object()

# 预览北向标单击循环序（_QUADRANT_INDEX 同序，每次转 90°）：
# 临时切象限只影响预览渲染，不写 render_settings、不出现在出图
_QUAD_CYCLE = ("NE", "NW", "SW", "SE")

# 预览北向标 N 字形（_draw_preview_furniture 专用；出图版在
# sheet_tables._draw_north_arrow 按页 mm 独立量取）
_N_FONT = ("Helvetica", 11, "bold")
_N_METRIC_CACHE: dict = {}


def _north_n_metrics(root) -> tuple[int, int]:
    """N 字形的 (宽, 行框高)，Tk 字体度量按需量一次全局缓存。"""
    if "N" not in _N_METRIC_CACHE:
        from tkinter import font as tkfont
        f = tkfont.Font(root=root, font=_N_FONT)
        _N_METRIC_CACHE["N"] = (f.measure("N"), f.metrics("linespace"))
    return _N_METRIC_CACHE["N"]


def _north_arrow_photo(root, north: float):
    """预览北向标箭头（杆+实心三角）的 2× 超采样位图，按角缓存在 root 上。

    Tk canvas 线条无抗锯齿（GDI 硬边）：10px 级的实心三角尖端被像素
    网格截成 ~5px 平顶（1× 实测），Windows 显示缩放救不了（exe 是
    DPI-unaware，只被位图拉伸）。改按 _SS 机制画 2× 再 LANCZOS 降采样
    （同场景矢量层抗锯齿），尖端得到亚像素平滑。N 字母仍走 Tk 文字
    （GDI 字体自带 ClearType，无需超采样）。视觉形状与 Tk arrow=LAST
    同构：杆 28px/宽 2，三角尖端在杆端、底边回撤 8px、底半宽 3px。

    返回 (photo, w2, h2)：photo 为 48×32 RGBA 图（透明底，杆中心起点
    在图中心），调用方 create_image(cx - w2, cy - h2, anchor="nw")。
    """
    cache = getattr(root, "_north_arrow_imgs", None)
    if cache is None:
        cache = root._north_arrow_imgs = {}
    key = round(north, 2)
    hit = cache.get(key)
    if hit is not None:
        return hit
    from PIL import Image, ImageDraw, ImageTk
    ss = _SS
    bw, bh = 48, 32
    img = Image.new("RGBA", (bw * ss, bh * ss), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    col = (51, 51, 51, 255)                       # #333333
    dx, dy = math.cos(north), math.sin(north)
    perp = (-dy, dx)
    ox, oy = bw / 2, bh / 2                       # 杆中心起点 = _north_arrow_pt
    tip = (ox + dx * 22, oy + dy * 22)
    draw.line([((ox - dx * 6) * ss, (oy - dy * 6) * ss),
               (tip[0] * ss, tip[1] * ss)], fill=col, width=2 * ss)
    draw.polygon([(tip[0] * ss, tip[1] * ss),
                  (((tip[0] - dx * 8) + perp[0] * 3) * ss,
                   ((tip[1] - dy * 8) + perp[1] * 3) * ss),
                  (((tip[0] - dx * 8) - perp[0] * 3) * ss,
                   ((tip[1] - dy * 8) - perp[1] * 3) * ss)], fill=col)
    img = img.resize((bw, bh), Image.LANCZOS)
    photo = ImageTk.PhotoImage(img, master=root)
    out = (photo, bw / 2, bh / 2)
    cache[key] = out
    return out

# 预览矢量层抗锯齿：有 Pillow 时走超采样位图（方案同管架册 dxf_canvas.py），
# 缺 Pillow 自动回退 Tk 原生画法（边缘硬但功能不受影响）
try:
    from PIL import Image, ImageDraw, ImageTk
    HAS_AA = True
except ImportError:
    HAS_AA = False

_SS = 2   # 超采样倍数：按 2× 分辨率画矢量层后 LANCZOS 降采样，得到抗锯齿边缘

# PIL TrueType 字体缓存（斜切文字位图渲染用；按像素尺寸+粗细+中西文键）
_PIL_FONT_CACHE: dict = {}


# DXF 图框文字具名字体（Tk 族名）→ Windows Fonts 文件名（PIL 矩阵
# 文字贴图用；与 render._DXF_TK_FAMILY 对应，缺文件时回退默认链）
_PIL_TTF_FILES = {
    "FangSong": "simfang.ttf", "KaiTi": "simkai.ttf",
    "SimSun": "simsun.ttc", "SimHei": "simhei.ttf",
    "Microsoft YaHei": "msyh.ttc",
    "Arial": "arial.ttf", "Arial Narrow": "arialn.ttf",
    "Times New Roman": "times.ttf", "Courier New": "cour.ttf",
}

# Tk 族名本地化：中文 Windows 的 tkfont.families() 只认「仿宋/黑体」等
# 本地化名，英文名（render._DXF_TK_FAMILY 传来的族名）全不在列表里
_TK_CN_FAMILY = {
    "FangSong": "仿宋", "KaiTi": "楷体", "SimSun": "宋体",
    "SimHei": "黑体", "Microsoft YaHei": "微软雅黑",
}


def _pil_font(px: int, bold: bool, cjk: bool, family=None):
    from PIL import ImageFont
    key = (int(px), bool(bold), bool(cjk), family or "")
    f = _PIL_FONT_CACHE.get(key)
    if f is None:
        f = None
        if family:
            try:                 # 渲染端记录的族名→路径（任意已装字体）
                from pcf.render import _FAMILY_PATH as _fam_path
                path = _fam_path.get(family)
            except ImportError:
                path = None
            if not path:
                fname = _PIL_TTF_FILES.get(family)   # 静态映射兜底
                path = fname and os.path.join(
                    os.environ.get("WINDIR", r"C:\Windows"), "Fonts", fname)
            if path and os.path.isfile(path):
                try:
                    f = ImageFont.truetype(path, px)
                except OSError:
                    f = None
        if f is None:
            try:
                if cjk:
                    f = ImageFont.truetype("msyh.ttc", px)
                elif bold:
                    f = ImageFont.truetype("arialbd.ttf", px)
                else:
                    f = ImageFont.truetype("arial.ttf", px)
            except OSError:
                f = ImageFont.load_default()
        if len(_PIL_FONT_CACHE) > 96:
            _PIL_FONT_CACHE.clear()
        _PIL_FONT_CACHE[key] = f
    return f


def _read_pipeline_reference(path, encoding="auto"):
    """快速读取 PCF 的清单显示号（只扫文件开头的声明行）。

    系统图（带 SYSTEM-ISOMETRIC-REFERENCE 声明）显示系统图图号；普通
    管线文件显示首条 PIPELINE-REFERENCE 的管线号。
    编码链与 pcf.parser 保持一致：auto 下 UTF-8 严格优先（GBK 中文几乎
    必然解失败），再落 GBK/GB18030；显式编码照用。只扫前 64KB，若声明
    行落在其后则读不到（回退用文件名，不影响出图）。"""
    with open(path, "rb") as fh:
        raw = fh.read(65536)
    if encoding == "auto":
        from pcf.parser import _decode_pcf
        try:
            text, _ = _decode_pcf(raw, "auto")
        except (UnicodeError, LookupError):
            # 例如 BOM 声明 UTF-16 但内容残缺：只读管线号不应因此中断扫描
            text = raw.decode("latin-1", errors="replace")
    else:
        try:
            text = raw.decode(encoding, errors="replace")
        except LookupError:
            text = raw.decode("latin-1", errors="replace")
        if text.startswith("\ufeff"):
            text = text[1:]
    m = re.search(r"(?m)^SYSTEM-ISOMETRIC-REFERENCE[ \t]+(\S+)", text)
    if m:
        return m.group(1)
    m = re.search(r"(?m)^PIPELINE-REFERENCE[ \t]+(\S+)", text)
    return m.group(1) if m else ""


def _settings_path():
    """用户设置：%APPDATA%\\PCF收集\\settings.json（不可写时退回临时目录）"""
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "PCF收集", "settings.json")


def _autosave_path():
    """建模会话自动保存（2026-12-30）：与 settings.json 同目录的
    builder_autosave.json——refresh 每次落盘，重开时询问恢复。"""
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "PCF收集", "builder_autosave.json")


def _load_settings():
    """Load settings.json; return {} when missing, unreadable or not a dict."""
    try:
        with open(_settings_path(), "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _save_settings(data):
    """尽力保存；失败（只读目录等）不打扰用户"""
    try:
        path = _settings_path()
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=1)
        os.replace(tmp, path)
    except OSError:
        pass


# 规格组行数溢出阈值（2026-12-29）：管线级字段超过 8 个时规格组/
# 属性框覆盖区收进 Canvas 滚动子区（弹窗不再无限长高），不超过时布局
# 零变化
_SPEC_SCROLL_MAX = 8


def _scroll_rows(parent, n_rows: int):
    """行数超阈值的滚动子区（建模规格组/属性框覆盖区共用）：返回
    (行容器, 是否滚动)。n_rows≤阈值时容器=parent 本身，调用方布局与
    原来完全一致；超限时 parent 内造 Canvas+竖滚动条（高度锁定 8 行），
    行 grid 进返回的容器，鼠标在区内滚轮滚动。"""
    if n_rows <= _SPEC_SCROLL_MAX:
        return parent, False
    wrap = ttkb.Frame(parent)
    wrap.pack(fill=X, padx=(4, 0), pady=(0, 2))
    canvas = tk.Canvas(wrap, highlightthickness=0,
                       height=_SPEC_SCROLL_MAX * 28)
    vbar = ttkb.Scrollbar(wrap, orient=VERTICAL, command=canvas.yview)
    inner = ttkb.Frame(canvas)
    inner_id = canvas.create_window((0, 0), window=inner, anchor="nw")
    canvas.configure(yscrollcommand=vbar.set)
    canvas.pack(side=LEFT, fill=BOTH, expand=True)
    vbar.pack(side=RIGHT, fill=Y)
    inner.bind(
        "<Configure>",
        lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind(
        "<Configure>", lambda e: canvas.itemconfigure(inner_id,
                                                      width=e.width))

    def _wheel(e):
        canvas.yview_scroll(int(-e.delta / 120), "units")
    canvas.bind("<Enter>", lambda _e: canvas.bind_all("<MouseWheel>",
                                                      _wheel))
    canvas.bind("<Leave>", lambda _e: canvas.unbind_all("<MouseWheel>"))
    return inner, True


# 自定义幅面键（图幅设置弹窗添加）：custom-宽x高，键里自带尺寸，
# 正则与出界范围须与渲染端 pcf.render.paper_size 保持一致
_CUSTOM_PAPER_RE = re.compile(r"custom-(\d+(?:\.\d+)?)x(\d+(?:\.\d+)?)")
_CUSTOM_PAPER_MIN, _CUSTOM_PAPER_MAX = 80.0, 3000.0
_BUILTIN_PAPERS = {
    "tabloid": (431.8, 279.4),
    "a3": (420.0, 297.0),
    "letter": (279.4, 215.9),
    "a4": (297.0, 210.0),
    "a1": (841.0, 594.0),
}
_PAPER_KEYS = tuple(_BUILTIN_PAPERS)


def _custom_paper_size(key):
    """custom-宽x高 → (宽, 高) mm；非自定义键或尺寸出界返回 None"""
    m = _CUSTOM_PAPER_RE.fullmatch(str(key).strip().lower())
    if not m:
        return None
    w, h = float(m.group(1)), float(m.group(2))
    if _CUSTOM_PAPER_MIN <= w <= _CUSTOM_PAPER_MAX and \
            _CUSTOM_PAPER_MIN <= h <= _CUSTOM_PAPER_MAX:
        return (w, h)
    return None


def _paper_size_mm(key):
    """幅面键 → (宽, 高) mm：内置表 + custom-宽x高（尺寸表与渲染端一致）"""
    size = _custom_paper_size(key)
    return size if size else \
        _BUILTIN_PAPERS.get(str(key).strip().lower(), _BUILTIN_PAPERS["tabloid"])


def _paper_display(key):
    """幅面键 → 下拉显示名：内置幅面大写、自定义幅面 '500×300'"""
    size = _custom_paper_size(key)
    return f"{size[0]:g}×{size[1]:g}" if size else str(key).upper()


def _numeric_entry(parent, var, width=14, integer=False, negative=False,
                   **kw):
    """只允许数字的 Entry（尺寸/孔径/螺栓/角度等数值输入框）：键入/
    粘贴非数字字符直接拒绝；integer=True 只收整数（如螺栓孔数量）；
    negative=True 允许前导负号（坐标位置类）。绑在控件属性上保活
    validatecommand 回调，防 Tk 回收。"""
    ent = ttkb.Entry(parent, textvariable=var, width=width, **kw)
    if negative:
        pat = r"^-?\d*$" if integer else r"^-?\d*\.?\d*$"
    else:
        pat = r"^\d*$" if integer else r"^\d*\.?\d*$"
    rx = re.compile(pat)

    def _ok(proposed, _rx=rx):
        return _rx.fullmatch(proposed) is not None

    ent._num_ok = _ok
    ent.configure(validate="key",
                  validatecommand=(ent.register(_ok), "%P"))
    return ent


def _sheet_title(name: str, used: set[str]) -> str:
    """PCF 类型名 → 合法 Excel sheet 名（导出兜底）。

    Excel 禁用字符 \\/?*[]: 与首尾单引号会让 Excel 报「工作表属性」
    修复（openpyxl 对禁字符更是直接 raise）；空名兜底、截 31 字符、
    按 Excel 不分大小写规则显式去重。PCF 类型来自语料原文，历史语料
    出过 "! Unable to calculate..." 注释混进类型（解析层已治本），这
    层是最后一道防线。
    """
    title = re.sub(r"[\\*?:/\[\]]", "_", (name or "").strip()).strip("'")
    if not title:
        title = "SHEET"
    title = title[:31]
    base, n = title, 1
    while title.lower() in used:
        suffix = str(n)
        title = base[:31 - len(suffix)] + suffix
        n += 1
    used.add(title.lower())
    return title


class PcfApp:
    """PCF 收集器主应用程序"""

    def __init__(self, root):
        """Initialize the main window: settings, UI, preview state, UI pump."""
        self.root = root
        self._settings = _load_settings()
        # 语言先于界面构建：settings 里存过有效值就用它，否则跟随系统
        lang = self._settings.get("lang")
        set_lang(lang if lang in ("zh", "en") else detect_lang())
        self.root.title(tr("PCF收集"))
        geom = self._settings.get("geometry")
        # 只接受形如 WxH+X+Y 的历史值，且窗口仍与屏幕有交集才恢复
        geom_ok = False
        if isinstance(geom, str):
            m = re.fullmatch(r"(\d+)x(\d+)([+-]\d+)([+-]\d+)", geom)
            if m:
                w, h, x, y = (int(v) for v in m.groups())
                sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
                geom_ok = (w >= 860 and h >= 560
                           and x < sw - 80 and y < sh - 80
                           and x + w > 80 and y + h > 80)
        if geom_ok:
            try:
                self.root.geometry(geom)
            except tk.TclError:
                self.root.geometry("1000x650")
        else:
            self.root.geometry("1000x650")
        self.root.minsize(860, 560)

        # 状态变量
        self.current_columns = []
        self.current_rows = []
        self._exporting = False
        self._render_busy = False       # 批量出图任务（轴测图/合并）进行中
        self._gen = 0                 # 扫描代际：旧扫描/旧渲染回调不得写新清单
        self._rows_version = 0        # 清单版本：编码重读回调不得写进新清单
        self._ref_req = 0             # 编码重读请求序号：只接受最后一次结果
        self._scanning = False
        self._cancel_event = None     # 非 None = 当前批次可取消
        self._sort_key = None         # 清单排序：("ref"/"name"/"has", bool)
        self._filter_var = tk.StringVar()
        self._filter_var.trace_add("write", lambda *_: self._redraw_list())

        # 跨线程 UI 汇聚队列：工作线程只 _post(fn)，主线程轮询泵统一执行
        # （Tkinter 非线程安全，工作线程不得直接 root.after / 摸控件）
        self._ui_queue = queue.Queue()

        self._build_ui()
        self.root.after(50, self._drain_ui_queue)
        # 关窗拦截：渲染进行中时二次确认，防半截输出文件
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _on_close(self):
        """关窗确认：渲染进行中弹窗二次确认；记住窗口几何与出图设置"""
        if self._render_lock.locked() or self._exporting or self._scanning:
            if not messagebox.askokcancel(
                    tr("退出"), tr("渲染/导出/扫描进行中，退出可能留下不完整的输出文件。\n确定退出？"),
                    parent=self.root):
                return
        self._persist_settings()
        self.root.destroy()

    def _switch_lang(self, lang):
        """切换语言：置全局语言并持久化，销毁窗口由 main 循环重建整个界面
        （逐控件刷新要维护的文案点太多，重建便宜且天然全量生效）"""
        if lang == current_lang():
            return
        set_lang(lang)
        # root.destroy() 不走 WM_DELETE_WINDOW 协议回调，设置必须在这里落盘
        self._restart_after_close = True
        self._persist_settings()
        self.root.destroy()

    def _persist_settings(self):
        """保存窗口几何 + 出图设置 + 顶部编码（不含焊点编号：编号不落库）"""
        data = dict(self._settings or {})
        data["lang"] = current_lang()
        try:
            data["geometry"] = self.root.geometry()
        except tk.TclError:
            pass
        if getattr(self, "render_settings", None):
            data["render_settings"] = dict(self.render_settings)
        if getattr(self, "enc_var", None):
            data["excel_encoding"] = self._encoding_value()
        try:
            data["main_sash"] = int(self._main_paned.sashpos(0))
        except (tk.TclError, AttributeError, ValueError):
            pass
        _save_settings(data)

    def _build_ui(self):
        """构建界面"""
        # 配置 Treeview 样式 - 模拟网格线效果
        style = ttkb.Style.get_instance()
        if style:
            style.configure("Treeview.Heading", relief="solid", borderwidth=1, font=("-size", 10, "-weight", "bold"))
            style.configure("Treeview", rowheight=26)
            style.layout("Grid.Treeview", style.layout("Treeview"))
            style.configure("Grid.Treeview", rowheight=26)
            style.configure("Grid.Treeview.Heading", relief="solid", borderwidth=1,
                            font=("-size", 10, "-weight", "bold"))

        # 主容器：左右分割
        main_paned = ttkb.Panedwindow(self.root, orient=tk.HORIZONTAL, bootstyle=SECONDARY)
        main_paned.pack(fill=BOTH, expand=YES, padx=6, pady=6)

        # ========== 左侧：图面预览（不含图框） ==========
        left_frame = ttkb.Frame(main_paned)
        main_paned.add(left_frame, weight=3)

        # 黑色标题栏（定稿 2026-12-11）：取消原操作提示文案，改作元件
        # 悬停提示——鼠标经过图面零件显示其 ITEM-CODE 与描述
        self._hover_title_var = tk.StringVar()
        ttkb.Label(left_frame, textvariable=self._hover_title_var,
                   font=("-size", 10), bootstyle=INVERSE,
                   anchor="w", padding=(6, 0)).pack(fill=X, pady=(0, 4))

        # 焊点编号 JSON 导入/导出已挪进「文件」菜单（低频动作收进菜单，
        # 预览上方不再占一排按钮）；翻页栏挪「操作」行常驻（见 btn_export 后）

        self.preview_canvas = tk.Canvas(left_frame, bg="white", highlightthickness=0)
        self.preview_canvas.pack(fill=BOTH, expand=YES)
        # 预览状态：矢量场景（后台线程产出）+ 视图状态机，见 _show_scene/_draw_scene
        self._preview_scene = None
        self._preview_result = None
        self._preview_page = 0      # NTS 多页时的当前页（scene.pages 索引）
        self._preview_full_job = None  # 滚轮草稿→全质感补渲染的 after 作业号
        self._hover_weld_idx = None   # 悬停焊点的图元索引；None=未悬停
        self._hover_status = None
        self._weld_items = []          # 当前场景中的焊点图元（悬停拾取只查这些）
        # 北向标热区（画布像素圆心）+ 预览临时象限（None=用设置值）：
        # 单击预览左上角北向标循环切象限，仅影响预览不落设置
        self._north_arrow_pt = None
        self._preview_quadrant = None
        # 合并总图预览的最近一次参数：北向标切象限后按它重渲染
        self._merged_preview_last = None
        # 图幅设置布局编辑模式：_layout_scene=含家具全场景（后台产出），
        # _layout_drag=拖拽状态，_layout_active=当前选中块，_layout_draft=
        # 弹窗/拖拽共用的工作副本（确定才落 render_settings["layout"]）
        self._layout_edit = False
        self._layout_scene = None
        self._layout_drag = None
        self._layout_active = None
        self._layout_draft = None
        self._layout_dialog = None
        self._layout_scene_fixed_paper = None  # 合并/系统图固定 a1（进入编辑时定）
        # 图幅设置弹窗钩子：_layout_dialog_load=数值框回填、
        # _layout_edit_paper=编辑预览幅面覆盖（None=出图幅面；合并总图固定
        # a1 忽略覆盖）
        self._layout_edit_paper = None
        # 焊点编号覆盖（不落库）：{pcf 路径: {weld_key: 编号}}，允许重复号
        self._weld_overrides = {}
        # 渲染互斥锁：render.py 的法兰接带/管段缓存等是"进程同时只渲染
        # 一张图"的模块级状态，预览/出图/合并三路后台线程曾可并发互相
        # 污染（静默画错）。GUI 一次只看一张图，串行化足够
        self._render_lock = threading.Lock()
        self._font_cache = {}           # (bold, px) -> (tkfont.Font, ascent)
        self.preview_canvas.bind("<Configure>", lambda e: self._on_preview_resize())
        # Ctrl+滚轮缩放 / 左键拖动平移 / 双击复位 fit / 单击命中元素打印标签
        self.preview_canvas.bind("<MouseWheel>", self._on_preview_wheel)
        self.preview_canvas.bind("<Button-1>", self._on_preview_press)
        self.preview_canvas.bind("<B1-Motion>", self._on_preview_motion)
        self.preview_canvas.bind("<ButtonRelease-1>", self._on_preview_release)
        # 右键（建模预览）：零件属性框——阀门左键已改为循环阀柄，
        # 属性/删除入口改走右键
        self.preview_canvas.bind("<ButtonRelease-3>",
                                 self._on_preview_right_release)
        self.preview_canvas.bind("<Motion>", self._on_preview_hover)
        self.preview_canvas.bind(
            "<Leave>", lambda e: (self._clear_weld_hover(),
                                  self._hover_title_var.set("")))
        self.preview_canvas.bind("<Double-Button-1>",
                                 lambda e: self._reset_preview_view())

        # ========== 右侧：控制面板 + 属性面板 ==========
        right_frame = ttkb.Frame(main_paned)
        main_paned.add(right_frame, weight=1)
        self._main_paned = main_paned
        # 初始分割位：先 update_idletasks 强制 paned 完成首次布局再设
        # sash——50ms 时窗格常未布局（宽 1px），sashpos 会被首次布局
        # 重置回 0（启动后左右栏挤在一起实锤）
        def _set_initial_sash():
            self.root.update_idletasks()
            if main_paned.winfo_width() > 1:
                # 上次关窗时的分割条位置（越界/缺失回退 600）
                pos = self._settings.get("main_sash")
                w = main_paned.winfo_width()
                if not (isinstance(pos, int) and not isinstance(pos, bool)
                        and 100 <= pos <= w - 100):
                    pos = 600
                main_paned.sashpos(0, pos)
        self.root.after(50, _set_initial_sash)

        # 按钮行
        btn_frame = ttkb.Labelframe(right_frame, text=tr("操作"), padding=8)
        btn_frame.pack(fill=X, padx=4, pady=4)

        self.btn_new = ttkb.Button(btn_frame, text=tr("打开PCF文件夹"), command=self._on_open_pcf_folder,
                                   bootstyle=(SUCCESS, OUTLINE))
        self.btn_new.pack(side=LEFT, padx=4)

        # 编码选择已挪进「文件▸编码」菜单；enc_var 仍是全局唯一编码源
        # （读取/预览/出图/导出共用，渲染设置弹窗里改了也回写这里）
        self.encoding_options = [
            ("自动（UTF-8 优先）", "auto"),
            ("GBK", "gbk"),
            ("UTF-8", "utf-8"),
            ("UTF-8-SIG", "utf-8-sig"),
            ("GB18030", "gb18030"),
        ]
        # 恢复上次编码：存的是原始值（auto/gbk/...），按值找当前语言的显示文本
        saved_enc = self._settings.get("excel_encoding", "auto")
        self.enc_var = tk.StringVar(value=tr(next(
            (lb for lb, v in self.encoding_options if v == saved_enc),
            self.encoding_options[0][0])))
        self.enc_var.trace_add("write", lambda *_: self._on_encoding_changed())

        # 导出表格：独立按钮（原数据表右键导出）
        self.btn_export = ttkb.Button(btn_frame, text=tr("导出表格"), command=self._on_export,
                                      bootstyle=(DANGER, OUTLINE))
        self.btn_export.pack(side=LEFT, padx=4)

        # NTS 多页翻页栏（同源改造后预览与 PDF 同分页；常驻于导出表格右
        # 侧——固定占位不进预览区，显隐/翻页不再挤压预览画布高度，用户
        # 定稿 2026-12-19；单页/无场景禁用置空）——细箭头+窄页码胶囊，
        # 淡色次样式不抢操作按钮视觉
        self._page_nav_var = tk.StringVar()
        self._page_nav = ttkb.Frame(btn_frame)
        self._page_nav.pack(side=LEFT, padx=(8, 2))
        self._page_prev_btn = ttkb.Button(
            self._page_nav, text="◀", width=2,
            bootstyle=(SECONDARY, OUTLINE),
            command=lambda: self._set_preview_page(
                getattr(self, "_preview_page", 0) - 1))
        self._page_prev_btn.pack(side=LEFT, padx=(0, 1))
        ttkb.Label(self._page_nav, textvariable=self._page_nav_var,
                   width=7, anchor="center",
                   bootstyle=SECONDARY).pack(side=LEFT, padx=2)
        self._page_next_btn = ttkb.Button(
            self._page_nav, text="▶", width=2,
            bootstyle=(SECONDARY, OUTLINE),
            command=lambda: self._set_preview_page(
                getattr(self, "_preview_page", 0) + 1))
        self._page_next_btn.pack(side=LEFT, padx=(1, 0))

        # 绘图面板：PCF -> 轴测图 PDF（基于 pcf2iso）
        render_frame = ttkb.Labelframe(right_frame, text=tr("绘图"), padding=8)
        render_frame.pack(fill=X, padx=4, pady=4)

        self.btn_render = ttkb.Button(render_frame, text=tr("生成轴测图"), command=self._on_render_iso,
                                      bootstyle=(WARNING, OUTLINE))
        self.btn_render.pack(side=LEFT, padx=4)

        # 合并出图：勾选的多张 PCF 按厂区坐标合成一张综合轴测图（只出 PDF）
        self.btn_merge = ttkb.Button(render_frame, text=tr("合并出图"), command=self._on_render_merged,
                                     bootstyle=(WARNING, OUTLINE))
        self.btn_merge.pack(side=LEFT, padx=4)

        # 出图设置：全部渲染参数集中到一个弹窗按钮里；上次值从设置恢复
        self.render_settings = {
            "north": "Y", "quadrant": "SE", "paper": "tabloid",
            "to_scale": False, "nts_min": 8.0, "nts_max": 70.0,
            "skew": 10.0, "spool": "", "ffw": False, "encoding": "auto",
            "bom_ratios": None, "cut_ratios": None,
            # 图幅布局设置（图幅设置弹窗）：固定 mm 定位，None=现行默认布局
            "layout": None,
            # 自定义幅面表 {custom-宽x高: [w, h]}（图幅设置弹窗添加并持久化）
            "custom_papers": {},
            # 建模规格候选（建模面板「规格候选...」配置，2026-12-29）：
            # 保温/油漆/伴热规格可选值（保温/伴热默认=语料实测值域），
            # 建模规格组与零件覆盖区的下拉数据源；PIPING-SPEC 不在此配
            # ——下拉恒取当前等级库等级名
            "insulation_specs": ["C", "H", "HC", "None"],
            "painting_specs": ["UNDEFINED"],
            "tracing_specs": ["JACKETED", "ELECTRIC", "NON-JACKETED",
                               "UNDEFINED"],
        }
        saved_rs = self._settings.get("render_settings") or {}
        # 自定义幅面先于 paper 校验加载：paper 可直接引用表里的自定义键
        loaded_cp = {}
        if isinstance(saved_rs.get("custom_papers"), dict):
            for ck in saved_rs["custom_papers"]:
                sz = _custom_paper_size(ck)
                if sz:
                    loaded_cp[f"custom-{sz[0]:g}x{sz[1]:g}"] = [sz[0], sz[1]]
        self.render_settings["custom_papers"] = loaded_cp
        allowed = {
            "north": {"Y", "X", "Y-decreasing", "X-decreasing"},
            "quadrant": {"NE", "NW", "SW", "SE"},
            "paper": {"tabloid", "a3", "letter", "a4"},
        }
        # 表格列宽比例（分区条拖出）：长度固定 4/3、非零正数且和≈1 才采纳
        ratio_len = {"bom_ratios": 4, "cut_ratios": 3}

        def _valid_ratios(v, n):
            if not isinstance(v, (list, tuple)) or len(v) != n:
                return False
            try:
                nums = [float(x) for x in v]
            except (TypeError, ValueError):
                return False
            return (all(x > 0.0 for x in nums)
                    and math.isfinite(sum(nums)) and abs(sum(nums) - 1.0) < 1e-6)

        for k in self.render_settings:
            if k not in saved_rs:
                continue
            try:
                if k in ("nts_min", "nts_max", "skew"):
                    value = float(saved_rs[k])
                    if math.isfinite(value):
                        self.render_settings[k] = value
                elif k in ("to_scale", "ffw"):
                    self.render_settings[k] = bool(saved_rs[k])
                elif k == "encoding" and any(v == saved_rs[k]
                                             for _, v in self.encoding_options):
                    self.render_settings[k] = saved_rs[k]
                elif k in allowed:
                    # paper 额外放行已登记的自定义幅面键
                    ok = saved_rs[k] in allowed[k] or (
                        k == "paper" and saved_rs[k] in loaded_cp)
                    if ok:
                        self.render_settings[k] = saved_rs[k]
                elif k == "custom_papers":
                    continue   # 已前置加载
                elif k == "spool":
                    self.render_settings[k] = str(saved_rs[k])
                elif k in ratio_len and _valid_ratios(saved_rs[k], ratio_len[k]):
                    self.render_settings[k] = [float(x) for x in saved_rs[k]]
                elif k == "layout":
                    clean = self._sanitize_layout(saved_rs[k])
                    self.render_settings[k] = clean
                elif k in ("insulation_specs", "painting_specs",
                           "tracing_specs"):
                    # 规格候选列表：非空字符串列表，去重保序
                    if isinstance(saved_rs[k], (list, tuple)):
                        seen = []
                        for v in saved_rs[k]:
                            v = str(v).strip()
                            if v and v not in seen:
                                seen.append(v)
                        if seen:
                            self.render_settings[k] = seen
            except (TypeError, ValueError):
                pass
        # 顶部编码与恢复后的出图编码对齐（顶部是唯一编码源）
        self.enc_var.set(next((tr(lb) for lb, v in self.encoding_options
                               if v == self.render_settings["encoding"]),
                              tr(self.encoding_options[0][0])))
        self.btn_render_settings = ttkb.Button(render_frame, text=tr("出图设置..."),
                                               command=self._open_render_settings,
                                               bootstyle=(PRIMARY, OUTLINE))
        self.btn_render_settings.pack(side=LEFT, padx=4)
        self.render_summary = ttkb.Label(render_frame, text="", bootstyle=SECONDARY)
        self.render_summary.pack(side=LEFT, padx=6)
        self._update_render_summary()

        # ========== 管线清单（原类型下拉+属性详情位置） ==========
        list_frame = ttkb.Labelframe(right_frame, text=tr("管线清单"), padding=4)
        list_frame.pack(fill=BOTH, expand=YES, padx=4, pady=4)

        list_btns = ttkb.Frame(list_frame)
        list_btns.pack(fill=X, pady=(0, 3))
        self._btn_select_all = ttkb.Button(list_btns, text=tr("全选"),
                                           command=lambda: self._select_all(True),
                                           bootstyle=(INFO, OUTLINE), width=6)
        self._btn_select_all.pack(side=LEFT, padx=2)
        self._btn_clear = ttkb.Button(list_btns, text=tr("清空"),
                                      command=lambda: self._select_all(False),
                                      bootstyle=(SECONDARY, OUTLINE), width=6)
        self._btn_clear.pack(side=LEFT, padx=2)
        ttkb.Label(list_btns, text=tr("筛选:"), bootstyle=SECONDARY).pack(side=LEFT, padx=(8, 2))
        ttkb.Entry(list_btns, textvariable=self._filter_var, width=12).pack(side=LEFT)
        ttkb.Label(list_btns, text=tr("（双击开 PDF）"), bootstyle=SECONDARY).pack(side=LEFT, padx=6)

        list_container = ttkb.Frame(list_frame)
        list_container.pack(fill=BOTH, expand=YES)
        self.pipe_tree = ttkb.Treeview(list_container, columns=("chk", "ref", "name", "has"),
                                       show="headings", bootstyle=PRIMARY)
        self.pipe_tree.heading("chk", text=tr("选"), command=lambda: self._sort_by("chk"))
        self.pipe_tree.heading("ref", text=tr("管线号"), command=lambda: self._sort_by("ref"))
        self.pipe_tree.heading("name", text=tr("文件"), command=lambda: self._sort_by("name"))
        self.pipe_tree.heading("has", text=tr("图"), command=lambda: self._sort_by("has"))
        self.pipe_tree.column("chk", width=34, anchor=CENTER, stretch=False)
        self.pipe_tree.column("ref", width=130, stretch=True)
        self.pipe_tree.column("name", width=130, stretch=True)
        # "图"列存 PDF 状态（✓/Missing/Stale）：宽度按英文 "Missing" 撑够
        self.pipe_tree.column("has", width=64, anchor=CENTER, stretch=False)
        list_scroll = ttkb.Scrollbar(list_container, orient=VERTICAL,
                                     command=self.pipe_tree.yview, bootstyle=ROUND)
        self.pipe_tree.configure(yscrollcommand=list_scroll.set)
        self.pipe_tree.grid(row=0, column=0, sticky=NSEW)
        list_scroll.grid(row=0, column=1, sticky=NS)
        list_container.grid_rowconfigure(0, weight=1)
        list_container.grid_columnconfigure(0, weight=1)
        # 单击：切换勾选并预览；双击：打开已有 PDF；右键：文件操作菜单
        self.pipe_tree.bind("<ButtonRelease-1>", self._on_pipeline_click)
        self.pipe_tree.bind("<Double-Button-1>", self._on_pipeline_double_click)
        self.pipe_tree.bind("<Button-3>", self._on_pipeline_right_click)
        # 管线清单数据：[{path, name, ref, checked, pdf, pdf_stale, missing}]
        self.pipeline_rows = []
        self._row_iids = {}            # tree iid -> 行索引（筛选/排序后不再等于序号）

        # 批量进度条：出图/导出期间显示，取消按钮仅在可取消批次出现
        progress_frame = ttkb.Frame(list_frame)
        progress_frame.pack(fill=X, pady=(4, 0))
        self.progress_var = tk.DoubleVar(value=0.0)
        self.progress_bar = ttkb.Progressbar(progress_frame, maximum=100,
                                              variable=self.progress_var,
                                              bootstyle=(SUCCESS, STRIPED))
        self.progress_bar.pack(side=LEFT, fill=X, expand=YES)
        self.btn_cancel = ttkb.Button(progress_frame, text=tr("取消"), width=6,
                                      command=self._on_cancel_batch,
                                      bootstyle=(DANGER, OUTLINE))
        # 默认不 pack；_set_batch_progress 按需显示

        # 状态栏
        self.status_var = tk.StringVar()
        self.status_var.set(tr("就绪"))
        status_bar = ttkb.Label(self.root, textvariable=self.status_var, bootstyle=(INVERSE, SECONDARY),
                                anchor=W, padding=(8, 4))
        status_bar.pack(fill=X, side=BOTTOM)

        # 菜单栏：语言切换 = 销毁重建窗口（main 循环里重建整个界面），
        # 两个选项各用母语书写（中文/English）天然双语，当前语言打勾
        menubar = tk.Menu(self.root)
        # 「文件」菜单：编码 radiobutton 与 enc_var 共享（trace 直接触发
        # 重读回调），值用当前语言显示文本，勾选状态自动同步；
        # postcommand 在每次展开前刷新灰化（导出需勾选管线里有改号）
        file_menu = tk.Menu(menubar, tearoff=0, postcommand=self._sync_file_menu)
        self._file_menu = file_menu
        enc_menu = tk.Menu(file_menu, tearoff=0)
        for lb, _v in self.encoding_options:
            enc_menu.add_radiobutton(label=tr(lb), value=tr(lb),
                                     variable=self.enc_var)
        file_menu.add_cascade(label=tr("编码"), menu=enc_menu)
        file_menu.add_separator()
        file_menu.add_command(label=tr("导出编号 JSON"),
                              command=self._on_export_weld_numbers)
        file_menu.add_command(label=tr("导入编号 JSON"),
                              command=self._on_import_weld_numbers)
        menubar.add_cascade(label=tr("文件"), menu=file_menu)
        lang_menu = tk.Menu(menubar, tearoff=0)
        self._lang_var = tk.StringVar(value=current_lang())
        lang_menu.add_radiobutton(label="中文", value="zh", variable=self._lang_var,
                                  command=lambda: self._switch_lang("zh"))
        lang_menu.add_radiobutton(label="English", value="en", variable=self._lang_var,
                                  command=lambda: self._switch_lang("en"))
        menubar.add_cascade(label=tr("语言"), menu=lang_menu)
        # 「图框」菜单：材料表/切管表/标题栏字段/DXF 图框按幅面分套设置
        # （图幅设置弹窗 + 预览拖拽编辑），及一键恢复默认布局（无自定义
        # 布局时展开前灰化，同文件菜单 postcommand 模式）
        frame_menu = tk.Menu(menubar, tearoff=0,
                             postcommand=self._sync_frame_menu)
        self._frame_menu = frame_menu
        frame_menu.add_command(label=tr("图幅设置..."),
                               command=self._open_paper_settings)
        frame_menu.add_command(label=tr("重置图框布局"),
                               command=self._reset_layout)
        menubar.add_cascade(label=tr("图框"), menu=frame_menu)
        # 「建模」菜单：SQLite 材料库 + 链式拼装反向生成 PCF（阶段1 定稿：
        # 材料先行、直管顺延只输长度、弯头显式转向、不允许管道中断）
        model_menu = tk.Menu(menubar, tearoff=0)
        model_menu.add_command(label=tr("材料库..."),
                               command=self._open_material_library)
        model_menu.add_command(label=tr("等级管理..."),
                               command=self._open_spec_manager)
        model_menu.add_command(label=tr("管线建模..."),
                               command=self._open_pipeline_builder)
        menubar.add_cascade(label=tr("建模"), menu=model_menu)
        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label=tr("关于 PCF 收集器"), command=self._show_about)
        menubar.add_cascade(label=tr("帮助"), menu=help_menu)
        self.root.config(menu=menubar)
        self._update_action_states()      # 初始无清单：可操作项先灰掉

    def _update_action_states(self):
        """操作按钮按前置条件集中灰掉：任务进行中/无清单/无勾选时点不开
        的操作直接置灰（替代点开后弹提示框，状态前置可见）。行数与勾选
        变化经 _redraw_list、扫描/出图任务起止时都刷新到此处。"""
        busy = self._scanning or self._exporting or self._render_busy
        has_rows = bool(self.pipeline_rows)
        n_checked = sum(1 for r in self.pipeline_rows if r["checked"])
        on, off = ["!disabled"], ["disabled"]
        # 生成轴测图：需勾选且无任务；合并出图：至少勾 2 条；导出表格：
        # 需清单且无任务（导出范围可选全部，无勾选也可用）
        self.btn_render.state(on if n_checked >= 1 and not busy else off)
        self.btn_merge.state(on if n_checked >= 2 and not busy else off)
        self.btn_export.state(on if has_rows and not busy else off)
        # 全选/清空只看有没有行（扫描中勾选无害，行在完成时整体替换）
        for b in (self._btn_select_all, self._btn_clear):
            b.state(on if has_rows else off)

    def _sync_frame_menu(self):
        """「图框」菜单展开前刷新：无自定义布局时灰掉重置项"""
        self._frame_menu.entryconfigure(
            tr("重置图框布局"),
            state="normal" if self.render_settings.get("layout")
            else "disabled")

    # ==================== 跨线程 UI 泵 ====================

    def _post(self, fn):
        """工作线程投递 UI 操作，由主线程 _drain_ui_queue 执行"""
        self._ui_queue.put(fn)

    def _drain_ui_queue(self):
        """主线程轮询泵：批量执行工作线程投递的 UI 操作"""
        while True:
            try:
                fn = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                fn()
            except Exception:
                traceback.print_exc()
                log = getattr(self, "_crash_log", None)
                if log:
                    log.write(f"[UI 泵异常 {time.strftime('%H:%M:%S')}]\n")
                    traceback.print_exc(file=log)
                    log.flush()
        self.root.after(50, self._drain_ui_queue)

    # ==================== 事件处理 ====================

    def _on_open_pcf_folder(self):
        """打开 PCF 文件夹：不建数据库，直接列管线清单；出图/预览/导出均读 PCF"""
        if self._render_lock.locked() or self._exporting:
            messagebox.showinfo(tr("打开PCF文件夹"),
                                tr("请等当前渲染/导出任务完成后再切换文件夹"),
                                parent=self.root)
            return
        last = self._settings.get("last_folder")
        folder = filedialog.askdirectory(
            title=tr("选择包含 PCF 文件的文件夹"),
            initialdir=last if isinstance(last, str) and os.path.isdir(last) else None)
        if not folder:
            return
        encoding = self._encoding_value()   # 主线程取好，工作线程不碰 Tk 变量
        self._gen += 1
        gen = self._gen
        self._scanning = True
        self.btn_new.config(state=tk.DISABLED)
        self._update_action_states()      # 扫描中：出图/合并/导出全灰
        self.status_var.set(tr("正在扫描 PCF 文件..."))
        thread = threading.Thread(target=self._scan_pcf_folder,
                                  args=(folder, gen, encoding), daemon=True)
        thread.start()

    def _encoding_value(self):
        """顶部编码下拉的实际值（auto/gbk/...）；下拉显示经 tr 翻译，按显示值匹配"""
        label = self.enc_var.get()
        return next((v for lb, v in self.encoding_options if tr(lb) == label), "auto")

    def _on_encoding_changed(self):
        """顶部编码 = 全局唯一编码源：同步出图设置；已打开的清单重读管线号"""
        # 构建界面时 enc_var 的 trace 可能早于 render_settings 创建
        if not hasattr(self, "render_settings"):
            return
        value = self._encoding_value()
        self.render_settings["encoding"] = value
        if hasattr(self, "render_summary"):
            self._update_render_summary()
        # 仅在已有清单时后台重读 ref（不重置勾选/排序/筛选）
        if not hasattr(self, "pipeline_rows") or not self.pipeline_rows:
            return
        paths = [r["path"] for r in self.pipeline_rows]
        gen = self._gen
        rows_version = self._rows_version
        self._ref_req += 1
        req = self._ref_req

        def work():
            refs = []
            systems = []
            import pcf_renderer
            for p in paths:
                try:
                    refs.append(_read_pipeline_reference(p, value))
                except OSError:
                    refs.append("")
                try:
                    systems.append(pcf_renderer.is_system_pcf(p, value))
                except OSError:
                    systems.append(False)

            def apply():
                if (gen != self._gen or req != self._ref_req
                        or rows_version != self._rows_version):
                    return
                for r, ref, system in zip(self.pipeline_rows, refs, systems):
                    if ref:
                        r["ref"] = ref
                    r["system"] = system
                self._redraw_list()
            self._post(apply)

        threading.Thread(target=work, daemon=True).start()

    def _scan_pcf_folder(self, folder, gen=0, encoding="auto"):
        """后台扫描：递归收集 .pcf 并读取各文件的管线号（PIPELINE-REFERENCE）"""
        try:
            files = sorted(os.path.join(r, f)
                           for r, _, fs in os.walk(folder)
                           for f in fs if f.lower().endswith(".pcf"))
            if not files:
                raise FileNotFoundError(tr("文件夹中没有 .pcf 文件"))
            rows = []
            import pcf_renderer
            for i, f in enumerate(files):
                ref = ""
                system = False
                try:
                    ref = _read_pipeline_reference(f, encoding)
                except OSError:
                    pass
                # 系统图（SYSTEM-ISOMETRIC-REFERENCE）：预览/批量出图走合并
                # 样式（后端判定），清单列显示后缀
                try:
                    system = pcf_renderer.is_system_pcf(f, encoding)
                except OSError:
                    pass
                rows.append((f, ref, system))
                self._post(lambda c=i + 1, t=len(files): self.status_var.set(
                    tr("扫描管线 {c}/{t}").format(c=c, t=t)))

            def done():
                if gen != self._gen:
                    return
                self._scanning = False
                self.btn_new.config(state=tk.NORMAL)
                self._rows_version += 1
                self._settings["last_folder"] = folder
                self._persist_settings()
                self.pipeline_rows.clear()
                for f, ref, system in rows:
                    stem = os.path.splitext(os.path.basename(f))[0]
                    # 输出镜像输入相对路径（严格作用域配套）：同名 stem 落
                    # 不同子目录时输出各归各的子目录，互不冲突
                    rel = os.path.splitext(os.path.relpath(f, folder))[0]
                    pdf = os.path.join(folder, "drawings", rel + ".pdf")
                    mtime = self._pdf_is_stale(f, pdf)
                    self.pipeline_rows.append({
                        "path": f, "name": stem, "ref": ref or stem, "folder": folder,
                        "checked": True, "system": system,
                        "pdf": pdf if os.path.isfile(pdf) else None,
                        "pdf_stale": mtime,
                        "missing": False,
                    })
                self._redraw_list()
                self.status_var.set(
                    tr("管线清单：{n} 条（来源 {folder}）").format(
                        n=len(rows), folder=folder))
                # 扫描期间用户改了编码：用新编码重读一次，避免旧编码结果残留
                if encoding != self._encoding_value():
                    self._on_encoding_changed()
            self._post(done)
        except Exception:
            err = traceback.format_exc()

            def fail():
                if gen != self._gen:
                    return
                self._scanning = False
                self.btn_new.config(state=tk.NORMAL)
                self._update_action_states()   # 失败路径不重画清单，手动刷
                self.status_var.set(tr("打开文件夹失败"))
                messagebox.showerror(tr("打开PCF文件夹失败"), err[-1500:])
            self._post(fail)

    @staticmethod
    def _pdf_is_stale(pcf_path, pdf_path):
        """PDF 存在且比 PCF 旧 → True（图列显示"更新"）；无 PDF → False"""
        try:
            return (os.path.isfile(pdf_path)
                    and os.path.getmtime(pdf_path) < os.path.getmtime(pcf_path))
        except OSError:
            return False

    def _visible_rows(self):
        """按筛选文本 + 排序得到当前可见行（行索引列表）。

        iid 用行在 pipeline_rows 中的真实下标，筛选/排序只改变插入顺序，
        勾选状态始终落在行字典上，重绘不丢。"""
        text = (self._filter_var.get() or "").strip().lower()
        indexed = list(enumerate(self.pipeline_rows))
        if text:
            indexed = [(i, r) for i, r in indexed
                       if text in (r["ref"] + " " + r["name"]).lower()]
        key = self._sort_key
        if key:
            col, desc = key
            if col == "chk":
                f = lambda ir: (not ir[1]["checked"], ir[1]["ref"].lower())
            elif col == "has":
                f = lambda ir: (not ir[1]["pdf"], not ir[1].get("pdf_stale"),
                                ir[1]["ref"].lower())
            else:
                f = lambda ir: ir[1][col].lower()
            indexed.sort(key=f, reverse=desc)
        return indexed

    def _redraw_list(self):
        """Rebuild pipeline Treeview rows from the visible/sorted view."""
        if not hasattr(self, "pipe_tree"):
            return
        self.pipe_tree.delete(*self.pipe_tree.get_children())
        self._row_iids = {}
        for i, r in self._visible_rows():
            has = tr("缺") if r.get("missing") else (
                tr("更新") if r.get("pdf_stale") else ("✓" if r["pdf"] else ""))
            # 系统图在管线号列加后缀：预览/出图将走合并样式（A1/减法/配色）
            ref_text = r["ref"] + (tr(" [系统图]") if r.get("system") else "")
            iid = str(i)
            self._row_iids[iid] = i
            self.pipe_tree.insert("", tk.END, iid=iid,
                                  values=("☑" if r["checked"] else "☐",
                                          ref_text, r["name"], has))
            if r.get("missing"):
                self.pipe_tree.item(iid, tags=("missing",))
            elif r.get("pdf_stale"):
                self.pipe_tree.item(iid, tags=("stale",))
        self.pipe_tree.tag_configure("missing", foreground="#c0392b")
        self.pipe_tree.tag_configure("stale", foreground="#b9770e")
        # 行数/勾选变化的总漏斗：顺带刷新操作按钮灰化状态
        self._update_action_states()

    def _sort_by(self, col):
        cur = self._sort_key
        desc = not cur[1] if cur and cur[0] == col else False
        self._sort_key = (col, desc)
        self._redraw_list()

    def _refresh_pdf_flags(self):
        """出图后刷新"图"列与预览（保留勾选状态）"""
        for r in self.pipeline_rows:
            folder = r.get("folder") or os.path.dirname(r["path"])
            rel = os.path.splitext(os.path.relpath(r["path"], folder))[0]
            f = os.path.join(folder, "drawings", rel + ".pdf")
            r["pdf"] = f if os.path.isfile(f) else None
            r["pdf_stale"] = self._pdf_is_stale(r["path"], f) if r["pdf"] else False
            r["missing"] = not os.path.isfile(r["path"])
        self._redraw_list()

    def _revalidate_rows(self, rows=None):
        """出图/导出前复查源文件是否还在（扫描后被删/移走的即时标记）。
        返回缺失行列表。"""
        rows = self.pipeline_rows if rows is None else rows
        missing = []
        for r in rows:
            r["missing"] = not os.path.isfile(r["path"])
            if r["missing"]:
                missing.append(r)
        self._redraw_list()
        return missing

    def _select_all(self, on):
        # 只作用于当前筛选可见行：筛选出子集后全选/清空符合直觉
        for _, r in self._visible_rows():
            r["checked"] = on
        self._redraw_list()

    def _row_from_event(self, event):
        iid = self.pipe_tree.identify_row(event.y)
        if not iid:
            return None
        try:
            return self.pipeline_rows[self._row_iids.get(iid, int(iid))]
        except (ValueError, IndexError):
            return None

    def _on_pipeline_click(self, event):
        iid = self.pipe_tree.identify_row(event.y)
        if not iid:
            return
        r = self._row_from_event(event)
        if r is None:
            return
        if self.pipe_tree.identify_column(event.x) == "#1":   # "选"列
            r["checked"] = not r["checked"]
            self._redraw_list()
        self._start_live_preview(r["path"], r["ref"])

    def _on_pipeline_double_click(self, event):
        """双击行：已有 PDF 直接用系统默认阅读器打开；没有则先预览"""
        r = self._row_from_event(event)
        if r is None:
            return
        pdf = r.get("pdf")
        if pdf and os.path.isfile(pdf):
            try:
                os.startfile(pdf)
            except OSError as exc:
                messagebox.showerror(tr("打开 PDF 失败"), str(exc), parent=self.root)
        else:
            self._start_live_preview(r["path"], r["ref"])

    def _on_pipeline_right_click(self, event):
        r = self._row_from_event(event)
        if r is None:
            return
        iid = self.pipe_tree.identify_row(event.y)
        self.pipe_tree.selection_set(iid)
        menu = tk.Menu(self.root, tearoff=0)
        pdf = r.get("pdf")
        pdf_ok = bool(pdf and os.path.isfile(pdf))
        menu.add_command(label=tr("打开 PDF"), state=tk.NORMAL if pdf_ok else tk.DISABLED,
                         command=lambda: self._open_path(pdf))
        folder = r.get("folder") or os.path.dirname(r["path"])
        drawings = os.path.join(folder, "drawings")
        menu.add_command(label=tr("打开输出目录"),
                         state=tk.NORMAL if os.path.isdir(drawings) else tk.DISABLED,
                         command=lambda: self._open_path(drawings))
        pcf_ok = os.path.isfile(r["path"])
        menu.add_command(label=tr("在资源管理器中选中 PCF"),
                         state=tk.NORMAL if pcf_ok else tk.DISABLED,
                         command=lambda: self._reveal_file(r["path"]))
        menu.add_separator()
        menu.add_command(label=tr("重新预览"), state=tk.NORMAL if pcf_ok else tk.DISABLED,
                         command=lambda: self._start_live_preview(r["path"], r["ref"]))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    @staticmethod
    def _open_path(path):
        if path and os.path.exists(path):
            try:
                os.startfile(path)
            except OSError:
                pass

    @staticmethod
    def _reveal_file(path):
        """资源管理器中选中文件（/select,<path> 必须是同一参数）；
        路径不存在或调用失败时退回打开所在目录"""
        if not path or not os.path.exists(path):
            return
        try:
            import subprocess
            subprocess.Popen(["explorer", "/select," + os.path.normpath(path)])
        except OSError:
            try:
                os.startfile(path if os.path.isdir(path) else os.path.dirname(path))
            except OSError:
                pass

    def _start_live_preview(self, pcf_path, ref="", open_marks=None,
                            bolt_marks=False):
        """后台实时渲染该管线的纯图面（不出文件、无图框/材料表）"""
        if not pcf_path or not os.path.isfile(pcf_path):
            self.status_var.set(tr("原始 PCF 文件缺失，无法预览，请重新打开 PCF 文件夹"))
            return
        if not self._render_lock.acquire(blocking=False):
            # 锁被占说明预览/出图/合并正在渲染：不动 token（旧预览的
            # UI 回帖别打断），提示后直接放弃本次请求
            self.status_var.set(tr("已有渲染任务进行中，请等它完成后再预览"))
            return
        self._preview_token = getattr(self, "_preview_token", 0) + 1
        token = self._preview_token
        # _preview_path 不在此处赋值：它与画布场景在 _show_scene 里原子
        # 绑定——曾因发起即指向新文件，新预览失败后旧场景仍在画布上，
        # 点焊点把 A 的覆盖写进 B 的键（静默数据污染）
        self._preview_ref = ref
        s = self.render_settings
        self.status_var.set(tr("预览渲染中：{name} ...").format(name=ref or pcf_path))
        # 焊点覆盖快照：渲染期间用户在别的文件上改号不会动这份拷贝，
        # 也杜绝主线程改字典与后台遍历并发触发的 RuntimeError
        weld_snapshot = dict(self._weld_overrides.get(pcf_path) or {})

        def work():
            try:
                import pcf_renderer
                scene, result = pcf_renderer.render_preview_scene(
                    pcf_path, north_axis=s["north"],
                    quadrant=(self._preview_quadrant or s["quadrant"]),
                    paper=s["paper"], to_scale=s["to_scale"],
                    nts_min_mm=s["nts_min"], nts_max_mm=s["nts_max"],
                    skew_deg=s["skew"], encoding=s.get("encoding", "auto"),
                    bom_col_ratios=s.get("bom_ratios"),
                    cut_col_ratios=s.get("cut_ratios"),
                    layout=s.get("layout"),
                    weld_number_overrides=weld_snapshot,
                    open_marks=open_marks, bolt_marks=bolt_marks)
                if token == self._preview_token:
                    self._post(lambda: self._show_scene(
                        scene, result, ref, pcf_path))
            except Exception as exc:
                err = str(exc)

                def fail():
                    self.status_var.set(tr("预览失败：{err}").format(err=err[:120]))
                if token == self._preview_token:
                    self._post(fail)
            finally:
                self._render_lock.release()

        threading.Thread(target=work, daemon=True).start()

    def _show_scene(self, scene, result=None, label="", path=_UNSET):
        """缓存矢量场景并回放到预览画布：按墨迹 bbox 裁剪 + 适配缩放。
        path 显式传入时与场景原子绑定（焊点改号据此定位覆盖表所属文件）。
        新预览接管画布：若处于图框布局编辑态，先静默拆掉（清状态+关弹窗）"""
        self._teardown_layout_edit()
        c = self.preview_canvas
        c.delete("all")
        cw, ch = max(c.winfo_width(), 80), max(c.winfo_height(), 60)
        if not scene.items:
            # 空场景也要清缓存并绑定 path：否则旧场景残留缓存，窗口
            # resize 会把已清掉的旧图重放回来
            self._preview_scene = None
            self._preview_result = None
            self._preview_page = 0
            self._weld_items = []
            self._comp_items = []
            self._hover_title_var.set("")
            self._update_page_nav()
            if path is not _UNSET:
                self._preview_path = path
            c.create_text(cw // 2, ch // 2, text=tr("（该管线无图面内容）"),
                          fill="#c0c0c0")
            return
        self._preview_scene = scene
        self._preview_result = result
        self._preview_page = 0
        self._refresh_preview_item_caches()
        self._hover_title_var.set("")
        self._preview_label = label
        if path is not _UNSET:
            self._preview_path = path
        # 新图重置视图：回到自动 fit 居中
        self._preview_zoom = None
        self._preview_off = (0.0, 0.0)
        self._update_page_nav()
        self._draw_scene()
        qtag = tr(" · 象限 {q}（仅预览）").format(q=self._preview_quadrant) \
            if self._preview_quadrant else ""
        self.status_var.set(
            (tr("预览：{label}").format(label=label) if label else tr("预览完成")) + qtag)

    def _scene_font(self, size_pt, bold, k, cjk=False, family=None):
        """pt 字号 × 缩放系数 → Tk 像素字体（负字号=像素）。返回 (Font, ascent)，
        ascent 用于把 fpdf 的基线 y 换算成 Tk 的文字顶 y。cjk=True 时用系统
        雅黑（PCF 中文 MESSAGE 等文本，Tk 的 Helvetica 族无中文字形）。
        family 为 DXF 图框文字的具名字体提示——Tk 族名是本地化名（中文
        Windows 只认「仿宋/黑体」，英文名 FangSong/SimHei 不在 families
        里，须双名试探），都没有时回退雅黑。"""
        px = max(4, round(size_pt / 72 * 25.4 * k))
        fams = self._tk_families()
        if family:
            cn = _TK_CN_FAMILY.get(family)
            name = family if family in fams else (cn if cn in fams else "")
            if not name:
                name = ("Microsoft YaHei" if "Microsoft YaHei" in fams
                        else "微软雅黑")   # 系统缺该字体：回退雅黑
        else:
            cjk_name = "Microsoft YaHei" if "Microsoft YaHei" in fams \
                else "微软雅黑"
            name = cjk_name if cjk else "Helvetica"
        key = (bool(bold), px, name)
        cached = self._font_cache.get(key)
        if cached is None:
            f = tkfont.Font(family=name, size=-px,
                            weight=("bold" if bold else "normal"))
            cached = (f, f.metrics("ascent"))
            self._font_cache[key] = cached
        return cached

    def _tk_families(self):
        """系统 Tk 字体族集合（懒加载一次）。"""
        fams = getattr(self, "_tk_fam_set", None)
        if fams is None:
            self._tk_fam_set = fams = set(tkfont.families())
        return fams

    @staticmethod
    def _scene_color(rgb):
        return f"#{rgb[0]:02x}{rgb[1]:02x}{rgb[2]:02x}"

    def _preview_view_params(self, page, include_furniture):
        """当前视图 (k, ox, oy) + 画布尺寸：zoom None = 自动 fit 居中。

        普通预览按全部墨迹 bbox + 6mm 外边距裁剪；布局编辑（include_
        furniture）按整页——图框本身就是编辑对象。滚轮从 fit 态进入
        缩放时据此直接固化参数，不再先整帧重画一遍来「物化」fit 视图。
        """
        c = self.preview_canvas
        if include_furniture:
            bx0, by0, bx1, by1 = 0.0, 0.0, page.page_w_mm, page.page_h_mm
        else:
            x0, y0, x1, y1 = page.ink_bbox_mm or (0.0, 0.0, page.page_w_mm, page.page_h_mm)
            pad = 6.0
            bx0, by0 = max(0.0, x0 - pad), max(0.0, y0 - pad)
            bx1, by1 = min(page.page_w_mm, x1 + pad), min(page.page_h_mm, y1 + pad)
        bw, bh = max(bx1 - bx0, 1e-6), max(by1 - by0, 1e-6)
        cw, ch = max(c.winfo_width(), 80), max(c.winfo_height(), 60)
        # 视图状态：zoom None = 自动 fit；否则 k 为 px/mm 缩放系数
        if getattr(self, "_preview_zoom", None) is None:
            k = min(cw / bw, ch / bh)
            ox = (cw - bw * k) / 2 - bx0 * k
            oy = (ch - bh * k) / 2 - by0 * k
        else:
            k = self._preview_zoom
            ox, oy = self._preview_off
        return (k, ox, oy, cw, ch)

    def _draw_scene(self, include_furniture=False, ss=None):
        """按当前缩放/平移状态把缓存场景回放到画布（全矢量，缩放无损）。
        include_furniture=True 按整页回放、家具图元照画且不叠加 GUI 角标
        （北向标/焊点标记）——图幅设置预览编辑模式用它画含家具全场景。
        ss 覆盖位图层超采样倍数（滚轮手势传 1 草稿快画，None=_SS 全质感）。
        """
        scene = self._active_scene()
        if scene is None:
            return
        # NTS 多页：回放当前页（同源后预览与 PDF 同分页，逐页所见即所得）
        pages = scene.pages or [scene]
        idx = min(getattr(self, "_preview_page", 0), len(pages) - 1)
        self._preview_page = idx
        page = pages[idx]
        c = self.preview_canvas
        self._clear_weld_hover()
        k, ox, oy, cw, ch = self._preview_view_params(page, include_furniture)
        self._preview_view = (k, ox, oy)
        c.delete("all")
        PX = lambda v: v * k + ox           # 页 mm → 画布 px
        PY = lambda v: v * k + oy
        if HAS_AA:
            # 抗锯齿路径：矢量层画进超采样 PIL 图，LANCZOS 降采样贴底
            self._draw_scene_vectors_pil(c, page.items, PX, PY, k, cw, ch,
                                         include_furniture, ss)
        else:
            for i, item in enumerate(page.items):
                if item.kind == "text":
                    continue
                if not include_furniture and item.tags and "furniture" in item.tags:
                    continue   # 家具固定角落画，不随场景变换（见 _draw_preview_furniture）
                tag = ("elem", str(i), item.kind)
                col = self._scene_color(item.color)
                fill = self._scene_color(item.fill) if item.fill else ""
                wpx = max(1, round(item.width * k))
                if item.kind == "line":
                    c.create_line(PX(item.pts[0][0]), PY(item.pts[0][1]),
                                  PX(item.pts[1][0]), PY(item.pts[1][1]),
                                  fill=col, width=wpx, tags=tag,
                                  dash=(max(1, round(item.dash * k)),) * 2
                                  if item.dash else None)
                elif item.kind == "rect":
                    x, y, w, h = item.box
                    c.create_rectangle(PX(x), PY(y), PX(x + w), PY(y + h),
                                       outline=col if item.stroke else "",
                                       width=wpx, fill=fill, tags=tag)
                elif item.kind == "ellipse":
                    x, y, w, h = item.box
                    c.create_oval(PX(x), PY(y), PX(x + w), PY(y + h),
                                  outline=col if item.stroke else "",
                                  width=wpx, fill=fill, tags=tag)
                elif item.kind == "polygon":
                    c.create_polygon(
                        [v for p in item.pts for v in (PX(p[0]), PY(p[1]))],
                        outline=col if item.stroke else "", width=wpx,
                        fill=fill, tags=tag)
        # 文字层两路共用：水平文字走 Tk 系统字体（本就抗锯齿）；带矩阵
        # 的（iso 斜切/旋转）在有 PIL 时按 CTM 真变形贴进位图层
        for i, item in enumerate(page.items):
            if item.kind == "text":
                if not include_furniture and item.tags and "furniture" in item.tags:
                    continue
                if HAS_AA and (item.matrix is not None or
                               float(getattr(item, "wf", 1.0) or 1.0) != 1.0):
                    continue   # 斜切/宽度因子文字已贴位图层
                self._draw_scene_text(c, item, PX, PY, k,
                                      ("elem", str(i), "text"))
        if not include_furniture:
            self._draw_preview_furniture(c, page, cw, ch)
            self._draw_weld_marks(c, k, ox, oy)

    def _refresh_preview_item_caches(self):
        """按当前页重建焊点/元件拾取缓存（多页翻页后必须重扫本页 items）"""
        scene = self._active_scene()
        if scene is None:
            self._weld_items = []
            self._comp_items = []
            return
        page = (scene.pages or [scene])[getattr(self, "_preview_page", 0)]
        self._weld_items = [(i, it) for i, it in enumerate(page.items)
                            if it.tags and it.tags[0] == "weld"]
        # 元件/直管图元 + 包围盒（悬停提示按 6px 阈值几何拾取，先过 bbox
        # 预筛降开销）；渲染端标签后两位是 ITEM-CODE/描述
        self._comp_items = [
            (it, bb) for it in page.items
            if (bb := self._scene_item_bbox(it)) and
            it.tags and it.tags[0] in ("component", "pipe")]

    def _set_preview_page(self, idx):
        """NTS 多页翻页：重置视图 fit + 重扫拾取缓存后重画"""
        scene = self._active_scene()
        if scene is None or not scene.pages:
            return
        idx = max(0, min(idx, len(scene.pages) - 1))
        if idx == getattr(self, "_preview_page", 0):
            return
        self._preview_page = idx
        self._refresh_preview_item_caches()
        self._preview_zoom = None     # 换页回到自动 fit
        self._preview_off = (0.0, 0.0)
        self._update_page_nav()
        self._redraw_preview()

    def _update_page_nav(self):
        """翻页栏常驻状态：多页显示 n/N 并按边界启用 ◀/▶，单页/无
        场景禁用置空——控件固定占位在「操作」行，画布高度恒定不变。"""
        scene = self._active_scene()
        pages = scene.pages if (scene is not None and scene.pages) else None
        page = getattr(self, "_preview_page", 0)
        if pages and len(pages) > 1:
            self._page_nav_var.set(
                tr("{n} / {t}").format(
                    n=page + 1, t=len(pages)))
            self._page_prev_btn.state(
                ["!disabled"] if page > 0 else ["disabled"])
            self._page_next_btn.state(
                ["!disabled"] if page < len(pages) - 1 else ["disabled"])
        else:
            self._page_nav_var.set("")
            self._page_prev_btn.state(["disabled"])
            self._page_next_btn.state(["disabled"])

    @staticmethod
    def _weld_anchor_px(item, k, ox, oy):
        """焊点图元的视觉中心（画布像素），用于画"已手动改号"小点"""
        if item.kind == "line":
            (ax, ay), (bx, by) = item.pts[0], item.pts[1]
            x, y = (ax + bx) / 2, (ay + by) / 2
        elif item.kind in ("rect", "ellipse"):
            x, y, w, h = item.box
            x, y = x + w / 2, y + h / 2
        elif item.pts:
            xs = [p[0] for p in item.pts]
            ys = [p[1] for p in item.pts]
            x, y = (min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2
        else:
            return None    # 无几何图元没有视觉中心（防御，实际 weld 都有）
        return x * k + ox, y * k + oy

    def _draw_weld_marks(self, c, k, ox, oy):
        """已手动改号的焊点画橙色小圈：不遮挡本体，只作"与自动号不同"标记。
        编号本身按定稿规则不落库，这里仅提示当前会话覆盖表中有值。"""
        path = getattr(self, "_preview_path", None)
        if not path:
            return
        ov = self._weld_overrides.get(path) or {}
        if not ov:
            return
        for _, item in self._weld_items:
            if item.tags[2] not in ov:
                continue
            anchor = self._weld_anchor_px(item, k, ox, oy)
            if anchor is None:
                continue
            x, y = anchor
            r = 3.5
            c.create_oval(x - r, y - r, x + r, y + r,
                          outline="#d35400", width=1.4, tags=("weldmark",))

    def _draw_preview_furniture(self, c, scene, cw, ch):
        """指北针/NTS 戳固定在预览画布角落，不随 fit/缩放/平移。

        它们与管线内容无几何关联：若按场景页坐标画，内容居中后小图的
        家具会跑出画布；fit 墨迹范围已在场景端剔除它们（render._ink）。
        北向标中心记到 _north_arrow_pt：单击热区切预览象限（见
        _hit_north_arrow / _cycle_preview_quadrant）。
        """
        north = None
        nts = False
        for item in scene.items:
            if not (item.tags and "furniture" in item.tags):
                continue
            if item.kind == "line" and north is None:
                (x1, y1), (x2, y2) = item.pts
                north = math.atan2(y2 - y1, x2 - x1)   # 页/画布同为 y 向下
            elif item.kind == "text" and "NOT TO SCALE" in item.text:
                nts = True
        self._north_arrow_pt = None
        if north is not None:
            # 自适应贴角（同出图版 sheet_tables._draw_north_arrow 思路）：
            # 箭杆+N 字形整体包围盒平移到距画布左/上边 12px——朝左象限
            # N 不压画布边（原钉死 (34,48) 时 SE 象限 N 左缘仅 ~1.4px）、
            # 朝右象限中心不悬空，四象限恒钉同一留白框
            dx, dy = math.cos(north), math.sin(north)
            w, h = _north_n_metrics(self.root)
            nx, ny = dx * 33.0, dy * 33.0          # N 中心（tip 外 11px）
            xs = (-dx * 6, dx * 22, nx - w / 2, nx + w / 2)
            ys = (-dy * 6, dy * 22, ny - h / 2, ny + h / 2)
            cx, cy = 12.0 - min(xs), 12.0 - min(ys)
            self._north_arrow_pt = (cx, cy)
            tipx, tipy = cx + dx * 22, cy + dy * 22
            if HAS_AA:
                # 箭头走 2× 超采样位图：Tk canvas 线条无 AA，10px 级三角
                # 尖端被像素网格截成平顶（系统显示缩放对 DPI-unaware 的
                # exe 只做位图拉伸，救不了）；N 字母仍用 Tk 文字（ClearType）
                photo, w2, h2 = _north_arrow_photo(self.root, north)
                c.create_image(cx - w2, cy - h2, image=photo, anchor="nw")
            else:
                c.create_line(cx - dx * 6, cy - dy * 6, tipx, tipy,
                              width=2, arrow=tk.LAST, fill="#333333")
            c.create_text(tipx + dx * 11, tipy + dy * 11, text="N",
                          font=_N_FONT, fill="#333333")
        if nts:
            c.create_text(12, ch - 10, text="NOT TO SCALE",
                          font=("Helvetica", 9, "bold"), anchor="sw",
                          fill="#666666")

    def _draw_scene_text(self, c, item, PX, PY, k, tag):
        """文字回放。普通文字整串画；带矩阵的（iso_text 尺寸数字/等级号/
        坡度比例、旋转标签）逐字符沿基线步进、字形沿 CTM 上方向立起。
        PDF 的 iso_text 是平面斜切——字高沿 up（与基线呈 60/120°），
        整串纯旋转的字顶方向恒垂直基线，预览与出图方向不一致（用户
        实锤 2026-12-16：尺寸标注文字方向与 PDF 不同）；逐字符近似斜切
        对纯旋转帧退化为同视觉，无需分流。"""
        col = self._scene_color(item.color)
        cjk = self._text_has_cjk(item.text)
        fam = getattr(item, "font", "") or None   # DXF 具名字体提示
        if item.matrix is None:
            font, ascent = self._scene_font(item.size, item.bold, k,
                                            cjk=cjk, family=fam)
            x, y = item.pts[0]
            if float(getattr(item, "wf", 1.0) or 1.0) != 1.0:
                # DXF 宽度因子（无 PIL 仿射的降级）：按记录宽度（已含
                # 因子）逐字符压缩步进——总宽与 PDF 一致，字形不缩
                widths = item.widths or tuple(
                    font.measure(ch) / k for ch in item.text)
                adv = 0.0
                for ch, w in zip(item.text, widths):
                    c.create_text(PX(x + adv), PY(y) - ascent, text=ch,
                                  fill=col, font=font, anchor="nw", tags=tag)
                    adv += w
                return
            # fpdf text() 的 y 是基线；Tk anchor=nw 从顶画，先减 ascent
            c.create_text(PX(x), PY(y) - ascent, text=item.text,
                          fill=col, font=font, anchor="nw", tags=tag)
            return
        m = item.matrix
        dx, dy = m[0], m[1]             # CTM x 轴 = 基线方向（页 mm，y 向下）
        ux, uy = -m[2], -m[3]           # CTM (0,-1) = 字形上方向
        font, _asc = self._scene_font(
            item.size * (math.hypot(dx, dy) or 1.0), item.bold, k,
            cjk=cjk, family=fam)
        # Tk 正角为视觉逆时针（屏幕 y 向下时旋转阵为
        # [[cosθ, sinθ], [-sinθ, cosθ]]）。angle=0 字形向上 (0,-1)，
        # 转 θ 后为 (-sinθ, -cosθ)；令其等于 (ux, uy) 得
        # θ = atan2(-ux, -uy)。
        char_ang = math.degrees(math.atan2(-ux, -uy))
        nun = math.hypot(ux, uy) or 1.0
        # 放置按「绕对齐点旋转」：对齐点 = 字符基线位置沿 up 上移半个
        # 行框高（Tk 行框中心），anchor="center" 使 Tk 以对齐点为旋转
        # 不动点（对齐字心而非框角——anchor="sw" 先绕框角自转再摆位，
        # 字会随框底边的 descent 整体抬高）。
        half = (font.metrics("ascent") - font.metrics("descent")) / 2
        bx, by = item.pts[0]
        # iso_text 把基线的左端起笔点交给后端（pdf.text(x - width/2)），
        # 逐字符从 adv=0 起按记录宽度步进即可，不要再退半个字宽。
        widths = item.widths if item.widths else tuple(
            font.measure(ch) / k for ch in item.text)
        adv = 0.0
        for ch, w in zip(item.text, widths):
            cx = m[0] * (bx + adv) + m[2] * by + m[4]
            cy = m[1] * (bx + adv) + m[3] * by + m[5]
            c.create_text(PX(cx) + ux / nun * half,
                          PY(cy) + uy / nun * half,
                          text=ch, fill=col,
                          font=font, angle=char_ang, anchor="center",
                          tags=tag)
            adv += w

    @staticmethod
    def _text_has_cjk(text) -> bool:
        """cp1252 外字符（GBK 导出的中文 MESSAGE 等）走雅黑回放。"""
        if not text:
            return False
        try:
            text.encode("cp1252")
            return False
        except UnicodeEncodeError:
            return True

    @staticmethod
    def _pil_dash_segment(d, p0, p1, col, w, dash):
        """PIL 线段（支持等长 on/off 虚线，单位为超采样像素）。"""
        if not dash or dash <= 0:
            d.line([p0, p1], fill=col, width=w)
            return
        x0, y0 = p0
        x1, y1 = p1
        length = math.hypot(x1 - x0, y1 - y0)
        if length < 1e-9:
            return
        ux, uy = (x1 - x0) / length, (y1 - y0) / length
        period = 2.0 * dash                     # on + off 等长（同 Tk dash=(n,n)）
        start = 0.0
        while start < length:
            end = min(start + dash, length)
            d.line([(x0 + ux * start, y0 + uy * start),
                    (x0 + ux * end, y0 + uy * end)], fill=col, width=w)
            start += period

    def _draw_scene_vectors_pil(self, c, items, PX, PY, k, cw, ch,
                                include_furniture=False, ss=None):
        """矢量层 → _SS× 超采样 PIL 图 → LANCZOS 降采样 → 贴画布底层。
        水平文字仍用 Tk 系统字体；带矩阵的文字（iso 斜切/旋转）按 CTM
        真仿射变形画进位图——Tk create_text 只有刚性旋转画不出斜切变形
        （用户实锤 2026-12-16「预览里的字只是转动 没有变形」）。
        ss=None 用默认 _SS；滚轮手势传 1 跳过超采样（草稿快画）。"""
        ss = ss or _SS
        img = Image.new("RGB", (max(1, cw * ss), max(1, ch * ss)), (255, 255, 255))
        d = ImageDraw.Draw(img)
        for item in items:
            if item.kind == "text":
                if item.matrix is not None:
                    self._pil_matrix_text(img, item, PX, PY, k, ss)
                elif float(getattr(item, "wf", 1.0) or 1.0) != 1.0 and \
                        (include_furniture or
                         not (item.tags and "furniture" in item.tags)):
                    # DXF 41 宽度因子文字：贴位图做水平压缩（同 PDF 的
                    # 字形 stretching，整串总宽与出图一致）
                    self._pil_matrix_text(img, item, PX, PY, k, ss)
                continue          # 水平文字走 Tk 层；矩阵/宽度因子字已贴位图
            if not include_furniture and item.tags and "furniture" in item.tags:
                continue   # 家具固定角落画，不随场景变换
            col = tuple(item.color)
            fill = tuple(item.fill) if item.fill else None
            w = max(1, round(item.width * k * ss))
            dash = item.dash * k * ss if item.dash else None
            if item.kind == "line":
                p0 = (PX(item.pts[0][0]) * ss, PY(item.pts[0][1]) * ss)
                p1 = (PX(item.pts[1][0]) * ss, PY(item.pts[1][1]) * ss)
                self._pil_dash_segment(d, p0, p1, col, w, dash)
            elif item.kind == "rect":
                x, y, bw, bh = item.box
                box = [PX(x) * ss, PY(y) * ss, PX(x + bw) * ss, PY(y + bh) * ss]
                if item.stroke:
                    d.rectangle(box, fill=fill, outline=col, width=w)
                elif fill:
                    d.rectangle(box, fill=fill)
            elif item.kind == "ellipse":
                x, y, bw, bh = item.box
                box = [PX(x) * ss, PY(y) * ss, PX(x + bw) * ss, PY(y + bh) * ss]
                if item.stroke:
                    d.ellipse(box, fill=fill, outline=col, width=w)
                elif fill:
                    d.ellipse(box, fill=fill)
            elif item.kind == "polygon":
                pts = [(PX(p[0]) * ss, PY(p[1]) * ss) for p in item.pts]
                if fill:
                    d.polygon(pts, fill=fill)
                if item.stroke:
                    for a, b in zip(pts, pts[1:] + pts[:1]):
                        self._pil_dash_segment(d, a, b, col, w, dash)
        img = img.resize((cw, ch), Image.LANCZOS)
        self._preview_photo = ImageTk.PhotoImage(img)   # 持引用防垃圾回收
        c.create_image(0, 0, anchor="nw", image=self._preview_photo)

    def _pil_matrix_text(self, img, item, PX, PY, k, ss):
        """带矩阵文字 → RGBA 草稿 → CTM 仿射（真斜切变形）→ 贴进位图层。

        与 PDF 的 iso_text 同一套变换（文字空间 x→along、y→-up，即
        SceneItem.matrix），字形真斜切；无 PIL 时回退 _draw_scene_text
        的逐字符旋转（降级路径）。
        """
        from PIL import Image, ImageDraw
        m = item.matrix or (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
        # DXF 41 宽度因子：基线方向整体压缩（字形+间距，同 fpdf
        # stretching）；字高不缩（cy 不动、scale 用原 CTM 模长）
        wf = float(getattr(item, "wf", 1.0) or 1.0)
        bx, by = item.pts[0]
        cjk = self._text_has_cjk(item.text)
        scale = math.hypot(m[0], m[1]) or 1.0
        px = max(4, round(item.size * scale / 72 * 25.4 * k * ss))
        font = _pil_font(px, item.bold, cjk,
                         getattr(item, "font", "") or None)
        ascent, descent = font.getmetrics()
        try:
            tlen = font.getlength(item.text)
        except AttributeError:          # 位图兜底字体无量长接口
            tlen = font.getbbox(item.text)[2]
        pad = 2
        w = int(math.ceil(tlen)) + 2 * pad
        h = ascent + descent + 2 * pad
        scratch = Image.new("RGBA", (max(1, w), max(1, h)), (0, 0, 0, 0))
        sd = ImageDraw.Draw(scratch)
        try:
            sd.text((pad, pad + ascent), item.text, font=font,
                    fill=tuple(item.color) + (255,), anchor="ls")
        except ValueError:              # 位图字体不支持 anchor：按左上角画
            sd.text((pad, pad), item.text, font=font,
                    fill=tuple(item.color) + (255,))
        # 草稿 (sx,sy) → 超采样画布像素：方向向量直接用 CTM 单位向量
        # （cx = 基线方向、cy = 文字空间 +y 即 -(字形上方向)）——草稿
        # 字体已按 pt·25.4/72·k·ss 渲染（=超采样分辨率），向量再乘
        # k·ss 会放大 k·ss 倍
        cx = (m[0] * wf, m[1] * wf)
        cy = (m[2], m[3])
        # 锚点先过 CTM 映到页面毫米（pts[0] 是变换前的局部文字坐标——
        # 老逐字符分支 m[0]·x+m[2]·y+m[4] 同款），再投超采样像素；
        # 草稿 (0,0) 是基线左端外扩 pad 的角，扣除 pad/ascent
        gx = m[0] * bx + m[2] * by + m[4]
        gy = m[1] * bx + m[3] * by + m[5]
        t = (PX(gx) * ss - pad * cx[0] - (pad + ascent) * cy[0],
             PY(gy) * ss - pad * cx[1] - (pad + ascent) * cy[1])
        corners = [(t[0] + sx * cx[0] + sy * cy[0],
                    t[1] + sx * cx[1] + sy * cy[1])
                   for sx in (0, w) for sy in (0, h)]
        xs = [p[0] for p in corners]
        ys = [p[1] for p in corners]
        x0, y0 = int(math.floor(min(xs))), int(math.floor(min(ys)))
        x1, y1 = int(math.ceil(max(xs))), int(math.ceil(max(ys)))
        ow, oh = max(1, x1 - x0), max(1, y1 - y0)
        det = cx[0] * cy[1] - cy[0] * cx[1]
        if abs(det) < 1e-9:
            return
        # PIL AFFINE 给的是输出→输入的逆映射（x_in = a·x_out+b·y_out+c）
        ia, ib = cy[1] / det, -cy[0] / det
        ic, idd = -cx[1] / det, cx[0] / det
        c0 = ia * (x0 - t[0]) + ib * (y0 - t[1])
        f0 = ic * (x0 - t[0]) + idd * (y0 - t[1])
        out = scratch.transform((ow, oh), Image.AFFINE,
                                (ia, ib, c0, ic, idd, f0),
                                resample=Image.BILINEAR)
        img.paste(out, (x0, y0), out)

    @staticmethod
    def _pt_seg_dist(px, py, ax, ay, bx, by):
        """点到线段距离（页 mm）"""
        dx, dy = bx - ax, by - ay
        l2 = dx * dx + dy * dy
        if l2 < 1e-12:
            return math.hypot(px - ax, py - ay)
        t = max(0.0, min(1.0, ((px - ax) * dx + (py - ay) * dy) / l2))
        return math.hypot(px - (ax + t * dx), py - (ay + t * dy))

    def _scene_item_dist(self, item, x, y):
        """页 mm 坐标下点到场景图元的距离（文字按基线锚点与字高放宽）"""
        if item.kind == "line":
            (ax, ay), (bx, by) = item.pts[0], item.pts[1]
            return self._pt_seg_dist(x, y, ax, ay, bx, by)
        if item.kind in ("rect", "ellipse"):
            bx_, by_, bw, bh = item.box
            dx0 = max(bx_ - x, 0.0, x - (bx_ + bw))
            dy0 = max(by_ - y, 0.0, y - (by_ + bh))
            return math.hypot(dx0, dy0)
        if item.kind == "polygon":
            pts = item.pts
            n = len(pts)
            dist = min(self._pt_seg_dist(x, y, pts[i][0], pts[i][1],
                                         pts[(i + 1) % n][0],
                                         pts[(i + 1) % n][1])
                       for i in range(n))
            # 填充多边形内部算命中（射线法判内）
            inside, j = False, n - 1
            for i in range(n):
                xi, yi = pts[i]
                xj, yj = pts[j]
                if (yi > y) != (yj > y) and \
                        x < (xj - xi) * (y - yi) / (yj - yi) + xi:
                    inside = not inside
                j = i
            return 0.0 if inside else dist
        # text：基线锚点（有矩阵先映射）
        if item.matrix:
            m = item.matrix
            tx = m[0] * item.pts[0][0] + m[2] * item.pts[0][1] + m[4]
            ty = m[1] * item.pts[0][0] + m[3] * item.pts[0][1] + m[5]
        else:
            tx, ty = item.pts[0]
        return max(0.0, math.hypot(x - tx, y - ty) - item.size * 0.35)

    def _scene_xy(self, e):
        """画布事件 → 场景坐标：返回 (x, y, k, ox, oy)；无预览视图返回 None。"""
        view = getattr(self, "_preview_view", None)
        if view is None:
            return None
        k, ox, oy = view
        return (e.x - ox) / k, (e.y - oy) / k, k, ox, oy

    def _pick_scene_item(self, e):
        """画布像素 → 页 mm，按屏幕 6px 阈值找当前页最近场景图元。
        抗锯齿路径下矢量在位图里，无法靠 Tk 条目命中，统一几何拾取。
        NTS 多页场景必须取当前页 items——pages[0] 即首页、顶层
        scene.items 只是第 1 页的图元，直接遍历会拿首页坐标算命中。"""
        scene = getattr(self, "_preview_scene", None)
        view = getattr(self, "_preview_view", None)
        if scene is None or view is None:
            return None
        k, ox, oy = view
        x, y = (e.x - ox) / k, (e.y - oy) / k
        page = (scene.pages or [scene])[getattr(self, "_preview_page", 0)]
        # 建模预览：开放端口标记优先拾取——标记画在管端点上，与管线段
        # 重合，普通最近图元会被管线段抢走（圆心距 ≤8px 即命中标记）
        path = getattr(self, "_preview_path", None)
        if path and os.path.basename(os.path.normpath(path)) \
                == "builder_preview.pcf":
            best_end, best_ed = None, 8.0 / k
            for item in page.items:
                if item.tags and item.tags[0] == "openend" \
                        and item.kind == "ellipse" and item.box:
                    bx, by, bw, bh = item.box
                    d = math.hypot(x - (bx + bw / 2), y - (by + bh / 2))
                    if d < best_ed:
                        best_end, best_ed = item, d
            if best_end is not None:
                return best_end
        best, best_d = None, 6.0 / k
        for item in page.items:
            dist = self._scene_item_dist(item, x, y)
            if dist < best_d:
                best, best_d = item, dist
        return best

    def _reset_preview_view(self):
        """双击复位：回到自动 fit 居中"""
        self._preview_zoom = None
        self._preview_off = (0.0, 0.0)
        self._draw_scene()

    def _on_preview_wheel(self, e):
        """Ctrl+滚轮缩放（以光标位置为锚点）；未按 Ctrl 不响应。

        手势期间按 1× 草稿位图快画（跳过 2× 超采样与 LANCZOS 降采样——
        每格滚轮全量重画超采样位图是缩放跟手性的大头），滚轮静止 180ms
        后由 _preview_full_render 补全质感；布局编辑/无 PIL 照旧整帧重画。
        """
        scene = self._active_scene()
        if scene is None or not (e.state & 0x0004):
            return
        if getattr(self, "_preview_zoom", None) is None:
            # 从 fit 状态进入缩放：按 fit 公式直接固化视图参数
            pages = scene.pages or [scene]
            page = pages[min(getattr(self, "_preview_page", 0), len(pages) - 1)]
            k, ox, oy = self._preview_view_params(page, False)[:3]
            self._preview_zoom, self._preview_off = k, (ox, oy)
        k = self._preview_zoom
        ox, oy = self._preview_off
        factor = 1.15 if e.delta > 0 else 1 / 1.15
        nk = max(0.05, min(10.0, k * factor))
        if nk == k:
            return
        # 保持光标下的图面点不动：page = (cursor - off) / k
        self._preview_zoom = nk
        self._preview_off = (e.x - (e.x - ox) * nk / k,
                             e.y - (e.y - oy) * nk / k)
        if HAS_AA and not (getattr(self, "_layout_edit", False)
                           and getattr(self, "_layout_scene", None) is not None):
            self._draw_scene(ss=1)
            # 每格重置计时：补质感必须等手势真正静止 180ms 才触发。只挂
            # 不重置会让它在「首格后 180ms」就插进一次全质感重画——连续
            # 滚动途中正好撞上草稿快画要躲的那笔开销，滚动发涩。
            job = getattr(self, "_preview_full_job", None)
            if job is not None:
                self.root.after_cancel(job)
            self._preview_full_job = self.root.after(
                180, self._preview_full_render)
        else:
            self._redraw_preview()

    def _preview_full_render(self):
        """滚轮手势静止：补一次全质感渲染（_redraw_preview 会清作业号）"""
        self._preview_full_job = None
        self._redraw_preview()

    def _hit_north_arrow(self, px, py) -> bool:
        """点击/悬停是否落在预览左上角北向标热区（覆盖箭头 + N 字母）"""
        pt = self._north_arrow_pt
        return pt is not None and math.hypot(px - pt[0], py - pt[1]) <= 34.0

    def _cycle_preview_quadrant(self):
        """单击北向标临时切换预览象限（NE→NW→SW→SE，每次转 90°）。

        只影响预览渲染（单管 + 合并总图两通道），不写 render_settings、
        不进出图；设置弹窗改象限时清零回设置值（用户定稿 2026-12）。
        """
        cur = self._preview_quadrant or self.render_settings["quadrant"]
        nxt = _QUAD_CYCLE[(_QUAD_CYCLE.index(cur) + 1) % len(_QUAD_CYCLE)]
        self._preview_quadrant = nxt
        self.status_var.set(
            tr("预览象限：{cur} → {nxt}（仅预览，出图仍用设置）").format(cur=cur, nxt=nxt))
        self._rerender_preview()

    def _rerender_preview(self):
        """按当前象限覆盖重渲染预览：单管走实时预览，合并总图重放上次参数"""
        if getattr(self, "_preview_scene", None) is None:
            return
        if self._preview_path:          # 单管预览（path 与场景原子绑定）
            self._start_live_preview(
                self._preview_path, getattr(self, "_preview_ref", ""))
            return
        m = self._merged_preview_last
        if m:
            # 锁忙先退出且不抬 token：先抬 token 再抢锁失败会把旧合并
            # 预览的合法回帖永久压制且无提示（预览再也不会更新）
            if not self._render_lock.acquire(blocking=False):
                return
            self._render_lock.release()
            self._preview_token = getattr(self, "_preview_token", 0) + 1
            # m 末位是 layout（10 元组）：显式切片传参，防止挤占 token 位置
            self._start_merged_preview(*m[:9], token=self._preview_token,
                                       layout=m[9] if len(m) > 9 else _UNSET)

    def _on_preview_press(self, e):
        if getattr(self, "_layout_edit", False):
            self._layout_press(e)
            return
        self._preview_dragged = False
        self._preview_drag = (e.x, e.y) \
            if getattr(self, "_preview_scene", None) is not None \
            and getattr(self, "_preview_zoom", None) is not None else None

    def _on_preview_motion(self, e):
        if getattr(self, "_layout_edit", False):
            self._layout_motion(e)
            return
        d = getattr(self, "_preview_drag", None)
        if d is None:
            return
        dx, dy = e.x - d[0], e.y - d[1]
        if dx or dy:
            self._clear_weld_hover()
            # 平移走增量 move（不重建条目），比整帧重画轻
            self.preview_canvas.move("all", dx, dy)
            self._preview_drag = (e.x, e.y)
            ox, oy = self._preview_off
            self._preview_off = (ox + dx, oy + dy)
            self._preview_dragged = True

    def _clear_weld_hover(self):
        """移除焊点悬停圈并恢复光标/状态栏（不覆盖期间产生的新状态）"""
        c = self.preview_canvas
        c.delete("weldhover")
        c.config(cursor="")
        if self._hover_status is not None and \
                self.status_var.get() == self._hover_status:
            self.status_var.set(getattr(self, "_hover_prev_status", "") or "")
        self._hover_weld_idx = None
        self._hover_status = None

    @staticmethod
    def _scene_item_bbox(item):
        """图元的页 mm 包围盒（悬停拾取预筛用）；无几何返回 None。"""
        if item.kind == "line" and len(item.pts) == 2:
            (x0, y0), (x1, y1) = item.pts
            return (min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1))
        if item.kind in ("rect", "ellipse") and item.box:
            b = item.box
            return (b[0], b[1], b[0] + b[2], b[1] + b[3])
        if item.kind == "polygon" and item.pts:
            xs = [p[0] for p in item.pts]
            ys = [p[1] for p in item.pts]
            return (min(xs), min(ys), max(xs), max(ys))
        if item.kind == "text" and item.pts:
            tx, ty = item.pts[0]
            return (tx - 4.0, ty - 4.0, tx + 4.0, ty + 4.0)
        return None

    def _update_hover_title(self, e):
        """标题栏悬停提示（定稿 2026-12-11）：鼠标附近最近的零件图元显示
        其 ITEM-CODE 与描述（渲染端 component/pipe 标签后两位携带）。
        6px 阈值与点击拾取一致；合并总图（无 _preview_path）同样生效。"""
        var = self._hover_title_var
        view = getattr(self, "_preview_view", None)
        comps = getattr(self, "_comp_items", None)
        if view is None or not comps:
            var.set("")
            return
        k, ox, oy = view
        x, y = (e.x - ox) / k, (e.y - oy) / k
        best, best_d = None, 6.0 / k
        for item, (bx0, by0, bx1, by1) in comps:
            if not (bx0 - 1.0 <= x <= bx1 + 1.0 and by0 - 1.0 <= y <= by1 + 1.0):
                continue
            dist = self._scene_item_dist(item, x, y)
            if dist < best_d:
                best, best_d = item, dist
        if best is None or len(best.tags) < 4:
            var.set("")
            return
        code, desc = best.tags[2], best.tags[3]
        var.set(f"{code}  {desc}" if code and desc else (code or desc or ""))

    # 阀柄四方位旋转的世界向量（叉积循环用；SPINDLE-DIRECTION 原文名）
    _STEM_VEC = {"UP": (0, 0, 1), "DOWN": (0, 0, -1), "NORTH": (0, 1, 0),
                 "SOUTH": (0, -1, 0), "EAST": (1, 0, 0), "WEST": (-1, 0, 0)}

    @classmethod
    def _stem_cycle(cls, axis):
        """管线轴向 → 阀柄四方位循环序（右手 90°/步，纯叉积无浮点差）。

        水平管基准=朝上（UP 起步）；立管（轴∥Z）基准=东（EAST 起步）。
        返回 4 个方向名；轴向退化（零向量）返回 None。"""
        comps = [abs(axis[0]), abs(axis[1]), abs(axis[2])]
        i = comps.index(max(comps))
        if comps[i] < 1e-9:
            return None
        k = [0.0, 0.0, 0.0]
        k[i] = 1.0 if axis[i] >= 0 else -1.0
        v = (1, 0, 0) if k[2] else (0, 0, 1)       # 立管起步 EAST，其余 UP
        out = []
        for _ in range(4):
            name = next(n for n, vec in cls._STEM_VEC.items()
                        if vec == tuple(v))
            out.append(name)
            v = [k[1] * v[2] - k[2] * v[1],
                 k[2] * v[0] - k[0] * v[2],
                 k[0] * v[1] - k[1] * v[0]]
        return out

    def _on_preview_right_release(self, e):
        """右键（建模预览）：拾取零件直开属性框（查看/替换/删除）。

        阀门左键已改为循环切换阀柄方向，属性/删除不能只靠左键——
        右键是唯一通用入口。非建模预览时右键无动作。"""
        if getattr(self, "_layout_edit", False):
            return
        path = getattr(self, "_preview_path", None)
        if not path or os.path.basename(os.path.normpath(path)) \
                != "builder_preview.pcf":
            return
        item = self._pick_scene_item(e)
        if item is None or not item.tags:
            return
        if item.tags[0] in ("component", "pipe") and len(item.tags) > 4:
            idx = self._builder_placed_of_item(item)
            if idx is None:
                return
            self._builder_show_props(idx)

    def _builder_pick_host(self, item, e):
        """建模预览点直管线段（2026-12-30 定稿「支管台/支撑点/TAP 都
        从预览里上」）：弹统一菜单——挂支管台（选料列表候选）/加支撑
        点（点击投影预填）/放 TAP（armed 后面板放置）/属性。管段 tags
        末位是渲染 comps 序号（含自动焊缝，非链序号）——经文档组件双
        EP（世界坐标）匹配回 placed 直管；弯管非直线段不接。"""
        api = getattr(self, "_builder_api", None)
        if not api:
            return False
        dlg = api["dlg"]
        if not dlg.winfo_exists():
            self._builder_api = None
            return False
        placed = api["placed"]()
        if not placed:
            return False
        try:
            cidx = int(item.tags[4])
        except (ValueError, IndexError):
            return False
        doc = api["doc"]()
        comps = (doc.pipelines[0].real_components()
                 if doc and doc.pipelines else [])
        if not (0 <= cidx < len(comps)):
            return False
        comp = comps[cidx]
        eps = [(round(p.xyz[0], 2), round(p.xyz[1], 2),
                round(p.xyz[2], 2)) for p in comp.end_points]
        if len(eps) != 2:
            return False
        eset = set(eps)
        host = -1
        for j, pj in enumerate(placed):
            if (pj.item.material.category != "PIPE"
                    or pj.item.bend_radius > 0):
                continue
            a = tuple(round(v, 2) for v in pj.p1)
            b = tuple(round(v, 2) for v in pj.p2)
            if {a, b} != eset:            # 无序集合：p1/p2 对调同样命中
                continue
            host = j
            break
        if host < 0:
            return False
        # 点击页坐标 → 该线段最近点参数 t（0~1）→ 距段起点距离
        if item.kind != "line" or len(item.pts) < 2:
            return False
        (ax, ay), (bx, by) = item.pts[0], item.pts[-1]
        view = getattr(self, "_preview_view", None)
        if view is None:
            return False
        k, ox, oy = view
        x, y = (e.x - ox) / k, (e.y - oy) / k
        ux, uy = bx - ax, by - ay
        denom = ux * ux + uy * uy
        t = 0.0 if denom < 1e-12 else max(
            0.0, min(1.0, ((x - ax) * ux + (y - ay) * uy) / denom))
        length = placed[host].item.length
        api["olet_menu"](host, t * length,
                         self.preview_canvas.winfo_rootx() + e.x,
                         self.preview_canvas.winfo_rooty() + e.y)
        # 即时高亮（重画即失）
        try:
            self.preview_canvas.delete("hostmark")
            self.preview_canvas.create_line(
                ax * k + ox, ay * k + oy, bx * k + ox, by * k + oy,
                fill="#e67e22", width=2.4, tags=("hostmark",))
        except tk.TclError:
            pass
        return True

    def _builder_placed_of_item(self, item):
        """建模预览拾取 → 链 placed 序号（无匹配 None）。

        渲染 tags[4] 是文档 real_components 序号（build_document 会在
        可焊对接后插 WELD、件后插补板圈/流向箭头/螺栓/支撑，文档序号
        ≠ 链序号）——这里按组件类型+点集世界坐标匹配回 placed，避免
        「点属性看错件/阀柄循环改错阀」。"""
        api = getattr(self, "_builder_api", None)
        if not api or not item.tags or len(item.tags) <= 4:
            return None
        try:
            cidx = int(item.tags[4])
        except (ValueError, TypeError):
            return None
        placed = api["placed"]()
        doc = api["doc"]()
        if not placed or doc is None or not doc.pipelines:
            return None
        comps = doc.pipelines[0].real_components()
        if not (0 <= cidx < len(comps)):
            return None
        comp = comps[cidx]
        ctype = (comp.type or "").upper()
        # 只用「接口点」比对（END-POINT/BRANCH1；OLET 类用 CENTRE+BRANCH1）
        # ——不比对 CENTRE：三通式阀腿3 的 CENTRE 写出取 p1/p2 中点与
        # placed.centre（C 距点）不同，纳入会假失配
        if ctype in ("OLET", "TEE-STUB"):
            cpts = [p.xyz for p in comp.centre_points] + \
                   [p.xyz for p in comp.branch1_points]
        else:
            cpts = [p.xyz for p in comp.end_points] + \
                   [p.xyz for p in comp.branch1_points]

        def _near(a, b, tol=0.01):
            return (len(a) == len(b) and all(
                any(all(abs(p[k] - q[k]) <= tol for k in range(3))
                    for q in b) for p in a))

        for j, pj in enumerate(placed):
            mi = pj.item.material
            cat = mi.category
            tname = ("BEND" if (cat == "PIPE" and pj.item.bend_radius > 0)
                     else cat)
            if cat == "VALVE" and pj.item.leg == "angle":
                tname = "VALVE-ANGLE"
            elif cat == "INSTRUMENT" and pj.item.leg == "angle":
                tname = "INSTRUMENT-ANGLE"
            elif cat == "INSTRUMENT" and pj.item.leg == "tee":
                tname = "INSTRUMENT-3WAY"
            if tname.upper() != ctype:
                continue
            if cat in ("OLET", "TEE-STUB"):
                pts = ([pj.centre] if pj.centre is not None
                       else [pj.p1, pj.p2])
                if pj.branch_point is not None:
                    pts = list(pts) + [pj.branch_point]
            else:
                pts = [pj.p1, pj.p2]
                if pj.branch_point is not None:
                    pts.append(pj.branch_point)
            if _near(pts, cpts):
                return j
        return None

    def _builder_cycle_stem(self, idx, ex=0, ey=0):
        """建模预览点零件：阀门=绕管线轴循环切换阀柄四方位（未设时从
        基准位起步）；支管台=弹菜单（根部放 TAP/属性）；其他零件弹菜
        单（放 TAP/属性——2026-12-31 通用挂点：任何件都可当 TAP 宿主）。
        链放置恒轴向对齐，无斜管方位。"""
        api = getattr(self, "_builder_api", None)
        if not api:
            return
        dlg = api["dlg"]
        if not dlg.winfo_exists():
            self._builder_api = None
            return
        items = api["chain_items"]()
        placed = api["placed"]()
        if not placed or not (0 <= idx < len(placed)) or idx >= len(items):
            return
        it = items[idx]
        # 支管台零件（2026-12-30 定稿）：弹菜单——根部放 TAP/属性
        if it.material.category in ("OLET", "TEE-STUB"):
            api["olet_tap_menu"](
                idx, self.preview_canvas.winfo_rootx() + ex,
                self.preview_canvas.winfo_rooty() + ey)
            return
        if it.material.category != "VALVE":
            # 通用件菜单（2026-12-31）：任何件都能当 TAP 宿主（挂点=件
            # 中心/占距中点+垂向偏移）；属性保留原入口
            m = tk.Menu(dlg, tearoff=0)
            m.add_command(
                label=tr("零件 #{n} {c}").format(
                    n=idx + 1, c=it.material.item_code
                    or it.material.category), state="disabled")
            m.add_command(label=tr("放 TAP"),
                          command=lambda: api["arm_tap"](idx, 0.0, False))
            m.add_separator()
            m.add_command(label=tr("属性"),
                          command=lambda: self._builder_show_props(idx))
            m.add_command(label=tr("取消"))
            try:
                m.tk_popup(self.preview_canvas.winfo_rootx() + ex,
                           self.preview_canvas.winfo_rooty() + ey)
            finally:
                m.grab_release()
            return
        from dataclasses import replace as _dc_replace
        pi = placed[idx]
        axis = tuple(b - a for a, b in zip(pi.p1, pi.p2))
        seq = self._stem_cycle(axis)
        if not seq:
            self.status_var.set(tr("阀柄方向未定（轴向退化）"))
            return
        cur = (it.stem_dir or "").strip().upper()
        nxt = seq[(seq.index(cur) + 1) % 4] if cur in seq else seq[0]
        items[idx] = _dc_replace(it, stem_dir=nxt)
        api["refresh"]()
        self.status_var.set(tr("#{n} 阀柄 → {d}（继续点击循环四方位）")
                            .format(n=idx + 1, d=nxt))

    def _builder_show_props(self, idx):
        """建模预览点零件 → 属性框：显示该件全部信息；可改现场参数
        （直管长度/弯头转角/支管转角）、删除该件（链自动修复）。"""
        api = getattr(self, "_builder_api", None)
        if not api:
            return
        dlg = api["dlg"]
        if not dlg.winfo_exists():
            self._builder_api = None
            return
        placed = api["placed"]()
        if not placed or not (0 <= idx < len(placed)):
            return
        from pcf.editor import bore_label as _bore_label
        from pcf.editor import vec_label as _vec_label
        pi = placed[idx]
        mi = pi.item.material
        _u = getattr(api.get("comps", lambda: None)(), "unit", "MM")
        win = ttkb.Toplevel(self.root)
        win.title(tr("零件属性 · #{n}").format(n=idx + 1))
        win.transient(self.root)
        win.grab_set()      # 模态（复查修复）：属性框开着仍可点预览删件
        win.resizable(False, False)   # → 链序号前移，「保存」会写错件
        f = ttkb.Frame(win)
        f.pack(fill=BOTH, expand=True, padx=14, pady=(12, 4))

        def row(i, label, value):
            ttkb.Label(f, text=label, bootstyle=SECONDARY).grid(
                row=i, column=0, sticky=W, padx=(0, 10), pady=2)
            ttkb.Label(f, text=value).grid(row=i, column=1, sticky=W,
                                           pady=2)
        row(0, tr("类别"), mi.category)
        row(1, tr("料号"), mi.item_code or "—")
        row(2, tr("压力等级"), mi.rating or "—")
        row(3, tr("口径"), (_bore_label(mi.bore, _u) + (
            f"×{_bore_label(mi.bore2, _u)}" if mi.bore2 else "")))
        row(4, tr("SKEY"), mi.skey or "—")
        row(5, tr("描述"), (mi.description or "—")[:60])
        row(6, tr("尺寸参数"), self._builder_param_text(mi, pi.item))
        row(7, tr("末端方向"), _vec_label(pi.out_vec))
        row(8, tr("接自"), (f"#{pi.item.parent + 1}"
                            if pi.item.parent >= 0 else tr("起点")))
        if pi.item.host >= 0:
            row(9, tr("挂载"),
                tr("宿主管 #{n} · 距段起点 {p:g} mm").format(
                    n=pi.item.host + 1, p=pi.item.host_pos))
            rrow = 10
        else:
            rrow = 9

        editable = mi.category in ("PIPE", "PIPE-FIXED", "ELBOW", "TEE",
                                   "OLET", "TEE-STUB", "VALVE",
                                   "INSTRUMENT", "MISC-COMPONENT")
        val_var = tk.StringVar()
        leg_var = ang2_var = None
        leg_labels = {"": tr("无出腿"), "angle": tr("角式（转向）"),
                      "tee": tr("三通式（直通+支管）")}
        if editable:
            if mi.category == "PIPE" and pi.item.bend_radius > 0:
                lbl, cur = tr("新转角(°)"), f"{pi.item.angle:g}"
            elif mi.category in ("PIPE", "PIPE-FIXED"):
                lbl, cur = tr("新长度(mm)"), f"{pi.item.length:g}"
            elif mi.category == "ELBOW":
                lbl, cur = tr("新转角(°)"), f"{pi.item.angle:g}"
            elif mi.category == "VALVE":
                # 阀柄方向名（空=无阀柄）；左键点阀门循环切换是主入口，
                # 这里可精确指定或清除
                lbl, cur = tr("新阀柄(方向名,空=无)"), (pi.item.stem_dir or "")
            elif mi.category == "INSTRUMENT" and pi.item.leg == "angle":
                # 角式仪表：值=链转向角（复查修复——原先落到无意义的
                # 支管转角且替换参数对该形态静默失败）
                lbl, cur = tr("新转角(°)"), f"{pi.item.angle:g}"
            else:
                lbl, cur = tr("新支管转角(°)"), f"{pi.item.branch_angle:g}"
            ttkb.Label(f, text=lbl).grid(row=rrow, column=0, sticky=W,
                                         pady=(8, 0))
            if mi.category == "VALVE":
                # 阀柄方向名是文字（UP/NORTH…），其余=长度/转角数值
                ttkb.Entry(f, textvariable=val_var, width=12).grid(
                    row=rrow, column=1, sticky=W, padx=(0, 6), pady=(8, 0))
            else:
                _numeric_entry(f, val_var, width=12).grid(
                    row=rrow, column=1, sticky=W, padx=(0, 6),
                    pady=(8, 0))
            val_var.set(cur)
            if mi.category in ("VALVE", "INSTRUMENT"):
                # 出腿形态 + 出腿转角（2026-12-27 定稿「有出腿的 skey 都
                # 统一方法」）：角式=链转向（angle），三通式=直通+支管
                # （branch_angle）；VA/CA 前缀放置时自动预判角式
                r1, r2 = rrow + 1, rrow + 2
                leg_var = tk.StringVar(
                    value=leg_labels.get(pi.item.leg, tr("无出腿")))
                ttkb.Label(f, text=tr("出腿")).grid(row=r1, column=0,
                                                    sticky=W, pady=(6, 0))
                ttkb.Combobox(f, textvariable=leg_var, width=18,
                              values=list(leg_labels.values()),
                              state="readonly").grid(row=r1, column=1,
                                                     sticky=W, pady=(6, 0))
                cur_ang = (pi.item.angle if pi.item.leg == "angle"
                           else pi.item.branch_angle)
                ang2_var = tk.StringVar(value=f"{cur_ang:g}")
                ttkb.Label(f, text=tr("出腿转角(°)")).grid(
                    row=r2, column=0, sticky=W)
                _numeric_entry(f, ang2_var, width=12).grid(
                    row=r2, column=1, sticky=W)
        else:
            ttkb.Label(f, text=tr("该类别参数在元件库维护"),
                       bootstyle=SECONDARY).grid(row=rrow, column=0,
                                                 columnspan=2, sticky=W,
                                                 pady=(8, 0))

        # 施工/方向/流向标记（2026-12-29）：全类别可改，落 ERECTION/
        # FABRICATION-ITEM、DIRECTION、FLOW 三条 PCF 属性行
        fer = rrow + (3 if editable and mi.category in
                      ("VALVE", "INSTRUMENT") else 1)
        er_labels = {tr("现场件"): True, tr("预制件"): False}
        er_var = tk.StringVar(
            value=(tr("现场件") if pi.item.erection else tr("预制件")))
        ttkb.Label(f, text=tr("施工标记")).grid(row=fer, column=0, sticky=W,
                                                pady=(8, 0))
        ttkb.Combobox(f, textvariable=er_var, width=12,
                      values=list(er_labels.keys()),
                      state="readonly").grid(row=fer, column=1, sticky=W,
                                             padx=(0, 6), pady=(8, 0))
        dir_var = tk.StringVar(value=pi.item.direction)
        # 柄转角（2026-12-30 用户定稿「填角度，程序算 PCF 写法」）：
        # VALVE 且阀柄方向已定 → 只收转角度数，DIRECTION 文本由
        # direction_text 按阀杆+默认臂（管轴）编码；其余类别保留文本
        # 输入（下拉候选=语料主流六向全写，特殊角度语法仍可手填）
        turn_var = None
        _stem = ((pi.item.stem_dir or "").strip().upper()
                 if mi.category == "VALVE" else "")
        if _stem:
            from pcf.editor import direction_turn
            turn_var = tk.StringVar(
                value=direction_turn(_stem, pi.in_vec, pi.item.direction))
            ttkb.Label(f, text=tr("柄转角(°)")).grid(row=fer + 2,
                                                     column=0, sticky=W)
            _numeric_entry(f, turn_var, width=12, negative=True).grid(
                row=fer + 2, column=1, sticky=W, padx=(0, 6))
        else:
            ttkb.Label(f, text=tr("柄转方向")).grid(row=fer + 2, column=0,
                                                    sticky=W)
            ttkb.Combobox(f, textvariable=dir_var, width=12,
                          values=("", "UP", "DOWN", "NORTH", "SOUTH",
                                  "EAST", "WEST")).grid(
                              row=fer + 2, column=1, sticky=W,
                              padx=(0, 6))
        ttkb.Label(f, text=(tr("手柄绕阀杆自转角，空=默认顺管（程序按"
                                 "角度算 DIRECTION 写法）")
                            if _stem
                            else (tr("主方向=阀柄方向；此处=手柄自转偏转，"
                                     "可填 N 45 E 等角度语法")
                                  if mi.category == "VALVE"
                                  else (tr("柄转方向=手柄/指针自转偏转"
                                           "（可填 N 45 E 等角度语法）")
                                        if mi.category == "INSTRUMENT"
                                        else tr("注释随零件写入 MESSAGE，"
                                                "预览不显示")))),
                   bootstyle=SECONDARY).grid(row=fer + 5, column=0,
                                             columnspan=2, sticky=W)
        flow_var = tk.StringVar(value=pi.item.flow)
        ttkb.Label(f, text=tr("流向码")).grid(row=fer + 3, column=0,
                                              sticky=W)
        ttkb.Entry(f, textvariable=flow_var, width=12).grid(
            row=fer + 3, column=1, sticky=W, padx=(0, 6))
        note_var = tk.StringVar(value=pi.item.note)
        ttkb.Label(f, text=tr("注释")).grid(row=fer + 4, column=0,
                                            sticky=W)
        ttkb.Entry(f, textvariable=note_var).grid(
            row=fer + 4, column=1, sticky=EW, padx=(0, 6))
        # 本件保温不再单独勾选（2026-12-30 定稿「选了自动带 ON」）：
        # 该件生效 INSULATION-SPEC 非空 → writer 自动附写 INSULATION ON；
                # 语料：五个 SPEC 每件一行且同管线内值可变；与管线头两级独立互不修改
        # 本件规格（2026-12-30 定稿「属性框固定三键」）：保温/油漆/伴热
        # 三个，与管线面板的动态字段集（图框管线字段）**处理不同**——
        # PIPING-SPEC 不列（该件属哪个等级由绑定库与管线定，无数值可
        # 改）；零件自己的规格属性，空=与管线默认一致；与管线头互不修
        # 改（两级独立）；保温/油漆/伴热各有候选列表可下拉
        spec_ov_vars: dict[str, tk.StringVar] = {}
        _ov = pi.item.spec_overrides or {}
        spec_keys_pi = ("INSULATION-SPEC", "PAINTING-SPEC",
                        "TRACING-SPEC")
        specf2 = ttkb.Labelframe(
            f, text=tr("本件规格（空=与管线默认一致）"), padding=4)
        specf2.grid(row=fer + 6, column=0, columnspan=2,
                    sticky=EW, pady=(6, 0))
        spec_rows2, _ = _scroll_rows(specf2, len(spec_keys_pi))
        cands_fn = api.get("spec_cands", lambda k: None)
        for r, skey in enumerate(spec_keys_pi):
            ttkb.Label(spec_rows2, text=skey).grid(
                row=r, column=0, sticky=E, padx=(6, 2))
            var = tk.StringVar(value=_ov.get(skey) or "")
            spec_ov_vars[skey] = var
            cands = cands_fn(skey)
            if cands:
                ttkb.Combobox(spec_rows2, textvariable=var, width=24,
                              values=list(cands)).grid(
                    row=r, column=1, sticky=EW, padx=(0, 6))
            else:
                ttkb.Entry(spec_rows2, textvariable=var).grid(
                    row=r, column=1, sticky=EW, padx=(0, 6))
        spec_rows2.columnconfigure(1, weight=1)
        # 补板圈（2026-12-29 语料核实：REINFORCEMENT-PAD 全部 MASTER
        # 指向支管台类挂件）——挂件属性框勾选+重量，writer 跟随挂件
        # 记录写独立组件（MATERIAL-LIST EXCLUDE 不进 BOM）。
        # 支撑点区已删（2026-12-30 定稿「全走预览菜单」）：添加=点直
        # 管→「加支撑点」小窗；删除=同菜单「删除支撑点」级联
        pad_var = padw_var = None
        if mi.category in ("OLET", "TEE-STUB"):
            prow = ttkb.Frame(f)
            prow.grid(row=fer + 7, column=0, columnspan=2,
                      sticky=W, pady=(6, 0))
            pad_var = tk.BooleanVar(value=bool(pi.item.pad))
            ttkb.Checkbutton(prow, text=tr("补板圈"), variable=pad_var,
                             bootstyle=SUCCESS).pack(side=LEFT)
            ttkb.Label(prow, text=tr("重量")).pack(side=LEFT, padx=(12, 2))
            padw_var = tk.StringVar(value=f"{pi.item.pad_weight:g}")
            _numeric_entry(prow, padw_var, width=8).pack(side=LEFT)
        # TEE 斜支口+不对称主管（2026-12-31 补真缺口①②）：支管倾角
        # （0/空=⊥主管标准）、出腿长（0/空=与进腿对称）——立管焊接
        # 三通（支口斜向+进/出腿 69/1314）照建专用
        tilt_var = cout_var = benda_var = None
        if mi.category == "TEE":
            ttkb.Label(f, text=tr("支管倾角(°)")).grid(
                row=fer + 8, column=0, sticky=W, pady=(6, 0))
            tilt_var = tk.StringVar(
                value=f"{pi.item.branch_tilt:g}"
                if pi.item.branch_tilt else "")
            _numeric_entry(f, tilt_var, width=12).grid(
                row=fer + 8, column=1, sticky=W, padx=(0, 6), pady=(6, 0))
            ttkb.Label(f, text=tr("出腿长(mm)")).grid(
                row=fer + 9, column=0, sticky=W)
            cout_var = tk.StringVar(
                value=f"{pi.item.c_out:g}" if pi.item.c_out else "")
            _numeric_entry(f, cout_var, width=12).grid(
                row=fer + 9, column=1, sticky=W, padx=(0, 6))
            ttkb.Label(f, text=tr("倾角 0=垂直支管；出腿 0=对称（立管焊接"
                                 "三通用）"),
                       bootstyle=SECONDARY).grid(
                row=fer + 10, column=0, columnspan=2, sticky=W)
        # 弯管弯曲角（2026-12-31 补真缺口⑥「非 90° 弯管」）：45° 等
        # 斜弯；空=90° 直角弯（语料主流）；出腿方位走上方「新转角」
        if mi.category in ("PIPE", "PIPE-FIXED") \
                and pi.item.bend_radius > 0:
            ttkb.Label(f, text=tr("弯曲角(°)")).grid(
                row=fer + 8, column=0, sticky=W, pady=(6, 0))
            benda_var = tk.StringVar(
                value=f"{pi.item.bend_angle:g}"
                if pi.item.bend_angle else "")
            _numeric_entry(f, benda_var, width=12).grid(
                row=fer + 8, column=1, sticky=W, padx=(0, 6), pady=(6, 0))
            ttkb.Label(f, text=tr("空=90° 直角弯（BEND 的 ANGLE 行）"),
                       bootstyle=SECONDARY).grid(
                row=fer + 9, column=0, columnspan=2, sticky=W)
        f.columnconfigure(1, weight=1)

        def on_flags():
            back = {v: k for k, v in er_labels.items()}
            if turn_var is not None:
                from pcf.editor import direction_text
                _dir = direction_text(_stem, pi.in_vec, turn_var.get())
            else:
                _dir = dir_var.get()
            if api["set_flags"](idx, back.get(er_var.get(), True),
                                _dir, flow_var.get(),
                                note_var.get(),
                                pad=(pad_var.get() if pad_var is not None
                                     else None),
                                pad_weight=(padw_var.get()
                                            if padw_var is not None
                                            else None),
                                specs={k: v.get()
                                       for k, v in spec_ov_vars.items()},
                                branch_tilt=(tilt_var.get()
                                             if tilt_var is not None
                                             else None),
                                c_out=(cout_var.get()
                                       if cout_var is not None else None),
                                bend_angle=(benda_var.get()
                                            if benda_var is not None
                                            else None)):
                win.destroy()

        def on_replace():
            if mi.category in ("VALVE", "INSTRUMENT"):
                # 先落出腿形态+转角，再落阀柄方向；任一失败留在弹窗
                back = {v: k for k, v in leg_labels.items()}
                if not api["set_leg"](idx, back.get(leg_var.get(), ""),
                                      ang2_var.get()):
                    return
            if editable and api["replace"](idx, val_var.get()):
                win.destroy()
        btns = ttkb.Frame(win)
        btns.pack(fill=X, padx=14, pady=(2, 12))
        ttkb.Button(btns, text=tr("保存标记"), command=on_flags,
                    bootstyle=PRIMARY).pack(side=RIGHT, padx=4)
        if editable:
            ttkb.Button(btns, text=tr("替换参数"), command=on_replace,
                        bootstyle=SUCCESS).pack(side=RIGHT, padx=4)
        # 删除恒可用：delete_at 带级联（挂件/支端链）与继承修复
        # 挂件判定取 PlacedItem.item.host（PlacedItem 本身无 host 字段）
        del_tip = (tr("删除该件（含挂件级联）")
                   if any(x.item.host == idx for x in placed)
                   else tr("删除该件"))
        ttkb.Button(btns, text=del_tip,
                    command=lambda: (api["delete"](idx), win.destroy()),
                    bootstyle=(WARNING, OUTLINE)).pack(side=RIGHT, padx=4)
        ttkb.Button(btns, text=tr("关闭"), command=win.destroy,
                    bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT, padx=4)

    def _builder_param_text(self, mi, item):
        from pcf.editor import elbow_radius, tee_c, tee_m
        if mi.category in ("PIPE", "PIPE-FIXED"):
            if item.bend_radius > 0:
                # 弯管：显示倍率（原值）+ 弯曲角 + 程序算的弧长下料长
                # （复查修复：原显示 item.length——弯管恒 0 且「转角」
                # 取了方位角 angle，两处都错）
                th = item.bend_angle if item.bend_angle > 0 else 90.0
                ratio = (f"{item.bend_ratio:g}D " if item.bend_ratio > 0
                         else "")
                txt = tr("弯管 {rt}R={r:g} mm · 弯曲角 {a:g}° · 下料 {l:g} mm")\
                    .format(rt=ratio, r=item.bend_radius, a=th,
                            l=item.bend_radius * math.radians(th))
            else:
                txt = tr("长度 {l:g} mm").format(l=item.length)
        elif mi.category == "ELBOW":
            txt = tr("弯径 {r:g} mm · 弯曲角 {b:g}° · 方位 {a:g}°").format(
                r=elbow_radius(mi),
                b=(mi.angle if mi.angle > 0 else 90.0), a=item.angle)
        elif mi.category == "TEE":
            txt = tr("C距 {c:g} · 支距 {m:g} · 支管转角 {a:g}°").format(
                c=tee_c(mi), m=tee_m(mi), a=item.branch_angle)
        elif mi.category in ("OLET", "TEE-STUB"):
            txt = tr("支距 {m:g} mm · 支管转角 {a:g}°").format(
                m=tee_m(mi), a=item.branch_angle)
        elif mi.category == "VALVE":
            sd = (item.stem_dir or "").strip().upper()
            txt = (tr("阀柄 {d}").format(d=sd) if sd
                   else tr("无阀柄（点预览阀门设方向）"))
        elif mi.category == "REDUCER-ECCENTRIC":
            txt = tr("DN{a:g}×DN{b:g} · 长 {l:g} mm · 平侧{d}").format(
                a=mi.bore, b=mi.bore2, l=mi.thickness,
                d=(item.flat_dir or "DOWN").upper())
        elif mi.category.startswith("REDUCER"):
            txt = tr("DN{a:g}×DN{b:g} · 长 {l:g} mm").format(
                a=mi.bore, b=mi.bore2, l=mi.thickness)
        else:
            txt = tr("占距 {t:g} mm").format(t=mi.thickness)
        rl = getattr(item, "ref_leg", 1)
        if rl == 2:
            txt += " · " + tr("零件终点贴点")
        elif rl == 3:
            txt += " · " + tr("腿3（支管口）贴点")
        return txt

    def _on_preview_hover(self, e):
        """未拖动时悬停最近焊点：橙色圈 + 手型 + 编号提示，引导点击改号。
        北向标热区优先：手型 + 象限切换提示（借用焊点悬停的状态恢复机制）。
        布局编辑模式：悬停只更新光标形状，不做焊点/元件提示"""
        if getattr(self, "_layout_edit", False):
            self._layout_cursor(e)
            return
        if getattr(self, "_preview_scene", None) is None:
            return
        if self._hit_north_arrow(e.x, e.y):
            if self._hover_weld_idx is not None:
                self._clear_weld_hover()
            self.preview_canvas.config(cursor="hand2")
            cur = self._preview_quadrant or self.render_settings["quadrant"]
            tip = tr("北向标 · 当前象限 {cur} · 单击切换（仅预览）").format(cur=cur)
            if self._hover_status != tip:
                if self._hover_status is None:
                    self._hover_prev_status = self.status_var.get()
                self._hover_status = tip
                self.status_var.set(tip)
            return
        self._update_hover_title(e)
        if not getattr(self, "_preview_path", None) or not self._weld_items:
            self._clear_weld_hover()
            return
        got = self._scene_xy(e)
        if got is None:
            return
        x, y, k, ox, oy = got
        best, best_d = None, 7.0 / k
        for idx, item in self._weld_items:
            dist = self._scene_item_dist(item, x, y)
            if dist < best_d:
                best, best_d = (idx, item), dist
        if best is None:
            self._clear_weld_hover()
            return
        idx, item = best
        if idx == self._hover_weld_idx:
            return
        if self._hover_status is None:
            self._hover_prev_status = self.status_var.get()
        self._hover_weld_idx = idx
        number, key = item.tags[1], item.tags[2]
        changed = key in (self._weld_overrides.get(self._preview_path) or {})
        if changed:
            self._hover_status = tr("焊点 {n}（已手动改号） · 单击修改编号").format(n=number)
        else:
            self._hover_status = tr("焊点 {n} · 单击修改编号").format(n=number)
        self.status_var.set(self._hover_status)
        c = self.preview_canvas
        c.delete("weldhover")
        c.config(cursor="hand2")
        # 悬停=焊点本体直接变色（用户定稿 2026-12-12）：在本体 bbox 的屏幕
        # 投影上盖实心橙椭圆，视觉即"焊点变橙"。弃圈改盖的原因：k 被
        # 滚轮钳位在 10.0 以内，固定/线性圈径公式在可用缩放区间内变化不足
        # 3px，肉眼无感；而 bbox×k 天然随缩放跟随本体。SW 括号焊点 bbox
        # 是括号包围盒、椭圆内切盖过笔画主体。无外扩无下限：与本体一样
        # 大（用户定稿），outline 不画（1px 线宽会外溢 bbox）。
        # 同焊点全图元联合 bbox（按 weld_key 分组）：一个焊点可由多个图元
        # 组成，命中的只是其中一小段——单图元 bbox 只盖一小截，联合后高亮
        # 盖住整个焊点；单图元焊点行为不变
        wkey = item.tags[2]
        bb = None
        for _idx, it in self._weld_items:
            if it.tags[2] != wkey:
                continue
            ib = self._scene_item_bbox(it)
            if ib is None:
                continue
            bb = ib if bb is None else (min(bb[0], ib[0]), min(bb[1], ib[1]),
                                        max(bb[2], ib[2]), max(bb[3], ib[3]))
        if bb is not None:
            ex0, ey0, ex1, ey1 = (bb[0] * k + ox, bb[1] * k + oy,
                                  bb[2] * k + ox, bb[3] * k + oy)
        else:
            px, py = self._weld_anchor_px(item, k, ox, oy)
            ex0, ey0, ex1, ey1 = px - 4.5, py - 4.5, px + 4.5, py + 4.5
        c.create_oval(ex0, ey0, ex1, ey1,
                      fill="#e67e22", outline="", tags=("weldhover",))

    def _on_preview_release(self, e):
        """单击（未拖动）：北向标热区切预览象限；否则几何拾取最近图元，
        打印其语义标签（焊点/管线/元件/标注）"""
        if getattr(self, "_layout_edit", False):
            self._layout_release(e)
            return
        if getattr(self, "_preview_dragged", False):
            return
        if self._hit_north_arrow(e.x, e.y):
            self._clear_weld_hover()
            self._cycle_preview_quadrant()
            return
        self._clear_weld_hover()
        scene = getattr(self, "_preview_scene", None)
        if scene is None:
            return
        item = self._pick_scene_item(e)
        if item is None:
            return
        if item.tags and item.tags[0] == "weld":
            self._edit_weld_number(item.tags)      # 单击焊点：改号对话框
            return
        if item.tags and item.tags[0] == "welderx":
            return    # ERECTION 大叉臂不可点：穿透无动作（用户定稿）
        # 建模预览模式：点开放端口标记弹动作菜单（继续画管/挂装饰）
        path = getattr(self, "_preview_path", None)
        if path and os.path.basename(os.path.normpath(path)) \
                == "builder_preview.pcf" \
                and item.tags and item.tags[0] == "openend":
            self._builder_open_end_menu(str(item.tags[1]))
            return
        # 建模预览模式：点直管线段弹统一菜单（挂支管台/加支撑点/放
        # TAP/属性，2026-12-30 定稿「都从预览里上」）
        if path and os.path.basename(os.path.normpath(path)) \
                == "builder_preview.pcf" \
                and item.tags and item.tags[0] == "pipe" \
                and self._builder_pick_host(item, e):
            return
        # 建模预览模式：点阀门循环切换阀柄四方位；点支管台弹 TAP 菜单；
        # 点其他零件弹属性框
        path = getattr(self, "_preview_path", None)
        if path and os.path.basename(os.path.normpath(path)) \
                == "builder_preview.pcf" \
                and item.tags and item.tags[0] in ("component", "pipe") \
                and len(item.tags) > 4:
            idx = self._builder_placed_of_item(item)
            if idx is None:
                return
            self._builder_cycle_stem(idx, e.x, e.y)
            return
        if item.tags:
            # 单标签图元（图例等）tags[1] 不存在——不越界
            b = item.tags[1] if len(item.tags) > 1 else ""
            self.status_var.set(tr("选中：{a} {b}").format(a=item.tags[0], b=b))

    def _builder_open_end_menu(self, label):
        """建模预览点开放端口标记：弹出动作菜单——继续画管（放置零件
        切到该端口，含支端接驳）/挂管口/挂接图线/删除装饰/测距。"""
        api = getattr(self, "_builder_api", None)
        if api is None:
            return
        dlg = api["dlg"]
        if not dlg.winfo_exists():
            self._builder_api = None
            return
        # 测距态拦截：端点点击先给测距用（第一端进态/第二端出结果/同端
        # 取消），消费掉就不弹动作菜单
        if api.get("measure_click") and api["measure_click"](label):
            return
        menu = tk.Menu(self.root, tearoff=0)
        # 只有真正开放可接续的端才给「继续画管」（已占用起点/已接续端
        # 不在 ends_cache，给了也放不下去）
        if api.get("can_pick", lambda _l: False)(label):
            menu.add_command(label=tr("▶ 继续画管：{l}").format(l=label),
                             command=lambda: api["pick_end"](label))
            menu.add_separator()
        menu.add_command(label=tr("◉ 挂管口…"),
                         command=lambda: api["cap_menu"](label, "nozzle"))
        menu.add_command(label=tr("⇥ 挂接图线…"),
                         command=lambda: api["cap_menu"](label, "pipeline"))
        menu.add_command(label=tr("■ 封死端（纯声明）"),
                         command=lambda: api["cap_menu"](label, "closed"))
        cap = api["cap_on_label"](label)
        if cap is not None:
            kind = (tr("管口") if cap.kind == "nozzle" else
                    (tr("接图线") if cap.kind == "pipeline" else
                     tr("封死端")))
            menu.add_command(
                label=tr("✕ 删除装饰（{k}）").format(k=kind),
                command=lambda: api["cap_remove"](label))
        menu.add_separator()
        menu.add_command(label=tr("📏 测距（以此端为起点）"),
                         command=lambda: api["measure_click"](label))
        try:
            menu.tk_popup(self.root.winfo_pointerx(),
                          self.root.winfo_pointery())
        finally:
            menu.grab_release()

    def _on_preview_resize(self):
        """窗口/分栏变化：防抖后全量重放矢量（场景已缓存，无需重新渲染）"""
        if self._active_scene() is None:
            return
        if getattr(self, "_preview_resize_job", None):
            self.root.after_cancel(self._preview_resize_job)
        self._preview_resize_job = self.root.after(
            120, lambda: (setattr(self, "_preview_resize_job", None),
                          self._redraw_preview()))

    # ==================== 焊点编号覆盖 ====================

    def _edit_weld_number(self, tags):
        """单击焊点改号：允许与别的焊点重复；清空输入=删除覆盖恢复自动编号。
        tags = ("weld", 当前编号, weld_key)，键由渲染端按 UCI/世界坐标生成，
        重复编号也能各自定位。"""
        number, key = str(tags[1]), tags[2]
        path = getattr(self, "_preview_path", None)
        if not path:
            return
        cur = self._weld_overrides.setdefault(path, {})
        value = simpledialog.askstring(
            tr("焊点编号"),
            tr("焊点当前编号 {n}\n输入新编号（允许重复）；留空恢复自动编号：").format(n=number),
            initialvalue=number, parent=self.root)
        if value is None:                       # 取消：不动
            return
        value = value.strip()
        if not value:
            cur.pop(key, None)
            self.status_var.set(tr("焊点 {n} 已恢复自动编号").format(n=number))
        else:
            try:
                cur[key] = int(value)           # 数字号照旧
            except ValueError:
                cur[key] = value                # 文本原号直存（方案 3 定稿）
            self.status_var.set(tr("焊点 {n} → {v}").format(n=number, v=value))
        self._refresh_weld_tags()

    def _refresh_weld_tags(self):
        """改号/导入后就地更新预览场景的焊点 tags，免整图重渲染。

        编号只是点击拾取的元数据（画布不画号），布局与几何完全不受
        覆盖表影响——渲染端 tags=(编号, weld_key, 自动号)，这里按最新
        覆盖表换算生效号写回，清空的点还原自动号。"""
        scene = getattr(self, "_preview_scene", None)
        path = getattr(self, "_preview_path", None)
        if scene is None or not path:
            return
        self._clear_weld_hover()
        ov = self._weld_overrides.get(path, {})
        # 多页场景逐页刷新（pages[0] 即顶层 scene 自身，无重复遍历）
        for page in (scene.pages or [scene]):
            for item in page.items:
                if item.tags and item.tags[0] == "weld":
                    key = item.tags[2]
                    auto = item.tags[3] if len(item.tags) > 3 else item.tags[1]
                    # 覆盖表值/自动号为 int、文本原号为 str（方案 3 定稿），
                    # tags 直传显示层不做类型假设
                    item.tags = ("weld", ov.get(key, auto), key, auto)
        # 手动改号标记随之增删（不重渲染整图）
        c = self.preview_canvas
        c.delete("weldmark")
        view = getattr(self, "_preview_view", None)
        if view:
            self._draw_weld_marks(c, *view)

    def _sync_file_menu(self):
        """「文件」菜单每次展开前刷新：勾选管线里没有改号时灰掉导出项
        （导入新格式不需要前置条件，保持常亮）"""
        has_nums = any(
            self._weld_overrides.get(r["path"])
            for r in self.pipeline_rows if r["checked"])
        self._file_menu.entryconfigure(
            tr("导出编号 JSON"),
            state="normal" if has_nums else "disabled")

    def _on_export_weld_numbers(self):
        """勾选管线的编号覆盖表导出为一个 JSON（{管线名: {weld_key: 编号}}），
        只含改过的点不含自动编号；与勾选出图共用同一工作集。嵌套目录里
        同名 stem 的行用完整路径作键——按管线名键会让同名互相覆盖、导入
        时也无法分发回正确文件"""
        checked = [r for r in self.pipeline_rows if r["checked"]]
        if not checked:
            messagebox.showinfo(tr("导出编号"), tr("请先在管线清单勾选要导出的管线"),
                                parent=self.root)
            return
        name_counts = {}
        for r in checked:
            name_counts[r["name"]] = name_counts.get(r["name"], 0) + 1
        bundle = {}
        for r in checked:
            cur = self._weld_overrides.get(r["path"]) or {}
            if cur:
                key = (r["path"] if name_counts[r["name"]] > 1 else r["name"])
                bundle[key] = dict(cur)
        if not bundle:
            messagebox.showinfo(tr("导出编号"), tr("勾选的管线里没有改过的焊点编号"),
                                parent=self.root)
            return
        target = filedialog.asksaveasfilename(
            title=tr("导出焊点编号"), defaultextension=".json",
            initialfile=tr("焊点编号.json"),
            filetypes=[("JSON", "*.json")], parent=self.root)
        if not target:
            return
        try:
            with open(target, "w", encoding="utf-8") as f:
                json.dump(bundle, f, ensure_ascii=False, indent=1, sort_keys=True)
        except OSError as exc:
            messagebox.showerror(tr("导出编号"), tr("写入失败：{err}").format(err=exc),
                                 parent=self.root)
            return
        total = sum(len(v) for v in bundle.values())
        self.status_var.set(
            tr("导出 {n} 条焊点编号（{m} 条管线）→ {name}").format(
                n=total, m=len(bundle), name=os.path.basename(target)))

    def _on_import_weld_numbers(self):
        """导入编号 JSON 并即时刷新：嵌套格式（顶层值为 dict）按管线名分发，
        平铺旧格式（顶层值为编号）作用于当前预览管线——兼容旧导出文件"""
        source = filedialog.askopenfilename(
            title=tr("导入焊点编号"), filetypes=[("JSON", "*.json")],
            parent=self.root)
        if not source:
            return
        try:
            with open(source, encoding="utf-8-sig") as f:
                data = json.load(f)
        except Exception as exc:
            messagebox.showerror(tr("导入编号"), tr("JSON 无效：{err}").format(err=exc),
                                 parent=self.root)
            return
        if not isinstance(data, dict) or not data:
            messagebox.showerror(tr("导入编号"), tr("JSON 无效：{err}").format(
                err="empty object"), parent=self.root)
            return
        if all(isinstance(v, dict) for v in data.values()):
            # 嵌套批量格式：绝对路径键精确匹配（同名导出形态），管线名键
            # 只在清单内唯一时分发——同名多条时信息不足以定位，跳过并计数
            by_path = {os.path.normpath(r["path"]): r["path"]
                       for r in self.pipeline_rows}
            by_name = {}
            for r in self.pipeline_rows:
                by_name.setdefault(r["name"], []).append(r["path"])
            applied, unmatched, ambiguous, invalid = 0, 0, 0, 0
            for pipe, ov in data.items():
                path = None
                if os.path.isabs(pipe):
                    path = by_path.get(os.path.normpath(pipe))
                if path is None:
                    cands = by_name.get(pipe) or []
                    if len(cands) == 1:
                        path = cands[0]
                    elif len(cands) > 1:
                        ambiguous += 1
                        continue
                if path is None:
                    unmatched += 1
                    continue
                try:
                    self._weld_overrides[path] = {
                        str(k): int(v) for k, v in ov.items()}
                except ValueError:
                    invalid += 1
                    continue
                applied += 1
            if not applied:
                messagebox.showinfo(tr("导入编号"),
                                    tr("JSON 里没有匹配的管线名"),
                                    parent=self.root)
                return
            msg = tr("导入 {m} 条管线的焊点编号").format(m=applied)
            if unmatched:
                msg += tr("，忽略未知管线 {n} 条").format(n=unmatched)
            if ambiguous:
                msg += tr("，跳过同名歧义管线 {n} 条").format(n=ambiguous)
            if invalid:
                msg += tr("，跳过非整数编号 {n} 条").format(n=invalid)
            self.status_var.set(msg)
        else:
            # 平铺旧格式：需当前预览管线作落点
            path = getattr(self, "_preview_path", None)
            if not path:
                messagebox.showinfo(tr("导入编号"),
                                    tr("请先在管线清单点选一条管线出预览"),
                                    parent=self.root)
                return
            try:
                overrides = {str(k): int(v) for k, v in data.items()}
            except ValueError:
                messagebox.showerror(tr("导入编号"),
                                     tr("编号值必须为整数"),
                                     parent=self.root)
                return
            self._weld_overrides[path] = overrides
            self.status_var.set(
                tr("导入 {n} 条焊点编号").format(n=len(overrides)))
        self._refresh_weld_tags()

    # ==================== 图幅设置（布局编辑模式） ====================

    # 标题栏固定字段的默认集（进入图幅设置/编辑模式初始化 draft 用；与
    # 渲染端未配置时的默认字段同序）
    _DEFAULT_TITLE_FIELDS = ("PROJECT", "JOB", "LINE", "DRAWING NO.",
                             "DATE", "REV", "SHEET")
    # 四个船体图纸 SPEC 默认字段（用户定稿 2026-12-23「去掉 PCF 检查默认
    # 留这四个」）：**默认可删**的普通行，一次性种子标记 _spec_seeded 防
    # 删后复活；值渲染时按键匹配 PCF（管线块头→顶级行两级）
    _SPEC_TITLE_FIELDS = ("PIPING-SPEC", "INSULATION-SPEC",
                          "PAINTING-SPEC", "TRACING-SPEC")

    @staticmethod
    def _sanitize_layout(lay):
        """清洗 layout 配置（settings.json 载入/保存共用）。新版结构按幅面
        分套：{papers: {幅面键: {bom_panel [x,y,w,h] / bom_cut_divider mm /
        draw_region [x,y,w,h] / show_bom / show_cut_table / title_fields
        [{key,value,visible,pos}] / frame_entities [...]}}}，键白名单=内置
        幅面+合法自定义键，空块丢弃。
        旧版扁平结构（全局 bom_panel/show/title_fields + 按幅面 dict 的
        bom_cut_divider/frame_templates）原位迁移：全局值复制进每个出现过的
        幅面（含全部内置幅面），旧按幅面表拆进各自块——老配置打开即新版，
        各幅面所见与迁移前一致。全空返回 None（=默认布局）"""
        if not isinstance(lay, dict):
            return None

        def clean_block(b):
            if not isinstance(b, dict):
                return None
            c = {}
            r = b.get("bom_panel")
            if isinstance(r, (list, tuple)) and len(r) == 4:
                try:
                    vals = [float(x) for x in r]
                except (TypeError, ValueError):
                    vals = None
                if vals and all(math.isfinite(x) for x in vals):
                    c["bom_panel"] = vals
            r = b.get("draw_region")
            if isinstance(r, (list, tuple)) and len(r) == 4:
                try:
                    vals = [float(x) for x in r]
                except (TypeError, ValueError):
                    vals = None
                if vals and all(math.isfinite(x) for x in vals):
                    c["draw_region"] = vals
            dv = b.get("bom_cut_divider")
            if isinstance(dv, (int, float)) and not isinstance(dv, bool):
                try:
                    d = float(dv)
                    if math.isfinite(d) and d >= 14.0:
                        c["bom_cut_divider"] = d
                except (TypeError, ValueError):
                    pass
            for k in ("show_bom", "show_cut_table"):
                v = b.get(k)
                if isinstance(v, bool):
                    c[k] = v
            for k in ("bom_font", "bom_title_font", "cut_title_font"):
                v = b.get(k)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    try:
                        fv = float(v)
                    except (TypeError, ValueError):
                        fv = None
                    if fv is not None and math.isfinite(fv) \
                            and 3.0 <= fv <= 20.0:
                        c[k] = fv
            tfs = b.get("title_fields")
            if isinstance(tfs, list):
                ff = []
                for f in tfs:
                    if not isinstance(f, dict):
                        continue
                    key = str(f.get("key") or "").strip()
                    if not key:
                        continue
                    item = {"key": key,
                            "value": str(f.get("value") or "").strip(),
                            "visible": bool(f.get("visible", True))}
                    pos = f.get("pos")
                    if isinstance(pos, (list, tuple)) and len(pos) == 2:
                        try:
                            pv = [float(pos[0]), float(pos[1])]
                            if all(math.isfinite(x) for x in pv):
                                item["pos"] = pv
                        except (TypeError, ValueError):
                            pass
                    fv = f.get("font")           # 行级字号（字段独立设置）
                    if isinstance(fv, (int, float)) and not isinstance(fv, bool):
                        try:
                            ffont = float(fv)
                        except (TypeError, ValueError):
                            ffont = None
                        if ffont is not None and math.isfinite(ffont) \
                                and 3.0 <= ffont <= 20.0:
                            item["font"] = ffont
                    ff.append(item)
                if ff:
                    c["title_fields"] = ff
            ents = b.get("frame_entities")
            if ents:
                got = sanitize_frame_entities(ents)
                if got:
                    c["frame_entities"] = got
            # 表格列宽比例（按幅面，图幅设置分区条编辑）：归一化浮点列表，
            # bom 4 列 / cut 3 列，和>0 且各>0；非法/退化丢弃走默认
            for k, n in (("bom_ratios", 4), ("cut_ratios", 3)):
                v = b.get(k)
                if not (isinstance(v, (list, tuple)) and len(v) == n):
                    continue
                try:
                    fv = [float(x) for x in v]
                except (TypeError, ValueError):
                    continue
                total = sum(fv)
                if total > 0 and all(x > 0 for x in fv):
                    c[k] = [round(x / total, 6) for x in fv]
            if b.get("_spec_seeded"):
                c["_spec_seeded"] = 1   # 四 SPEC 一次性种子标记（防删后复活）
            return c or None

        papers_in = lay.get("papers")
        if isinstance(papers_in, dict):
            blocks = {}
            for pk, b in papers_in.items():
                key = str(pk).lower()
                if key not in _PAPER_KEYS and _custom_paper_size(key) is None:
                    continue
                c = clean_block(b)
                if c:
                    blocks[key] = c
            return {"papers": blocks} if blocks else None

        # ---- 旧版扁平结构迁移 ----
        def paper_map(name):
            m = lay.get(name)
            if not isinstance(m, dict):
                return {}
            out = {}
            for pk, v in m.items():
                key = str(pk).lower()
                if key not in _PAPER_KEYS and _custom_paper_size(key) is None:
                    continue
                out[key] = v
            return out

        dv_map = paper_map("bom_cut_divider")
        ft_map = paper_map("frame_templates")
        g = clean_block(lay)  # 认识旧全局 bom_panel/show_*/title_fields
        seeds = set(_PAPER_KEYS) | set(dv_map) | set(ft_map)
        blocks = {}
        for key in sorted(seeds):
            b = dict(g or {})
            d = dv_map.get(key)
            if isinstance(d, (int, float)) and not isinstance(d, bool):
                try:
                    d = float(d)
                    if math.isfinite(d) and d >= 14.0:
                        b["bom_cut_divider"] = d
                except (TypeError, ValueError):
                    pass
            ents = ft_map.get(key)
            if ents:
                got = sanitize_frame_entities(ents)
                if got:
                    b["frame_entities"] = got
            if b:
                blocks[key] = b
        return {"papers": blocks} if blocks else None

    def _prune_orphan_papers(self, clean):
        """丢弃未登记自定义幅面的幅面块残留（如添加后点取消，draft 仍留着
        该幅面整套设置，保存时会写进配置）"""
        if not clean:
            return clean
        allowed = set(_PAPER_KEYS) | set(
            self.render_settings.get("custom_papers") or {})
        papers = clean.get("papers")
        if isinstance(papers, dict):
            for k in [k for k in papers if str(k).lower() not in allowed]:
                papers.pop(k)
            if not papers:
                clean.pop("papers", None)
        return clean or None

    def _ensure_title_fields(self, d, pk=None):
        """幅面块补种子字段（规则见 _seed_title_fields：普通图框=七默认
        +四 SPEC 全显示、DXF 图框幅面=四 SPEC）；默认补当前编辑场景幅面
        块（合并图固定 a1、单管=幅面覆盖键）"""
        if not isinstance(d, dict):
            return
        self._seed_title_fields(d, pk)

    def _layout_scene_paper_key(self):
        """布局编辑场景实际渲染的幅面键（draft 读写都以它为准）：合并/系统
        总图固定 a1（_enter_layout_edit 时探测缓存，含单管系统图），其余=
        幅面覆盖键（_layout_edit_paper，默认出图幅面）"""
        fixed = getattr(self, "_layout_scene_fixed_paper", None)
        if fixed:
            return fixed
        return self._layout_paper_key()

    def _seed_title_fields(self, draft, pk=None):
        """种子字段进 draft.papers[幅面].title_fields（同步、不读 PCF——
        PCF 动态发现已废，定稿 2026-12-23：字段表=固定默认集，值渲染时
        按键匹配 PCF）：字段集空时种子——普通图框=七默认+四 SPEC、DXF
        图框幅面=四 SPEC（七个默认键名属程序图框，DXF 格子自带标签不
        种子）；**四 SPEC 默认不显示（visible=False，定稿 2026-12-23「四
        个 SPEC 字段默认不显示」，表里勾选即开）**；已有字段集的幅面一次
        性补齐缺失的四 SPEC（块上 `_spec_seeded` 标记防删后复活，存档清
        洗透传）。**不改动任何已有行的显隐/值/pos——换图框不动字段表状
        态（用户定稿 2026-12-23，显隐归用户自己管理）**。"""
        if not isinstance(draft, dict):
            return
        key = str(pk).lower() if pk else self._layout_scene_paper_key()
        block = draft.setdefault("papers", {}).setdefault(key, {})
        fields = block.get("title_fields")
        # 已种子过且字段表被用户删空：保持空表不再复活默认行
        if not fields and not block.get("_spec_seeded"):
            keys = (self._SPEC_TITLE_FIELDS if block.get("frame_entities")
                    else self._DEFAULT_TITLE_FIELDS
                    + self._SPEC_TITLE_FIELDS)
            fields = [{"key": k, "value": "",
                       "visible": k not in self._SPEC_TITLE_FIELDS,
                       "pos": None}
                      for k in keys]
            block["title_fields"] = fields
        if not block.get("_spec_seeded"):
            have = {str(f.get("key") or "").strip().upper()
                    for f in fields if isinstance(f, dict)}
            for k in self._SPEC_TITLE_FIELDS:
                if k not in have:
                    fields.append({"key": k, "value": "",
                                   "visible": False, "pos": None})
            block["_spec_seeded"] = 1

    def _seed_title_fields_async(self, done=None, pk=None):
        """种子字段后主线程回调刷新字段表（原 PCF 提取合并已废，改同步
        无需后台线程）"""
        if self._layout_draft is not None:
            self._seed_title_fields(self._layout_draft, pk)
        if done is not None:
            self._post(done)

    def _reset_layout(self):
        """菜单「重置图框布局」：清自定义布局回默认（老图逐毫米一致）"""
        if not self.render_settings.get("layout"):
            messagebox.showinfo(tr("图幅设置"), tr("图框布局已是默认，无需重置"),
                                parent=self.root)
            return
        if not messagebox.askokcancel(
                tr("重置图框布局"),
                tr("恢复默认图框布局？\n自定义的位置/大小/分割线将被清除"),
                parent=self.root):
            return
        self._teardown_layout_edit()
        self.render_settings["layout"] = None
        self._persist_settings()
        self._rerender_preview()
        self.status_var.set(tr("已恢复默认图框布局"))

    def _active_scene(self):
        """当前生效场景：布局编辑模式返回含家具场景，否则普通预览场景"""
        if getattr(self, "_layout_edit", False):
            scene = getattr(self, "_layout_scene", None)
            if scene is not None:
                return scene
        return getattr(self, "_preview_scene", None)

    def _redraw_preview(self):
        """统一重放入口：编辑模式补画布局覆盖层，其余走普通回放。
        顺带清滚轮补渲染作业——本函数即全质感渲染，作业不必再补。"""
        job = getattr(self, "_preview_full_job", None)
        if job is not None:
            self.root.after_cancel(job)
            self._preview_full_job = None
        if getattr(self, "_layout_edit", False) \
                and getattr(self, "_layout_scene", None) is not None:
            self._draw_layout_scene()
        else:
            self._draw_scene()

    def _enter_layout_edit(self):
        """进入布局编辑：按当前草稿渲染含家具全场景（后台线程）。
        编辑对象=当前预览（单管或合并总图）；无预览/锁忙时提示并返回 False"""
        if getattr(self, "_layout_edit", False):
            return True
        src = None
        if getattr(self, "_preview_path", None) and self._preview_scene is not None:
            src = ("single", self._preview_path, getattr(self, "_preview_ref", ""),
                   dict(self._weld_overrides.get(self._preview_path) or {}))
        elif self._merged_preview_last:
            src = ("merged",) + tuple(self._merged_preview_last)
        else:
            messagebox.showinfo(
                tr("图幅设置"),
                tr("请先在预览中打开一条管线或合并总图，再进入布局编辑"),
                parent=self.root)
            return False
        if not self._render_lock.acquire(blocking=False):
            messagebox.showinfo(tr("图幅设置"), tr("已有渲染任务进行中，请等待完成"),
                                parent=self.root)
            return False
        if self._layout_draft is None:
            self._layout_draft = self._sanitize_layout(
                self.render_settings.get("layout")) or {}
        self._layout_source = src
        # 合并总图/系统图渲染固定 a1（单管系统图也一样）：场景幅面键不跟
        # 下拉/出图幅面走，否则编辑写错块、渲染读 a1 块对不上
        self._layout_scene_fixed_paper = None
        if src[0] != "single":
            self._layout_scene_fixed_paper = "a1"
        else:
            try:
                import pcf_renderer
                if pcf_renderer.is_system_pcf(
                        src[1], self.render_settings.get("encoding", "auto")):
                    self._layout_scene_fixed_paper = "a1"
            except Exception:
                pass
        # 默认字段补进编辑场景幅面块（合并固定 a1；须先定 source 再取场景键）
        self._ensure_title_fields(self._layout_draft)
        self._preview_token = getattr(self, "_preview_token", 0) + 1
        self._layout_render_job(src, dict(self._layout_draft), self._preview_token)
        return True

    def _layout_render_job(self, src, draft, token):
        """后台渲染布局编辑场景（含家具全场景，按 draft 矩形画图框）。
        渲染前合并 PCF 提取字段进 draft（新键默认隐藏），完成后写回主
        draft 并刷新弹窗字段列表"""
        self.status_var.set(tr("布局编辑渲染中…"))
        if src[0] == "single":
            _kind, pcf_path, _ref, weld_snapshot = src
            s = self.render_settings
            # 字段种子在主线程完成（原在 worker 里写 draft：顶层虽是浅拷贝，
            # papers/title_fields 嵌套对象与主 draft 共享，worker 写与拖拽/
            # 弹窗并发是数据竞争——焊点快照同款口径，worker 不碰共享可变态）
            pk = self._layout_scene_paper_key()
            self._seed_title_fields(draft, pk)

            def work():
                merged_fields = (((draft.get("papers") or {})
                                  .get(pk) or {}).get("title_fields"))
                try:
                    import pcf_renderer
                    scene, _res = pcf_renderer.render_preview_scene(
                        pcf_path, north_axis=s["north"],
                        quadrant=(self._preview_quadrant or s["quadrant"]),
                        paper=pk, to_scale=s["to_scale"],
                        nts_min_mm=s["nts_min"], nts_max_mm=s["nts_max"],
                        skew_deg=s["skew"], encoding=s.get("encoding", "auto"),
                        bom_col_ratios=s.get("bom_ratios"),
                        cut_col_ratios=s.get("cut_ratios"),
                        layout=draft, full_furniture=True,
                        weld_number_overrides=weld_snapshot)
                    self._post(lambda: (
                        self._apply_layout_scene(scene)
                        if token == getattr(self, "_preview_token", 0) else None))
                except Exception as exc:
                    err = str(exc)

                    def fail():
                        self.status_var.set(
                            tr("布局编辑渲染失败：{err}").format(err=err[:160]))
                    self._post(fail)
                finally:
                    if merged_fields is not None:
                        def sync_fields():
                            # token 二次校验：post 到主线程执行前 token 仍可
                            # 变，过期回帖不覆盖弹窗中已编辑的字段表
                            if token != getattr(self, "_preview_token", 0):
                                return
                            d = self._layout_draft
                            if d is not None:
                                b = d.setdefault("papers", {}).setdefault(
                                    pk, {})
                                b["title_fields"] = merged_fields
                            rf = getattr(self, "_layout_dialog_reload_fields",
                                         None)
                            if rf is not None:
                                rf()
                        self._post(sync_fields)
                    self._render_lock.release()
            threading.Thread(target=work, daemon=True).start()
        else:
            (_kind, paths, north, quadrant, to_scale, nts_min, nts_max,
             skew, encoding, weld_overrides, _lay0) = src
            self._seed_title_fields(draft)   # 主线程种子（同上，合并固定 a1）

            def work():
                merged_fields = (((draft.get("papers") or {})
                                  .get("a1") or {}).get("title_fields"))
                try:
                    import pcf_renderer
                    scene, _res = pcf_renderer.render_merged_scene(
                        [(p, None) for p in paths], north_axis=north,
                        quadrant=(self._preview_quadrant or quadrant),
                        to_scale=to_scale, nts_min_mm=nts_min,
                        nts_max_mm=nts_max, skew_deg=skew, encoding=encoding,
                        layout=draft, weld_number_overrides=weld_overrides)
                    self._post(lambda: (
                        self._apply_layout_scene(scene)
                        if token == getattr(self, "_preview_token", 0) else None))
                except Exception as exc:
                    err = str(exc)

                    def fail():
                        self.status_var.set(
                            tr("布局编辑渲染失败：{err}").format(err=err[:160]))
                    self._post(fail)
                finally:
                    if merged_fields is not None:
                        def sync_fields():
                            # token 二次校验（同单管分支）：过期回帖不覆盖
                            if token != getattr(self, "_preview_token", 0):
                                return
                            d = self._layout_draft
                            if d is not None:
                                b = d.setdefault("papers", {}).setdefault(
                                    "a1", {})
                                b["title_fields"] = merged_fields
                            rf = getattr(self, "_layout_dialog_reload_fields",
                                         None)
                            if rf is not None:
                                rf()
                        self._post(sync_fields)
                    self._render_lock.release()
            threading.Thread(target=work, daemon=True).start()

    def _rerender_layout_scene(self):
        """编辑模式下按当前草稿重渲染（拖拽松手/应用按钮触发）；
        锁忙时静默跳过——覆盖层仍在，松手重来即可"""
        if not getattr(self, "_layout_edit", False):
            return
        src = getattr(self, "_layout_source", None)
        if src is None:
            return
        if not self._render_lock.acquire(blocking=False):
            return
        self._layout_render_job(src, dict(self._layout_draft or {}),
                                getattr(self, "_preview_token", 0))

    def _apply_layout_scene(self, scene):
        """编辑场景回写：首次进入 fit 整页；重渲染回写保持当前视图"""
        first = not getattr(self, "_layout_edit", False)
        self._layout_scene = scene
        self._layout_edit = True
        self._preview_page = 0
        self._clear_weld_hover()
        self._refresh_preview_item_caches()
        self._hover_title_var.set("")
        if first:
            self._preview_zoom = None
            self._preview_off = (0.0, 0.0)
            self.status_var.set(tr("布局编辑：拖动虚线框调整，确定后保存"))
        self._update_page_nav()
        self._draw_layout_scene()

    def _teardown_layout_edit(self):
        """静默拆掉编辑态（新预览接管画布/重置布局时调用）：清状态+关弹窗，
        不重放场景（调用方马上画新内容）"""
        if not getattr(self, "_layout_edit", False):
            return
        self._layout_edit = False
        self._layout_scene = None
        self._layout_drag = None
        self._layout_active = None
        self._layout_draft = None
        self._layout_edit_paper = None
        self._layout_scene_fixed_paper = None
        self.preview_canvas.config(cursor="")
        dlg = getattr(self, "_layout_dialog", None)
        if dlg is not None and dlg.winfo_exists():
            dlg.destroy()
        self._layout_dialog = None
        self._layout_dialog_load = None
        self._layout_dialog_reload_fields = None
        self._layout_dialog_refresh_frame = None

    def _exit_layout_edit(self):
        """退出编辑（确定/取消/关闭弹窗）：清编辑态并回普通预览缓存场景。
        draft 归打开中的设置弹窗共有，由最后关闭的弹窗清（此处不清）"""
        self._layout_edit_paper = None
        self._layout_scene_fixed_paper = None
        if not getattr(self, "_layout_edit", False):
            return
        self._layout_edit = False
        self._layout_scene = None
        self._layout_drag = None
        self._layout_active = None
        self.preview_canvas.config(cursor="")
        if self._preview_scene is not None:
            self._preview_zoom = None
            self._preview_off = (0.0, 0.0)
            self._refresh_preview_item_caches()
            self._draw_scene()

    def _layout_paper_key(self):
        """布局编辑当前生效的幅面键：图幅设置弹窗可用 _layout_edit_paper
        覆盖（仅单管编辑；合并总图固定 a1 忽略覆盖），默认=出图设置幅面"""
        src = getattr(self, "_layout_source", None)
        if src is None or src[0] == "single":
            pk = getattr(self, "_layout_edit_paper", None)
            if pk:
                return str(pk).lower()
        return str(self.render_settings.get("paper", "tabloid")).lower()

    def _layout_rects(self):
        """编辑场景的布局矩形（与渲染端 _sheet_layout 同一口径）。
        返回 ((pw, ph), rects, divider, fields)；无编辑场景返回 None。
        rects 键："bom"=材料+切管面板、"draw"=图面绘图区（用户配置或默认
        最大空白矩形，渲染端 _clamp_draw_region 同源 clamp）；fields=
        [(key, ax, ay, idx), ...] 可见标题栏字段锚点（页 mm，idx→draft
        title_fields 序号）；锚点=值的位置（键名恒留标题栏槽位，pos 只移值：
        pos 优先，无 pos 按渲染端同款槽位公式取键下 3.4mm 值行）"""
        scene = getattr(self, "_layout_scene", None)
        if scene is None:
            return None
        pages = scene.pages or [scene]
        page = pages[min(getattr(self, "_preview_page", 0), len(pages) - 1)]
        pw, ph = page.page_w_mm, page.page_h_mm
        # 按幅面分套：取编辑场景实际渲染的幅面块（合并/系统总图固定 a1）
        block = (((self._layout_draft or {}).get("papers") or {})
                 .get(self._layout_scene_paper_key()) or {})
        border = 6.0
        title_h = ph * 0.16
        rects = {}
        # 合并/系统图带管线图例（pipeline_colors）：即使关材料表，渲染端
        # _sheet_layout 仍保留面板画图例——这里同条件保留，避免框位错位
        if block.get("show_bom", True) or self._layout_scene_fixed_paper:
            r = block.get("bom_panel")
            if r is None:
                bom_w = pw * 0.24
                r = (pw - border - bom_w, border + 2.0, bom_w - 2.0,
                     ph - 2 * border - title_h - 4.0)
            rects["bom"] = tuple(r)
        divider = None
        if block.get("show_cut_table", True) and "bom" in rects:
            dv = block.get("bom_cut_divider")
            if dv is not None:
                divider = min(max(float(dv), 14.0), rects["bom"][3] - 14.0)
        # 图面绘图区：用户配置 clamp 后直用；缺=渲染端同款最大空白矩形
        draw = None
        if block.get("draw_region"):
            from pcf.render import _clamp_draw_region
            draw = _clamp_draw_region(block["draw_region"], pw, ph, border)
        if draw is None:
            from pcf.render import _largest_free_rect
            inner = (border + 2, border + 2, pw - border - 2, ph - border - 2)
            blockers = []
            if "bom" in rects:
                bx, by, bw_, bh_ = rects["bom"]
                blockers.append((bx - 2, by - 2, bx + bw_ + 2, by + bh_ + 2))
            blockers.append((border - 2, ph - border - title_h - 2,
                             pw - border + 2, ph - border + 2))
            draw = _largest_free_rect(inner, blockers)
        rects["draw"] = tuple(draw)
        fields = []
        tfs = block.get("title_fields") or []
        self._layout_field_extents = {}
        anchors = (getattr(page, "title_field_anchors", None)
                   if block.get("frame_entities") else None)
        if anchors:
            # DXF 图框模式：字段只画值（页底一行流式/落点 pos），锚点直接
            # 用渲染端场景回传的同源坐标（key, 值x, 值y, options 字段序号）；
            # 不按默认标题栏槽位公式算——否则热区与图上值错位，拖不动
            valid = [i for i, f in enumerate(tfs)
                     if isinstance(f, dict)
                     and str(f.get("key") or "").strip()]
            ext = {int(e[0]): tuple(e[1:]) for e in
                   (getattr(page, "title_field_extents", None) or [])
                   if isinstance(e, (list, tuple)) and len(e) == 4}
            hit = {}
            for key, ax, ay, idx in anchors:
                di = valid[idx] if 0 <= idx < len(valid) else idx
                fields.append((key, ax, ay, di))
                if idx in ext:
                    hit[di] = ext[idx]
            self._layout_field_extents = hit
            return (pw, ph), rects, divider, fields
        items = []          # (key, idx, 值自填位 (x,y) 或 None)
        for idx, f in enumerate(tfs):
            if not isinstance(f, dict) or not f.get("visible", True):
                continue
            key = str(f.get("key") or "").strip()
            if not key:
                continue
            vpos = None
            pos = f.get("pos")
            if isinstance(pos, (list, tuple)) and len(pos) == 2:
                try:
                    vpos = (border + float(pos[0]), border + float(pos[1]))
                except (TypeError, ValueError):
                    vpos = None
            items.append((key, idx, vpos))
        # 键名恒留标题栏槽位（渲染端 _draw_title_block 同口径，所有可见字段
        # 都占槽）；锚点=值的位置：pos 优先，无 pos 取槽位值行（键下 3.4mm）
        title_x = border
        title_w = pw - 2 * border
        logo_w = title_w * 0.18
        fields_x = title_x + logo_w + 2.0
        avail_w = title_w - logo_w - 4.0
        col_w = avail_w / 2.0
        title_y = ph - border - title_h
        n_rows = max(1, math.ceil(len(items) / 2))
        cap_rows = max(1, int((title_h - 6.0) / 2.6))
        n_used = min(n_rows, cap_rows)
        for i, (key, idx, vpos) in enumerate(items):
            if vpos is not None:
                fields.append((key, vpos[0], vpos[1], idx))
                continue
            r, c = divmod(i, 2)
            if r < n_used:
                fx = fields_x + c * col_w
                fy = title_y + 4.0 + r * (title_h - 6.0) / n_used
            else:
                seq = i - n_used * 2
                fx = pw - 6.0 - 70.0
                fy = ph - 6.0 - title_h - 6.0 - seq * 3.4
            fields.append((key, fx, fy + 3.4, idx))
        return (pw, ph), rects, divider, fields

    @staticmethod
    def _handle_points(r):
        """矩形 8 个缩放手柄（页 mm 坐标）：nw/n/ne/e/se/s/sw/w"""
        x, y, w, h = r
        cx, cy = x + w / 2.0, y + h / 2.0
        return [("nw", x, y), ("n", cx, y), ("ne", x + w, y),
                ("e", x + w, cy), ("se", x + w, y + h), ("s", cx, y + h),
                ("sw", x, y + h), ("w", x, cy)]

    def _layout_hit(self, x, y):
        """布局编辑命中测试：手柄 > 字段锚点 > 分割线 > 块体（bom 先于
        draw，两者重叠时 BOM 优先），阈值 6px（字段锚点热区 12×6mm）。
        返回 ("handle", key, name)/("field", idx, None)/("body", key,
        None)/("divider", None, None)"""
        geo = self._layout_rects()
        if geo is None:
            return None
        (_pw, _ph), rects, divider, fields = geo
        view = getattr(self, "_preview_view", None)
        k = view[0] if view else 1.0
        tol = 6.0 / max(k, 1e-6)
        key_active = getattr(self, "_layout_active", None)
        if key_active and key_active in rects:
            r = rects[key_active]
            for name, hx, hy in self._handle_points(r):
                if abs(x - hx) <= tol and abs(y - hy) <= tol:
                    return ("handle", key_active, name)
        ext = getattr(self, "_layout_field_extents", None) or {}
        for key, ax, ay, idx in fields:
            # 锚点=值位置（值基线）：热区覆盖值文字行（8pt ≈ 2.2mm 高）；
            # DXF 图框模式给出值文字宽度范围（extents），整段值都可抓
            box = ext.get(idx)
            x_ok = abs(x - ax) <= 6.0
            if box is not None:
                x_ok = x_ok or (box[0] - 2.0 <= x <= box[1] + 2.0)
            if x_ok and -2.8 <= y - ay <= 2.2:
                return ("field", idx, None)
        if divider is not None and "bom" in rects:
            bx, by, bw_, _bh = rects["bom"]
            if bx <= x <= bx + bw_ and abs(y - (by + divider)) <= tol:
                return ("divider", None, None)
        for key in ("bom", "draw"):
            r = rects.get(key)
            if r is None:
                continue
            if r[0] <= x <= r[0] + r[2] and r[1] <= y <= r[1] + r[3]:
                return ("body", key, None)
        return None

    def _layout_press(self, e):
        """编辑模式按下：命中手柄/字段锚点/块体/分割线则记拖拽状态"""
        self._preview_dragged = False
        self._preview_drag = None
        if self._layout_scene is None:
            return
        got = self._scene_xy(e)
        if got is None:
            return
        x, y, *_ = got
        hit = self._layout_hit(x, y)
        if hit is None:
            self._layout_active = None
            self._layout_drag_field = None
            self._draw_layout_overlay()
            return
        kind, key, name = hit
        geo = self._layout_rects()
        rect = tuple(geo[1][key]) if geo is not None and key in geo[1] else ()
        if kind == "handle":
            self._layout_active = key
            self._layout_drag = ("resize", key, name, rect)
        elif kind == "field":
            self._layout_active = None
            self._layout_drag_field = key      # title_fields 序号
            anchor = (x, y)
            if geo is not None:
                anchor = next(((ax, ay) for _k, ax, ay, i in geo[3]
                               if i == key), (x, y))
            self._layout_drag = ("field", key, (x, y), anchor)
        elif kind == "body":
            self._layout_active = key
            self._layout_drag_field = None
            self._layout_drag = ("move", key, (x, y), rect)
        else:
            self._layout_active = None
            self._layout_drag_field = None
            self._layout_drag = ("divider", None, None)
        self._draw_layout_overlay()

    def _layout_motion(self, e):
        """编辑模式拖动：更新草稿矩形 → 重画覆盖层 → 同步弹窗数值框"""
        d = getattr(self, "_layout_drag", None)
        if d is None:
            return
        got = self._scene_xy(e)
        if got is None:
            return
        x, y, *_ = got
        geo = self._layout_rects()
        if geo is None:
            return
        (pw, ph), rects, _div, _fields = geo
        draft = self._layout_draft
        # 按幅面分套：拖拽写进当前编辑场景幅面块（合并/系统总图固定 a1）
        block = (draft.setdefault("papers", {})
                      .setdefault(self._layout_scene_paper_key(), {}))
        kind = d[0]
        if kind == "field":
            _, idx, (px0, py0), (ax0, ay0) = d
            nx = min(max(ax0 + (x - px0), 4.0), pw - 4.0)
            ny = min(max(ay0 + (y - py0), 4.0), ph - 4.0)
            tfs = block.setdefault("title_fields", [])
            if 0 <= idx < len(tfs):
                tfs[idx]["pos"] = [round(nx - 6.0, 2), round(ny - 6.0, 2)]
            self._preview_dragged = True
        elif kind == "move":
            _, key, (px0, py0), r0 = d
            if not r0:
                return
            store = "draw_region" if key == "draw" else "bom_panel"
            # 图面区钳回页框（渲染端 _clamp_draw_region 同口径 border+1）
            pad = 7.0 if key == "draw" else 2.0
            rx0, ry0, rw, rh = r0
            nx = min(max(rx0 + (x - px0), pad), pw - rw - pad)
            ny = min(max(ry0 + (y - py0), pad), ph - rh - pad)
            block[store] = [round(nx, 2), round(ny, 2), rw, rh]
            self._preview_dragged = True
        elif kind == "resize":
            _, key, name, r0 = d
            if not r0:
                return
            store = "draw_region" if key == "draw" else "bom_panel"
            pad = 7.0 if key == "draw" else 2.0
            # 图面区渲染端 _clamp_draw_region 最小 40×40，这里同口径
            min_h = 40.0 if key == "draw" else 30.0
            rx0, ry0, rw, rh = r0
            x0, y0, x1, y1 = rx0, ry0, rx0 + rw, ry0 + rh
            if name.endswith("w"):
                x0 = max(min(x, x1 - 40.0), pad)
            elif name.endswith("e"):
                x1 = min(max(x, x0 + 40.0), pw - pad)
            if name.startswith("n"):
                y0 = max(min(y, y1 - min_h), pad)
            elif name.startswith("s"):
                y1 = min(max(y, y0 + min_h), ph - pad)
            block[store] = [
                round(x0, 2), round(y0, 2), round(x1 - x0, 2), round(y1 - y0, 2)]
            self._preview_dragged = True
        elif kind == "divider":
            r = rects.get("bom")
            if not r:
                return
            dv = min(max(y - r[1], 14.0), r[3] - 14.0)
            block["bom_cut_divider"] = round(dv, 2)
            self._preview_dragged = True
        else:
            return
        self._draw_layout_overlay()
        self._layout_sync_fields()

    def _layout_cursor(self, e):
        """编辑模式悬停：按命中对象改光标（移动/八向缩放/分割线/字段）"""
        cur = ""
        got = self._scene_xy(e)
        if got is not None and self._layout_scene is not None \
                and getattr(self, "_layout_drag", None) is None:
            x, y, *_ = got
            hit = self._layout_hit(x, y)
            if hit is not None:
                kind, _key, name = hit
                if kind == "handle":
                    cur = {"nw": "size_nw_se", "se": "size_nw_se",
                           "ne": "size_ne_sw", "sw": "size_ne_sw",
                           "n": "sb_v_double_arrow", "s": "sb_v_double_arrow",
                           "e": "sb_h_double_arrow", "w": "sb_h_double_arrow"
                           }.get(name, "fleur")
                elif kind == "divider":
                    cur = "sb_v_double_arrow"
                elif kind == "field":
                    cur = "fleur"
                else:
                    cur = "fleur"
        self.preview_canvas.config(cursor=cur)

    def _layout_release(self, e):
        """编辑模式松手：草稿变过就重渲染一次场景——家具（图框/面板/表格/
        标题栏字段）按新草稿重画，拖动期间只动覆盖层，所见即所得在此刻收敛"""
        d = getattr(self, "_layout_drag", None)
        self._layout_drag = None
        self._layout_drag_field = None
        if d is not None and getattr(self, "_preview_dragged", False):
            self._rerender_layout_scene()

    def _layout_sync_fields(self):
        """拖拽草稿变化后把数值回写弹窗（弹窗已关则跳过）"""
        rf = getattr(self, "_layout_dialog_reload_fields", None)
        if rf is not None:
            rf()
        load = getattr(self, "_layout_dialog_load", None)
        dlg = getattr(self, "_layout_dialog", None)
        if load is not None and dlg is not None and dlg.winfo_exists():
            load()

    def _draw_layout_scene(self):
        """布局编辑重放：含家具全场景 + 虚线框覆盖层"""
        self._draw_scene(include_furniture=True)
        self._draw_layout_overlay()

    def _draw_layout_overlay(self):
        """布局编辑覆盖层：页框灰线；激活块蓝实线+8 手柄；非激活灰虚线；
        分割线橙色虚线+圆形把手；标题栏字段锚点（拖动中蓝色高亮）+键名；
        左下角操作提示"""
        c = self.preview_canvas
        c.delete("layoutov")
        view = getattr(self, "_preview_view", None)
        geo = self._layout_rects()
        if view is None or geo is None:
            return
        k, ox, oy = view
        (pw, ph), rects, divider, fields = geo
        c.create_rectangle(ox, oy, ox + pw * k, oy + ph * k,
                           outline="#9aa0a6", width=1, tags="layoutov")
        labels = {"bom": tr("材料表+切管表"), "draw": tr("图面")}
        for key, (x, y, w, h) in rects.items():
            active = key == getattr(self, "_layout_active", None)
            col = "#1a73e8" if active else "#5f6368"
            px0, py0 = x * k + ox, y * k + oy
            px1, py1 = (x + w) * k + ox, (y + h) * k + oy
            if active:
                c.create_rectangle(px0, py0, px1, py1, outline=col,
                                   width=2, tags="layoutov")
                for _name, hx, hy in self._handle_points((x, y, w, h)):
                    cx, cy = hx * k + ox, hy * k + oy
                    c.create_rectangle(cx - 3, cy - 3, cx + 3, cy + 3,
                                       fill=col, outline="", tags="layoutov")
            else:
                c.create_rectangle(px0, py0, px1, py1, outline=col, width=1,
                                   dash=(6, 4), tags="layoutov")
            c.create_text(px0 + 4, py0 + 4, anchor="nw", text=labels.get(key, key),
                          fill=col, font=("Microsoft YaHei", 9), tags="layoutov")
        if divider is not None and "bom" in rects:
            bx, by, bw_, _bh = rects["bom"]
            dy = by + divider
            c.create_line(bx * k + ox, dy * k + oy, (bx + bw_) * k + ox,
                          dy * k + oy, fill="#e37400", width=2, dash=(4, 3),
                          tags="layoutov")
            mx = (bx + bw_ / 2.0) * k + ox
            c.create_oval(mx - 5, dy * k + oy - 5, mx + 5, dy * k + oy + 5,
                          fill="#e37400", outline="", tags="layoutov")
        # 标题栏字段锚点：只画键名文字（拖动中/按下字段蓝色，其余青绿），
        # 不画方块（定稿 2026-12-22「把方块去掉」）
        # 标识与图上标题栏字段键文字同尺寸、随缩放完全同步：键名字号按图上
        # 键文字同款字号（_TITLE_LABEL_FONT pt）与 _scene_font 同公式换算成
        # 像素、负字号即像素；不以 fit 为基准，滚动缩放时与图面文字同速率变化
        # 基线对齐：同 _draw_scene_text 口径 anchor=nw、顶=基线-行ascent
        try:
            from pcf.sheet_tables import (
                _SHEET_FONT as _tfv, _TITLE_LABEL_FONT as _label_pt)
        except ImportError:
            _label_pt = 6.5
            _tfv = 8.0
        # 行级字号（字段独立设置）的字段绿字独享自己的缩放；键名恒标准号
        _blk = {}
        try:
            _blk = (((self._layout_draft or {}).get("papers") or {})
                    .get(self._layout_scene_paper_key()) or {})
        except Exception:
            pass
        _base_pt = _label_pt
        _tfs = _blk.get("title_fields")
        _tfs = _tfs if isinstance(_tfs, list) else []
        label_font, label_asc = self._scene_font(_base_pt, False, k, cjk=True)
        drag_field = getattr(self, "_layout_drag_field", None)
        for key, ax, ay, idx in fields:
            fx, fy = ax * k + ox, ay * k + oy
            active = idx == drag_field
            col = "#1a73e8" if active else "#0b8043"
            lf, lasc = label_font, label_asc
            rf = _tfs[idx] if 0 <= idx < len(_tfs) else None
            rv = (rf.get("font") if isinstance(rf, dict) else None)
            if isinstance(rv, (int, float)) and not isinstance(rv, bool) \
                    and 3.0 <= float(rv) <= 20.0:
                lf, lasc = self._scene_font(
                    _base_pt * (float(rv) / _tfv), False, k, cjk=True)
            c.create_text(fx, fy - lasc, anchor="nw",
                          text=key, fill=col, font=lf,
                          tags="layoutov")
        c.create_text(ox + 8, oy + ph * k - 8, anchor="sw",
                      text=tr("布局编辑：拖动块移动 · 拖手柄缩放 · 拖橙点调分割线 · 拖绿字移动标题栏字段 · 数值见设置弹窗"),
                      fill="#5f6368", font=("Microsoft YaHei", 9), tags="layoutov")

    def _open_paper_settings(self):
        """图幅设置弹窗（非模态，原图框+幅面两弹窗合并）：顶部选幅面+外部
        DXF 图框，下方显隐/BOM 面板矩形/分割线/标题栏字段——全部按幅面分套
        存（papers[幅面键]），切换幅面即切换整套设置；下拉幅面与预览联动
        （编辑中切幅面即重画该幅面页面，合并总图固定 a1 忽略覆盖）。
        确定才落 render_settings"""
        dlg = getattr(self, "_layout_dialog", None)
        if dlg is not None and dlg.winfo_exists():
            dlg.deiconify()
            dlg.lift()
            dlg.focus_set()
            return
        dlg = ttkb.Toplevel(self.root)
        self._layout_dialog = dlg
        dlg.title(tr("图幅设置"))
        dlg.transient(self.root)
        dlg.resizable(False, False)
        cur = self._sanitize_layout(self.render_settings.get("layout")) or {}
        self._layout_draft = dict(cur)
        # 存量迁移（列宽自出图设置全局档迁入按幅面分套）：旧全局值种进
        # 全部内置+自定义+已配置幅面块（块内已配的不动），一次迁移后
        # 全局档仅作渲染兜底；不种进未配置块会让该幅面列宽回默认退化
        legacy = {k: self.render_settings.get(k)
                  for k in ("bom_ratios", "cut_ratios")}
        if any(legacy.values()):
            papers = self._layout_draft.setdefault("papers", {})
            keys = set(papers) | set(_PAPER_KEYS) | set(
                str(k).lower() for k in
                (self.render_settings.get("custom_papers") or {}))
            for pk in keys:
                b = papers.setdefault(pk, {})
                for k, v in legacy.items():
                    if v and k not in b:
                        b[k] = list(v)

        def row(parent, expand=False):
            f = ttkb.Frame(parent)
            f.pack(fill=X, expand=expand, pady=3)
            return f

        def default_bom_for(pk):
            pw, ph = _paper_size_mm(pk)
            bom_w = pw * 0.24
            title_h = ph * 0.16
            return (pw - 6.0 - bom_w, 8.0, bom_w - 2.0,
                    ph - 12.0 - title_h - 4.0)

        # --- 幅面块存取（draft.papers[下拉幅面]，缺键=默认） ---
        def block():
            papers = self._layout_draft.setdefault("papers", {})
            return papers.setdefault(_frame_paper_key(), {})

        def ensure_fields_local():
            """字段表种子（规则见 _seed_title_fields：DXF 图框幅面=四
            SPEC，普通图框=七默认+四 SPEC；已有行显隐不动）"""
            self._seed_title_fields(self._layout_draft, _frame_paper_key())

        # --- 幅面 + 外部 DXF 图框（按幅面导入，替代程序默认边框+标题栏） ---
        g1 = ttkb.Labelframe(dlg, text=tr("幅面与外部 DXF 图框"), padding=10)
        g1.pack(fill=X, padx=10, pady=6)
        frame_status = tk.StringVar()
        # 幅面下拉默认跟随出图设置；每个幅面各自一套设置+一张 DXF。
        # 下拉存显示名（内置大写/自定义 500×300），键经 _frame_paper_key 反查
        custom_local = dict(self.render_settings.get("custom_papers") or {})

        def _paper_items():
            """下拉项 [(显示名, 键)]：内置幅面在前、自定义按添加序"""
            items = [(_paper_display(k), k) for k in _PAPER_KEYS]
            items += [(_paper_display(k), str(k).lower())
                      for k in custom_local]
            return items

        _frame_paper = tk.StringVar(value=_paper_display(
            str(self.render_settings.get("paper", "tabloid")).lower()))

        def _frame_paper_key():
            disp = _frame_paper.get()
            for _n, k in _paper_items():
                if _n == disp:
                    return k
            return str(self.render_settings.get("paper", "tabloid")).lower()

        def _frame_paper_set(key):
            """按幅面键回填下拉显示名；未知键回退出图幅面"""
            names = [n for n, k in _paper_items() if k == str(key).lower()]
            _frame_paper.set(names[0] if names else _paper_display(
                str(self.render_settings.get("paper", "tabloid")).lower()))

        def refresh_status_line():
            ents = block().get("frame_entities")
            pk = _frame_paper_key()
            out_pk = str(self.render_settings.get("paper", "tabloid")).lower()
            suffix = "" if pk == out_pk else \
                tr("（出图按幅面 {}）").format(_paper_display(out_pk))
            if ents:
                frame_status.set(tr("幅面 {}：已导入（{} 个实体）")
                                 .format(_paper_display(pk), len(ents)) + suffix)
            else:
                frame_status.set(tr("幅面 {}：未导入（使用默认图框）")
                                 .format(_paper_display(pk)) + suffix)

        def preview_paper():
            """预览跟随下拉幅面：编辑中记覆盖幅面并重画该幅面页面；
            未编辑先记住幅面再进布局编辑（合并图固定 a1，渲染端会忽略）"""
            self._layout_edit_paper = _frame_paper_key()
            if getattr(self, "_layout_edit", False):
                self._rerender_layout_scene()
            else:
                self._enter_layout_edit()

        def sync_paper_ui():
            """下拉幅面变化后整套 UI 跟随该幅面块（各函数定义在后，调用时已就绪）"""
            ensure_fields_local()
            load_show()
            load_fields()
            load_fonts()
            load_divider()
            load_ratios()
            reload_rows()
            refresh_status_line()

        def refresh_frame(paper=None):
            # 出图设置保存幅面后联动：下拉跟上新幅面再整套刷新（编辑中同步重画）
            if paper:
                _frame_paper_set(paper)
                if getattr(self, "_layout_edit", False):
                    preview_paper()
            sync_paper_ui()
            _sync_del_btn()

        # 尾项自定义弹窗用：正常切换时记录当前幅面键（取消时弹回）
        _last_paper_key = {"k": _frame_paper_key()}

        def on_pick_paper(*_a):
            if _frame_paper.get() == _CUSTOM_NEW_LABEL:
                # 尾项：进自定义小窗（取消弹回上一幅面；标签定义在后）
                _handle_custom_pick(_last_paper_key["k"])
                return
            if getattr(self, "_layout_edit", False):
                preview_paper()
            sync_paper_ui()
            _last_paper_key["k"] = _frame_paper_key()
            # 种子字段进当前幅面块（固定默认集，一次性补齐四 SPEC）
            self._seed_title_fields_async(done=reload_rows,
                                          pk=_frame_paper_key())

        def show_frame_preview():
            """导入/清除后让预览立即反映新图框：无预览/锁忙时
            _enter_layout_edit 内部提示，保持现状"""
            preview_paper()

        def import_frame():
            path = filedialog.askopenfilename(
                parent=dlg, title=tr("选择 DXF 图框"),
                filetypes=[("DXF", "*.dxf"), ("All", "*.*")])
            if not path:
                return
            from pcf.dxf_frame import read_frame
            try:
                dlg.config(cursor="watch")
                dlg.update_idletasks()
                ents = read_frame(path)
            except Exception as exc:
                messagebox.showerror(
                    tr("导入 DXF 图框"),
                    tr("解析失败：{}").format(exc), parent=dlg)
                return
            finally:
                dlg.config(cursor="")
            block()["frame_entities"] = ents
            # 换图框不动字段表状态（用户定稿 2026-12-23：显隐归用户自己
            # 管理，无 pos 的可见值流式画页底由用户确认调整）
            reload_rows()
            refresh_status_line()
            show_frame_preview()

        def clear_frame():
            block().pop("frame_entities", None)
            # 回程序默认图框：无字段集时补默认种子（字段表同步刷新，
            # 已有行显隐同样不动）
            ensure_fields_local()
            reload_rows()
            refresh_status_line()
            show_frame_preview()

        prow = ttkb.Frame(g1)
        prow.pack(fill=X)
        ttkb.Label(prow, text=tr("幅面:")).pack(side=LEFT)
        # 下拉尾项「自定义尺寸…」：选中弹宽高小窗添加自定义幅面（原平铺
        # 的尺寸输入+添加按钮收进弹窗）；幅面/删除/状态/导入/清除合并一行
        _CUSTOM_NEW_LABEL = tr("自定义尺寸…")
        cb_paper = ttkb.Combobox(
            prow, textvariable=_frame_paper, width=9, state="readonly",
            values=[n for n, _ in _paper_items()] + [_CUSTOM_NEW_LABEL])
        cb_paper.pack(side=LEFT, padx=(4, 6))
        cb_paper.bind("<<ComboboxSelected>>", on_pick_paper)
        btn_del = ttkb.Button(prow, text=tr("删除幅面"), width=8,
                              command=lambda: del_custom(),
                              bootstyle=(DANGER, OUTLINE))
        btn_del.pack(side=LEFT)
        ttkb.Button(prow, text=tr("导入 DXF..."), width=11,
                    command=import_frame,
                    bootstyle=PRIMARY).pack(side=LEFT, padx=(10, 6))
        ttkb.Button(prow, text=tr("清除"), width=8, command=clear_frame,
                    bootstyle=(SECONDARY, OUTLINE)).pack(side=LEFT, padx=(0, 8))
        ttkb.Label(prow, textvariable=frame_status,
                   bootstyle=SECONDARY).pack(side=LEFT)

        def _refresh_paper_values():
            cb_paper["values"] = [n for n, _ in _paper_items()] + [_CUSTOM_NEW_LABEL]

        def _sync_del_btn(*_a):
            # 内置幅面不可删：删除按钮随当前选中项置灰/解禁
            # （tk 的 state([]) 不会清 disabled，必须显式 !disabled）
            btn_del.state(["!disabled"] if _custom_paper_size(_frame_paper_key())
                          else ["disabled"])

        def _ask_paper_size():
            """自定义幅面小窗：返回 (宽串, 高串) 或 None（取消）"""
            win = ttkb.Toplevel(dlg)
            win.title(tr("自定义幅面 (mm)"))
            win.transient(dlg)
            win.resizable(False, False)
            frm = ttkb.Frame(win, padding=12)
            frm.pack()
            ttkb.Label(frm, text=tr("宽 × 高 (mm):"),
                       bootstyle=PRIMARY).pack()
            ef = ttkb.Frame(frm)
            ef.pack(pady=(6, 2))
            ew, eh = tk.StringVar(), tk.StringVar()
            ew_entry = _numeric_entry(ef, ew, width=7)
            ew_entry.pack(side=LEFT)
            ttkb.Label(ef, text="×").pack(side=LEFT, padx=4)
            _numeric_entry(ef, eh, width=7).pack(side=LEFT)
            ttkb.Label(frm, text=tr("范围 {}–{} mm").format(
                int(_CUSTOM_PAPER_MIN), int(_CUSTOM_PAPER_MAX)),
                bootstyle=SECONDARY).pack()
            box = ttkb.Frame(frm)
            box.pack(pady=(6, 0))
            result = {}

            def ok(_e=None):
                result["wh"] = (ew.get().strip(), eh.get().strip())
                win.destroy()

            def cancel(_e=None):
                win.destroy()

            ttkb.Button(box, text=tr("确定"), width=8, command=ok,
                        bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 6))
            ttkb.Button(box, text=tr("取消"), width=8, command=cancel,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=LEFT)
            win.bind("<Return>", ok)
            win.bind("<Escape>", cancel)
            win.protocol("WM_DELETE_WINDOW", cancel)
            win.grab_set()
            ew_entry.focus_set()
            win.update_idletasks()
            x = dlg.winfo_x() + (dlg.winfo_width() - win.winfo_width()) // 2
            y = dlg.winfo_y() + (dlg.winfo_height() - win.winfo_height()) // 2
            win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
            dlg.wait_window(win)
            return result.get("wh")

        def _handle_custom_pick(prev_key):
            """选中下拉尾项：弹窗收宽高并添加；取消弹回原幅面"""
            wh = _ask_paper_size()
            if wh is None:
                _frame_paper_set(prev_key)
                cb_paper.set(_frame_paper.get())
                return
            try:
                w, h = float(wh[0]), float(wh[1])
            except ValueError:
                w = h = 0.0
            if not (_CUSTOM_PAPER_MIN <= w <= _CUSTOM_PAPER_MAX and
                    _CUSTOM_PAPER_MIN <= h <= _CUSTOM_PAPER_MAX):
                messagebox.showwarning(
                    tr("图幅设置"),
                    tr("宽高需在 {}–{} mm 之间").format(
                        int(_CUSTOM_PAPER_MIN), int(_CUSTOM_PAPER_MAX)),
                    parent=dlg)
                _frame_paper_set(prev_key)
                return
            key = f"custom-{w:g}x{h:g}"
            custom_local[key] = [w, h]
            _refresh_paper_values()
            _frame_paper_set(key)
            on_pick_paper()
            _sync_del_btn()

        def del_custom():
            pk = _frame_paper_key()
            if _custom_paper_size(pk) is None:
                return
            out_pk = str(self.render_settings.get("paper", "tabloid")).lower()
            if pk == out_pk:
                messagebox.showwarning(
                    tr("图幅设置"),
                    tr("该幅面正用于出图设置，请先在出图设置里换幅面"),
                    parent=dlg)
                return
            custom_local.pop(pk, None)
            papers = (self._layout_draft or {}).get("papers")
            if isinstance(papers, dict):
                papers.pop(pk, None)
            _refresh_paper_values()
            _frame_paper_set(out_pk)
            on_pick_paper()
            _sync_del_btn()

        cb_paper.bind("<<ComboboxSelected>>", _sync_del_btn, add="+")

        # --- 主体两栏：左=面板/字体参数，右=标题栏字段 ---
        body = ttkb.Frame(dlg)
        body.pack(fill=BOTH, expand=YES, padx=10, pady=(4, 0))
        left = ttkb.Frame(body)
        left.pack(side=LEFT, fill=BOTH, expand=YES, padx=(0, 8))
        right = ttkb.Frame(body)
        right.pack(side=LEFT, fill=BOTH, expand=YES)

        gmain = ttkb.Labelframe(left, text=tr("面板与字体（按幅面）"),
                                padding=10)
        gmain.pack(fill=BOTH, expand=YES)

        # 显示开关（按幅面）；各行 expand 均分左栏组内高度，消除组底空白
        f = row(gmain, expand=True)
        bom_vis = tk.BooleanVar(value=True)
        cut_vis = tk.BooleanVar(value=True)
        ttkb.Label(f, text=tr("显示开关:"), width=10, anchor=W,
                   bootstyle=PRIMARY).pack(side=LEFT)
        ttkb.Checkbutton(f, text=tr("显示材料表"), variable=bom_vis,
                         bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 12))
        ttkb.Checkbutton(f, text=tr("显示切管表"), variable=cut_vis,
                         bootstyle=PRIMARY).pack(side=LEFT)

        def load_show():
            b = block()
            bom_vis.set(bool(b.get("show_bom", True)))
            cut_vis.set(bool(b.get("show_cut_table", True)))

        def sync_vis(*_a):
            d = self._layout_draft
            if d is None:
                return
            block()["show_bom"] = bool(bom_vis.get())
            block()["show_cut_table"] = bool(cut_vis.get())
        for v in (bom_vis, cut_vis):
            v.trace_add("write", sync_vis)

        # 位置与大小（BOM 面板 + 图面绘图区，按幅面）：各占一行四项；
        # 图面区留空=自动（渲染端按避让算最大自由矩形，自定义经 clamp）
        x_var, y_var = tk.StringVar(), tk.StringVar()
        w_var, h_var = tk.StringVar(), tk.StringVar()
        f = row(gmain, expand=True)
        ttkb.Label(f, text=tr("面板位置:"), width=10, anchor=W,
                   bootstyle=PRIMARY).pack(side=LEFT)
        for label, var in ((tr("X:"), x_var), (tr("Y:"), y_var),
                           (tr("宽:"), w_var), (tr("高:"), h_var)):
            ttkb.Label(f, text=label, bootstyle=PRIMARY).pack(
                side=LEFT, padx=(0, 2))
            _numeric_entry(f, var, width=5,
                           negative=label in (tr("X:"), tr("Y:"))).pack(
                side=LEFT, padx=(0, 6))

        dx_var, dy_var = tk.StringVar(), tk.StringVar()
        dw_var, dh_var = tk.StringVar(), tk.StringVar()
        f = row(gmain, expand=True)
        ttkb.Label(f, text=tr("图面区:"), width=10, anchor=W,
                   bootstyle=PRIMARY).pack(side=LEFT)
        for label, var in ((tr("X:"), dx_var), (tr("Y:"), dy_var),
                           (tr("宽:"), dw_var), (tr("高:"), dh_var)):
            ttkb.Label(f, text=label, bootstyle=PRIMARY).pack(
                side=LEFT, padx=(0, 2))
            _numeric_entry(f, var, width=5,
                           negative=label in (tr("X:"), tr("Y:"))).pack(
                side=LEFT, padx=(0, 6))

        def load_fields():
            r = block().get("bom_panel")
            if r is None:
                r = default_bom_for(_frame_paper_key())
            for var, v in zip((x_var, y_var, w_var, h_var), r or (None,) * 4):
                var.set("" if v is None else f"{float(v):.1f}")
            dr = block().get("draw_region")
            for var, v in zip((dx_var, dy_var, dw_var, dh_var),
                              dr or (None,) * 4):
                var.set("" if v is None else f"{float(v):.1f}")

        def save_fields():
            d = self._layout_draft
            if d is None:
                return
            try:
                vals = [float(x_var.get()), float(y_var.get()),
                        float(w_var.get()), float(h_var.get())]
            except ValueError:
                block().pop("bom_panel", None)
            else:
                if all(math.isfinite(v) for v in vals) \
                        and vals[2] >= 20.0 and vals[3] >= 20.0:
                    block()["bom_panel"] = vals
                else:
                    block().pop("bom_panel", None)
            # 图面绘图区：留空=自动（渲染端避让算默认区）；填值须四项
            # 完整且宽高≥40（渲染端 clamp 下限同口径），非法弹键回自动
            try:
                dvals = [float(dx_var.get()), float(dy_var.get()),
                         float(dw_var.get()), float(dh_var.get())]
            except ValueError:
                block().pop("draw_region", None)
            else:
                if all(math.isfinite(v) for v in dvals) \
                        and dvals[2] >= 40.0 and dvals[3] >= 40.0:
                    block()["draw_region"] = dvals
                else:
                    block().pop("draw_region", None)

        # 分割线（按幅面）；提示文案统一放组底脚注（左栏行内不再拉宽）
        f = row(gmain, expand=True)
        ttkb.Label(f, text=tr("分割线:"), width=10, anchor=W,
                   bootstyle=PRIMARY).pack(side=LEFT)
        div_var = tk.StringVar()
        _numeric_entry(f, div_var, width=6).pack(side=LEFT)

        def load_divider():
            dv = block().get("bom_cut_divider")
            div_var.set("" if dv is None else f"{float(dv):.1f}")

        def save_divider():
            d = self._layout_draft
            if d is None:
                return
            raw = div_var.get().strip()
            if raw:
                try:
                    dv = float(raw)
                except ValueError:
                    dv = None
                if dv is not None and math.isfinite(dv):
                    b = block()
                    bh = b.get("bom_panel",
                               default_bom_for(_frame_paper_key()))[3]
                    b["bom_cut_divider"] = round(
                        min(max(dv, 14.0), bh - 14.0), 2)
                else:
                    block().pop("bom_cut_divider", None)
            else:
                block().pop("bom_cut_divider", None)

        # 字体大小（pt，按幅面）：材料表行高/翻页随字号等比缩放；标题两
        # 档独立（同正文档设计：预填各自默认、存什么是什么）；属性字号无
        # 全局档（定稿固定默认），行级字段各自设 font
        f = row(gmain, expand=True)
        ttkb.Label(f, text=tr("字体大小:"), width=10, anchor=W,
                   bootstyle=PRIMARY).pack(side=LEFT)
        bom_font_var = tk.StringVar()
        bom_title_var, cut_title_var = tk.StringVar(), tk.StringVar()
        ttkb.Label(f, text=tr("材料表"), bootstyle=PRIMARY).pack(
            side=LEFT, padx=(0, 2))
        _numeric_entry(f, bom_font_var, width=5).pack(
            side=LEFT, padx=(0, 6))
        ttkb.Label(f, text=tr("BOM标题"), bootstyle=PRIMARY).pack(
            side=LEFT, padx=(0, 2))
        _numeric_entry(f, bom_title_var, width=5).pack(
            side=LEFT, padx=(0, 6))
        ttkb.Label(f, text=tr("CUT标题"), bootstyle=PRIMARY).pack(
            side=LEFT, padx=(0, 2))
        _numeric_entry(f, cut_title_var, width=5).pack(
            side=LEFT, padx=(0, 6))

        def load_fonts():
            b = block()
            bf = b.get("bom_font")
            bom_font_var.set(f"{float(bf):g}"
                             if isinstance(bf, (int, float)) else "5.5")
            for var, key, dv in ((bom_title_var, "bom_title_font", 7.5),
                                 (cut_title_var, "cut_title_font", 7.0)):
                v = b.get(key)
                var.set(f"{float(v):g}" if isinstance(v, (int, float))
                        and not isinstance(v, bool) else f"{dv:g}")

        def save_fonts():
            d = self._layout_draft
            if d is None:
                return
            for var, key in ((bom_font_var, "bom_font"),
                             (bom_title_var, "bom_title_font"),
                             (cut_title_var, "cut_title_font")):
                raw = var.get().strip()
                try:
                    val = float(raw) if raw else None
                except ValueError:
                    val = None
                if val is not None and math.isfinite(val) \
                        and 3.0 <= val <= 20.0:
                    block()[key] = val
                else:
                    block().pop(key, None)

        # 表格列宽（分区条拖拽，按幅面分套——自出图设置迁入）：材料表 4
        # 列 / 切管表 3 列比例，drag 直接写当前幅面块（draft 取消即丢弃），
        # 重置=块弹键走默认；mm 等效按当前幅面的 BOM 面板宽换算显示
        def _ratio_panel_w_mm():
            b = block()
            bp = b.get("bom_panel")
            if isinstance(bp, (list, tuple)) and len(bp) == 4:
                try:
                    return float(bp[2])
                except (TypeError, ValueError):
                    pass
            return _paper_size_mm(_frame_paper_key())[0] * 0.24 - 2.0

        def _default_ratios(n_cols):
            w = _ratio_panel_w_mm()
            widths = ([9.0, w - 31.0, 13.0, 9.0] if n_cols == 4
                      else [9.0, w - 31.0, 22.0])
            return [x / w for x in widths]

        def _make_ratio_bar(parent, title, labels, n_cols, key):
            f = row(parent, expand=True)
            # 空标题画同宽空白占位：第二行分区条与首行对齐且无孤立冒号
            ttkb.Label(f, text=(title + ":") if title else "",
                       width=10, anchor=W,
                       bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 4))
            st = {"ratios": None, "drag": None}
            cw, ch = 300, 34

            def cur_ratios():
                return st["ratios"] or _default_ratios(n_cols)

            def cuts(rs):
                xs, acc = [0.0], 0.0
                for r in rs[:-1]:
                    acc += r
                    xs.append(acc * cw)
                return xs + [float(cw)]

            cv = tk.Canvas(f, width=cw, height=ch, highlightthickness=1,
                           highlightbackground="#aaaaaa")
            cv.pack(side=LEFT)

            def redraw():
                cv.delete("all")
                rs = cur_ratios()
                xs = cuts(rs)
                for i, (x0, x1) in enumerate(zip(xs, xs[1:])):
                    cv.create_rectangle(x0, 0, x1, ch,
                                        fill=("#e6f2fb" if i % 2 == 0 else "#d3e3f2"),
                                        outline="#8899aa")
                    cx = (x0 + x1) / 2
                    cv.create_text(cx, 12, text=labels[i],
                                   font=("Microsoft YaHei", 7))
                    cv.create_text(cx, 24,
                                   text=f"{rs[i] * _ratio_panel_w_mm():.1f}mm",
                                   font=("Microsoft YaHei", 7), fill="#555555")
                for gx in xs[1:-1]:
                    cv.create_rectangle(gx - 2, ch * 0.35, gx + 2, ch * 0.65,
                                        fill="#f0f0f0", outline="#666666")

            def hit(ex):
                for i, gx in enumerate(cuts(cur_ratios())[1:-1], 1):
                    if abs(ex - gx) <= 5:
                        return i
                return None

            def press(e):
                st["drag"] = hit(e.x)

            def drag(e):
                i = st["drag"]
                if i is None:
                    return
                rs = list(cur_ratios())
                frac = min(max(e.x / cw, 0.0), 1.0)
                # 左列左缘=前一分隔条位（用户 2026-12-24「一拉就变最小」：
                # 旧代码 left 取 sum(rs[:i]) 是分隔条自身位置=左列右缘，
                # rs[i-1]=frac−left 算成拖动位移——抓条微拖即列宽≈0 被钳
                # 到 rmin 最小值；正确宽度=frac−左列左缘）
                prev = sum(rs[:i - 1])
                right = sum(rs[:i + 1])
                rmin = 4.0 / _ratio_panel_w_mm()
                frac = min(max(frac, prev + rmin), right - rmin)
                if frac - prev <= 0 or right - frac <= 0:
                    return
                rs[i - 1], rs[i] = frac - prev, right - frac
                total = sum(rs)
                block()[key] = [round(r / total, 6) for r in rs]
                st["ratios"] = rs
                redraw()

            def hover(e):
                if st["drag"] is None:
                    cv.configure(cursor="sb_h_double_arrow" if hit(e.x) else "")

            def reset():
                st["ratios"] = None
                block().pop(key, None)
                redraw()

            cv.bind("<Button-1>", press)
            cv.bind("<B1-Motion>", drag)
            cv.bind("<ButtonRelease-1>",
                    lambda e: (st.__setitem__("drag", None), hover(e)))
            cv.bind("<Motion>", hover)
            ttkb.Button(f, text=tr("重置"), width=4,
                        bootstyle=(SECONDARY, OUTLINE),
                        command=reset).pack(side=LEFT, padx=4)
            st["redraw"] = redraw
            redraw()
            return st

        _ratio_st_bom = _make_ratio_bar(
            gmain, tr("表格列宽"), ["PC", tr("描述"), "NPS", tr("数量")],
            4, "bom_ratios")
        _ratio_st_cut = _make_ratio_bar(
            gmain, tr(""), ["CUT", "NPS", tr("长度")], 3, "cut_ratios")

        def load_ratios():
            """切幅面/拖拽同步：分区条重读当前幅面块（未配置=默认显示）"""
            for st, key in ((_ratio_st_bom, "bom_ratios"),
                            (_ratio_st_cut, "cut_ratios")):
                v = block().get(key)
                st["ratios"] = list(v) if isinstance(v, list) and v else None
                st["redraw"]()

        def load_nums():
            """拖拽同步钩子：数值框（矩形+分割线）按当前幅面块回填"""
            load_fields()
            load_divider()
            load_fonts()
            load_ratios()
        self._layout_dialog_load = load_nums

        # --- 编辑模式开关（底部操作栏；拖橙点/数值框都写当前下拉幅面的块） ---
        def apply_changes():
            save_fields()
            save_divider()
            save_fonts()
            if getattr(self, "_layout_edit", False):
                self._rerender_layout_scene()

        editing = tk.BooleanVar(value=False)

        def toggle_edit():
            if not editing.get():
                save_fields()
                save_divider()
                save_fonts()
                self._layout_edit_paper = _frame_paper_key()
                if self._enter_layout_edit():
                    editing.set(True)
                    btn_edit.configure(text=tr("退出拖动调整"))
            else:
                self._exit_layout_edit()
                editing.set(False)
                btn_edit.configure(text=tr("在预览中拖动调整"))

        # --- 标题栏字段（活动字段：可显隐/自填值/拖位，逐字段控制；按幅面） ---
        g5 = ttkb.Labelframe(right, text=tr("标题栏字段"), padding=10)
        g5.pack(fill=BOTH, expand=YES)
        tree = ttkb.Treeview(g5, columns=("k", "v", "s", "p", "f"),
                             show="headings",
                             height=7)
        tree.heading("k", text=tr("键"))
        tree.heading("v", text=tr("值"))
        tree.heading("s", text=tr("显示"))
        tree.heading("p", text=tr("位置"))
        tree.heading("f", text=tr("字号"))
        tree.column("k", width=110)
        tree.column("v", width=104)
        tree.column("s", width=34, anchor=CENTER)
        tree.column("p", width=76)
        tree.column("f", width=40, anchor=CENTER)
        tree.pack(fill=X, expand=YES)

        def _fields():
            return block().setdefault("title_fields", [])

        def reload_rows():
            tree.delete(*tree.get_children())
            for i, fd in enumerate(_fields()):
                val = str(fd.get("value") or "")
                vis = "✓" if fd.get("visible", True) else "—"
                pos = fd.get("pos")
                ptxt = (f"{float(pos[0]):.0f},{float(pos[1]):.0f}"
                        if isinstance(pos, (list, tuple)) and len(pos) == 2
                        else tr("默认"))
                fv = fd.get("font")
                ftxt = (f"{float(fv):g}" if isinstance(fv, (int, float))
                        and not isinstance(fv, bool) else tr("默认"))
                tree.insert("", "end", iid=str(i),
                            values=(fd.get("key", ""),
                                    val if val else tr("（自动）"),
                                    vis, ptxt, ftxt))

        def rerender_if_editing():
            if getattr(self, "_layout_edit", False):
                self._rerender_layout_scene()

        def _sel_field():
            item = tree.focus()
            if not item:
                return None
            i = int(item)
            return i if 0 <= i < len(_fields()) else None

        def _apply_field_font(fd, raw):
            """字号输入清洗：空/非法=删行级字号（回退默认 8.0），3-20pt 存行"""
            try:
                fv = float(str(raw).strip())
            except (TypeError, ValueError):
                fv = None
            if fv is not None and math.isfinite(fv) and 3.0 <= fv <= 20.0:
                fd["font"] = fv
            else:
                fd.pop("font", None)

        def _ask_key_value(title, key="", value="", font=""):
            """键+值+字号单窗编辑（模态，居中于父窗）；确定返 (键, 值,
            字号串)，取消返 None。字号留空=默认 8.0（无属性全局字号档）"""
            win = ttkb.Toplevel(dlg)
            win.title(title)
            win.resizable(False, False)
            win.transient(dlg)
            f = ttkb.Frame(win, padding=14)
            f.pack()
            ttkb.Label(f, text=tr("键")).grid(row=0, column=0, sticky=W, pady=3)
            # 键名可编辑下拉：列出常驻七默认+四 SPEC 直接选（重复键可再
            # 选——同键多行各自独立生效），也可自由输入 PCF 自定义键
            ek = ttkb.Combobox(
                f, width=30,
                values=list(self._DEFAULT_TITLE_FIELDS)
                + list(self._SPEC_TITLE_FIELDS))
            ek.grid(row=0, column=1, sticky=EW, pady=3, padx=(8, 0))
            ek.set(key)
            ttkb.Label(f, text=tr("值")).grid(row=1, column=0, sticky=W, pady=3)
            ev = ttkb.Entry(f, width=30)
            ev.grid(row=1, column=1, sticky=EW, pady=3, padx=(8, 0))
            ev.insert(0, value)
            ttkb.Label(f, text=tr("字号(pt)")).grid(row=2, column=0,
                                                    sticky=W, pady=3)
            ef_var = tk.StringVar(value=font)
            ef = _numeric_entry(f, ef_var, width=30)
            ef.grid(row=2, column=1, sticky=EW, pady=3, padx=(8, 0))
            ttkb.Label(f, text=tr("键名可下拉选常驻/默认键（可重复添加），"
                                  "或输入自定义键；值留空=自动取 PCF "
                                  "同名字段或固定字段口径；字号留空="
                                  "默认 8.0（每属性独立设置）"),
                       bootstyle=SECONDARY, wraplength=235,
                       justify=LEFT).grid(
                row=3, column=0, columnspan=2, sticky=W, pady=(5, 0))
            box = ttkb.Frame(f)
            box.grid(row=4, column=0, columnspan=2, sticky=E, pady=(12, 0))
            result = {}

            def ok(_e=None):
                result["kv"] = (ek.get().strip(), ev.get().strip(),
                                ef.get().strip())
                win.destroy()

            def cancel(_e=None):
                win.destroy()

            ttkb.Button(box, text=tr("确定"), width=8, command=ok,
                        bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 6))
            ttkb.Button(box, text=tr("取消"), width=8, command=cancel,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=LEFT)
            win.bind("<Return>", ok)
            win.bind("<Escape>", cancel)
            win.protocol("WM_DELETE_WINDOW", cancel)
            win.grab_set()
            ek.focus_set()
            win.update_idletasks()
            x = dlg.winfo_x() + (dlg.winfo_width() - win.winfo_width()) // 2
            y = dlg.winfo_y() + (dlg.winfo_height() - win.winfo_height()) // 2
            win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
            dlg.wait_window(win)
            return result.get("kv")

        def add_field():
            kv = _ask_key_value(tr("添加字段"))
            if kv is None or not kv[0]:
                return
            row = {"key": kv[0], "value": kv[1], "visible": True,
                   "pos": None}
            _apply_field_font(row, kv[2])
            _fields().append(row)
            reload_rows()
            rerender_if_editing()

        def edit_field():
            i = _sel_field()
            if i is None:
                return
            fd = _fields()[i]
            kv = _ask_key_value(
                tr("修改字段"), key=str(fd.get("key") or ""),
                value=str(fd.get("value") or ""),
                font=(f"{float(fd['font']):g}"
                      if isinstance(fd.get("font"), (int, float))
                      and not isinstance(fd.get("font"), bool) else ""))
            if kv is None:
                return
            kx, vx, fx = kv
            if kx:
                fd["key"] = kx
                fd["value"] = vx
                _apply_field_font(fd, fx)
            else:
                _fields().pop(i)     # 清空键 = 删除该字段
            reload_rows()
            rerender_if_editing()

        def del_field():
            i = _sel_field()
            if i is None:
                return
            _fields().pop(i)
            reload_rows()
            rerender_if_editing()

        def toggle_field():
            i = _sel_field()
            if i is None:
                return
            fd = _fields()[i]
            fd["visible"] = not fd.get("visible", True)
            reload_rows()
            rerender_if_editing()

        def clear_field_pos():
            i = _sel_field()
            if i is None:
                return
            _fields()[i]["pos"] = None
            reload_rows()
            rerender_if_editing()

        btnf = ttkb.Frame(g5)
        btnf.pack(fill=X, pady=(6, 0))
        for i, (txt, cmd, style) in enumerate((
                (tr("添加"), add_field, PRIMARY),
                (tr("修改"), edit_field, (SECONDARY, OUTLINE)),
                (tr("删除"), del_field, (SECONDARY, OUTLINE)),
                (tr("切换显示"), toggle_field, (SECONDARY, OUTLINE)),
                (tr("清除位置"), clear_field_pos, (SECONDARY, OUTLINE)))):
            ttkb.Button(btnf, text=txt, width=9, command=cmd,
                        bootstyle=style).grid(row=i // 3, column=i % 3,
                                              sticky=EW, padx=(0, 4), pady=2)
        for c in range(3):
            btnf.columnconfigure(c, weight=1)
        self._layout_dialog_reload_fields = reload_rows

        self._layout_dialog_refresh_frame = refresh_frame
        sync_paper_ui()
        _sync_del_btn()
        # 种子字段进当前幅面块（固定默认集，一次性补齐四 SPEC）
        self._seed_title_fields_async(done=reload_rows, pk=_frame_paper_key())

        def on_ok():
            save_fields()
            save_divider()
            save_fonts()
            d = dict(self._layout_draft or {})
            # 自定义幅面表先落内存（取消即丢弃，不写回出图设置）：幅面块清理
            # 要按新表判断自定义键是否仍登记
            if custom_local:
                self.render_settings["custom_papers"] = dict(custom_local)
            else:
                self.render_settings.pop("custom_papers", None)
            clean = self._prune_orphan_papers(self._sanitize_layout(d))
            self.render_settings["layout"] = clean
            self._persist_settings()
            self._exit_layout_edit()
            dlg.destroy()
            self._layout_dialog = None
            self._layout_dialog_load = None
            self._layout_dialog_reload_fields = None
            self._layout_dialog_refresh_frame = None
            self._layout_draft = None
            self._rerender_preview()
            self.status_var.set(
                tr("图幅设置已保存") if clean else tr("图框布局已是默认"))

        def on_cancel():
            self._exit_layout_edit()
            self._layout_draft = None
            self._layout_dialog_load = None
            self._layout_dialog_reload_fields = None
            self._layout_dialog_refresh_frame = None
            dlg.destroy()
            self._layout_dialog = None

        btns = ttkb.Frame(dlg)
        btns.pack(fill=X, padx=10, pady=(10, 12))
        # 不定死按钮宽度：中文按 ~2 单位/字顶满定宽时，字体度量稍变即截断
        btn_edit = ttkb.Button(btns, text=tr("在预览中拖动调整"),
                               command=toggle_edit, bootstyle=INFO)
        btn_edit.pack(side=LEFT)
        ttkb.Button(btns, text=tr("应用到预览"), command=apply_changes,
                    bootstyle=(SECONDARY, OUTLINE)).pack(side=LEFT, padx=(8, 0))
        ttkb.Button(btns, text=tr("确定"), command=on_ok,
                    bootstyle=SUCCESS).pack(side=RIGHT, padx=4)
        ttkb.Button(btns, text=tr("取消"), command=on_cancel,
                    bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT)
        dlg.protocol("WM_DELETE_WINDOW", on_cancel)

    def _update_render_summary(self):
        """绘图面板上的当前出图设置摘要"""
        s = self.render_settings
        nts = tr("按比例") if s["to_scale"] else f"NTS {s['nts_min']:g}-{s['nts_max']:g}mm"
        spool = s["spool"] or "-"
        enc_label = next((tr(lb) for lb, v in self.encoding_options
                          if v == s.get("encoding", "auto")),
                         tr("自动（UTF-8 优先）"))
        self.render_summary.configure(
            text=tr("{north}/{quadrant} · {paper} · {nts} · 斜倾{skew:g}° · "
                    "分段:{spool} · 编码:{enc}").format(
                        north=s["north"], quadrant=s["quadrant"],
                        paper=_paper_display(s["paper"]),
                        nts=nts, skew=s["skew"], spool=spool,
                        enc=re.split(r"（| \(", enc_label)[0]))

    def _open_render_settings(self):
        """出图设置弹窗：全部渲染参数集中于此"""
        dlg = ttkb.Toplevel(self.root)
        dlg.title(tr("出图设置"))
        dlg.transient(self.root)
        dlg.resizable(False, False)
        dlg.grab_set()
        s = dict(self.render_settings)

        def row(parent):
            f = ttkb.Frame(parent)
            f.pack(fill=X, pady=3)
            return f

        # --- 视角与图纸 ---
        g1 = ttkb.Labelframe(dlg, text=tr("视角与图纸"), padding=10)
        g1.pack(fill=X, padx=10, pady=6)
        f = row(g1)
        ttkb.Label(f, text=tr("北向轴:"), bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 2))
        north_var = tk.StringVar(value=s["north"])
        ttkb.Combobox(f, state="readonly", width=12, values=["Y", "X", "Y-decreasing", "X-decreasing"],
                      textvariable=north_var, bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 12))
        ttkb.Label(f, text=tr("象限:"), bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 2))
        quadrant_var = tk.StringVar(value=s["quadrant"])
        ttkb.Combobox(f, state="readonly", width=5, values=["NE", "NW", "SW", "SE"],
                      textvariable=quadrant_var, bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 12))
        ttkb.Label(f, text=tr("图纸:"), bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 2))
        # 下拉存显示名（内置大写/自定义 500×300），确定时反查幅面键。
        # A1 是合并总图专用幅面，不进单管出图下拉（同旧版白名单）
        out_items = [(_paper_display(k), k)
                     for k in _PAPER_KEYS if k != "a1"]
        out_items += [(_paper_display(str(k).lower()), str(k).lower())
                      for k in (self.render_settings.get("custom_papers") or {})]
        paper_var = tk.StringVar(value=_paper_display(s["paper"]))
        paper_cb = ttkb.Combobox(f, state="readonly", width=11,
                                 values=[n for n, _ in out_items],
                                 textvariable=paper_var, bootstyle=PRIMARY)
        paper_cb.pack(side=LEFT)
        # 编码不进弹窗：菜单「文件▸编码」是唯一编码源（enc_var trace 同步
        # render_settings），此处不再重复放置下拉

        # --- 非比例伸缩 ---
        g2 = ttkb.Labelframe(dlg, text=tr("非比例伸缩 (NOT TO SCALE)"), padding=10)
        g2.pack(fill=X, padx=10, pady=6)
        f = row(g2)
        to_scale_var = tk.BooleanVar(value=s["to_scale"])
        ttkb.Checkbutton(f, text=tr("按真实比例出图（关闭 NTS）"), variable=to_scale_var,
                         bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 12))
        f = row(g2)
        ttkb.Label(f, text=tr("最短管段(mm):"), bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 2))
        nts_min_var = tk.StringVar(value=str(s["nts_min"]))
        _numeric_entry(f, nts_min_var, width=6).pack(side=LEFT, padx=(0, 12))
        ttkb.Label(f, text=tr("最长管段(mm):"), bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 2))
        nts_max_var = tk.StringVar(value=str(s["nts_max"]))
        _numeric_entry(f, nts_max_var, width=6).pack(side=LEFT, padx=(0, 12))
        ttkb.Label(f, text=tr("斜管倾斜(°):"), bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 2))
        skew_var = tk.StringVar(value=str(s["skew"]))
        _numeric_entry(f, skew_var, width=6, negative=True).pack(side=LEFT)

        # --- 分段与焊缝 ---
        g3 = ttkb.Labelframe(dlg, text=tr("分段与焊缝"), padding=10)
        g3.pack(fill=X, padx=10, pady=6)
        f = row(g3)
        ttkb.Label(f, text=tr("分段属性(如SPOOL-IDENTIFIER):"), bootstyle=PRIMARY).pack(side=LEFT, padx=(0, 2))
        spool_var = tk.StringVar(value=s["spool"])
        ttkb.Entry(f, textvariable=spool_var, width=20).pack(side=LEFT, padx=(0, 12))
        ffw_var = tk.BooleanVar(value=s["ffw"])
        ttkb.Checkbutton(f, text=tr("检测现场调整焊"), variable=ffw_var,
                         bootstyle=PRIMARY).pack(side=LEFT)

        # --- 表格列宽（分区条拖拽分配，同硬盘分区交互） ---
        def on_ok():
            try:
                old_quadrant = self.render_settings.get("quadrant")
                s["north"] = north_var.get()
                s["quadrant"] = quadrant_var.get()
                s["paper"] = next((k for n, k in out_items
                                   if n == paper_var.get()), "tabloid")
                s["to_scale"] = bool(to_scale_var.get())
                s["nts_min"] = float(nts_min_var.get() or 8.0)
                s["nts_max"] = float(nts_max_var.get() or 70.0)
                s["skew"] = float(skew_var.get() or 10.0)
                s["spool"] = spool_var.get().strip()
                s["ffw"] = bool(ffw_var.get())
            except ValueError:
                messagebox.showwarning(tr("出图设置"), tr("数值参数必须是数字"), parent=dlg)
                return
            self.render_settings.update(s)
            # 象限在设置里显式改过：清预览临时覆盖，出图与预览回到同一起点
            if s["quadrant"] != old_quadrant:
                self._preview_quadrant = None
            self._update_render_summary()
            self._persist_settings()
            # 幅面可能变化：图幅设置弹窗开着就同步下拉与 DXF 图框状态行
            refresh_frame = getattr(self, "_layout_dialog_refresh_frame", None)
            if refresh_frame is not None:
                refresh_frame(s["paper"])
            dlg.destroy()

        btns = ttkb.Frame(dlg)
        btns.pack(fill=X, padx=10, pady=(2, 10))
        ttkb.Button(btns, text=tr("确定"), command=on_ok, bootstyle=SUCCESS).pack(side=RIGHT, padx=4)
        ttkb.Button(btns, text=tr("取消"), command=dlg.destroy, bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT)
        dlg.wait_window()

    # ------------------------------------------------------------------
    # 建模（阶段1）：SQLite 材料库+等级、链式/分支放置、反向生成 PCF
    # ------------------------------------------------------------------

    def _lib_names(self, kind):
        """清单里的库名列表（kind: 'components'/'specs'）。"""
        from pcf.editor import list_component_libs, list_spec_libs
        pairs = list_component_libs() if kind == "components" \
            else list_spec_libs()
        return [n for n, _f in pairs]

    def _current_lib_name(self, kind):
        """settings 记忆的当前库名（失效回退清单第一项；空清单=''）。"""
        names = self._lib_names(kind)
        cur = self._settings.get("comp_lib" if kind == "components"
                                 else "spec_lib")
        return cur if cur in names else (names[0] if names else "")

    def _select_lib_name(self, kind, name):
        key = "comp_lib" if kind == "components" else "spec_lib"
        if name and self._settings.get(key) != name:
            self._settings[key] = name
            self._persist_settings()

    def _ensure_default_libs(self):
        """全新安装（清单空）自动建「默认」库，旧单库数据不丢（首次读
        清单时已把 components.db/specs.db 注册为默认）。"""
        from pcf.editor import DEFAULT_LIB_NAME, create_component_lib, \
            create_spec_lib
        if not self._lib_names("components"):
            create_component_lib(DEFAULT_LIB_NAME, "MM")
        if not self._lib_names("specs"):
            create_spec_lib(DEFAULT_LIB_NAME)

    def _open_material_library(self):
        """元件库管理弹窗：多库切换/新建（单位锁定）/删除；管径表、尺寸
        套（同型号多套）、管径尺寸行；从 PCF 导入实测尺寸（单位不符
        跳过）；口径必须取自管径表"""
        from pcf.editor import (CATEGORIES, ComponentsLibrary, SpecsLibrary,
                                bore_label, bore_value,
                                component_lib_path, create_component_lib,
                                list_component_libs, list_spec_libs,
                                remove_component_lib, spec_lib_path)
        from pcf.units import bore_unit_family
        dlg = getattr(self, "_material_dialog", None)
        if dlg is not None and dlg.winfo_exists():
            dlg.deiconify()
            dlg.lift()
            dlg.focus_set()
            return
        self._ensure_default_libs()
        clib_name = self._current_lib_name("components")
        lib = ComponentsLibrary(component_lib_path(clib_name),
                                name=clib_name)
        try:
            lib.load()
        except Exception as exc:
            messagebox.showerror(tr("元件库"), str(exc), parent=self.root)
            return
        dlg = ttkb.Toplevel(self.root)
        self._material_dialog = dlg
        dlg.transient(self.root)
        dlg.geometry("1320x560")

        # --- 库行：元件库（新建锁单位/删除）+ 等级库（导入自动建等级目标）
        libf = ttkb.Frame(dlg)
        libf.pack(fill=X, padx=10, pady=(8, 0))
        clib_var = tk.StringVar(value=clib_name)
        slib_var = tk.StringVar(value=self._current_lib_name("specs"))
        UNIT_TEXTS = {"MM": tr("公制 DN(mm)"), "INCH": tr("英制(英寸)")}

        def set_title():
            dlg.title(tr("元件库") + f"  [{lib.lib_name}·"
                      f"{UNIT_TEXTS.get(lib.unit, lib.unit)}]")

        def refresh_lib_names():
            clib_combo.config(values=self._lib_names("components"))
            slib_combo.config(values=self._lib_names("specs"))

        def on_clib(*_a):
            name = clib_var.get()
            if not name:
                return
            self._select_lib_name("components", name)
            nonlocal lib
            lib = ComponentsLibrary(component_lib_path(name), name=name)
            try:
                lib.load()
            except Exception as exc:
                messagebox.showerror(tr("元件库"), str(exc), parent=dlg)
                return
            set_title()
            refresh()

        def on_slib(*_a):
            self._select_lib_name("specs", slib_var.get())

        ttkb.Label(libf, text=tr("元件库")).pack(side=LEFT)
        clib_combo = ttkb.Combobox(libf, textvariable=clib_var,
                                   state="readonly", width=16)
        clib_combo.pack(side=LEFT, padx=(4, 2))
        ttkb.Button(libf, text=tr("新建库..."),
                    command=lambda: new_lib_dialog()).pack(side=LEFT, padx=2)
        ttkb.Button(libf, text=tr("删除库"), command=lambda: del_lib(),
                    bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)
        ttkb.Label(libf, text=tr("等级库")).pack(side=LEFT, padx=(16, 0))
        slib_combo = ttkb.Combobox(libf, textvariable=slib_var,
                                   state="readonly", width=16)
        slib_combo.pack(side=LEFT, padx=(4, 0))
        ttkb.Label(libf, text=tr("（导入自动建等级写入此库）"),
                   bootstyle=SECONDARY).pack(side=LEFT, padx=4)
        clib_var.trace_add("write", on_clib)
        slib_var.trace_add("write", on_slib)

        def new_lib_dialog():
            w = ttkb.Toplevel(dlg)
            w.title(tr("新建元件库"))
            w.transient(dlg)
            w.grab_set()
            w.resizable(False, False)
            name_var = tk.StringVar()
            unit_var = tk.StringVar(value=UNIT_TEXTS["MM"])
            f = ttkb.Frame(w)
            f.pack(fill=BOTH, expand=True, padx=14, pady=(12, 4))

            def row(i, label, widget):
                ttkb.Label(f, text=label).grid(row=i, column=0, sticky=W,
                                               pady=3, padx=(0, 8))
                widget.grid(row=i, column=1, sticky=EW, pady=3)
            row(0, tr("库名称"), ttkb.Entry(f, textvariable=name_var,
                                            width=24))
            row(1, tr("管径单位"), ttkb.Combobox(
                f, textvariable=unit_var, state="readonly", width=14,
                values=list(UNIT_TEXTS.values())))
            ttkb.Label(f, text=tr("单位建库后锁定：同数值 50 公制=DN50mm"
                                  "、英制=50\""),
                       bootstyle=SECONDARY).grid(row=2, column=0,
                                                 columnspan=2, sticky=W,
                                                 pady=(6, 0))
            f.columnconfigure(1, weight=1)

            def on_ok():
                name = name_var.get().strip()
                unit = next((k for k, v in UNIT_TEXTS.items()
                             if v == unit_var.get()), "MM")
                try:
                    create_component_lib(name, unit)
                except ValueError as exc:
                    messagebox.showwarning(tr("新建元件库"), str(exc),
                                           parent=w)
                    return
                refresh_lib_names()
                clib_var.set(name)      # 触发 on_clib 切换
                w.destroy()
            btns2 = ttkb.Frame(w)
            btns2.pack(fill=X, padx=14, pady=(2, 12))
            ttkb.Button(btns2, text=tr("确定"), command=on_ok,
                        bootstyle=SUCCESS).pack(side=RIGHT, padx=4)
            ttkb.Button(btns2, text=tr("取消"), command=w.destroy,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT)

        def del_lib():
            names = self._lib_names("components")
            if len(names) <= 1:
                messagebox.showinfo(tr("删除库"),
                                    tr("至少保留一个元件库"), parent=dlg)
                return
            name = clib_var.get()
            if name and messagebox.askyesno(
                    tr("删除库"),
                    tr("删除元件库 {n}（含全部尺寸）？绑定该库的等级库"
                       "将无法取料——重建同名元件库即恢复。").format(n=name),
                    parent=dlg):
                try:
                    remove_component_lib(name)
                except (ValueError, OSError) as exc:
                    messagebox.showwarning(tr("删除库"), str(exc),
                                           parent=dlg)
                    return
                refresh_lib_names()
                clib_var.set(self._current_lib_name("components"))

        body = ttkb.Frame(dlg)
        body.pack(fill=BOTH, expand=True, padx=10, pady=(8, 0))
        # 过滤行：类型×压力等级分开预览；选中的等级即「当前压力等级」，
        # 新增尺寸自动预填（不用再选）。不设「全部」视角（2026-12-30
        # 定稿「去掉全部类型/全部等级 不需要看全部」）——类型恒选中、
        # 等级 tab 只出该类型的等级
        UNASSIGNED = tr("（未分配）")
        cat_filter_var = tk.StringVar(value=CATEGORIES[0])
        rating_filter_var = tk.StringVar()
        filt = ttkb.Frame(dlg)
        filt.pack(fill=X, padx=10, pady=(8, 0))
        ttkb.Label(filt, text=tr("类型")).pack(side=LEFT)
        cat_filter_combo = ttkb.Combobox(
            filt, textvariable=cat_filter_var, state="readonly", width=18,
            values=list(CATEGORIES))
        cat_filter_combo.pack(side=LEFT, padx=(4, 12))
        # 压力等级 tab 标签翻页：选完类型后按等级翻页，新增直接落到
        # 当前页的等级（不用再填）
        def rating_pages():
            """等级翻页序列（恒按当前类型过滤）：该类型实际用到的等级
            +未分配页（有未分配件才显示）。"""
            cat = cat_filter_var.get()
            seen: list[str] = []
            has_unassigned = False
            for m in lib.items:
                if m.category != cat:
                    continue
                if m.rating:
                    if m.rating not in seen:
                        seen.append(m.rating)
                else:
                    has_unassigned = True
            return seen + ([UNASSIGNED] if has_unassigned else [])

        rating_nb = ttkb.Notebook(filt)
        rating_nb.pack(side=LEFT, padx=(4, 0))
        nb_busy = {"v": False}

        def add_rating_dialog():
            name = simpledialog.askstring(
                tr("新增压力等级"), tr("等级名称（如 CL150 / PN16）"),
                parent=dlg)
            if not name:
                return
            try:
                norm = lib.add_rating(name)
            except ValueError as exc:
                messagebox.showwarning(tr("新增压力等级"), str(exc),
                                       parent=dlg)
                return
            rating_filter_var.set(norm)   # 建完直接翻到该等级页

        ttkb.Button(filt, text="+", width=3, bootstyle=SECONDARY,
                    command=add_rating_dialog).pack(side=LEFT, padx=(6, 0))

        def on_tab_changed(_e=None):
            # TabChanged 事件由 ttk 异步排队发出：busy 复位后才到。
            # 同值短路（set 同值也会触发 trace → refresh → 死循环）
            if nb_busy["v"]:
                return
            txt = rating_nb.tab(rating_nb.select(), "text")
            if txt != rating_filter_var.get():
                rating_filter_var.set(txt)

        rating_nb.bind("<<NotebookTabChanged>>", on_tab_changed)
        cat_filter_var.trace_add("write", lambda *_a: refresh())
        rating_filter_var.trace_add("write", lambda *_a: refresh())
        # 尺寸套列不显示（定稿 2026-12-27：套=等级名、一个元件可对应
        # 多个等级，元件层面显示等级名无意义；分组由压力等级 tab 承担）
        cols = ("category", "code", "bore", "bore2", "rating", "thk",
                "rad", "m", "ecc", "weight")
        tree = ttkb.Treeview(body, columns=cols, show="headings")
        for cid, (text, w, anchor) in zip(cols, (
                (tr("类别"), 120, W), (tr("料号"), 120, W),
                (tr("主径"), 50, E),
                (tr("副径"), 50, E), (tr("压力等级"), 70, CENTER),
                (tr("占距"), 50, E), (tr("弯径"), 50, E),
                (tr("支距M"), 50, E), (tr("落差"), 46, E),
                (tr("重量kg"), 60, E))):
            tree.heading(cid, text=text)
            tree.column(cid, width=w, anchor=anchor, stretch=False)
        vsb = ttkb.Scrollbar(body, orient=VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side=RIGHT, fill=Y)
        tree.pack(side=LEFT, fill=BOTH, expand=True)

        def refresh_filters():
            """等级 tab 序列跟类型联动；当前选中失效回第一页。

            tab 序列未变则只校正选中页（每次 refresh 全量重建会不断
            排队 TabChanged 事件，靠 on_tab_changed 同值短路收敛）。
            空库/该类型无尺寸行时 vals=[]——Notebook 零 tab 下 select()
            返回空串，tab("") 会越界，须先判有 tab 再校正。"""
            vals = rating_pages()
            cur = rating_filter_var.get()
            if cur not in vals:
                cur = vals[0] if vals else UNASSIGNED
            tabs_txt = [rating_nb.tab(t, "text")
                        for t in rating_nb.tabs()]
            if tabs_txt == vals:
                sel = rating_nb.select()
                if sel and rating_nb.tab(sel, "text") != cur:
                    for t in rating_nb.tabs():
                        if rating_nb.tab(t, "text") == cur:
                            nb_busy["v"] = True
                            try:
                                rating_nb.select(t)
                            finally:
                                nb_busy["v"] = False
                if rating_filter_var.get() != cur:
                    # 零 tab/选中已是目标页时没有 TabChanged 可依，直写
                    # 同步（trace→refresh 二跳后 var==cur 不再写，收敛）
                    rating_filter_var.set(cur)
                return
            nb_busy["v"] = True
            try:
                for t in rating_nb.tabs():
                    rating_nb.forget(t)
                for v in vals:
                    rating_nb.add(ttkb.Frame(rating_nb), text=v)
                for t in rating_nb.tabs():
                    if rating_nb.tab(t, "text") == cur:
                        rating_nb.select(t)
            finally:
                nb_busy["v"] = False
            if rating_filter_var.get() != cur:
                rating_filter_var.set(cur)

        def refresh():
            refresh_filters()
            cat = cat_filter_var.get()
            rt = rating_filter_var.get()
            tree.delete(*tree.get_children())
            for i, mi in enumerate(lib.items):
                # iid=items 原始索引（过滤后仍与 sel_item 对齐）
                if cat and mi.category != cat:
                    continue
                if rt == UNASSIGNED and mi.rating:
                    continue
                if rt and rt != UNASSIGNED and mi.rating != rt:
                    continue
                tree.insert("", END, iid=str(i), values=(
                    mi.category, mi.item_code,
                    f"{mi.bore:g}" if mi.bore else "",
                    f"{mi.bore2:g}" if mi.bore2 else "",
                    mi.rating,
                    f"{mi.thickness:g}" if mi.thickness else "",
                    f"{mi.bend_radius:g}" if mi.bend_radius else "",
                    f"{mi.m_len:g}" if mi.m_len else "",
                    f"{mi.ecc_drop:g}" if mi.ecc_drop else "",
                    f"{mi.weight:g}" if mi.weight else ""))

        def sel_item():
            sel = tree.selection()
            return lib.items[int(sel[0])] if sel else None

        def import_pcf():
            paths = filedialog.askopenfilenames(
                parent=dlg, title=tr("选择要导入材料的 PCF 文件"),
                filetypes=[(tr("PCF 文件"), "*.pcf")])
            if not paths:
                return
            from pcf import load as pcf_load
            slib_name = slib_var.get()
            specs = None
            if slib_name:
                # comps=lib：首次绑定自愈取当前元件库名（原先未传，
                # 非「默认」元件库会被绑定到「默认」→ 等级展开为空）
                specs = SpecsLibrary(comps=lib,
                                     path=spec_lib_path(slib_name),
                                     name=slib_name)
                specs.libs = {lib.lib_name: lib}
            n = fail = skipped = 0
            skipped_names: list[str] = []
            conflicts: list[str] = []

            def log(msg):
                conflicts.append(msg)
            for p in paths:
                try:
                    doc = pcf_load(p)
                except Exception:
                    fail += 1
                    continue
                # 管径单位族过滤：同数值 50 公制=DN50、英制=50"——
                # 单位不符的文件跳过（不落库），防止口径语义错配
                if bore_unit_family(doc.units_bore) != lib.unit:
                    skipped += 1
                    skipped_names.append(
                        os.path.basename(p)
                        + tr("（UNITS-BORE {u}）").format(
                            u=doc.units_bore or "—"))
                    continue
                try:
                    n += lib.import_document(doc, specs, log=log)
                except Exception:
                    fail += 1
            refresh()
            msg = tr("导入处理 {n} 条，库内共 {t} 条").format(
                n=n, t=len(lib.items))
            if specs is not None:
                msg += tr("（按 PIPING-SPEC 自动建等级写入等级库 {s}）")\
                    .format(s=slib_name)
            if skipped:
                msg += tr("\n\n单位不符已跳过 {n} 个文件（元件库为{unit}，"
                          "文件管径单位不同）：\n").format(
                    n=skipped,
                    unit=UNIT_TEXTS.get(lib.unit, lib.unit)) \
                    + "\n".join(skipped_names[:6]) + (
                    tr("\n…共 {n} 个").format(n=len(skipped_names))
                    if len(skipped_names) > 6 else "")
            if conflicts:
                msg += "\n" + "\n".join(conflicts[:6]) + (
                    tr("\n…共 {n} 条尺寸覆盖")
                    .format(n=len(conflicts)) if len(conflicts) > 6 else "")
            if fail:
                msg += tr("（{fail} 个文件解析失败）").format(fail=fail)
            self.status_var.set(tr("元件库：") + msg.split("\n")[0])
            if skipped or conflicts or fail:
                messagebox.showinfo(tr("元件库"), tr("导入完成：\n") + msg,
                                    parent=dlg)

        def edit_dialog(item):
            from pcf.editor import (CATEGORIES, CATEGORY_FIELDS,
                                    MaterialItem, default_thickness,
                                    bore_label)
            FIELD_LABELS = {
                "bore": tr("主口径(DN/英寸)"),
                "bore2": tr("副口径(DN/英寸)"),
                "rating": tr("压力等级(CL150/PN16…)"),
                "thickness": tr("占距(mm)"),
                "bend_radius": tr("弯径(mm,0=1.5×NPS)"),
                "angle": tr("弯头角度(度,空=90)"),
                "c_len": tr("三通C距(mm,0=1×NPS)"),
                "m_len": tr("支管距M(mm,0=1×NPS支)"),
                "ecc_drop": tr("偏心落差(mm)"),
                "weight": tr("重量(kg)"),
                "bolt_holes": tr("螺栓孔数量(一组)"),
                "flange_thickness": tr("法兰盘厚度(mm,算螺栓)"),
                "bolt_hole_dia": tr("螺栓孔孔径(mm)"),
                "root_conn": tr("根部端面(BW/SW,管-法兰焊)"),
                "branch_conn": tr("支口端面(空=同主端)"),
                "max_len": tr("最长管段(mm,0=不限)"),
            }
            w = ttkb.Toplevel(dlg)
            w.title(tr("编辑元件尺寸") if item else tr("新增元件尺寸"))
            w.transient(dlg)
            w.grab_set()
            w.resizable(False, False)
            base = item or MaterialItem()
            v = {k: tk.StringVar(value=str(getattr(base, k) or ""))
                 for k in ("item_code",)}
            cat_var = tk.StringVar(value=base.category)
            size_vars: dict[str, tk.StringVar] = {}
            for f in ("bore", "bore2", "rating", "thickness", "bend_radius",
                      "angle", "c_len", "m_len", "ecc_drop", "weight",
                      "bolt_holes", "flange_thickness", "bolt_hole_dia",
                      "root_conn", "branch_conn", "max_len"):
                val = getattr(base, f, "")
                if f in ("bore", "bore2") and isinstance(val, (int, float)) \
                        and val:
                    # 口径编辑框只显示纯数字（DN50/2" 仅列表/展示用）
                    size_vars[f] = tk.StringVar(value=f"{val:g}")
                else:
                    size_vars[f] = tk.StringVar(
                        value=(f"{val:g}" if isinstance(val, (int, float))
                               and val else str(val or "")))
            lock_rating = False
            if item is None:
                # 新增尺寸直接落当前页：类型=类型过滤选中项、压力等级=
                # 当前等级 tab（不用再填；未分配页不预填）
                cat_var.set(cat_filter_var.get())
                cur = rating_filter_var.get()
                if cur and cur != UNASSIGNED:
                    size_vars["rating"].set(cur)
                    lock_rating = True
            grid = ttkb.Frame(w)
            grid.pack(fill=BOTH, expand=True, padx=14, pady=(12, 4))

            def row(i, label, widget):
                ttkb.Label(grid, text=label).grid(row=i, column=0,
                                                  sticky=W, pady=3, padx=(0, 8))
                widget.grid(row=i, column=1, sticky=EW, pady=3)
            row(0, tr("类别"), ttkb.Combobox(
                grid, textvariable=cat_var, state="readonly",
                values=list(CATEGORIES)))
            row(1, tr("料号"), ttkb.Entry(grid, textvariable=v["item_code"],
                                          width=46))
            # 尺寸套输入框已删（套=等级名，概念由压力等级承担）：编辑
            # 保持原套不变，新增落空套
            ttkb.Label(grid, text=tr("SKEY/描述/端面在等级库的引用行配置"),
                       bootstyle=SECONDARY).grid(row=2, column=0,
                                                 columnspan=2, sticky=W,
                                                 pady=(6, 0))
            # 尺寸字段区：按类别动态渲染（类别切换即刷新字段集）；
            # 口径字段=管径表只读下拉（纯数字，值必须 ∈ 管径表）
            fields_frame = ttkb.Labelframe(w, text=tr("尺寸（该类别专属，"
                                                       "口径取自管径表）"),
                                           padding=6)
            fields_frame.pack(fill=X, padx=14, pady=(2, 4))

            def rebuild_size_fields(*_a):
                for child in fields_frame.grid_slaves():
                    child.destroy()
                cat = cat_var.get()
                # 压力等级恒显示（PCF 无专门字段，导入留空人工分配）
                fields = ("bore", "rating") + CATEGORY_FIELDS.get(
                    cat, ("weight",))
                # 法兰类追加螺栓数据字段：螺栓孔数量/法兰盘厚度/螺栓孔
                # 孔径（「添加螺栓」功能的计算依据）+ 根部端面（管-法兰
                # 接头焊缝判定用；其他类别不显示）
                if cat in ("FLANGE", "FLANGE-BLIND"):
                    fields += ("bolt_holes", "flange_thickness",
                               "bolt_hole_dia", "root_conn")
                bore_values = [f"{b:g}" for b in lib.bores()]
                for i, f in enumerate(fields):
                    ttkb.Label(fields_frame,
                               text=FIELD_LABELS.get(f, f)).grid(
                        row=i, column=0, sticky=W, pady=2, padx=(0, 8))
                    if f in ("bore", "bore2"):
                        ent = ttkb.Combobox(
                            fields_frame, textvariable=size_vars[f],
                            state="readonly", width=14,
                            values=(bore_values if f == "bore"
                                    else [""] + bore_values))
                    elif f == "root_conn":
                        ent = ttkb.Combobox(fields_frame,
                                            textvariable=size_vars[f],
                                            state="readonly", width=14)
                        ent.config(values=["", "BW", "SW"])
                    elif f == "branch_conn":
                        ent = ttkb.Combobox(fields_frame,
                                            textvariable=size_vars[f],
                                            state="readonly", width=14)
                        ent.config(values=["", "BW", "SW", "FL", "THD",
                                           "PL", "WA"])
                    elif f == "rating":
                        ent = ttkb.Entry(fields_frame,
                                         textvariable=size_vars[f], width=14)
                        if lock_rating:
                            ent.config(state="readonly")
                    else:
                        # 数值字段只收数字（含法兰三螺栓字段，不再接受
                        # M20 之类带字母写法；螺栓孔数量只收整数）
                        ent = _numeric_entry(
                            fields_frame, size_vars[f], width=14,
                            integer=(f == "bolt_holes"))
                    ent.grid(row=i, column=1, sticky=EW, pady=2)
                fields_frame.columnconfigure(1, weight=1)
            cat_var.trace_add("write", rebuild_size_fields)
            rebuild_size_fields()
            grid.columnconfigure(1, weight=1)

            def on_ok():
                try:
                    bore = bore_value(size_vars["bore"].get())
                    if bore <= 0:
                        raise ValueError
                except ValueError:
                    messagebox.showwarning(tr("元件库"),
                                           tr("口径必须是大于 0 的数字"),
                                           parent=w)
                    return
                def num(f, default=0.0):
                    try:
                        if f == "bore2":
                            return bore_value(size_vars[f].get())
                        return float(size_vars[f].get() or default)
                    except ValueError:
                        return default
                cat = cat_var.get()
                mi = MaterialItem(
                    category=cat,
                    item_code=v["item_code"].get().strip(),
                    set_name=base.set_name or "",
                    bore=bore,
                    bore2=num("bore2"),
                    rating=size_vars["rating"].get().strip().upper(),
                    thickness=(num("thickness")
                               or default_thickness(cat, bore)),
                    bend_radius=num("bend_radius"),
                    angle=num("angle"),
                    c_len=num("c_len"),
                    m_len=num("m_len"),
                    ecc_drop=num("ecc_drop"),
                    weight=num("weight"),
                    # 螺栓数据只随法兰类保存（中途切走类别时清零，避免
                    # 消失的输入框残留值写进其他类别行）
                    bolt_holes=(int(num("bolt_holes") or 0)
                                if cat in ("FLANGE", "FLANGE-BLIND") else 0),
                    flange_thickness=(num("flange_thickness")
                                      if cat in ("FLANGE",
                                                 "FLANGE-BLIND") else 0.0),
                    bolt_hole_dia=(num("bolt_hole_dia")
                                   if cat in ("FLANGE",
                                              "FLANGE-BLIND") else 0.0),
                    root_conn=(size_vars["root_conn"].get().strip().upper()
                               if cat in ("FLANGE", "FLANGE-BLIND") else ""),
                    # 支口端面：只随 TEE/INSTRUMENT 保存（其它类别清空，
                    # 防残留值写入）
                    branch_conn=(size_vars["branch_conn"].get().strip().upper()
                                 if cat in ("TEE", "INSTRUMENT") else ""),
                    # 最长管段：只随 PIPE/PIPE-FIXED 保存（中途切走类别
                    # 清零，防残留值写入其它类别行）
                    max_len=(num("max_len")
                             if cat in ("PIPE", "PIPE-FIXED") else 0.0),
                    bolt_ref_rating=base.bolt_ref_rating,
                    set_id=base.set_id,
                )
                try:
                    if item is not None:
                        lib.update(base, mi)
                    else:
                        lib.add(mi)
                except ValueError as exc:
                    messagebox.showwarning(tr("元件库"), str(exc), parent=w)
                    return
                refresh()
                w.destroy()

            btns = ttkb.Frame(w)
            btns.pack(fill=X, padx=14, pady=(2, 12))
            ttkb.Button(btns, text=tr("确定"), command=on_ok,
                        bootstyle=SUCCESS).pack(side=RIGHT, padx=4)
            ttkb.Button(btns, text=tr("取消"), command=w.destroy,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT)

        def edit_sel():
            mi = sel_item()
            if mi is None:
                messagebox.showinfo(tr("元件库"), tr("请先选中一条元件"),
                                    parent=dlg)
                return
            edit_dialog(mi)

        def remove_sel():
            sel = tree.selection()
            if not sel:
                return
            items = [lib.items[int(i)] for i in sel]
            if len(items) == 1:
                mi = items[0]
                msg = tr("删除 {c} {code} DN{b:g}？").format(
                    c=mi.category, code=mi.item_code, b=mi.bore)
            else:
                msg = tr("删除选中的 {n} 条管径行？").format(n=len(items))
            if messagebox.askyesno(tr("元件库"), msg, parent=dlg):
                for mi in items:
                    lib.remove(mi)
                refresh()

        def remove_type():
            mi = sel_item()
            if mi is None:
                return
            if messagebox.askyesno(
                    tr("元件库"),
                    tr("删除整个型号 {c} {code}（含全部管径行）？")
                    .format(c=mi.category, code=mi.item_code), parent=dlg):
                lib.delete_set(mi)
                refresh()

        def bore_table_dialog():
            """管径表管理：列表 + 添加/删除（元件库全部口径取自此表）；
            od=实际外径 mm（弯管倍率 D 分母，2027-01-01），选中行可改"""
            w = ttkb.Toplevel(dlg)
            w.title(tr("管径表") + f"  [{lib.lib_name}·"
                    f"{UNIT_TEXTS.get(lib.unit, lib.unit)}]")
            w.transient(dlg)
            w.grab_set()
            w.geometry("360x460")
            cols = ("bore", "od")
            tree = ttkb.Treeview(w, columns=cols, show="headings", height=14)
            for cid, (text, wd) in zip(cols, ((tr("口径"), 110),
                                              (tr("外径(mm,0=未录)"), 150))):
                tree.heading(cid, text=text)
                tree.column(cid, width=wd, anchor=CENTER)
            tree.pack(fill=BOTH, expand=True, padx=10, pady=(10, 4))

            def refresh_bores():
                tree.delete(*tree.get_children())
                for b, od in lib.bores_with_od():
                    # iid 存裸口径值：删除/改外径按 iid 定位，不依赖
                    # 可见行序（tree.index 在将来加排序时会错位）
                    tree.insert("", END, iid=f"{b:g}",
                                values=(bore_label(b, lib.unit),
                                        f"{od:g}" if od else ""))

            def add_bore():
                s = simpledialog.askstring(
                    tr("添加管径"),
                    tr("口径值（mm）：") if lib.unit == "MM"
                    else tr("口径值（英寸）："), parent=w)
                if s:
                    try:
                        # 只收纯数字（不再解析 DN/引号前缀）；外径留空，
                        # 选中行「改外径」补录
                        lib.add_bore(float(s.strip()))
                    except ValueError as exc:
                        messagebox.showwarning(tr("管径表"),
                                               str(exc), parent=w)
                        return
                    refresh_bores()

            def edit_od():
                """选中行改实际外径（od=0/清空=未录）。"""
                sel = tree.selection()
                if not sel:
                    return
                bore = float(sel[0])          # iid = 裸口径值
                cur = dict(lib.bores_with_od()).get(bore, 0.0)
                s = simpledialog.askstring(
                    tr("改外径"),
                    tr("DN{b:g} 实际外径（mm，0/空=未录）：").format(
                        b=bore), parent=w,
                    initialvalue=(f"{cur:g}" if cur else ""))
                if s is None:
                    return
                try:
                    v = float(s.strip() or 0)
                except ValueError:
                    messagebox.showwarning(tr("管径表"),
                                           tr("外径必须是数字"), parent=w)
                    return
                try:
                    lib.add_bore(bore, v)
                except ValueError as exc:
                    messagebox.showwarning(tr("管径表"), str(exc), parent=w)
                    return
                refresh_bores()

            def del_bore():
                sel = tree.selection()
                if sel:
                    try:
                        lib.remove_bore(float(sel[0]))   # iid = 裸口径值
                    except ValueError as exc:
                        messagebox.showwarning(tr("管径表"), str(exc),
                                               parent=w)
                        return
                    refresh_bores()
            btns2 = ttkb.Frame(w)
            btns2.pack(fill=X, padx=10, pady=(2, 10))
            ttkb.Button(btns2, text=tr("添加..."),
                        command=add_bore).pack(side=LEFT, padx=2)
            ttkb.Button(btns2, text=tr("改外径..."),
                        command=edit_od).pack(side=LEFT, padx=2)
            ttkb.Button(btns2, text=tr("删除"),
                        command=del_bore,
                        bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)
            ttkb.Button(btns2, text=tr("关闭"), command=w.destroy,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT)
            refresh_bores()

        def bolt_table_dialog():
            """螺栓表管理：多张命名螺栓表（等级库按管径范围引用），每张
            表一个圆整值；行=孔径→料号（法兰 bolt_hole_dia 查所属表得
            螺栓规格料号，「添加螺栓」功能的数据源）。空表名=旧数据的
            未分组行。"""
            w = ttkb.Toplevel(dlg)
            w.title(tr("螺栓表") + f"  [{lib.lib_name}]")
            w.transient(dlg)
            w.grab_set()
            w.geometry("560x560")
            tabrow = ttkb.Frame(w)
            tabrow.pack(fill=X, padx=10, pady=(10, 2))
            table_var = tk.StringVar()
            round_var = tk.StringVar()
            ttkb.Label(tabrow, text=tr("螺栓表")).pack(side=LEFT)
            table_combo = ttkb.Combobox(tabrow, textvariable=table_var,
                                        state="readonly", width=20)
            table_combo.pack(side=LEFT, padx=(4, 2))
            ttkb.Label(tabrow, text=tr("圆整值")).pack(side=LEFT, padx=(8, 0))
            _numeric_entry(tabrow, round_var, width=5).pack(
                side=LEFT, padx=(4, 0))

            def save_rounding():
                name = table_var.get()
                if not name:
                    return
                try:
                    lib.update_bolt_table(name, bore_value(round_var.get()))
                except ValueError as exc:
                    messagebox.showwarning(tr("螺栓表"), str(exc), parent=w)
                    return
                refresh_tables()

            ttkb.Button(tabrow, text=tr("存圆整"),
                        command=save_rounding,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=LEFT,
                                                             padx=(4, 2))
            ttkb.Button(tabrow, text=tr("新建表..."),
                        command=lambda: add_table()).pack(side=LEFT,
                                                          padx=2)
            ttkb.Button(tabrow, text=tr("删除表"),
                        command=lambda: del_table(),
                        bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)

            def refresh_tables(keep=None):
                names = [n for n, _r in lib.bolt_tables()]
                table_combo.config(values=names)
                if keep in names:
                    table_var.set(keep)
                elif table_var.get() not in names:
                    table_var.set(names[0] if names else "")
                refresh_bolts()

            def add_table():
                name = simpledialog.askstring(
                    tr("新建螺栓表"),
                    tr("螺栓表名称（等级管理里按此名引用）："), parent=w)
                if not name:
                    return
                try:
                    ok = lib.add_bolt_table(name.strip(), 5)
                except ValueError as exc:
                    messagebox.showwarning(tr("新建螺栓表"), str(exc),
                                           parent=w)
                    return
                if not ok:
                    messagebox.showwarning(tr("新建螺栓表"),
                                           tr("表名已存在"), parent=w)
                    return
                refresh_tables(keep=name.strip())

            def del_table():
                name = table_var.get()
                if not name:
                    return
                if messagebox.askyesno(
                        tr("删除螺栓表"),
                        tr("删除螺栓表 {n}（仅删表档案，行须先清空）？")
                        .format(n=name), parent=w):
                    try:
                        lib.remove_bolt_table(name)
                    except ValueError as exc:
                        messagebox.showwarning(tr("删除螺栓表"), str(exc),
                                               parent=w)
                        return
                    refresh_tables()

            cols = ("dia", "code", "desc", "nut", "exp")
            tree = ttkb.Treeview(w, columns=cols, show="headings", height=12)
            for cid, (text, wd) in zip(cols, ((tr("孔径(mm)"), 80),
                                              (tr("螺栓料号"), 130),
                                              (tr("描述"), 190),
                                              (tr("螺母长度(mm)"), 100),
                                              (tr("外露长度(mm)"), 100))):
                tree.heading(cid, text=text)
                tree.column(cid, width=wd, anchor=CENTER)
            tree.pack(fill=BOTH, expand=True, padx=10, pady=(4, 4))

            def refresh_bolts():
                tree.delete(*tree.get_children())
                name = table_var.get()
                for dia, code, desc, nut, exp in lib.bolts(name):
                    tree.insert("", END, values=(f"{dia:g}", code, desc,
                                                 f"{nut:g}" if nut else "",
                                                 f"{exp:g}" if exp else ""))
                rt = next((r for n, r in lib.bolt_tables()
                           if n == name), None)
                round_var.set(f"{rt:g}" if rt is not None else "")

            def add_bolt():
                try:
                    lib.add_bolt(bore_value(dia_var.get()), code_var.get(),
                                 bore_value(nut_var.get() or "0"),
                                 bore_value(exp_var.get() or "0"),
                                 table=table_var.get(),
                                 description=desc_var.get().strip())
                except ValueError as exc:
                    messagebox.showwarning(tr("螺栓表"), str(exc), parent=w)
                    return
                for var in (dia_var, code_var, nut_var, exp_var, desc_var):
                    var.set("")
                refresh_bolts()

            def del_bolt():
                sel = tree.selection()
                if sel:
                    lib.remove_bolt(
                        bore_value(tree.item(sel[0], "values")[0]),
                        table=table_var.get())
                    refresh_bolts()

            form = ttkb.Frame(w)
            form.pack(fill=X, padx=10)
            dia_var, code_var = tk.StringVar(), tk.StringVar()
            nut_var, exp_var = tk.StringVar(), tk.StringVar()
            desc_var = tk.StringVar()
            ttkb.Label(form, text=tr("孔径")).pack(side=LEFT)
            _numeric_entry(form, dia_var, width=7).pack(
                side=LEFT, padx=(4, 2))
            ttkb.Label(form, text=tr("料号")).pack(side=LEFT)
            ttkb.Entry(form, textvariable=code_var, width=12).pack(
                side=LEFT, padx=4)
            ttkb.Label(form, text=tr("螺母长")).pack(side=LEFT)
            _numeric_entry(form, nut_var, width=6).pack(
                side=LEFT, padx=4)
            ttkb.Label(form, text=tr("外露")).pack(side=LEFT)
            _numeric_entry(form, exp_var, width=6).pack(
                side=LEFT, padx=4)
            form2 = ttkb.Frame(w)
            form2.pack(fill=X, padx=10, pady=(4, 0))
            ttkb.Label(form2, text=tr("描述")).pack(side=LEFT)
            ttkb.Entry(form2, textvariable=desc_var).pack(
                side=LEFT, fill=X, expand=True, padx=(4, 2))
            ttkb.Label(form2, text=tr("（写出 PCF 时自动拼长度尾巴）"),
                       bootstyle=SECONDARY).pack(side=LEFT, padx=2)
            ttkb.Button(form2, text=tr("添加"),
                        command=add_bolt).pack(side=LEFT, padx=(8, 2))
            btns4 = ttkb.Frame(w)
            btns4.pack(fill=X, padx=10, pady=(4, 10))
            ttkb.Button(btns4, text=tr("删除选中"),
                        command=del_bolt,
                        bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)
            ttkb.Button(btns4, text=tr("关闭"), command=w.destroy,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT)
            table_var.trace_add("write", lambda *_a: refresh_bolts())
            refresh_tables()

        def port_table_dialog():
            """端口对接表：指定哪些端口类型可以直接对接（放置校验白名单）"""
            w = ttkb.Toplevel(dlg)
            w.title(tr("端口对接表"))
            w.transient(dlg)
            w.grab_set()
            w.geometry("400x440")
            cols = ("a", "b")
            tree = ttkb.Treeview(w, columns=cols, show="headings", height=12)
            for cid, (text, wd) in zip(cols, ((tr("端口 A"), 150),
                                              (tr("端口 B"), 150))):
                tree.heading(cid, text=text)
                tree.column(cid, width=wd, anchor=CENTER)
            tree.pack(fill=BOTH, expand=True, padx=10, pady=(10, 4))

            def refresh_mates():
                tree.delete(*tree.get_children())
                for a, b in lib.port_pairs():
                    tree.insert("", END, values=(a, b))

            def add_pair():
                try:
                    lib.add_port_pair(va_var.get(), vb_var.get())
                except ValueError as exc:
                    messagebox.showwarning(tr("端口对接表"), str(exc),
                                           parent=w)
                    return
                va_var.set("")
                vb_var.set("")
                refresh_mates()

            def del_pair():
                sel = tree.selection()
                if sel:
                    a, b = tree.item(sel[0], "values")
                    lib.remove_port_pair(a, b)
                    refresh_mates()

            form = ttkb.Frame(w)
            form.pack(fill=X, padx=10)
            known = ["FL", "BW", "SW", "THD", "PL", "RF", "WA"]
            va_var, vb_var = tk.StringVar(), tk.StringVar()
            ttkb.Label(form, text=tr("端口")).pack(side=LEFT)
            ttkb.Combobox(form, textvariable=va_var, width=8,
                          values=known).pack(side=LEFT, padx=(4, 2))
            ttkb.Label(form, text=tr("对接")).pack(side=LEFT)
            ttkb.Combobox(form, textvariable=vb_var, width=8,
                          values=known).pack(side=LEFT, padx=4)
            ttkb.Button(form, text=tr("添加"),
                        command=add_pair).pack(side=LEFT, padx=(8, 2))
            btns3 = ttkb.Frame(w)
            btns3.pack(fill=X, padx=10, pady=(8, 10))
            ttkb.Button(btns3, text=tr("删除选中"), command=del_pair,
                        bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)
            ttkb.Button(btns3, text=tr("关闭"), command=w.destroy,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT)
            refresh_mates()

        btns = ttkb.Frame(dlg)
        btns.pack(fill=X, padx=10, pady=8)
        ttkb.Button(btns, text=tr("从 PCF 导入..."),
                    command=import_pcf).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("新增..."),
                    command=lambda: edit_dialog(None)).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("编辑..."),
                    command=edit_sel).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("删除管径行"),
                    command=remove_sel,
                    bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("删除型号"),
                    command=remove_type,
                    bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("管径表..."),
                    command=bore_table_dialog).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("螺栓表..."),
                    command=bolt_table_dialog).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("端口对接表..."),
                    command=port_table_dialog).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("关闭"), command=dlg.destroy,
                    bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT, padx=2)
        refresh_lib_names()
        set_title()
        refresh()

    def _open_spec_manager(self):
        """等级管理（建模菜单入口）：建模弹窗开着时复用其库实例并挂
        它的刷新钩子（改动实时联动选料），否则按当前库独立打开。"""
        self._ensure_default_libs()
        api = getattr(self, "_builder_api", None)
        if api is not None and api["dlg"].winfo_exists():
            self._spec_manager_dialog(api["dlg"], api["comps"](),
                                      api["specs"](), api["spec_changed"])
            return
        from pcf.editor import (ComponentsLibrary, SpecsLibrary,
                                component_lib_path, spec_lib_path)
        cname = self._current_lib_name("components")
        comps = ComponentsLibrary(component_lib_path(cname), name=cname)
        try:
            comps.load()
        except Exception as exc:
            messagebox.showerror(tr("等级管理"), str(exc), parent=self.root)
            return
        sname = self._current_lib_name("specs")
        specs = SpecsLibrary(path=spec_lib_path(sname), name=sname)
        self._spec_manager_dialog(self.root, comps, specs, lambda: None)

    def _branch_table_dialog(self, parent, specs, comps, spec_name):
        """支管表编辑窗（2027-01-02 定稿）：三角矩阵，列=主管径、行=
        支管径，支>主的格不出现；左键格弹多选小窗（复选框与字母串双向
        联动，O=支管台/S=支管短节/T=三通，弹窗跟随格位置）、右键选格；
        空格=该组合不允许开支管。口径取绑定元件库管径表（英制库自动
        跟随英寸值）。"""
        from pcf.editor import BRANCH_CATS, BRANCH_LETTER
        # 管径从大往小排（2027-01-02 定稿「三角翻过来」）：有效格集中
        # 左上三角，常用中口径靠前少翻页。口径轴=本等级可用口径（引用
        # 范围∩可选清单，2027-01-02 定稿「支管表也按交集列出」）；主径
        # 在轴内的组合其支径跟随进轴（支径不受范围约束=既有定稿）；
        # allowed_bores 为空（无引用行/范围与清单无交集）时先回退可选
        # 口径清单，仍空才回退元件库全集（复查修复：原直接回退全集把
        # 用户勾的清单吞掉）
        allowed = set(specs.allowed_bores(spec_name))
        if not allowed:
            allowed = set(specs.spec_bores(spec_name))
        if not allowed:
            allowed = set(comps.bores())
        for run, br in specs.branch_matrix(spec_name):
            if round(run, 1) in allowed:
                allowed.add(round(br, 1))
        bores = sorted(allowed, reverse=True)
        names = {"OLET": tr("支管台"), "TEE-STUB": tr("支管短节"),
                 "TEE": tr("三通")}
        w = ttkb.Toplevel(master=parent)   # master 必须关键字：位置参数
        #                                    是 title！传错则 w 挂根窗，
        #                                    w 的 grab 会挡死所有子弹窗
        w.title(f"{tr('支管表')} · {spec_name}")
        w.transient(parent)
        w.grab_set()      # 支管表窗模态：限制操作其它窗口
        w.geometry("940x600")
        ttkb.Label(w, text=tr("列=主管径，行=支管径；单击=复选框选择，双击"
                              "=格内输入（O=支管台,S=短节,T=三通，空=不允"
                              "许）；右键选格，Shift+右键范围选（选中后双击"
                              "=输入应用到全部所选）；Ctrl+C/V 复制粘贴"),
                   bootstyle=SECONDARY).pack(anchor=W, padx=10,
                                             pady=(8, 2))
        frame = ttkb.Frame(w)
        frame.pack(fill=BOTH, expand=True, padx=10, pady=(0, 4))
        # Canvas 自绘矩阵（2027-01-02 定稿「有效三角区画表格线」）：ttk
        # Treeview 画不了单元格边线，自绘才能把左上有效三角（白底+细
        # 格线）与右下无效区（灰底无边线）区分开
        cw, rh, hw, hh = 56, 24, 78, 24
        n = len(bores)
        canvas = tk.Canvas(frame, width=hw + cw * min(n, 14),
                           height=hh + rh * min(n, 20),
                           highlightthickness=0, background="white")
        canvas.grid(row=0, column=0, sticky=NSEW)
        vsb = ttkb.Scrollbar(frame, orient=VERTICAL, command=canvas.yview)
        xsb = ttkb.Scrollbar(frame, orient=HORIZONTAL, command=canvas.xview)
        canvas.configure(yscrollcommand=vsb.set, xscrollcommand=xsb.set)
        vsb.grid(row=0, column=1, sticky=NS)
        xsb.grid(row=1, column=0, sticky=EW)
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        matrix: dict = {}
        sel: set = set()      # 批量选中格 {(run,br)}
        anchor = None         # Shift 范围选锚点格
        batch_btn = None      # refresh 首调前在 bottom 段赋真值
        cell_win = [None]     # 打开中的复选框弹窗（点 canvas 即关）
        cell_key = [None]     # 弹窗对应的格（再点同格=纯关闭不重弹）

        def close_cell():
            """关闭打开中的复选框弹窗（单击/双击 canvas 时调用）。"""
            d = cell_win[0]
            if d is not None and d.winfo_exists():
                cell_win[0] = None
                cell_key[0] = None
                d.destroy()
                refresh()

        def refresh():
            nonlocal matrix
            matrix = specs.branch_matrix(spec_name)
            canvas.delete("all")
            # 表头行/列（浅蓝底）
            canvas.create_rectangle(0, 0, hw, hh, fill="#dce6f2",
                                    outline="#9aa5b1")
            canvas.create_text(hw / 2, hh / 2, text=tr("支\\主"))
            for i, b in enumerate(bores):
                x0 = hw + i * cw
                canvas.create_rectangle(x0, 0, x0 + cw, hh, fill="#dce6f2",
                                        outline="#9aa5b1")
                canvas.create_text(x0 + cw / 2, hh / 2, text=f"{b:g}")
                y0 = hh + i * rh
                canvas.create_rectangle(0, y0, hw, y0 + rh, fill="#dce6f2",
                                        outline="#9aa5b1")
                canvas.create_text(hw / 2, y0 + rh / 2, text=f"{b:g}")
            for r, br in enumerate(bores):
                y0 = hh + r * rh
                y1 = y0 + rh
                for c, run in enumerate(bores):
                    x0 = hw + c * cw
                    x1 = x0 + cw
                    if br > run:
                        # 三角外无效区：灰底无边线，与有效表格区分
                        canvas.create_rectangle(x0, y0, x1, y1,
                                                fill="#ececec", outline="")
                        continue
                    key = (round(run, 1), round(br, 1))
                    txt = specs.branch_letters(matrix.get(key, ()))
                    picked = key in sel
                    if picked:
                        txt = "◆" + txt      # 批量选中格高亮标记
                    # 有效格：白底 + 细格线（表格线只画在有效三角内）
                    canvas.create_rectangle(x0, y0, x1, y1, fill="white",
                                            outline="#b6bdc4")
                    canvas.create_text((x0 + x1) / 2, (y0 + y1) / 2,
                                       text=txt,
                                       fill="#d63384" if picked else "#222")
            canvas.configure(scrollregion=(0, 0, hw + cw * n, hh + rh * n))
            if batch_btn is not None:
                batch_btn.config(
                    text=tr("批量修改 ({n})").format(n=len(sel))
                    if sel else tr("批量修改"))

        def cell_dialog(run=None, br=None, pos=None):
            """格子复选框窗（2027-01-02 定稿「只留三个复选框、竖排、
            关闭即修改」）：勾选即时写库（有右键选区=应用到全部所选），
            点窗外/Esc/X 关闭并刷新矩阵。pos=弹窗位置（跟随被单击格）。"""
            src = (round(run, 1), round(br, 1)) if run is not None else None
            if sel:
                targets = sorted(sel | ({src} if src else set()))
                if src is not None:
                    cur = list(matrix.get(src, ()))
                else:
                    sets = [frozenset(matrix.get(k, ())) for k in targets]
                    cur = list(sets[0]) if len(set(sets)) == 1 else []
            else:
                targets = [src]
                cur = list(matrix.get(src, ()))
            # master=w 关键字（原位置参数实为 title，导致 ww 挂根窗不是
            # w 的后代——w 持 grab 时 Tk 拒绝向 ww 派发任何事件，复选框
            # 全点不动/X 无效的根因）
            ww = ttkb.Toplevel(master=w)
            ww.transient(w)
            ww.resizable(False, False)
            if sel:
                if src is not None:
                    ww.title(tr("批量修改 {n} 格 · 值取自 {r}×{b}").format(
                        n=len(targets), r=f"{run:g}", b=f"{br:g}"))
                else:
                    ww.title(tr("批量修改 {n} 格").format(
                        n=len(targets)))
            else:
                ww.title(tr("主管径 {r} × 支管径 {b}").format(r=f"{run:g}",
                                                            b=f"{br:g}"))
            vars_ = {c: tk.BooleanVar(value=c in cur) for c in BRANCH_CATS}
            ff = ttkb.Frame(ww)
            ff.pack(padx=14, pady=(12, 10))

            def apply():
                cats = [c for c in BRANCH_CATS if vars_[c].get()]
                for k in targets:
                    specs.branch_set(spec_name, k[0], k[1], cats)

            for j, c in enumerate(BRANCH_CATS):
                ttkb.Checkbutton(ff, text=f"{names[c]} ({BRANCH_LETTER[c]})",
                                 variable=vars_[c], command=apply
                                 ).grid(row=j, column=0, sticky=W,
                                        padx=6, pady=2)

            def close(_e=None):
                if cell_win[0] is ww:
                    cell_win[0] = None
                    cell_key[0] = None
                if sel:
                    sel.clear()
                ww.destroy()
                refresh()
            ww.protocol("WM_DELETE_WINDOW", close)
            ww.bind("<Escape>", close)
            cell_win[0] = ww
            cell_key[0] = src
            if pos is not None:      # 跟随单元格弹出并钳到屏幕内
                ww.update_idletasks()
                sx = min(pos[0], ww.winfo_screenwidth()
                         - ww.winfo_reqwidth() - 8)
                sy = min(pos[1], ww.winfo_screenheight()
                         - ww.winfo_reqheight() - 8)
                ww.geometry(f"+{max(sx, 8)}+{max(sy, 8)}")
            ww.focus_set()

        inline = {"ent": None}    # 当前内联编辑 Entry（双击格子触发）

        def _commit_inline_val(v, key):
            """内联输入确认：字母串落到格（有右键选区=应用到全部所选）"""
            cats = specs.parse_branch_letters(v.get())
            targets = sorted(sel | {key}) if sel else [key]
            for k in targets:
                specs.branch_set(spec_name, k[0], k[1], cats)
            if sel:
                sel.clear()
            refresh()

        inline = {"ent": None}    # 当前内联编辑 Entry（双击格子触发）
        click_pending = {"after": None}   # 单击延迟弹窗（区分双击）

        def close_inline(ent):
            inline["ent"] = None
            ent.unbind("<FocusOut>")
            ent.destroy()

        def on_open(event):
            """单击=关旧复选框窗（点同一格=纯关闭）+ 挂起新弹窗（280ms
            内双击则取消改内联输入）；进行中的内联输入先提交。"""
            nonlocal anchor
            if inline["ent"] is not None:
                ent = inline["ent"]
                v, key = ent._var, ent._key
                close_inline(ent)
                _commit_inline_val(v, key)
                return
            same_key = cell_key[0] if cell_win[0] is not None else None
            close_cell()
            x = canvas.canvasx(event.x)
            y = canvas.canvasy(event.y)
            c = int((x - hw) // cw)
            r = int((y - hh) // rh)
            if not (0 <= c < n and 0 <= r < n):
                return
            run, br = bores[c], bores[r]
            if br > run:
                return      # 三角外的无效格不响应
            anchor = (round(run, 1), round(br, 1))
            if anchor == same_key:
                return      # 再点同一格=只关闭弹窗，不重弹
            if click_pending["after"] is not None:
                w.after_cancel(click_pending["after"])
            # 弹窗跟随单元格（2027-01-02 定稿「复选框位置跟随单元格」）
            sx = canvas.winfo_rootx() + event.x + 14
            sy = canvas.winfo_rooty() + event.y + 14

            def _popup():
                click_pending["after"] = None
                cell_dialog(run, br, pos=(sx, sy))
            click_pending["after"] = w.after(280, _popup)
        canvas.bind("<Button-1>", on_open)

        def on_double(event):
            """双击=格子内直接输入（2027-01-02 定稿「不在窗口里输入」）：
            Entry 覆盖在格位置，字母串语法（O/S/T，逗号分隔，空=清空）；
            回车/失焦确认、Esc 取消；有右键选区=输入应用到全部所选。
            注意：双击时 Tk 只派发 Double-Button-1（Button-1 被替换），
            必须在这里同步关掉复选框弹窗。"""
            nonlocal anchor
            if click_pending["after"] is not None:   # 取消单击的延迟弹窗
                w.after_cancel(click_pending["after"])
                click_pending["after"] = None
            close_cell()      # 双击换内联输入：关掉可能开着的复选框窗
            x = canvas.canvasx(event.x)
            y = canvas.canvasy(event.y)
            c = int((x - hw) // cw)
            r = int((y - hh) // rh)
            if not (0 <= c < n and 0 <= r < n):
                return
            run, br = bores[c], bores[r]
            if br > run:
                return      # 三角外的无效格不响应
            key = (round(run, 1), round(br, 1))
            anchor = key
            if inline["ent"] is not None:
                old = inline["ent"]
                inline["ent"] = None
                old.unbind("<FocusOut>")
                old.destroy()
            cur = matrix.get(key, ())
            v = tk.StringVar(value=specs.branch_letters(cur))
            # 格子在视口中的位置（scrollregion → 视口坐标）
            vx = hw + c * cw - canvas.canvasx(0)
            vy = hh + r * rh - canvas.canvasy(0)
            ent = tk.Entry(canvas, textvariable=v, justify=CENTER,
                           font=("TkDefaultFont", 9), relief=SOLID, bd=1)
            ent._var = v
            ent._key = key
            inline["ent"] = ent
            ent.place(x=vx, y=vy, width=cw, height=rh)

            def commit(_e=None):
                if inline["ent"] is not ent:
                    return
                inline["ent"] = None
                ent.unbind("<FocusOut>")
                ent.destroy()
                _commit_inline_val(v, key)

            def cancel(_e=None):
                if inline["ent"] is not ent:
                    return
                inline["ent"] = None
                ent.unbind("<FocusOut>")
                ent.destroy()

            ent.bind("<Return>", commit)
            ent.bind("<Escape>", cancel)
            ent.bind("<FocusOut>", commit)
            ent.focus_set()
            ent.select_range(0, END)
        canvas.bind("<Double-Button-1>", on_double)
        canvas.bind("<MouseWheel>", lambda e: canvas.yview_scroll(
            -e.delta // 120, "units"))

        # 复制/粘贴（2027-01-02 定稿「复制靠快捷键，不要右键菜单」）：
        # 结构化剪贴 clip[0]=类别列表（复制空格=合法值，粘贴即清空目标），
        # 未复制过时回退读系统剪贴板字母串（跨等级/手工复制也可粘贴）
        clip = [None]

        def copy_cell(key):
            clip[0] = list(matrix.get(key, ()))
            w.clipboard_clear()
            w.clipboard_append(specs.branch_letters(clip[0]))

        def paste_into(keys):
            cats = clip[0]
            if cats is None:
                try:
                    cats = specs.parse_branch_letters(w.clipboard_get())
                except Exception:
                    return
            for k in keys:
                specs.branch_set(spec_name, k[0], k[1], cats)
            refresh()

        def on_select(event):
            """右键选格（2027-01-02 定稿「左键输入右键复选框」）：切换
            该格选中；Shift+右键=锚点矩形范围选（跳过三角外无效格）。"""
            nonlocal anchor
            x = canvas.canvasx(event.x)
            y = canvas.canvasy(event.y)
            c = int((x - hw) // cw)
            r = int((y - hh) // rh)
            if not (0 <= c < n and 0 <= r < n):
                return
            run, br = bores[c], bores[r]
            if br > run:
                return      # 三角外的无效格不响应
            key = (round(run, 1), round(br, 1))
            if event.state & 0x0001:          # Shift+右键：锚点矩形全选
                if anchor is None:
                    anchor = key
                r0, r1 = sorted((anchor[0], key[0]))
                b0, b1 = sorted((anchor[1], key[1]))
                for run2 in bores:
                    if not (r0 <= run2 <= r1):
                        continue
                    for br2 in bores:
                        if b0 <= br2 <= b1 and br2 <= run2:
                            sel.add((round(run2, 1), round(br2, 1)))
            else:                             # 右键：切换该格选中
                if key in sel:
                    sel.discard(key)
                else:
                    sel.add(key)
                anchor = key
            refresh()
        canvas.bind("<Button-3>", on_select)

        def on_copy(_e):
            if anchor is not None:
                copy_cell(anchor)
            return "break"

        def on_paste(_e):
            if sel:
                paste_into(sorted(sel))
            elif anchor is not None:
                paste_into([anchor])
            return "break"
        w.bind("<Control-c>", on_copy)
        w.bind("<Control-v>", on_paste)

        def clear_all():
            if messagebox.askyesno(
                    tr("清空本表"),
                    tr("清空该等级整张支管表？（全部组合不允许开支管）"),
                    parent=w):
                specs.branch_clear(spec_name)
                refresh()

        def apply_batch():
            if not sel:
                messagebox.showinfo(
                    tr("批量修改"),
                    tr("先 右键选格子（Shift+右键范围选），再批量修改"),
                    parent=w)
                return
            cell_dialog()
        bottom = ttkb.Frame(w)
        bottom.pack(fill=X, padx=10, pady=(0, 10))
        batch_btn = ttkb.Button(bottom, text=tr("批量修改"),
                                command=apply_batch)
        batch_btn.pack(side=LEFT)
        ttkb.Button(bottom, text=tr("清除选择"),
                    command=lambda: (sel.clear(), refresh())).pack(
            side=LEFT, padx=(6, 0))
        ttkb.Button(bottom, text=tr("清空本表"), command=clear_all,
                    bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=(12, 0))
        refresh()
        return w      # 复查修复：原漏 return，branch_win[0] 恒 None 导致
        #               可选口径改动后“销毁重开支管表”联动永远不触发

    def _spec_manager_dialog(self, parent, comps, specs, on_change):
        """等级管理弹窗：等级库（可建多个）+ 等级 + 引用行
        （元件×口径范围×端口类型，引用行带所属元件库）；操作后
        经 on_change 通知建模弹窗刷新选料"""
        from pcf.editor import (CATEGORIES, ComponentsLibrary, SpecsLibrary,
                                bore_label, component_lib_path,
                                create_spec_lib, list_component_libs,
                                list_spec_libs, remove_spec_lib,
                                spec_lib_path)
        w = ttkb.Toplevel(parent)
        w.title(tr("等级管理"))
        w.transient(parent)
        w.grab_set()
        w.geometry("1120x680")

        def comp_lib_map():
            """全部元件库实例（已加载）：引用导航与跨库展开共用。"""
            out = {}
            for n, _f in list_component_libs():
                try:
                    cl = ComponentsLibrary(component_lib_path(n), name=n)
                    cl.load()
                    out[n] = cl
                except Exception:
                    pass
            return out

        def bind_all(target):
            target.libs = comp_lib_map()
            target.comps = comps
        bind_all(specs)

        slib_var = tk.StringVar(value=specs.lib_name)
        bind_var = tk.StringVar()      # 取自元件库（只读显示，不可改绑）
        spec_var = tk.StringVar()
        top = ttkb.Frame(w)
        top.pack(fill=X, padx=10, pady=(10, 4))
        ttkb.Label(top, text=tr("等级库")).pack(side=LEFT)
        slib_combo = ttkb.Combobox(top, textvariable=slib_var,
                                   state="readonly", width=14)
        slib_combo.pack(side=LEFT, padx=(4, 2))
        ttkb.Button(top, text=tr("新建等级库..."),
                    command=lambda: new_spec_lib_dialog()).pack(
            side=LEFT, padx=2)
        ttkb.Button(top, text=tr("删除等级库"), command=lambda: del_spec_lib(),
                    bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)
        ttkb.Label(top, text=tr("取自元件库")).pack(side=LEFT, padx=(14, 0))
        ttkb.Label(top, textvariable=bind_var, bootstyle=INFO).pack(
            side=LEFT, padx=(4, 0))
        ttkb.Label(top, text=tr("（导入时自动绑定，不可改）"),
                   bootstyle=SECONDARY).pack(side=LEFT, padx=4)
        row2 = ttkb.Frame(w)
        row2.pack(fill=X, padx=10, pady=(2, 0))
        ttkb.Label(row2, text=tr("等级")).pack(side=LEFT)
        spec_combo = ttkb.Combobox(row2, textvariable=spec_var,
                                   state="readonly", width=24)
        spec_combo.pack(side=LEFT, padx=6)

        def refresh_lib_combo():
            slib_combo.config(values=self._lib_names("specs"))

        def on_slib(*_a):
            nonlocal specs
            name = slib_var.get()
            if not name or name == specs.lib_name:
                return
            self._select_lib_name("specs", name)
            specs = SpecsLibrary(path=spec_lib_path(name), name=name)
            bind_all(specs)
            bind_var.set(specs.comp_lib)
            refresh_specs()

        def new_spec_lib_dialog():
            name = simpledialog.askstring(
                tr("新建等级库"),
                tr("等级库名称："), parent=w)
            if not name:
                return
            try:
                create_spec_lib(name.strip())
            except ValueError as exc:
                messagebox.showwarning(tr("新建等级库"), str(exc), parent=w)
                return
            refresh_lib_combo()
            slib_var.set(name.strip())      # 触发 on_slib 切换

        def del_spec_lib():
            names = self._lib_names("specs")
            if len(names) <= 1:
                messagebox.showinfo(tr("删除等级库"),
                                    tr("至少保留一个等级库"), parent=w)
                return
            name = slib_var.get()
            if name and messagebox.askyesno(
                    tr("删除等级库"),
                    tr("删除等级库 {n}（含全部等级与引用）？").format(
                        n=name), parent=w):
                try:
                    remove_spec_lib(name)
                except (ValueError, OSError) as exc:
                    messagebox.showwarning(tr("删除等级库"), str(exc),
                                           parent=w)
                    return
                refresh_lib_combo()
                slib_var.set(self._current_lib_name("specs"))
        slib_var.trace_add("write", on_slib)

        def notify():
            if on_change:
                try:
                    on_change()
                except Exception:
                    pass

        # 引用行表：类别/等级/范围/端面/参照等级/SKEY/描述（声明式，
        # 不绑定元件套——展开时按类别+等级+范围动态取件；等级库整体
        # 唯一绑定元件库，行不再带库维度）
        cols = ("category", "rating", "range", "conn", "bolt",
                "skey", "desc")
        ref_tree = ttkb.Treeview(w, columns=cols, show="headings", height=7)
        for cid, (text, wd, anchor) in zip(cols, (
                (tr("类别"), 95, W),
                (tr("压力等级"), 85, W),
                (tr("口径范围"), 105, CENTER),
                (tr("端面"), 52, CENTER),
                (tr("参照等级"), 70, CENTER), ("SKEY", 66, W),
                (tr("零件描述"), 180, W))):
            ref_tree.heading(cid, text=text)
            ref_tree.column(cid, width=wd, anchor=anchor, stretch=False)
        ref_tree.pack(fill=BOTH, expand=True, padx=10, pady=4)
        refs_cache: list = []

        def add_ref():
            if not spec_var.get():
                messagebox.showinfo(tr("等级管理"), tr("请先新建等级"),
                                    parent=w)
                return
            if not comp_lib_map():
                messagebox.showinfo(tr("等级管理"),
                                    tr("元件库为空：请先在元件库导入或新建"),
                                    parent=w)
                return
            ref_dialog(None)

        def edit_ref():
            sel = ref_tree.selection()
            if sel:
                ref_dialog(refs_cache[int(sel[0])])

        def del_ref():
            sel = ref_tree.selection()
            if not sel:
                return
            if len(sel) > 1 and not messagebox.askyesno(
                    tr("等级管理"),
                    tr("删除选中的 {n} 条引用？").format(n=len(sel)),
                    parent=w):
                return
            for iid in sel:
                specs.remove_ref(refs_cache[int(iid)].ref_id)
            notify()
            refresh_refs()

        # 引用按钮行紧贴引用表（原在弹窗最底、与表隔了螺栓表区，整理后
        # 归位；引用表默认可多选，删除按钮支持批量）
        btns = ttkb.Frame(w)
        btns.pack(fill=X, padx=10, pady=(2, 6))
        ttkb.Button(btns, text=tr("添加引用..."),
                    command=add_ref).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("编辑引用..."),
                    command=edit_ref).pack(side=LEFT, padx=2)
        ttkb.Button(btns, text=tr("移除引用"),
                    command=del_ref,
                    bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)

        # 螺栓表引用区：等级按管径范围圈定可用螺栓表（螺栓无端口类型/
        # SKEY 概念），每张表的圆整值存于元件库 bolt_tables
        brow = ttkb.Frame(w)
        brow.pack(fill=X, padx=10, pady=(6, 0))
        ttkb.Label(brow, text=tr("螺栓表引用（按管径范围圈定可用螺栓）")
                   ).pack(side=LEFT)
        bcols = ("btable", "brange")
        bolt_tree = ttkb.Treeview(w, columns=bcols, show="headings",
                                  height=4)
        for cid, (text, wd, anchor) in zip(bcols, (
                (tr("螺栓表"), 260, W),
                (tr("口径范围"), 120, CENTER))):
            bolt_tree.heading(cid, text=text)
            bolt_tree.column(cid, width=wd, anchor=anchor, stretch=False)
        bolt_tree.pack(fill=X, padx=10, pady=4)
        bolt_refs_cache: list = []

        def bound_lib():
            """绑定元件库实例（libs 映射优先，回退构造传入 comps）；
            绑定库被删返回 None（引用/螺栓导航不可用，需改绑）。"""
            tgt = specs.libs.get(specs.comp_lib)
            if tgt is None and comps.lib_name == specs.comp_lib:
                tgt = comps
            return tgt

        def bound_unit():
            """绑定库管径单位（显示 DN/英寸，复查修复）。"""
            tgt = bound_lib()
            return getattr(tgt, "unit", "MM") if tgt is not None else "MM"

        def unit_suffix():
            return "DN" if bound_unit() == "MM" else '"'

        def refresh_bolt_refs():
            bolt_tree.delete(*bolt_tree.get_children())
            bolt_refs_cache[:] = specs.bolt_refs(spec_var.get())
            for i, br in enumerate(bolt_refs_cache):
                bolt_tree.insert("", END, iid=str(i), values=(
                    br.table_name, br.range_text(bound_unit())))

        def bolt_ref_dialog(ref=None):
            """添加螺栓表引用（编辑只改范围）：选螺栓表→口径范围；
            表来源=绑定元件库（等级库唯一绑定）。"""
            tgt = bound_lib()
            if tgt is None:
                messagebox.showwarning(
                    tr("等级管理"),
                    tr("绑定元件库「{n}」不存在——请先改绑").format(
                        n=specs.comp_lib), parent=w)
                return
            if not tgt.items:
                tgt.load()
            ww = ttkb.Toplevel(w)
            ww.title(tr("编辑螺栓表引用") if ref else tr("添加螺栓表引用"))
            ww.transient(w)
            ww.grab_set()
            ww.resizable(False, False)
            btable_var = tk.StringVar(value=ref.table_name if ref else "")
            bmin_var = tk.StringVar(
                value=f"{ref.bore_min:g}" if ref and ref.bore_min else "")
            bmax_var = tk.StringVar(
                value=f"{ref.bore_max:g}" if ref and ref.bore_max else "")
            bf = ttkb.Frame(ww)
            bf.pack(fill=BOTH, expand=True, padx=14, pady=(12, 4))

            def brow(i, label, widget):
                ttkb.Label(bf, text=label).grid(row=i, column=0, sticky=W,
                                                pady=3, padx=(0, 8))
                widget.grid(row=i, column=1, sticky=EW, pady=3)

            btable_combo = ttkb.Combobox(bf, textvariable=btable_var,
                                         state="readonly", width=30)

            def refresh_btables(*_a):
                names = [n for n, _r in tgt.bolt_tables()] if tgt else []
                btable_combo.config(values=names)
                if btable_var.get() not in names:
                    btable_var.set(names[0] if names else "")

            brow(0, tr("螺栓表"), btable_combo)
            brow(1, tr("口径范围下限") + f" {unit_suffix()}",
                 _numeric_entry(bf, bmin_var, width=10))
            brow(2, tr("口径范围上限") + f" {unit_suffix()}",
                 _numeric_entry(bf, bmax_var, width=10))
            bf.columnconfigure(1, weight=1)
            if ref:
                pass                        # 编辑回显，表不刷新覆盖
            else:
                refresh_btables()

            def on_bok():
                if not spec_var.get():
                    return
                try:
                    lo = float(bmin_var.get() or 0)
                    hi = float(bmax_var.get() or 0)
                except ValueError:
                    messagebox.showwarning(tr("等级管理"),
                                           tr("范围必须是数字"), parent=ww)
                    return
                if lo < 0 or hi < 0:
                    messagebox.showwarning(tr("等级管理"),
                                           tr("范围必须是不小于 0 的数字"),
                                           parent=ww)
                    return
                if lo > 0 and hi > 0 and lo > hi:
                    messagebox.showwarning(tr("等级管理"),
                                           tr("口径范围下限不能大于上限"),
                                           parent=ww)
                    return
                if ref:
                    specs.update_bolt_ref(ref.ref_id, lo, hi)
                elif not specs.add_bolt_ref(spec_var.get(),
                                            btable_var.get(), lo, hi):
                    messagebox.showwarning(tr("等级管理"),
                                           tr("该螺栓表已在本等级中"),
                                           parent=ww)
                    return
                notify()
                refresh_bolt_refs()
                ww.destroy()
            bbtns = ttkb.Frame(ww)
            bbtns.pack(fill=X, padx=14, pady=(2, 12))
            ttkb.Button(bbtns, text=tr("确定"), command=on_bok,
                        bootstyle=SUCCESS).pack(side=RIGHT, padx=4)
            ttkb.Button(bbtns, text=tr("取消"), command=ww.destroy,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT)

        def add_bolt_ref_row():
            if not spec_var.get():
                messagebox.showinfo(tr("等级管理"), tr("请先新建等级"),
                                    parent=w)
                return
            bolt_ref_dialog(None)

        def edit_bolt_ref_row():
            sel = bolt_tree.selection()
            if sel:
                bolt_ref_dialog(bolt_refs_cache[int(sel[0])])

        def del_bolt_ref_row():
            sel = bolt_tree.selection()
            if not sel:
                return
            if len(sel) > 1 and not messagebox.askyesno(
                    tr("等级管理"),
                    tr("删除选中的 {n} 条螺栓表引用？").format(n=len(sel)),
                    parent=w):
                return
            for iid in sel:
                specs.remove_bolt_ref(bolt_refs_cache[int(iid)].ref_id)
            notify()
            refresh_bolt_refs()

        bbtns2 = ttkb.Frame(w)
        bbtns2.pack(fill=X, padx=10, pady=(2, 6))
        ttkb.Button(bbtns2, text=tr("添加螺栓表"), command=add_bolt_ref_row
                    ).pack(side=LEFT, padx=2)
        ttkb.Button(bbtns2, text=tr("编辑范围"), command=edit_bolt_ref_row
                    ).pack(side=LEFT, padx=2)
        ttkb.Button(bbtns2, text=tr("删除"), command=del_bolt_ref_row,
                    bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)

        def refresh_refs():
            ref_tree.delete(*ref_tree.get_children())
            refs_cache[:] = specs.spec_refs(spec_var.get())
            for i, ref in enumerate(refs_cache):
                ref_tree.insert("", END, iid=str(i), values=(
                    ref.category,
                    ref.rating or tr("（未分配）"),
                    ref.range_text(bound_unit()), ref.connection,
                    ref.bolt_ref, ref.skey, ref.description))

        def refresh_specs(keep=None):
            names = specs.specs()
            spec_combo.config(values=names)
            if keep in names:
                spec_var.set(keep)
            elif not spec_var.get() in names:
                spec_var.set(names[0] if names else "")
            refresh_refs()
            refresh_bolt_refs()

        def new_spec():
            name = simpledialog.askstring(
                tr("新建等级"),
                tr("等级名称（即 PCF 的 PIPING-SPEC）："), parent=w)
            if name:
                if not specs.add_spec(name):
                    messagebox.showwarning(tr("等级管理"),
                                           tr("等级已存在"), parent=w)
                    return
                # 支管表默认铺底（2027-01-02 定稿）：等径格=三通、
                # 异径格=全选；口径取绑定元件库管径表
                tgt = bound_lib()
                if tgt is not None:
                    if not tgt.items:
                        tgt.load()
                    specs.branch_init_default(name.strip(),
                                              tgt.bores())
                notify()
                refresh_specs(keep=name.strip())

        def del_spec():
            name = spec_var.get()
            if name and messagebox.askyesno(
                    tr("等级管理"),
                    tr("删除等级 {n}？（元件库不受影响）").format(n=name),
                    parent=w):
                specs.delete_spec(name)
                notify()
                refresh_specs()

        branch_win = [None]   # 支管表编辑窗引用（可选口径改动后联动重开）

        def open_branch_table():
            name = spec_var.get()
            if not name:
                messagebox.showinfo(tr("支管表"), tr("请先新建等级"),
                                    parent=w)
                return
            tgt = bound_lib()
            if tgt is None:
                messagebox.showwarning(
                    tr("支管表"),
                    tr("绑定元件库「{n}」不存在——请先改绑").format(
                        n=specs.comp_lib), parent=w)
                return
            if not tgt.items:
                tgt.load()
            if branch_win[0] is not None and branch_win[0].winfo_exists():
                branch_win[0].destroy()
            branch_win[0] = self._branch_table_dialog(w, specs, tgt, name)

        def edit_spec_bores():
            """等级可选口径清单（2027-01-02 定稿「口径范围再限制一个范围，
            选料与支管表共用」）：勾选集合存等级 meta；全不勾=不限。"""
            name = spec_var.get()
            if not name:
                messagebox.showinfo(tr("可选口径"), tr("请先新建等级"),
                                    parent=w)
                return
            tgt = bound_lib()
            if tgt is None:
                messagebox.showwarning(
                    tr("可选口径"),
                    tr("绑定元件库「{n}」不存在——请先改绑").format(
                        n=specs.comp_lib), parent=w)
                return
            if not tgt.items:
                tgt.load()
            checked = set(specs.spec_bores(name))
            ww = ttkb.Toplevel(w)
            ww.title(tr("可选口径 · {n}").format(n=name))
            ww.transient(w)
            ww.grab_set()
            ww.resizable(False, False)
            ttkb.Label(ww, text=tr("勾选=该等级可用口径（选料与支管表"
                                   "共用）；全部取消=不限（用引用范围"
                                   "全集）："),
                       wraplength=420, justify=LEFT).pack(
                anchor=W, padx=12, pady=(10, 4))
            gridf = ttkb.Frame(ww)
            gridf.pack(padx=12)
            vars_ = {}
            all_bores = sorted(tgt.bores())
            for i, b in enumerate(all_bores):
                v = tk.BooleanVar(value=round(b, 1) in checked)
                vars_[round(b, 1)] = v
                ttkb.Checkbutton(gridf, text=bore_label(b, tgt.unit),
                                 variable=v).grid(
                    row=i // 10, column=i % 10, sticky=W, padx=4, pady=1)

            def set_all(state):
                for v in vars_.values():
                    v.set(state)
            selrow = ttkb.Frame(ww)
            selrow.pack(pady=(6, 0))
            ttkb.Button(selrow, text=tr("全选"),
                        command=lambda: set_all(True)).pack(side=LEFT,
                                                            padx=4)
            ttkb.Button(selrow, text=tr("清空"),
                        command=lambda: set_all(False)).pack(side=LEFT,
                                                             padx=4)

            def on_ok():
                picked = {b for b, v in vars_.items() if v.get()}
                specs.set_spec_bores(name, sorted(picked))
                # 支管表跟随（2027-01-02 定稿「加管径=新加空行空列；少
                # 管径=删除行列」）：主径/支径越出清单的组合整格删除；
                # 全不勾=不限=不动数据
                specs.prune_branch_table(name, picked)
                ww.destroy()
                notify()
                if branch_win[0] is not None and \
                        branch_win[0].winfo_exists():
                    branch_win[0].destroy()
                    open_branch_table()   # 轴跟随新清单重开
            brow = ttkb.Frame(ww)
            brow.pack(pady=(6, 12))
            ttkb.Button(brow, text=tr("确定"), command=on_ok,
                        bootstyle=PRIMARY).pack(side=LEFT, padx=6)
            ttkb.Button(brow, text=tr("取消"),
                        command=ww.destroy).pack(side=LEFT, padx=6)

        # 等级操作按钮与等级下拉同排（原挤在库行，整理后紧贴等级区）
        ttkb.Button(row2, text=tr("新建等级..."),
                    command=new_spec).pack(side=LEFT, padx=(10, 2))
        ttkb.Button(row2, text=tr("删除等级"), command=del_spec,
                    bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)
        ttkb.Button(row2, text=tr("支管表..."),
                    command=open_branch_table).pack(side=LEFT, padx=2)
        ttkb.Button(row2, text=tr("可选口径..."),
                    command=edit_spec_bores).pack(side=LEFT, padx=2)

        def ref_dialog(ref=None):
            """添加/编辑引用行：声明式（类别+压力等级+口径范围）——
            不绑定元件套，展开时按声明从**绑定元件库**动态取件"""
            tgt = bound_lib()
            if tgt is None:
                messagebox.showwarning(
                    tr("等级管理"),
                    tr("绑定元件库「{n}」不存在——请先改绑").format(
                        n=specs.comp_lib), parent=w)
                return
            if not tgt.items:
                tgt.load()
            ww = ttkb.Toplevel(w)
            ww.title(tr("编辑引用") if ref else tr("添加引用"))
            ww.transient(w)
            ww.grab_set()
            ww.resizable(False, False)
            cat_var = tk.StringVar(value=ref.category if ref else "")
            rating_var = tk.StringVar(
                value=(ref.rating or tr("（未分配）")) if ref
                else tr("（未分配）"))
            min_var = tk.StringVar(
                value=f"{ref.bore_min:g}" if ref and ref.bore_min else "")
            max_var = tk.StringVar(
                value=f"{ref.bore_max:g}" if ref and ref.bore_max else "")
            conn_var = tk.StringVar(
                value=ref.connection if ref else "")
            skey_var = tk.StringVar(value=ref.skey if ref else "")
            desc_var2 = tk.StringVar(value=ref.description if ref else "")
            # 参照法兰等级：端面 FL/WA 的引用按某压力等级法兰的螺栓孔
            # 数量计算（「添加螺栓」功能的计算依据；空=不指定）
            bolt_ref_var = tk.StringVar(value=ref.bolt_ref if ref else "")
            f = ttkb.Frame(ww)
            f.pack(fill=BOTH, expand=True, padx=14, pady=(12, 4))

            def row(i, label, widget):
                ttkb.Label(f, text=label).grid(row=i, column=0, sticky=W,
                                               pady=3, padx=(0, 8))
                widget.grid(row=i, column=1, sticky=EW, pady=3)

            def refresh_ratings(*_a):
                cat = cat_var.get()
                ratings = sorted({(m.rating or tr("（未分配）"))
                                  for m in tgt.items
                                  if m.category == cat}) if cat else []
                if tr("（未分配）") not in ratings:
                    ratings.insert(0, tr("（未分配）"))
                # 添加流程自动选第一个实测等级；编辑回显值（实测等级）
                # 不会被覆盖；编辑「未分配」声明保持不动（否则打开即被
                # 静默改写）；「未分配」声明须手动点选
                real = [r for r in ratings if r != tr("（未分配）")]
                if rating_var.get() not in real:
                    if ref is not None and not ref.rating:
                        rating_var.set(tr("（未分配）"))
                    else:
                        rating_var.set(real[0] if real
                                       else tr("（未分配）"))
                rating_combo.config(values=ratings)

            row(0, tr("类型"), ttkb.Combobox(
                f, textvariable=cat_var, state="readonly",
                values=list(CATEGORIES)))
            row(1, tr("压力等级"), ttkb.Combobox(
                f, textvariable=rating_var, state="readonly", width=16))
            row(2, tr("口径范围下限") + f" {unit_suffix()}",
                _numeric_entry(f, min_var, width=10))
            row(3, tr("口径范围上限") + f" {unit_suffix()}",
                _numeric_entry(f, max_var, width=10))
            row(4, tr("端口类型（BW/FL/SW…）"), ttkb.Entry(
                f, textvariable=conn_var, width=10))
            row(5, tr("SKEY（空=类别缺省）"), ttkb.Entry(
                f, textvariable=skey_var, width=16))
            row(6, tr("零件描述"), ttkb.Entry(
                f, textvariable=desc_var2, width=46))
            row(7, tr("参照法兰等级（FL/WA 端面）"), ttkb.Combobox(
                f, textvariable=bolt_ref_var, width=16))
            f.columnconfigure(1, weight=1)
            rating_combo = f.grid_slaves(row=1, column=1)[0]
            bolt_combo = f.grid_slaves(row=7, column=1)[0]

            def refresh_bolt_ref(*_a):
                """参照法兰等级下拉：值=绑定库压力等级全集（声明∪已用，
                法兰行等级必在其中）；端面 FL/WA 才启用，否则禁用置空。"""
                bolt_combo.config(values=[""] + tgt.ratings())
                if conn_var.get().strip().upper() in ("FL", "WA"):
                    bolt_combo.state(["!disabled"])
                else:
                    bolt_combo.state(["disabled"])
                    bolt_ref_var.set("")
            conn_var.trace_add("write", refresh_bolt_ref)
            cat_var.trace_add("write", refresh_ratings)
            refresh_ratings()
            refresh_bolt_ref()

            def on_ok():
                cat = cat_var.get().strip()
                if not cat:
                    messagebox.showwarning(tr("等级管理"),
                                           tr("请选择元件类型"), parent=ww)
                    return
                rt = rating_var.get()
                rt = "" if rt == tr("（未分配）") else rt
                try:
                    lo = float(min_var.get() or 0)
                    hi = float(max_var.get() or 0)
                except ValueError:
                    messagebox.showwarning(tr("等级管理"),
                                           tr("范围必须是数字"), parent=ww)
                    return
                if lo < 0 or hi < 0:
                    messagebox.showwarning(tr("等级管理"),
                                           tr("范围必须是不小于 0 的数字"),
                                           parent=ww)
                    return
                if lo > 0 and hi > 0 and lo > hi:
                    messagebox.showwarning(tr("等级管理"),
                                           tr("口径范围下限不能大于上限"),
                                           parent=ww)
                    return
                if ref:
                    try:
                        specs.update_ref(ref.ref_id, cat, rt, lo, hi,
                                         conn_var.get().strip().upper(),
                                         skey_var.get().strip(),
                                         desc_var2.get().strip(),
                                         bolt_ref_var.get()
                                         .strip().upper())
                    except ValueError as exc:
                        messagebox.showwarning(tr("等级管理"), str(exc),
                                               parent=ww)
                        return
                elif not specs.add_ref(spec_var.get(), cat, rt, lo, hi,
                                       conn_var.get().strip().upper(),
                                       skey_var.get().strip(),
                                       desc_var2.get().strip(),
                                       bolt_ref=bolt_ref_var.get()
                                       .strip().upper()):
                    messagebox.showwarning(
                        tr("等级管理"),
                        tr("该类别该等级在本等级已有声明"), parent=ww)
                    return
                notify()
                refresh_refs()
                ww.destroy()
            btns2 = ttkb.Frame(ww)
            btns2.pack(fill=X, padx=14, pady=(2, 12))
            ttkb.Button(btns2, text=tr("确定"), command=on_ok,
                        bootstyle=SUCCESS).pack(side=RIGHT, padx=4)
            ttkb.Button(btns2, text=tr("取消"), command=ww.destroy,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=RIGHT)

        spec_combo.config(postcommand=refresh_specs)
        refresh_lib_combo()
        bind_var.set(specs.comp_lib)    # 取自元件库只读显示
        refresh_specs()

    def _open_pipeline_builder(self):
        """管线建模弹窗（定稿交互）：等级→大端管径→(小端)→零件三级选料；
        管件选放置端点+方向（固定尺寸取元件库），直管输长度；右侧实时
        只读预览；生成 PCF 前连通校验+写盘闭环对拍"""
        from pcf.render import SceneModel
        from pcf.editor import (ALL_SPEC, ChainCap, ChainError, ChainItem,
                                ChainModel, ComponentsLibrary, OpenEnd,
                                SpecsLibrary, bore_label, bore_value,
                                build_chain, chain_from_json, chain_to_json,
                                component_lib_path, create_component_lib,
                                create_spec_lib, data_dir, elbow_radius,
                                list_component_libs, list_spec_libs,
                                open_ends, ortho_examples, port_mates_ok,
                                spec_lib_path, tee_c, tee_m, vec_label)
        from pcf.writer import build_document, save_chain

        dlg = getattr(self, "_builder_dialog", None)
        if dlg is not None and dlg.winfo_exists():
            dlg.deiconify()
            dlg.lift()
            dlg.focus_set()
            return
        # 会话自动保存（2026-12-30）：refresh 尾随落盘，重开询问恢复。
        # 存档在库装载前读——用户确认恢复才把库名切回（库已删/改名则留
        # 在当前库：items 是全字段快照，不依赖库）
        saved = None
        try:
            with open(_autosave_path(), "r", encoding="utf-8") as fh:
                d = json.load(fh)
            if isinstance(d, dict) and isinstance(d.get("items"), list) \
                    and d["items"]:
                saved = d
        except (OSError, ValueError):
            saved = None
        resume = False
        if saved is not None:
            resume = messagebox.askyesno(
                tr("管线建模"),
                tr("检测到未完成的建模进度（{n} 件）。\n恢复继续？").format(
                    n=len(saved["items"])),
                parent=self.root)
            if resume:
                cl = saved.get("clib") or ""
                if cl and any(n == cl for n, _f in list_component_libs()):
                    self._select_lib_name("components", cl)
                sl = saved.get("slib") or ""
                if sl and any(n == sl for n, _f in list_spec_libs()):
                    self._select_lib_name("specs", sl)
        self._ensure_default_libs()
        comps = ComponentsLibrary(
            component_lib_path(self._current_lib_name("components")),
            name=self._current_lib_name("components"))
        try:
            comps.load()
        except Exception as exc:
            messagebox.showerror(tr("管线建模"), str(exc), parent=self.root)
            return
        spec_name = self._current_lib_name("specs")
        specs = SpecsLibrary(path=spec_lib_path(spec_name),
                             name=spec_name)

        def bind_comp_libs(target):
            """等级库绑全元件库映射：跨库引用展开时按名解析。"""
            for n, _f in list_component_libs():
                try:
                    cl = ComponentsLibrary(component_lib_path(n), name=n)
                    cl.load()
                except Exception:
                    continue
                target.libs[n] = cl
        bind_comp_libs(specs)
        specs.comps = comps
        dlg = ttkb.Toplevel(self.root)
        self._builder_dialog = dlg
        dlg.title(tr("管线建模"))
        dlg.transient(self.root)
        dlg.geometry("480x640+60+40")   # 窄面板：预览走主窗口预览区

        st = {"items": [], "placed": None, "error": "", "doc": None,
              "job": 0, "caps": [], "tap_active": None}
        ref_var = tk.StringVar(value="2105-NEW-00001")
        spec_field_var = tk.StringVar()
        sn_var = tk.StringVar(value="0")
        se_var = tk.StringVar(value="0")
        sz_var = tk.StringVar(value="0")
        spec_var = tk.StringVar(value=tr(ALL_SPEC))
        clib_var = tk.StringVar(value=comps.lib_name)
        slib_var = tk.StringVar(value=specs.lib_name)

        # --- 布局分区：Notebook 两页——建图面板（选料/放置/操作，常改）
        # + 建图设置（库/管线/起点方向，一条管线设一次） ---
        nb = ttkb.Notebook(dlg)
        nb.pack(fill=BOTH, expand=True, padx=8, pady=(8, 0))
        page_panel = ttkb.Frame(nb)
        page_setup = ttkb.Frame(nb)
        nb.add(page_panel, text=tr("建图面板"))
        nb.add(page_setup, text=tr("建图设置"))

        libf = ttkb.Frame(page_setup)
        libf.pack(fill=X, padx=4, pady=(8, 2))
        ttkb.Label(libf, text=tr("元件库")).pack(side=LEFT)
        clib_combo = ttkb.Combobox(libf, textvariable=clib_var,
                                   state="readonly", width=12)
        clib_combo.pack(side=LEFT, padx=(4, 0))
        ttkb.Label(libf, text=tr("等级库")).pack(side=LEFT, padx=(10, 0))
        slib_combo = ttkb.Combobox(libf, textvariable=slib_var,
                                   state="readonly", width=12)
        slib_combo.pack(side=LEFT, padx=(4, 0))

        def rebuild_bolts():
            """等级库/螺栓表修改后手动重建全部螺栓：bolt_lookup 实时查
            库，重跑文档构建即按最新螺栓表引用落库（链不变不会自动刷，
            这里给一个显式触发点）。"""
            if st["placed"] is None:
                messagebox.showinfo(tr("管线建模"),
                                    st["error"] or tr("请先放置元件"),
                                    parent=dlg)
                return
            refresh()

        boltf = ttkb.Frame(page_setup)
        boltf.pack(fill=X, padx=4, pady=(2, 2))
        ttkb.Button(boltf, text=tr("重新生成螺栓"),
                    command=rebuild_bolts).pack(side=LEFT)
        ttkb.Label(boltf,
                   text=tr("（等级库/螺栓表修改后，重刷全部法兰螺栓）"),
                   bootstyle=SECONDARY).pack(side=LEFT, padx=6)

        # --- 规格组（2026-12-29 两步定稿）：字段集**动态**取图框设置标题
        # 栏的管线级字段（排除 PROJECT/JOB/DRAWING NO./LINE/DATE/SHEET/
        # REV 七个图级键——四 SPEC 种子+用户自加键都进），值预填图框设置
        # 值作**管线默认**（写管线头+每件兜底）；保温层改零件级属性（属
        # 性框勾选），面板不再放管线级开关；可下拉的四键=PIPING-SPEC（恒
        # 取当前等级库等级名）+保温/油漆/伴热（面板「规格候选...」配置的
        # 候选表，2026-12-29 自出图设置迁入建图侧）---
        _TITLE_FIXED_KEYS = frozenset((
            "PROJECT", "JOB", "DRAWING NO.", "LINE", "DATE", "SHEET", "REV"))

        def _title_spec_fields() -> list[tuple[str, str]]:
            """(键, 预填值) 动态字段集：各幅面标题栏字段并集，首个非空值
            优先；空集回退四 SPEC 种子（无图框设置时保底）。"""
            keys: list[tuple[str, str]] = []
            try:
                papers = self.render_settings.get("layout", {}) \
                    .get("papers", {})
                for pk in sorted(papers):
                    for tf in papers[pk].get("title_fields") or []:
                        k = (tf.get("key") or "").strip().upper()
                        if not k or k in _TITLE_FIXED_KEYS:
                            continue
                        v = (tf.get("value") or "").strip()
                        hit = next((x for x in keys if x[0] == k), None)
                        if hit is None:
                            keys.append((k, v))
                        elif not hit[1] and v:
                            keys[keys.index(hit)] = (k, v)
            except (AttributeError, TypeError):
                keys = []
            if not keys:
                keys = [("INSULATION-SPEC", ""), ("PAINTING-SPEC", ""),
                        ("TRACING-SPEC", ""), ("MISC-SPEC3", "")]
            return keys

        spec_keys = _title_spec_fields()

        def _spec_cands(key: str):
            """规格键 → 候选列表（None=纯文本输入）。PIPING-SPEC 实时取
            当前等级库等级名（换库即换候选，postcommand 重开下拉刷新）；
            保温/油漆/伴热取候选表（render_settings，面板「规格候选...」
            配置）。"""
            if key == "PIPING-SPEC":
                try:
                    return specs.specs()
                except Exception:
                    return None
            rs = {"INSULATION-SPEC": "insulation_specs",
                  "PAINTING-SPEC": "painting_specs",
                  "TRACING-SPEC": "tracing_specs"}.get(key)
            if not rs:
                return None
            v = self.render_settings.get(rs) or []
            return list(v) if v else None

        specf = ttkb.LabelFrame(
            page_setup, text=tr("规格组（管线默认，写入管线头与每件）"))
        specf.pack(fill=X, padx=4, pady=(6, 2))
        spec_vars: dict[str, tk.StringVar] = {}
        # 管线字段过多（>8 键）收进滚动子区：弹窗不再无限长高（同日定稿）
        spec_rows, spec_scrolled = _scroll_rows(specf, len(spec_keys))

        def _apply_cands(cb, key):
            vals = _spec_cands(key)
            if vals is not None and cb.winfo_exists():
                cb.configure(values=vals)

        for r, (key, val) in enumerate(spec_keys):
            ttkb.Label(spec_rows, text=key).grid(row=r, column=0, sticky=E,
                                                 padx=(6, 2), pady=1)
            var = tk.StringVar(value=val)
            spec_vars[key] = var
            cands = _spec_cands(key)
            if cands is not None:
                cb = ttkb.Combobox(spec_rows, textvariable=var, width=24,
                                   values=list(cands))
                # 每次展开下拉重取候选：PIPING-SPEC 跟随等级库切换、
                # 候选表编辑后即时生效（无需重开面板）
                cb.configure(postcommand=lambda cb=cb, k=key:
                             _apply_cands(cb, k))
                cb.grid(row=r, column=1, sticky=EW, padx=(0, 6), pady=1)
            else:
                ttkb.Entry(spec_rows, textvariable=var).grid(
                    row=r, column=1, sticky=EW, padx=(0, 6), pady=1)
        spec_rows.columnconfigure(1, weight=1)
        _spec_hint = ttkb.Label(
            specf, text=tr("空值不写行 · 保温 ON 随保温规格自动带出"),
            bootstyle=SECONDARY)
        if spec_scrolled:
            _spec_hint.pack(fill=X, padx=6, pady=(1, 3))
        else:
            _spec_hint.grid(row=len(spec_keys), column=0, columnspan=2,
                            sticky=W, padx=6, pady=(1, 3))

        def edit_spec_cands():
            """「规格候选...」（建图设置，2026-12-29 自出图设置迁入）：保
            温/油漆/伴热三张候选表逗号分隔编辑；PIPING-SPEC 不配——恒取
            当前等级库等级名。确定即写 render_settings+持久化，下拉经
            postcommand 即时刷新。"""
            w = ttkb.Toplevel(dlg)
            w.title(tr("规格候选"))
            w.transient(dlg)
            w.resizable(False, False)
            body = ttkb.Frame(w, padding=10)
            body.pack(fill=BOTH, expand=True)
            rs_keys = (("insulation_specs", tr("保温规格可选(逗号分隔):")),
                       ("painting_specs", tr("油漆规格可选(逗号分隔):")),
                       ("tracing_specs", tr("伴热规格可选(逗号分隔):")))
            cand_vars = {}
            for i, (rk, lab) in enumerate(rs_keys):
                ttkb.Label(body, text=lab, bootstyle=PRIMARY).grid(
                    row=i, column=0, sticky=W, padx=(0, 4))
                v = tk.StringVar(
                    value=", ".join(self.render_settings.get(rk) or []))
                cand_vars[rk] = v
                ttkb.Entry(body, textvariable=v, width=30).grid(
                    row=i, column=1, sticky=EW)
            body.columnconfigure(1, weight=1)
            ttkb.Label(body, text=tr("PIPING-SPEC 候选=当前等级库等级名，"
                                     "无需配置"),
                       bootstyle=SECONDARY).grid(
                row=len(rs_keys), column=0, columnspan=2,
                sticky=W, pady=(6, 0))

            def _cand_ok():
                for rk, v in cand_vars.items():
                    seen = []
                    for x in v.get().split(","):
                        x = x.strip()
                        if x and x not in seen:
                            seen.append(x)
                    self.render_settings[rk] = seen
                self._persist_settings()
                w.destroy()
            btns = ttkb.Frame(body)
            btns.grid(row=len(rs_keys) + 1, column=0, columnspan=2,
                      sticky=E, pady=(8, 0))
            ttkb.Button(btns, text=tr("确定"), command=_cand_ok,
                        bootstyle=SUCCESS).pack(side=LEFT, padx=4)
            ttkb.Button(btns, text=tr("取消"), command=w.destroy,
                        bootstyle=(SECONDARY, OUTLINE)).pack(side=LEFT)
            w.protocol("WM_DELETE_WINDOW", w.destroy)
            w.grab_set()
            w.wait_window()

        _cand_btn = ttkb.Button(specf, text=tr("规格候选..."),
                                bootstyle=(SECONDARY, OUTLINE),
                                command=edit_spec_cands)
        if spec_scrolled:
            _cand_btn.pack(fill=X, padx=6, pady=(1, 4))
        else:
            _cand_btn.grid(row=len(spec_keys) + 1, column=0, columnspan=2,
                           sticky=W, padx=6, pady=(1, 4))

        def spec_group_out():
            return {k: v.get().strip() for k, v in spec_vars.items()}

        def on_clib_change(*_a):
            nonlocal comps
            name = clib_var.get()
            if not name or name == comps.lib_name:
                return
            self._select_lib_name("components", name)
            new_comps = ComponentsLibrary(component_lib_path(name), name=name)
            try:
                new_comps.load()
            except Exception as exc:
                messagebox.showerror(tr("管线建模"), str(exc), parent=dlg)
                return
            # 单位变了而链上还有零件：已放零件的口径是按旧库单位录入的，
            # 换库后 UNITS-BORE 头会跟着新库走（MM 的 DN50 被写成 50"），
            # 必须先清空链（同一单位换库无影响，保留）
            if st["items"] and new_comps.unit != comps.unit:
                unit_txt = {"MM": tr("公制 DN"), "INCH": tr("英制英寸")}
                if not messagebox.askyesno(
                        tr("切换元件库"),
                        tr("元件库单位不同（{a} → {b}）：切换将清空当前已"
                           "放置的零件，继续？").format(
                            a=unit_txt.get(comps.unit, comps.unit),
                            b=unit_txt.get(new_comps.unit,
                                           new_comps.unit)),
                        parent=dlg):
                    self._select_lib_name("components", comps.lib_name)
                    clib_var.set(comps.lib_name)   # 同值短路不再递归
                    return
                st["items"].clear()
                st["caps"].clear()
            comps = new_comps
            specs.comps = comps
            bind_comp_libs(specs)
            on_spec_changed()
            refresh()

        def on_slib_change(*_a):
            nonlocal specs
            name = slib_var.get()
            if not name or (specs.lib_name == name and specs.specs()):
                return
            self._select_lib_name("specs", name)
            specs = SpecsLibrary(path=spec_lib_path(name), name=name)
            bind_comp_libs(specs)
            specs.comps = comps
            spec_var.set(tr(ALL_SPEC))
            on_spec_changed()

        def refresh_lib_combo():
            clib_combo.config(values=self._lib_names("components"))
            slib_combo.config(values=self._lib_names("specs"))
        clib_var.trace_add("write", on_clib_change)
        slib_var.trace_add("write", on_slib_change)

        infof = ttkb.Labelframe(page_setup, text=tr("管线"), padding=6)
        infof.pack(fill=X, padx=4, pady=(8, 2))
        ttkb.Label(infof, text=tr("管线号")).grid(row=0, column=0, sticky=W)
        ttkb.Entry(infof, textvariable=ref_var, width=20).grid(
            row=0, column=1, sticky=EW, padx=(4, 0))
        ttkb.Label(infof, text=tr("等级")).grid(row=0, column=2,
                                                sticky=W, padx=(12, 0))
        # 可输入：选已有等级联动选料；输入新名=自由 spec（仅写 PIPING-SPEC）
        # 等级管理入口在「建模」菜单（原面板「管理...」按钮移走）
        spec_combo = ttkb.Combobox(infof, textvariable=spec_var, width=18)
        spec_combo.grid(row=0, column=3, sticky=EW, padx=(4, 0))
        ttkb.Label(infof, text=tr("（选已有等级联动选料；输入新名=自由"
                                  " PIPING-SPEC）"),
                   bootstyle=SECONDARY).grid(row=1, column=0, columnspan=4,
                                             sticky=W, pady=(4, 0))
        infof.columnconfigure(1, weight=1)
        infof.columnconfigure(3, weight=1)

        startf = ttkb.Labelframe(page_setup, text=tr("起点与首段方向"),
                                 padding=6)
        startf.pack(fill=X, padx=4, pady=2)
        for j, (lbl, var, w) in enumerate((("N", sn_var, 9), ("E", se_var, 9),
                                           ("EL", sz_var, 9))):
            ttkb.Label(startf, text=lbl).grid(row=0, column=j * 2,
                                              padx=(10 if j else 0, 3))
            _numeric_entry(startf, var, width=w, negative=True).grid(
                row=0, column=j * 2 + 1)
        # 首段方向向量（三分量，仅比值有效）：正交填单轴 1/0/0，斜向如 1/1/0
        for j, (lbl, var, w) in enumerate((
                ("ΔN", sdn_var := tk.StringVar(value="1"), 7),
                ("ΔE", sde_var := tk.StringVar(value="0"), 7),
                ("ΔEL", sdel_var := tk.StringVar(value="0"), 7))):
            ttkb.Label(startf, text=lbl).grid(row=1, column=j * 2,
                                              padx=(10 if j else 0, 3),
                                              pady=(4, 0))
            _numeric_entry(startf, var, width=w, negative=True).grid(
                row=1, column=j * 2 + 1, pady=(4, 0))
        ttkb.Label(startf, text=tr("方向=向量比值（支持斜向）"),
                   bootstyle=SECONDARY).grid(row=1, column=6, padx=(8, 0),
                                             sticky=W)

        # --- 选料：等级 → 管径 → 零件（纵向单列，面板窄） ---
        matf = ttkb.Labelframe(page_panel,
                               text=tr("选料（等级 → 管径 → 零件）"),
                               padding=6)
        matf.pack(fill=X, padx=4, pady=(8, 2))
        bore_var = tk.StringVar()
        ttkb.Label(matf, text=tr("管径")).grid(row=0, column=0, sticky=W)
        bore_combo = ttkb.Combobox(matf, textvariable=bore_var,
                                   state="readonly", width=10)
        bore_combo.grid(row=0, column=1, sticky=EW, padx=(4, 0))
        bore2_var = tk.StringVar(value=tr("全部"))
        ttkb.Label(matf, text=tr("小端")).grid(row=0, column=2,
                                               sticky=W, padx=(8, 0))
        bore2_combo = ttkb.Combobox(matf, textvariable=bore2_var,
                                    state="readonly", width=10)
        bore2_combo.grid(row=0, column=3, sticky=W, padx=(4, 0))
        parts_cache: list = []
        # 高度 12：下方描述行删除后空间全给列表（定稿 2026-12-28「生成
        # 按钮上还有空间就继续加长」）
        parts_list = tk.Listbox(matf, height=12, exportselection=False)
        parts_list.grid(row=1, column=0, columnspan=4, sticky=EW, pady=(4, 0))
        matf.columnconfigure(1, weight=1)

        def members_now():
            # 元件库弹窗是独立实例直接写 DB：每次选料实时重载
            try:
                comps.load()
            except Exception:
                pass
            s = spec_var.get()
            names = set(specs.specs())
            # 选料必须经过等级库（定稿 2026-12-27「从等级库里获取全部
            # 元件」）：SKEY 存等级引用行、元件库不存——直出元件库的件
            # 查不到符号（无 SKEY 阀手绘领结）。「全部等级」=聚合所有
            # 等级展开去重（料号/口径/端面/SKEY 同才并）；自由输入的新
            # 等级名等级库还没有：仍按元件库选料过渡（仅写 PIPING-SPEC）
            if s == tr(ALL_SPEC):
                # 复查修复：等级库一个等级都没有时按元件库选料过渡
                # （与自由等级名同口径）——原实现恒空，下拉/列表死端
                if not names:
                    return list(comps.items)
                seen: set = set()
                out = []
                for name in names:
                    for m in specs.members_for_spec(name):
                        # 去重键（复查修复补 rating/root_conn）：同料号同
                        # 口径异根端法兰（BW/SW）不被塌缩成一条
                        key = (m.category, m.item_code, round(m.bore, 1),
                               round(m.bore2, 1), m.connection, m.skey,
                               m.rating, (m.root_conn or "").upper())
                        if key not in seen:
                            seen.add(key)
                            out.append(m)
                return out
            if s not in names:
                return list(comps.items)
            return specs.members_for_spec(s)

        def refresh_bores():
            s = spec_var.get()
            if s == tr(ALL_SPEC) or s not in specs.specs():
                bores = sorted({m.bore for m in members_now()})
            else:
                bores = specs.allowed_bores(s)
            bore_combo.config(
                values=[bore_label(b, comps.unit) for b in bores])
            bore_var.set(bore_label(bores[0], comps.unit) if bores else "")
            refresh_parts()

        def refresh_parts(*_):
            try:
                b = bore_value(bore_var.get())
            except ValueError:
                b = -1.0
            all_b2 = sorted({round(m.bore2, 1) for m in members_now()
                             if abs(m.bore - b) < 0.05 and m.bore2})
            sel_b2 = bore2_var.get()
            b2_labels = ([tr("全部")]
                         + [bore_label(v, comps.unit) for v in all_b2])
            bore2_combo.config(values=b2_labels)
            if sel_b2 not in b2_labels:
                bore2_var.set(tr("全部"))
                sel_b2 = tr("全部")
            try:
                b2 = (bore_value(sel_b2) if sel_b2 != tr("全部") else None)
            except ValueError:
                b2 = None
            parts_cache[:] = [
                m for m in members_now()
                if abs(m.bore - b) < 0.05
                and (b2 is None or abs(m.bore2 - b2) < 0.05)]
            parts_list.delete(0, END)
            for mi in parts_cache:
                # 套名不显示（定稿 2026-12-27：分组概念已由压力等级 tab
                # 承担，套=等级名，显示纯冗余）；行内容=描述（定稿
                # 2026-12-28「料号改描述」）；压力等级非空时尾注——同套
                # 同口径不同根端面的法兰靠占位等级（FLANGE 1/2）区分
                label = f"[{mi.category}] {mi.description}"
                if mi.rating:
                    label += f"（{mi.rating}）"
                parts_list.insert(END, label)
            if parts_cache:
                parts_list.selection_set(0)
            refresh_turn()

        def sel_part():
            sel = parts_list.curselection()
            return parts_cache[sel[0]] if sel else None

        bore_combo.bind("<<ComboboxSelected>>", refresh_parts)
        bore2_combo.bind("<<ComboboxSelected>>", refresh_parts)
        parts_list.bind("<<ListboxSelect>>", lambda _e: refresh_turn())

        def on_spec_changed():
            """等级库变化（管理弹窗操作后）：刷新等级下拉与选料列表"""
            spec_combo.config(values=[tr(ALL_SPEC)] + specs.specs())
            refresh_bores()

        # --- 放置：端点 + 方向/长度 ---
        placef = ttkb.Labelframe(page_panel, text=tr("放置"), padding=6)
        placef.pack(fill=X, padx=4, pady=2)
        # 放置目标不用下拉：在预览里点零件端点的橙色 ○ 标记选
        # 「继续画管」切换；这里只读显示当前目标
        end_var = tk.StringVar()
        end_label_var = tk.StringVar()
        ttkb.Label(placef, text=tr("放置到")).grid(row=0, column=0,
                                                   sticky=W)
        ttkb.Label(placef, textvariable=end_label_var,
                   bootstyle=INFO).grid(row=0, column=1, sticky=W,
                                        padx=(4, 0))
        # 零件参考端：零件起点/终点贴放置点（变径类=大小端调换+偏心落差
        # 侧反转；对称件无差异）。有腿零件（三通/三通式阀，2026-12-28
        # 定稿「腿1/腿2/腿3 三选」）：腿1=入口、腿2=直通末端（主管轴反
        # 转）、腿3=支管口贴点（主管垂直延伸）。
        # 变量名 flip_var——不可叫 ref_var（管线号输入框同名会覆盖闭包）
        REF_START, REF_END = tr("零件起点"), tr("零件终点")
        LEG1, LEG2, LEG3 = tr("腿1(入口)"), tr("腿2(末端)"), tr("腿3(支管口)")
        ttkb.Label(placef, text=tr("参考端")).grid(row=0, column=2,
                                                   sticky=W, padx=(10, 0))
        flip_var = tk.StringVar(value=REF_START)
        ref_combo = ttkb.Combobox(placef, textvariable=flip_var,
                                  state="readonly", width=12,
                                  values=[REF_START, REF_END])
        ref_combo.grid(row=0, column=3, sticky=EW, padx=(4, 0))
        ttkb.Label(placef, text=tr("直管长度(mm)")).grid(row=1, column=0,
                                                        sticky=W,
                                                        pady=(4, 0))
        len_var = tk.StringVar(value="500")
        _numeric_entry(placef, len_var, width=9).grid(
            row=1, column=1, sticky=W, padx=(4, 0), pady=(4, 0))
        ttkb.Label(placef, text=tr("转角(°)")).grid(row=1, column=2,
                                                       sticky=W,
                                                       padx=(10, 0),
                                                       pady=(4, 0))
        # 转角共用一个输入（定稿 2026-12-27「都在一个地方填角度」）：
        # 弯头/弯管出腿、三通/支管台支管绕主管轴旋转都在这里填——放置
        # 时按元件落到 angle 或 branch_angle（同一 0° 基准：水平管朝上、
        # 立管朝东，右手定则正方向）
        angle_var = tk.StringVar(value="90")
        turn_sig = [None]   # 上次选中零件的转角签名（切换重置转角框防残留）
        angle_entry = _numeric_entry(placef, angle_var, width=9,
                                     negative=True)
        angle_entry.grid(row=1, column=3, sticky=W, padx=(4, 0), pady=(4, 0))
        ttkb.Label(placef, text=tr("弯管倍率(D,空=直管)")).grid(
            row=2, column=0, sticky=W)
        bend_var = tk.StringVar()
        bend_entry = _numeric_entry(placef, bend_var, width=9)
        bend_entry.grid(row=2, column=1, sticky=W, padx=(4, 0))
        # 弯管倍率填值/清空即重算放置提示（直管弯管形态要转角输入）；
        # R=倍率×实际外径（od 查管径表，未录时放置报错）
        bend_var.trace_add("write", lambda *_a: refresh_turn())
        # 支管台/支撑点/TAP 全部预览驱动（2026-12-30 定稿「都从预览里
        # 上，不加到面板里」）：预览点直管段弹统一菜单（挂支管台/加
        # 支撑点/放 TAP/属性）；点支管台零件弹菜单（根部引 TAP/属性）。
        # 面板只留转角框（TAP 出管方位/支管方位共用）与放置提示行
        # 端点装饰（管口/接图线）与「继续画管」都走预览点选：开放端口
        # 在预览画橙圈标记，单击弹动作菜单；面板只留一行操作提示
        ttkb.Label(placef,
                   text=tr("开放端口：在预览里点橙色 ○ 标记"
                           "（继续画管／挂管口／接图线）"),
                   bootstyle=INFO).grid(row=4, column=0, columnspan=4,
                                        sticky=W, pady=(4, 0))
        dir_hint_var = tk.StringVar()
        ttkb.Label(placef, textvariable=dir_hint_var,
                   bootstyle=INFO).grid(row=5, column=0, columnspan=4,
                                        sticky=W, pady=(4, 0))
        placef.columnconfigure(1, weight=1)
        placef.columnconfigure(3, weight=1)
        ends_cache: list = []
        ends_all_cache: list = []     # 全部端点标记（含封死端）
        cap_ends_cache: list = []
        measure_from: list = [None]   # 测距态：第一端标签（None=未在测距）

        def tap_cancel():
            st["tap_active"] = None
            dir_hint_var.set(tr("已取消 TAP"))

        def arm_tap(idx: int, pos: float, root: bool):
            """armed TAP（2026-12-31 定稿「距离/偏移/端面/方向一个弹窗」）：
            宿主 #idx + 挂点距离 + 挂点垂向偏移（手填通用：正=垂直宿主
            轴 0° 基准方向（水平管=上、立管=东）、负=反向、0=正中间）
            + 引出端面码 + 方向 ΔN/ΔE/ΔEL（任意向量）一个弹窗确认——
            预览不按比例，鼠标点击只选宿主，距离/偏移必须键入（点击投
            影仅作距离预填）；根部（支管台宿主）与中心类宿主距离固定
            无效。确认后下一次「放置」按 TAP 引管落库（转角框不参与，
            方向已随弹窗锁定）。"""
            from pcf.editor import basis_for, rotate_about
            hp = st["placed"][idx]
            # 方向预填：支管台宿主=沿支口方向（延续支管台出管）；直管宿
            # 主=绕管轴 90° 方位（旧默认）——弹窗里都可改成任意向量
            if root and hp.branch_vec is not None:
                dv = tuple(float(v) for v in hp.branch_vec)
            else:
                ax = tuple(float(v) for v in hp.in_vec)
                dv = rotate_about(ax, basis_for(ax), 90.0)
            dv = tuple(0.0 if abs(v) < 1e-9 else v for v in dv)
            win = ttkb.Toplevel(dlg)
            win.title(tr("TAP 引出参数"))
            win.transient(dlg)
            win.resizable(False, False)
            f = ttkb.Frame(win, padding=10)
            f.pack(fill=BOTH, expand=True)
            hcat = hp.item.material.category
            span = (hp.item.length if hcat in ("PIPE", "PIPE-FIXED")
                    and hp.item.bend_radius <= 0 else None)
            d_var = tk.StringVar(value=f"{min(max(pos, 0.0), span):g}"
                                 if span is not None else "0")
            o_var = tk.StringVar(value="0")
            c_var = tk.StringVar(value="PL")
            n_var = tk.StringVar(value=f"{dv[1]:g}")
            e_var = tk.StringVar(value=f"{dv[0]:g}")
            el_var = tk.StringVar(value=f"{dv[2]:g}")

            def on_ok():
                try:
                    dd = float(d_var.get() or 0)
                    oo = float(o_var.get() or 0)
                    dn = float(n_var.get() or 0)
                    de = float(e_var.get() or 0)
                    dl = float(el_var.get() or 0)
                except ValueError:
                    messagebox.showerror(
                        tr("错误"), tr("挂点距离/偏移/方向需为数字"),
                        parent=win)
                    return
                if dn == 0 and de == 0 and dl == 0:
                    messagebox.showerror(
                        tr("错误"), tr("方向向量不能全为 0"), parent=win)
                    return
                if dd < 0:
                    messagebox.showerror(
                        tr("错误"), tr("挂点距离不能为负"), parent=win)
                    return
                cc = (c_var.get() or "").strip().upper() or "PL"
                # 世界坐标 (x,y,z)=(E,N,EL)：ΔN→y、ΔE→x（轴序对齐同起点）
                st["tap_active"] = (idx, dd, cc, (de, dn, dl), oo)
                where = (tr("根部") if root else
                         tr("距段起点 {d:g} mm").format(d=dd)
                         if span is not None else tr("件中点"))
                dir_hint_var.set(tr(
                    "TAP 已就绪：#{n} {w}（端面 {c}，方向 ΔN={dn:g} "
                    "ΔE={de:g} ΔEL={dl:g}）——选件点「放置」；"
                    "再点其他位置可改挂点").format(
                    n=idx + 1, w=where, c=cc, dn=dn, de=de, dl=dl))
                win.destroy()

            ttkb.Label(f, text=tr("挂点距离(mm)")).grid(
                row=0, column=0, sticky=W, padx=(0, 4), pady=2)
            dent = _numeric_entry(f, d_var, width=10)
            dent.grid(row=0, column=1, sticky=W, pady=2)
            if span is None:
                dent.config(state=DISABLED)
            ttkb.Label(f, text=tr("挂点偏移(mm)")).grid(
                row=1, column=0, sticky=W, padx=(0, 4), pady=2)
            oent = _numeric_entry(f, o_var, width=10, negative=True)
            oent.grid(row=1, column=1, sticky=W, pady=2)
            if root:
                oent.config(state=DISABLED)
            ttkb.Label(f, text=tr("端面码")).grid(
                row=2, column=0, sticky=W, padx=(0, 4), pady=2)
            ttkb.Entry(f, textvariable=c_var, width=10).grid(
                row=2, column=1, sticky=W, pady=2)
            ttkb.Label(f, text=tr("方向(向量)")).grid(
                row=3, column=0, sticky=W, padx=(0, 4), pady=2)
            vf = ttkb.Frame(f)
            vf.grid(row=3, column=1, sticky=W, pady=2)
            for lab, var in (("ΔN", n_var), ("ΔE", e_var),
                             ("ΔEL", el_var)):
                ttkb.Label(vf, text=lab).pack(side=LEFT, padx=(0, 2))
                _numeric_entry(vf, var, width=5, negative=True).pack(
                    side=LEFT, padx=(0, 6))
            bb = ttkb.Frame(f)
            bb.grid(row=4, column=0, columnspan=2, sticky=W, pady=(8, 0))
            ttkb.Button(bb, text=tr("确定"), command=on_ok,
                        bootstyle=SUCCESS).pack(side=LEFT)
            ttkb.Button(bb, text=tr("取消"),
                        command=win.destroy).pack(side=LEFT, padx=(8, 0))
            win.bind("<Return>", lambda _e: on_ok())
            win.bind("<Escape>", lambda _e: win.destroy())
            win.grab_set()
            f.focus_set()

        def pipe_menu(idx: int, dist: float, sx: int, sy: int):
            """预览点直管弹统一菜单（2026-12-30 定稿「支管台/支撑点/
            TAP 都从预览里上」）：挂支管台/加支撑点/放 TAP/属性。"""
            p = st["placed"][idx]
            olets = [mm for mm in parts_cache
                     if mm.category in ("OLET", "TEE-STUB")]
            m = tk.Menu(dlg, tearoff=0)
            m.add_command(label=tr("直管 #{n} {c} L={l:g}").format(
                n=idx + 1, c=p.item.material.item_code or "?",
                l=p.item.length), state="disabled")
            if olets:
                om_menu = tk.Menu(m, tearoff=0)
                for om in olets:
                    lab = "{d}（DN{b:g}{r}）".format(
                        d=om.description or om.item_code, b=om.bore,
                        r="→DN{:g}".format(om.bore2) if om.bore2 else "")
                    om_menu.add_command(
                        label=lab,
                        command=lambda mm=om: place_olet(mm, idx, dist))
                m.add_cascade(label=tr("挂支管台"), menu=om_menu)
            else:
                m.add_command(label=tr("（选料列表无支管台——先选等级/管径）"),
                              state="disabled")
            m.add_command(label=tr("加支撑点"),
                          command=lambda: support_pick(idx, dist))
            sups = [c for c in st["caps"]
                    if c.kind == "support" and c.owner == idx]
            if sups:
                del_menu = tk.Menu(m, tearoff=0)
                for c in sups:
                    del_menu.add_command(
                        label=f"{c.offset:g}mm · {c.skey or '-'} · "
                              f"{c.item_code or 'Pipe Support'}",
                        command=lambda cc=c: support_del(cc))
                m.add_cascade(label=tr("删除支撑点"), menu=del_menu)
            m.add_command(label=tr("放 TAP"),
                          command=lambda: arm_tap(idx, dist, False))
            if st.get("tap_active") is not None:
                m.add_command(label=tr("取消 TAP"), command=tap_cancel)
            m.add_separator()
            m.add_command(label=tr("属性"),
                          command=lambda: self._builder_show_props(idx))
            m.add_command(label=tr("取消"))
            try:
                m.tk_popup(sx, sy)
            finally:
                m.grab_release()

        def olet_tap_menu(idx: int, sx: int, sy: int):
            """预览点支管台零件弹菜单：根部引 TAP（挂点=挂点 centre）
            /属性。"""
            m = tk.Menu(dlg, tearoff=0)
            x = st["items"][idx]
            m.add_command(label=tr("支管台 #{n} {c}（DN{b:g}）").format(
                n=idx + 1, c=x.material.item_code or "OLET",
                b=x.material.bore), state="disabled")
            m.add_command(label=tr("根部放 TAP"),
                          command=lambda: arm_tap(idx, 0.0, True))
            m.add_separator()
            m.add_command(label=tr("属性"),
                          command=lambda: self._builder_show_props(idx))
            m.add_command(label=tr("取消"))
            try:
                m.tk_popup(sx, sy)
            finally:
                m.grab_release()

        def support_pick(idx: int, dist: float):
            """菜单「加支撑点」（2026-12-30 定稿「小窗直接确认」）：点
            选处沿段投影预填位置，六字段小窗确认即落库刷新；属性框支撑
            点区只留列表展示+删除，不再承担添加。"""
            span = st["placed"][idx].item.length
            d = round(min(max(dist, 0.0), span), 1)
            win = ttkb.Toplevel(dlg)
            win.title(tr("添加支撑点"))
            win.transient(dlg)
            win.resizable(False, False)
            f = ttkb.Frame(win, padding=10)
            f.pack(fill=BOTH, expand=True)
            soff_var = tk.StringVar(value=f"{d:g}")
            sskey_var = tk.StringVar()
            scode_var = tk.StringVar(value="Pipe Support")
            sdesc_var = tk.StringVar()
            sdir_var = tk.StringVar(value="DOWN")
            swei_var = tk.StringVar(value="0")

            def on_ok():
                try:
                    off = float(soff_var.get() or 0)
                    wei = float(swei_var.get() or 0)
                except ValueError:
                    messagebox.showerror(tr("错误"),
                                         tr("位置/重量需为数字"), parent=win)
                    return
                st["caps"].append(ChainCap(
                    owner=idx, kind="support", offset=max(off, 0.0),
                    skey=sskey_var.get().strip(),
                    item_code=scode_var.get().strip(),
                    desc=sdesc_var.get().strip(),
                    sup_dir=sdir_var.get().strip().upper() or "DOWN",
                    weight=max(wei, 0.0)))
                win.destroy()
                refresh()
                self.status_var.set(tr(
                    "支撑点已添加：零件 #{n} 距段起点 {d:g} mm"
                ).format(n=idx + 1, d=off))

            for r, (lab, var, wdt) in enumerate((
                    (tr("位置(mm)"), soff_var, 8),
                    (tr("管架符号"), sskey_var, 8),
                    (tr("料号"), scode_var, 12), (tr("描述"), sdesc_var, 12),
                    (tr("支撑方向"), sdir_var, 8), (tr("重量"), swei_var, 8))):
                ttkb.Label(f, text=lab).grid(
                    row=r // 3, column=(r % 3) * 2, sticky=W,
                    padx=(0, 2), pady=2)
                if var in (soff_var, swei_var):
                    ent = _numeric_entry(f, var, width=wdt)
                else:
                    ent = ttkb.Entry(f, textvariable=var, width=wdt)
                ent.grid(
                    row=r // 3, column=(r % 3) * 2 + 1, sticky=W,
                    padx=(0, 8), pady=2)
            bb = ttkb.Frame(f)
            bb.grid(row=2, column=0, columnspan=6, sticky=W, pady=(8, 0))
            ttkb.Button(bb, text=tr("添加"), command=on_ok,
                        bootstyle=SUCCESS).pack(side=LEFT)
            ttkb.Button(bb, text=tr("取消"), command=win.destroy).pack(
                side=LEFT, padx=(8, 0))
            win.bind("<Return>", lambda _e: on_ok())
            win.bind("<Escape>", lambda _e: win.destroy())
            win.grab_set()
            f.focus_set()

        def support_del(cap):
            """菜单「删除支撑点」：直删该条并刷新（2026-12-30 定稿：属
            性框支撑点区已删，增删全走预览菜单）。"""
            if cap in st["caps"]:
                st["caps"].remove(cap)
            refresh()
            self.status_var.set(tr("支撑点已删除"))

        def place_olet(mi: MaterialItem, idx: int, dist: float):
            """菜单选中的直管台挂上点击直管：挂点距离=点击投影预填，
            弹输入框可改；支口方位=转角框（与面板放置同语义）。"""
            span = st["placed"][idx].item.length
            d = simpledialog.askfloat(
                tr("挂点距离"),
                tr("距段起点(mm)（0~{s:g}）").format(s=span),
                parent=dlg,
                initialvalue=round(min(max(dist, 0.0), span), 1),
                minvalue=0.0, maxvalue=span)
            if d is None:
                return
            try:
                ba = float(angle_var.get())
            except ValueError:
                ba = 90.0
            st["items"].append(ChainItem(mi, branch_angle=ba,
                                         host=idx, host_pos=d))
            _ring_close()
            refresh()

        def make_chain():
            # 轴序对齐（2026-12-30 修正「ΔN/ΔE 标签与实际轴向错位」）：
            # UI 框按 N/E/EL 语义输入，链内/CO-ORDS 是 (x,y,z)=(东,北,上)
            # ——组装时 N→y、E→x（此前 (sn,se,sz) 直进 x,y 曾致 ΔN 落东轴）
            try:
                start = tuple(int(round(float(v.get() or 0)))
                              for v in (se_var, sn_var, sz_var))
            except ValueError:
                raise ChainError(tr("起点 N/E/EL 必须是数字"))
            # 首段方向：三分量向量优先（比值有效，支持斜向）；解析失败回退六轴
            try:
                sv = tuple(float(v.get() or 0)
                           for v in (sde_var, sdn_var, sdel_var))
            except ValueError:
                raise ChainError(tr("首段方向 ΔN/ΔE/ΔEL 必须是数字"))
            if any(sv):
                return ChainModel(start=start, start_vec=sv,
                                  items=list(st["items"]),
                                  caps=list(st["caps"]))
            return ChainModel(start=start, items=list(st["items"]),
                              caps=list(st["caps"]))

        def sel_end():
            name = end_var.get()
            for e in ends_cache:
                if e.label == name:
                    return e
            return None

        def refresh_cap_ends(chain=None):
            """开放端口查找表（预览点选用）：管线起点 + 全部开放端口
            （装饰是端点声明，起点被链头件拓扑占用后仍可挂——管口/
            接图线常在管线入口；封死端也在列以支持删除装饰）。"""
            items = []
            if st["items"] and chain is not None:
                v0 = chain.start_vec or (1.0, 0.0, 0.0)
                items.append(OpenEnd(pos=tuple(chain.start), vec=v0,
                                     owner=-1, kind="start",
                                     label=tr("管线起点")))
            items += [e for e in (ends_all_cache or [])]
            cap_ends_cache[:] = items

        def refresh_ends():
            # 起点非法（非数字）时 make_chain 抛 ChainError：这里必须容错——
            # refresh() 的 try 已捕获过一次，二次调用不再受保护
            chain_ok = None
            try:
                chain_ok = make_chain()
                all_ends = open_ends(chain_ok, st["placed"]) \
                    if st["placed"] is not None else []
            except ChainError:
                all_ends = []
            # 封死端（closed cap）不可续接（复查修复）：不进可放置的
            # ends_cache，但保留在 ends_all_cache 里供预览点选删装饰
            closed_keys = {(c.owner, c.on_branch) for c in st["caps"]
                           if c.kind == "closed"}
            ends_all_cache[:] = all_ends
            ends_cache[:] = [
                e for e in all_ends
                if (e.owner, e.kind == "branch") not in closed_keys]
            if ends_cache:
                if end_var.get() not in [e.label for e in ends_cache]:
                    end_var.set(ends_cache[-1].label)
            else:
                end_var.set("")
            end_label_var.set(end_var.get() or "—（预览里点橙色 ○ 选）")
            refresh_cap_ends(chain_ok)

        def sel_cap_end(label):
            """预览点选标记的标签 → 开放端口（起点或任意开放端口）。"""
            for e in cap_ends_cache:
                if e.label == label:
                    return e
            return None

        def measure_click(label):
            """预览端点标记的测距拦截（2026-12-29 定稿「弹窗+状态栏、
            不画连线、仅开放端+起点」）：返回 True=点击已被测距消费，
            不再弹动作菜单。第一端进测距态；第二端取 cap_ends_cache 的
            真实世界坐标算差值——与闭环检测同一份数据，看到的 Δ 就是
            闭环判定的坐标差；同端再点=取消。放置/删除等任何 refresh
            都会使测距态失效（几何已变，旧第一端不可信）。"""
            e = sel_cap_end(label)
            if e is None:
                return False
            if measure_from[0] is None:
                measure_from[0] = label
                self.status_var.set(tr(
                    "测距：从「{l}」出发——再点另一个端点出差值，"
                    "同端再点取消").format(l=label))
                return True
            a_label, measure_from[0] = measure_from[0], None
            if label == a_label:
                self.status_var.set(tr("测距已取消"))
                return True
            a = sel_cap_end(a_label)
            if a is None:
                return True
            d = tuple(e.pos[k] - a.pos[k] for k in range(3))
            dist = math.sqrt(sum(v * v for v in d))
            self.status_var.set(tr(
                "测距 {a} → {b}：ΔX {x:g} ΔY {y:g} ΔZ {z:g}｜距离 {dt:g} mm"
                ).format(a=a_label, b=label, x=d[0], y=d[1], z=d[2], dt=dist))
            messagebox.showinfo(
                tr("端点测距"),
                tr("从「{a}」到「{b}」\n"
                   "ΔX（东）= {x:g}\n"
                   "ΔY（北）= {y:g}\n"
                   "ΔZ（上）= {z:g}\n"
                   "空间直线距离 = {dt:g} mm").format(
                    a=a_label, b=label, x=d[0], y=d[1], z=d[2], dt=dist),
                parent=dlg)
            return True

        def pick_end(label):
            """预览点选「继续画管」：放置零件目标端点切到该端口
            （含 TEE/支管台支端——从分支继续接驳主管链）；重渲染让
            橙圈活动点跟到新目标。"""
            end_var.set(label)
            refresh_turn()
            schedule_render()

        def _refresh_ref_options(mi):
            """参考端下拉按选料类别切换（统一「腿」逻辑，2026-12-28
            定稿）：三通=腿1(入口)/腿2(末端)/腿3(支管口)三选；两腿零
            件（弯头/角式阀）=腿1/腿2；其余=零件起点/终点。值不对应时
            归位首项。"""
            if mi is None:
                vals = [REF_START, REF_END]
            elif mi.category == "TEE":
                vals = [LEG1, LEG2, LEG3]
            elif mi.category == "ELBOW" or (
                    mi.category == "VALVE"
                    and (mi.skey or "").upper().startswith("VA")):
                vals = [LEG1, LEG2]
            else:
                vals = [REF_START, REF_END]
            ref_combo.config(values=vals)
            if flip_var.get() not in vals:
                flip_var.set(vals[0])

        def _ref_label(leg: int, mi) -> str:
            if mi is not None and mi.category == "TEE":
                return {1: LEG1, 2: LEG2, 3: LEG3}.get(leg, LEG1)
            if mi is not None and (mi.category == "ELBOW" or (
                    mi.category == "VALVE"
                    and (mi.skey or "").upper().startswith("VA"))):
                return LEG1 if leg == 1 else LEG2
            return REF_START if leg == 1 else REF_END

        def refresh_turn():
            e, mi = sel_end(), sel_part()
            _refresh_ref_options(mi)
            if e is None or mi is None:
                angle_entry.config(state=DISABLED)
                dir_hint_var.set("")
                turn_sig[0] = None
                return
            cat = mi.category
            # 切换零件时转角框重置为该类默认值（复查修复：防上个零件残留
            # 值串用——如偏心变径继承 90 会判成 UP）。弯头转角=出腿方位
            # 角（绕进方向轴旋转），不是弯曲角——弯曲角取材料库 mi.angle
            _is_bend = cat == "PIPE" and bool(bend_var.get().strip())
            _sig = (cat, mi.item_code, mi.set_id, round(mi.angle, 2),
                    mi.skey, _is_bend)
            if _sig != turn_sig[0]:
                turn_sig[0] = _sig
                if cat == "ELBOW":
                    angle_var.set("90")
                elif _is_bend:
                    angle_var.set("90")
                elif cat in ("TEE", "OLET", "TEE-STUB",
                             "REDUCER-ECCENTRIC"):
                    angle_var.set("0")
                elif cat == "VALVE" and (mi.skey or "").upper().startswith("VA"):
                    angle_var.set("90")
                elif cat == "INSTRUMENT" and (mi.skey or "").upper().startswith(("CA", "S3")):
                    # 复查修复：S3 三通仪表支管方位默认 0（同 TEE）——
                    # 原先不重置，继承上个零件残留值
                    angle_var.set("0" if (mi.skey or "").upper()
                                  .startswith("S3") else "90")
            if cat == "ELBOW":
                angle_entry.config(state=NORMAL)
                if not angle_var.get().strip():
                    angle_var.set("90")
                ex = "  ".join(f"{deg}°={lab}" for deg, lab
                               in ortho_examples(e.vec))
                dir_hint_var.set(
                    tr("弯头 R={r:g}mm · 弯曲角 {b:g}°（材料库）；"
                       "出腿方位=转角，绕进方向轴旋转，右手定则").format(
                        r=elbow_radius(mi),
                        b=(mi.angle if mi.angle > 0 else 90.0))
                    + (tr("｜") + ex if ex else ""))
            elif cat in ("TEE", "OLET", "TEE-STUB") or (
                    cat == "INSTRUMENT"
                    and (mi.skey or "").upper().startswith("S3")):
                # S3 三通仪表共用此分支（复查修复）：转角=支管方位角，
                # 原先不启用转角框，放置时支管方位只能用残留值
                if st.get("tap_active") is not None \
                        and cat in ("OLET", "TEE-STUB"):
                    # TAP 首件支管台：支口方向=弹窗向量（不绕轴旋转），
                    # 支管方位角不参与——如实禁用
                    angle_entry.config(state=DISABLED)
                    dir_hint_var.set(tr(
                        "TAP 首件支管台：根部贴 TAP 点，支口=弹窗向量"
                        "——点「放置所选零件」"))
                else:
                    angle_entry.config(state=NORMAL)
                    if not angle_var.get().strip():
                        angle_var.set("0")
                    ex = "  ".join(f"{deg}°={lab}" for deg, lab
                                   in ortho_examples(e.vec))
                    tip = tr("三通支管=绕主管轴旋转") if cat == "TEE" else (
                        tr("三通仪表支管=绕主管轴旋转") if cat == "INSTRUMENT"
                        else tr("支管台/管台支管=绕管轴旋转｜宿主=预览点击直管段"
                                "（点击位置=挂点距离）"))
                    m = tee_m(mi)
                    dir_hint_var.set(
                        tr("支距 M={m:g}mm；") .format(m=m) + tip
                        + (tr("｜") + ex if ex else ""))
            elif cat == "REDUCER-ECCENTRIC":
                # 偏心变径平侧朝向走转角框（2026-12-29 定稿「不添加下拉，
                # 方向由零件角度输入窗口决定」）：0°=平侧朝下（默认）、
                # 180°=平侧朝上，绕管轴右手定则；语料取值只有 DOWN/UP
                angle_entry.config(state=NORMAL)
                if not angle_var.get().strip():
                    angle_var.set("0")
                dir_hint_var.set(
                    tr("偏心落差 {e:g}mm｜平侧朝向=转角：0° 朝下、"
                       "180° 朝上").format(e=mi.ecc_drop))
            else:
                # 弯管形态的直管同样要转角：填了弯管倍率即启用转角输入
                # （2027-01-01 起输入=倍率 D，R=倍率×实际外径）
                bend_r = 0.0
                if cat == "PIPE" and bend_var.get().strip():
                    try:
                        bend_r = float(bend_var.get())
                    except ValueError:
                        bend_r = 0.0
                if cat == "PIPE" and bend_r > 0:
                    angle_entry.config(state=NORMAL)
                    if not angle_var.get().strip():
                        angle_var.set("90")
                    od = comps.od_of(mi.bore)
                    r_txt = (f"{bend_r:g}D×OD{od:g}={bend_r * od:g}mm"
                             if od > 0 else f"{bend_r:g}D（未录外径）")
                    dir_hint_var.set(
                        tr("弯管 {t}（转角=绕轴弯曲角，右手定则）")
                        .format(t=r_txt))
                elif st.get("tap_active") is not None \
                        and cat in ("PIPE", "PIPE-FIXED"):
                    # TAP 取位态（2026-12-31 定稿「方向走弹窗向量」）：
                    # 转角框不再参与引管方向，保持禁用；首件放开任何
                    # 端面对得上的件（端口对接表）
                    angle_entry.config(state=DISABLED)
                    dir_hint_var.set(tr(
                        "TAP 引管：方向=弹窗向量已设——选件点「放置」"
                        "（端面配对走端口对接表）"))
                else:
                    angle_entry.config(state=DISABLED)
                    if cat in ("VALVE", "INSTRUMENT"):
                        s = (mi.skey or "").upper()
                        va = (s.startswith("VA") if cat == "VALVE"
                              else s.startswith("CA"))
                        if va:
                            # 角式阀/角式仪表：出腿=绕进方向轴旋转（共用
                            # 转角框）
                            angle_entry.config(state=NORMAL)
                            if not angle_var.get().strip():
                                angle_var.set("90")
                            ex = "  ".join(f"{deg}°={lab}" for deg, lab
                                           in ortho_examples(e.vec))
                            tip = (tr("角式阀 VA：链在阀处转向（几何同弯头）")
                                   if cat == "VALVE" else
                                   tr("角式仪表 CA：链在件处转向（几何同弯头）"))
                            dir_hint_var.set(
                                tip + (tr("｜") + ex if ex else ""))
                        elif cat == "VALVE":
                            dir_hint_var.set(
                                tr("方向 {d}｜阀柄：点预览阀门循环四方位，"
                                   "右键看属性").format(d=vec_label(e.vec)))
                        else:
                            dir_hint_var.set(
                                tr("方向 {d}（顺延放置端点）").format(
                                    d=vec_label(e.vec)))
                    else:
                        dir_hint_var.set(
                            tr("方向 {d}（顺延放置端点）").format(d=vec_label(e.vec)))

        def _end_bore(t_it, kind: str) -> float:
            """链件在指定开放端（主端/支端）的口径（_ref_fits 与垫片
            触发共用一份端序算法）。"""
            tmi = t_it.material
            if kind == "branch":
                return tmi.bore2 or tmi.bore
            if tmi.category.startswith("REDUCER") \
                    or tmi.category == "COUPLING":
                return tmi.bore if t_it.flip else (tmi.bore2 or tmi.bore)
            if tmi.category == "INSTRUMENT" and t_it.leg == "angle" \
                    and tmi.bore2:
                return tmi.bore2          # 角式仪表开放端（p2）恒小端
            return tmi.bore

        def _face_conn(mi, at_start: bool, flip: bool = False) -> str:
            """零件在指定几何端的生效端面码（垫片触发用；口径同 writer
            法兰分端语义）：法兰/盲板有 root_conn 时未翻转 p1=根
            (root_conn)、p2=密封面 FL，翻转 p1=密封面 FL、p2=根；无
            root_conn 的法兰/盲板按密封面 FL 兜底（语料导入 connection
            常为空，密封面靠 root_conn/SKEY 隐含）；其余件=mi.connection。
            at_start=True 指 p1（贴点端）。"""
            cat = mi.category
            mc = (mi.connection or "").strip().upper()
            if cat in ("FLANGE", "FLANGE-BLIND"):
                root = (mi.root_conn or "").strip().upper()
                if root:
                    if at_start:
                        return "FL" if flip else root
                    return root if flip else "FL"
                return mc or "FL"
            return mc

        def _ref_fits(e, ref_leg: int, mi, mates):
            """贴点匹配预判：新件贴放置点一端的口径==目标端口径 且
            端面形式在对接白名单内。管线起点（owner=-1）无参照恒匹配。
            三通腿3（支管口贴点）按支径判定；变径按端序（COUPLING 同
            变径；角式仪表出端恒小端——角式几何不翻转）；端面为零件级
            单值（两端同型），翻转/换腿不改变端面判定。"""
            if e.owner < 0:
                return True, ""
            t_it = st["items"][e.owner]
            tmi = t_it.material
            tb = _end_bore(t_it, e.kind)
            if mi.category == "TEE" and ref_leg == 3:
                nb = mi.bore2 or mi.bore        # 支管口口径
            elif mi.category.startswith("REDUCER") \
                    or mi.category == "COUPLING":
                nb = ((mi.bore2 or mi.bore) if ref_leg == 2 else mi.bore)
            else:
                # 角式仪表贴点端（p1）恒大端（CA 前缀=放置时预判角式）
                nb = mi.bore
            if abs(tb - nb) > 0.05:
                return False, tr("贴点口径 DN{a:g} 与目标端 DN{b:g} 不同"
                                 ).format(a=nb, b=tb)
            # 垫片夹持双向豁免（与 build_chain 同口径，2027-01-02）：
            # 垫片端面已归 WA（默认端口表 FL-WA/WA-FL/WA-WA 自然放行）
            # ——本豁免作旧数据/旧库兜底（旧垫片件端面 PL/空），垫片开放
            # 端续接法兰/手动放垫片不被预判误拒
            if mi.category != "GASKET" and tmi.category != "GASKET" \
                    and not port_mates_ok(tmi.connection, mi.connection,
                                          mates):
                return False, tr("端面 {a} 与目标端面 {b} 不允许直接对接"
                                 "（可在元件库端口对接表添加）"
                                 ).format(a=mi.connection, b=tmi.connection)
            return True, ""

        def _ask_gasket(cands, bore: float):
            """垫片选料模态窗（方案 B 2027-01-02：链上真实组件+放置弹
            选料）：返回选中的 MaterialItem，跳过/关窗返回 None。
            master=dlg 挂 builder 命名空间（ttkb.Toplevel 首位置参数是
            title，master 必须关键字——见支管表教训）。"""
            w = ttkb.Toplevel(master=dlg)
            w.title(tr("垫片选择"))
            w.transient(dlg)
            w.resizable(False, False)
            ttkb.Label(w, text=tr("DN{b:g} 法兰面对接：选垫片（厚度计入占距）"
                                 ).format(b=bore)).pack(
                anchor=W, padx=12, pady=(10, 4))
            lb = tk.Listbox(w, width=60,
                            height=min(8, max(3, len(cands))),
                            exportselection=False)
            lb.pack(padx=12, pady=4)
            for m in cands:
                lb.insert("end", "{}  {}  δ={:g}mm".format(
                    m.item_code or m.category, m.description or "",
                    m.thickness))
            lb.selection_set(0)
            res = [None]

            def _ok(ev=None):
                s = lb.curselection()
                if s:
                    res[0] = cands[s[0]]
                w.destroy()

            def _skip(ev=None):
                w.destroy()

            bf = ttkb.Frame(w)
            bf.pack(fill=X, padx=12, pady=(4, 10))
            ttkb.Button(bf, text=tr("放置垫片"),
                        command=_ok).pack(side=LEFT, padx=(0, 8))
            ttkb.Button(bf, text=tr("跳过"), command=_skip).pack(side=LEFT)
            lb.bind("<Double-Button-1>", _ok)
            w.bind("<Escape>", _skip)
            w.protocol("WM_DELETE_WINDOW", _skip)
            w.grab_set()
            w.update_idletasks()
            try:
                _dx, _dy = dlg.winfo_rootx(), dlg.winfo_rooty()
                _dw, _dh = dlg.winfo_width(), dlg.winfo_height()
                _ww, _wh = w.winfo_width(), w.winfo_height()
                w.geometry(f"+{_dx + max(0, (_dw - _ww) // 2)}"
                           f"+{_dy + max(0, (_dh - _wh) // 3)}")
            except Exception:
                pass
            lb.focus_set()
            dlg.wait_window(w)
            return res[0]

        def _ring_close():
            """放置后闭环检测与只延长补偿（2026-12-29 定稿「只延长不缩短：
            缺口拉本侧、越过拉对面，无上限」）。

            新件远端 E 的行进轴上压着另一开放端 A（横向 ≤1mm——建模几何
            精确，共线即真环）且轴向差超 0.5mm 时按缺口/越过分派：
            - 缺口（E 未达 A）：本侧延长——新件本身是直管，长度 += 缺口
            - 越过且对侧尖端直管与新件同向：对面延长——尖端直管
              （起点端=首件）长度 += 越过量，A 端正好推到 E
            - 越过且对头（方向相反交叠）或目标侧尖端是弯头/三通腿（库
              尺寸不可伸）：只延长无法闭合，提示不改

            拉长是真实料长（CUT-PIECE-LENGTH/BOM/切管表跟随）；与打开
            PCF 闭环一致性：补偿后坐标精确闭合（gap<0.4mm），渲染端
            _absorb_closures 不再触发。"""
            try:
                placed_try = build_chain(make_chain())
            except ChainError:
                return
            ni = len(st["items"]) - 1
            if ni < 0 or ni >= len(placed_try):
                return
            np_, e = placed_try[ni], sel_end()
            d = tuple(np_.p2[k] - np_.p1[k] for k in range(3))
            dl = math.sqrt(sum(v * v for v in d))
            if dl < 1e-9:
                return
            d = tuple(v / dl for v in d)
            for a in ends_cache:
                if a is e:
                    continue          # 放置端本身已被新件占用
                # A 必须落在放置段轴线上（横向 ≤1mm）：
                # s_proj=(A-S)·d ∈ (0.5, dl-0.5) → E 越过 A（对侧差）
                # s_proj > dl+0.5 → E 未达 A（缺口）
                # |s_proj-dl| ≤ 0.5 → E 恰好压 A（自然闭环）
                # 其余（A 在 S 之后/附近）= 顺延，不动
                w = tuple(a.pos[k] - np_.p1[k] for k in range(3))
                s_proj = sum(w[k] * d[k] for k in range(3))
                perp = math.sqrt(max(0.0, sum(v * v for v in w)
                                     - s_proj * s_proj))
                if perp > 1.0 or s_proj <= 0.5:
                    continue
                delta = abs(dl - s_proj)
                if s_proj > dl + 0.5:
                    # 缺口：延长本侧（新件须是可延长直管：弯管几何只由
                    # R/转角定、length 只写料长，延长无效——复查修复）
                    ni_it = st["items"][ni]
                    if ni_it.material.category != "PIPE" \
                            or ni_it.bend_radius > 0:
                        messagebox.showinfo(
                            tr("闭环检测"),
                            tr("闭环差 {dt:g}mm：新件不是可延长的直管"
                               "（弯管/腿长为固定尺寸），无法自动延长"
                               "闭合").format(dt=delta),
                            parent=dlg)
                        return
                    st["items"][ni].length += delta
                    _cl_max = ni_it.material.max_len
                    if _cl_max > 0 and st["items"][ni].length > _cl_max:
                        # 闭环补偿也要守最长管段（复查修复：原直接加长
                        # 绕过 max_len 校验）
                        st["items"][ni].length -= delta
                        messagebox.showinfo(
                            tr("闭环检测"),
                            tr("闭环差 {dt:g}mm：补偿后超料号 {c} 最长管段"
                               " {m:g} mm，无法自动延长闭合").format(
                                dt=delta, c=ni_it.material.item_code,
                                m=_cl_max),
                            parent=dlg)
                        return
                elif s_proj >= dl - 0.5:
                    pass              # 自然闭环：只绑定不补偿
                else:
                    # 越过：延长对面尖端直管（须与新件同向；对头交叠
                    # 或弯头/三通腿尖端不可延）
                    u = (tuple(-v for v in a.vec) if a.owner < 0
                         else a.vec)
                    if sum(d[k] * u[k] for k in range(3)) <= 0.0:
                        messagebox.showinfo(
                            tr("闭环检测"),
                            tr("新件越过开放端 {lab} {dt:g}mm，但两端"
                               "朝向不共线（对头/拐角），只延长无法闭"
                               "合——请改短新件长度后重放"
                               ).format(lab=a.label, dt=delta),
                            parent=dlg)
                        return
                    t = (st["items"][0] if a.owner < 0
                         else st["items"][a.owner])
                    if t.material.category != "PIPE" or t.bend_radius > 0:
                        bad = (tr("弯管") if t.material.category == "PIPE"
                               else t.material.category)
                        messagebox.showinfo(
                            tr("闭环检测"),
                            tr("闭环差 {dt:g}mm：对侧开放端紧贴"
                               "{cat}（长度不可延长），请在其后"
                               "加直管再闭合").format(dt=delta, cat=bad),
                            parent=dlg)
                        return
                    t.length += delta
                    if t.material.max_len > 0 \
                            and t.length > t.material.max_len:
                        # 闭环补偿守最长管段（复查修复，同本侧分支）
                        t.length -= delta
                        messagebox.showinfo(
                            tr("闭环检测"),
                            tr("闭环差 {dt:g}mm：补偿后超料号 {c} 最长管段"
                               " {m:g} mm，无法自动延长闭合").format(
                                dt=delta, c=t.material.item_code,
                                m=t.material.max_len),
                            parent=dlg)
                        return
                # 绑定闭环：两端从开放端集合消失（橙圈消失、不可放置）
                st["items"][ni].close_owner = a.owner
                st["items"][ni].close_kind = a.kind
                self.status_var.set(tr("闭环：两端已对接"
                                       "（补偿 {dt:g}mm）").format(dt=delta)
                                    if delta > 0.5 else tr("闭环：两端"
                                                           "已对接"))
                return

        def place_part():
            mi = sel_part()
            if mi is None:
                messagebox.showinfo(tr("管线建模"),
                                    tr("请先在选料区选择零件"), parent=dlg)
                return
            if st["placed"] is None:
                messagebox.showwarning(tr("管线建模"),
                                       st["error"] or tr("请先修正链错误"),
                                       parent=dlg)
                return
            # 挂件（支管台贴主管）2026-12-30 起纯预览驱动：面板「放置」
            # 不再承担挂件——提示走预览点直管（弹统一菜单）
            if mi.category in ("OLET", "TEE-STUB") \
                    and st.get("tap_active") is None:
                messagebox.showinfo(
                    tr("管线建模"),
                    tr("支管台在预览里挂：点直管段弹菜单选「挂支管台」"),
                    parent=dlg)
                return
            if st.get("tap_active") is None:
                # 非 TAP 引管（普通零件贴开放端点）
                e = sel_end()
                if e is None:
                    messagebox.showinfo(tr("管线建模"),
                                        tr("请选择放置端点"), parent=dlg)
                    return
            # 转角共用输入：按元件类别落到 angle（弯头/弯管/角式阀）或
            # branch_angle（三通/支管台/三通式阀），校验一次 -360~360
            # （TAP 引管方向走弹窗向量，转角框不参与——2026-12-31；TAP
            # 首件支管台的支管方位同样不参与，残留值不拦放置）
            angle_in = 90.0
            angle_bad = False
            valve_leg = ""
            if mi.category == "VALVE":
                # 出腿形态按 SKEY 统一判定（定稿 2026-12-27「有出腿的
                # skey 都统一方法」）：VA=角式（链转向），其余直通；
                # 三通式在属性框手动切
                valve_leg = "angle" \
                    if (mi.skey or "").upper().startswith("VA") else ""
            elif mi.category == "INSTRUMENT":
                # 仪表出腿按语料前缀自动判定：CA=角式（PSV 型，全 30 例）、
                # S3=三通式（全 22 例），其余直通
                s = (mi.skey or "").upper()
                valve_leg = "angle" if s.startswith("CA") else (
                    "tee" if s.startswith("S3") else "")
            if not (st.get("tap_active") is not None
                    and mi.category in ("OLET", "TEE-STUB")) and (
                    mi.category in ("ELBOW", "TEE", "OLET", "TEE-STUB",
                                    "REDUCER-ECCENTRIC")
                    or (mi.category == "PIPE" and bend_var.get().strip())
                    or (mi.category in ("VALVE", "INSTRUMENT")
                        and valve_leg)):
                try:
                    angle_in = float(angle_var.get())
                except ValueError:
                    angle_in, angle_bad = float("nan"), True
                if not (-360.0 <= angle_in <= 360.0):
                    angle_bad = True
            if angle_bad:
                messagebox.showinfo(tr("管线建模"),
                                    tr("转角必须是 -360~360 的度数"),
                                    parent=dlg)
                return
            angle = 90.0
            branch_angle = 90.0
            flat = "DOWN"    # 偏心变径平侧：转角映射（0°下/180°上）
            stem = None    # 阀柄方向：放置时不设（None=无柄），预览点阀门循环切换
            length = 0.0
            if mi.category == "ELBOW":
                angle = angle_in
            elif mi.category in ("VALVE", "INSTRUMENT") and valve_leg:
                # 出腿转角分派（复查修复）：角式落 angle（链转向）、
                # 三通式落 branch_angle（支管方位）——原先统一落 angle，
                # 三通仪表放置时支管方位输入被静默忽略
                if valve_leg == "angle":
                    angle = angle_in
                else:
                    branch_angle = angle_in
            elif mi.category in ("TEE", "OLET", "TEE-STUB"):
                branch_angle = angle_in
            elif mi.category == "REDUCER-ECCENTRIC":
                a = angle_in % 360.0
                if a < 0:
                    a += 360.0
                flat = "UP" if 90.0 <= a < 270.0 else "DOWN"
            elif mi.category in ("PIPE", "PIPE-FIXED"):
                try:
                    length = float(len_var.get())
                except ValueError:
                    length = 0.0
                try:
                    bend_r = float(bend_var.get() or 0)
                except ValueError:
                    messagebox.showwarning(
                        tr("管线建模"), tr("弯管倍率必须是数字"),
                        parent=dlg)
                    return
                if bend_r < 0:
                    messagebox.showwarning(
                        tr("管线建模"),
                        tr("弯管倍率必须是不小于 0 的数字"), parent=dlg)
                    return
                bend_ratio = 0.0
                bend_angle = 0.0
                if bend_r > 0:
                    # 弯管形态（2027-01-01 定稿「放置同弯头，不要求输长
                    # 度」）：占位几何只由 R+θ 决定，长度输入不参与、不校
                    # 验；下料长 writer 按弧长 R·θ 程序算。
                    # 输入=倍率（D）：R=倍率×实际外径 od（管径表查，
                    # 未录外径的口径拒绝放置），倍率原值另存供写出
                    od = comps.od_of(mi.bore)
                    if od <= 0:
                        messagebox.showwarning(
                            tr("管线建模"),
                            tr("管径表未录 DN{b:g} 实际外径：弯管倍率换"
                               "算 R=倍率×外径，请先到元件库管径表补录"
                               ).format(b=mi.bore), parent=dlg)
                        return
                    bend_ratio = bend_r
                    bend_r = bend_r * od
                    if angle_in == 0:
                        messagebox.showinfo(
                            tr("管线建模"),
                            tr("弯管转角必须是非零度数"),
                            parent=dlg)
                        return
                    # 转角=弯曲角（ChainItem.bend_angle，write ANGLE 用它；
                    # 复查修复：原落 angle=方位角——填 45 只转出腿方向、
                    # 几何仍按 90° 弯，非 90° 弯管做不出来）。方位角保持
                    # 默认 90（ChainItem.angle 缺省值），90° 弯行为不变
                    bend_angle = angle_in
                    length = 0.0
                else:
                    if length <= 0:
                        messagebox.showinfo(
                            tr("管线建模"),
                            tr("直管长度必须是大于 0 的数字"),
                            parent=dlg)
                        return
                    if mi.max_len > 0 and length > mi.max_len:
                        # 直管形态最长管段约束（2027-01-01）：尺寸行配了
                        # 上限才限输入，0/未填不限
                        messagebox.showwarning(
                            tr("管线建模"),
                            tr("长度超上限：料号 {c} 最长管段 {m:g} mm"
                               ).format(c=mi.item_code or mi.category,
                                        m=mi.max_len),
                            parent=dlg)
                        return
            if st.get("tap_active") is not None:
                # TAP 引管（2026-12-30 宿主放宽 + 2026-12-31 方向向量+首件
                # 放开「任何端面对得上的件」）：起点=预览菜单选定的挂点
                # （直管沿轴 tap_pos/支管台根部）、方向=弹窗 ΔN/ΔE/ΔEL 向
                # 量（tap_dir），不消费开放端；与宿主间不放焊（writer 写
                # TAP-CONNECTION）。首件不限类别——支管台根部贴 TAP 点沿
                # 弹窗向量出支口（≡直管挂支管台）、弯头/阀门等起点贴
                # TAP 点照常用转角框出腿；端面配对直接查端口对接表（平端
                # 统一 PL，2027-01-01 起表内即 PL 行，无需再按 PE 归一）
                _ta = st["tap_active"]
                iface = ("PL" if mi.category in ("OLET", "TEE-STUB")
                         else (mi.connection or "")).strip().upper()
                tface = (_ta[2] or "PL").strip().upper() or "PL"
                if not port_mates_ok(
                        iface, tface,
                        {frozenset(p) for p in comps.port_pairs()}):
                    messagebox.showwarning(
                        tr("端口不匹配"),
                        tr("TAP 端面 {t} 不能与 {c} 的端面 {f} 对接："
                           "请改 TAP 端面码或到端口对接表加该组合"
                           ).format(t=tface, c=mi.item_code or mi.category,
                                    f=iface or tr("空")),
                        parent=dlg)
                    return
                _rv = flip_var.get()
                _ref_tap = (3 if _rv == LEG3 else
                            2 if _rv in (LEG2, REF_END) else 1)
                st["items"].append(ChainItem(mi, length=length,
                                             angle=angle,
                                             branch_angle=branch_angle,
                                             leg=valve_leg,
                                             bend_radius=bend_r
                                             if mi.category == "PIPE" else 0,
                                             bend_ratio=bend_ratio
                                             if mi.category == "PIPE" else 0,
                                             bend_angle=bend_angle
                                             if mi.category == "PIPE" else 0,
                                             ref_leg=_ref_tap,
                                             stem_dir=stem,
                                             flat_dir=flat,
                                             tap_host=_ta[0],
                                             tap_pos=_ta[1],
                                             tap_conn=_ta[2],
                                             tap_dir=_ta[3],
                                             tap_off=_ta[4]))
                st["tap_active"] = None
                _ring_close()
            else:
                # 自动选择参考端：当前贴点端不匹配而零件另一端（腿1↔腿2）
                # 匹配时自动跳参考端（下拉联动）；两端都不匹配提示原因不
                # 放置。腿3（支管口贴点）是用户主动选择不自动换。翻转只
                # 作用于新上的零件，已有零件不动。
                _rv = flip_var.get()
                ref_now = (3 if _rv == LEG3 else
                           2 if _rv in (LEG2, REF_END) else 1)
                mates = {frozenset(p) for p in comps.port_pairs()}
                ok, why = _ref_fits(e, ref_now, mi, mates)
                if not ok:
                    other = 1 if ref_now == 2 else 2
                    ok2, _ = _ref_fits(e, other, mi, mates)
                    if ok2:
                        ref_now = other
                        flip_var.set(_ref_label(other, mi))
                        self.status_var.set(tr(
                            "端口不匹配，已自动改用零件{side}贴点")
                            .format(side=_ref_label(other, mi)))
                    else:
                        messagebox.showwarning(tr("端口不匹配"), why,
                                               parent=dlg)
                        return
                # 垫片自动插入（2027-01-02 方案 B 定稿：链上真实组件+
                # 放置弹选料）：对面端×放置件端构成法兰面配对（FL×FL/
                # FL×WA 对夹/WA×FL）且等级有该口径 GASKET 候选时弹模态
                # 选料窗——选定先插垫片（厚度占距、目标件改链到垫片），
                # 跳过/关窗=直接放；单候选自动加不弹窗（加错预览属性框
                # 删）。支端（焊口）与 TAP 焊口不触发；候选空=等级没配
                # 垫片安静跳过；链头首件贴点端 FL/WA=起点接图（第一片
                # 法兰在其他图/设备侧，本图链头=第二片法兰）同样触发
                # ——垫片占链头（parent=-1 占管线起点，管线起点=垫片
                # 背面），厚度顺移首件
                _gparent = e.owner
                if e.kind != "branch" and e.owner >= 0:
                    _t_it = st["items"][e.owner]
                    _tmi = _t_it.material
                    # 生效端面配对（法兰分端语义）：目标件开放端=p2、
                    # 新件贴点端=p1，语料法兰 connection 常为空但密封面
                    # 由 root_conn/SKEY 隐含为 FL，不能只看 connection
                    _pair = (
                        _face_conn(_tmi, at_start=False, flip=_t_it.flip),
                        _face_conn(mi, at_start=True, flip=(ref_now == 2)))
                    if _pair in (("FL", "FL"), ("FL", "WA"), ("WA", "FL")) \
                            and mi.category != "GASKET" \
                            and _tmi.category != "GASKET":
                        _tb = _end_bore(_t_it, e.kind)
                        # 候选过滤 thickness>0：占距 0 的垫片行 build_chain
                        # 会判「占距无效」把整条链弄挂，不能自动插/进列表
                        _cands = [m for m in members_now()
                                  if m.category == "GASKET"
                                  and m.thickness > 0
                                  and abs(m.bore - _tb) <= 0.05]
                        if _cands:
                            # 单候选自动加（2027-01-02 定稿）：等级里该
                            # 口径只有一套垫片时直接插不弹窗，≥2 套才弹
                            # 选料窗；加错可在预览属性框删（delete_at 链
                            # 修复：下游件继承垫片接驳父）
                            _gs = _cands[0] if len(_cands) == 1 \
                                else _ask_gasket(_cands, _tb)
                            if _gs is not None:
                                st["items"].append(ChainItem(
                                    _gs, length=0.0, parent=e.owner,
                                    on_branch=False, leg="", ref_leg=1))
                                _gparent = len(st["items"]) - 1
                elif e.owner < 0:
                    _hconn = _face_conn(mi, at_start=True,
                                        flip=(ref_now == 2))
                    if _hconn in ("FL", "WA") and mi.category != "GASKET":
                        # 贴点端口径与 _ref_fits 同一份端序算法（三通腿3
                        # 支口贴点按支径、变径翻转大小端、其余单口径）
                        if mi.category == "TEE" and ref_now == 3:
                            _hb = mi.bore2 or mi.bore
                        elif mi.category.startswith("REDUCER") \
                                or mi.category == "COUPLING":
                            _hb = ((mi.bore2 or mi.bore) if ref_now == 2
                                   else mi.bore)
                        else:
                            _hb = mi.bore
                        _cands = [m for m in members_now()
                                  if m.category == "GASKET"
                                  and m.thickness > 0
                                  and abs(m.bore - _hb) <= 0.05]
                        if _cands:
                            # 单候选自动加（同链中间分支）
                            _gs = _cands[0] if len(_cands) == 1 \
                                else _ask_gasket(_cands, _hb)
                            if _gs is not None:
                                st["items"].append(ChainItem(
                                    _gs, length=0.0, parent=-1,
                                    on_branch=False, leg="", ref_leg=1))
                                _gparent = len(st["items"]) - 1
                st["items"].append(ChainItem(mi, length=length, angle=angle,
                                             branch_angle=branch_angle,
                                             parent=_gparent,
                                             on_branch=e.kind == "branch",
                                             leg=valve_leg,
                                             bend_radius=bend_r
                                             if mi.category == "PIPE" else 0,
                                             bend_ratio=bend_ratio
                                             if mi.category == "PIPE" else 0,
                                             bend_angle=bend_angle
                                             if mi.category == "PIPE" else 0,
                                             ref_leg=ref_now,
                                             stem_dir=stem,
                                             flat_dir=flat))
                _ring_close()
            refresh()

        # --- 已放置清单不进面板（链顺序是内部数据）：预览里点零件弹属性，
        # 替换/删除经 _builder_api 由属性框操作（参数文本见
        # PcfApp._builder_param_text） ---
        def replace_at(i, value_text):
            """属性框替换：PIPE 改长度、ELBOW 改转角、TEE/OLET 改支角、
            VALVE 改阀柄方向、INSTRUMENT 角式改转角/三通式改支角；其余
            类别参数在元件库维护。"""
            it = st["items"][i]
            cat = it.material.category
            from dataclasses import replace as _dc_replace
            if cat == "VALVE":
                # 替换值=阀柄方向名（PCF 方向原文；空=清除不画柄）
                sd = (value_text or "").strip().upper()
                if sd and sd not in ("UP", "DOWN", "NORTH", "SOUTH",
                                     "EAST", "WEST"):
                    messagebox.showwarning(
                        tr("管线建模"),
                        tr("阀柄方向必须是 UP/DOWN/NORTH/SOUTH/EAST/WEST"),
                        parent=dlg)
                    return False
                st["items"][i] = _dc_replace(it, stem_dir=sd or None)
                refresh()
                return True
            try:
                v = float(value_text)
            except ValueError:
                messagebox.showwarning(tr("管线建模"),
                                       tr("参数必须是数字"), parent=dlg)
                return False
            if cat == "PIPE" and it.bend_radius > 0:
                # 弯管件：值=新弯曲角（bend_angle，write ANGLE/几何都用它；
                # 复查修复：原落 angle=方位角——改值只转出腿方向不改变
                # 弯曲几何，非 90° 弯管改不出来）
                if not (0.0 < v < 180.0):
                    messagebox.showwarning(
                        tr("管线建模"),
                        tr("弯管弯曲角须在 0~180° 之间（不含 180°）"),
                        parent=dlg)
                    return False
                st["items"][i] = _dc_replace(it, bend_angle=v)
            elif cat in ("PIPE", "PIPE-FIXED"):
                if v <= 0:
                    messagebox.showwarning(tr("管线建模"),
                                           tr("直管长度必须大于 0"),
                                           parent=dlg)
                    return False
                if it.material.max_len > 0 and v > it.material.max_len:
                    # 最长管段约束（2027-01-01）：与放置面板同口径
                    messagebox.showwarning(
                        tr("管线建模"),
                        tr("长度超上限：料号 {c} 最长管段 {m:g} mm"
                           ).format(c=it.material.item_code or cat,
                                    m=it.material.max_len),
                        parent=dlg)
                    return False
                st["items"][i] = _dc_replace(it, length=v)
            elif cat == "ELBOW":
                if not (-360.0 <= v <= 360.0):
                    messagebox.showwarning(tr("管线建模"),
                                           tr("转角范围 -360~360"),
                                           parent=dlg)
                    return False
                st["items"][i] = _dc_replace(it, angle=v)
            elif cat == "INSTRUMENT" and it.leg == "angle":
                # 角式仪表：值=新转角（链转向角，与弯管同校验）
                if not (-360.0 <= v <= 360.0) or v == 0:
                    messagebox.showwarning(tr("管线建模"),
                                           tr("弯管转角范围 -360~360 非零"),
                                           parent=dlg)
                    return False
                st["items"][i] = _dc_replace(it, angle=v)
            elif cat in ("TEE", "OLET", "TEE-STUB") \
                    or (cat == "INSTRUMENT" and it.leg == "tee"):
                if not (-360.0 <= v <= 360.0):
                    messagebox.showwarning(tr("管线建模"),
                                           tr("支管转角范围 -360~360"),
                                           parent=dlg)
                    return False
                st["items"][i] = _dc_replace(it, branch_angle=v)
            else:
                messagebox.showinfo(tr("管线建模"),
                                    tr("该类别参数在元件库维护；删除后重放"),
                                    parent=dlg)
                return False
            refresh()
            return True

        def set_flags(i, erection, direction, flow, note,
                      pad=None, pad_weight=None, specs=None,
                      branch_tilt=None, c_out=None, bend_angle=None):
            """属性框改施工/柄转/流向/注释/补板圈/本件规格（2026-12-29
            全类别可改）：落 ERECTION/FABRICATION-ITEM、DIRECTION、FLOW
            属性、MESSAGE 注释、挂件补板圈标记与本件规格（空值=清除该
            件自己的值，与管线默认一致；保温 ON 随 INSULATION-SPEC 非
            空自动带出，无独立开关）。支撑点不经此落库（2026-12-30 定
            稿：预览菜单小窗直加/级联直删，操作 st["caps"]）。branch_
            tilt/c_out（2026-12-31 补真缺口①②）=TEE 支管倾角/不对称
            出腿长；bend_angle=弯管弯曲角（缺口⑥非 90° 弯管，空=90）。"""
            from dataclasses import replace as _dc_replace
            kw = {}
            if pad is not None:
                try:
                    w = float(pad_weight or 0)
                except ValueError:
                    messagebox.showwarning(
                        tr("管线建模"), tr("参数必须是数字"), parent=dlg)
                    return False
                kw["pad"] = bool(pad)
                kw["pad_weight"] = max(w, 0.0)
            if specs is not None:
                kw["spec_overrides"] = {
                    str(k): v.strip()
                    for k, v in specs.items() if (v or "").strip()}
            if branch_tilt is not None:
                try:
                    kw["branch_tilt"] = max(-89.0, min(
                        89.0, float(branch_tilt or 0)))
                except ValueError:
                    messagebox.showwarning(
                        tr("管线建模"), tr("参数必须是数字"), parent=dlg)
                    return False
            if c_out is not None:
                try:
                    kw["c_out"] = max(0.0, float(c_out or 0))
                except ValueError:
                    messagebox.showwarning(
                        tr("管线建模"), tr("参数必须是数字"), parent=dlg)
                    return False
            if bend_angle is not None:
                try:
                    ba = float(bend_angle or 0)
                except ValueError:
                    messagebox.showwarning(
                        tr("管线建模"), tr("参数必须是数字"), parent=dlg)
                    return False
                if not (0.0 <= ba < 180.0):
                    messagebox.showwarning(
                        tr("管线建模"),
                        tr("弯曲角必须在 0~180° 之间（不含 180°）"),
                        parent=dlg)
                    return False
                kw["bend_angle"] = ba
            st["items"][i] = _dc_replace(
                st["items"][i], erection=bool(erection),
                direction=(direction or "").strip().upper(),
                flow=(flow or "").strip(),
                note=(note or "").strip(), **kw)
            refresh()
            return True

        def set_leg(i, leg_text, ang_text):
            """属性框改阀/仪表出腿形态（2026-12-27）：无/角式/三通式+
            转角；角式落 angle（链转向），三通式落 branch_angle（支管
            方向）。"""
            it = st["items"][i]
            if it.material.category not in ("VALVE", "INSTRUMENT"):
                return False
            leg = (leg_text or "").strip()
            if leg not in ("", "angle", "tee"):
                return False
            try:
                v = float(ang_text)
            except ValueError:
                v = 90.0
            if not (-360.0 <= v <= 360.0):
                messagebox.showwarning(tr("管线建模"),
                                       tr("转角范围 -360~360"), parent=dlg)
                return False
            from dataclasses import replace as _dc_replace
            kw = {"leg": leg}
            if leg == "angle":
                kw["angle"] = v
            elif leg == "tee":
                kw["branch_angle"] = v
            st["items"][i] = _dc_replace(it, **kw)
            refresh()
            return True

        def delete_at(i):
            """删除第 i 件（带级联与链修复）：
            - 挂件：级联删其支管端接续链；
            - 宿主主管段：级联删挂在其上的全部挂件（含挂件支端链与
              TAP 引管）；
            - TAP 引管（tap_root）：级联删其引出链（下游无法重挂——
              磨平连接起点消失）；
            - 主链件：下游直接子件继承其接驳父，其余序号前移。"""
            items = st["items"]
            if not (0 <= i < len(items)):
                return
            it = items[i]
            removed = {i}
            # 级联种子：挂在 i 上的挂件（宿主删除）+ TAP 引管（支管台
            # 删除）+ i 的支管端接续链；TAP 引管被删时其主管延续也入
            # 种子（起点消失无法重挂）。注意种子只含支端子件——主端
            # 子件走下方「链修复」继承接驳父
            stack = [j for j, x in enumerate(items) if j != i and (
                x.host == i or x.tap_host == i
                or (x.parent == i
                    and (x.on_branch or it.tap_host >= 0)))]
            while stack:
                j = stack.pop()
                if j in removed:
                    continue
                removed.add(j)
                # 级联项的锚点已消失（不同于被删主链件——其主端子件可
                # 重挂）：挂其上的挂件/TAP 引管 + 全部子件（支端链与主
                # 管延续）一并删。复查修复：原先主管延续不入级联，删
                # 三通/宿主后延续管 parent 悬空错挂（索引移位后指向
                # 随机件甚至自身）→ 链报错
                stack += [k for k, x in enumerate(items)
                          if k not in removed
                          and (x.host == j or x.tap_host == j
                               or x.parent == j)]
            # 被删主链件的接驳父（下游继承用）
            from dataclasses import replace as _dc_replace
            del_parent = (it.parent if it.parent >= 0 else i - 1)
            del_on_branch = it.on_branch
            new_items = []
            for j, x in enumerate(items):
                if j in removed:
                    continue
                p, ob, h = x.parent, x.on_branch, x.host
                if p == i:
                    p, ob = del_parent, del_on_branch
                elif p > i:
                    p -= sum(1 for r in removed if r < p)
                if h == i:
                    h = -1        # 宿主被删且挂件未级联（防御，不应发生）
                elif h > i:
                    h -= sum(1 for r in removed if r < h)
                th = x.tap_host
                if th == i or th in removed:
                    th = -1       # TAP 宿被删且未级联（防御）→ 解绑
                elif th > i:
                    th -= sum(1 for r in removed if r < th)
                co = x.close_owner
                if co is not None:
                    if co in removed:
                        co = None     # 绑定目标被删 → 两端重开
                    else:
                        co -= sum(1 for r in removed if r < co)
                # dataclasses.replace 保 bend_radius/flip 等全部字段
                # （手工重建曾把弯管形态与参考端静默重置）
                new_items.append(_dc_replace(x, parent=p, on_branch=ob,
                                             host=h, tap_host=th,
                                             close_owner=co))
            st["items"][:] = new_items
            # 装饰级联：挂在被删件端点上的删，其余序号按删除量前移。
            # 复查修复：_dc_replace 保留全部字段——原先手工重建 ChainCap
            # 丢掉支撑点 offset/skey/料号/描述/方向/重量/注释，删任一零件
            # 后其它件上的支撑点全部退化为默认值
            st["caps"][:] = [
                _dc_replace(c, owner=c.owner - sum(1 for r in removed
                                                   if r < c.owner))
                for c in st["caps"] if c.owner not in removed]
            # TAP 取位态序号修正（复查修复）：被删项在 TAP 菜单选中序号
            # 之前 → 清空取位态；否则按删除量前移
            _ta = st.get("tap_active")
            if _ta is not None:
                if _ta[0] in removed:
                    st["tap_active"] = None
                else:
                    # tap_active=(宿主序号, 挂点距离, 端面码, 方向向量,
                    # 垂向偏移) 元组：删件后宿主序号前移重绑定
                    st["tap_active"] = (
                        _ta[0] - sum(1 for r in removed if r < _ta[0]),
                        _ta[1], _ta[2], _ta[3], _ta[4])
            # 闭环绑定几何复核（复查修复）：删件重组后两端不再重合（差
            # >1mm）→ 自动解绑（两端重开可续接）；目标件被删的绑定已在
            # 上面清空
            try:
                _chk = make_chain()
                _pchk = build_chain(_chk)
            except ChainError:
                _chk = _pchk = None
            if _pchk is not None:
                for k, x in enumerate(st["items"]):
                    co = x.close_owner
                    if co is None or k >= len(_pchk):
                        continue
                    if co < 0:
                        tgt = tuple(float(v) for v in _chk.start)
                    elif co >= len(_pchk):
                        x.close_owner = None
                        continue
                    elif x.close_kind == "branch":
                        tgt = _pchk[co].branch_point
                    else:
                        tgt = _pchk[co].p2
                    own = _pchk[k].p2
                    if tgt is None or max(
                            abs(own[j] - tgt[j]) for j in range(3)) > 1.0:
                        x.close_owner = None
            refresh()

        def _cap_on(e):
            """当前选中端点上已挂的装饰（无则 None；支撑点不是端点
            装饰——复查修复：原实现把同 owner 的支撑点当装饰，
            「封死端/删除装饰」会误改写/误删支撑）。"""
            ob = e is not None and e.kind == "branch"
            return next((c for c in st["caps"]
                         if e is not None and c.owner == e.owner
                         and c.on_branch == ob
                         and c.kind != "support"), None)

        def cap_menu(label, kind):
            """预览点选挂装饰：填 CONNECTION-REFERENCE（$=显示换行），
            同端口已有装饰则覆盖改信息。closed=端点纯声明封死（2026-12-31
            补真缺口⑤：不填引用直接写 END-POSITION-CLOSED）。"""
            e = sel_cap_end(label)
            if e is None:
                return
            old = _cap_on(e)
            if kind == "closed":
                if old is not None:
                    old.kind, old.ref, old.weld = "closed", "", False
                else:
                    st["caps"].append(ChainCap(
                        owner=e.owner, on_branch=(e.kind == "branch"),
                        kind="closed"))
                refresh()
                return
            tip = (tr("管口信息（如 N1$80 mm RFFE 150，$=显示换行）：")
                   if kind == "nozzle" else
                   tr("接图引用（如 图号$对侧管线号，$=显示换行）："))
            ref = simpledialog.askstring(
                tr("挂管口") if kind == "nozzle" else tr("挂接图线"),
                tip + "\n" + label,
                initialvalue=(old.ref if old is not None else ""),
                parent=dlg)
            if ref is None:
                return
            ref = ref.strip()
            if kind == "pipeline" and not ref:
                messagebox.showinfo(tr("管线建模"),
                                    tr("接图线需要填引用信息"), parent=dlg)
                return
            if old is not None:
                old.kind, old.ref = kind, ref
                cap = old
            else:
                cap = ChainCap(owner=e.owner, on_branch=(e.kind == "branch"),
                               kind=kind, ref=ref)
                st["caps"].append(cap)
            if kind == "pipeline":
                # 接图边界焊（2026-12-31 补真缺口④）：接续线端附一条
                # WELD（语料 BR3S 实测形态；渲染画点不编号不进表）
                cap.weld = messagebox.askyesno(
                    tr("挂接图线"), tr("接图点带边界焊？"), parent=dlg)
            refresh()

        def cap_remove(label):
            """预览点选删除装饰（该端口无装饰时静默返回）。"""
            e = sel_cap_end(label)
            if e is None:
                return
            old = _cap_on(e)
            if old is not None:
                st["caps"].remove(old)
                refresh()

        def drop_tail():
            """删链尾=最后一个链节点件（挂件不占链节点：支管台挂在
            宿主管上、不移动活动点也不算链尾——删链尾不误伤它；宿主
            链件被删时挂件随级联删，走 delete_at 与属性框删除同构）。"""
            tail = max((j for j, x in enumerate(st["items"])
                        if x.host < 0), default=-1)
            if tail >= 0:
                delete_at(tail)

        def clear_all():
            if st["items"] and messagebox.askyesno(
                    tr("管线建模"), tr("清空全部已放置元件？"), parent=dlg):
                st["items"].clear()
                st["caps"].clear()
                st["tap_active"] = None     # 复查修复：清空同时退出 TAP 态
                measure_from[0] = None
                refresh()

        ops = ttkb.Frame(page_panel)
        ops.pack(fill=X, padx=4, pady=(6, 0))
        ttkb.Button(ops, text=tr("放置所选零件"), command=place_part,
                    bootstyle=SUCCESS).pack(side=LEFT, padx=2)
        ttkb.Button(ops, text=tr("删除链尾"), command=drop_tail,
                    bootstyle=(WARNING, OUTLINE)).pack(side=LEFT, padx=2)
        ttkb.Button(ops, text=tr("清空"), command=clear_all,
                    bootstyle=(DANGER, OUTLINE)).pack(side=LEFT, padx=2)
        ttkb.Label(ops, text=tr("｜左键零件看属性（阀门=循环阀柄），右键看属性"),
                   bootstyle=SECONDARY).pack(side=LEFT, padx=6)

        hint_var = tk.StringVar()
        hint_lbl = ttkb.Label(page_panel, textvariable=hint_var,
                              wraplength=440)
        hint_lbl.pack(fill=X, padx=4, pady=(6, 0))
        ttkb.Button(dlg, text=tr("生成 PCF..."), command=lambda: generate(),
                    bootstyle=PRIMARY).pack(fill=X, padx=8, pady=(6, 8))

        # --- 实时预览：复用主窗口预览区（临时 PCF → 主窗口渲染管线） ---
        preview_tmp = os.path.join(data_dir(), "builder_preview.pcf")

        def schedule_render():
            """链变化 → 写临时 PCF → 主窗口实时预览（后台渲染、token
            防抖、焊点交互全套复用）；空链同步清预览画布（不清理旧管
            线图留在画布上，「清空」看起来无效）；非法链不动旧预览。"""
            if st["placed"] is None:
                return
            if st["doc"] is None:
                self._show_scene(SceneModel(297.0, 210.0), path=preview_tmp)
                return
            try:
                chain = make_chain()
                save_chain(chain, preview_tmp,
                           ref_var.get().strip() or "2105-NEW-00001",
                           spec_out(), units_bore=comps.unit,
                           bolt_lookup=bolt_lookup(),
                           include_notes=False)   # 注释不进预览（定稿）
            except Exception as exc:
                self.status_var.set(
                    tr("建模预览失败：{err}").format(err=str(exc)[:120]))
                return
            # 开放端口标记：活动点=当前放置目标（橙圈，下一零件落位指
            # 示），其余开放端灰圈仍可点（切换目标/挂装饰）
            act = sel_end()
            marks = []
            if st["items"]:
                marks.append((tuple(chain.start), tr("管线起点"), False))
            marks += [(tuple(e.pos), e.label, e is act)
                      for e in ends_all_cache]
            self._start_live_preview(preview_tmp, ref_var.get().strip(),
                                     open_marks=marks, bolt_marks=True)

        def refresh_hint():
            if st["placed"] is None:
                hint_var.set("⚠ " + (st["error"] or ""))
                hint_lbl.config(bootstyle=DANGER)
            elif not st["items"]:
                hint_var.set(
                    tr("空管线：选料后点「放置所选零件」开始，"
                       "放置端点即管线起点"))
                hint_lbl.config(bootstyle=INFO)
            else:
                ends = ends_cache
                hint_var.set(
                    tr("共 {n} 件｜开放端点 {m} 个｜弯头转角=绕进方向轴旋转"
                       "（右手定则，任意角度）")
                    .format(n=len(st["items"]), m=len(ends)))
                hint_lbl.config(bootstyle=SECONDARY)

        def spec_out():
            v = spec_field_var.get().strip()
            return "" if v == tr(ALL_SPEC) else v

        def bolt_lookup():
            """当前等级的螺栓行映射 {法兰口径: {孔径: (料号, 描述主干,
            螺母长, 外露长, 圆整值)}}：等级螺栓表引用行按管径范围圈定，
            法兰口径命中第一张表即用。「全部等级」/自由等级名/未配置 →
            空映射（writer 全跳过，不放螺栓）。"""
            spec = spec_out()
            if not spec:
                return {}
            bores = sorted({round(it.material.bore, 1)
                            for it in st["items"]
                            if it.material.category in ("FLANGE",
                                                        "FLANGE-BLIND")})
            out = {}
            for b in bores:
                for ref in specs.bolt_table_for(spec, b):
                    lib = specs._comp_lib(ref.lib)
                    if lib is None:
                        continue
                    rounding = dict(lib.bolt_tables()).get(ref.table_name)
                    if not rounding:
                        continue
                    rows = {}
                    for hd, code, desc, nut, exp in lib.bolts(
                            ref.table_name):
                        rows[round(hd, 1)] = (code, desc, nut, exp,
                                              rounding)
                    if rows:
                        out[b] = rows
                        break       # 第一张命中表
            return out

        def save_autosave():
            """建模进度落盘（2026-12-30「关闭再打开不丢进度」）：refresh
            尾随+关窗兜底。UI 会话值按字符串原样存（往返无损），items/
            caps 全字段快照——重开按存档恢复继续；空链也落盘=自然废弃
            旧进度（「清空」后不再询问恢复）。"""
            try:
                data = {
                    "version": 1,
                    "ref": ref_var.get().strip(),
                    "clib": comps.lib_name, "slib": specs.lib_name,
                    "spec": spec_field_var.get().strip(),
                    "sn": sn_var.get(), "se": se_var.get(),
                    "sz": sz_var.get(),
                    "sdn": sdn_var.get(), "sde": sde_var.get(),
                    "sdel": sdel_var.get(),
                    "angle": angle_var.get(),
                    "spec_group": spec_group_out(),
                }
                _j = chain_to_json(ChainModel(items=list(st["items"]),
                                              caps=list(st["caps"])))
                data["items"] = _j["items"]
                data["caps"] = _j["caps"]
                path = _autosave_path()
                os.makedirs(os.path.dirname(path), exist_ok=True)
                tmp = path + ".tmp"
                with open(tmp, "w", encoding="utf-8") as fh:
                    json.dump(data, fh, ensure_ascii=False, indent=1)
                os.replace(tmp, path)
            except (OSError, ValueError, TypeError):
                pass        # 尽力存：失败不打断建模

        def refresh(rerender=True):
            try:
                chain = make_chain()
                st["error"] = ""
                if not chain.items:
                    # 空管线不是错误：起点端点保持可选，供放第一件
                    st["placed"] = []
                    st["doc"] = None
                else:
                    st["placed"] = build_chain(
                        chain, {frozenset(p) for p in comps.port_pairs()})
                    st["doc"] = build_document(
                        chain, ref_var.get().strip() or "2105-NEW-00001",
                        spec_out(), units_bore=comps.unit,
                        bolt_lookup=bolt_lookup(),
                        spec_group=spec_group_out())
            except ChainError as exc:
                st["placed"] = None
                st["error"] = str(exc)
                st["doc"] = None
            measure_from[0] = None        # 几何已变：测距第一端作废
            refresh_ends()
            refresh_turn()
            refresh_hint()
            if rerender:
                schedule_render()
            save_autosave()

        # 预览点零件的属性框经此 API 操作链（清单不进面板）；开放端口
        # 点选（继续画管/挂装饰）同走此桥
        self._builder_api = {
            "placed": lambda: st["placed"],
            "replace": replace_at,
            "set_leg": set_leg,
            "set_flags": set_flags,
            "delete": delete_at,            "refresh": refresh,
            "dlg": dlg,
            "pick_end": pick_end,
            "olet_menu": pipe_menu,
            "olet_tap_menu": olet_tap_menu,
            "arm_tap": arm_tap,
            "current_part": lambda: (sel_part()
                                     if parts_list.winfo_exists() else None),
            "doc": lambda: st["doc"],
            "chain_items": lambda: st["items"],
            # 等级管理（建模菜单）复用活实例：库切换后 lambda 取到的是
            # 闭包单元的当前绑定；spec_changed 供管理弹窗 on_change 联动
            "comps": lambda: comps,
            "specs": lambda: specs,
            "spec_changed": on_spec_changed,
            # 规格候选（属性框本件规格区下拉；键=固定三 SPEC——
            # 2026-12-30 定稿属性框与面板动态字段集处理不同）
            "spec_cands": _spec_cands,
            # 可接续的端点（ends_cache 只含真正开放可放的端；已占用
            # 起点在 cap_ends_cache 里但不可「继续画管」）
            "can_pick": lambda label: any(e.label == label
                                          for e in ends_cache),
            "cap_menu": cap_menu,
            "cap_remove": cap_remove,
            "cap_on_label": lambda label: _cap_on(sel_cap_end(label)),
            "measure_click": measure_click,
        }

        def generate():
            if st["placed"] is None or st["doc"] is None:
                messagebox.showwarning(tr("管线建模"),
                                       st["error"] or tr("请先放置元件"),
                                       parent=dlg)
                return
            ref = ref_var.get().strip() or "2105-NEW-00001"
            path = filedialog.asksaveasfilename(
                parent=dlg, defaultextension=".pcf",
                initialfile=f"{ref}.pcf",
                filetypes=[(tr("PCF 文件"), "*.pcf")])
            if not path:
                return
            try:
                # 构档→落盘→parse 回读对拍：组件数一致才交付（自动焊缝
                # 计入实体组件，与回读侧同源）
                from pcf.parser import save as pcf_save
                from pcf.writer import build_document
                doc = build_document(make_chain(), ref, spec_out(),
                                     units_bore=comps.unit,
                                     bolt_lookup=bolt_lookup(),
                                     spec_group=spec_group_out())
                pcf_save(doc, path)
                from pcf import load as pcf_load
                back = pcf_load(path)
                if len(back.pipelines[0].components) != \
                        len(doc.pipelines[0].components):
                    raise ValueError(tr("闭环对拍失败：组件数不一致"))
            except Exception as exc:
                messagebox.showerror(tr("生成 PCF 失败"), str(exc),
                                     parent=dlg)
                return
            save_autosave()   # 成品已落盘：进度存档刷到最新再转预览
            if messagebox.askyesno(
                    tr("管线建模"),
                    tr("已生成：\n{p}\n\n立即在主窗口预览？").format(p=path),
                    parent=dlg):
                dlg.destroy()
                self._start_live_preview(path, ref)

        # 起点变化即重校验（400ms 防抖：entry 逐键输入不狂触发渲染）；
        # 等级名联动 PIPING-SPEC（手动可改）
        pending = {"id": None}

        def debounced_refresh(*_a):
            if pending["id"] is not None:
                dlg.after_cancel(pending["id"])
            pending["id"] = dlg.after(400, lambda: refresh())
        for var in (sn_var, se_var, sz_var, sdn_var, sde_var, sdel_var):
            var.trace_add("write", debounced_refresh)
        spec_combo.config(postcommand=lambda: spec_combo.config(
            values=[tr(ALL_SPEC)] + specs.specs()))
        spec_var.trace_add("write", lambda *_a: (
            spec_field_var.set("" if spec_var.get() == tr(ALL_SPEC)
                               else spec_var.get()),
            refresh_bores(),
            debounced_refresh()))

        def restore_session():
            """按自动存档恢复会话：UI 变量回填 + 链重装。此点各 var 的
            trace 均已注册（起点/方向触发的是 400ms 防抖，与随后的初始
            refresh 同链不冲突；库同名切换在 on_clib_change 短路）。"""
            try:
                chain = chain_from_json(saved)
            except (ValueError, TypeError):
                messagebox.showwarning(
                    tr("管线建模"), tr("存档无法读取，已放弃恢复"),
                    parent=dlg)
                return
            ref_var.set(str(saved.get("ref") or "2105-NEW-00001"))
            for var, key in ((sn_var, "sn"), (se_var, "se"),
                             (sz_var, "sz"), (sdn_var, "sdn"),
                             (sde_var, "sde"), (sdel_var, "sdel"),
                             (angle_var, "angle")):
                val = saved.get(key)
                if val is not None:
                    var.set(str(val))
            spec_var.set(str(saved.get("spec") or "") or tr(ALL_SPEC))
            sg = saved.get("spec_group") or {}
            for k, v in spec_vars.items():
                # 只回填当前字段集里有的键（图框字段集可能已变）
                if k in sg:
                    v.set(str(sg[k]))
            st["items"][:] = chain.items
            st["caps"][:] = chain.caps
            self.status_var.set(tr("已恢复建模进度：{n} 件").format(
                n=len(chain.items)))

        if resume and saved is not None:
            restore_session()

        def close_builder():
            if pending["id"] is not None:
                try:
                    dlg.after_cancel(pending["id"])
                except tk.TclError:
                    pass
                pending["id"] = None
            save_autosave()   # 关窗兜底：规格组等纯 UI 值未触发 refresh
            dlg.destroy()
        dlg.protocol("WM_DELETE_WINDOW", close_builder)

        refresh_lib_combo()
        on_spec_changed()
        refresh()

    def _show_about(self):
        """关于弹窗：软件版本信息与 GitHub 项目地址（链接可点击）"""
        dlg = ttkb.Toplevel(self.root)
        dlg.title(tr("关于 PCF 收集器"))
        dlg.transient(self.root)
        dlg.resizable(False, False)
        dlg.grab_set()
        body = ttkb.Frame(dlg)
        body.pack(padx=28, pady=(20, 4))
        ttkb.Label(body, text="PCF 收集器",
                   font=("TkDefaultFont", 13, "bold")).pack()
        ttkb.Label(body, text=tr("版本 {v}").format(v=APP_VERSION)).pack(pady=(2, 8))
        ttkb.Label(body, text=tr("PCF → 单线轴测图（ISO）渲染器"),
                   bootstyle=SECONDARY).pack()
        ttkb.Label(body, text="GitHub:", bootstyle=SECONDARY).pack(pady=(12, 0))
        # ttkbootstrap 无 link 样式：蓝色+下划线+手型光标模拟超链接
        link = ttkb.Label(body, text=GITHUB_URL, bootstyle=INFO,
                          font=("TkDefaultFont", 9, "underline"),
                          cursor="hand2")
        link.pack()
        link.bind("<Button-1>", lambda _e: webbrowser.open(GITHUB_URL))
        ttkb.Button(dlg, text=tr("确定"), command=dlg.destroy,
                    bootstyle=SUCCESS, width=8).pack(pady=(6, 16))

    def _on_render_iso(self):
        """生成轴测图：按管线清单勾选项出图；无清单时提示先打开 PCF 文件夹"""
        if self._scanning:
            messagebox.showinfo(tr("生成轴测图"), tr("PCF 清单仍在扫描，请稍候"),
                                parent=self.root)
            return
        if self._exporting:
            messagebox.showinfo(tr("生成轴测图"), tr("表格导出进行中，请等待完成"),
                                parent=self.root)
            return
        folder = None
        pcf_files = []
        checked = [r for r in self.pipeline_rows if r["checked"]]
        missing = [r["name"] for r in self._revalidate_rows(checked)]
        if missing:
            messagebox.showwarning(
                tr("生成轴测图"),
                tr("以下管线的原始 PCF 文件已缺失，请先重新打开 PCF 文件夹：\n")
                + "\n".join(missing[:10]), parent=self.root)
            return
        if checked:
            folder = checked[0].get("folder") or os.path.dirname(checked[0]["path"])
            pcf_files = [r["path"] for r in checked]
        else:
            messagebox.showinfo(tr("生成轴测图"), tr("请先打开 PCF 文件夹并勾选管线"),
                                parent=self.root)
            return

        # 同名图纸号不再在此拦截：续接/邻图严格按文件夹作用域，输出镜像
        # 输入子目录（drawings/<相对目录>/<stem>.pdf），不同目录的同名
        # PCF 互不冲突；此处旧的全批重名硬校验已与 render_pcf_files 脱节。
        s = self.render_settings

        if not self._render_lock.acquire(blocking=False):
            messagebox.showinfo(tr("生成轴测图"), tr("已有渲染任务进行中，请等待完成"),
                                parent=self.root)
            return
        self._render_busy = True
        self.btn_new.state(["disabled"])
        self._update_action_states()    # 出图中：生成/合并/导出互斥灰掉
        self.status_var.set(tr("正在生成轴测图（来源: {folder}）...").format(folder=folder))
        self._set_batch_progress(0, cancellable=True)
        cancel_event = threading.Event()
        self._cancel_event = cancel_event
        # 焊点覆盖快照：出图过程中用户改号不影响本批编号，渲染线程
        # 也不再与主线程共享可变字典
        weld_snapshot = {k: dict(v) for k, v in self._weld_overrides.items()}
        thread = threading.Thread(
            target=self._render_iso_worker,
            args=(folder, pcf_files, s["north"], s["quadrant"], s["spool"] or None,
                  s["ffw"], s["paper"], s["to_scale"], s["nts_min"], s["nts_max"],
                  s["skew"], s.get("encoding", "auto"), weld_snapshot, cancel_event,
                  s.get("bom_ratios"), s.get("cut_ratios"), s.get("layout")),
            daemon=True)
        thread.start()

    def _set_batch_progress(self, percent, cancellable=False):
        """主线程更新批量进度条；percent=None 隐藏整条"""
        if percent is None:
            self.progress_bar.pack_forget()
            self.btn_cancel.pack_forget()
            return
        if not self.progress_bar.winfo_manager():
            self.progress_bar.pack(side=LEFT, fill=X, expand=YES)
        if cancellable and not self.btn_cancel.winfo_manager():
            self.btn_cancel.pack(side=LEFT, padx=(6, 0))
        elif not cancellable:
            self.btn_cancel.pack_forget()
        self.progress_var.set(max(0.0, min(100.0, percent)))

    def _on_cancel_batch(self):
        if self._cancel_event is not None:
            self._cancel_event.set()
            self.btn_cancel.state(["disabled"])
            self.status_var.set(tr("正在取消：当前文件完成后停止…"))

    def _batch_buttons_done(self):
        """Re-enable batch buttons and clear the progress bar/cancel state."""
        self._render_busy = False
        self.btn_new.state(["!disabled"])
        # 生成/合并按勾选与任务状态集中恢复（无勾选则保持灰）
        self._update_action_states()
        self.btn_cancel.state(["!disabled"])
        self._cancel_event = None
        self._set_batch_progress(None)

    def _render_iso_worker(self, folder, pcf_files, north, quadrant, spool_key,
                           detect_ffw, paper, to_scale, nts_min, nts_max, skew,
                           encoding="auto", weld_overrides=None, cancel_event=None,
                           bom_ratios=None, cut_ratios=None, layout=None):
        """后台渲染（工作线程）"""
        # 发起时的预览令牌：出图期间用户点了别的管线（锁忙被拒）或恰在
        # 锁释放与 done 排队之间点了预览，令牌已变——不再自动跳预览，
        # 尊重用户的新选择
        token = getattr(self, "_preview_token", 0)
        try:
            import pcf_renderer

            out_dir = os.path.join(folder, "drawings")
            failures = []
            # mirror_root=扫描根：输出按输入相对结构镜像建子目录（严格
            # 作用域配套——同名 stem 落不同子目录互不冲突）
            summaries = pcf_renderer.render_pcf_files(
                pcf_files, out_dir, mirror_root=folder, north_axis=north, quadrant=quadrant,
                paper=paper, to_scale=to_scale,
                spool_key=spool_key, detect_ffw=detect_ffw,
                nts_min_mm=nts_min, nts_max_mm=nts_max, skew_deg=skew,
                encoding=encoding, bom_col_ratios=bom_ratios,
                cut_col_ratios=cut_ratios, layout=layout,
                weld_number_overrides=weld_overrides, failures=failures,
                cancel_event=cancel_event,
                progress_cb=lambda msg, cur, tot: self._post(
                    lambda m=msg, c=cur, t=tot: (
                        self.status_var.set(f"{m} ({c}/{t})"),
                        self._set_batch_progress(100.0 * c / max(tot, 1), True))))

            def done():
                self._batch_buttons_done()
                cancelled = bool(cancel_event and cancel_event.is_set())
                n_pdf = len(summaries)
                total_w = sum(s["welds"] for s in summaries)
                warn_lines = [f"{os.path.basename(s['pcf'])}: {w}"
                              for s in summaries for w in s["warnings"]]
                head = tr("已取消") if cancelled else tr("轴测图完成")
                n_failed = 0 if cancelled else len(failures)
                self.status_var.set(
                    tr("{head}: 成功 {n_pdf} 张, 失败 {n_failed} 个, "
                       "焊缝 {total_w} 个").format(
                           head=head, n_pdf=n_pdf, n_failed=n_failed, total_w=total_w)
                    + (tr(", 警告 {n} 条").format(n=len(warn_lines)) if warn_lines else ""))
                if summaries or failures or cancelled:
                    if cancelled:
                        msg = tr("批次已取消：已完成 {n_pdf} 张并保留输出。\n"
                                 "正在渲染的当前文件可能已完成；尚未处理的文件未生成。\n\n"
                                 ).format(n_pdf=n_pdf)
                    else:
                        msg = (tr("已生成 {n_pdf} 张轴测图:\n").format(n_pdf=n_pdf) +
                               "\n".join(os.path.basename(s['pdf']) for s in summaries[:10]) +
                               ("\n..." if n_pdf > 10 else "") + "\n\n")
                    msg += tr("输出目录:\n{dir}").format(dir=out_dir)
                    if failures:
                        msg += (tr("\n\n失败文件:\n") +
                                "\n".join(f"{n}: {e[:160]}" for n, e in failures[:10]) +
                                ("\n..." if len(failures) > 10 else ""))
                    if warn_lines:
                        msg += (tr("\n\n警告:\n") + "\n".join(warn_lines[:8]) +
                                ("\n..." if len(warn_lines) > 8 else ""))
                    if failures and not cancelled:
                        messagebox.showwarning(tr("生成轴测图（部分失败）"), msg,
                                               parent=self.root)
                    else:
                        messagebox.showinfo(tr("生成轴测图"), msg, parent=self.root)
                    if summaries and not cancelled:
                        # 打不开目录不能中断 done 后半段（_refresh_pdf_flags/
                        # 自动预览会整段跳过），用吞 OSError 的 _open_path
                        self._open_path(out_dir)
                # 出图后刷新清单"图"列；令牌未变才自动预览第一条管线
                self._refresh_pdf_flags()
                src = next((s["pcf"] for s in summaries), None)
                if src and not cancelled and token == getattr(self, "_preview_token", 0):
                    self._start_live_preview(src)
            self._post(done)
        except Exception:
            err = traceback.format_exc()

            def fail():
                self._batch_buttons_done()
                self.status_var.set(tr("轴测图生成失败"))
                messagebox.showerror(tr("生成轴测图失败"), err[-1500:], parent=self.root)
            self._post(fail)
        finally:
            self._render_lock.release()

    def _on_render_merged(self):
        """合并出图：勾选的 PCF 按厂区坐标合成一张综合轴测图（只出 PDF）"""
        if self._scanning:
            messagebox.showinfo(tr("合并出图"), tr("PCF 清单仍在扫描，请稍候"),
                                parent=self.root)
            return
        if self._exporting:
            messagebox.showinfo(tr("合并出图"), tr("表格导出进行中，请等待完成"),
                                parent=self.root)
            return
        checked = [r for r in self.pipeline_rows if r["checked"]]
        missing = [r["name"] for r in self._revalidate_rows(checked)]
        if missing:
            messagebox.showwarning(
                tr("合并出图"),
                tr("以下管线的原始 PCF 文件已缺失，请先重新打开 PCF 文件夹：\n")
                + "\n".join(missing[:10]), parent=self.root)
            return
        # 去重（一文件一勾选行，但保险起见按路径去重并保持勾选顺序）
        seen, entries = set(), []
        for r in checked:
            p = r["path"]
            if p not in seen:
                seen.add(p)
                entries.append(p)
        if len(entries) < 2:
            messagebox.showinfo(tr("合并出图"), tr("请先勾选至少两个 PCF 管线再合并出图"),
                                parent=self.root)
            return

        if not self._render_lock.acquire(blocking=False):
            messagebox.showinfo(tr("合并出图"), tr("已有渲染任务进行中，请等待完成"),
                                parent=self.root)
            return
        s = self.render_settings
        folder = checked[0].get("folder") or os.path.dirname(checked[0]["path"])
        self._render_busy = True
        self.btn_new.state(["disabled"])
        self._update_action_states()    # 合并中：生成/合并/导出互斥灰掉
        self.status_var.set(tr("正在合并出图（{n} 张）...").format(n=len(entries)))
        self._set_batch_progress(0, cancellable=False)
        # 焊点覆盖快照：合并渲染期间用户改号不影响本次编号
        weld_snapshot = {k: dict(v) for k, v in self._weld_overrides.items()}
        thread = threading.Thread(
            target=self._render_merged_worker,
            args=(folder, entries, s["north"], s["quadrant"],
                  s["to_scale"], s["nts_min"], s["nts_max"], s["skew"],
                  s.get("encoding", "auto"), weld_snapshot,
                  s.get("bom_ratios"), s.get("cut_ratios"), s.get("layout")),
            daemon=True)
        thread.start()

    def _render_merged_worker(self, folder, paths, north, quadrant,
                              to_scale, nts_min, nts_max, skew,
                              encoding="auto", weld_overrides=None,
                              bom_ratios=None, cut_ratios=None, layout=None):
        """后台合并出图（工作线程）：合成虚拟文档渲染一份 PDF"""
        # 发起时的预览令牌：合并耗时较长，期间用户若点了别的管线预览
        # （锁忙被拒、或恰在锁释放与 done 排队之间成功发起），令牌已变；
        # done 里令牌相等才切画布，别顶掉用户刚点开的预览
        token = getattr(self, "_preview_token", 0)
        try:
            import pcf_renderer

            out_dir = os.path.join(folder, "drawings")
            summary = pcf_renderer.render_merged_pdf(
                [(p, None) for p in paths], out_dir, north_axis=north,
                quadrant=quadrant, to_scale=to_scale,
                nts_min_mm=nts_min, nts_max_mm=nts_max, skew_deg=skew,
                encoding=encoding, bom_col_ratios=bom_ratios,
                cut_col_ratios=cut_ratios, layout=layout,
                progress_cb=lambda msg, cur, tot: self._post(
                    lambda m=msg, c=cur, t=tot: (
                        self.status_var.set(m),
                        self._set_batch_progress(100.0 * c / max(t, 1), False))))

            # 合并预览不再无条件渲染第二遍（大合并近翻倍耗时）：出图完成
            # 后询问用户是否查看；选择"是"才在后台生成矢量场景
            def done():
                self._batch_buttons_done()
                warns = summary["warnings"]
                self.status_var.set(
                    tr("合并出图完成: {pdf}, 焊缝 {n} 个").format(
                        pdf=os.path.basename(summary['pdf']), n=summary['welds'])
                    + (tr(", 警告 {n} 条").format(n=len(warns)) if warns else ""))
                msg = tr("已生成合并轴测图:\n{pdf}\n\n管线 {n} 张, 焊缝 {w} 个, "
                         "BOM {b} 行\n\n合并 PCF 已同步输出:\n{m}").format(
                             pdf=summary['pdf'], n=len(paths),
                             w=summary['welds'], b=summary['bom'],
                             m=summary.get('merged_pcf', ''))
                if warns:
                    msg += (tr("\n\n警告:\n") + "\n".join(warns[:8])
                            + ("\n..." if len(warns) > 8 else ""))
                messagebox.showinfo(tr("合并出图"), msg, parent=self.root)
                self._open_path(out_dir)   # 打不开目录不阻断合并预览询问
                # 预览按需：用户确认后才渲染第二遍；令牌相等才切画布，
                # 避免顶掉用户刚点开的单管预览。合并图 path=None 禁改号。
                if token == getattr(self, "_preview_token", 0) and messagebox.askyesno(
                        tr("合并预览"),
                        tr("是否在左侧查看合并总图？\n（需要再渲染一次，稍候）"),
                        parent=self.root):
                    self._start_merged_preview(paths, north, quadrant, to_scale,
                                               nts_min, nts_max, skew, encoding,
                                               weld_overrides, token, layout)
            self._post(done)
        except Exception:
            err = traceback.format_exc()

            def fail():
                self._batch_buttons_done()
                self.status_var.set(tr("合并出图失败"))
                messagebox.showerror(tr("合并出图失败"), err[-1500:], parent=self.root)
            self._post(fail)
        finally:
            self._render_lock.release()

    def _start_merged_preview(self, paths, north, quadrant, to_scale,
                              nts_min, nts_max, skew, encoding, weld_overrides,
                              token, layout=_UNSET):
        """合并 PDF 完成后的按需预览：重新走一遍合并+场景渲染（后台）。

        参数留存 _merged_preview_last：北向标单击临时切象限后按原参数
        重渲染（象限取 _preview_quadrant 覆盖值，见 _rerender_preview）。
        layout 缺省（_UNSET）= 重放时取当前 render_settings——象限重放
        等场景下跟随最新图幅设置。"""
        if not self._render_lock.acquire(blocking=False):
            return
        if layout is _UNSET:
            layout = self.render_settings.get("layout")
        self._merged_preview_last = (paths, north, quadrant, to_scale,
                                     nts_min, nts_max, skew, encoding,
                                     weld_overrides, layout)
        self.status_var.set(tr("正在生成合并预览…"))

        def work():
            try:
                import pcf_renderer
                scene, result = pcf_renderer.render_merged_scene(
                    [(p, None) for p in paths], north_axis=north,
                    quadrant=(self._preview_quadrant or quadrant),
                    to_scale=to_scale,
                    nts_min_mm=nts_min, nts_max_mm=nts_max, skew_deg=skew,
                    encoding=encoding, layout=layout,
                    weld_number_overrides=weld_overrides)

                def show():
                    if token == getattr(self, "_preview_token", 0):
                        self._show_scene(scene, result,
                                         tr("合并图（{n} 张）").format(n=len(paths)),
                                         None)
                self._post(show)
            except Exception as exc:
                err = str(exc)

                def fail():
                    self.status_var.set(tr("合并预览失败：{err}").format(err=err[:120]))
                self._post(fail)
            finally:
                self._render_lock.release()

        threading.Thread(target=work, daemon=True).start()

    # ==================== 导出 Excel ====================

    def _on_export(self):
        """导出数据到 Excel：直接解析 PCF 文件，不依赖数据库"""
        if not HAS_OPENPYXL:
            messagebox.showerror(tr("错误"), tr("缺少 openpyxl 库，请运行: pip install openpyxl"))
            return
        if not self.pipeline_rows:
            messagebox.showwarning(tr("提示"), tr("请先打开 PCF 文件夹"))
            return
        if getattr(self, "_exporting", False):
            return
        if self._render_lock.locked():
            messagebox.showinfo(tr("导出表格"), tr("渲染任务进行中，请等待完成"),
                                parent=self.root)
            return
        if self._scanning:
            messagebox.showinfo(tr("导出表格"), tr("PCF 清单仍在扫描，请稍候"),
                                parent=self.root)
            return
        # 范围：勾选项优先，也可导出全部（含未勾选）
        checked = [r for r in self.pipeline_rows if r["checked"]]
        if checked:
            scope = messagebox.askyesnocancel(
                tr("导出范围"),
                tr("只导出勾选的 {n} 条管线？\n\n"
                   "「是」=仅勾选，「否」=全部 {t} 条，「取消」=返回").format(
                       n=len(checked), t=len(self.pipeline_rows)),
                parent=self.root)
            if scope is None:
                return
            candidates = checked if scope else list(self.pipeline_rows)
        else:
            candidates = list(self.pipeline_rows)
        missing = self._revalidate_rows(candidates)
        if missing:
            messagebox.showwarning(
                tr("导出表格"), tr("以下 PCF 已缺失，无法导出：\n")
                + "\n".join(r["name"] for r in missing[:10]), parent=self.root)
            return
        rows = [r for r in candidates if not r.get("missing")]
        if not rows:
            return
        folder = rows[0].get("folder") or os.path.dirname(rows[0]["path"])
        default_file = os.path.basename(folder.rstrip("\\/")) + ".xlsx"
        output_path = filedialog.asksaveasfilename(
            title=tr("导出到 Excel"),
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=default_file)
        if not output_path:
            return
        encoding = self._encoding_value()
        self._exporting = True
        self.btn_new.state(["disabled"])
        self._update_action_states()      # 导出中：出图/合并/导出互斥灰掉
        self._set_batch_progress(0, cancellable=False)
        threading.Thread(target=self._export_worker,
                         args=(rows, output_path, encoding), daemon=True).start()

    def _export_worker(self, rows, output_path, encoding):
        """后台导出：PIPELINE 一表 + 每元件类型一表（全字段+点坐标）。

        与原数据库导出同语义：同管线同 UCI 的元件归并为一行（同 spool
        多段直管只保留下料管一行）；无 UCI 的元件不去重。"""
        try:
            from pcf.parser import load
            wb = Workbook()
            wb.remove(wb.active)
            pipe_keys: list[str] = []
            pipe_rows: list[dict] = []
            comp_data: dict[str, dict] = {}
            seen = set()

            def _cell(line):
                parts = line.raw.strip().split(None, 1)
                return parts[1].strip() if len(parts) > 1 else ""

            for i, r in enumerate(rows):
                doc = load(r["path"], encoding=encoding)
                ref = r.get("ref") or r["name"]
                for pl in doc.pipelines:
                    values = {}
                    for a in pl.header_lines:
                        if a.key == "PIPELINE-REFERENCE" or a.key.startswith("!"):
                            continue  # "!" 行是 ISOGEN 注释，不是管线属性
                        if a.key not in values and a.key not in pipe_keys:
                            pipe_keys.append(a.key)
                        values[a.key] = _cell(a)
                    pipe_rows.append({"REFERENCE": pl.reference, "FILE": r["name"],
                                      "values": values})
                for c in doc.real_components():
                    uci = c.get("UCI") or ""
                    if uci:
                        key = (ref, c.type, uci)
                        if key in seen:
                            continue
                        seen.add(key)
                    data = comp_data.setdefault(c.type, {"keys": [], "rows": []})
                    fields, points = {}, {}
                    for a in c.attributes:
                        if a.key.startswith("!"):
                            continue  # "!" 行是 ISOGEN 注释，不进字段表
                        val = _cell(a)
                        if a.key.endswith("-POINT") or a.key == "CO-ORDS":
                            n = sum(1 for k in points if k.startswith(a.key + "#")) + 1
                            k = f"{a.key}#{n}"
                            points[k] = val
                        else:
                            k = a.key
                            fields[k] = val
                        if k not in data["keys"]:
                            data["keys"].append(k)
                    data["rows"].append((ref, fields, points))
                self._post(lambda c=i + 1, t=len(rows): (
                    self.status_var.set(tr("导出解析 {c}/{t}").format(c=c, t=t)),
                    self._set_batch_progress(100.0 * c / max(t, 1), False)))

            used_titles: set[str] = set()
            if pipe_rows:
                ws = wb.create_sheet(_sheet_title("PIPELINE", used_titles))
                headers = ["REFERENCE", "FILE"] + pipe_keys
                for j, h in enumerate(headers):
                    ws.cell(row=1, column=j + 1, value=h)
                for i, pr in enumerate(pipe_rows):
                    ws.cell(row=i + 2, column=1, value=pr["REFERENCE"])
                    ws.cell(row=i + 2, column=2, value=pr["FILE"])
                    for j, k in enumerate(pipe_keys):
                        ws.cell(row=i + 2, column=3 + j,
                                value=self._safe_str(pr["values"].get(k)))
            for comp_type, data in comp_data.items():
                ws = wb.create_sheet(_sheet_title(comp_type, used_titles))
                headers = ["REFERENCE"] + data["keys"]
                for j, h in enumerate(headers):
                    ws.cell(row=1, column=j + 1, value=h)
                for i, (ref, fields, points) in enumerate(data["rows"]):
                    ws.cell(row=i + 2, column=1, value=ref)
                    for j, k in enumerate(data["keys"]):
                        v = fields.get(k, points.get(k))
                        ws.cell(row=i + 2, column=2 + j, value=self._safe_str(v))

            # 原子落盘：先写 .tmp 再替换，导出中途崩溃/断电不会留下
            # 残缺 xlsx 顶掉上次导出的完整文件
            tmp_path = output_path + ".tmp"
            try:
                wb.save(tmp_path)
                os.replace(tmp_path, output_path)
            finally:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)

            def done():
                self._exporting = False
                self.btn_new.state(["!disabled"])
                self._update_action_states()
                self._set_batch_progress(None)
                self.status_var.set(tr("导出完成：{path}").format(path=output_path))
                if messagebox.askyesno(
                        tr("导出完成"),
                        tr("已导出 {n} 条管线：\n{path}\n\n是否打开所在文件夹？").format(
                            n=len(rows), path=output_path), parent=self.root):
                    self._reveal_file(output_path)
            self._post(done)
        except Exception:
            err = traceback.format_exc()

            def fail():
                self._exporting = False
                self.btn_new.state(["!disabled"])
                self._update_action_states()
                self._set_batch_progress(None)
                self.status_var.set(tr("导出失败"))
                messagebox.showerror(tr("错误"), err[-1500:], parent=self.root)
            self._post(fail)

    # ==================== 辅助方法 ====================

    @staticmethod
    def _safe_str(value):
        if value is None:
            return ""
        return str(value)


def _crash_log_path():
    """崩溃日志：复现闪退时留硬崩溃栈与回调异常现场（%TEMP% 不入库）"""
    import tempfile
    return os.path.join(tempfile.gettempdir(), "pcf_app_crash.log")


def main():
    """Application entry point: crash logging on, then the GUI main loop."""
    import faulthandler

    # 硬崩溃取证：native 段错误等 Python 接不到的崩溃也留栈；启动即清空旧日志
    log = open(_crash_log_path(), "w", encoding="utf-8")
    log.write(f"--- PCF收集器 启动 {time.strftime('%Y-%m-%d %H:%M:%S')} ---\n")
    log.flush()
    faulthandler.enable(log)

    # 语言切换 = 销毁重建：while 循环每轮建一个窗口；_switch_lang 置
    # _restart_after_close 后 destroy 结束 mainloop，回到这里重建整个界面。
    # 单例必须重置：ttkbootstrap.Style 缓存绑着已销毁旧窗口的 tk 解释器，
    # 新窗口里首次构建未用过的 bootstyle 组合会 "application has been
    # destroyed"（渲染设置开关实锤）；重置后新 Style 绑新窗口。
    while True:
        ttkb.style.Style.instance = None
        root = ttkb.Window(themename="cosmo")

        def _log_exc(exc, val, tb):
            # Tkinter 回调约定三参（异常类, 实例, 栈）：曾把首参当实例传给
            # 单参 print_exception，处理器自身 TypeError，界面异常全静默
            log.write(f"[回调异常 {time.strftime('%H:%M:%S')}]\n")
            traceback.print_exception(exc, val, tb, file=log)
            log.flush()
            messagebox.showerror(tr("界面异常（已记录日志）"), "".join(
                traceback.format_exception(exc, val, tb))[-1500:], parent=root)

        root.report_callback_exception = _log_exc
        app = PcfApp(root)
        app._crash_log = log          # UI 泵异常也落日志（原 print_exc 无窗口时不可见）
        root.mainloop()
        if not getattr(app, "_restart_after_close", False):
            break


if __name__ == "__main__":
    import multiprocessing

    # PyInstaller 冻结 exe 的多进程渲染（spawn）必需：子进程引导要经过这里
    multiprocessing.freeze_support()
    main()

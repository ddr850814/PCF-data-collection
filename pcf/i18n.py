"""GUI bilingual strings: zh source text is the key, en lives in _EN."""

# 为什么中文原文当键：GUI 以中文为源语言，tr() 查不到翻译时回退中文原文，
# 翻译可渐进补齐、漏一条也不会炸出裸键名；语言切换靠销毁重建窗口生效，
# 本模块只做无状态的字符串查询，多线程只读安全
_lang = "zh"

# 动态文案统一走模板占位符（{n} 等），EN 侧保持同一组占位符
_EN = {
    # ---- 标题 / 菜单 / 主面板 ----
    "PCF收集": "PCF Collector",
    "帮助": "Help",
    "关于 PCF 收集器": "About PCF Collector",
    "版本 {v}": "Version {v}",
    "PCF → 单线轴测图（ISO）渲染器":
        "PCF → single-line isometric (ISO) drawing renderer",
    "语言": "Language",
    "文件": "File",
    "编码": "Encoding",
    "操作": "Actions",
    "打开PCF文件夹": "Open Folder",
    "编码:": "Encoding:",
    "自动（UTF-8 优先）": "Auto (UTF-8 first)",
    "导出表格": "Export Table",
    "绘图": "Drawing",
    "生成轴测图": "Generate ISO",
    "合并出图": "Merge Drawings",
    "出图设置...": "Render Settings...",
    "管线清单": "Pipeline List",
    "全选": "All",
    "清空": "Clear",
    "筛选:": "Filter:",
    "（双击开 PDF）": "(Double-click opens PDF)",
    "选": "Sel",
    "管线号": "Pipeline",
    "文件": "File",
    "图": "PDF",
    "缺": "Missing",
    "更新": "Stale",
    "取消": "Cancel",
    "确定": "OK",
    "重置": "Reset",
    "就绪": "Ready",
    "、": ", ",
    # ---- 扫描 / 打开文件夹 ----
    "正在扫描 PCF 文件...": "Scanning PCF files...",
    "扫描管线 {c}/{t}": "Scanning {c}/{t}",
    "文件夹中没有 .pcf 文件": "No .pcf files in the folder",
    "打开文件夹失败": "Failed to open folder",
    "打开PCF文件夹失败": "Open Folder Failed",
    "请等当前渲染/导出任务完成后再切换文件夹":
        "Wait for the current render/export task to finish before switching folders",
    "选择包含 PCF 文件的文件夹": "Select a folder containing PCF files",
    "发现同名 PCF": "Duplicate PCF Names",
    "{n} 组同名文件分布在不同子目录：{sample}{more}\n\n"
    "同名图纸号会使续接表和 PDF/CSV 输出冲突，整批出图会被拒绝。\n"
    "已默认只勾选每组第一个；其余项可选中后单独出图，或先改名/分目录处理。":
        "{n} groups of same-named files across subfolders: {sample}{more}\n\n"
        "Duplicate drawing numbers would clash in spool tables and PDF/CSV "
        "outputs; the whole batch is rejected.\nOnly the first of each group "
        "is checked by default; the rest can be drawn individually, or "
        "rename/split folders first.",
    "管线清单：{n} 条（来源 {folder}）": "Pipeline list: {n} items (from {folder})",
    # ---- 清单右键菜单 ----
    "打开 PDF": "Open PDF",
    "打开输出目录": "Open Output Folder",
    "在资源管理器中选中 PCF": "Reveal PCF in Explorer",
    "重新预览": "Preview Again",
    "打开 PDF 失败": "Open PDF Failed",
    # ---- 预览 ----
    "原始 PCF 文件缺失，无法预览，请重新打开 PCF 文件夹":
        "Source PCF file is missing; reopen the PCF folder",
    "已有渲染任务进行中，请等它完成后再预览":
        "A render task is running; wait for it to finish before previewing",
    "预览渲染中：{name} ...": "Previewing {name} ...",
    "预览失败：{err}": "Preview failed: {err}",
    "（该管线无图面内容）": "(no drawing content)",
    " · 象限 {q}（仅预览）": " · Quadrant {q} (preview only)",
    "预览：{label}": "Preview: {label}",
    "预览完成": "Preview done",
    "预览象限：{cur} → {nxt}（仅预览，出图仍用设置）":
        "Preview quadrant: {cur} → {nxt} (preview only; drawing uses settings)",
    "北向标 · 当前象限 {cur} · 单击切换（仅预览）":
        "North arrow · Quadrant {cur} · Click to cycle (preview only)",
    "焊点 {n} · 单击修改编号": "Weld {n} · Click to edit number",
    "焊点 {n}（已手动改号） · 单击修改编号":
        "Weld {n} (manually renumbered) · Click to edit number",
    "选中：{a} {b}": "Selected: {a} {b}",
    # ---- 焊点编号 ----
    "焊点编号": "Weld Number",
    "焊点当前编号 {n}\n输入新编号（允许重复）；留空恢复自动编号：":
        "Current weld number {n}\nEnter a new number (duplicates allowed); "
        "leave empty to restore auto numbering:",
    "焊点 {n} 已恢复自动编号": "Weld {n} restored to auto numbering",
    "编号 {v} 不是整数，已忽略": "{v} is not an integer; ignored",
    "焊点 {n} → {v}": "Weld {n} → {v}",
    "导出编号 JSON": "Export Weld JSON",
    "导入编号 JSON": "Import Weld JSON",
    "导出编号": "Export Numbers",
    "导入编号": "Import Numbers",
    "请先在管线清单点选一条管线出预览":
        "Click a pipeline in the list to preview first",
    "导出焊点编号": "Export Weld Numbers",
    "焊点编号.json": "weld-numbers.json",
    "写入失败：{err}": "Write failed: {err}",
    "请先在管线清单勾选要导出的管线":
        "Tick pipelines in the list to export first",
    "勾选的管线里没有改过的焊点编号":
        "No edited weld numbers in the ticked pipelines",
    "导出 {n} 条焊点编号（{m} 条管线）→ {name}":
        "Exported {n} weld numbers ({m} pipelines) → {name}",
    "导入焊点编号": "Import Weld Numbers",
    "JSON 无效：{err}": "Invalid JSON: {err}",
    "导入 {n} 条焊点编号": "Imported {n} weld numbers",
    "导入 {m} 条管线的焊点编号": "Imported weld numbers for {m} pipelines",
    "，忽略未知管线 {n} 条": ", skipped {n} unknown pipelines",
    "JSON 里没有匹配的管线名": "No pipeline names in the JSON match the list",
    "{stem}-焊点编号.json": "{stem}-weld-numbers.json",
    "导出 {n} 条焊点编号 → {name}": "Exported {n} weld numbers → {name}",
    # ---- 出图设置弹窗 ----
    "按比例": "To scale",
    "{north}/{quadrant} · {paper} · {nts} · 斜倾{skew:g}° · 分段:{spool} · 编码:{enc}":
        "{north}/{quadrant} · {paper} · {nts} · Skew {skew:g}° · "
        "Spool: {spool} · Encoding: {enc}",
    "出图设置": "Render Settings",
    "视角与图纸": "View & Paper",
    "北向轴:": "North Axis:",
    "象限:": "Quadrant:",
    "图纸:": "Paper:",
    "非比例伸缩 (NOT TO SCALE)": "Not-to-Scale Stretch (NTS)",
    "按真实比例出图（关闭 NTS）": "Draw to real scale (disables NTS)",
    "最短管段(mm):": "Min segment (mm):",
    "最长管段(mm):": "Max segment (mm):",
    "斜管倾斜(°):": "Skew angle (°):",
    "分段与焊缝": "Spool & Welds",
    "分段属性(如SPOOL-IDENTIFIER):": "Spool attribute (e.g. SPOOL-IDENTIFIER):",
    "检测现场调整焊": "Detect field-fit welds",
    "表格列宽（拖动分隔条调整，相邻列此消彼长）":
        "Table column widths (drag dividers; neighbors trade off)",
    "材料表": "BOM",
    "切管表": "Cut List",
    "描述": "Desc",
    "数量": "Qty",
    "长度": "Length",
    "数值参数必须是数字": "Numeric fields must be numbers",
    # ---- 生成轴测图 ----
    "PCF 清单仍在扫描，请稍候": "Still scanning the PCF list; please wait",
    "表格导出进行中，请等待完成": "Table export in progress; please wait",
    "以下管线的原始 PCF 文件已缺失，请先重新打开 PCF 文件夹：\n":
        "Source PCF files of the pipelines below are missing; "
        "reopen the PCF folder first:\n",
    "请先打开 PCF 文件夹并勾选管线": "Open a PCF folder and check pipelines first",
    "存在同名 PCF": "Duplicate PCF Names",
    "勾选清单中有同名图纸号，整批出图会被拒绝：\n\n{detail}\n\n"
    "请每组只保留一个勾选项（其余取消勾选），或先重命名/分目录处理。":
        "The checked list contains duplicate drawing numbers; the whole "
        "batch is rejected:\n\n{detail}\n\nKeep exactly one checked item "
        "per group (uncheck the rest), or rename/split folders first.",
    "已有渲染任务进行中，请等待完成": "A render task is running; please wait",
    "正在生成轴测图（来源: {folder}）...": "Generating ISO (from {folder})...",
    "正在取消：当前文件完成后停止…":
        "Cancelling: stops after the current file...",
    "已取消": "Cancelled",
    "轴测图完成": "ISO complete",
    "{head}: 成功 {n_pdf} 张, 失败 {n_failed} 个, 焊缝 {total_w} 个":
        "{head}: {n_pdf} OK, {n_failed} failed, {total_w} welds",
    ", 警告 {n} 条": ", {n} warnings",
    "批次已取消：已完成 {n_pdf} 张并保留输出。\n"
    "正在渲染的当前文件可能已完成；尚未处理的文件未生成。\n\n":
        "Batch cancelled: {n_pdf} drawings were kept.\nThe file being "
        "rendered may have finished; remaining files were not generated.\n\n",
    "已生成 {n_pdf} 张轴测图:\n": "Generated {n_pdf} ISO drawings:\n",
    "输出目录:\n{dir}": "Output folder:\n{dir}",
    "\n\n失败文件:\n": "\n\nFailed files:\n",
    "\n\n警告:\n": "\n\nWarnings:\n",
    "生成轴测图（部分失败）": "Generate ISO (partial failure)",
    "轴测图生成失败": "ISO generation failed",
    "生成轴测图失败": "Generate ISO Failed",
    # ---- 合并出图 ----
    "请先勾选至少两个 PCF 管线再合并出图":
        "Check at least two PCF pipelines before merging",
    "正在合并出图（{n} 张）...": "Merging drawings ({n})...",
    "合并出图完成: {pdf}, 焊缝 {n} 个":
        "Merged drawing done: {pdf}, {n} welds",
    "已生成合并轴测图:\n{pdf}\n\n管线 {n} 张, 焊缝 {w} 个, BOM {b} 行":
        "Merged ISO generated:\n{pdf}\n\n"
        "Pipelines: {n}, Welds: {w}, BOM rows: {b}",
    "合并预览": "Merged Preview",
    "是否在左侧查看合并总图？\n（需要再渲染一次，稍候）":
        "View the merged drawing on the left?\n(renders once more, please wait)",
    "合并出图失败": "Merge Drawings Failed",
    "正在生成合并预览…": "Generating merged preview...",
    "合并图（{n} 张）": "Merged ({n} files)",
    "合并预览失败：{err}": "Merged preview failed: {err}",
    # ---- 导出 Excel ----
    "错误": "Error",
    "缺少 openpyxl 库，请运行: pip install openpyxl":
        "Missing openpyxl; run: pip install openpyxl",
    "提示": "Notice",
    "请先打开 PCF 文件夹": "Open a PCF folder first",
    "渲染任务进行中，请等待完成": "A render task is running; please wait",
    "导出范围": "Export Scope",
    "只导出勾选的 {n} 条管线？\n\n「是」=仅勾选，「否」=全部 {t} 条，「取消」=返回":
        "Export only the {n} checked pipelines?\n\n"
        "Yes = checked only, No = all {t}, Cancel = back",
    "以下 PCF 已缺失，无法导出：\n":
        "These PCF files are missing and cannot be exported:\n",
    "导出到 Excel": "Export to Excel",
    "导出解析 {c}/{t}": "Parsing {c}/{t}",
    "导出完成：{path}": "Export done: {path}",
    "导出完成": "Export Complete",
    "已导出 {n} 条管线：\n{path}\n\n是否打开所在文件夹？":
        "Exported {n} pipelines:\n{path}\n\nOpen the containing folder?",
    "导出失败": "Export failed",
    # ---- 退出 / 异常 ----
    "退出": "Exit",
    "渲染/导出/扫描进行中，退出可能留下不完整的输出文件。\n确定退出？":
        "A render/export/scan is running; exiting may leave incomplete "
        "output files.\nQuit anyway?",
    "界面异常（已记录日志）": "UI Error (logged)",
    # ---- 图幅设置（原「图框设置」+「幅面设置」合并，设置按幅面分套） ----
    "图框": "Frame",
    "图幅设置": "Sheet Setup",
    "图幅设置...": "Sheet Setup...",
    "幅面与外部 DXF 图框": "Paper & External DXF Frame",
    "重置图框布局": "Reset Frame Layout",
    "显示开关": "Visibility",
    "显示材料表": "Show BOM table",
    "显示切管表": "Show cut list",
    "位置与大小（mm，相对图框左上角）":
        "Position & Size (mm, relative to frame top-left)",
    "调整对象:": "Adjust:",
    "材料表+切管表": "BOM + Cut List",
    "图面": "Drawing Area",
    "X:": "X:", "Y:": "Y:", "宽:": "W:", "高:": "H:",
    "BOM/切管分割线（距面板顶 mm，留空=自动）:":
        "BOM/cut divider (mm from panel top; blank = auto):",
    "恢复默认": "Restore Default",
    "标题栏字段": "Title-block Fields",
    "键": "Key",
    "值": "Value",
    "显示": "Show",
    "位置": "Position",
    "（自动）": "(auto)",
    "默认": "Default",
    "添加": "Add",
    "修改": "Edit",
    "删除": "Delete",
    "添加字段": "Add Field",
    "修改字段": "Edit Field",
    "值留空=自动取 PCF 同名字段或固定字段口径":
        "Blank value = auto from matching PCF field or built-in key",
    "切换显示": "Toggle Show",
    "清除位置": "Clear Position",
    "外部 DXF 图框": "External DXF Frame",
    "幅面 {}：已导入（{} 个实体）": "{} frame: imported ({} entities)",
    "幅面 {}：未导入（使用默认图框）":
        "{} frame: not imported (default border in use)",
    "（出图按幅面 {}）": "(drawing uses {} frame)",
    "导入 DXF...": "Import DXF...",
    "清除": "Clear",
    "选择 DXF 图框": "Select DXF Frame",
    "导入 DXF 图框": "Import DXF Frame",
    "解析失败：{}": "Parse failed: {}",
    "幅面": "Paper",
    "自定义幅面 (mm):": "Custom paper (mm):",
    "添加": "Add",
    "删除幅面": "Delete Paper",
    "宽高需在 {}–{} mm 之间": "Width/height must be within {}–{} mm",
    "该幅面正用于出图设置，请先在出图设置里换幅面":
        "This paper is used in Render Settings; switch the paper there first",
    "BOM/切管分割线": "BOM/cut divider",
    "距面板顶 mm，留空=自动:": "mm from panel top; blank = auto:",
    "分割线随幅面保存，预览拖动橙点可即时调整":
        "Divider saved per paper; drag the orange dot in the preview",
    "在预览中拖动调整": "Drag in Preview",
    "退出拖动调整": "Exit Drag Mode",
    "应用到预览": "Apply to Preview",
    "布局编辑渲染中…": "Rendering layout edit view...",
    "布局编辑渲染失败：{err}": "Layout edit render failed: {err}",
    "布局编辑：拖动块移动 · 拖手柄缩放 · 拖橙点调分割线 · 拖绿点移动标题栏字段 · 数值见设置弹窗":
        "Layout edit: drag blocks to move, handles to resize, orange dot "
        "for divider, green dots for title fields; values in settings dialog",
    "请先在预览中打开一条管线或合并总图，再进入布局编辑":
        "Open a pipeline or merged drawing in the preview before "
        "entering layout edit",
    "已有渲染任务进行中，请等待完成":
        "A render job is running; please wait for it to finish",
    "图幅设置已保存": "Sheet setup saved",
    "已恢复默认图框布局": "Default frame layout restored",
    "图框布局已是默认，无需重置":
        "Frame layout is already default; nothing to reset",
    "恢复默认图框布局？\n自定义的位置/大小/分割线将被清除":
        "Restore default frame layout?\nCustom position/size/divider "
        "will be cleared",
    "布局编辑：拖动虚线框调整，确定后保存":
        "Layout edit: drag the dashed boxes; changes save on OK",
    "布局编辑：拖动块移动 · 拖手柄缩放 · 拖橙点调分割线 · 数值见设置弹窗":
        "Drag box to move - drag handles to resize - drag orange dot "
        "for divider - see dialog for values",
    "布局编辑：拖动块移动 · 拖手柄缩放 · 拖橙点调分割线 · 拖绿字移动标题栏字段 · 数值见设置弹窗":
        "Layout edit: drag blocks to move, handles to resize, orange dot "
        "for divider, green text for title fields; values in settings dialog",
    " [系统图]": " [System Drawing]",
    "BOM标题": "BOM Title",
    "CUT标题": "CUT Title",
    "分割线:": "Divider:",
    "图框布局已是默认": "Frame layout already default",
    "图面区:": "Draw Region:",
    "面板位置:": "Panel Pos:",
    "字体大小:": "Font Size:",
    "字号": "Size",
    "字号(pt)": "Size (pt)",
    "宽 × 高 (mm):": "W × H (mm):",
    "幅面:": "Paper:",
    "显示开关:": "Show:",
    "表格列宽": "Table Columns",
    "面板与字体（按幅面）": "Panels & Fonts (per paper)",
    "自定义尺寸…": "Custom size…",
    "自定义幅面 (mm)": "Custom paper (mm)",
    "范围 {}–{} mm": "Range {}–{} mm",
    "编号值必须为整数": "Number must be an integer",
    "已生成合并轴测图:\n{pdf}\n\n管线 {n} 张, 焊缝 {w} 个, BOM {b} 行\n\n合并 PCF 已同步输出:\n{m}":
        "Merged isometric generated:\n{pdf}\n\nPipelines {n}, welds {w}, "
        "BOM rows {b}\n\nMerged PCF also written:\n{m}",
    "键名可下拉选常驻/默认键（可重复添加），或输入自定义键；值留空=自动取 PCF 同名字段或固定字段口径；字号留空=默认 8.0（每属性独立设置）":
        "Key dropdown lists stock/default keys (duplicates allowed) or "
        "type a custom one; blank value = auto from the PCF same-name "
        "field or fixed set; blank size = default 8.0 (per field)",
    "，跳过同名歧义管线 {n} 条": ", {n} ambiguous same-name pipelines skipped",
    "，跳过非整数编号 {n} 条": ", {n} non-integer numbers skipped",
}


def set_lang(lang):
    """Switch UI language; values other than zh/en are ignored."""
    global _lang
    if lang in ("zh", "en"):
        _lang = lang


def current_lang():
    """Return the active language code (zh/en)."""
    return _lang


def detect_lang():
    """Follow the Windows default UI language (primary code 9 = English)."""
    try:
        import ctypes
        lid = ctypes.windll.kernel32.GetUserDefaultUILanguage() & 0xFF
        return "en" if lid == 9 else "zh"
    except Exception:
        return "zh"


def tr(s):
    """Translate a zh source string; zh passes through, en falls back to it."""
    if _lang == "zh":
        return s
    return _EN.get(s, s)

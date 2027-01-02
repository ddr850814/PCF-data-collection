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
    "编码": "Encoding",
    "操作": "Actions",
    "打开PCF文件夹": "Open Folder",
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
    # ---- 扫描 / 打开文件夹 ----
    "正在扫描 PCF 文件...": "Scanning PCF files...",
    "扫描管线 {c}/{t}": "Scanning {c}/{t}",
    "文件夹中没有 .pcf 文件": "No .pcf files in the folder",
    "打开文件夹失败": "Failed to open folder",
    "打开PCF文件夹失败": "Open Folder Failed",
    "请等当前渲染/导出任务完成后再切换文件夹":
        "Wait for the current render/export task to finish before switching folders",
    "选择包含 PCF 文件的文件夹": "Select a folder containing PCF files",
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
    "材料表": "BOM",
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
    "显示材料表": "Show BOM table",
    "显示切管表": "Show cut list",
    "材料表+切管表": "BOM + Cut List",
    "图面": "Drawing Area",
    "X:": "X:", "Y:": "Y:", "宽:": "W:", "高:": "H:",
    "标题栏字段": "Title-block Fields",
    "键": "Key",
    "值": "Value",
    "显示": "Show",
    "位置": "Position",
    "（自动）": "(auto)",
    "默认": "Default",
    "修改": "Edit",
    "删除": "Delete",
    "添加字段": "Add Field",
    "修改字段": "Edit Field",
    "切换显示": "Toggle Show",
    "清除位置": "Clear Position",
    "幅面 {}：已导入（{} 个实体）": "{} frame: imported ({} entities)",
    "幅面 {}：未导入（使用默认图框）":
        "{} frame: not imported (default border in use)",
    "（出图按幅面 {}）": "(drawing uses {} frame)",
    "导入 DXF...": "Import DXF...",
    "清除": "Clear",
    "选择 DXF 图框": "Select DXF Frame",
    "导入 DXF 图框": "Import DXF Frame",
    "解析失败：{}": "Parse failed: {}",
    "添加": "Add",
    "删除幅面": "Delete Paper",
    "宽高需在 {}–{} mm 之间": "Width/height must be within {}–{} mm",
    "该幅面正用于出图设置，请先在出图设置里换幅面":
        "This paper is used in Render Settings; switch the paper there first",
    "在预览中拖动调整": "Drag in Preview",
    "退出拖动调整": "Exit Drag Mode",
    "应用到预览": "Apply to Preview",
    "布局编辑渲染中…": "Rendering layout edit view...",
    "布局编辑渲染失败：{err}": "Layout edit render failed: {err}",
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
    # ---- 建模数据层提示（editor.py） ----
    "{code} DN{b:g} 尺寸被覆盖：{d}": "{code} DN{b:g} dimension overridden: {d}",
    "已建等级 {s}": "Created spec {s}",
    # ---- 主菜单 ----
    "材料库...": "Component Library...",
    "等级管理...": "Spec Manager...",
    "管线建模...": "Pipeline Modeling...",
    "建模": "Modeling",
    "{n} / {t}": "{n} / {t}",
    "": "",
    # ---- 零件属性框 ----
    "零件属性 · #{n}": "Part Properties · #{n}",
    "类别": "Category",
    "料号": "Item Code",
    "压力等级": "Pressure Spec",
    "口径": "Bore",
    "SKEY": "SKEY",
    "尺寸参数": "Dimensions",
    "末端方向": "End Direction",
    "接自": "Attached To",
    "起点": "Start",
    "挂载": "Mounted On",
    "宿主管 #{n} · 距段起点 {p:g} mm":
        "Host pipe #{n} · {p:g} mm from segment start",
    "宿主管 #{n}，距段起点 {d:g} mm（可在「距段起点」精调）":
        "Host pipe #{n}, {d:g} mm from segment start "
        "(fine-tune under \"From segment start\")",
    "阀柄方向未定（轴向退化）": "Valve stem direction undefined (degenerate axis)",
    "#{n} 阀柄 → {d}（继续点击循环四方位）":
        "#{n} stem → {d} (keep clicking to cycle the four orientations)",
    "无出腿": "No legs",
    "角式（转向）": "Angle (turn)",
    "三通式（直通+支管）": "Tee (run + branch)",
    "出腿": "Legs",
    "出腿转角(°)": "Leg angle (°)",
    "新转角(°)": "New angle (°)",
    "新长度(mm)": "New length (mm)",
    "新阀柄(方向名,空=无)": "New stem (direction name, blank = none)",
    "新支管转角(°)": "New branch angle (°)",
    "该类别参数在元件库维护":
        "This category's parameters are maintained in the Component Library",
    "该类别参数在元件库维护；删除后重放":
        "This category's parameters live in the Component Library; "
        "delete and re-place",
    "替换参数": "Apply",
    "删除该件（含挂件级联）": "Delete item (cascades to mounted parts)",
    "删除该件": "Delete item",
    "关闭": "Close",
    "弯管 R={r:g} mm · 转角 {a:g}° · 下料 {l:g} mm":
        "Bent pipe R={r:g} mm · turn {a:g}° · cut length {l:g} mm",
    "弯管 {rt}R={r:g} mm · 弯曲角 {a:g}° · 下料 {l:g} mm":
        "Bent pipe {rt}R={r:g} mm · bend angle {a:g}° · cut {l:g} mm",
    "弯管弯曲角须在 0~180° 之间（不含 180°）":
        "Bend angle must be within 0~180° (180° excluded)",
    "闭环差 {dt:g}mm：补偿后超料号 {c} 最长管段 {m:g} mm，"
    "无法自动延长闭合":
        "Closure gap {dt:g}mm: after compensation item {c} would exceed "
        "max pipe length {m:g} mm, cannot auto-extend to close",
    "长度 {l:g} mm": "Length {l:g} mm",
    "弯径 {r:g} mm · 弯曲角 {b:g}° · 方位 {a:g}°":
        "Bend radius {r:g} mm · bend angle {b:g}° · heading {a:g}°",
    "C距 {c:g} · 支距 {m:g} · 支管转角 {a:g}°":
        "C {c:g} · M {m:g} · branch angle {a:g}°",
    "支距 {m:g} mm · 支管转角 {a:g}°": "M {m:g} mm · branch angle {a:g}°",
    "阀柄 {d}": "Stem {d}",
    "无阀柄（点预览阀门设方向）":
        "No stem (click the valve in preview to set direction)",
    "DN{a:g}×DN{b:g} · 长 {l:g} mm": "DN{a:g}×DN{b:g} · L {l:g} mm",
    "DN{a:g}×DN{b:g} · 长 {l:g} mm · 平侧{d}":
        "DN{a:g}×DN{b:g} · L {l:g} mm · flat side {d}",
    "占距 {t:g} mm": "Span {t:g} mm",
    "零件终点贴点": "Snap at part end",
    "腿3（支管口）贴点": "Snap at leg 3 (branch port)",
    # ---- 开放端点菜单 / 测距 ----
    "▶ 继续画管：{l}": "▶ Continue pipe: {l}",
    "◉ 挂管口…": "◉ Attach nozzle…",
    "⇥ 挂接图线…": "⇥ Attach tie-in…",
    "✕ 删除装饰（{k}）": "✕ Remove decoration ({k})",
    "📏 测距（以此端为起点）": "📏 Measure (start from this end)",
    "管口": "Nozzle",
    "接图线": "Tie-in",
    "挂管口": "Attach Nozzle",
    "挂接图线": "Attach Tie-in",
    "管口信息（如 N1$80 mm RFFE 150，$=显示换行）：":
        "Nozzle info (e.g. N1$80 mm RFFE 150, $ = line break):",
    "接图引用（如 图号$对侧管线号，$=显示换行）：":
        "Tie-in ref (e.g. drawing no.$other line, $ = line break):",
    "接图线需要填引用信息": "Tie-in needs the reference info",
    "管线起点": "Pipeline start",
    "测距：从「{l}」出发——再点另一个端点出差值，同端再点取消":
        "Measure: from \"{l}\" — click another end for the deltas; "
        "click the same end to cancel",
    "测距已取消": "Measurement cancelled",
    "端点测距": "End-Point Measure",
    "测距 {a} → {b}：ΔX {x:g} ΔY {y:g} ΔZ {z:g}｜距离 {dt:g} mm":
        "Measure {a} → {b}: ΔX {x:g} ΔY {y:g} ΔZ {z:g} | dist {dt:g} mm",
    "从「{a}」到「{b}」\nΔX（东）= {x:g}\nΔY（北）= {y:g}\nΔZ（上）= {z:g}\n空间直线距离 = {dt:g} mm":
        "From \"{a}\" to \"{b}\"\nΔX (east) = {x:g}\nΔY (north) = {y:g}\n"
        "ΔZ (up) = {z:g}\nStraight-line distance = {dt:g} mm",
    # ---- 规格组 / 施工标记（2026-12-29 对齐语料属性行） ----
    "规格组（写入管线与每件）": "Spec Group (header + every item)",
    "保温规格": "Insulation spec",
    "油漆规格": "Painting spec",
    "伴热规格": "Tracing spec",
    "特殊规格": "Misc spec 3",
    "保温层": "Insulation",
    "空值不写行 · 保温层 ON 出 INSULATION ON":
        "Empty = omit line · ON emits INSULATION ON",
    # ---- 规格组动态化 / 零件级保温与本件规格 / 候选列表（2026-12-29） ----
    "规格组（管线默认，写入管线头与每件）":
        "Spec group (pipeline default, header + every item)",
    "空值不写行 · 保温 ON 随保温规格自动带出":
        "Empty = omit line · INSULATION ON follows a non-empty "
        "insulation spec",
    # ---- 规格组动态化 / 本件规格 / 候选列表（2026-12-29/30） ----
    "规格组（管线默认，写入管线头与每件）":
        "Spec group (pipeline default, header + every item)",
    "本件规格（空=与管线默认一致）":
        "This item's specs (empty = same as pipeline default)",
    "建模规格候选": "Modeling spec candidates",
    "保温规格可选(逗号分隔):": "Insulation spec options (comma-separated):",
    "油漆规格可选(逗号分隔):": "Painting spec options (comma-separated):",
    "伴热规格可选(逗号分隔):": "Tracing spec options (comma-separated):",
    "供管线建模的规格组/零件覆盖下拉选择；空值=不可选":
        "Feeds the dropdowns of spec group / per-part overrides in "
        "pipeline modeling; empty = no dropdown",
    "规格候选": "Spec candidates",
    "规格候选...": "Spec candidates...",
    "PIPING-SPEC 候选=当前等级库等级名，无需配置":
        "PIPING-SPEC options = spec names of the current spec library; "
        "no configuration needed",
    "柄转方向": "Handwheel swing",
    "主方向=阀柄方向；此处=手柄自转偏转，可填 N 45 E 等角度语法":
        "Main dir = valve handle; this = handwheel swing, accepts "
        "angle syntax like N 45 E",
    "空=不写行": "Empty = omit line",
    "施工标记": "Erection flag",
    "现场件": "Erected item",
    "预制件": "Prefabricated item",
    "流向码": "Flow code",
    "注释": "Note",
    "注释随零件写入 MESSAGE，预览不显示":
        "Note is written as MESSAGE with the part; hidden in preview",
    "位置(mm)": "Offset (mm)",
    "管架符号": "Support SKEY",
    "料号": "Item code",
    "描述": "Description",
    "支撑方向": "Support dir",
    "重量": "Weight",
    "补板圈": "Reinforcement pad",
    "✕ 删除": "✕ Delete",
    "添加支撑点": "Add support point",
    "删除支撑点": "Delete support point",
    "支撑点已删除": "Support point deleted",
    "位置/重量需为数字": "Offset / weight must be numbers",
    "支管台：预览点直管弹菜单挂；活动端在直管上时面板放置直接挂该管":
        "Olet: click a pipe in preview for the menu; panel place uses "
        "the pipe at the active end",
    "挂支管台：#{n} {c} L={l:g}":
        "Mount olet on #{n} {c} L={l:g}",
    "（选料列表无支管台——先选等级/管径）":
        "(no olet in pick list — choose spec/bore first)",
    "距段起点(mm)（0~{s:g}）":
        "Offset from segment start (mm) (0~{s:g})",
    "面板放置支管台只作用于活动端处的直管——请在预览里点直管（弹菜单挂支管台）":
        "Panel placement mounts only the pipe at the active end — "
        "click a pipe in the preview instead",
    "支撑点已添加：零件 #{n} 距段起点 {d:g} mm":
        "Support added: part #{n} at {d:g} mm from segment start",
    "检测到未完成的建模进度（{n} 件）。\n恢复继续？":
        "Unfinished modeling session found ({n} parts).\nResume?",
    "已恢复建模进度：{n} 件": "Resumed modeling session: {n} parts",
    "存档无法读取，已放弃恢复":
        "Autosave is unreadable; resume skipped",
    "柄转角(°)": "Handle turn (°)",
    "手柄绕阀杆自转角，空=默认顺管（程序按角度算 DIRECTION 写法）":
        "Handle rotation about the stem; empty = default along pipe "
        "(DIRECTION text derived from the angle)",
    "■ 封死端（纯声明）": "■ Close end (declaration only)",
    "封死端": "Closed end",
    "接图点带边界焊？": "Add boundary weld at the continuation point?",
    "支管倾角(°)": "Branch tilt (°)",
    "出腿长(mm)": "Outlet leg (mm)",
    "倾角 0=垂直支管；出腿 0=对称（立管焊接三通用）":
        "Tilt 0 = perpendicular branch; leg 0 = symmetric "
        "(for welded riser tees)",
    "弯曲角(°)": "Bend angle (°)",
    "空=90° 直角弯（BEND 的 ANGLE 行）":
        "Empty = 90° right bend (BEND ANGLE line)",
    "导入": "Import",
    "等级库 {s} 已绑定元件库「{b}」，本次导入的「{c}」零件不会进入该等级库":
        "Spec library {s} is bound to component library \"{b}\"; parts "
        "imported into \"{c}\" will not enter that spec library",
    "保存标记": "Save Flags",
    # ---- 元件库弹窗 ----
    "元件库": "Component Library",
    "元件库：": "Component library: ",
    "公制 DN(mm)": "Metric DN (mm)",
    "英制(英寸)": "Imperial (inch)",
    "公制 DN": "Metric DN",
    "英制英寸": "Imperial inch",
    "新建库...": "New Library...",
    "删除库": "Delete Library",
    "新建元件库": "New Component Library",
    "库名称": "Library name",
    "管径单位": "Bore unit",
    '单位建库后锁定：同数值 50 公制=DN50mm、英制=50"':
        'Unit is locked at creation: 50 means DN50 mm in metric, '
        '50" in imperial',
    "至少保留一个元件库": "At least one component library must remain",
    "删除元件库 {n}（含全部尺寸）？等级库中引用该库的引用行将失效。":
        "Delete component library {n} (all dimensions included)? "
        "Spec references to this library will become invalid.",
    "（全部类型）": "(All types)",
    "（未分配）": "(Unassigned)",
    "（全部）": "(All)",
    "（UNITS-BORE {u}）": "(UNITS-BORE {u})",
    "选择要导入材料的 PCF 文件": "Select PCF files to import materials from",
    "PCF 文件": "PCF files",
    "导入处理 {n} 条，库内共 {t} 条":
        "Imported {n} rows; {t} rows now in the library",
    "（按 PIPING-SPEC 自动建等级写入等级库 {s}）":
        "(specs auto-created by PIPING-SPEC written to spec library {s})",
    "\n\n单位不符已跳过 {n} 个文件（元件库为{unit}，文件管径单位不同）：\n":
        "\n\n{n} files skipped for unit mismatch (library is {unit}; "
        "file bore unit differs):\n",
    "\n…共 {n} 个": "\n… {n} in total",
    "\n…共 {n} 条尺寸覆盖": "\n… {n} dimension overrides in total",
    "（{fail} 个文件解析失败）": "({fail} files failed to parse)",
    "导入完成：\n": "Import done:\n",
    "新增压力等级": "New Pressure Spec",
    "等级名称（如 CL150 / PN16）": "Spec name (e.g. CL150 / PN16)",
    "主径": "Bore",
    "副径": "Bore 2",
    "占距": "Span",
    "弯径": "Bend R",
    "支距M": "Branch M",
    "落差": "Drop",
    "重量kg": "Wt kg",
    "主口径(DN/英寸)": "Bore (DN/inch)",
    "副口径(DN/英寸)": "Bore 2 (DN/inch)",
    "压力等级(CL150/PN16…)": "Pressure spec (CL150/PN16...)",
    "占距(mm)": "Span (mm)",
    "弯径(mm,0=1.5×NPS)": "Bend radius (mm, 0 = 1.5×NPS)",
    "弯头角度(度,空=90)": "Elbow angle (deg, blank = 90)",
    "三通C距(mm,0=1×NPS)": "Tee C (mm, 0 = 1×NPS)",
    "支管距M(mm,0=1×NPS支)": "Branch M (mm, 0 = 1×NPS branch)",
    "偏心落差(mm)": "Eccentric drop (mm)",
    "重量(kg)": "Weight (kg)",
    "螺栓孔数量(一组)": "Bolt holes (one set)",
    "法兰盘厚度(mm,算螺栓)": "Flange thickness (mm, for bolts)",
    "螺栓孔孔径(mm)": "Bolt hole dia (mm)",
    "根部端面(BW/SW,管-法兰焊)": "Root end conn (BW/SW, pipe-flange weld)",
    "新增元件尺寸": "Add Component Size",
    "编辑元件尺寸": "Edit Component Size",
    "SKEY/描述/端面在等级库的引用行配置":
        "SKEY/description/end conn are configured on the spec reference row",
    "尺寸（该类别专属，口径取自管径表）":
        "Dimensions (category-specific; bore must come from the bore table)",
    "口径必须是大于 0 的数字": "Bore must be a number greater than 0",
    "请先选中一条元件": "Select a component first",
    "删除 {c} {code} DN{b:g}？": "Delete {c} {code} DN{b:g}?",
    "删除选中的 {n} 条管径行？": "Delete the {n} selected bore rows?",
    "删除整个型号 {c} {code}（含全部管径行）？":
        "Delete the entire type {c} {code} (all bore rows included)?",
    "管径表": "Bore Table",
    "管径表...": "Bore Table...",
    "添加管径": "Add Bore",
    "口径值（mm）：": "Bore value (mm):",
    "口径值（英寸）：": "Bore value (inch):",
    "必须是数字": "Must be a number",
    "添加...": "Add...",
    "新增...": "Add...",
    "编辑...": "Edit...",
    "圆整值": "Rounding",
    "存圆整": "Save Rounding",
    "新建表...": "New Table...",
    "删除表": "Delete Table",
    "删除选中": "Delete Selected",
    "新建螺栓表": "New Bolt Table",
    "螺栓表名称（等级管理里按此名引用）：":
        "Bolt table name (referenced by this name in Spec Manager):",
    "表名已存在": "Table name already exists",
    "删除螺栓表": "Delete Bolt Table",
    "螺栓表...": "Bolt Tables...",
    "螺栓表": "Bolt Table",
    "删除螺栓表 {n}（仅删表档案，行须先清空）？":
        "Delete bolt table {n} (removes the table only; clear its rows first)?",
    "孔径(mm)": "Hole dia (mm)",
    "螺栓料号": "Bolt item code",
    "螺母长度(mm)": "Nut length (mm)",
    "外露长度(mm)": "Protrusion (mm)",
    "孔径": "Hole",
    "螺母长": "Nut",
    "外露": "Protr.",
    "（写出 PCF 时自动拼长度尾巴）":
        "(bolt length tail appended automatically on PCF write)",
    "端口对接表": "Port Mating Table",
    "端口对接表...": "Port Mating Table...",
    "端口 A": "Port A",
    "端口 B": "Port B",
    "端口": "Port",
    "对接": "Mate",
    "从 PCF 导入...": "Import from PCF...",
    "删除管径行": "Delete Bore Row",
    "删除型号": "Delete Type",
    "类型": "Type",
    "元件": "Component",
    # ---- 等级管理弹窗 ----
    "等级管理": "Spec Manager",
    "等级库": "Spec Library",
    "新建等级库...": "New Spec Library...",
    "新建等级库": "New Spec Library",
    "（导入自动建等级写入此库）": "(specs auto-created on import are written here)",
    "（新引用默认元件库）": "(default component library for new references)",
    "等级": "Spec",
    "等级库名称：": "Spec library name:",
    "删除等级库": "Delete Spec Library",
    "至少保留一个等级库": "At least one spec library must remain",
    "删除等级库 {n}（含全部等级与引用）？":
        "Delete spec library {n} (all specs and references included)?",
    "（全部等级）": "(All specs)",
    "口径范围": "Bore Range",
    "端面": "End Conn",
    "参照等级": "Ref. Spec",
    "螺栓表引用（按管径范围圈定可用螺栓）":
        "Bolt table refs (bolts limited by bore range)",
    "添加螺栓表引用": "Add Bolt Table Ref",
    "编辑螺栓表引用": "Edit Bolt Table Ref",
    "口径范围下限 DN": "Bore range min DN",
    "口径范围上限 DN": "Bore range max DN",
    "范围必须是数字": "Range must be numeric",
    "该螺栓表已在本等级中": "This bolt table is already in this spec",
    "请先新建等级": "Create a spec first",
    "添加螺栓表": "Add Bolt Table",
    "编辑范围": "Edit Range",
    "新建等级": "New Spec",
    "新建等级...": "New Spec...",
    "等级名称（即 PCF 的 PIPING-SPEC）：": "Spec name (the PCF PIPING-SPEC):",
    "等级已存在": "Spec already exists",
    "删除等级 {n}？（元件库不受影响）":
        "Delete spec {n}? (component library unaffected)",
    "删除等级": "Delete Spec",
    "添加引用": "Add Ref",
    "编辑引用": "Edit Ref",
    "添加引用...": "Add Ref...",
    "编辑引用...": "Edit Ref...",
    "移除引用": "Remove Ref",
    "端口类型（BW/FL/SW…）": "End conn (BW/FL/SW...)",
    "SKEY（空=类别缺省）": "SKEY (blank = category default)",
    "零件描述": "Description",
    "参照法兰等级（FL/WA 端面）": "Ref. flange spec (FL/WA ends)",
    "请选择元件": "Select a component",
    "请选择元件类型": "Select a component type",
    "该元件已在本等级中": "This component is already in this spec",
    "该类别该等级在本等级已有声明":
        "This type/rating is already declared in this spec",
    "元件库为空：请先在元件库导入或新建":
        "Component library is empty: import into or create one first",
    # ---- 管线建模面板 ----
    "管线建模": "Pipeline Modeling",
    "建图面板": "Modeling Panel",
    "建图设置": "Modeling Setup",
    "请先放置元件": "Place a component first",
    "重新生成螺栓": "Regenerate Bolts",
    "（等级库/螺栓表修改后，重刷全部法兰螺栓）":
        "(refresh all flange bolts after spec/bolt table changes)",
    "切换元件库": "Switch Component Library",
    "元件库单位不同（{a} → {b}）：切换将清空当前已放置的零件，继续？":
        "Component library unit differs ({a} → {b}): switching clears all "
        "placed parts. Continue?",
    "管线": "Pipeline",
    "（选已有等级联动选料；输入新名=自由 PIPING-SPEC）":
        "(pick an existing spec to drive selection; type a new name = "
        "free-form PIPING-SPEC)",
    "起点与首段方向": "Start & First Segment Direction",
    "方向=向量比值（支持斜向）": "Direction = vector ratios (oblique allowed)",
    "选料（等级 → 管径 → 零件）": "Selection (spec → bore → part)",
    "管径": "Bore",
    "全部": "All",
    "小端": "Small End",
    "放置": "Place",
    "放置到": "Place At",
    "零件终点": "Part End",
    "零件起点": "Part Start",
    "腿1(入口)": "Leg 1 (inlet)",
    "腿2(末端)": "Leg 2 (outlet)",
    "腿3(支管口)": "Leg 3 (branch)",
    "参考端": "Ref. End",
    "直管长度(mm)": "Pipe length (mm)",
    "转角(°)": "Turn angle (°)",
    "弯管半径(mm,空=直管)": "Bend radius (mm, blank = straight pipe)",
    "弯管倍率(D,空=直管)": "Bend ratio (D, blank = straight pipe)",
    "弯管倍率必须是数字": "Bend ratio must be numeric",
    "弯管倍率必须是不小于 0 的数字":
        "Bend ratio must be a number ≥ 0",
    "管径表未录 DN{b:g} 实际外径：弯管倍率换算 R=倍率×外径，"
    "请先到元件库管径表补录":
        "OD not recorded for DN{b:g} in bore table: bend R = ratio × OD, "
        "record the OD first in the component library bore table",
    "弯管 {t}（转角=绕轴弯曲角，右手定则）":
        "Bend {t} (turn = bend angle about the axis, right-hand rule)",
    "外径(mm,0=未录)": "OD mm (0 = not set)",
    "改外径...": "Set OD...",
    "改外径": "Set OD",
    "DN{b:g} 实际外径（mm，0/空=未录）：":
        "DN{b:g} outside diameter (mm, 0/blank = not set): ",
    "外径必须是数字": "OD must be numeric",
    "距段起点(mm)": "From segment start (mm)",
    "开放端口：在预览里点橙色 ○ 标记（继续画管／挂管口／接图线）":
        "Open ends: click the orange ○ marks in preview "
        "(continue pipe / nozzle / tie-in)",
    "宿主管 #{n} {code} L={l:g}（预览点击换）":
        "Host pipe #{n} {code} L={l:g} (click another in preview)",
    "宿主管：预览点击直管段选": "Host pipe: click a straight segment in preview",
    "起点 N/E/EL 必须是数字": "Start N/E/EL must be numbers",
    "首段方向 ΔN/ΔE/ΔEL 必须是数字":
        "First segment ΔN/ΔE/ΔEL must be numbers",
    "放置所选零件": "Place Selected Part",
    "删除链尾": "Delete Chain Tail",
    "｜左键零件看属性（阀门=循环阀柄），右键看属性":
        " | left-click a part for properties (valve = cycle stem); "
        "right-click for properties",
    "生成 PCF...": "Generate PCF...",
    "建模预览失败：{err}": "Modeling preview failed: {err}",
    "空管线：选料后点「放置所选零件」开始，放置端点即管线起点":
        "Empty pipeline: select a part and click \"Place Selected Part\"; "
        "the placement end is the pipeline start",
    "共 {n} 件｜开放端点 {m} 个｜弯头转角=绕进方向轴旋转（右手定则，任意角度）":
        "{n} parts | {m} open ends | elbow turn angle = rotation about the "
        "incoming axis (right-hand rule, any angle)",
    # ---- 建模提示（转角框/放置校验） ----
    "｜": " | ",
    "弯头 R={r:g}mm · 弯曲角 {b:g}°（材料库）；出腿方位=转角，绕进方向轴旋转，右手定则":
        "Elbow R={r:g}mm · bend angle {b:g}° (library); outlet heading = "
        "turn angle, rotated about the incoming axis, right-hand rule",
    "三通支管=绕主管轴旋转": "Tee branch = rotated about the run axis",
    "支管台支管=绕管轴旋转｜宿主=预览点击直管段（点击位置=挂点距离）":
        "Olet branch = rotated about the pipe axis | host = click a straight "
        "segment in preview (click position = tie-in distance)",
    "支管台/管台支管=绕管轴旋转｜宿主=预览点击直管段（点击位置=挂点距离）":
        "Olet/stub branch = rotated about the pipe axis | host = click a "
        "straight segment in preview (click position = tie-in distance)",
    "三通仪表支管=绕主管轴旋转":
        "3-way instrument branch = rotated about the run axis",
    "TAP 引管：方向=弹窗向量已设——选件点「放置」（端面配对走端口对接表）":
        "Tap branch: direction set via dialog vector — select a part and "
        "click Place (end faces checked against the port-mating table)",
    "TAP 首件支管台：根部贴 TAP 点，支口=弹窗向量——点「放置所选零件」":
        "Olet as first tap item: root at the tie-in point, stub along the "
        "dialog vector — click Place selected",
    "TAP 端面 {t} 不能与 {c} 的端面 {f} 对接：请改 TAP 端面码或到端口对接表加该组合":
        "TAP end {t} cannot mate with {c} end {f}: change the TAP end code "
        "or add the pair to the port-mating table",
    "已取消 TAP": "TAP cancelled",
    "根部": "root",
    "距段起点 {d:g} mm": "{d:g}mm from segment start",
    "TAP 引出参数": "TAP branch parameters",
    "挂点距离(mm)": "Tie-in distance (mm)",
    "挂点偏移(mm)": "Tie-in offset (mm)",
    "端面码": "End code",
    "空": "(none)",
    "方向(向量)": "Direction (vector)",
    "挂点距离/偏移/方向需为数字":
        "Tie-in distance / offset / direction must be numbers",
    "件中点": "part midpoint",
    "零件 #{n} {c}": "Part #{n} {c}",
    "方向向量不能全为 0": "Direction vector cannot be all zeros",
    "挂点距离不能为负": "Tie-in distance cannot be negative",
    "TAP 已就绪：#{n} {w}（端面 {c}，方向 ΔN={dn:g} ΔE={de:g} ΔEL={dl:g}）——选件点「放置」；再点其他位置可改挂点":
        "TAP armed: #{n} {w} (end {c}, direction ΔN={dn:g} ΔE={de:g} "
        "ΔEL={dl:g}) — select a part and click Place; pick another "
        "point to change the tie-in",
    "直管 #{n} {c} L={l:g}": "PIPE #{n} {c} L={l:g}",
    "挂支管台": "Mount branch olet",
    "加支撑点": "Add support",
    "放 TAP": "Start TAP",
    "取消 TAP": "Cancel TAP",
    "属性": "Properties",
    "支管台 #{n} {c}（DN{b:g}）": "Branch olet #{n} {c} (DN{b:g})",
    "根部放 TAP": "Start TAP from root",
    "支管台在预览里挂：点直管段弹菜单选「挂支管台」":
        "Branch olets are mounted in the preview: click a straight "
        "segment and choose Mount branch olet",
    "删除选中的 {n} 条引用？": "Delete {n} selected reference(s)?",
    "删除选中的 {n} 条螺栓表引用？":
        "Delete {n} selected bolt-table reference(s)?",
    "删除元件库 {n}（含全部尺寸）？绑定该库的等级库展开为空，需在等级管理里改绑。":
        "Delete component library {n} (all sizes)? Spec libraries bound "
        "to it will expand to empty — rebind them in Spec Manager.",
    "删除元件库 {n}（含全部尺寸）？绑定该库的等级库将无法取料——重建同名元件库即恢复。":
        "Delete component library {n} (all sizes)? Spec libraries bound "
        "to it will lose their source — recreate a library with the "
        "same name to restore.",
    "取自元件库": "From component library",
    "（导入时自动绑定，不可改）": "(bound automatically at import; not "
        "editable)",
    "绑定元件库": "Bound component library",
    "（等级库唯一绑定——改绑后全部引用随之）":
        "(sole binding — rebinding redirects every reference)",
    "改绑元件库": "Rebind component library",
    "改绑到「{n}」？本等级库的全部引用行将随之只解析该库":
        "Rebind to '{n}'? All references in this spec library will "
        "resolve against that library only",
    "绑定元件库「{n}」不存在——请先改绑":
        "Bound component library '{n}' does not exist — rebind first",
    "支口端面(空=同主端)": "Branch-end face (blank = same as run end)",
    "最长管段(mm,0=不限)": "Max pipe length (mm, 0 = no limit)",
    "长度超上限：料号 {c} 最长管段 {m:g} mm":
        "Length over limit: item {c} max pipe length {m:g} mm",
    "柄转方向=手柄/指针自转偏转（可填 N 45 E 等角度语法）":
        "Direction = handle/pointer twist offset "
        "(angle syntax like N 45 E is accepted)",
    "挂点距离": "Tie-in distance",
    "支距 M={m:g}mm；": "Branch M={m:g}mm; ",
    "偏心落差 {e:g}mm｜平侧朝向=转角：0° 朝下、180° 朝上":
        "Eccentric drop {e:g}mm | flat side = turn angle: 0° down, 180° up",
    "弯管 R={r:g}mm（转角=绕轴弯曲角，右手定则）":
        "Bent pipe R={r:g}mm (turn = bend angle about the axis, "
        "right-hand rule)",
    "角式阀 VA：链在阀处转向（几何同弯头）":
        "Angle valve VA: the chain turns at the valve "
        "(same geometry as an elbow)",
    "角式仪表 CA：链在件处转向（几何同弯头）":
        "Angle instrument CA: the chain turns at the instrument "
        "(same geometry as an elbow)",
    "方向 {d}｜阀柄：点预览阀门循环四方位，右键看属性":
        "Direction {d} | stem: click the valve in preview to cycle the four "
        "orientations; right-click for properties",
    "方向 {d}（顺延放置端点）": "Direction {d} (continues from the placement end)",
    "贴点口径 DN{a:g} 与目标端 DN{b:g} 不同":
        "Snap bore DN{a:g} differs from target end DN{b:g}",
    "端面 {a} 与目标端面 {b} 不允许直接对接（可在元件库端口对接表添加）":
        "End conns {a} × {b} cannot mate directly (add the pair in the "
        "component library's port mating table)",
    "端口不匹配，已自动改用零件{side}贴点":
        "End mismatch; automatically switched to snap at part {side}",
    "端口不匹配": "End Mismatch",
    "转角必须是 -360~360 的度数":
        "Turn angle must be between -360 and 360 degrees",
    "转角范围 -360~360": "Turn angle range -360 to 360",
    "直管长度必须是大于 0 的数字": "Pipe length must be a number greater than 0",
    "直管长度必须大于 0": "Pipe length must be greater than 0",
    "弯管转角必须是非零度数": "Bend turn angle must be non-zero",
    "弯管转角范围 -360~360 非零": "Bend turn angle: -360 to 360, non-zero",
    "支管转角范围 -360~360": "Branch angle range -360 to 360",
    "参数必须是数字": "Parameter must be numeric",
    "阀柄方向必须是 UP/DOWN/NORTH/SOUTH/EAST/WEST":
        "Stem direction must be UP/DOWN/NORTH/SOUTH/EAST/WEST",
    # ---- 闭环 / 放置流程 ----
    "闭环检测": "Loop Closure",
    "闭环差 {dt:g}mm：新件不是可延长的直管（弯管/腿长为固定尺寸），无法自动延长闭合":
        "Loop gap {dt:g}mm: the new part is not an extendable straight pipe "
        "(bent pipe/leg lengths are fixed); cannot auto-extend to close",
    "新件越过开放端 {lab} {dt:g}mm，但两端朝向不共线（对头/拐角），只延长无法闭合——请改短新件长度后重放":
        "New part overshoots open end {lab} by {dt:g}mm but the two ends are "
        "not collinear (head-on/corner); extending alone cannot close — "
        "shorten the new part and place it again",
    "弯管": "bent pipe",
    "闭环差 {dt:g}mm：对侧开放端紧贴{cat}（长度不可延长），请在其后加直管再闭合":
        "Loop gap {dt:g}mm: the opposite open end sits against a {cat} "
        "(length not extendable); add a straight pipe after it, then close",
    "闭环：两端已对接（补偿 {dt:g}mm）":
        "Loop closed: ends joined ({dt:g}mm compensated)",
    "闭环：两端已对接": "Loop closed: ends joined",
    "请先在选料区选择零件": "Select a part in the selection area first",
    "请先修正链错误": "Fix the chain error first",
    "多段直管：请在预览中点击要挂的直管段（点击位置=挂点距离）":
        "Multiple straight segments: click the one to mount on in preview "
        "(click position = tie-in distance)",
    "请先放置主管直管段（支管台需挂在直管上）":
        "Place a run straight pipe first (olets mount on straight pipe)",
    "请选择放置端点": "Select a placement end first",
    "清空全部已放置元件？": "Clear all placed components?",
    "闭环对拍失败：组件数不一致":
        "Loop-closure cross-check failed: component count mismatch",
    "生成 PCF 失败": "Generate PCF Failed",
    "已生成：\n{p}\n\n立即在主窗口预览？":
        "Generated:\n{p}\n\nPreview in the main window now?",
    "弯曲角必须在 0~180° 之间（不含 180°）":
        "Bend angle must be between 0 and 180° (180° excluded)",
    "弯管半径必须是数字": "Bend radius must be numeric",
    "弯管半径必须是不小于 0 的数字":
        "Bend radius must be a number ≥ 0",
    "范围必须是不小于 0 的数字": "Range must be a number ≥ 0",
    "口径范围下限不能大于上限":
        "Bore range min cannot be greater than max",
    "口径范围下限": "Bore range min",
    "口径范围上限": "Bore range max",
    # ---- 等级支管表 ----
    "支管表...": "Branch Table...",
    "支管表": "Branch Table",
    "支\\主": "B\\R",
    "列=主管径，行=支管径；双击格内输入（O=支管台,S=短节,T=三通，逗号分"
    "隔，空=不允许），回车确认 Esc 取消；右键选格，Shift+右键范围选（选"
    "中后双击=输入应用到全部所选）；Ctrl+C/V 复制粘贴":
        "Columns = run bore, rows = branch bore; double-click to edit in "
        "the cell (O=olet, S=stub, T=tee, comma separated, empty = not "
        "allowed), Enter to confirm, Esc to cancel; right-click to "
        "select, Shift+right-click for range (with cells selected, "
        "double-click = input applied to all selected); Ctrl+C/V to "
        "copy/paste",
    "支管台": "Olet",
    "支管短节": "Stub-in",
    "三通": "Tee",
    "主管径 {r} × 支管径 {b}": "Run {r} × Branch {b}",
    "允许的支管类型（全部取消=不允许开支管）：":
        "Allowed branch types (none = branch not allowed):",
    "批量修改": "Batch Edit",
    "批量修改 ({n})": "Batch Edit ({n})",
    "批量修改 {n} 格": "Batch Edit {n} Cells",
    "批量修改 {n} 格 · 值取自 {r}×{b}":
        "Batch Edit {n} Cells · value from {r}×{b}",
    "应用到所选 {n} 格（全部取消=所选格子都不允许开支管）：":
        "Apply to {n} selected cells (none = branch not allowed "
        "in all of them):",
    "先 右键选格子（Shift+右键范围选），再批量修改":
        "Right-click cells first (Shift+right-click for range), "
        "then batch edit",
    "清除选择": "Clear Selection",
    "可选口径...": "Allowed Bores...",
    "可选口径": "Allowed Bores",
    "可选口径 · {n}": "Allowed Bores · {n}",
    "勾选=该等级可用口径（选料与支管表共用）；全部取消=不限（用引用范围全集）：":
        "Tick = bores allowed in this spec (shared by material picking "
        "and the branch table); none = unlimited (all bores from the "
        "reference ranges):",
    "清空本表": "Clear Table",
    "清空该等级整张支管表？（全部组合不允许开支管）":
        "Clear the whole branch table of this spec? "
        "(No branch allowed anywhere)",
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

# 表格列宽可调：材料表/切管表 分区式拖拽分配控件

## Context

PDF 里的材料表（BOM）与切管表（CUT LIST）列宽目前硬编码（`_draw_bom_panel` 中 `x+1.5 / x+9 / x+w-22 / x+w-9` 四个锚点，render.py:7759-7762），描述列过窄时料号+描述被截断，过宽时右侧留白。用户希望在出图设置里自定义每列宽度，约束总和不超过面板总宽，控件形态参照「硬盘分区容量调整」（拖拽分隔条、相邻列此消彼长）。

## 方案要点

- **存储用列宽比例**（每列占比、和恒 = 1.0，None = 默认布局）——面板宽随纸张变化（tabloid≈103mm / a3 / a1 合并图），比例制天然满足「总和不超过总宽」且跨纸型稳定；UI 上显示按当前纸型的等效 mm 值。
- **两表独立配置**：材料表 4 列（PC/DESCRIPTION/NPS/QTY）、切管表 3 列（CUT/NPS/LENGTH，现状复用 BOM 锚点，改为独立锚点组）。
- **控件为 Canvas 自绘分区条**（项目已有 Canvas+bind `<B1-Motion>` 成熟用法，pcf_app.py:219-227）：拖拽列间分隔条改比例，每列设最小宽度（等效 4mm）防拖死；Panedwindow 只能整栏分割不适用。

## 修改文件

### 1. pcf/render.py（渲染层）

- `RenderOptions` 加两个字段：
  - `bom_col_ratios: list[float] | None = None`
  - `cut_col_ratios: list[float] | None = None`
- `_draw_bom_panel`（L7737）签名加 `bom_ratios=None, cut_ratios=None`：
  - 给定时锚点按累加比例换算：`anchors[i] = x + cumsum(ratios)[i] * w`，文本内边距固定 0.8mm（原 1.5/9mm 边距被比例吸收）；`col_qty` 由第 4 分割点即 `x+w` 修正为右对齐语义（QTY 列锚点仍取分割线右侧文本）
  - None 时保持现值（默认布局，零行为变化）
  - 切管表分支（L7804-7806）改用 cut 锚点组（默认值反推自现锚点 `x / x+9 / x+w-22` 归一化），两表解耦
  - `max_desc_chars` 公式（L7776）自适应列宽，无需改
- 调用点穿参：找到 `_draw_bom_panel(` 的调用处（约 L2366-2370 主图页面板与材料表续页），把 `options.bom_col_ratios / cut_col_ratios` 传入；`render_scene` / `render_pdf` / 分页续页路径同步透传

### 2. pcf_app.py（GUI）

- `render_settings` 默认值（L284-288）加 `"bom_ratios": None`、`"cut_ratios": None`；settings.json 白名单+类型校验（L289-314）加两项（list[float]、长度 4/3、非法回退 None）
- 设置对话框 `_open_render_settings`（L1379）加「表格列宽」Labelframe：
  - 嵌入函数 `_ratio_bar(parent, labels, ratios)` 画一条分区条：Canvas ~300×36px，交替底色列块 + 列名文字 + 等效 mm 值；列间分隔条 6px，`<Enter/Leave>` 改 cursor 为 `sb_h_double_arrow`，`<B1-Motion>` 拖拽改相邻两列比例（min 等效 4mm 约束），拖完重绘
  - 两行：材料表（4 列）、切管表（3 列）；每条右侧「重置」小按钮恢复该条默认比例
  - 等效 mm = 比例 × 当前纸型面板宽（page_w×0.24−2）
  - `on_ok` 把两条比例写回 `s["bom_ratios"] / s["cut_ratios"]`（归一化后存），随 `_persist_settings()` 落盘
- 出图与预览链路透传：`render_preview_scene` 参数展开处（L757-762）与 `_render_iso_worker` → `render_pcf_files` 传两参数

### 3. pcf_renderer.py（适配层）

- `render_preview_scene`（L304）与 `render_pcf_files`（L341）加可选参数，构造 `RenderOptions(...)` 时赋值（None 不设）

## 验证

1. 单图出图：选一张 BOM 行多、描述长的 PCF（如含长 DESCRIPTION 的语料图），设置里把 DESCRIPTION 列拖宽/NPS 拖窄，打开 PDF 核对两表列宽与截断改善
2. 默认零变化：不改设置渲染，与改动前 PDF 对比应逐像素一致（默认 None 分支）
3. 极端约束：拖到最小宽度，确认无文本重叠、`max_desc_chars` 下限 8 生效
4. 持久化：重启 GUI 确认比例从 settings.json 恢复；改纸型重开设置确认 mm 等效值随纸型变化
5. 全量回归 369 张（判据 done 369 0 0）→ 重打包 exe → 中文一行式提交推送

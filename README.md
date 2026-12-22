# PCF 收集器

读取 PCF（Piping Component File）管道组件文件，直接生成单线轴测图（ISO）PDF、焊点编号与材料/切割清单的桌面工具。不依赖数据库：打开 PCF 文件夹即列出管线清单，出图、预览、导出全部现场解析 PCF 文件完成。

轴测图渲染基于 [pcf2iso](https://github.com/ProcessQualitySolutions/pcf2iso)（MIT）的设计实现，并在此基础上扩展了符号库、自动分页、尺寸/坡度标注、接图标注等大量图面规则。

## 功能特性

- **管线清单**：打开文件夹自动扫描全部 `.pcf`，列出管线号与文件名，支持筛选、排序、编码自动识别（UTF-8 / GBK / GB18030）。
- **批量出图**：勾选管线一键出图——单线轴测 PDF + 焊缝表 / 材料表 / 切管表 CSV + 标注 sidecar；NTS（不按比例）自动分页，跨页自动生成接图（CONT. ON）标注。
- **图面规则**：Isogen `.ASC` 符号库（315 符号）、按孔径正比例线宽、尺寸链、等级分界标注（跨等级焊缝/螺栓/垫片/管接头处画分界线并标两侧等级号）、缓坡度标注（坡度三角 + 1:N 比例）、变径就地标签、仪表位号圈、材料球标、设备管口信息块等；斜管尺寸跟随主管倾斜（45° 局部 shear，支腿方向自适应避碰撞），小口径支腿红色细线。
- **DXF 图框**：导入 DXF 图框替代默认图框——零依赖解析器支持 POLYLINE / SOLID HATCH / SPLINE 等实体与 ACI 256 色板、按 370 码还原线宽；按 STYLE 表探测 Windows 系统字体并在 PDF 子集嵌入（预览端同步还原），竖排文字方向正确。
- **图幅与图框编辑**：单一「图幅设置」弹窗按幅面分套管理——BOM 面板 / 属性块固定 mm 自定义、图面绘图区拖动缩放、标题栏字段布局编辑（预览中直接拖动），默认布局与旧版逐毫米一致；材料表与属性字号按幅面可调并联动 NTS 翻页重算。
- **矢量预览**：出图前在 GUI 内超采样抗锯齿预览；鼠标悬停零件显示其 ITEM-CODE 与描述；单击北向标循环切换象限（仅预览不落设置）；Ctrl+滚轮缩放、拖动平移、双击复位。
- **焊点编号**：预览中单击焊点直接改号（允许重复号）；编号以 JSON 批量导入/导出，稳定键跨图有效，编号不写回 PCF。
- **合并出图**：勾选多个 PCF 合成一张 A1 横向总图，管线按 14 色配色，焊点全系统连续编号，同料号自动并数量；同时输出按系统图格式（`SYSTEM-ISOMETRIC-REFERENCE`）的合并 PCF，可回载复现合并样式。
- **Excel 导出**：管线清单一键导出 `.xlsx`（可选装 openpyxl）。
- **命令行**：`pcf_renderer.py` 支持目录级批量渲染，可接入脚本/流水线。

## 环境要求

- Windows 10+，Python 3.10 及以上（开发环境 3.15）
- 依赖见 [requirements.txt](requirements.txt)：`ttkbootstrap`、`fpdf2`、`pillow`、`openpyxl`

## 运行

```powershell
pip install -r requirements.txt

# GUI（pyw 启动不弹控制台黑窗）
pyw -3 -X utf8 pcf_app.py

# 命令行批量出图
python pcf_renderer.py D:\data\pcf --out-dir D:\data\iso --north-axis Y --quadrant SE
```

常用 CLI 参数：`--paper tabloid|a3|letter|a4`、`--project` / `--job`（标题栏）、`--to-scale`（按真实比例）、`--encoding`（PCF 读入编码）、`--workers N`（并行渲染）。

## 打包 exe

```bash
PATH="$HOME/upx:$PATH" py -3 -m PyInstaller "PCF收集器.spec" --noconfirm
```

> PATH 注入必须带上：裸跑命令会静默跳过 UPX（构建日志无 UPX 字样即漏了）。本机 upx.exe 在 `C:\Users\jiazheng\upx\`；无 UPX 27.9 MB、有 22.4 MB。

产物为单文件 `dist/PCF收集器.exe`（符号库与字体资源已随 spec 打入）。版本号在 [version_info.py](version_info.py)。

## 目录结构

```
pcf_app.py          GUI 主程序（清单、预览、焊点改号、合并出图、图幅/图框编辑、Excel 导出）
pcf_renderer.py     CLI 批量渲染 / GUI 渲染适配层
pcf/                渲染引擎包
  render.py           渲染主流程（符号调度、标注、表格、预览场景）
  sheet_tables.py     BOM/切管表/图框/标题栏绘制
  parser.py / model.py   PCF 解析与无损文档模型
  sheetpack.py / splitmerge.py   NTS 自动分页规划与分页执行
  continuations.py    跨图接图点判定（声明驱动）
  symbols_draw.py     符号绘制（含坡度标注、变径标签等图面规则）
  asc_symbols.py      Isogen .ASC 符号库解析
  skeys.py            SKEY 分类 / 镜像语义
  dimensions_draw.py / dims.py   尺寸标注
  chain_layout.py     链式布局（NTS 示意画法）
  dxf_frame.py        DXF 图框解析（实体/色板/线宽/字体样式）
  i18n.py             显示层单位与文本（MM/DN、INCH）
  welds.py / cutlist.py          焊点派生与切管清单
  draw_geom.py        Vec2/Vec3 几何原语（碰撞评分、文本 AABB）
  projector.py        等轴测投影（orient/NTS warp/局部 shear/最近点回退）
symbols/ALIAS.asc   符号库数据（由 vendor BSF.asc 同步）
PCF收集器.spec      PyInstaller 打包配置
```

## 输出物

每个 PCF 对应一组文件（默认输出到 `drawings/` 或指定 `--out-dir`）：

| 文件 | 内容 |
| --- | --- |
| `<管线>.pdf` | 单线轴测图（11x17 默认，可切 A3/A4/Letter） |
| `<管线>_welds.csv` | 焊缝表 |
| `<管线>_bom.csv` | 材料表 |
| `<管线>_cuts.csv` | 切管表 |
| `<管线>.dims.json` | 尺寸标注 sidecar（可手工修订后重出） |

合并出图额外输出 `<合并图名>.pcf`（带 `SYSTEM-ISOMETRIC-REFERENCE` 头声明的系统图格式合并文件，可回载）。

## 许可

见 [LICENSE](LICENSE)。渲染设计参考的 pcf2iso 项目为 MIT 许可。

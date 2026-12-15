---
name: pcf-python
description: PCF_Python 项目速查——模块地图、ALIAS.asc 符号库同步、PyInstaller 打包 exe、中文一行式提交规范。Use when 用户要求同步符号库、打包 exe、提交代码或了解本项目结构。Do not use for 与本项目无关的通用 Python 问题。
---

# PCF_Python 项目速查

PCF → 单线轴测图（ISO）渲染器：`pcf/` 渲染引擎 + ttkbootstrap GUI + PyInstaller 单文件 exe。

## 模块地图

- `pcf/render.py` — 渲染引擎（符号调度、接图标注、尺寸、BOM/切割表、预览 SceneModel 双后端）
- `pcf/sheetpack.py` — NTS 1:1 自动分页规划：链式连续区间 DP + 长支路分解 + 均匀分配；网格切片/切管作异常回退（见「NTS 自动分页」节）
- `pcf/splitmerge.py` — 分页执行：按 page_of 拆文档、短管跨格接续、_orig_idx 打标继承
- `pcf/continuations.py` — 接图点判定：**纯声明驱动**，每条 END-CONNECTION-PIPELINE = 一个接图点（CO-ORDS=坐标、CONNECTION-REFERENCE=名字），无几何匹配
- `pcf/asc_symbols.py` + `symbols/ALIAS.asc` — Isogen .ASC 符号库单源（315 符号，先到先得）+ 阀体→阀柄 skey 厂商配对
- `pcf/skeys.py` — 分类/连接语义 + mirror 权威表（mirror_from_skey：skeys.json symbols 段，源 Smart3D SystemMaterialData.xml，0=none/1=flow dependent/2=reducing/3=flanged end；先精确后 `**` 通配，缺表 None）
- `pcf_renderer.py` — CLI 批量渲染与 GUI 预览适配层（render_set 按目录缓存整套文档；render_merged_pdf 合并出图）
- `pcf_app.py` — GUI（管线清单勾选出图、合并出图、矢量预览、单击焊点改号 + 编号 JSON 导入导出）
- `PCF收集器.spec` + `version_info.py` — PyInstaller 打包配置与版本信息

## 符号库同步（vendor 更新 BSF.asc 后）

1. vendor 源：`d:\Users\jiazheng100002\Desktop\新建文件夹 (2)\BSF.asc`（勿动源文件）
2. 复制为 `symbols/ALIAS.asc`；`_prev_keys.json` 存符号全集基线，同步后对差集即新增清单，更新基线
3. 回归仅在用户明确要求时跑（见下方流程规则）

## 打包 exe

```powershell
py -3 -m PyInstaller "PCF收集器.spec" --noconfirm
```

- onefile → `dist/PCF收集器.exe`；symbols/ 目录、ttkbootstrap 全量已随 spec 打入；pymupdf/fitz 显式排除
- 版本号在 `version_info.py`（当前 1.0.0.0，升级时同步四处 filevers/prodvers/FileVersion/ProductVersion）

## 流程规则（用户定稿 2026-12-10）

- **全量回归与 git push 仅在用户明确要求时执行**——平时改完直接提交 + 按需打包 exe，不等回归、不主动推远端
- 冒烟/小样本自测（确认编译与改动本身没炸）不受此限，但别自行扩大到 524 全量

## 提交规范

- 中文一行式 commit message，聚焦"为什么"；只 `git add` 具体文件，禁止 `git add -A`
- `.gitignore` 已覆盖 preview/、dist/、build/、__pycache__/、*.pdf、.screenshots/——构建产物与回归输出不入库
- 深层历史规则（符号语义、渲染细节、用户定稿决策）原在 Trae 记忆 `project_memory.md`；2026-11-14 起代码注释已精简，完整定稿规则改记下方「定稿规则总账」，project_memory 只留当日进展

## 定稿规则总账（2026-11-14 自代码注释迁出）

- 总纲·所见即所得（用户定稿 2026-12-12）：针对**整个图面的事实层**，不是字面坐标或比例——表现形式（不按比例、链式摆直、示意画法、档位撑长）可以随便改造，但**不能无中生有、不能歪曲事实**：接头/焊点画在模型声明的位置上、方向与配件与管段都不发明（PHWR-22915 长跨焊缝实锤：焊点在立管端、下面直接连三通是事实；把 500 跨度画成任何管线——照弦线的拐角或顺来向的直管——都是无中生有，跨距只是坐标错位标记，两版返工教训）。**数据缺陷不改程序迁就（用户定稿 2026-12-12「符合实事求是」）**：软件的目的就是**如实读取 PCF**——定位到 PCF 数据本身的问题（错位/缺段/伴随记录端点交叉等）就如实呈现、不修渲染器打补丁——例：SL3-22511 N8 管口法兰面背向管口，根因是 PCF 导出「法兰+垫片+WELD 成组伴随记录」端点书写模式（GASKET 两端跨组件包 42.8mm≠厚度 4.5mm、伴随 WELD 两端恰=法兰两端把面判定推反——dims._flange_face_index 按 WELD 端点推焊端），数据问题维持现状不修

### 符号镜像（mirror）与角式仪表
- mirror 权威表（skeys.json，源自 SystemMaterialData.xml）：1=flow dependent（CK**/VTM/NV**/FI**/TU**…40 族，FLOW=2 时 _draw_symbol_2pt flip_x 按跨距中点整符 X 轴镜像，内置流向箭头反向、对称轮廓不变；FLOW 0/1/3 不翻）；3=flanged end（RA**/C3**/H3**…92 族）；2=reducing（RE**/CP**…15 族，轴向按孔径翻转未实现——RE** 偏心已有 ecc_dir 顶平底平镜像，NTS 自然画法符号本体不含大小端管缘，等具体案例再按几何验证）；缺表回退族名启发式（CK/VTM）
- 符号库单三角通用规律：RA/C3/H3 共用同一三角几何（501 行多个 skey 名共享），腿数由元件点表决定——**角式仪表（INSTRUMENT+CENTRE-POINT+≥2 END-POINT）按腿盖章**：每条腿盖一次符号，START（底边中点）锚腿端、锥顶钉 CENTRE 页面位置（_draw_symbol_2pt pin_exit 轴向钉死，高度仍 4.5mm），N 腿 N 个三角角对角顶在拐点；折返画法只对真拐点式生效（中心点离 EP 连线 >1mm）——SV**/II** 直通仪表（中心恰在 EP 连线上）走常规 2pt 画法，否则折返 pop 清掉合法端面消化 → 7 张图 BRANCH/LINE END 尺寸跨度过小被弃画（回归基线 114→107 的教训）
- 阀柄存在性 = skey 柄配对（_OP_PAIRS，asc_symbols 501 行第 2 名）∧ PCF SPINDLE-DIRECTION 字段，**缺一不画**（不回退默认方向，用户定稿）；角式仪表柄锚拐点 CENTRE、普通阀锚 EP1；asc_symbols 曾把 501 行柄配对名当共享别名入库（N**SP 柄 skey 先到先得拿到阀体形状=柄画错/看不出），修复后只存阀体名下+记配对，柄用文件后部独立 N**SP 块——副作用：带 SPINDLE-DIRECTION 的阀（294 文件）现在画真杠杆/手轮
- **角式仪表链式拐点摆位·折返 POP 整段废除（PL-22241 CA\*\* 两轮实锤 2026-12-12）**：INSTRUMENT-ANGLE（拐点件，"ANGLE" 在类型名）原走双端对角线摆位，与折返画法的拐点几何形状不同——不 POP 则腿向错、POP 则下游失位（POP 清 point_offsets 整个键=链式 delta 与端面偏移同 dict，下游管/焊失位走最近点回退乱画：CA\*\* 仪表后纯 Z 立管被画成 -174° 水平、管底与仪表脱开 22.5mm、设备管口一起歪）。**根治**：①chain_layout 新增 INSTR-ANGLE 分支（同 ELBOW corner 口径：拐点=入口+din×6.75、出口腿=拐点+c3→far 世界轴向×6.75）——符号两腿与上下游管同在链式系自洽；②symbols_draw 折返分支删 POP（腿端/拐点直接取链式位）。回归：PL-22241 立管 -90° 竖直、管底=END2 共点、两三角角对角顶拐点 (103.0,74.6) 竖直腿 6.8 接立管水平腿朝弯头；2210PP 133 图 0 失败飞线 0、2230PP 120 图零变化、2220PP 飞线 0

### 设备管口（NOZZLE）
- 端面代码按 AllCodeLists.xls 'EndPreparation' 层级码表（FTE=Female threaded end 441、MTE=Male threaded 331、BE=对焊、法兰族全以 FE 结尾、FFNF/RFNF=无法兰端）；CONNECTION-REFERENCE 文本形如 "0.5 in FTE Undefined" = [口径][单位][端面][压力等级]——**单位 token（MM/IN）不是端面、"Undefined" 是压力等级**，端面取第一个非单位字母 token
- 符号映射（用户定稿）：法兰族（\*FE）→ NZFE 法兰面管口；其余（BW/BE/PE/FTE/MTE/SE/Undefined）→ NZWS 平颈开口，**不默认法兰面**；TH 六角是螺纹支管台符号与管口无关（勿用作螺纹痕）
- NZ 几何：EXIT 是法兰面、START 是设备侧颈端，p0=颈端必须远离管线（不叠画法兰/垫片/管道内部）；gap>1mm 先画虚线连接段

### 管架与符号库

- 管架选线：优先世界距离≈0（真立管线上）的管段再按页面距离——39021 管架曾对到邻跨接续短管画成斜线；候选集含弯头/三通腿
- 管架 SKEY 语义出自 SystemMaterialData.xml Supports 段：01HG/空=承重、ANCH/GUID/SPRG/HANG；.ASC 方向模式（501 尾参）：0=顺管、2=UP/DOWN 翻转、3=三轴六向
- 符号库优先（START→eps[0]、EXIT→eps[1] 双点仿射），手绘仅回退；SAFETY-DISC 归 GASKET 但必须画官方符号，仅普通垫片不画并父标；WT 支管台=主管中心→支管端对齐
- drop_isolated 扩大到所有 skey（_draw_symbol_2pt 默认 True）：孤立腿（不与任何腿共端点）里只剔竖直短杠（长≤250 符号单位、中心在符号 x 中带 15%~85%）的 tap/接口指示线（RE/RC/II/NC 中位短竖线）；横线/斜线/长线是符号本体笔画不剔——NZFE 管口双长线、FLSW 平行杠、VG 闸阀 bowtie 交叉填充（只剔其中心竖线 1 条）、CK 端部法兰杠、VY 对角线。全语料孤立腿扫描 10 个 skey 甄别定稿：曾试「孤立腿全剔」误伤 32225 闸阀实线 269→259（VG 交叉 10 条被剔）、BR4R 798→795（NZFE/FLSW），收紧后 32225 只少 1 段、BR4R 零差异
- 法兰常误导出为 COUPLING，派发兼看 description，BOM 只用 classify()
- 空符号（有意不画 ≠ 查不到回退手绘，两个概念）：_BUILTIN_EMPTY_SYMBOLS 内置 TESO=零长条目（load_symbols setdefault 补缺），_skey_draws_nothing 带缓存判定，_draw_symbol_2pt 入口空符号判定在 span/perp 退化保护**之前** return True；TEE-STUB 双写（两侧 PCF 各记一次、无 ITEM-CODE 纯挂点标记）：空 skey 挂点 BRANCH1-POINT 经 point_offsets 吸附到主管 CENTRE-POINT 页面位置，主管处无 WELD 记录、图上焊点=被吸附搬过去的支管端焊应画虚线圆环（_draw_weld_symbol dashed 8 段弦近似）；合并图剔双写边界客侧副本（只剔有连接的、归属件在本图才剔）
- 阀柄独立 skey（01SP/03SP/04SP/10SP）已归一 START=(0,0)，+X 旋到 SPINDLE-DIRECTION 投影、+Y 旋到轮盘平面内管轴方向投影（臂顺管：立管阀臂竖直、平管阀臂顺管；operator 三元组）

### 复合管系整体法兰端方块（FLSO 同款）
- 覆盖面（用户定稿）：FP**（PIPE-FIXED）两端自画 + 垫片接点对侧**只补手绘复合弯头/三通**（classify∈ELBOW/TEE）——变径/阀/仪表/直管不补、FL 端面标记方案已撤（复合管系 ASTM F1545 弯头/三通自带整体法兰端，PCF 无独立 FLANGE 件、接缝只有 GASKET±BOLT）；方块高随模式（按比例孔径正比 _flange_bar_height / NTS 固定 3.8），沿轴宽 0.18·h（FLSO 符号 100/550 比例）
- 横向方向定稿：**_across_v**（管轴分量最小的世界轴投影，与管轴呈 60/120° 等轴测斜置，同符号库 FLSO 规则）——不用 _iso_cross_dir（那是法兰杠横杠规则，水平管给页面竖直，方块看着像法兰杠）也不用页面垂直 _v2_perp（斜管角度错）；调用方传世界管向 run3+端点 wp
- 画法定稿：**描边矩形**（4 条 0.6mm 边线，四角 u/across 仿射）+ 白 wipe 多边形（四角绕中心外扩 0.25mm 纯白填充 canvas.pdf.polygon style="F"，PDF/Scene 双后端同名接口）——**粗线段填充画不出斜置矩形**（线宽恒垂直线段：PDF 成粗杠、预览缩成 0.68mm 不可辨短线，曾两轮返工即此因）；白 wipe 即「管线退到方块根部」
- 延后绘制：GASKET 分支只收集 gasket_block_tasks（_draw_component 穿参），组件循环后、接图盒前统一画——白 wipe 必须压过全部组件本体，文档序垫片先画会被后画弯头/三通本体重绘盖掉退线间隙

### 宽度体系
- 按比例图：孔径正比 2·_bore_half_w，法兰类×B16.5 突面比（1/2"≈1.64→24"≈1.14，C150 全表 21 档最小二乘拟合偏差≤0.05≈0.15mm；锚点 2"→1.53、6"→1.28、12"→1.18）
- 不按比例图：固定尺寸（法兰杠 3.8/阀 1.9/符号 4.5）；高度 4.5 同时校准轴向自然长度（VB** 800→9.0mm、FLWN 500→4.09mm），改高度连带缩长度、链上留死区，宽度走单独通道

### END-POSITION 与接图点
- END-POSITION-OPEN/CLOSED 是文件声明的止点，置信高于连通图行走（模型内 field weld 两端容差内重合，否则 spool 边界无 landmark）；非盲信，经 _is_run_terminus()；END-CONNECTION-* 为跨管线接续跳过；接图点由 continuation 阶段画（图上要的是下一张图名）
- 接图/终点盒子（_draw_continuation/_draw_line_tie_in/_draw_end_position 三处盒体共通 _place_box_callout）只收集进 junction_boxes，在球标后、仪表圈前统一 place——时序盲区两层：①同 cont 循环内盒先 place、幻影后画，评分集合里没有后画虚线，盒子被迫"拉回来"压线（CWS-30002 19 处穿盒实锤）；②尺寸线沿几何走带不避 label_boxes，盒先放看不到尺寸线必互撞，故盒必须在尺寸之后放。优先链（用户定稿）：尺寸线（锚定几何最先）→变径标签（位置权威）→材料球标→接图盒（避虚线/尺寸线段/球标框）→仪表圈（最末）；盒子 flush 带 tagged 上下文保留场景分组
- 白底坐标盒候选窗放宽：place_label 加 max_radius 参数（默认 None=4 环 ~19mm 不变），_place_box_callout 传 40mm（环距 4mm 不变、圈数加到上限 9 环）——此类白底大盒锚在管线端部虚线密集区，19mm 窗内躲不开时拉长引线到空白处而非选"最不坏"压线位；近环干净仍提前返回（短引线优先）；仅这三个白底盒放宽，材料号球标/尺寸/仪表圈等仍默认 19mm 窗贴锚点
- 设备管口信息块（_draw_nozzle_tag）：CONNECTION-REFERENCE 拆「管口号/连接信息」后追加管口点 N/E/EL 坐标行（与接图/终点块同源 _coordinate_lines：北/东按 north_axis 定向、quadrant 不参与），坐标取 END-CONNECTION-EQUIPMENT 的 CO-ORDS 世界点；注意传世界 3D 点而非投影后页面 2D 点

### 偏心变径
- 不建弦 leg；轴向取邻接管段（小端优先大端兜底），绝不沿斜弦标注；warp 用区间保护（点对规则在有中间坐标时把偏心撑成折线撕掉小端）
- 符号体两端落自身焊点（旧法沿邻轴伸出致楔尖悬空），run 只定方正（弦定方出菱形）；跨向用投影世界轴（屏幕垂线不在等轴测面）
- 平侧示意画（真实 1" 偏心仅 1/3mm 读作同心），平侧朝向取模型；尺寸以小端为锚、大端投影回小端轴（ISOGEN 惯例，用户定稿 2026-12；链条小端侧精确共点、大端侧留偏心错位）；体长档两端被邻档共点连接（小端被前档、大端被后档），短跨文本按实际自由端规则站中点外侧引线（见尺寸节 near/far/mid 规则）；体深≥页空间中心线偏移否则领结交叉
- 符号库 RE** 大端面约定画在 START（p0）、小端在 EXIT：_draw_component 符号路径端点序与孔径序不一致时先交换 sp0/sp1，bore_ratio/ecc_dir 块按孔径取大/小端（与 _eccentric_small_end_exit 同规则）——PSV12012 小端在 EP0 实锤：不交换则大端面错锚小端页位（梯形倒画、小端面悬空 13.3mm 断口感，管线已按平移到位却像没连上），且写死 EP0=大端的整块跳过使小端高度比与平侧定向全失效

### 变径就地标签
- 实际造成管径变化的元件就地标 "大X小"（降序，如 200X50），覆盖三类：REDUCER（自身两 END-POINT bore）、变径三通（END-POINT 主管 + BRANCH1/2 支管，逐腿标）、OLET/TEE-STUB（支管 bore + 宿主管口径——宿主管经几何匹配在 _olet_header_points 带回，找不到宿主管跳过）
- 端口 bore 全相等、缺径或不足两口征不标；按比例模式（proj.proportional）与 cont_copy 幻影虚线件不标
- _draw_bore_tag：文字方向顺主管（REDUCER 沿自身轴；TEE/OLET 沿主管向——OLET 用几何匹配 run 的页面向 header，找不到宿主管回退支管向），翻向保持正立、跨向 _iso_cross_dir 抬 3mm 避开本体线、字号 5.0；**旋转角 atan2(-u.y, u.x)**（页面 y 向下，同 F.W. 标签约定，取正 y 会镜像斜率）；锚：REDUCER 取本体中点，TEE 标在中心点（多支腿 CROSS 逐腿抬 2.5mm 防叠字），OLET 在支管端外 1.2mm；三处绘制入口（REDUCER 符号优先路径/TEE 腿循环/OLET 符号前 + REDUCER 手绘回退）各自接入

### 尺寸
- outside 短跨文本站位按链上实际自由端（用户定稿 2026-12）：预扫描端点共享（经偏心别名归一），被 ≥2 档共享的端与邻档连接、不再是本档"起点/末端"；a 端自由站 a 端（near），a 端被接且 b 端自由站 b 端（far），两端都被接站中点外侧引线（mid，不占任何一端——连续链中间档惯例）；只影响 outside 形式，inline/leader 文本本就嵌线中点不站端；硬碰撞由 _chain_text_alt 换位（near/far 互换、mid 先试 far 再 near）；文本位置不进偏移侧评分（会级联翻链）
- **长仪表件本体长度进标注链（用户定稿 2026-12-12，2105-PA-32314 XV-32020G 178mm 原无档实锤；同日二修叠画冲突）**：直通仪表（XV/TV 等 INSTRUMENT 组件）两头双 landmark（"INSTR"，rank 用 **RANK_CENTRE**）由**链相邻配对**出本体档（178 INSTR→INSTR）——不用独立兜底档：初版 `_instrument_body_dimensions` 独立档 178 与链配端接档 182（INSTR→FLG FACE，含 4.5mm 垫片段）区间重叠叠画（用户实锤「单独标注和原有连续标注冲突了」），函数已删。**rank 必须压过法兰面**：北 INSTR landmark(4642.5) 距北 FLG FACE(4647) 仅 4.5 < add() 去重容差 tol×4=11.2，原 RANK_FACE 同级不替换被吞，链直配出跨本体 182 大档；RANK_CENTRE 压过后链自然配出 178 本体档+端接 357 正常档，4.5 端接短档由渲染端 min_span 弃画自然滤。**add() rank 替换连 point 一起换**（名与点必须一致——不换点会得到"名字 INSTR、位置法兰面"的杂交 landmark，链配出的档跨错区间）。角式拐点件（中心离 EP 连线 >1mm）两端不同轴、弦不是图画的线不标（同 ELBOW 不建弦）；cont_copy/EXCLUDE 副本不标。老设计「不标零件目录长」哲学（法兰 3.5"、阀 face-to-face）仍对纯标件成立——现场组装的仪表组件跨度是布局值该标。回归：PTFE 366 图 547 页不变、2230PP 零变化、2220/2210PP 飞线 0
- 尺寸线沿投影世界轴；≥4 箭头长才双箭头内置；offset leg 的 spanned 按页空间判定（模型对角线判定使 3" roll 在 40' 线中 offset 盒消失）
- 兜底尺寸按连通组独立跑（旧版整页无尺寸才触发+多组拒绝）；垫片只存于法兰连接侧，此结构证据优先 rank 表判焊端
- **斜管段整段正投影+路径边精简（用户定稿 2026-12-12，2105-DWH-31052 实锤 8 档 45° 斜管每档一盒堆满图面）**：共线 off-axis 档组（_dim_chains 分组、≥2 档）不再逐档画分解盒——**整段画一个正投影盒**（段端点=组内世界端点沿链方向投影取两端极值；**不能用 members[0]/[-1]**：_chain_reducer_groups 把变径档重排到组首、首档未必是链几何端点，DWH-31052 曾丢 BRANCH CL→RED LG 的 52mm），组内档位走 _plan_best_dim 沿线连续标注（链机制对斜向同样生效：共线组、prefer 同侧、归线），单档 off-axis 组维持分解盒（不足两档不是"段"，避免同跨度双重标注）；_draw_dimension 加 box 参数区分两模式、段盒由 render.py 档位循环后统一画（档位先画完、盒腿评分看得见档位线）。**分解盒只画标注路径用到的边**（2 轴 2 条/3 轴 3 条，其余盒边是噪音不画、_offset_box_edges 已删），边先于对应腿画、腿评分看得见。回归：40 样本（DWH 全系 28+随机 12）28 张零变化、12 张全为虚线精简、0 失败

- **斜管分解盒虚线引导边固定弯头外·扇形楔罚分（用户定稿 2026-12-13，2105-DWH-31052 两轮实锤）**：render.py `_fitting_avoid_dirs` 纯几何收集 avoid 腿方向（贴档组端点 ≤ fit_tol=2×model_tolerance 的组件、离开腿不与管轴共线 |cos|>0.9 剔直通件、近平行去重；不看类型，三通/支管台同样命中；端点不贴带腿组件=空表回退纯碰撞）→ dimensions_draw `_draw_offset_box` 轴序枚举对首/末虚线边的"离开端点方向"加 `_wedge_penalty` 罚分（_AVOID_PENALTY=1000，量级对标腿碰撞 0~20）。**楔 = (-管腿方向, avoid腿方向) 小夹角扇形 ±10° 裕量，不是点积对齐**——第一版点积度量实锤漏罚：31052 p_to 端引导边 24° 与 avoid 腿 -90° 点积为负判"没扎弯头"，实际落在两腿夹角 150° 楔内穿弯头弧；90° 弯头弧上各点从盒端点（=腿端切点）看恰都落在 EP2-端点对角线方向，故 avoid 收集的对角线方向天然是楔的另一条边界。罚分是叠加量、不打乱原有 tie-break：两侧同罚→纯碰撞代价决定、全平→轴升序先到先得（与旧逻辑一字不差）。验证口径：dashed 段 0/1000 A/B diff（28 DWH 6 翻侧、非 DWH 2 修复其余零变化）+ 探针打印胜者引导边楔内/外

### 坡度标注（slope-tags，定稿 2026-12-10 多轮迭代）
- 检测 `_slope_tag_runs`（陡度 1:1000~1:100；2026-12-11 用户定稿从 1:10000 收紧，更平缓坡不注）；绘制 `_draw_slope_tags`（symbols_draw）：三角 5×2.5mm 示意
- 三角：底边沿管（世界 z 低→高定向）；**短边立低端**（立高端会把文字带去离主管远的那端）；短边方向 = 世界 **XOY 平面内垂直于管子水平投影**的方向投影（躺水平面；「管道-竖直平面内垂直」方向因水平管退化成图面竖直被否）；尖顶朝背离管线侧；斜边自高端管侧落向低端外顶指示下坡
- 比例文字 `iso_text` 斜切：基线沿长边、字高随短边且**固定背离管线＝字底朝主管**（`_iso_text_frame` 选错符号时 along/up 同取负整体转 180°，行列式不变不镜像、读序沿新基线仍正确）；从短边中点沿长边**往外**（−u）滑至带内缘（含白底框，四角按 u 最大投影实测——字高方向与长边呈 60/120° 有 u 分量，不能只按字串半宽）越过低端 0.3mm
- 预览：`pcf_app._draw_scene_text` slope-tags 逐字符分支，anchor="center" 绕行框中心对齐点旋转（sw 角+descent 补偿会把字随字体框抬升，已弃）
- 教训：文字位置由「短边立哪端 + 滑移方向」决定；渲染锚点微调多为几何等价改写（用户看不出变化）；垂直平移/往里滑/骑线盖边/滑到三角外均被用户否决

### 链式布局
- 直管按真实长度单调分档（基准×1.5 定稿）；按边弹性缩放只压管线边（全局乘 s 会压符号端点对、符号画小），rigid_symbols=False 极端兜底全体弹性
- 垫片模型厚度 ~1.5mm 示意不可见，warp 固定 0.6mm 间隙；face-to-face≈0 时轴向取最近管段且方向指"远端"；贴附件吸附必须在打包后（rebuild 弹性拉伸会撕掉）
- 符号件方向（白名单反转定稿 2026-12）：`_needs_axis_snap` 只有**偏心变径**（reducer_is_eccentric）吸附主轴（弦线含偏心歪斜需摆回主轴），其余双端件（阀/法兰/垫片/仪表/同心变径）EP 与管严格共线、**弦线即真方向**默认走 `_pdir`——旧版按 0.9 占比对全体吸附误伤真斜管件（WT-39005 法兰 0.94、TRIM-R1202 镜像仪表 0.913、TPT-15002 球阀 0.917 三案实锤；0.90~0.95 区间"偏心歪斜"与"真斜向"端点几何不可分，只能按件类型分流），原 FLANGE/GASKET/VALVE/直通仪表（_inline_instr）逐件豁免名单整体废除
- OLET 贴附中心点吸附（定稿 2026-12）：双端符号件分支 centre_points 写位前先找 pos 中 ≤tol 共点已摆键吸附其图面位，无才落支管方向中点——OLET 中心点常与宿主管端建模尾差共点（1000-CWR-10006 实锤：主管端 z=.163、中心点/WELD z=.162，1μm 双键；中心点走 centre_points 通道写位不经 others 的 tol 过滤，中点落位把它摆上支管方向=页面竖直 1.9mm 浮离主管链线，尺寸端点读这个键整档歪且两侧反向——387 档 -34.8°、2135 档 -27.7°、后 6 档全在链线 -30°，同一串尺寸链两组角度不一实锤；管线本体全程 -30° 无辜）
- 45° 视觉 skew 前置（定稿 2026-12）：`_apply_view_skew` 在链式布局/NTS 测量遍**之前** set——布局方向（_pdir/_sym_dir/_across_v 全经投影动态取）与 deltas 以含 shear 投影为基准前后一致，测量遍与页遍同条件保证 chain_preset 复用同基准；旧版"后置才带偏平移表"对链式整体禁用是误判（SI-14011 主管 45° 段与 LN-14029 支管立管同竖直线叠画实锤）。立管保持纯竖直、45° 管倾斜 skew_deg（默认 10°）。**分页页遍必须按测量遍下发 skew 系数，不能按本页子文档 comps 重新判定**（SL5-22221 XV-22225 立管段实锤 2026-12-12）：45° 平面管被分到别页时本页 comps 判定不出 shear 条件→跳过 set_skew→页投影 raw 与测量遍 delta 基准错位（skew 只滑 e+n 即页 x：差 tan(10°) 系数量级，SL5 坐标下位移 169 万 mm）→ page=raw+off 把整段管线/符号/尺寸线画到页外百万毫米（管 0.55/符号 0.4/尺寸 0.2 全线族飞线；基线既有 bug 非本轮引入，2230PP 语料 PHWR-22914 同款 20 条一并治愈）；修复：proj0 与测量遍同 `_apply_view_skew(comps 全集)`，`chain_preset` 携带 `skew` 系数、`_render_document` preset 路径直接赋值并清 `_axis_dirs_cache`（`_axis_dirs_cache=None` 必须手动清，直接赋 projector.skew 不会清缓存）
- 跨向轴选择 `_across_v` 两道门槛（定稿 2026-12）：①权重先归零（≤main·1e-4）再按主轴**千分位相对量化**——45° 斜管 X/Y 理论相等但 0.001mm 尾数差打破平票（SI-14011 球阀 26 跨 Y 而立管跨 X、同竖直管阀腿一左一右实锤），量化成平票走稳定轴序；②与管轴张角门槛 |vv·u|<0.7（≈45°）——符号基 bx=u/by=v 近共线会把仿射剪切压扁成乱线（45° 管 skew 后管轴与 Z 轴投影仅差 10°、旧 0.99/8° 阈值拦不住，SI-14011 球阀 bowtie 穿符号长线实锤）；等轴测轴间 60/120° 正常跨向 dot≤0.5 不受影响
- 闭环补偿链（_absorb_closures 定稿 2026-12）：三级顺序 `_arm_shift` 贪心伸缩（弹性臂：PIPE 延长 cap=400/**压缩保底=一条示意腿长 n−6.75−0.5**（段压短于腿则邻件刚性腿越段界叠画，HOS-12004 管48 压 3mm 弯头腿伸 1.5mm 实锤）、ELBOW/TEE **只伸不可压**（腿是符号刚性笔画压零长毁转角）且**伸长不设上限**（腿间长度画的是管线而非符号变形，err 全由腿分摊延伸消化、阀/法兰 0.25n 微调零挪动——原 cap=min(n,6.75) 顶格转嫁给刚性件微调会把邻接接缝拉断，OLET 横线与法兰杠断口 0.9mm 实锤）、其它刚性符号段**不进池零挪动**（符号恒等比：占位压到本体自然宽以下符号必向两侧溢出盖邻件——17016 PCV 被压 3.47 低于 CV\*\* 本体自然宽 13.86、阀体各伸 ~1.7mm 盖垫片缝直打法兰杠实锤；延长向也弃，占位拉开会拉断端面接缝；臂上直管/腿吃不满→零落盘交②级锚臂，17016 实测 tgt=elastic-a 只动主管一根 PIPE 吃满 26.77）；每轮取投影最大 op 吃 min(proj,cap)，**remain 必须每轮扣减**；吃满 remain<0.4 才落盘）→ 双臂（闭合臂 `_anc(q)`→fork，fork 两臂都不动）→ box-shift 兜底（delta 方向：q 侧组平移 `-resid_v`、锚侧 `+resid_v`；tgt=None 时 `_shift_subtree(q, -resid_v)`）——三闭环图 residual 全 0；旧"斜拉吸收"会把组拉长（DWC-32008 9 页→4 页）已废
- **零长垫片不拒边**（SL5-22221 TV-22221↔XV-22225 实锤 2026-12-12）：`_across_gasket` 本意拒「跨垫片直连」（TV↔法兰跳过垫片），但**零长垫片（GASKET 两端同点，如 GASKET 80 两端都是 14877383.8）会把经过该点的全部边拒掉**（垫片自身邻边 TV↔GASKET、GASKET↔法兰 也匹配 (ga,gb)——ga=gb 时任何 a=b=ga 的对都命中）→ 链式 BFS 在该点断组：TV 侧成独立带、XV 侧另一带（竖排 240mm 分离）；**法兰两端点分落两带**（西端被 TV 带摆放、东端被 XV 带摆放——pos 表共享键两组各写各的带位）→ 法兰画出跨带 243mm 巨线穿页、用户看到的「中间被拉坏」；分页后法兰端无 delta 再走 nearest 回退乱拉（p1 端 241mm）。修复：`_across_gasket` 遇 `dist(ga,gb)≤1e-6` 的零长垫片直接 continue 不拒边——BFS 正常穿垫片成一条链（TV→GASKET→法兰→管→法兰→XV 逐件端点相接）；非零长垫片行为不变。回归：2230PP 120 图零变化、2220PP 146 图 0 失败飞线 0
- PIPE chord 对接判定（定稿 2026-12）：占用位沿走链方向距入口 <2mm（含反侧）=负向交叠——相向两链走过头、管长恒正无法表达负跨距，横跨画线必反向插进对侧符号（HOS-12004 旁路管52插进阀门实锤）→ 登记闭环由补偿链拉回；正向远距 gap 才是直管弹性保持横跨不修；**负向判定必须先于 perp 分支**（定稿 2026-12）：反向脱开常伴横向错位（perp>2），旧顺序 perp 先命中截胡只修横向、反向大脱开留给横跨管画反向超长线（CAT1-12001 管45 世界248mm 档位12mm 反向画54.9mm、span=-54.6 实锤）——swap 后全量 gapv 进闭环，elastic-q 延长 q 臂直管 66.6mm 去接（延长=多画管线视觉无害同 joint-ext 口径），代价整链拉长 CAT1-12001 1→2 页（放不下就拆页同口径），其余 8 图页数不变
- 长跨焊缝=坐标错位标记，不摆直（定稿 2026-12 两版返工）：两端相距远超容差的 WELD 记录（PHWR-22915 实锤：立管端到三通支管 500mm）**不是缺失直管段**——用户定稿：焊点下面直接连三通，中间没有管子，照弦线摆=发明无弯头记录的拐角（一版）、顺来向摆=发明不存在的直管（二版），画任何跨距都是无中生有；点件折叠回接头点才是事实。**错位根源=跨管线接缝双写**：三通带 CONTINUATION + MATERIAL-LIST EXCLUDE（本体材料归 PHWR-22901），END-CONNECTION-PIPELINE 接 2230$PHWR-22901；归属方 22901 持有坐标正确的同款实件（支管端恰压 22915 立管底焊点 d=0.00）——合并图按坐标连通走 22901 实件所以不见 500（+500 副本容差判据不中保留虚线示意、坐标文本不上图），单图只有错位副本可折叠；两抽取坐标系在接缝上各说各话，跨距即坐标系差。配两处补丁：①焊点圆心取第一端点（master 侧接头，焊点坐标本来就在立管上；世界中点最近点回退会被无关弯头端点抢锚 239.66<250mm 插到空中 17.5mm——原始 bug）；②TEE 中心点落位改世界方向 `_pdir(s, c3)`——从支管侧进入时 din 是来向管轴非支管轴，折叠后支管腿竖直朝下正接立管底；`_draw_component` WELD 分支不描本体线（折叠后两端页面重合）。10 图冒烟页数与基线一致
- 断口如实画·只有幻影件允许平移（定稿 2026-12-12，PHWS-22915 实锤二轮收敛）：**平移拉齐只许给幻影件**（cont_copy 邻图虚线接续件——它的使命就是把对侧画到缝边）；真实管端不重合硬拉必歪曲几何（用户原话「只有幻影原件允许平移，如果不重合就拉过来的话肯定会出问题」）。落两处：①chain_layout 点件分支（WELD/BOLT/MESSAGE 长跨焊缝）「吸附同位」废→「入口图面位 + 真实位移方向×链比例档长」就位（`_pdir(s,c) or din`；`_chain_pipe_len(dist,pipe_scale)` 档位 <500→12/<1500→22.5/<4000→36/≥4000→51）——段内走链不变，点件按模型真实位移落位，断口距离如实呈现；②render.py TESO 吸附（空 skey 支管座挂点 BRANCH1→CENTRE 图面位）加 200mm 门槛 `_TESO_SNAP_MM`——BRANCH1 与真实管端共享世界键，无门槛吸附会连坐拖走真实端点（双峰依据：正常挂点偏距 <100mm×8 处、断口 500.9mm×2 处仅 PHWS-22915/(1)）；stub_pts 无条件收集保留（虚线圆环判定不受影响）。断口两点间**不画连接线**（两点间只有 WELD 记录、画线=发明几何）；焊点标记照旧落第一端。冒烟验收：105° 斜线消失、立管 90° 竖直 22.5mm、断口分离无连线、焊点圆+编号 1/2 落立管顶/底
- 点件端距分档·承插位移≠断距（SL5-22221 变径叠管实锤 2026-12-12）：「按真实位移就位」对**承插焊是陷阱**——SW 焊缝 WELD 两端=插入深度（9~16mm，方向**指向管内**），按「位移方向×档长」摆会把对侧件**反向拉回管内**（WS 9.07mm×12mm 档把变程小端拖回管身、变径与 100mm 管完全重叠）；而 500 系错位的位移才是真断距。**全语料 412 图 WELD 端距双峰实测定阈值 `_WELD_GAP_BREAK_MM=300`**：>300 全是 500 系跨管线错位（断口如实就位，PHWS-22915 行为保留）；≤300 全是正常焊缝几何（承插入深 9~16、联管节 gap 105~146，中空区 300~500 无样本）→ **折叠回入口位**不产生拉位。回归：SL5 变程 (101.6~108.4) 与管 (108.4~120.4) 首尾相接不再叠；PHWS-22915 冒烟 105° 仍消失；2230PP 30 图重排（引线重排+PHWS-22916 断口互指对回归 16→17 页、内容逐词无损）全 benign；2220PP 146 图 0 失败飞线 0
- 回归差异定性口径（定稿 2026-12-12，全语料 120 图实练）：非档位线（≥15mm）diff 逐条 fitz 取证再定性——①**width=0.43 实线 = 接图块引线**（邻域必见 SEE ISO/SHT 互指、N/E/EL 坐标、BOM 页码 x/x 家具文本），主管实线 width=0.55、他线 cont_copy 拷贝 dashed(width=0.35)（symbols_draw PIPE/ELBOW/TEE 分支）；布局挪动引线重排角度属 benign；②**页数变化先查页间断点互指对**：分页器在跨页断点合成 `Continuation(sheet_tag="SHT n")`（render.py plan.outs 循环），布局紧凑化后断点不再出格→互指块消失+页数-1 是**内容无损**的正常结果（PHWS-22916 17→16 实锤：SHT 15/16 互指对指向同一 EL 3900 断点，其余接图块/BOM/切管表逐词完整）；对账用「每页词数+页码词+特征词逐页分布」而非全文档词袋（页码词 x/17→x/16 天然不同会污染净差）；③fitz 取证口径统一 MM=2.835、pt→mm 用 x/MM、角度 atan2(-dy,dx)、GRID={0,±30,±60,±90,120,±150,180} 容差 2°
- 组起步方向（定稿 2026-12 同白名单反转）：偏心变径起步 `din` 走 `_sym_dir` 吸附（弦线含偏心歪斜 atan(40/250)≈9.1°，BFS 回走 `frontier (s,-din)` 把歪方向传给挂组根的 TEE/ELBOW 入口腿，DWH-39003/WT-31251 实锤）；其余件起步走 `_pdir` 弦线真方向
- 链式 QA：`_chain_qa` 在打包前扫描（QA skew>8°/QA closure/QA chord），全量 366 图基线 preview/qa_baseline.json、复验 qa_recheck.json 对比回归；两处基线歪管（9.2°/8.9°）与补偿链无关，系上述组起步弦线歪斜
- 骑管件撑长（定稿 2026-12）：SUPPORT/FLOW-ARROW 骑直管（垂距 0、不共点、不进链式邻接图）**不剪管线**（开缝方案用户否决：「延长直管段是对的但是要连续的」）——链式开头模型空间扫描 `_plan_rider_support` 给所在直管需求长度 +6mm/骑件（`_RIDER_EXTRA`，共点骑件对只算一次撑长；6mm=符号库归一化 4.5mm 跨度+余量），撑长计入**两遍**链式布局（含 fit=False 分页测量遍）——**工程图不按比例也所见即所得，加长必须参与分页装箱，放不下就正常拆页**（用户明确定稿「当然要参与分页 否则我加长它干什么」；「撑长不计分页、靠 fit 缩放消化」方案已实作后被否决，样图 1000-CATC-12003 撑长 1→2 页是预期行为）；far 端被链式推进推远、下游随动；绘制锚点 `_rider_edge_anchor` 按撑长边两端页位插值 t 落撑长段中部，查不到回退 `_rider_mid`；比例投影模式不走链式→表键残留永不误命中；symbol pass 清 `_RIDER_EXTRA` 防 id 复用、`_RIDER_EDGE` 留给绘制；骑件之间**不加避让**（用户定稿 2026-12：共点对去重只管撑长一次，绘制各锚各点——同点不同类型符号叠画可接受，不沿管错开也不跨向分层）
- MESSAGE 纯标注（定稿 2026-12）：MESSAGE 记录件被 real_components 排除（绘制组件集外）——标注链最末（仪表圈之后）统一 place_label 避让画 TEXT（`$` 拆行）+ 引线到盒边 + 白底垫底，分页由 splitmerge 记录件跟随归页；不占位（不进组件集/分页规划/避让集合，区别于管架/流向箭头）
- 中文文本通道（定稿 2026-12）：cp1252 外字符（GBK 导出的 MESSAGE TEXT 等）双端切 CJK——PDF 端 `_set_font_for`/`_ensure_cjk` 惰性嵌入系统黑体（simhei.ttf 子集嵌入、纯西文保持 Helvetica 版式零影响），预览 SceneItem 存原文 GUI 回放走雅黑（Tk 的 Helvetica 族无中文字形）；字体缺失回退 ？降级保出图

### NTS 自动分页
- 分页优先级定稿：①每页主管线必须是链上连续的一段；②页联合盒不得超过可用窗口；③在最少可行页数下用 DP 最小化各页零件数方差，尽量均匀。主链取生成树双 BFS 长链，小支路整体跟随主链节点；支路自身超窗时拆成独立连续链，主链两侧分别成段。支架等不与管端共点的独立小件跟随最近管线节点并计入件数，不单独成页。多连通组在链式规划入口即按端点共点（model_tolerance）分组，各组独立成链分页、永不共页（PL-31114 主组 p1、孤立小管段 p2 各带 BOM；分组容差严于断连警告的 25mm 阈值）
- 分页规划参数真实来源 = render.py：bom_w=0.24·页宽（show_bom）、title_h=0.16·页高，draw_region 再过 _usable_window（0.82 居中收缩）得可用窗——调试脚本用错窗口会导致归格结果与渲染不一致
- 网格切片（仅链式整件划分不可行时回退）：组件按图面盒中心归格（一格一页，行优先）；跨格长直管在穿越格线处切开；切点 <18mm 的碎段并入邻段（删分界），整根短管（全长不足 18mm 装箱）不切、走组件接续（outs pipe_idx=-1）
- 连接簇整体归页（网格回退路径）：实际相接的组件簇（容差桶+3×3×3 邻域聚类，簇=共享一个连接点的组件集合，非传递闭包）联合盒装得进一格时整簇归联合盒中心所在格；装不下的大簇保持盒中心归格由切管+接续处理。一件组件常属多个簇（弯头/直管两端各接一串），多簇争抢按"移动成本"（需改变盒中心归属的成员数）升序归页且归页即锁定，后续簇 target 与锁定成员冲突整簇跳过——无锁定时后处理簇会把已归页成员拉走（BR3R-30001 立管盒中心距行界 0.15mm 落错格；弯头 68 被含长管 70 的簇以 0.13mm 擦边 target 拉回邻页）
- junction 检测：同簇成员 presence 集不相交的对两侧页各挂接续（pipe_idx=-1），dedupe key=(cell_me, cell_ot, round4 断点)——同点接多件时文字相同，重复挂只叠盒子
- 管架/流向箭头等无连接端点标注件（SUPPORT/FLOW-ARROW）归页跟随最近直管轴的已归格组件（_move_supports：CO-ORDS 投影 clamp 最近轴），并同步挪入该页 comp_ids——page_deltas 点位注册须与 page_of 同源，异源时 REG MISS 回退错位；盒中心独立归格曾致图外漂浮（CWS-30002 SHT2 管架8/9、SHT6 箭头）
- 幻影件形态定稿：变径管 EXIT 对齐断点（anchor_exit——START 锚定符号主体越断点压接缝内侧实线、大端贴缝 BR3S-30001）并 drop_isolated 剔除符号中部 tap 短线；三通/支管台/弯头按实线同款自然腿长 6.75mm 恒定绘制、中心锚断点外侧一腿长（σ 缩放真实几何随断点压缩比漂移 0.7~248mm；TE**/EL** 库缺符号，幻影管件从不命中符号库）；弯头恒定腿长=corner 锚断点外侧一腿长、朝断点腿精确落断点、出口腿保真实投影方向（pmap σ 缩放曾致虚线弯头忽大忽小）
- 幻影对侧断点（_draw_phantom_mate）用 σ 局部压缩比锚定：σ=|page(inboard)-at|/|raw(inboard)-base_raw|，幻影所有点 at+(raw-base_raw)·σ，绕过 offset_nearest 回退——否则接图线歪斜
- junction tag 无 CONNECTION-REFERENCE 时冠 "SEE ISO"；跨页断开后尺寸链穿过管件延伸到对侧，尺寸值变化属预期（如 1328 变 1433=底到总管中心线，1328 仍在切割表作下料长）

### welds
- 联管节 gap 模型空间测量（页空间被 warp 拉大，1/16" 越过 3mm 阈值致本体线压焊点）；焊耦合经焊点派生但中心线须连续
- socket weld 画方括号朝插入件（旧版统一圆点不可辨）；boss 站开根部 0.9mm 焊点；tie band 用 1e-3 容差（1e-6 时螺栓法兰对两半因投影噪声选不同轴、两面杠 60° 成 X）
- 焊点编号覆盖（welds.weld_key / apply_number_overrides）：稳定键 = `uci:{uci}` 优先、缺 UCI 回退 `pt:{x:.3f},{y:.3f},{z:.3f}`（布局/分页无关，跨图稳定）；覆盖表就地替换编号、**允许重复号**、只动覆盖点、空表=纯自动 1..N；编号**不落库**（无 sidecar），经 RenderOptions.weld_number_overrides 透传；预览 render_preview_scene 与出图 render_pcf_files（按 pcf 路径分桶取值）均已接入，PDF 焊点表与 welds CSV 同源 result.welds 同步生效
- 预览场景 weld 标签为三元组 `("weld", 编号, weld_key)`（重复号也能各自定位；PDF 后端忽略标签，出图无影响）；GUI 单击焊点改号，清空输入=删覆盖恢复自动号
- 编号 JSON 批量导入导出：平铺 `{weld_key: 编号}`，文件名 `{stem}-焊点编号.json`，导出 utf-8、导入 utf-8-sig（容忍 Excel 转存 BOM）；GUI 覆盖表按 pcf 路径分桶 `self._weld_overrides`

### 合并出图
- GUI「合并出图」按钮（勾选 ≥2 个 PCF）→ pcf_renderer.render_merged_pdf：load → deepcopy → pcf.merge_documents（splitmerge 现成函数：UNITS-CO-ORDS 不一致报错、料号冲突自动重编号、重建 MATERIALS 段）→ 以合并图为唯一 sheet 建 cont_map → 正常 render_pdf，只出 PDF 不写 CSV/sidecar
- **必须 deepcopy 再合并**：merge_documents 会改写传入文档组件的 ITEM-CODE，而 GUI render_set 按目录缓存整套文档并与预览共享——不拷贝会写穿缓存，后续预览/单图出图带上被重编的料号
- 合并后管线间 END-CONNECTION 声明的对侧就在本图，按「管线直通」画实线连通、不出 SEE ISO 接图块（单文件多管线 test.pcf 同语义）；BOM 同料号自动并数量，焊点编号全系统连续；合并图名 = 首文件-次文件…合并（>3 个截断加"等"）
- 焊点编号覆写：合并图把各文件覆写表按 weld key 取并集透传
- 合并图固定 **A1 横向**（不走出图设置）：_PAPERS 加 a1=(841,594)，render_merged_pdf/render_merged_scene 入口强制 paper="a1"；合并减法定稿（用户）：show_dimensions/show_bom/show_welds=False、PDF 无材料表/切管表/球标、不画管架、剔双写 CONTINUATION 边界客侧副本（同 type+skey+连接点数+逐点容差重合且归属件在本图才剔）；管线配色 _PIPELINE_PALETTE 14 色按线着色，原材料表栏位改画管线图例（PDF 带框、预览无框）
- 合并预览：出图完成后预览画布自动切到合并总显示（pcf_renderer.render_merged_scene，preview=True 纯图面多页场景）；_preview_path 置 None——合并预览无单一文件桶，焊点单击改号禁用（写进误桶会污染单图覆盖表），覆写表并集传入保编号显示与 PDF 一致

### 球标与 GUI
- **GUI 启动用 pyw**（`pyw -3 -X utf8 pcf_app.py`）：py 控制台启动附黑窗，黑窗被关/回收会连带杀 GUI——「打开文件夹时闪退且无任何日志」即此假象，非代码 bug；崩溃取证常驻：main() 里 faulthandler + root.report_callback_exception 写 `%TEMP%\pcf_app_crash.log`（启动清空），UI 泵异常同落盘且回调异常弹窗提示
- callout 单一风格，裸标签靠邻近推断在繁忙图纸/NTS 拉近时失效；leader foot 与邻件锚/焊点留白；切割件标注点中点优先、四分点逃生；垫片/螺栓并入任一端法兰，无法兰单独球标；标题栏标签比值低一级（原有层级），仅值用 _SHEET_FONT 8.0
- 管材球标跳过 CONTINUATION/EXCLUDE 虚线副本：虚线边界管走组件遍历有锚点，同料号键会命中实管 BOM 行，给虚线标项号=假记料（BR3S-30001 虚线上标 3，6→5）；虚线弯头走 _draw_phantom_mate 无锚点天然不标，勿"顺手"统一
- 仪表位号圈在标注链最末统一放置（组件遍历时只收集，画在 callouts 之后、图框家具之前）：随件绘制时避让只见文档序在前的线段（XV 阀体/尺寸线/球标引线画在其后，圈叠上阀体而评分=0 假干净）；尺寸线本体与球标引线不避让已放圈，故圈必须最后画。验证=PDF 矢量扫描气泡圆心 60% 区穿线数（329 圈重叠 13→0）
- 变径「大X小」标签定稿：无引线不能走远——**原位首选 + 小幅左右滑避让**（用户定稿）：_draw_bore_tag 原位（跨向抬 gap）压上可见几何或已放文字框时，沿管向滑 ±8mm×跨向抬 3 档（gap/+2.5/+5，仍贴符号可辨归属）取罚分最少位；压碰判定=墨迹 OBB（_seg_hits_obb 分离轴 SAT，half_len/half_wid 各留 0.5mm 呼吸位）——**标签沿管向倾斜与邻管线常平行，AABB 把平行紧邻线罩进框误报压实、害标签白挪**（OBB 版虚线压碰全清零、残留 4 例均为贴符号本体/所贴管线的正常近邻 ~1mm 间隙）；罚分实线 8/虚线 25（接图幻影虚线单独集 dashed_segments，压上必躲）/压框 30/挪动 0.6·dist+0.3·slide+1.5·抬档；标签画在球标之前（尺寸线后）并登记墨迹框，球标/仪表圈评分避它；旋转墨迹框偏移=实测 fpdf 正角视觉逆时针 y-down，墨迹中心相对基线点 (-cap/2·sinθ, -cap/2·cosθ)
- **等级分界（仅非比例模式，用户定稿 2026-12-15）**：连接件（WELD/BOLT/GASKET/COUPLING）两侧 **PIPING-SPEC** 不同 → 连接件处画垂直管轴短粗横杠（白 wipe 出缺口）+ 两侧完整等级号各贴自己一侧（不写「A→B」整串：17 字符沿管占 17mm 会串起连续尺寸）。检测=_spec_break_sites：从连接件代表点穿过连接件 BFS 深度 3 只收材料叶，最远叶定点轴向、点积分两侧取多数等级，两侧不等才成点；法兰 GASKET+BOLT 按 <2tol 去重。**两段调用**：_draw_spec_breaks 在组件循环后只画横杠并返回任务，_draw_spec_break_text 必须在尺寸线/变径标签之后——早调用 segments 里没有它们的墨迹，避让评分看不见（实测压 4/3/2 与 200X150）。文字评分=实线 8/虚线 25/压框 30 + 沿管/跨向位移罚分 + 出图框 ×40，选中仍出框就整体平移回框内（CWR-39011 的 04BFBA1 曾贴纸边被切）。测宽前先 `_set_font_for`（否则拿到上次字体残留宽）。全语料 366 图 132 处命中（126 图 1 处、3 图 2 处、237 图 0），比例模式实测不出字
- 预览模式跳过球标：`if options.show_bom and not options.preview`——预览不出 BOM 表，项号球标无对照意义（管材切名/材料项号一并跳过）
- 预览旋转文字须与出图同向：场景 rotation 矩阵按 y-down 页面视觉合成 `(cos, -sin, sin, cos)`（fpdf2 自身的 y-up 内容空间矩阵数值直接搬进场景会视觉镜像——变径就地标签/F.W. 预览曾反向即此因）；iso_text 自建矩阵本就是 y-down 约定不受影响
- **预览焊点悬停=本体直接变色（用户定稿 2026-12-12）**：_on_preview_hover 盖 bbox×k 实心橙椭圆（**与本体一样大**——无外扩无下限，outline 不画防 1px 线宽外溢），视觉即"焊点原地变橙"、缩放全程 1:1 跟随本体。弃圈改盖的教训：滚轮缩放把 k 钳位在 min(10.0, ...)，`max(9, 0.9k+3)` 类线性圈径公式在可用区间内变化不足 3px 肉眼无感——预览交互要"随缩放"必须从本体几何 bbox×k 推屏幕尺寸，别用屏幕常数公式
- revision join 容差——未动焊点世界坐标相同（distance 0），容差只消化模型微调；pull-back 容差——地图项自放置，未动 marker 与行差 <1px

### __init__ 本地修改
- BOM 跳无 ITEM-CODE 焊缝；项号/气球固定行序号 1..N（原料号存 code 列）；直管气球标 BOM 项号
- SUPPORT/FLOW-ARROW 优先 .ASC 符号库（SUPPORT-DIRECTION/FLOW 控向，无库回退内置，箭头不进 BOM）；asc_symbols.py 为本地新增解析器（见 symbols/ASC符号格式规则.md）

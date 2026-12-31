---
name: pcf-python
description: PCF_Python 项目速查——模块地图、管线建模定稿规则、ALIAS.asc 符号库同步、PyInstaller 打包 exe、中文一行式提交规范。Use when 用户要求同步符号库、打包 exe、提交代码或了解本项目结构与建模规则。Do not use for 与本项目无关的通用 Python 问题。
---

# PCF_Python 项目速查

PCF → 单线轴测图（ISO）渲染器：`pcf/` 渲染引擎 + ttkbootstrap GUI + PyInstaller 单文件 exe。

## 模块地图

- `pcf/render.py` — 渲染引擎（符号调度、接图标注、尺寸、BOM/切割表、预览 SceneModel 双后端）
- render.py 拆分子模块：`pcf/projector.py`（投影/orient/NTS warp/局部 shear/最近点回退——渲染与页面测量共用）、`pcf/chain_layout.py`（链式布局与闭环补偿）、`pcf/dimensions_draw.py`（尺寸链规划与绘制）、`pcf/symbols_draw.py`（组件符号绘制）、`pcf/sheet_tables.py`（BOM/切管表/图框/标题栏）、`pcf/draw_geom.py`（Vec2/Vec3 与几何工具、碰撞评分原语）
- `pcf/sheetpack.py` — NTS 1:1 自动分页规划：链式连续区间 DP + 长支路分解 + 均匀分配；网格切片/切管作异常回退（见「NTS 自动分页」节）
- `pcf/splitmerge.py` — 分页执行：按 page_of 拆文档、短管跨格接续、_orig_idx 打标继承
- `pcf/continuations.py` — 接图点判定：**纯声明驱动**，每条 END-CONNECTION-PIPELINE = 一个接图点（CO-ORDS=坐标、CONNECTION-REFERENCE=名字），无几何匹配
- `pcf/asc_symbols.py` + `symbols/ALIAS.asc` — Isogen .ASC 符号库单源（315 符号，先到先得）+ 阀体→阀柄 skey 厂商配对
- `pcf/skeys.py` — 分类/连接语义 + mirror 权威表（mirror_from_skey：skeys.json symbols 段，源 Smart3D SystemMaterialData.xml，0=none/1=flow dependent/2=reducing/3=flanged end；先精确后 `**` 通配，缺表 None）
- `pcf_renderer.py` — CLI 批量渲染与 GUI 预览适配层（render_set 按目录缓存、作用域=目录本身非递归；render_pcf_files 批量=续接严格作用域+输出镜像输入目录；render_merged_pdf 合并出图）
- `pcf/editor.py` — **管线建模数据层**：元件库 components.db（bore_table/sets/sizes——库只存尺寸；另有 bolts 螺栓表：孔径→料号/螺母长/外露长）+ 等级库 specs.db（specs/spec_refs **声明式引用：类别+压力等级+口径范围，不绑元件套**；**整库唯一绑定元件库**（2026-12-30 定稿）——绑定名存 meta.comp_lib（导入期首次访问自愈落定：首个引用行 lib→构造 comps→「默认」），旧库（行带各自 lib）自愈归一+按（等级，类别，等级）去重；**UI 无改绑入口**（等级管理只读显示「取自元件库」；删元件库→绑定悬空展开为空，重建同名元件库即恢复），选料=「类别+等级匹配声明」∩范围只解析绑定库，库内新增同类别同等级料号自动进等级）+ 放置模型（ChainItem/ChainCap/build_chain 逐件几何重放+校验，ChainError 中文报错）+ 会话自动保存纯函数 chain_to_json/chain_from_json（全字段快照，缺字段落默认旧档兼容）+ 柄转角编码 direction_text/direction_turn（UI 填角度→DIRECTION 六向名/A a B 语法，见建模定稿）
- `pcf/writer.py` — **建模链→合成 PCF**（build_document/save_chain）：类型名映射、双 EP、_auto_welds 自动焊（两边可焊才有焊点）、_auto_bolts 法兰螺栓、TAP-CONNECTION/END-POSITION/SUPPORT/MESSAGE/MATERIALS 段
- `pcf_app.py` — GUI（管线清单勾选出图、合并出图、矢量预览、单击焊点改号 + 编号 JSON 导入导出、**管线建模面板**——builder 闭包 st["items"] → make_chain → build_chain → build_document → 预览；**会话自动保存**：save_autosave 挂 refresh() 尾随+关窗协议+generate 成功后，落 %APPDATA%\PCF收集\builder_autosave.json，重开询问恢复）
- `PCF收集器.spec` + `version_info.py` — PyInstaller 打包配置与版本信息

## 符号库同步（vendor 更新 BSF.asc 后）

1. vendor 源：`d:\Users\jiazheng100002\Desktop\新建文件夹 (2)\BSF.asc`（勿动源文件）
2. 复制为 `symbols/ALIAS.asc`；项目根 `_prev_keys.json` 存符号全集基线（不在 symbols/ 下），同步后对差集即新增清单，更新基线
3. 回归仅在用户明确要求时跑（见下方流程规则）

## 打包 exe

```bash
PATH="$HOME/upx:$PATH" py -3 -m PyInstaller "PCF收集器.spec" --noconfirm
```

> PATH 注入必须带上：裸跑命令会静默跳过 UPX（构建日志无 UPX 字样即漏了）

- onefile → `dist/PCF收集器.exe`；symbols/ 目录、ttkbootstrap 全量已随 spec 打入；pymupdf/fitz 显式排除
- 换 Python 环境必装全套：`py -3.x -m pip install ttkbootstrap openpyxl pillow fpdf2 pymupdf pyinstaller`（fpdf2 是 render.py 惰性导入，漏装则 exe 启动正常一出图即 ModuleNotFoundError）；镜像卡死换清华源
- UPX：当前机（jiazheng100002）无 upx，直接打包 ~23.5MB 功能无损；旧机 jiazheng 曾在 `C:\Users\jiazheng\upx\`（无 UPX 27.9MB、有 22.4MB）
- 版本号在 `version_info.py`，升级时同步四处 filevers/prodvers 与 `pcf/__init__.py __version__`（关于弹窗读后者）

## 流程规则（用户定稿 2026-12-10）

- **全量回归与 git push 仅在用户明确要求时执行**——平时改完直接提交 + 按需打包 exe
- 冒烟/小样本自测不受此限，但别自行扩大到全量
- 建模冒烟基线（全 PASS）：`for f in tap support note spec_flags rootconn auto_weld tee_leg3 auto_bolt types8 types8_render autosave autosave_gui direction_turn; do py -3 temp/${f}_smoke.py; done` + 探针 `py -3 temp/{delete_cascade_probe,writer_endseq_probe,direction_turn_probe}.py`；翻译缺口 `py -3 temp/i18n_check.py`（tr(变量) 16 处为已核对误报，多为 tr(ALL_SPEC) 模式）
- GUI 测试取二级弹窗：**ttkbootstrap.Toplevel 全部挂 root 命名空间**（路径 .!toplevel2 非 .!toplevel.!toplevel2）——按 `root.winfo_children() 过滤 Toplevel 取[-1]`，不能按父弹窗 w.winfo_children() 找；隔离环境冒烟模板：`TMPD=$(mktemp -d) && APPDATA="$TMPD" py -3 - <<'PY'`（临时 APPDATA 防污染真实库）
- 出图回归（9 样本）：`py -3 temp/regress_alias.py temp/regress_checkNN` → `py -3 temp/cmp_pdfs.py temp/regress_base2 temp/regress_checkNN`（BR3S-00002 1 异=DIRECTION 柄转预期修正，用户已认可）；语料在 `C:\新建文件夹\童轶苓`

## 提交规范

- 中文一行式 commit message，聚焦"为什么"；只 `git add` 具体文件，禁止 `git add -A`
- `.gitignore` 已覆盖 preview/、dist/、build/、__pycache__/、*.pdf、.screenshots/
- 深层定稿规则记下方「定稿规则总账」，project_memory 只留当日进展

## 定稿规则总账（只记现行结论）

- **总纲·所见即所得**：图面**事实层**不能无中生有、不能歪曲事实——表现形式（不按比例、链式摆直、示意画法、档位撑长）可随便改造；接头/焊点画在模型声明位置、方向与配件与管段都不发明。**数据缺陷不改程序迁就**：PCF 数据本身的问题（错位/缺段/伴随记录端点交叉）如实呈现、不打渲染器补丁

### 管线建模（editor/writer/builder，2026-12-25~29 分批定稿）
- **架构链**：builder 闭包 `st["items"]`（ChainItem 列表）→ `make_chain()` → `build_chain()`（几何重放+端口对接白名单校验）→ `build_document()` → 预览/出图；预览走 `save_chain(include_notes=False)` 剥注释。建模 UI 交互全经 `self._builder_api` 字典桥（replace/set_leg/set_flags/delete/pick_end/olet_menu/support_mode…）
- **类别注册表**（editor.py 顶部，新类别四处同步）：CATEGORIES（含 COUPLING/PIPE-FIXED/TEE-STUB/INSTRUMENT/MISC-COMPONENT——仪表/杂项=直通占距件语义同阀门，缺省 SKEY 空=引用行配）/CATEGORY_FIELDS（INSTRUMENT 含 bore2/branch_conn/m_len）/DEFAULT_SKEYS（TEE-STUB=TESO；COUPLING/PIPE-FIXED/INSTRUMENT/MISC-COMPONENT 空=不兜底）/REDUCING_CATEGORIES（含 COUPLING）/END_CLOSED_CATEGORIES（FLANGE-BLIND/CAP）；build_chain 的占距 thickness≤0 校验列表要同步
- **出腿变体类型名**（writer）：VALVE+leg=angle→`VALVE-ANGLE`、INSTRUMENT+angle→`INSTRUMENT-ANGLE`（双 EP 异径 EP1 大端+CENTRE 拐点）、INSTRUMENT+tee→`INSTRUMENT-3WAY`（三 END-POINT+CENTRE，语料无 BRANCH1）；SKEY 兜底 AV\*\*/CA\*\*/S3\*\*；放置按 skey 前缀自动判腿（VA/CA=angle、S3=tee）；`from_document` 变体归主类入库（leg 是放置参数不入库）
- **REINFORCEMENT-PAD**：OLET/TEE-STUB 属性框勾「补板圈」（ChainItem.pad/pad_weight）→ writer 跟随挂件占号写独立组件（MASTER=挂件号、CO-ORDS+宿主径、MATERIAL-LIST EXCLUDE 不进 BOM、CONTINUATION、WEIGHT）；渲染 SUPPORT 分支拦截画支口方向半月弧
- **END-POSITION-OPEN/CLOSED**（writer 顶层块、无组件号）：开放端 OPEN（起点物理开放+open_ends 端点；管口/接图线 cap 占用的端不写——END-CONNECTION 已表达；挂件贴主管中心不是端）；CAP/盲板端 CLOSED；语料序 END-POSITION→END-CONNECTION
- **预览驱动三入口（2026-12-30 定稿「都从预览里上，不加到面板里」，面板 ⛰放支撑点/☆放TAP 复选框已删）**：①预览**点直管段**弹统一菜单（pipe_menu）——挂支管台（选料列表 OLET/TEE-STUB 候选级联，点击位置沿管仿射投影预填挂点距离 askfloat）/加支撑点（投影距离进属性框确认）/放 TAP（arm_tap armed）/属性/取消 TAP（armed 时）；②**点支管台零件**弹菜单（olet_tap_menu）——根部放 TAP/属性；③面板「放置」不再承担挂件（选 OLET 提示去预览）。armed 态 `st["tap_active"]=(宿主序号, 挂点距离)` 元组（删件级联时宿主序号前移重绑定）
- **TAP 连接**（磨平焊接，2026-12-30 宿主放宽）：放置**限直管/定长短节**（选料类别，弯管拒）→ ChainItem.tap_host（宿主=**任意有中心点或直管的已放件**：支管台/三通短节=根部 centre、直管=沿轴 tap_pos（夹紧 0~管长）、其他中心件=中心点；方位角=转角框绕宿主轴）+ **tap_conn 引出端面码**（arm_tap 时 askstring 弹输入 PL/BW/SW/SC/THD/FL 等，默认 PL=语料实测唯一值；写 CO-ORDS 行尾）→ writer 写 TAP-CONNECTION（CO-ORDS=实际挂点+口径+端面码；连接由记录声明不放焊）；级联删：宿主删→TAP 引管删→引出链删
- **支撑点**（2026-12-30 定稿「全走预览菜单」）：**属性框支撑点区已删**（set_flags 无 supports 参数、_builder_api 无 caps 桥）；添加=预览点直管→菜单「加支撑点」→ 六字段小窗（位置预填点击投影夹紧 0~管长/SKEY/料号/描述/方向/重量）确认即 st["caps"] 直加+refresh()；删除=同菜单「删除支撑点」级联（该管 support caps 逐条直删）；CENTRE 类件（弯头/三通/OLET 挂点）锚中心不可选位；writer 写完整 SUPPORT 记录（CO-ORDS+口径+SUPPORT-DIRECTION+NAME+MESSAGE/TEXT 注释内嵌）
- **会话自动保存**（2026-12-30「没建完关闭再打开不丢」）：save_autosave 挂 **refresh() 末尾**（一切链变更必经）+ **WM_DELETE_WINDOW 关窗协议**（兜底规格组等纯 UI 值）+ generate() 成功后；存档=%APPDATA%\PCF收集\builder_autosave.json——UI 会话值按**字符串原样**存（ref/起点 N/E/EL/首段方向 ΔN/ΔE/ΔEL/等级名/元件库名/等级库名/规格组/支管转角），items/caps 走 chain_to_json **全字段快照**（恢复不依赖库在不在）；打开时询问恢复→确认才切库名（库已删留当前库）；恢复只回填当前动态键集∩存档规格组键；**空链也落盘=自然作废旧进度**（「清空」后/选「否」后下次不再问）；坏档 ValueError 弹「存档无法读取」丢弃
- **柄转角**（2026-12-30 定稿「UI 填角度，程序算 PCF 写法」）：DIRECTION=手柄绕阀杆（SPINDLE-DIRECTION）自转后的指向，渲染端取**垂直阀杆分量**做手柄横杆、与阀杆同值=占位落默认顺管；属性框对 **VALVE 且 stem_dir 非空**只收「柄转角(°)」数字（direction_turn 反解回显，同值占位/空/非法=空），保存走 direction_text(stem, 管轴投影, 角)编码——h 落世界轴写六向全写名，否则轮盘平面（⊥阀杆）两轴按「竖直>南北>东西」优先取 A 编成 `N 45 W`/`U 45 E` 角度语法（语料 66 值两形态对齐）；空/0=不写行=默认顺管；仪表/无柄阀保留文本下拉兜底
- **轴序对齐**（2026-12-30 修正「ΔN/ΔE 标签与实际轴向错位」）：链内/CO-ORDS 是 (x,y,z)=(东,北,上)，make_chain 组装时 **N→y、E→x**（此前 sn/se/sdn/sde 直进 x,y 曾致 ΔN 落东轴）；起点 N/E/EL 与首段 ΔN/ΔE/ΔEL 同一换序；自动保存存的是 UI 原字符串，旧档（轴序修正前）恢复后北东意义对调
- **建模保真度对拍（2026-12-31，temp/fidelity_probe.py 自动照建 7 张语料+gap5_smoke）**：规整图可 **1:1 重建**（SC-00400 EP 误差 0.7mm、像素差 0.82%）。**五真缺口当日补齐**（BOLT 需库表=数据依赖不算）：① **斜支口**——ChainItem.branch_tilt（支管倾角，0=⊥主管；非 0=朝链前进向倾斜，S3D 立管焊接三通支口斜向形态；`_branch_vec` 统一入口：TEE ref_leg 1/2/3+OLET/TEE-STUB+三通式阀仪表 7 处共用），补后 PL-12001 重放误差 4013→272mm；② **TEE 主管不对称**——ChainItem.c_out（出腿长，0=对称；仅 ref_leg=1 生效，69/1314 实测形态）；③ **FLOW-ARROW**——writer 把 flow 值**双写**（件上 FLOW 行管 FLOW=2 符号镜像+独立 FLOW-ARROW 组件锚件中点供渲染画箭头，SC 像素差 1.43→0.82%）；④ **接图边界焊**——ChainCap.weld（挂接图线时询问；写 WELD 双 EP 共点 MASTER=所属件）；⑤ **端点纯声明封死**——ChainCap kind="closed"（端点菜单「■ 封死端」，写 END-POSITION-CLOSED 不写 OPEN，不必放实体 CAP/盲板）。属性框 TEE 加「支管倾角(°)/出腿长(mm)」两行（set_flags 扩参）。非缺口：VE/VT 残留 ~160mm 误差=对拍器链行走对三通式仪表未达（建模 leg=tee 可建）、BR4S 断链=对拍器 walk 限制（OLET 中继+多支管需手工分链）
- **扩拍罕见形态（2026-12-31 全语料 9665 PCF 扫描+6 张非回归样本+34 张分层中位样本共 47 张对拍）**：⑥ **非 90° 弯管已修**（ChainItem.bend_angle：0=90°，语料 BEND ANGLE 45°=288 条/任意角 68 条；腿长 R·tan(θ/2)；**顺修现存 bug**：writer BEND ANGLE 写 turn_angle×100 而旧 build_chain 存的是方位角、仅 90° 巧合对——现 turn_angle=弯曲角；属性框弯管行「弯曲角(°)」走 set_flags；DWC-31156 对拍像素差 0.18%）；⑦ **Y-PIECE-FITTING 未支持**（Y 型件全库 1 条+BRANCH2-POINT 8 条——渲染消费但建模无类别，极罕未修）；⑧ **夹套管 END-CONNECTION-JACKET 未支持**（1 个项目 34+4 条，渲染不画=PCF 完备性缺口非图面）；**焊数多差**：S3D 空码端不焊 vs 建模管类默认 PE 端面判焊（管选料端面配空即对齐——等级库端面配置层）；WELD-ATTRIBUTE1-4/WELD-REMARK/ATTRIBUTE9/181-199/SLIP-PLATE/STATUS/裸 TRACING 渲染全不读（非缺口）。**34 张批量结论**：建成 27（像素差 0.36~4.43%、中位 2.10%）——**未再发现新功能缺口**，剩余差=①对拍器自身限制（深分叉链走 5 张崩+挂点投影 2 张；建模功能可建）、②已定性形态差（BOLT 库表、焊数端面配置）。对拍器教训：链首不能选封死类件（CAP/盲板端拓扑占用）、ref_leg=3 首件支口勿再开双支管、OLET/TEE-STUB 走 _attach_hosted（CENTRE 投影宿主+on_branch 支管子链）、管线号含 \\^ 等字符须清洗文件名
- **零件注释**：ChainItem.note → writer 紧跟该件写 MESSAGE（锚点=零件点下偏 95mm，语料摆放惯例）；预览剥除
- **规格组**（2026-12-29 动态化 + 2026-12-30 零件级定稿）：`spec_group` 形状=`{KEY: value}` 动态字典；**面板字段集**=图框设置各幅面 title_fields 键并集**排除七图级常驻键**（PROJECT/JOB/DRAWING NO./LINE/DATE/SHEET/REV；空图框回退四 SPEC 种子），值=管线默认（管线头+每件同写，空值不写行）；**本件规格** ChainItem.spec_overrides（属性框**固定三键 INSULATION/PAINTING/TRACING-SPEC，与面板动态字段集处理不同；PIPING-SPEC 不列——该件属哪个等级由绑定库与管线定，无数值可改**；语义=零件自己的属性非覆盖管线头——两级独立互不修改，空=与管线默认一致；**组件行键集=管线默认 ∪ 本件覆盖**——只覆盖的键也写行）；**INSULATION ON 无独立开关**（2026-12-30 定稿「选了自动带 ON」，ChainItem.insulation 字段已删）：该件生效 INSULATION-SPEC 非空（管线默认或本件覆盖，字面 None 也算有值）→ writer 自动附写裸 INSULATION ON；候选列表 render_settings insulation_specs/painting_specs/tracing_specs（**建模面板「规格候选...」弹窗逗号分隔配置、settings.json 持久化，2026-12-29 自出图设置迁入建图侧**）→ 保温/油漆/伴热 SPEC 在面板与本件规格区渲染成可编辑下拉（Combobox **postcommand 每次展开重取**：候选编辑/换等级库即时生效，`_builder_api` 桥 spec_cands）；**PIPING-SPEC 不配候选**——面板恒实时取当前等级库等级名（`specs.specs()`，换库即换候选）；面板字段>8 键时规格组经 `_scroll_rows`（pcf_app 模块级）收进 Canvas 滚动子区——弹窗不再无限长高，提示行/候选按钮钉在滚动区外
- **支口端面 branch_conn**（2026-12-29 复查补）：MaterialItem 字段+sizes 表列（旧库 ALTER 自动迁移）+表单下拉（TEE/INSTRUMENT）；writer TEE BRANCH1 与 3WAY 第三 EP 优先用（空=主端码）；导入按 TEE BRANCH1 尾码/3WAY 第三 EP 尾码提取（语料实测主端 FL×支口 SW 异码）
- **导入回读**（from_document）：变体归主类；INSTRUMENT-3WAY 支径=第三 EP（EP1/EP2=直通同径）；TEE-STUB 宿主径=过挂点（距段≤1mm）同管线直管推断（语料 CENTRE 无尾随宿主径），推断不到跳过——**不得用支径冒充宿主径**；角式变体占距=拐点两侧较长腿
- **三级分层定稿（2026-12-30 终版「材料等级怎么全变成料号了」纠偏）**：**等级名=材料等级 PIPING-SPEC**（导入 agg 键首维 grp=`mi.piping_spec or set_name`——PCF 无 PIPING-SPEC 头回退料号）；**声明行压力等级 rating=料号**（from_document 尾部 `m.rating=m.item_code`——PCF 语料**无** RATING/PRESSURE/CLASS 属性，8 份 344 条实测）；**套=料号**（set_name=code，跨文件/跨材料等级归并同套、尺寸后导覆盖先导）；PIPING-SPEC 同时入 piping_spec 列存档+作等级分组维度（**不再只存档**）；展开去重键统一 **(rating,类别,主径,支径)**=每压力等级内口径唯一（功能件并列取消，item_code 字母序最小胜出；同料号同口径不同 root_conn/angle 仍拆行=实物不同）；法兰 FLANGE N 占位名**废弃**（root_conn 列保留）；元件库弹窗**无「全部」视角**（类型恒选中默认 PIPE、等级 tab 只出该类型实际等级+未分配页；空库零 tab 时 `nb.select()` 返回空串 `tab("")` 越界——先判 tabs 再校正+var 直写同步，trace 两跳收敛）
- **SpecsLibrary 构造必须 keyword 传 path（2026-12-30 崩一整天的事故根因）**：签名 `(comps, path, name)`——远程挪 comps 到首参后 GUI 5 处调用点仍按位置传 path 字符串→comps=str→add_ref 访问 `comp_lib`（`self.comps.lib_name`）AttributeError→**导入侧 try/except 吞掉只 fail+1**→件和等级照建、声明一条没写（表象「等级库不导入零件」）——位置参数语义翻转类 bug 的教训：**跨模块构造调用一律 keyword**；GUI 导入链已验证：空库→8 份→123 件/2 等级（04CBBA1）/22 声明/27 零件全通
- **螺栓表「导入」归组（2026-12-30）**：导入 BOLT 收集 `table=tr("导入")` 自动建档——原先落未分组（空表名）不在任何命名表→等级引用弹窗表下拉空、不可引用；等级→螺栓表引用（spec_bolts 按口径范围圈表）**只能手工登记**（程序无法自动判断哪个等级用哪张表）；bolt_lookup 建链时法兰按口径命中引用行→按法兰孔径查行得料号/螺母长/外露长
- **复查修复铁律（2026-12-29 十四项）**：①`delete_at` 级联种子=host/tap_host/支端子件+TAP 引管的主管延续；级联项**全体子件**级联（原只级联支端链→延续管 parent 悬空错挂链报错）；caps 重建必须 `_dc_replace`（手工重建 ChainCap 丢支撑字段）；tap_active 序号随删修正（被删清空/前移）②TEE-STUB 的 TESO 形状符号**不走 skey 尾码推导**（SO→FL 误判→支管口焊全漏）→归 _DEFAULT_BW_CATS 默认 BW；OLET 语料尾码（WTBW/HCSW）是真实端面不例外③**角式件（leg=angle）EP 端序不翻转**——build_chain 角式几何 p1 恒=进端，flip 无意义，writer `_flip` 排除角式（否则 EP1 大端落到 p2 出端几何/数据错位）④COUPLING/角式仪表变径端序在 `_ref_fits`/`_end_bore`/writer EP 三处同步（角式出端恒小端）⑤TAP armed 限直管类别防脏链⑥属性框 `replace_at` 全类别分支（曾整段死代码挂在 set_leg 的 return 之后——插入函数要查不可达代码）⑦属性框角度读取/赋值分派 INSTRUMENT 出腿（angle=链转向/tee=支管方位），S3 仪表启用转角框默认 0
- **螺栓数据链（2026-12-29 定稿，「添加螺栓」功能数据准备，writer/render 未动）**：法兰类（FLANGE/FLANGE-BLIND）尺寸行三字段 bolt_holes（一组螺栓数）/flange_thickness（**法兰盘厚度=纯螺栓夹持计算用；占距 thickness=元件总长，两不相干**）/bolt_hole_dia（孔径→决定螺栓规格）；WA 对夹端面（只一组螺栓贯穿）元件经引用行 bolt_ref 指参照法兰压力等级（仅端面 FL/WA 启用，其它端面提交强制存空）；元件库 bolts 表=孔径→料号+螺母长+外露长（同孔径重录=改料号），**PCF 导入自动积累**（BOLT 记录 BOLT-DIA+BOLT-ITEM-CODE，冲突以后到为准）；螺栓长度公式=2×盘厚+垫片厚（GASKET 占距）+对夹阀宽（WA VALVE 占距）+2×螺母长+外露长
- **引用声明式（2026-12-29 定稿，用户口径「元件套概念已经没有了 直接利用口径范围 从压力等级里获取元件」）**：spec_refs 不绑 set_id，声明=（类别+压力等级+口径范围+端面+SKEY+描述+bolt_ref），判重键=(等级,类别,rating,lib)；members_for_spec/allowed_bores 按 `category+rating 匹配声明 ∩ covers(bore)` 遍历 lib.items 过滤；旧库旧行（绑套）在 spec_refs() 读取时按 set_id 回填类别/等级并落库（**lib 一并归一化**——旧行 lib='' 与新声明 lib='默认' 判重不同键会产生重复行）；导入聚合：同（材料等级,类别,rating=料号,conn,skey）合并为范围 [实测min,max] 一条声明（**导入时元件库弹窗顶部「等级库」下拉必须选中目标库，specs=None 只进元件库不建声明**）；引用弹窗两级声明（类型→压力等级，自动选第一个实测等级；编辑「未分配」声明保持不被改写）；等级管理布局=库行只放库、等级行放等级操作、引用/螺栓表按钮紧贴各自列表，两表均 Ctrl/Shift 多选批量删除（>1 条确认，按当前等级视图隔离）；**声明树零重复自证**：数据层 spec_refs/members_for_spec 按（类型,料号,范围,端面,SKEY）聚合无重复——界面看到「完全相同的行」= 套分组残留（已治，清空重导自愈）

- **系统性审计修复（2026-12-31 晚，五路审计 temp/audit_probe.py + temp/fix_verify.py 13 组断言）**：**预览点零件序号**——渲染 tags[4] 是文档 real_components 序号（自动焊缝/螺栓/流向箭头/补板/支撑占号）≠ 链 placed 序号，`_builder_placed_of_item` 按 类型+接口点集 回映射（属性/阀柄循环/根部 TAP 原会错位）；**writer**：边界焊口径=支口取支径/起点取首件入端/主端按端序（原支口取主径、起点恒 0）；`on_branch` 接图线不盖 CONTINUATION（原整件被渲染成边界副本）；支口焊/端面校验取 branch_conn（空回退主端码）；ecc_drop=0 不写 FLAT-DIRECTION；**build_chain**：弯头/弯管角度越界（含 180）显式 ChainError（原静默吞 90°）；挂件宿主同走 `_branch_vec`（tilt 生效）；cap_point owner 越界 ChainError；**库/等级**：rating 统一 strip().upper()（存/读/比较 SQL 用 UPPER(TRIM()) 兼容旧库）；add_ref/update_ref 校验 min≤max 与（spec,cat,rating）重复；`_normalize_binding` 先按 set_id 回填类别/等级再去重（原空值同组互删=一等级绑多套丢绑定）；导入库绑定不一致不写声明；ALL_SPEC 空等级库回退全元件库+去重键补 rating/root_conn；bore_table 种子 meta 标记只播一次（删空不复活）；删库失败保留清单条目并报错（原静默残留）；bore_value 剥左全角引号/拒负值；英制显示 `display_text/range_text(unit)` 走 bore_label；add() 全部数值列 isfinite/非负校验；**建模 UI**：属性框 `grab_set` 模态（防删件后 idx 漂移写错件）；set_flags 非法数值告警留窗（原静默关窗）；弯管半径非数字/负告警；`_cap_on` 排除 support（原封死端/删装饰误伤支撑）；`_builder_open_end_menu` 关窗守卫；封死端不进 ends_cache（`ends_all_cache` 仍留标记供删装饰/测距，不可续接）；clear_all 清 tap_active/measure；close_builder after_cancel 防抖；坏档 items 非 list 不崩。**保留设计（非 bug）**：口径范围按大端口径（变径小端/支径不受约束）；ref_leg=2 支管转角基准随反向轴；BEND 的 CUT-PIECE-LENGTH=用户下料长；BOLT 缺 ERECTION-ITEM/GASKET 缺 MASTER 属语料形态差（渲染不消费）；导入 O(n²) 性能未优化

### 符号镜像（mirror）与角式仪表
- mirror 权威表（skeys.json）：1=flow dependent（FLOW=2 时 flip_x 按跨距中点整符 X 轴镜像，内置流向箭头反向；FLOW 0/1/3 不翻）；3=flanged end；2=reducing（轴向按孔径翻转未实现，RE** 偏心已有 ecc_dir 镜像）；缺表回退族名启发式（CK/VTM）
- 角式仪表（INSTRUMENT+CENTRE-POINT+≥2 END-POINT）**按腿盖章**：每腿盖一次单三角符号，START 锚腿端、锥顶钉 CENTRE；折返画法只对真拐点式（中心离 EP 连线 >1mm）生效，SV**/II** 直通仪表走常规 2pt
- 阀柄存在性 = skey 柄配对（_OP_PAIRS）∧ SPINDLE-DIRECTION 字段，**缺一不画**；角式仪表柄锚拐点 CENTRE、普通阀锚 EP1
- 拐点件（INSTRUMENT-ANGLE/角阀 AV**）链式摆位同 ELBOW corner 口径（拐点=入口+din×6.75、出口腿=拐点+世界轴向×6.75）；折返分支不 POP（腿端/拐点直接取链式位）

### 续接严格作用域与输出镜像（定稿 2026-12-19）
- **续接/邻图只找同文件夹**：cont_map/neighbour_docs/docs 按文件所在目录分组建表（串行与并行 worker 同口径），**同名 PCF 不拒批**；预览 render_set 作用域=目录本身（非递归，_folder_stamp 只看本层）
- **输出镜像输入目录结构**：`_output_subpaths`（relpath 换 .pdf）——GUI 传 mirror_root=扫描根；CLI 目录参数按参数根镜像（顶层平铺兼容旧行为）、散文件平铺；_render_write_all/系统图路径自动 mkdir；GUI 行 pdf 预估路径与 stale 检查同步
- **跨目录引用警告分层**：对端在本批其他文件夹 → 批量层警告；对端不在本批（悬空）→ 留给渲染端既有逐点警告（known_global=全批 stem+管线号判定）
- 合并出图仍落扫描根 drawings/ 平铺（合成图无唯一归属目录，图名来自内容不与单线输出同名）

### 双写边界副本画法（CONTINUATION/EXCLUDE，定稿 2026-12-19）
- `cont_copy = is_continuation_copy() or material_excluded()`——**整件黑虚线 0.2**；EXCLUDE 是距离拆分导出的客侧副本标记（管/弯头/三通带 CONT，法兰/垫片/螺栓/焊只带 EXCLUDE）
- **端口符号不画不虚化**：SWF 承插块/FLSO 端方块/垫片邻件方块对副本一律跳过——端口标记属归属侧实体，副本贴=双贴
- 口径同步纳入 EXCLUDE：邻图幻影 UCI 去重（_neighbour_mates）、接图省略示意短管（_has_boundary_geometry；OLET/TEE/CROSS 本就不看标记——支管台落接图点即「线在对面」信号）、合并/系统图剔客侧副本（_merged_subtract）、FLSO 配对/坡度/等级分界/变径标签/仪表圈标注跳过
- BOM/球标/切割表/焊表跳过不变（welds 边界焊不编号不进表）；支管台别图分支不出裸腿（_olet_branch_connected）

### 设备管口（NOZZLE）
- 端面码表：FTE/MTE/BE/法兰族（\*FE 结尾）/FFNF/RFNF；CONNECTION-REFERENCE=[口径][单位][端面][压力等级]——**MM/IN 不是端面、Undefined 是压力等级**，端面取第一个非单位字母 token
- 符号映射：法兰族（\*FE）→NZFE 法兰面；其余→NZWS 平颈，不默认法兰面；TH 六角与管口无关
- NZ 几何：EXIT=法兰面、START=设备侧颈端（远离管线不叠画）；gap>1mm 画虚线连接段
- 管口贴端点（gap=0）管向 fallback 区分拐点式件：直件用两端连线；**角阀/角式仪表两端连线是对角线**——centre 离两端连线 >1mm 时 u 取"端点→拐点"腿轴向

### 管架与符号库
- 管架选线：优先世界距离≈0（真立管）的管段再按页面距离；候选含弯头/三通腿
- 管架 SKEY 语义：01HG/空=承重、ANCH/GUID/SPRG/HANG；.ASC 方向模式（501 尾参）：0=顺管、2=UP/DOWN 翻转、3=三轴六向
- 符号库优先（START→eps[0]、EXIT→eps[1] 双点仿射），手绘仅回退；SAFETY-DISC 必须画官方符号，普通垫片不画并父标；WT 支管台=主管中心→支管端对齐
- drop_isolated（_draw_symbol_2pt 默认开）：孤立腿里只剔竖直短杠（长≤250 符号单位、中心在 x 中带 15%~85%）的 tap 指示线；横线/斜线/长线是符号本体不剔
- 法兰常误导出为 COUPLING，符号派发兼看 description，BOM 只用 classify()
- 空符号（有意不画）≠查不到回退手绘：_BUILTIN_EMPTY_SYMBOLS（TESO）、_skey_draws_nothing 缓存判定、退化保护**之前** return；TEE-STUB 双写挂点：BRANCH1-POINT 经 point_offsets 吸附主管 CENTRE 页面位
- **挂点焊三态**（定稿 2026-12-18「按支管口一侧算」）：只看 BRANCH1 侧显式 WELD 记录——本图有=实心 dot；邻图有=空心描边环 r=0.7 w=0.2（无编号不进表）；全套没有=不画。双写两条当一个算（CENTRE 侧跳画、BRANCH1 画实心）；虚线示意焊已废
- 阀柄独立 skey 归一 START=(0,0)，+X 旋到 SPINDLE-DIRECTION 投影、+Y 旋到轮盘平面内管轴投影
- **焊点标签官方类别表（定稿 2026-12-24 三步收敛：文本判据→尾码匹配→「现场焊的skey 还包括很多 SW2 WSD WSSR XX」官方表）**：`weld_label_from_skey(skey)`（welds.py 导出，render.py 幻影 X 共用）——**精确表**：ERECTION 现场族 SW2/WS/WST/WSD/WSSP/WSSR/WSST/XX/XXD + OFFSHORE 海上族 WO/WOD/WOF/WOFD/WOFT/WOSR/WOST/WOT/WVST →**FW**；field-fit 族 WF/WFD/WFST/WFT/WMF/WMFT →**FFW**；表源 = S3D `SystemMaterialData.xml`（DrawingsIsometric/Alias/Core Components）焊点段 Category 属性。**兜底**：W 前缀看核心字母（S/O→FW、F→FFW、W/M→SW），WM 斜切族（规范 p106 WM/WMS/WMO/WMF）类别字母在第 3 位；XX 前缀→FW；无 SKEY→SW。**尾码匹配已弃**（endswith WS/WO/WF 会漏大半变体：WSD 尾 SD、WSSR 尾 SR、XX 无 W）。文本判据更早已删（描述全空、ATTRIBUTE3 是探伤码）。explicit 与 gap coupling 两分支同口径；`erection_mark = label != "SW"` 同源。验证：38 判定用例全过、语料+Downloads 零变化
- **ERECTION 焊点大叉 X（定稿 2026-12-24，用户确认「现在对了」）**：判据 = `weld_label_from_skey(comp.skey) != "SW"`（官方类别表，welds.py 导出、render.py 幻影共用）。**几何（终案 f53be0e）= 符号式轴测投影**：本地垂直等臂十字经 **(u,v) 基映射**——u=`_nearest_pipe_run_dir` 管向、v=`_across_v` 跨轴投影（单位、与 u 非正交典型 120°），X 沿对角线 **u±v** 画（k=1.5、笔画 0.2 细线——2026-12-24「大叉搞成细线」，幻影同粗、record=False）→ 页面上**恒垂直（|u|=|v| ⇒ (u+v)·(u−v)=0）但两臂不等长**（|u+v|:|u−v| 典型 1:1.73 → 3.0/5.2mm），叉体绕管对称、与管件符号同族投影观感；跨向退化回退页面垂直等臂。**教训（四版迭代才收敛）**：用户「投影/轴测斜投影」指的就是这个符号式投影观感——几何需求歧义时先问视觉签名（夹角多少、两臂等不等长）再实现，勿把每句话拆成独立构造。弃案记录：①页面45°固定叉（无投影感）②管向±45°旋转（等臂，用户「还是没看见」）③世界轴投影臂（臂恒落 30/90/150 轴族、立管上锐角横开「绕水平线」）④管向±30°（60°夹角不垂直）。幻影虚线 X（`_draw_phantom_mate`）同构造（u=inboard 页向、v=_across_v、同 0.9/0.7 点划 0.2 笔宽）；高亮隔离：独立 `tagged("welderx")` 不进 weld 语义集
- **表格列宽分区条拖拽数学（修复 2026-12-24「一拉就变最小」）**：`drag` 的左列左缘必须取 `prev = sum(rs[:i-1])`（前一条位置）——旧代码 `left = sum(rs[:i])` 是分隔条自身位置=左列**右缘**，`rs[i-1] = frac−left` 算成**拖动位移**，抓条微拖列宽≈0 被钳 rmin 跳 4mm 最小；钳位下界同步 `prev + rmin`。该 bug 自列宽条从出图设置迁入图幅设置（9cc5e54）即存在（迁移时同款数学照抄），非新回归
- **i18n 英文翻译检查（2026-12-24 补齐 24 条）**：`temp/check_i18n.py` 用 **ast** 解析全部 `tr()` 调用字面量（隐式拼接自动合并——正则会吃进续行碎片）对照 `pcf/i18n.py _EN` 词典报缺；纯 ASCII 串回退即原样无需翻。**教训：改 UI 字串必须同步词典**——「绿点→绿字」改了代码没改翻译，旧键永远失配（漂移）；格式串调用顺序 `tr(...).format(...)`（tr 先查词典后填参）
- **BOLT 行三字段正源 + MATERIALS 多行拼接（定稿 2026-12-23「材料表 bolt 描述/nps/qty 全不对」→「不用拼 就 BOLT 就行」）**：规范 p145 BOLT 必填 BOLT-ITEM-CODE/BOLT-QUANTITY、p329 BOLT-NOT-ON-MATERIAL-LIST 反证默认进 BOM——原版 pcf2iso（temp/pcf2iso 克隆）`_build_bom` L3252 也是 `qty+=1` 同病继承；`_bolt_fields` 链 BOLT-ITEM-CODE/BOLT-ITEM-DESCRIPTION 专用键→MATERIALS 段→ITEM-CODE 链→全缺如实显示 "BOLT"（**不拿 BOLT-DIA×LENGTH 拼规格描述——实事求是规则**）；NPS 列=BOLT-DIA（M20 按 UNITS-BOLT-DIA），qty=ΣBOLT-QUANTITY（8 只报 8 不是 1）；BOLT 行 key 用兜底后描述，`_bom_row_key(bolt_unit_dia)` 保气球 key 对齐；model.materials_descriptions 同码多行 DESCRIPTION 由覆盖改拼接（规范 p13 Isogen 语义，Pipe Support 三图号 `S135-P06-2-G, S047-D-01, S099-C1` 全保）——语料实测 PLBAA0085 描述/nps/qty 三字段全通
- **焊号编号（定稿 2026-12-23「那还是先不要读这个字段了」→ 2026-12-24 方案 3 扩展）**：`derive_welds` 编号链三级——人工 JSON 覆盖（apply_number_overrides）> 焊点 `REPEAT-WELD-IDENTIFIER` 显式沿用（**>0 数字才认，S3D 写 0 是"无沿用"哨兵语料 11 道全 0 实锤**，允许重复不占自动号序列）> 自动号 **1..N**。**方案 3（2026-12-24「方案3吧」）：REPEAT 文本原号直显**——非数字非哨兵文本（500-FW 69 道 `FW-3351-0101-4S` 式原项目焊口号）number 直存 **str** 图面同显，`Weld.number: int|str` 混排；改号对话框非整数输入直存不再拒收；JSON 覆盖/tracking（已 str()）/CSV/图面全链透传兼容。**HIGHEST-WELD-NUMBER 不读**（曾实现 max(N)+1 续编后回退）——**已验证（2026-12-23 换项目实测）跨项目恒定 `1 1024`，1024=2¹⁰ 是 S3D 导出器硬编码默认占位**，非计数器；与 REPEAT 全 0（焊点未跑编号工具）成对出现，该场景下字段无真实语义；规范原义是"本管线上一轮最大号"（p29：M=sheet number，N=previous run 最大焊号，new welds N+1；S3D 官方 Isometric Drawing Options 同族 HIGHEST-PART-NUMBER 证实 M=Sheet1/N=最大值），S3D 数据库状态与规范语义不符故弃读；用户 1111.xml（S3D Iso 样式）验证无焊号起点配置、`ShowWeldNumbers=False` 图面不标号

### 复合管系整体法兰端方块（FLSO 同款）
- FP**（PIPE-FIXED）两端自画 + 垫片接点对侧只补手绘复合弯头/三通；方块高按比例孔径正比/NTS 固定 3.8，沿轴宽 0.18·h
- 横向方向=`_across_v`（管轴分量最小的世界轴投影）；调用方传世界管向 run3+端点 wp
- 画法=**描边矩形 + 白 wipe 多边形**（四角绕中心外扩 0.25mm 纯白填充）——粗线段填充画不出斜置矩形；白 wipe 即管线退到方块根部
- 延后绘制：GASKET 分支只收集 gasket_block_tasks，组件循环后统一画（白 wipe 须压过全部本体）

### 宽度体系
- 按比例图：孔径正比 2·_bore_half_w，法兰类×B16.5 突面比（1/2"≈1.64→24"≈1.14）
- 不按比例图：固定尺寸（法兰杠 3.8/阀 1.9/符号 4.5）；高度 4.5 同时校准轴向自然长度（_natural_run_length=|收笔点X|×4.5/符号Y跨度）
- **线宽定稿**：符号笔画统一 **0.2**（含流向箭头/管口虚线画法）；幻影/跨图虚线统一 **0.2**（cont_copy 各分支/GAP/幻影回退）；焊点虚线圆环 **0.2**；手绘管件本体 **0.55**；**小口径红色细线（定稿 2026-12-21「直管或者三通 弯头腿 小于等于两寸的 用红色细线画」）**：口径 ≤2" 的 PIPE / TEE 主支腿 / ELBOW 各腿线宽改 **0.3**（`_SMALL_BORE_MAX_IN=2.0`、`_SMALL_BORE_MAX_MM=50.0`、`_SMALL_BORE_LINE_W=0.3`、`_leg_line_width`，INCH ≤2" / MM ≤50（2"=DN50，**不按 50.8**）含阈值；缺径按 0.55；ELBOW/TEE 逐腿取端点/支点 bore 判定，TEE 两主腿异宽按中心 c0 投影分界；cont_copy 仍先走黑虚线 0.2）；颜色仍经 `_paint_color`（非合并图红、合并图跟管线色）；垫片邻件方块 0.6；引线 0.15；材料球标框/接图终点盒框/管口信息块框/仪表位号圈线 **0.2**
- **配色定稿**：实线符号笔画**蓝** SYMBOL_COLOR(0,0,255)、直管/弯头/三通实线**红** RUN_COLOR(255,0,0)，其余黑——**幻影/虚线件一律黑色**（定稿 2026-12-21「幻影统一黑色」：_draw_component 判 cont_copy 先 set_draw_color(0,0,0) 覆盖分色循环刚设的管线色；合并图/系统图里边界副本虚线不再跟管线色）；循环外公共虚线（接图短管/邻图幻影/终点盒）恒黑。实现：_Canvas line/dashed/polyline/circle 带 color 参（set→画→恢复 _stroke_color）
- **管线分色（合并图默认开 pipeline_colors）**：直管/符号经 `_paint_color(proj, base)` gate（pipeline_colors 置位返回 None 跟随管线色）；端口符号同 gate（合并图跟管线色）；调色板 _PIPELINE_PALETTE 14 色，原材料表栏位改画管线图例
- **端口/焊缝分离**：端口=组件连接码、焊缝=WELD 记录，正交概念。SWF 只由端口层贴（`_swf_port_targets` 枚举 SW 码端口、含 PIPE、朝向=宿主最近邻接点−端口），延后统一绘；_draw_weld_symbol 只画焊点
- **焊点统一 1.4mm 直径**：实心/示意焊虚环 r=0.7、分页幻影 1.4；虚线样式区分幻影/真实

### END-POSITION 与接图点
- END-POSITION-OPEN/CLOSED 是声明止点（经 _is_run_terminus 校验），置信高于连通图行走；END-CONNECTION-\* 为跨管线接续
- 接图/终点盒子只收集进 junction_boxes，**球标后、仪表圈前统一 place**（时序：尺寸线→变径标签→材料球标→接图盒→仪表圈）
- 白底坐标盒 place_label 放宽 max_radius=40mm（其余标签默认 19mm 窗）
- 设备管口信息块：CONNECTION-REFERENCE 拆行后追加管口 N/E/EL 坐标行（世界 3D 点经 _coordinate_lines，north_axis 定向、quadrant 不参与）

### 偏心变径
- 不建弦 leg；轴向取邻接管段（小端优先）；warp 区间保护
- 符号体两端落自身焊点；跨向用投影世界轴；平侧示意画（真实偏心 1/3mm 读作同心）朝向取模型；尺寸以小端为锚、大端投影回小端轴；体深≥页空间中心线偏移否则领结交叉
- 符号库 RE\*\* 大端面在 START、小端在 EXIT：端点序与孔径序不一致先交换 sp0/sp1；bore_ratio/ecc_dir 按孔径取大小端

### 变径就地标签
- 实际变径的元件就地标 "大X小"（降序；INCH 加尾引号）；覆盖 REDUCER/变径三通（逐腿）/OLET+TEE-STUB（宿管口径经 _olet_header_points 匹配）
- 端口 bore 全相等/缺径/不足两口/比例模式/cont_copy 副本不标
- _draw_bore_tag：文字顺主管、翻向保持正立、跨向 _iso_cross_dir 抬 3mm、字号 5.0；**旋转角 atan2(-u.y, u.x)**（页面 y 向下）；锚：REDUCER 本体中点、TEE 中心点（CROSS 逐腿抬 2.5mm）、OLET 支管端外 1.2mm

### 尺寸
- outside 短跨文本按链上实际自由端站端：a 自由站 near、b 自由站 far、两端被接站 mid 中点外侧引线；换位走 _chain_text_alt；文本位置不进偏移侧评分
- **长仪表件本体长度进标注链**：直通仪表两头 landmark（"INSTR"、**RANK_CENTRE**）链相邻配对出本体档；rank 必须压过法兰面（否则 4.5mm 端接被吞配出跨本体大档）；add() rank 替换连 point 一起换；角式拐点件/cont_copy 副本不标
- **变径体长入链（定稿 2026-12-21「同心变径体长直接加入原尺寸链，与普通管段档无区别」）**：_thin_by_rank 不让近旁 rank-0 中心顶替/吞并 RED LG/RED SM（dt≤1e-3 同点投影不另起档）；`_collect_landmarks.add()` 对 tol*4 内**不同点**的变径端与其它地标两端都留（同点才归并，DWC-35063 RED LG 距 ELL CENTER 9.2mm 曾被 rank-0 中心吞并）；变径端只入与弦向平行的腿（否则拐角另一臂以 off_tol 垂距算出假投影档）；链整腿跳过（腿区间<1%对角线）或短管不足 off_tol 不成 leg 时，`_reducer_body_dimensions` 兜底出 RED SM→RED LG 档（无 off_tol/min_span 下限，仅去退化+端点近邻去重；同心轴向取弦向，偏心仍锚小端取邻管轴且 coaxial=True，同心兜底 coaxial=False）；CONTINUATION / MATERIAL-LIST EXCLUDE 幻影副本不标
- 尺寸线沿投影世界轴；≥4 箭头长才双箭头内置；offset leg 的 spanned 按页空间判定；兜底尺寸按连通组独立跑；垫片只存于法兰连接侧（结构证据优先 rank 表判焊端）
- **斜管段整段一盒**：共线 off-axis 档组（≥2 档）整段画一个正投影盒（段端点=组内世界端点沿链方向投影取极值，**不能用 members[0]/[-1]**——变径档被重排到组首）；单档组维持分解盒；分解盒只画标注路径用到的边（2 轴 2 条/3 轴 3 条）
- **_dim_chains 并行判定加 3D 方向门**（|cos3D|>0.99 与投影近平行同时满足才并组）：等轴测把平面 45° 斜管与 Z 折到同页面方向，只按投影组会把竖向档与平斜管档误并进 skew_members（成员盒被抑制、整段盒沿 Z 投影塌成单轴漏画，BR4S-12007 斜管 708/708 分解盒消失）；加门后斜管档独立画盒
- **尺寸端点贴管短路 `_LANDMARK_SNAP_MM=10`**：贴管 landmark 与最近注册点差半径量级建模口径差（≤10mm 世界距）时直接 return 注册点页面位（σ 会把小差放大甩歪尺寸线）；页面 mm 派生点世界差 ≥100mm 不误短路。**合法非轴族尺寸口径（过滤勿误杀）**：120°=45° 斜管对角真实弦向投影；39.8°/36.1°=偏心变径两端中心 z 差真实几何；42° 微线=符号轮廓边
- 斜管分解盒引导边楔形罚分：`_fitting_avoid_dirs` 收集贴端组件的 avoid 腿方向 → `_wedge_penalty`（_AVOID_PENALTY=1000）罚 (-管腿, avoid 腿) 小夹角扇形 ±10° 楔（点积对齐会漏罚）；罚分叠加不打乱 tie-break
- OBB 判穿 SAT 三轴=OBB 两轴+**线段法向**（draw_geom._seg_hits_obb）
- 接图点入标注链补桩：`infer_dimensions(doc, extra_ends=…)` 把本页接续点按 LINE END/RANK_END 注入 landmark（分页接缝两侧段落有档）；WELD 本身不产地标
- **总长档跳过口径**：`_group_is_dimensioned` 端点按 `_ENDPOINT_MATCH_TOL=0.1mm` 容差点到点配对（不用 round(3) 精确集合：链档端点是 leg 垂足，与地标差可到 ~0.01mm——2105-PL-12151 第一页分页切管后 ELL CENTER 垂足差 0.0105mm 失配→多出 overall FLG FACE→LINE END 6225 档，斜管整段盒并组后把盒端点从弯头拉到管口）；**整段盒在即不标同跨度总长档**（`_in_box_span` 两端 fit_tol=2×model_tolerance 容差配对——须几何容差，round(3) 键相等会因多来源 0.0005mm 差失配；判定禁过 canon 端面别名圈）
- 斜向档（线方向非轴族）延伸线取**与被测方向最垂直的轴测轴**±两侧（Z→X→Y 固定序、|cross| 择优、判平带 _ISO_CROSS_TIE_BAND=1e-3）——同法兰杠横杠规则，勿用纸面垂直（等轴测非保角，纸面垂直与法兰杠差 ~8.8°）
- **尺寸线统一 raw 方向归线**：`_plan_best_dim` coaxial trim 无条件归线——a 保持 snap 位、b 沿两端 raw 投影连线方向重投影（raw 无布局位移=理想方向）；链组先画者定链线、后画者 |cos|>0.99 归线传播；**加符号吸附门**：raw 自身贴轴（|cos|>0.999）照旧归线；snap a→b 已精确贴轴（符号刻意吸附签名）跳过归线尊重纸面位
- **_span_axes 链式符号压缩门**：placed 页距 <1.5mm 被压符号拒标时追加 raw 投影救援，仅限腿端精确注册或距注册点 ≤_LANDMARK_SNAP_MM(10)，且**全灭前置**（placed 有任一可画轴就照旧返回，防已画单轴档升双轴改走分解盒）；三情形：腿端精确注册/短路半径内/真插值（>10 永不救）
- 验证方法学：hook `_draw_dimension` 收集 atan2 角度过滤 30/90/150 族；fitz 页面单位 pt，hook mm 坐标 ×K=72/25.4≈2.835；回归 diff 用 pypdf 内容流（PDF hash 有时间戳假阳）

### 坡度标注
- 检测 `_slope_tag_runs`（陡度 1:1000~1:100）；绘制三角 5×2.5mm
- **同一直线只标最长链**（口径=共直线非管线号）：方向平行 |dot|≥0.999、端点到锚链直线横距 ≤1mm 归同组，组内留三维最长一条；CONTINUATION/EXCLUDE 副本不标
- 三角：底边沿管（z 低→高定向）、**短边立低端**、短边=XOY 平面内垂直于管水平投影的方向投影、尖顶背离管线、斜边自高端落向低端外顶
- 比例文字 iso_text 斜切：基线沿长边、**字底朝主管**；从短边中点沿长边往外滑至带内缘（含白底框，四角按 u 最大投影实测）；预览逐字符分支 anchor="center" 绕框中心旋转

### 链式布局
- 直管按真实长度单调分档（基准×1.5）：档位 <500→12/<1500→22.5/<4000→36/≥4000；按边弹性缩放只压管线边（全局乘 s 压符号端点对），rigid_symbols=False 兜底全体弹性
- 垫片示意 0.6mm 间隙；face-to-face≈0 轴向取最近管段方向指"远端"；贴附件吸附必须在打包后
- **符号件方向 `_sym_dir` 分层吸附**：主轴占比 ≥`_SKEW_SNAP_RATIO`(0.99)=微斜噪声吸轴投影（防建模尾差灌链向拉歪尺寸链）；<0.99=真斜管按**真实投影角**画（弦线）；**偏心变径 ecc=True 沿用 0.9 宽吸附**（弦线含垂直偏心量非真走向）；语料实测真斜簇 ≤0.985/噪声簇 ≥0.994 空档分界
- OLET 贴附中心点：写位前先找 pos 中 ≤tol 共点已摆键吸附其图面位，无才落支管方向中点
- **45° 局部 shear**：`Projector.skew_shifts` 为世界点→页面**二维位移 Vec2**（未动点显式记 0，防 `_skew_shift_for` 最近邻把主管污染），raw() 投影后叠加——链式方向/尺寸/接图自动消费，全图轴恒 30/90/150，skew_deg 默认 10°；两族并存：
  - **Z 竖直族**：平面 45° 管投影竖直与立管叠画（页面 x 带 |dx|<3）时只给反对角管**远端** page x 位移（接点端世界共点 ≤1mm 不动）；**立管列识别含直通件本体且支腿也作 verticals 候选**（`_straight_runs` 除 PIPE/弯头腿外并入 TEE/REDUCER/VALVE/INSTRUMENT/FILTER/FLANGE/COUPLING/GASKET 两端 END-POINT 直轴；角式阀/弯角仪表按拐角中心拆两腿、不连弦；多口件 CENTRE→BRANCH1/2 及各额外 END-POINT 支腿、单 END-POINT 件 CENTRE→END-POINT 均入 runs；**任意件的支腿统一入 runs**（所有带 BRANCH1/2-POINT、第 3 个起 END-POINT 的元件，不限 TEE/直通件/OLET 白名单；无两端点件的 PORT-POINT 也入；ELBOW 带 BRANCH 同纳入；OLET 无 CENTRE 兜底 eps[0]、无 BRANCH 兜底 eps[1]；空符号 TESO 跳过）——2105-VT-11xxx 三通叠成 A 型立管、无 PIPE，漏认会不掰开 45° 斜支管 PT-11011N，纯符号支腿叠立管也能触发）
  - **X/Y 轴投影族（2026-12-21 增补）**：多口件（TEE/直通件本体；**任意带 BRANCH 支腿的元件都纳入**，白名单已废，ELBOW/ANGLE 无单一主轴跳过；OLET 母管轴向从同图端点贴合直段取 `_olet_host_axis`、无宿主回退 eps0→eps1，`_apply_view_skew(..., doc)` 用 `model_tolerance`）主轴投影落在 30°/150° 轴线（`_SKEW_AXIS_TOL=0.05`）且 BRANCH/额外端口支腿投影与主轴共线、3D 非真直通（|cos|<0.999）时，以件中心为锚（0），支腿端点 t·(支腿沿主轴投影长度)·法向 t=tan(skew)/2；从支腿点沿下游连通链 BFS（跳过中心节点，主管侧不动），仅投影与主轴共线的边累积增量、偏折边常量继承——45° 斜管上的三通支管与主管同投 30° 线（2105-PL-12001 等）掰开同角 5°；测量/页遍每次清表重算幂等；**分页页遍必须按测量遍下发 skew 系数**（chain_preset 携带，直接赋值须手动清 `_axis_dirs_cache`）
  - **方向自适应避碰撞**：两族位移场每场先算基准向量，按 ± 两候选评分（当前累计位移下未移动边为障碍，页面带 4mm 内 `(band−d)^2` + 交叉罚 25）；负向明显更低才翻面，同分/无碰撞保持原 + 向；一条链不会逐段左右乱摆
- 跨向轴 `_across_v` 两门槛：①权重归零后按主轴千分位相对量化（防尾数差打破平票）；②与管轴张角 |vv·u|<0.7（防符号基近共线压扁成乱线）
- 闭环补偿链（_absorb_closures）四级：①臂伸缩（PIPE 延长 cap=400/压缩保底 n−6.75−0.5；ELBOW/TEE 腿只伸不可压且无上限；其它刚性符号段零挪动；每轮扣减 remain、吃满 <0.4 才落盘）→②锚臂反向→③box-shift 整组平移较小侧并合并包盒→④组内 `_joint_ext_solve` 两臂只延长联合贪心；腿端闭合保持错位交直管弹性横跨（不横拉歪腿）
- **零长垫片不拒边**：_across_gasket 遇 dist(ga,gb)≤1e-6 直接 continue（ga=gb 时任何共点对都命中，会把全部边拒掉断组）
- PIPE chord 对接：占用位沿链向距入口 <2mm（含反侧）=负向交叠登记闭环拉回；**负向判定先于 perp 分支**（反向脱开常伴横向错位，perp 先命中会截胡只修横向）
- **长跨焊缝=坐标错位标记不摆直**（两端距 >_WELD_GAP_BREAK_MM=300，语料双峰定档）：点件折叠回接头点，断口两点间不画连接线，焊点圆心取第一端点；错位根源=跨管线接缝双写（副本带 CONT+EXCLUDE、归属方持坐标正确实件）
- **TESO 挂点吸附分流**：①挂点件自身是 CONT/EXCLUDE 副本；②BRANCH1 命中长跨焊缝端点（断口）→ 不吸附如实画；其余挂点示意腿一律吸附到主管挂点图面位；断口只有幻影件允许平移拉齐（真实管端不重合硬拉歪曲几何）
- 组起步方向：偏心变径起步 din 走 `_sym_dir` 吸附；其余走 `_pdir` 弦线真方向；**种子起步凡真拐点件 din 取 s→中心世界腿向**（相距最远两点对的弦线起步是通用陷阱）
- 链式 QA：_chain_qa 打包前扫描（skew>8°/closure/chord），基线 preview/qa_baseline.json（不入库可重建）
- 骑管件撑长：SUPPORT/FLOW-ARROW 骑直管不剪管线，`_plan_rider_support` 撑长 +6mm/骑件（_RIDER_EXTRA，共点对只算一次），撑长计入两遍链式布局（含分页测量遍——放不下就拆页）；绘制锚点 `_rider_edge_anchor` 按撑长边插值；骑件之间不加避让
- MESSAGE 纯标注：不占位（不进组件集/分页/避让集合），标注链最末统一 place_label 避让画 TEXT（$ 拆行）+引线+白底
- 中文文本通道：cp1252 外字符双端切 CJK——PDF 端惰性嵌入系统黑体（simhei 子集、纯西文保持 Helvetica），预览回放走雅黑
- **弯头/拐点摆位沿真实入口腿方向**：corner 用 `_sym_dir(s,c3) or _pdir(s,c3) or din`（s→中心世界投影），不信上游 frontier 传的 din；相遇缝合 `_seam_corner`（far 占位时拐点取入口行进线∩出口腿线交点）
- **拐点摆位=端口镜像通用规则（纯几何）**：真拐点=中心离 EP 连线 >1mm+语义排除表（SUPPORT 底座/OLET 贴附点/REDUCER 偏心中面/MULTIPORT 集合管中心不是流道拐点）；类别门全废，角阀 AV** 同覆盖

### NTS 自动分页
- 优先级：①每页主管线=链上连续段；②页联合盒≤可用窗；③最少页数下 DP 最小化各页零件数方差。多连通组按端点共点分组独立成链分页；**单页短路先于分组**（整图联合盒装得下直接单页）；组间图面缝由布局落点决定不改
- 分页参数真实来源=render.py：bom_w=0.24·页宽（show_bom）、title_h=0.16·页高、draw_region 过 _usable_window（0.82 居中收缩）
- **材料表/切管表列宽自动折行 + 行高累加分页（定稿 2026-12-22）**：`sheet_tables._wrap_lines` 用 `get_string_width` 按 5.5pt Helvetica 逐字符贪心折行，BOM 四列 / CUT LIST 三列所有单元格超列宽自动折行（废止 `max_desc_chars` 字符截断；列宽取 `_column_widths`：到下一列锚留 0.8mm、末列到面板右边 1.2mm）；行高 = 该行各列最多折行数 × `_BOM_ROW_MM`(3.0)（单行与旧版 3mm 完全一致）；`_bom_panel_pages` 改收逐行折行后高度列表按高度贪心分片（单行高时与旧槽位分片逐片等价，截断 `...` 仍占 3mm），`_draw_bom_panel` 返回 `(bom_truncated, cut_truncated, n_parts)` 供续页循环直接使用；拆页预算 `_bom_capacity` 用 `_bom_avg_row_height` 量全图 BOM 行平均行高后按比例缩放（不折行/关 BOM 时结果不变）
- **图幅设置（layout 自定义，定稿 2026-12-22 同日按幅面分套重构；标题栏活动字段同日三次定稿）**：**固定 mm 定位**（不按比例），存 `render_settings["layout"]`，schema=`{"papers":{幅面键(小写白名单 tabloid/a3/letter/a4/a1+custom):{bom_panel:[x,y,w,h], bom_cut_divider(float，≥14mm 距面板顶，缺=自动), draw_region:[x,y,w,h]（图面绘图区 mm，缺=内框减 BOM/标题栏外扩 2mm 后最大空白矩形；渲染端 `_clamp_draw_region` clamp 回页框 border+1/最小 40×40，只圈内容摆放范围不缩放——超出走既有 NTS 规划切更多页，真实样本 2105 默认 3 页→小图面区 9 页实锤）, show_bom, show_cut_table, title_fields:[{key,value,visible,pos},...], frame_entities:[...]}}}`——**全部设置按幅面分套**（原「图框设置」「幅面设置」两弹窗合并为单一「图幅设置」，旧扁平 schema+frame_templates 由 `_sanitize_layout` 原位迁移：全局项复制进每个种子幅面块，种子=内置五幅面∪旧按幅面 dict 键，空块丢弃、全空返 None=默认）——**旧版独立属性块已整体删除**（_draw_properties_block、RenderOptions.properties*/properties_rows/properties_panel 全废，`_sheet_layout` 改返回 4 元组 `(border,bom_rect,title_rect,draw_region)`）。**标题栏字段=活动字段**（可显隐/可拖位/可自填，含 PROJECT/JOB/DRAWING NO. 与 LINE/DATE/SHEET/REV 统一口径）：`title_fields=None`（未配置）→ 原固定字段全画（老图无感）；配置后逐字段生效——value 空=自动值（`sheet_tables._auto_field_value(doc,options,sheet,key)`：LINE=管线号前3条+计数/(+N)、DATE=today、SHEET n/m 仅 sheet 非 None、REV/PROJECT/JOB/DRAWING NO.=options 或 source stem、其它键=首管线 PIPELINE-REFERENCE 块 header_lines 同名匹配，跳过 HIGHEST-WELD-NUMBER/空值/UNDEFINED——键提取器 `_pcf_field_keys` 与 `_auto_field_value` 都在 sheet_tables.py，放 render.py 会循环 import）；value 非空=自填覆盖；**pos=[x,y] 只移动值（定稿 2026-12-22「属性只要值能移动就行，键名留在图框里」）**——`_draw_title_block` 与 `_draw_title_fields_only` 键名恒留默认位置（所有可见字段都占槽/页底流式排布，pos 字段不再从槽位/流里剔除），值画在 pos（相对图框左上角 mm，border=6.0，整页任意位置、不当 blocker 不避让图面；无 pos 值走键下 3.4mm 行/键名同行内联）；visible=False 不画；编辑绿点锚点=值位置（pos 优先，无 pos 取槽位值行 fx,fy+3.4，pcf_app `_layout_rects` 同口径；`_layout_hit` 热区按值行 -2.8..+2.2mm）。落位实现在 `sheet_tables._draw_title_block(canvas,doc,options,x,y,w,h,sheet=None,border=6.0)` 字段驱动重写（槽位按序占 `col=i%2,row=i//2,n_rows=ceil(len(entries)/2)`，page 尺寸由 x+w+border 推算）。GUI（pcf_app，**2026-12-22 晚合并为单一「图幅设置...」弹窗 `_open_paper_settings`**：幅面下拉+DXF 图框区/显隐两勾选/BOM 矩形与分割线数值框/**标题栏字段表**——键/值/显示/位置四列，添加/修改/删除/切换显示/清除位置，值空显示「（自动）」，`_seed_title_fields_async` 同步种子固定默认集（PCF 动态发现已废，见下方四 SPEC 条目）；**坑：`_merge_pcf_title_fields` 内用 `Path` 必须局部导入**，pcf_app 顶层没有 pathlib，漏了会被 except 静默吞掉）；预览布局编辑 `_enter_layout_edit`（虚线框+8手柄+橙点分割线+**绿点字段锚点拖动**（**标识随缩放跟随图面，定稿 2026-12-22**：绿字键名与图上标题栏字段键文字同尺寸同步缩放——`_draw_layout_overlay` 直接按 `_TITLE_LABEL_FONT`(6.5pt) 与 `_scene_font` 同公式换算像素（Tk 负字号=像素，不再用 fit 基准/封顶/整数倍步进——曾 8pt 基准+clamp3× 与图上字不同尺寸且不同步），键名用 `_scene_font(_label_pt,False,k,cjk=True)` 同款字体对象、`anchor="nw"` 顶=基线−ascent 与预览文字同基线（曾 anchor="w" fy-1 居中低半个字高）；**方块已去掉只画键名文字**（同日「把方块去掉」，定位点仍是字段值位置 `(fx,fy)`））+**蓝框图面区同法拖/缩**——rects 键 `bom`/`draw`，命中 bom 本体先于 draw（重叠时 BOM 优先），move/resize 按键写块 `{"bom":"bom_panel","draw":"draw_region"}`，draw 的页边距 pad=7.0（=border+1 渲染端同口径）bom=2.0；press 记录起始锚点四元组防增量漂移，热区 abs(x-ax)<=6 且 -1<=y-ay<=5，光标 fleur；`_show_scene` 开头必须 `_teardown_layout_edit`；`_merged_preview_last` 10 元组末位=layout）；`_layout_rects` 返回 `((pw,ph),rects,divider,fields)`（rects 键 `bom`=材料+切管面板、`draw`=图面区——缺配置时懒导入 `pcf.render._largest_free_rect/_clamp_draw_region` 复算渲染端同款，防两处漂移），fields=[(key,ax,ay,idx)]（pos=None 时按渲染端同款槽位公式复算锚点，保证绿点=实际落位）；layout 经 `_sanitize_layout` 清洗（逐幅面块：title_fields 裁非法项/键空剔除/pos clamp，空块丢弃，全空返 None=默认）；`render_pcf_files`/`render_merged_pdf`/`render_preview_scene` 均透传 layout（无 properties 形参）
- **外部 DXF 图框导入（定稿 2026-12-22；同日补三类实体）**：`pcf/dxf_frame.py` 零依赖 DXF 解析器（手写分组码，移植自管架项目 dxf_canvas.py 剥离 tk/PIL）——LINE/CIRCLE/ARC/LWPOLYLINE(bulge 弧插值)/TEXT/MTEXT/INSERT(块递归展开深度 8)/SOLID/LEADER/DIMENSION→INSERT，%%C/%%D/%%P 转义与 MTEXT 格式码清洗，图层色 62/线型 6 BYLAYER 回退；**线宽 370 同日补**（370 单位 0.01mm，-3/0/缺省=DEFAULT 0.25mm、负值一律 0.25（图层 370 全 -3 无 BYLAYER 表），正裁 0.05-2.11mm；`_lineweight` 方法，LINE/CIRCLE/ARC/LWPOLYLINE/POLYLINE 头/SPLINE 六类实体建 `lw`，`_flatten` l/c/a/p 带 `lw`、s/t 不带，sanitize 保留裁剪；渲染端 `set_line_width(ent.lw)` 取代硬编码 0.35——曾整版一律 0.35mm 粗细不分；PDF `w` 算符单位 pt，0.25/0.35/0.7/1.0mm→0.71/0.99/1.98/2.83pt 可直接核对）；`read_frame(path)` bbox 左下平移归原点、按原尺寸不缩放（空实体 raise）；`sanitize_entities` 白名单清洗出存档短键格式（`{t:"l",p:[x1,y1,x2,y2],c:aci,lt}` / c:[cx,cy,r] / a:[cx,cy,r,a0,a1] / p:[x,y,...]+o / s:[N×xy(N≥3)]+w / t:[x,y]+s,h,r,ha）。存 `papers[幅面键]["frame_entities"]`（幅面键小写白名单 tabloid/a3/letter/a4/a1+custom）；`pcf_renderer._frame_for_paper(options, lay)` 按当前幅面块注入 `options.frame_entities`（仅 paper 定稿晚于 _apply_layout 的路径补调——只重取几何/字段/图框，**不重取显隐开关**，防合并图强制关闭的 BOM 复活）→ 渲染端非空时 `_draw_dxf_frame(canvas,ents,page_w,page_h)` 替代 `_draw_border`+`_draw_title_block` 线框（标题栏改走 `sheet_tables._draw_title_fields_only` 只画活动字段，BOM 面板/图例/警告不受影响）；DXF CAD y 向上→所有 y 经 `page_h-y` 翻转；ACI 色→RGB 映射 `_DXF_ACI_RGB`（0-9/250-255 为印刷风格覆写；**10-249 全量标准色板 2026-12-22 补**——初版只映射 0-9/250-255，HQSH logo 花瓣 ACI 30/花心 ACI 12 查表落空回退 (25,25,25) 近黑显成黑块，补 ezdxf DXF_DEFAULT_COLORS 权威表 240 条（含官方历史遗留不规则值如 109=(19,88,23)，勿按算法"修正"）现 0-255 全覆盖）、线型名→虚线 `_DXF_DASH_MM`（pdf.local_context+set_dash_pattern）；**paper 必须先于 _apply_layout 定稿**（合并出图/合并预览已提前置 a1 不再补调；系统图预览与单管出图晚定稿路径仍补调 _frame_for_paper；divider/字段/图框都按幅面键取，顺序颠倒会取默认纸型的键）；弹窗顶部幅面区（**随幅面项全在此**：幅面下拉 TABLOID/A3/LETTER/A4/A1+状态行+导入/清除+编辑开关——下拉/导入即切预览幅面：写 `self._layout_edit_paper` 覆盖渲染幅面，单管编辑生效、合并图固定 a1 忽略（读写键统一走 `_layout_paper_key()`，编辑关弹窗/新预览 teardown 都置回 None），出图设置保存幅面后经 `_layout_dialog_refresh_frame(paper)` 联动下拉；全弹窗共用 `self._layout_draft`（块=`papers.setdefault(_frame_paper_key(),{})`；出图设置联动钩子 `_layout_dialog_load/_layout_dialog_reload_fields/_layout_dialog_refresh_frame`，on_ok/on_cancel 统一清钩子+draft；read_frame 同步 wait 光标、异常 messagebox，成功后 preview_paper 即时预览，曾踩 `refresh_frame_status` 改名残留 NameError 的坑）；_sanitize_layout 对 frame_templates 键白名单+sanitize_entities 清洗；**12-22 补 POLYLINE/HATCH/SPLINE**（解析法参考 ezdxf，仍零依赖；HQSH ISO_A2.dxf 原 92 旧式 POLYLINE/73 SOLID HATCH/39 SPLINE 全被静默丢弃）：旧式 POLYLINE 在 `_one` 顺序消费 VERTEX→SEQEND（跳 flag 16/64/128 控制框网格顶点，42 bulge），转 LWPOLYLINE 走既有弧插值；HATCH 按组码 92 分环（bit1=折线路径：10/20 顶点+42 bulge+73 闭合；边路径按 72 分边：1线 2弧 3椭圆 4样条边，**顺时针弧/椭圆存补角须 360−θ 换算**，样条边控制点+节点 Cox-de Boor 插值），展开 `_flatten` 按环面积降序画「s」填充、bbox 嵌套内环（孔洞）加 `w:1` 白底擦除（sanitize 保留 w，渲染端 set_fill_color(255,255,255)），图案填充仅描边；SPLINE 实体 `_bspline`（Cox-de Boor `_deboor`，端点重节点=次数+1 夹持时首末点直接取控制点防奇点，nc×6 步封顶 240）→「p」closed 走 o:1；冒烟：HQSH 解析 l149/t125/p131/s96、孔洞 23、PDF 填充算子 96
- **DXF 图框文字按原样式还原系统字体（定稿 2026-12-22，三步演进：①中文按样式还原 → ②中英文都还原 → ③通用探测非枚举——用户质疑「系统里有但没映射的字体怎么办」后改）**：AutoCAD 中文 TTF 样式的字体文件名组（STYLE group 3/4）常为空、**样式名即字体名**（实测 仿宋/宋体/黑体样式全空组）——解析端 `dxf_frame.py`：`_tables` 收 STYLE 表 `parser.styles[名]={"font":主,"big":大}`（中文样式名需 UTF-8 读，GBK 乱码）、TEXT/MTEXT build 带 `style`(group 7)、`_flatten` t 项序列化 `style`、`read_frame` 后处理 `_font_hint(style,styles)` 产提示 `f`：**候选序 big→font→style，每个候选先试 TTF 文件名直配**（扩展名 ttf/ttc/otf → 文件主干即提示，任意系统字体通用）**再试 `_FONT_HINT_KEYWORDS` 关键词兜底**（仅空文件名组的中文样式需要：仿宋/宋体/黑体/楷体/雅黑；arialn 须先于 arial 判——子串包含；实测演进后分布 arial×5/ariali×12/arialn×4/fangsong×6/simhei×6/空×92——Arial-i 样式 font 组=ariali.ttf 直配真还原斜体）；shx 单线体（txt/romans/scidi）不产提示走 Helvetica；`sanitize_entities` t 分支正则 `^[a-z0-9_\-]{1,32}$` 透传 `f`。渲染端 `render.py`：`_font_assets(hint)`→(族名,fpdf风格,路径)——①已知家族静态映射 `_DXF_TTF_FILES`/`_DXF_TK_FAMILY`（9 家族快路径）②映射外主干探测 Windows Fonts 目录 `<主干>.ttf/.ttc/.otf` + **手写 TTF name 表解析 `_ttf_font_id`**（零依赖：offset 表→name 表→nameID=1 族名/2 风格；**stringOffset 是 uint16 别读 4 字节**——实踩；**记录多语言并存取英文 lang=0x409 优先**防取到 Cursiva 误判风格——实踩；TTC 取第一个 face；subfamily 含 Italic/Bold → I/B/BI——同族名 Arial 正斜体文件靠 fpdf style 并存注册，否则后注册的 `add_font` 抛异常整体回退）；`_register_ttf(pdf,family,path,style)` 幂等键 `family|style`；`_set_font_for(pdf,text,size,style,hint)`——assets 命中则输出端+度量单例 `_metrics()` **双注册**并 `set_font(族名, style)`，**不要求文本含中文**（中英文都还原，Arial≈Helvetica 字宽版式无感）；`_FAMILY_PATH` 族名→路径记录（正体优先 setdefault）供预览 PIL 反查；**场景后端无 add_font 需 `hasattr` 跳过输出端注册只靠度量单例**（否则注册失败整体回退、场景 font 字段恒空——实踩）；缺字体回退原链（中文黑体/西文 Helvetica）。预览端：`SceneItem.font`(Tk 族名,""=默认)——`_SceneBackend.set_font` 记 `_cur_family`（Helvetica/CJK 清空）、`text()` 按原字形度量跳过 _ensure_cjk；pcf_app `_scene_font(family=)` 族名不在 `tkfont.families()` 回退雅黑（`_tk_families` 缓存集），`_draw_scene_text` 两路+PIL `_pil_matrix_text` 都传 `item.font`；`_pil_font(family=)` 族名→`pcf.render._FAMILY_PATH` 反查路径（预览斜粗文件不区分，正体优先）→`_PIL_TTF_FILES` 静态兜底→msyh/arial 默认链（缓存 key 加 family）；**字体查找三级化（修复 2026-12-23 scidi 用户级字体读不到）**：`_font_assets` ①静态映射 →②`_registry_fonts()` 注册表查名（`HKLM+HKCU ...\CurrentVersion\Fonts` 合并缓存，键名去 ` (TrueType)/(OpenType)` 后缀小写匹配提示词；键值用户级/快捷方式安装=绝对路径、系统级=相对 WINDIR\Fonts 文件名，悬空绝对路径按文件名探目录恢复）→③文件主干探测**两个**安装目录（`_font_dirs()`=WINDIR\Fonts + LOCALAPPDATA\Microsoft\Windows\Fonts——**Win10 1809 起按用户安装落在后者**，GDI 枚举合并两处，只扫系统目录漏用户级 scidi.ttf 实踩）——注册表是「已安装」权威清单，主干探测猜不中的两类（文件在任意位置=快捷方式安装、文件主干≠字体名）只有注册表查得到；`_FONT_HINT_KEYWORDS` 加 scidi（船体单线字体有 TTF 转化版，DXF 样式名即字体名、文件组常空），冒烟：HQSH 92 条 scidi 文字 PDF 嵌入 MPDFAA+scidi 子集+场景 92 条带 Tk 族名
- **材料表与属性（标题栏字段）字号可调（定稿 2026-12-22）**：图幅设置弹窗新增「字体大小（pt，材料表改字号会重算翻页）」组（按幅面块 `bom_font`，3–20pt，确定/应用到预览/进入布局编辑写回；`_sanitize_layout` clean_block 透传）；`pcf_renderer._layout_font_pt` 清洗 → `_apply_layout`/`_frame_for_paper` 写 `RenderOptions.bom_font_pt`(默认5.5)（`_frame_for_paper` 先重置默认再按块重读防换幅面串值）；**材料表标题三档独立拆分（定稿 2026-12-23「按自然拆法三个独立档」；同日改「与正文档同设计」——标题档固定默认不随正文缩放，UI 预填 7.5/7.0）**：块键 `bom_title_font`（BILL OF MATERIALS，缺省=固定 7.5，WELDS 脚注 6.0×(BOM标题/7.5) 同档）/`cut_title_font`（CUT LIST，缺省=固定 7.0）——表头+正文+行高+翻页仍归 `bom_font` 一个旋钮（标题档不参与行高分页，几何按正文档；曾一版留空=按正文比例、用户实锤「正文不是这么设计的」后改为固定默认）；`RenderOptions.bom_title_font_pt/cut_title_font_pt`(None=固定默认)、`_draw_bom_panel(bom_title_pt=0,cut_title_pt=0)` 参数、UI 字体组加「BOM标题/CUT标题」两输入框（预填默认值）；真实语料冒烟：独立档 10/12 Tf、留空固定 7.5/7.0、正文放大标题不缩放；**材料表**：`scale=font_pt/_BOM_FONT_PT`、`_bom_row_mm=_BOM_ROW_MM*scale`，等比缩放行高/表头(_BOM_HEAD_MM/_CUT_HEAD_MM)/尾部保留(_BOM_TAIL_MM/_CUT_TAIL_MM/_CUT_BAND_MM)/标题字号(7.5·7.0·6.0)/行内基线(row_mm-0.4=默认2.6)；`_row_height`/`_bom_avg_row_height`/`_bom_capacity`/`_bom_panel_pages`/`_draw_bom_panel` 全穿 `font_pt`（缺省=旧常量，默认输出逐毫米不变）；改字号→折行度量+行高+容量预算+分片重算→**NTS 翻页与材料表续页张数自动变化**（40 行×150mm 面板实测：5.5pt 1 页 / 8.0pt 2 页 29 行每片 / 11.0pt 2 页 20 行每片）；**属性字号无全局档（定稿 2026-12-23「属性字号不用留全局选项，就设个默认值」——`title_font`/`RenderOptions.title_font_pt`/两绘制函数 `font_pt` 形参整链删除，`_sanitize_layout` 白名单剔除存量键）：固定默认 8.0（键名 6.5），行距 3.4、换行 4.5、cap_rows 分母 2.6、`_layout_rects` 无 pos 锚点与 `_draw_layout_overlay` 键名标签恒标准号；**属性字号行级独立（定稿 2026-12-23「属性字体大小改成每个属性独立设置」）**：title_fields 行加可选 `font`（pt，3-20，回退链行 font→固定默认 8.0）——`_ask_key_value` 加「字号」输入框（空=默认 8.0）、字段表加「字号」列（显示 pt 或「默认」）；渲染 `_field_font(f, default)` 取值：`_draw_title_fields_only` 每行 set_font(fpt)，`_draw_title_block` 键/值/值行距随该字段字号缩放（6.5:8 层次保持，**槽位几何仍按块级**防布局跳动）；布局编辑绿字按该字段 font 独享缩放（`_draw_layout_overlay` 循环内逐字段查 draft 行）；`_sanitize_layout`/`_parse_title_fields` 行透传 font（越界/非数丢弃）
- **自定义幅面（定稿 2026-12-22）**：图幅设置弹窗「自定义幅面 (mm)」行——宽×高两框+添加/删除幅面按钮，键=`custom-宽x高`（尺寸自带在键里，80..3000mm，`_CUSTOM_PAPER_RE` 在 pcf_app 与 pcf.render 同源两处）；存 `render_settings["custom_papers"]={键:[w,h]}`（图幅设置确定落盘、取消丢弃；删除时该键正被出图设置使用则拦截，并顺手删 papers 里该幅面块）；渲染端 `pcf.render.paper_size(paper)` **替代 _PAPERS.get 直查**（render_pdf/render_scene 取页尺寸都走它）——内置表查不到解析 custom 键，出界/非法回退 tabloid；`_sanitize_layout` papers 键白名单=内置幅面+合法 custom 键；GUI 两处下拉都存**显示名**（内置大写/自定义 `500×300`，`_paper_display`），确定时反查键（出图设置 on_ok 走 `out_items`；图幅设置走 `_frame_paper_key`/`_frame_paper_set`），`default_bom_for` 对 custom 键按实际宽高算默认 BOM 矩形；合并出图/系统图预览仍固定 a1 不受影响
- **DXF 图框模式标题栏字段锚点同源（修复 2026-12-22）**：`_draw_title_fields_only` 场景模式（`pdf.scene` 存在）把每个可见字段锚点 `(key, 值x, 值y, options 字段序号)` 累加到 `scene.title_field_anchors`、值文字横向范围 `(idx, x0, x1, y)` 累加到 `scene.title_field_extents`（PDF 后端无 scene 不记）；**DXF 图框模式只画值不画键名**（键名由 DXF 标题栏格子自带）：无 pos 的值在页底 border 内沿一行流式排布（超宽换行），有 pos 的值画在落点 `border+pos`；`pcf_app._layout_rects` 检测到幅面块有 `frame_entities` 且当前页带锚点就直接取用（`valid` 映射把 options 序号对回 draft `title_fields` 序号），不再按默认标题栏槽位公式——DXF 图框字段画在页底流式一行 `y=ph-8`、槽位公式算出的锚点却在那之上 6–35mm，布局编辑绿字/热区与图上属性错位导致拖不动；拖动写 `pos` 后下一帧锚点=pos（66,206 实测）；`_layout_hit` 用 extents 让整段值文字都可抓（不再只锚点 ±6mm）；布局编辑覆盖层两种图框都照画绿色键名（拖动把手，用户明确要求保留）；**默认字段（PROJECT/JOB/LINE/DRAWING NO./DATE/REV/SHEET）的行状态归用户管理——换图框/清除图框都不动字段表任何行的显隐/值/pos（定稿 2026-12-23「常驻的也没必要隐藏」；演进链：strip 剔除→1bdbeba 隐藏常驻→最终删除 `_hide_default_title_fields`/`_reshow_default_title_fields` 整对自动隐藏/恢复逻辑——无 pos 的可见值流式画页底由用户自己确认调整，显隐可切可删可重复全用户控）**：`import_frame`/`clear_frame` 只换 frame_entities，`_ensure_title_fields`/`ensure_fields_local`/`_seed_title_fields` 对带 `frame_entities` 的幅面不种子七默认（空块种子仅四 SPEC）
- **DXF TEXT 对齐/宽度因子校准 ezdxf 原语义（修复 2026-12-23）**：①41 宽度因子=文字局部坐标沿基线 scale（ezdxf `text_transformation_matrix` scale 先于 rotate，与 fpdf Tz 同语义）——**fpdf 量宽 `get_string_width` 不随 stretching 变**，右对齐/居中退进须自乘 draw_scale（`w0×stretch/100`，居中补偿 `(draw_scale-1)×w0/2`）；**场景后端无 `set_stretching`**（SceneItem 无 stretch 字段、Tk 不做逐字水平缩放），渲染分支曾直接调 `pdf.set_stretching` 致预览 AttributeError——`hasattr` 守卫预览按原宽降级（同 add_font 先例），仅 PDF 出图还原宽度因子（画完还原 100）；②锚点取第二对齐点：**DXF 规范 72/73 任一非零即用 align_point(group 11) 作锚**（曾只看 ha≠0——va=3 时 insert 是基线左端而非盒顶，HQSH 94 条 TOP 文字整列偏低一个字高；**组码 10 恒为基线左端真值**，锚点修复后任何 ha/va 组合的渲染基线都应精确落回组码 10 的页面映射——冒烟即以此断言），halign 4=Middle 归水平居中（曾错归右对齐）、3=Aligned/5=Fit 两端拉伸暂按 LEFT+对齐点画（HQSH 语料无 3/5，fit 需渲染时 stretch=dist/w0 动态算未实现）；③valign(73) 存档键 `va` 0..3（sanitize 透传，曾恒 0）；实测 Tz 算符、场景端 HQSH 7143 items 不崩
- **DXF 图框文字字号 cap 语义补偿 + va 基线实际度量反推（修复 2026-12-23，用户反馈「文字大小和位置与 DXF 有区别」）**：**DXF 40 字高=大写字母高（cap，AutoCAD/ezdxf 同口径——ezdxf 三字体后端统一 `get_scaling_factor=cap_height/字体cap`），fpdf `set_font` 字号=em 全字格**——曾 `size=h×2.835` 直接 em=字高，全版文字系统性偏小 ~30%（Helvetica cap 0.717）；现 `_font_box_ratio(pdf)` 读当前字体实际度量（TTF 注册字体走 fpdf2 `TTFFont.desc`：`cap_height`=**OS/2 sCapHeight 真值**、`descent`=hhea，per-1000 em；core 字体 fpdf 不带度量按 Helvetica AFM 717/207 兜底；场景后端无 current_font 落 `_metrics()` 单例——_SceneBackend.set_font 已同步）→ `size=h×2.835/cap_r`（cap 0.2~1.05 才补偿）后再 `_set_font_for` 重设；**va 基线反推改用实际度量**（曾拍 0.7h/0.2h 系数）：文字盒沿局部 up（字身升起方向）从基线延展 cap、反向延展 desc，TOP 基线=点+cap·up、BOTTOM=点−desc·up、MIDDLE=点+(cap−desc)/2·up——**偏移量随 rot 沿局部 up 旋转**（`px+=sin(rot)·off、py+=cos(rot)·off`；HQSH 3 条 rot=90+TOP 竖排文字实测需要，rot=0 退化为纯 py 偏移）；补偿后 cap_mm≈h → TOP 基线=点+h 与 CAD 一致；冒烟：TOP-rot0/TOP-rot90/BASE 三类基线位置全部 0.00pt 精确命中（pymupdf span origin 断言；**注意 pymupdf 坐标 pt、span size 是派生值不作数——字号断言用内容流 Tf 算符**）、Tf=h×2.835/cap ✓、Tz=wf ✓、场景端 92 条 scidi 不崩；预览宽度因子 Tk 无解维持仅 PDF 还原；**同日续修（用户预览实锤「还是不对往下偏了很多」）：va 偏移量修正 MIDDLE=cap/2**（HQSH 两条 va=2 空文字占位符组码实测 align−insert=+0.5h，非 (cap−desc)/2）；**TOP 偏低一个字高的根因是锚点（见上②）而非偏移公式**——修复锚点后 TOP/MIDDLE/rot=90 全组合基线精确落回组码 10 真值（0.00pt）、居中/右对齐水平残差为还原字体与 CAD 原字体的字宽差（构造保证盒中心/右缘=align，~7% 量级不可消除）；**存档无新旧标记，此前导入的图框实体带旧锚点——须在图幅设置里重新导入 DXF 才生效**
- **DXF 图框真彩回退优先级 + sanitize 闭合标志透传（修复 2026-12-23，合成 DXF 冒烟全过）**：①`_entity_rgb` 回退层级同 ezdxf（420 存在即优先、rgb 优先于 aci），但**仅实体 62 缺省/BYLAYER(256) 时才落图层 420**——62 显式(1..255) 用 ACI 索引色、62=0 BYBLOCK 色随宿主 INSERT（`_flatten` 处理），均不得被图层 420 抢色（原实现无视 62 状态无条件落图层真彩，实体显式色被图层覆盖）；②`sanitize_entities` p 分支**补 `o` 闭合标志透传**（clamp 0/1）——白名单重建曾丢 `o`，LWPOLYLINE/SPLINE closed、ELLIPSE 整圈经 GUI 导入后闭合标志全丢，渲染端 `if ent.get("o")` 判 False 缺最后一条闭合边（ELLIPSE 采样首尾点重合侥幸看不见，闭合多段线图框缺边实打实）；冒烟脚本 temp/smoke_7feat.py 已验证 MINSERT 2x2/ELLIPSE/WIPEOUT/ACAD_TABLE/BYBLOCK 五项（HQSH 语料全未命中，属兜底正确性）
- **标题栏字段表固定默认集：PCF 动态发现废弃 + 四 SPEC 默认行（定稿 2026-12-23「去掉 PCF 检查，默认留 PIPING-SPEC/INSULATION-SPEC/PAINTING-SPEC/TRACING-SPEC，这四个只是默认不常驻可以删除」）**：`_merge_pcf_title_fields`（读 PCF 追加键、首管线有效值过滤、UNDEFINED 跳过才收录——顶级行/多管线/占位值三处漏键的根因）与 `_pcf_field_keys` 整体删除，`_merge_pcf_fields_async` 改同步 `_seed_title_fields_async`；`_seed_title_fields(draft, pk)` 统一种子（弹窗/预览/渲染 worker 调用点全指它）：普通图框空块=七默认+四 SPEC（七默认显示、**四 SPEC 默认不显示**）、DXF 图框空块=仅四 SPEC（全不显示——七默认键名属程序图框不种子）、存量块一次性补齐缺失四 SPEC（**补的行 visible=False**；块上 `_spec_seeded` 标记防删后复活，`_sanitize_layout` 透传）；四 SPEC 是**可删普通默认行且默认不显示**（visible=False，表里勾选即开——定稿 2026-12-23「SPEC 字段改成默认不显示」，区别于七默认的显示常驻；已种子块存量行状态不动=显隐归用户）；值取数 `_auto_field_value` 扩两级——首管线 PIPELINE-REFERENCE 块头 → **顶级行 doc.header_lines**（Isogen 常把 SPEC 写在 PIPELINE-REFERENCE 之前的文件级头，首空格切 KEY VALUE），UNDEFINED/NONE/- 仍如实留空（不印占位文本上图纸）；**字段键名可重复**（各自显隐/pos/自填值独立、自动值同键同值）——`_ask_key_value` 键框改**可编辑 Combobox**：下拉列七常驻+四 SPEC 直接选（常驻键重复场景），也可自由输入 PCF 自定义键（手敲易错 VER/REV 顺带解决）；**管线建模规格组动态字段集即消费此处的键**（排七图级常驻键后的并集，见「规格组」条——图框字段与建模规格联动是 2026-12-29 定稿）
- **GUI 操作按钮前置条件灰化（2026-12-23）**：`_update_action_states()` 集中管理——生成轴测图需勾≥1、合并出图需勾≥2（处理器口径同步）、导出表格需清单、全选/清空需行（不随任务灰，扫描中改勾选无害）；busy = 扫描 ∨ 导出 ∨ `_render_busy`（批量出图显式标志，**不用 `_render_lock.locked()`**——worker finally 释锁与 _post 排队回调有竞态窗口，回调先跑会误判仍忙）；刷新钩：`_redraw_list` 末尾（行数/勾选变化总漏斗）+ 扫描起/止/失败 + 两出图起点 + `_batch_buttons_done`/导出 done/fail——原散落七处 enable/disable 全部收敛；图框菜单 postcommand `_sync_frame_menu` 无自定义布局灰「重置图框布局」（同文件菜单 `_sync_file_menu` 模式，entryconfig 按翻译标签索引）；状态机冒烟（不进 mainloop 构造 PcfApp：无清单全灰→2 勾全开→1 勾合灰→导出中互斥灰→恢复合仍灰）

- 网格切片（回退）：盒中心归格（行优先）；跨格长直管穿格线切开；切点 <18mm 碎段并入邻段；整根短管不切走接续（pipe_idx=-1）
- 连接簇整体归页：簇=共享一个连接点的组件集合；联合盒装得进一格整簇归格；多簇争抢按移动成本升序归页即锁定
- junction：同簇 presence 集不相交对两侧页各挂接续，dedupe key=(cell_me, cell_ot, round4 断点)；无 CONNECTION-REFERENCE 冠 "SEE ISO"
- 管架/箭头归页跟随最近直管轴已归格组件（_move_supports），点位注册与 page_of 同源
- 幻影件形态：变径 EXIT 对齐断点（anchor_exit）；三通/支管台/弯头按自然腿长 6.75mm 恒定绘制、中心锚断点外侧一腿长；幻影对侧断点 σ 局部压缩比锚定（绕过 offset_nearest）
- **重叠分图（collapse_pairs）leg_axes 支腿口径与斜管倾斜检查统一**：`_measure_chain` 统一调 `projector._branch_leg_points` 建腿段——①弯头/三通/四通/支管台/真拐点件 centre↔connection_points 原腿段保留；②任意元件的 BRANCH1/2、第 3 个起 END-POINT、无两端点件的 PORT-POINT 星形腿都纳入（不再限旧白名单，阀/仪表/MISC/MULTIPORT 同样覆盖）；③OLET 无 CENTRE 兜底 eps[0]→支腿、无 BRANCH 兜底 eps[1]；空符号 TESO 不建腿；重复腿对去重。判定阈值不变（平行 |dot|≥0.999、页距<3.5mm、重叠≥1.0mm、段长≥2.0mm）；CONT/EXCLUDE 虚线副本仍由 render skip 排除

### welds
- 联管节 gap 模型空间测量（页空间被 warp 拉大误判）；焊耦合经焊点派生但中心线须连续
- socket weld 画方括号朝插入件；boss 站开根部 0.9mm；tie band 1e-3 容差
- 焊点编号覆盖：稳定键=`uci:{uci}` 优先、缺 UCI 回退 `pt:{x:.3f},{y:.3f},{z:.3f}`（布局/分页无关）；允许重复号、只动覆盖点、不落库（RenderOptions.weld_number_overrides 透传）；预览与出图均接入
- 预览 weld 标签三元组 `("weld", 编号, weld_key)`；GUI 单击改号、清空=删覆盖
- 编号 JSON：平铺 `{weld_key: 编号}`，文件名 `{stem}-焊点编号.json`，导出 utf-8/导入 utf-8-sig（容忍 BOM）；GUI 按路径分桶

### 合并出图
- GUI 勾选 ≥2 个 PCF → render_merged_pdf：load→**deepcopy**→merge_documents（**五项单位声明 UNITS-BORE/CO-ORDS/BOLT-LENGTH/BOLT-DIA/WEIGHT 全部一致才允许合并**，任一不同即 MergeError；同义写法归一后比较 MM. = MM 等；料号冲突重编号、重建 MATERIALS 段）→ 合并图为唯一 sheet 建 cont_map → render_pdf；只出 PDF 不写 CSV/sidecar
- 合并后管线间对侧在本图按「管线直通」画实线连通、不出 SEE ISO 接图块；BOM 同料号并数量、焊点编号全系统连续；图名=首文件-次文件…合并（>3 截断加"等"）；焊点覆写表按 weld key 并集透传
- 合并 PCF 头段按系统图格式收尾：SYSTEM-ISOMETRIC-REFERENCE <合并图名> → 缩进 `HIGHEST-WELD-NUMBER`（源文件自带则挪到此位，无则补 `1 1024`）→ 首条 PIPELINE-REFERENCE，HIGHEST 与 PIPELINE-REFERENCE 分开各占一行
- 合并减法（A1 横向固定，不走出图设置）：show_dimensions/show_bom/show_welds=False；**不画管架与流向箭头**（文档级剔除→链式扫不到自然不撑）；剔双写 CONTINUATION/EXCLUDE 边界客侧副本（同 type+skey+连接点逐点容差重合且归属件在本图才剔）；管线配色 14 色按线着色
- 合并预览：render_merged_scene（preview=True 多页场景）；_preview_path 置 None（无单一文件桶，改号禁用）
- **系统图 PCF**：判定=is_system_pcf（文件头 `SYSTEM-ISOMETRIC-REFERENCE <图名>`）；预览/批量一律按合并样式（A1/减法/配色/直通 neighbour_docs={stem:doc}/只出 PDF）；GUI 清单显示系统图图号（`_read_pipeline_reference` 优先取 SYSTEM-ISOMETRIC-REFERENCE 的名字，普通文件仍取首条 PIPELINE-REFERENCE）并加「[系统图]」后缀；系统图允许参与跨文件合并；减法必须 deepcopy 副本防写穿 render_set 缓存

### 球标与 GUI
- callout 单一风格；切割件标注中点优先四分点逃生；垫片/螺栓并入任一端法兰、无法兰单独球标；标题栏标签低一级仅值用 _SHEET_FONT 8.0
- 管材球标跳过 CONTINUATION/EXCLUDE 虚线副本（虚线管有锚点但同料号键命中实管 BOM 行=假记料）；虚线弯头走 _draw_phantom_mate 无锚点天然不标，勿"顺手"统一
- 仪表位号圈标注链最末统一放置（callouts 后、图框家具前）
- 变径「大X小」标签：**原位首选+小幅左右滑避让**（±8mm×跨向抬 3 档）；压碰判定=墨迹 OBB（SAT，各留 0.5mm 呼吸位——AABB 会把平行紧邻线误报压实）；罚分实线 8/虚线 25/压框 30/挪动 0.6·dist+0.3·slide+1.5·抬档；标签画在球标之前并登记墨迹框
- **等级分界（仅非比例模式）**：连接件两侧 PIPPING-SPEC 不同→连接件处画尺寸界线式长分界线，**只画尺寸标注所在侧一条**；跨向=`_across_v` 同法兰杠规则（回退 _iso_cross_dir）；文字 iso_text 平面剪切与尺寸数字同帧（5pt）；两枚号沿线末端**沿管轴上下对开**、离主管等距、近端各贴 tip、上号条顶沿线探出 ~w/4；被占沿管轴滑档（1.5mm×8）避让全部墨迹；**优先级=尺寸后**（标注链：尺寸→等级分界→变径标签→球标）；**侧选择=整个翻转**（主侧两枚干净即用、否则线连两枚整体翻对侧、两侧皆脏取总分低）；线长=_ink_reach（兜底 12mm 钳 34mm 图框钳位；文字量测按框心归属+最近边，禁取远角点）；线段只认近平行管轴 |cos|≥0.92；沿管轴不写「A→B」整串；检测=_spec_break_sites（BFS 深度 3 只收材料叶、点积分两侧取多数等级；法兰 GASKET+BOLT <2tol 去重）；_draw_spec_breaks 只登记任务、落笔在尺寸/变径标签之后
- 预览球标/BOM：预览**不画** BOM 表/项号球标/图框，但**占位同 PDF**（bom_w/title_h 不清零——几何与内容分离）
- 预览旋转文字与出图同向：场景 rotation 矩阵按 y-down 视觉合成 `(cos,-sin,sin,cos)`；矩阵文字回放走 PIL 真仿射斜切（_pil_matrix_text：RGBA 草稿→SceneItem.matrix 仿射→paste；**锚点必须先过 CTM 映到页面毫米**——pts[0] 是变换前局部坐标）；水平文字走 Tk；无 PIL 回退逐字符旋转
- **预览焊点悬停=本体直接变色**：盖 bbox×k 实心橙椭圆（与本体一样大，无外扩）；预览交互"随缩放"必须从本体几何 bbox×k 推屏幕尺寸
- **预览翻页栏常驻「操作」行导出表格右侧**：控件固定占位在预览区外，多页/单页切换画布高度恒定；多页显示 SHT n/N 边界禁用◀▶、单页/无场景置空禁用
- **GUI↔渲染器接缝规则**：跨进程/跨层键全部 normpath 化（Tk join 混合分隔符 vs str(Path) 全反斜杠 Windows 永远 miss）；NTS 多页预览翻页取 `(scene.pages or [scene])[_preview_page].items`（顶层 items 只是第 1 页）；编号 JSON 嵌套同名导出用完整路径键、导入 isabs→normpath 精确匹配+stem 仅唯一时分发；健壮性：孔径 max() 过滤 None、find_symbol_full 判 None、_measure_chain 需 len(eps)>=2、render_set 按 by_path 精确取、编排层 _measure_chain/split_pages 兜底整页回退

### __init__ 本地修改
- BOM 跳无 ITEM-CODE 焊缝；项号/气球固定行序号 1..N（原料号存 code 列）；直管气球标 BOM 项号
- SUPPORT/FLOW-ARROW 优先 .ASC 符号库（SUPPORT-DIRECTION/FLOW 控向，无库回退内置，箭头不进 BOM）；asc_symbols.py 为本地新增解析器（见 symbols/ASC符号格式规则.md）

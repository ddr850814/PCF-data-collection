"""PCF 轴测图渲染适配层

基于 pcf2iso（github.com/ProcessQualitySolutions/pcf2iso, MIT）实现：
- 输入 .pcf 文件（或目录），输出单线轴测图 PDF + 焊缝/BOM/切割清单 CSV + 标注 sidecar
- 批量渲染时自动解析跨图纸续接（CONT. ON 标注）
- 可作为模块调用（render_pcf_files），也可命令行使用

命令行示例:
    python pcf_renderer.py D:\\data\\pcf --out-dir D:\\data\\iso --north-axis Y --quadrant NE
"""

from __future__ import annotations

import argparse
import csv
import os
import threading
from pathlib import Path

from pcf import (
    ConnectivityGraph,
    RenderOptions,
    build_continuation_map,
    default_split_distance,
    format_feet_inches,
    format_mm,
    is_metric_units,
    is_sheet_pcf,
    load,
    render_pdf,
    sidecar_path,
    write_sidecar,
)


# ========== CSV 导出（与 pcf2iso scripts/_common.py 一致） ==========

def _welds_csv_path(pdf_path: Path) -> Path:
    """Weld list CSV path: sibling of the PDF with a _welds.csv suffix."""
    return pdf_path.with_name(pdf_path.stem + "_welds.csv")


def _bom_csv_path(pdf_path: Path) -> Path:
    """BOM CSV path: sibling of the PDF with a _bom.csv suffix."""
    return pdf_path.with_name(pdf_path.stem + "_bom.csv")


def _cuts_csv_path(pdf_path: Path) -> Path:
    """Cut list CSV path: sibling of the PDF with a _cuts.csv suffix."""
    return pdf_path.with_name(pdf_path.stem + "_cuts.csv")


def csv_output_encoding(encoding: str) -> str:
    """CSV 写出编码：跟随所选编码；auto（读入时自动识别）→ utf-8-sig。

    utf-8-sig 带 BOM，中文 Excel 双击即可正确显示；显式选了 utf-8 时也
    统一带 BOM 写出；GBK/GB18030 等编码则原样写出，与读入编码体系一致。
    """
    if encoding in ("auto", "utf-8"):
        return "utf-8-sig"
    return encoding


def _safe_cell(value):
    """CSV 单元格防 Excel 公式注入：以 = + - @ 开头的文本前置 ' 前缀。

    PCF 描述/备注来自输入文件，攻击性内容如 `=HYPERLINK(...)` 会在
    Excel 打开时被当公式执行；数字列（int/float）原样返回不受影响。
    """
    if isinstance(value, str) and value.lstrip()[:1] in ("=", "+", "-", "@"):
        return "'" + value
    return value


def _safe_row(cells: list) -> list:
    """Apply the Excel formula-injection guard to every cell of a row."""
    return [_safe_cell(v) for v in cells]


def _write_welds_csv(result, path: Path, encoding: str = "utf-8-sig") -> Path:
    """Write the weld list CSV: one row per weld, utf-8-sig by default."""
    fields = [
        "weld_number", "label", "joint", "nps", "x_mm", "y_mm",
        "page_width_mm", "page_height_mm",
        "world_x", "world_y", "world_z", "pipeline", "description", "uci",
        "neighbors", "spool", "notes", "sheet", "map_item_id",
    ]
    with open(path, "w", newline="", encoding=encoding, errors="replace") as handle:
        writer = csv.writer(handle)
        writer.writerow(fields)
        for weld in result.welds:
            writer.writerow(_safe_row([
                weld.number, weld.label, weld.joint or "", weld.nps,
                weld.x_mm, weld.y_mm,
                result.page_width_mm, result.page_height_mm,
                weld.world_x, weld.world_y, weld.world_z,
                weld.pipeline, weld.description or "", weld.uci,
                weld.neighbors, weld.spool, weld.notes, weld.sheet, "",
            ]))
    return path


def _write_bom_csv(result, doc, path: Path, encoding: str = "utf-8-sig") -> Path:
    """Write the BOM CSV; PIPE rows get length text in the doc's units."""
    fields = ["item", "code", "description", "nps", "class", "qty", "length_text",
              "length_in", "weight", "ucis", "sheet"]
    metric = is_metric_units(doc.units_coords)
    with open(path, "w", newline="", encoding=encoding, errors="replace") as handle:
        writer = csv.writer(handle)
        writer.writerow(fields)
        for line in result.bom:
            if line.cls == "PIPE":
                length_text = (format_mm(line.length_in * 25.4) if metric
                               else format_feet_inches(line.length_in))
            else:
                length_text = ""
            writer.writerow(_safe_row([
                line.item, getattr(line, "code", ""), line.description, line.nps,
                line.cls, line.qty,
                length_text, round(line.length_in, 3), round(line.weight, 3),
                line.ucis, line.sheet,
            ]))
    return path


def _write_cuts_csv(result, doc, path: Path, encoding: str = "utf-8-sig") -> Path:
    """Write the cut list CSV, sorted by cut length descending."""
    units = doc.units_coords
    fields = ["cut", "item_code", "description", "spool", "pipeline", "nps",
              "cut_length", "cut_length_text", "raw_length", "length_source",
              "direction", "end1_connection", "end1_joins", "end1_weld_gap",
              "end2_connection", "end2_joins", "end2_weld_gap", "uci", "sheet"]
    with open(path, "w", newline="", encoding=encoding, errors="replace") as handle:
        writer = csv.writer(handle)
        writer.writerow(fields)
        for piece in sorted(result.cut_pieces, key=lambda p: -p.cut_length):
            e1, e2 = piece.end1_info, piece.end2_info
            writer.writerow(_safe_row([
                piece.label, piece.item_code or "", piece.description or "",
                piece.spool or "", piece.pipeline, piece.nps,
                round(piece.cut_length, 4), piece.cut_length_text(units),
                round(piece.raw_length, 4), piece.length_source, piece.direction,
                e1.connection if e1 else "", e1.adjacent if e1 else "",
                e1.weld_gap if e1 and e1.weld_gap is not None else "",
                e2.connection if e2 else "", e2.adjacent if e2 else "",
                e2.weld_gap if e2 and e2.weld_gap is not None else "",
                piece.uci or "", piece.sheet,
            ]))
    return path


# ========== 渲染入口 ==========

def _render_write_all(doc, options, pdf_path: Path, csv_encoding: str):
    """渲染单文件并原子落盘全部产物：PDF/三张 CSV 均先写同目录 .tmp，
    全部暂存成功后才依次 os.replace 覆盖正式文件，最后写 sidecar。

    任一环节失败直接抛异常交由调用方记 failure——正式文件原地不动，
    不会出现"新 PDF 配旧 CSV"的半更新状态。返回渲染 result。"""
    pdf_tmp = pdf_path.with_name(pdf_path.name + ".tmp")
    csv_files = (_welds_csv_path(pdf_path), _bom_csv_path(pdf_path),
                 _cuts_csv_path(pdf_path))
    staged: list[Path] = []
    try:
        result = render_pdf(doc, pdf_tmp, options)
        staged.append(pdf_tmp)
        for writer, target, needs_doc in (
                (_write_welds_csv, csv_files[0], False),
                (_write_bom_csv, csv_files[1], True),
                (_write_cuts_csv, csv_files[2], True)):
            tmp = target.with_name(target.name + ".tmp")
            if needs_doc:
                writer(result, doc, tmp, encoding=csv_encoding)
            else:
                writer(result, tmp, encoding=csv_encoding)
            staged.append(tmp)
        # 提交阶段：全部暂存成功才动正式文件（先表后图，表被占用
        # 时整体失败可重试，不会留下错配）
        for target, tmp in zip(csv_files, staged[1:]):
            tmp.replace(target)
            staged.remove(tmp)
        pdf_tmp.replace(pdf_path)
        staged.remove(pdf_tmp)
        write_sidecar(sidecar_path(pdf_path), result.dimensions,
                      doc.units_coords)
        return result
    finally:
        for tmp in staged:
            try:
                tmp.unlink(missing_ok=True)
            except OSError:
                pass


def collect_pcf_files(paths) -> list[Path]:
    """展开文件/目录参数为排序后的 .pcf 文件列表"""
    out = []
    for arg in paths:
        path = Path(arg)
        if path.is_dir():
            out.extend(sorted(path.glob("*.pcf")))
        elif path.is_file():
            out.append(path)
        else:
            raise FileNotFoundError(f"未找到: {arg}")
    if not out:
        raise FileNotFoundError("目录中没有 .pcf 文件")
    return out


# ========== 预览用整套图纸缓存（续接标注/幻影件需要邻图数据） ==========

_SET_CACHE: dict = {}
_SET_LOCK = threading.Lock()
_SET_CACHE_MAX = 4   # 最多同时保留几个目录的整套数据


def _folder_stamp(folder: str) -> tuple:
    """目录内全部 .pcf 的（文件名, mtime）指纹，任一变动即缓存失效。"""
    try:
        return tuple(sorted(
            (e.name, e.stat().st_mtime_ns)
            for e in os.scandir(folder)
            if e.name.lower().endswith(".pcf") and e.is_file()))
    except OSError:
        return ()


def render_set(pcf_path, encoding="auto"):
    """返回 (neighbour_docs, cont_map)：整套图纸的文档表与续接表。

    预览只画单条管线，但 SEE ISO/SHT/坐标续接标注与分图幻影件必须
    拿到邻图文档才能解析绘制（同 render_pcf_files 的批量路径）。按
    目录把整套文档与续接表缓存起来，首次点击加载全套、之后即时复
    用；目录内任一 .pcf 变动自动重建。预览在 GUI 后台线程触发，用
    锁保证只建一份。
    """
    folder = os.path.dirname(os.path.abspath(str(pcf_path)))
    stamp = _folder_stamp(folder)
    key = (folder, encoding)
    with _SET_LOCK:
        hit = _SET_CACHE.get(key)
        if hit is not None and hit[0] == stamp:
            return hit[1], hit[2]
    loaded = []
    for p in collect_pcf_files([folder]):
        try:
            loaded.append((p, load(p, encoding=encoding)))
        except Exception as e:
            # 单个坏文件跳过，不拖垮整套缓存；预览目标本身坏时下方
            # docs.get(stem) or load() 仍会重新加载并报错给用户
            print(f"警告: 跳过损坏的 PCF 文件 {p.name}: {e}")
    if not loaded:
        raise RuntimeError(f"目录内没有可解析的 PCF 文件: {folder}")
    try:
        cont_map = build_continuation_map([(p.stem, d) for p, d in loaded])
    except Exception:
        cont_map = {}   # 续接解析失败不阻塞预览
    docs = {p.stem: d for p, d in loaded}
    stamp = _folder_stamp(folder)
    with _SET_LOCK:
        _SET_CACHE[key] = (stamp, docs, cont_map)
        while len(_SET_CACHE) > _SET_CACHE_MAX:
            _SET_CACHE.pop(next(iter(_SET_CACHE)))
    return docs, cont_map


def render_preview_bytes(pcf_path, north_axis=None, quadrant=None, paper=None,
                         to_scale=False, nts_min_mm=None, nts_max_mm=None,
                         skew_deg=None, encoding="auto"):
    """实时预览：渲染单条管线的纯图面（无图框/标题栏/材料表），返回 PDF 字节。

    供 GUI 管线清单点击时后台调用，不出文件、不带图纸家具。
    """
    from pcf import RenderOptions, load, render_pdf as _render_pdf

    options = RenderOptions(preview=True)
    if north_axis:
        options.north_axis = north_axis
    if quadrant:
        options.quadrant = quadrant
    if paper:
        options.paper = paper
    options.not_to_scale = not to_scale
    if nts_min_mm is not None:
        options.nts_min_mm = float(nts_min_mm)
    if nts_max_mm is not None:
        options.nts_max_mm = float(nts_max_mm)
    if skew_deg is not None:
        options.skew_deg = float(skew_deg)

    docs, cont_map = render_set(pcf_path, encoding=encoding)
    stem = Path(pcf_path).stem
    doc = docs.get(stem) or load(pcf_path, encoding=encoding)
    options.continuations = cont_map.get(stem, [])
    options.neighbour_docs = docs
    import tempfile
    fd, tmp = tempfile.mkstemp(suffix=".pdf")
    os.close(fd)
    try:
        _render_pdf(doc, tmp, options)
        with open(tmp, "rb") as f:
            return f.read()
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


def render_preview_scene(pcf_path, north_axis=None, quadrant=None, paper=None,
                         to_scale=False, nts_min_mm=None, nts_max_mm=None,
                         skew_deg=None, encoding="auto",
                         bom_col_ratios=None, cut_col_ratios=None,
                         weld_number_overrides=None):
    """实时预览（全矢量）：渲染单条管线的纯图面，返回 (SceneModel, RenderResult)。

    与 render_preview_bytes 同参数体系，但走矢量场景后端——不经临时
    PDF/PyMuPDF 栅格化，GUI 主线程直接回放 SceneModel；RenderResult
    携带焊点页坐标等元数据。
    """
    from pcf import RenderOptions, load, render_scene

    options = RenderOptions(preview=True)
    if north_axis:
        options.north_axis = north_axis
    if quadrant:
        options.quadrant = quadrant
    if paper:
        options.paper = paper
    options.not_to_scale = not to_scale
    if nts_min_mm is not None:
        options.nts_min_mm = float(nts_min_mm)
    if nts_max_mm is not None:
        options.nts_max_mm = float(nts_max_mm)
    if skew_deg is not None:
        options.skew_deg = float(skew_deg)
    # 材料表/切管表列宽比例（GUI 出图设置分区条拖出）；None=默认布局
    options.bom_col_ratios = list(bom_col_ratios) if bom_col_ratios else None
    options.cut_col_ratios = list(cut_col_ratios) if cut_col_ratios else None
    # 焊点编号覆盖（预览点击改号/导入 JSON）：空表/None = 纯自动编号
    options.weld_number_overrides = weld_number_overrides or None

    docs, cont_map = render_set(pcf_path, encoding=encoding)
    stem = Path(pcf_path).stem
    doc = docs.get(stem) or load(pcf_path, encoding=encoding)
    options.continuations = cont_map.get(stem, [])
    options.neighbour_docs = docs
    return render_scene(doc, options)


def render_pcf_files(pcf_paths, out_dir, north_axis=None, quadrant=None,
                     paper=None, project="", job="", revision=None,
                     notes=None, properties=None, to_scale=False,
                     spool_key=None, detect_ffw=False,
                     nts_min_mm=None, nts_max_mm=None, skew_deg=None,
                     encoding="auto", csv_encoding=None,
                     bom_col_ratios=None, cut_col_ratios=None,
                     weld_number_overrides=None,
                     progress_cb=None, failures=None,
                     workers=None, cancel_event=None) -> list[dict]:
    """批量渲染 PCF 为轴测图。

    参数:
        pcf_paths:   .pcf 文件或目录列表（一次性传入以解析跨图续接）
        out_dir:     输出目录
        north_axis:  哪根 PCF 轴是 plant north（Y/X/Y-decreasing/X-decreasing）
        quadrant:    轴测视角象限（NE/NW/SW/SE，重叠时换象限重画）
        paper:       图纸尺寸（tabloid/a3/letter/a4）
        project/job/revision/notes/properties: 标题栏内容
        to_scale:    True=按真实比例；False=示意画法（默认，压缩/拉伸管段便于阅读）
        spool_key:   分段属性名（如 SPOOL-IDENTIFIER）。设置后按该属性值标注分段，
                     跨段焊缝自动判定为现场焊（F.W.）。仅影响图面，不改数据
        detect_ffw:  检测现场调整焊（端面刚好贴合、无焊缝记录的接头）
        encoding:    PCF 读入编码（auto/gbk/utf-8/utf-8-sig/gb18030，
                     auto=GBK 优先，同收集器）
        csv_encoding: CSV 导出编码；默认跟随 encoding（auto/utf-8 → utf-8-sig
                     带 BOM，中文 Excel 双击可读；gbk/gb18030 原样写出）
        weld_number_overrides: 焊点编号覆盖 {pcf 路径字符串: {weld_key: 编号}}，
                     与 GUI 预览改号/编号 JSON 同一份数据；PDF 焊点表与
                     _welds.csv 同步生效，缺省/空表 = 纯自动编号
        progress_cb: 可选回调 cb(msg, current, total)
        failures:    可选 list，单文件解析/渲染失败的 (文件名, 错误简述)
                     会追加进来（单文件失败不中止整批，跳过继续）
        workers:     并行渲染进程数。None=自动（CPU 核数，封顶 8）；
                     1=单进程串行（逐文件解析→渲染）。并行时每个 worker
                     进程独立解析整套文档——接图标注需要全邻图，与串行
                     输出逐字节一致，仅排版进度消息顺序可能交错
        cancel_event: 可选 threading.Event，GUI 批量出图取消用。串行在
                     文件之间检查；并行取消尚未开始的任务，正在渲染的
                     当前文件会跑完。已完成文件的输出保留，不计为失败

    返回: 成功文件的摘要列表 [{pcf, pdf, welds, bom, cuts, warnings}, ...]
    """
    if csv_encoding is None:
        csv_encoding = csv_output_encoding(encoding)
    if failures is None:
        failures = []
    files = collect_pcf_files(pcf_paths)
    # 图纸号=文件名 stem 是续接表/邻图表/输出文件名的唯一标识：不同目录的
    # 同名文件会使文档表互相覆盖、PDF/CSV 同名互写（并行时主文档都会错配），
    # 属于歧义输入，直接拒绝并列出冲突，提示重命名
    by_stem: dict[str, list[str]] = {}
    for p in files:
        by_stem.setdefault(p.stem, []).append(str(p))
    clashes = {k: v for k, v in by_stem.items() if len(v) > 1}
    if clashes:
        detail = "; ".join(f"{k}: {', '.join(v)}" for k, v in clashes.items())
        raise ValueError(
            f"存在同名 PCF 文件（图纸号冲突，续接标注与输出文件无法区分），"
            f"请重命名后再出图: {detail}")
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)

    total = len(files)

    def report(msg, current):
        if progress_cb:
            progress_cb(msg, current, total)

    # 出图设置装成一份数据：串行循环与并行 worker 共用同一套参数装配，
    # 防止两条路径参数漂移；全部是可 pickle 的标量/容器，可直接发给子进程
    common = dict(
        out_dir=str(out.resolve()), csv_encoding=csv_encoding,
        encoding=encoding,
        north_axis=north_axis, quadrant=quadrant, paper=paper,
        project=project, job=job, revision=revision, notes=notes,
        properties=properties, to_scale=to_scale, spool_key=spool_key,
        detect_ffw=detect_ffw, nts_min_mm=nts_min_mm,
        nts_max_mm=nts_max_mm, skew_deg=skew_deg,
        bom_col_ratios=list(bom_col_ratios) if bom_col_ratios else None,
        cut_col_ratios=list(cut_col_ratios) if cut_col_ratios else None,
    )

    if workers is None:
        workers = _auto_workers(total)
    if workers > 1 and total > 1:
        return _render_parallel(files, common, weld_number_overrides,
                                report, failures, total, workers, cancel_event)

    # 先全部解析（续接标注需要知道整套图纸的信息）；单文件失败记录后继续
    report("解析 PCF 文件...", 0)
    loaded = []
    cancelled = False
    for i, path in enumerate(files):
        if cancel_event is not None and cancel_event.is_set():
            cancelled = True
            report("已取消", i)
            break
        try:
            report(f"解析 {path.name}", i)
            loaded.append((path, load(path, encoding=encoding)))
        except Exception as e:
            failures.append((path.name, f"解析失败: {e}"))

    if cancelled:
        # 解析阶段就取消：不再做断连预检/续接图计算，直接结束
        report("已取消", len(loaded))
        return []

    # 渲染前断连预检（只读检查，不改数据）：文件包含多个不连通管段组时给出警告
    split_warnings: dict[str, str] = {}
    try:
        for path, doc in loaded:
            warn = _split_warning(path, doc, not common.get("to_scale", False))
            if warn:
                split_warnings[path.name] = warn
    except Exception:
        pass

    cont_map = {}
    report("解析续接关系...", total)
    try:
        cont_map = build_continuation_map([(p.stem, d) for p, d in loaded])
    except Exception:
        cont_map = {}  # 续接解析失败不阻塞出图

    # 整套文档表：分图幻影件需要邻图数据才能把断点对侧的紧邻零件
    # 画成虚线幻影（见 render.RenderOptions.neighbour_docs）
    neighbour_docs = {p.stem: d for p, d in loaded}

    summaries = []
    for i, (path, doc) in enumerate(loaded):
        if cancel_event is not None and cancel_event.is_set():
            cancelled = True
            report("已取消", i)
            break
        try:
            report(f"渲染 {path.name}", i + 1)
            options = _prepare_options(path, common,
                                       cont_map.get(path.stem, []),
                                       neighbour_docs)
            # 焊点编号覆盖随出图生效（PDF 焊点表 + welds CSV 同源 result.welds）
            if weld_number_overrides:
                options.weld_number_overrides = weld_number_overrides.get(str(path)) or None

            pdf_path = out / (path.stem + ".pdf")
            dims_file = sidecar_path(pdf_path)
            if dims_file.is_file():
                options.dims_sidecar = str(dims_file)  # 已有的人工标注覆写继续生效

            result = _render_write_all(doc, options, pdf_path,
                                       csv_encoding)

            warnings = list(result.warnings)
            if path.name in split_warnings:
                warnings.insert(0, split_warnings[path.name])
            summaries.append({
                "pcf": str(path), "pdf": str(pdf_path),
                "welds": len(result.welds), "bom": len(result.bom),
                "cuts": len(result.cut_pieces),
                "warnings": warnings,
            })
        except Exception as e:
            # 单文件失败不中止整批：记录 (文件名, 错误简述) 后继续
            failures.append((path.name, f"渲染失败: {e}"))

    report("已取消" if cancelled else "完成",
           len(summaries) if cancelled else total)
    return summaries


def _build_merged_document(entries, encoding="auto", progress_cb=None):
    """合并出图/合并预览共用：加载 → 按管线过滤 → deepcopy → merge_documents。

    entries: [(Path, 管线号列表或 None=整文件)]。返回 (合并文档, 文件列表,
    MergeResult)。合并走 pcf.merge_documents（料号冲突自动重编号）；传入
    文档先深拷贝，避免料号重编写穿 GUI 的整套文档缓存（预览/单图出图共用）。
    """
    from copy import deepcopy

    from pcf import merge_documents

    report = progress_cb or (lambda *a: None)
    entries = [(Path(p), refs) for p, refs in entries]
    files = [p for p, _ in entries]
    merged_docs = []
    for i, (path, refs) in enumerate(entries):
        report(f"解析 {path.name}", i, len(files))
        doc = load(path, encoding=encoding)
        if refs is not None:
            wanted = {r.upper() for r in refs}
            doc.pipelines = [pl for pl in doc.pipelines
                             if pl.reference.upper() in wanted]
            if not doc.pipelines:
                raise ValueError(f"{path.name}: 未找到选中的管线 {sorted(wanted)}")
        merged_docs.append(deepcopy(doc))
    if len(merged_docs) < 2:
        raise ValueError("合并出图至少需要两个 PCF 文件")

    report("合并文档...", len(files), len(files))
    result = merge_documents(merged_docs)
    doc = result.document
    # 合并总图不画管架（用户定稿）：系统图看走向/焊点/接图关系，支架/支座
    # 在多线同廊的合并图上成片穿插只会压住管线。文档级剔除——布局/尺寸/
    # BOM 汇总同步不含管架，单线出图不受影响。
    from pcf.skeys import classify
    for pipeline in doc.pipelines:
        pipeline.components = [
            c for c in pipeline.components
            if classify(c.type, c.skey) != "SUPPORT"]
    # 剔除双写边界的客侧副本（用户定稿 2026-12）：CONTINUATION 副本代表
    # "对侧图的边界件"按虚线示意——合并把对侧合进来后，归属侧实件已在本
    # 图（同坐标双写），副本虚线与实线重叠成多余杂线。判定：副本与某个
    # 非副本实件同类型且连接点容差重合 → 剔除；对侧未合入的副本（无归属
    # 件匹配）保留——它仍是对外部图的虚线示意。单线出图不经此路径不动。
    from pcf import geometry as _geo
    _tol = _geo.model_tolerance(doc)
    _owners: list[tuple[str, int, list]] = []
    for pipeline in doc.pipelines:
        for c in pipeline.components:
            if c.is_continuation_copy():
                continue
            _owners.append((c.type.upper(), c.skey,
                            [p.xyz for p in c.connection_points()]))

    def _owner_present(copy) -> bool:
        cps = [p.xyz for p in copy.connection_points()]
        if not cps:
            return False
        for t, sk, pts in _owners:
            if t != copy.type.upper() or sk != copy.skey or len(pts) != len(cps):
                continue
            if all(any(_geo.dist(a, b) <= _tol for b in pts) for a in cps):
                return True
        return False

    for pipeline in doc.pipelines:
        pipeline.components = [
            c for c in pipeline.components
            if not (c.is_continuation_copy() and _owner_present(c))]
    return doc, files, result


def _merged_sheet_name(files) -> str:
    """合并图名：合并-<首文件>[-<次文件>...，最多列 3 个，多则加"等"]"""
    stems = [p.stem for p in files]
    if len(stems) > 3:
        stem = "-".join(stems[:3]) + "等合并"
    else:
        stem = "-".join(stems) + "合并"
    return "".join(c for c in stem if c not in '\\/:*?"<>|') or "合并图"


# 合并总图管线配色：可辨色循环（打印友好，避开黑/白/过亮）
_PIPELINE_PALETTE = [
    (192, 0, 0),     # 红
    (0, 112, 192),   # 蓝
    (0, 145, 64),    # 绿
    (237, 125, 49),  # 橙
    (112, 48, 160),  # 紫
    (0, 150, 150),   # 青
    (168, 94, 33),   # 棕
    (199, 0, 143),   # 品红
    (130, 120, 20),  # 橄榄
    (90, 90, 90),    # 灰
    (0, 66, 128),    # 深蓝
    (139, 0, 0),     # 深红
    (40, 110, 40),   # 深绿
    (85, 50, 120),   # 深紫
]


def _pipeline_colors(doc) -> dict:
    """按合并文档管线序分配颜色：同线同色，超出调色板循环。"""
    out: dict = {}
    for i, pipeline in enumerate(doc.pipelines):
        ref = (pipeline.reference or "").strip()
        if ref and ref not in out:
            out[ref] = _PIPELINE_PALETTE[i % len(_PIPELINE_PALETTE)]
    return out


def render_merged_pdf(entries, out_dir, north_axis=None, quadrant=None,
                      paper=None, project="", job="", revision=None,
                      notes=None, properties=None, to_scale=False,
                      spool_key=None, detect_ffw=False,
                      nts_min_mm=None, nts_max_mm=None, skew_deg=None,
                      encoding="auto", bom_col_ratios=None,
                      cut_col_ratios=None, weld_number_overrides=None,
                      progress_cb=None) -> dict:
    """合并出图：把选中的 PCF 按厂区坐标合成一个虚拟文档，渲染为一份 PDF。

    entries: [(Path, 管线号列表或 None=整文件)]。同一文件夹导出的文件共享
    厂区坐标系，合并后管线间 END-CONNECTION 声明的对侧就在本图——按
    「管线直通」画实线连通，不再出 SEE ISO 接图块；BOM 同料号自动并数量，
    焊点编号全系统连续。只出 PDF，不写 CSV/sidecar。
    """
    # 合并总图固定 A1 横向（用户定稿 2026-12）：系统图幅面不走出图设置——
    # 多线大图的图例栏/图框/标题栏版式按 A1 定版，参数传入值一律覆盖。
    paper = "a1"
    report = progress_cb or (lambda *a: None)
    merged, files, merge_result = _build_merged_document(
        entries, encoding=encoding, progress_cb=report)
    stem = _merged_sheet_name(files)

    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    pdf_path = out / (stem + ".pdf")

    report("解析续接关系...", len(files), len(files))
    try:
        cont_map = build_continuation_map([(stem, merged)])
    except Exception:
        cont_map = {}
    neighbour_docs = {stem: merged}

    common = dict(
        out_dir=str(out.resolve()), north_axis=north_axis, quadrant=quadrant,
        paper=paper, project=project, job=job, revision=revision, notes=notes,
        properties=properties, to_scale=to_scale, spool_key=spool_key,
        detect_ffw=detect_ffw, nts_min_mm=nts_min_mm,
        nts_max_mm=nts_max_mm, skew_deg=skew_deg,
        bom_col_ratios=list(bom_col_ratios) if bom_col_ratios else None,
        cut_col_ratios=list(cut_col_ratios) if cut_col_ratios else None,
    )
    options = _prepare_options(pdf_path, common, cont_map.get(stem, []),
                               neighbour_docs)
    # 合并图与单线图的区别（用户定稿）：系统总图只看管线走向/焊点/接图
    # 关系——不出尺寸标注，PDF 也不出材料表/切管表/项号球标（图面右侧
    # 让位给管线，明细数据仍进返回汇总）。要材料明细走单线出图。
    options.show_dimensions = False
    options.show_bom = False
    options.show_welds = False
    options.pipeline_colors = _pipeline_colors(merged)
    if weld_number_overrides:
        # 各文件的焊点覆写按 weld key 取并集（合并图焊点编号全局连续）
        union: dict = {}
        for ov in weld_number_overrides.values():
            union.update(ov or {})
        options.weld_number_overrides = union or None

    report(f"渲染 {stem}.pdf", len(files), len(files))
    # 原子落盘：崩溃残留只会是 .tmp，不冒充正式合并图
    pdf_tmp = pdf_path.with_name(pdf_path.name + ".tmp")
    try:
        rendered = render_pdf(merged, pdf_tmp, options)
        pdf_tmp.replace(pdf_path)
    finally:
        if pdf_tmp.exists():
            pdf_tmp.unlink()
    warnings = list(rendered.warnings) + list(merge_result.warnings)
    return {
        "pdf": str(pdf_path), "pcf": [str(p) for p in files],
        "welds": len(rendered.welds), "bom": len(rendered.bom),
        "cuts": len(rendered.cut_pieces), "warnings": warnings,
    }


def render_merged_scene(entries, north_axis=None, quadrant=None, paper=None,
                        to_scale=False, nts_min_mm=None, nts_max_mm=None,
                        skew_deg=None, encoding="auto",
                        weld_number_overrides=None):
    """合并预览：合成虚拟文档的纯图面场景（无图框/材料表），返回 (SceneModel, RenderResult)。

    与 render_merged_pdf 同一合并构建（_build_merged_document），GUI 在
    合并出图完成后把预览画布切到合并总显示；焊点覆写取各文件并集传入，
    与合并 PDF 的编号显示一致。
    """
    from pcf import RenderOptions, render_scene

    # 合并总图固定 A1 横向（与 render_merged_pdf 同一定稿）：不走出图设置
    paper = "a1"
    merged, _files, _merge_result = _build_merged_document(entries, encoding)
    stem = _merged_sheet_name(_files)
    try:
        cont_map = build_continuation_map([(stem, merged)])
    except Exception:
        cont_map = {}

    options = RenderOptions(preview=True)
    if north_axis:
        options.north_axis = north_axis
    if quadrant:
        options.quadrant = quadrant
    if paper:
        options.paper = paper
    options.not_to_scale = not to_scale
    if nts_min_mm is not None:
        options.nts_min_mm = float(nts_min_mm)
    if nts_max_mm is not None:
        options.nts_max_mm = float(nts_max_mm)
    if skew_deg is not None:
        options.skew_deg = float(skew_deg)
    # 合并图预览同样不出尺寸（与合并 PDF 同一区别约定）
    options.show_dimensions = False
    options.show_welds = False
    options.pipeline_colors = _pipeline_colors(merged)
    options.continuations = cont_map.get(stem, [])
    options.neighbour_docs = {stem: merged}
    if weld_number_overrides:
        union: dict = {}
        for ov in weld_number_overrides.values():
            union.update(ov or {})
        options.weld_number_overrides = union or None
    return render_scene(merged, options)


def _auto_workers(n_files: int) -> int:
    """默认并行度：CPU 核数封顶 8（每个 worker 要驻留整套文档，核多内存也
    翻倍）；文件数少于进程数时降到文件数，一两张图不值得起进程池。"""
    if n_files < 2:
        return 1
    cpu = os.cpu_count() or 4
    return max(1, min(cpu, 8, n_files))


def _prepare_options(path: Path, common: dict, continuations,
                     neighbour_docs) -> "RenderOptions":
    """单文件 RenderOptions 装配（串行循环与并行 worker 共用）。"""
    options = RenderOptions()
    if common.get("north_axis"):
        options.north_axis = common["north_axis"]
    if common.get("quadrant"):
        options.quadrant = common["quadrant"]
    if common.get("paper"):
        options.paper = common["paper"]
    options.project = common.get("project") or ""
    options.job = common.get("job") or ""
    if common.get("revision") is not None:
        options.revision = common["revision"]
    if common.get("notes"):
        options.notes = list(common["notes"])
    if common.get("properties"):
        options.properties = dict(common["properties"])
    options.not_to_scale = not common.get("to_scale", False)
    # 非比例伸缩与斜管倾斜的可调参数（GUI 出图设置弹窗用）
    if common.get("nts_min_mm") is not None:
        options.nts_min_mm = float(common["nts_min_mm"])
    if common.get("nts_max_mm") is not None:
        options.nts_max_mm = float(common["nts_max_mm"])
    if common.get("skew_deg") is not None:
        options.skew_deg = float(common["skew_deg"])
    # 材料表/切管表列宽比例（GUI 出图设置分区条拖出）；None=默认布局
    if common.get("bom_col_ratios"):
        options.bom_col_ratios = list(common["bom_col_ratios"])
    if common.get("cut_col_ratios"):
        options.cut_col_ratios = list(common["cut_col_ratios"])
    if common.get("spool_key"):
        options.spool_key = common["spool_key"].strip().upper()
    if common.get("detect_ffw"):
        options.detect_ffw = True
    options.drawing_no = path.stem
    options.continuations = continuations
    options.neighbour_docs = neighbour_docs
    return options


def _split_warning(path: Path, doc, not_to_scale: bool = True) -> str | None:
    """断连预检（只读）：文件含多个不连通管段组时的警告文案，无则 None。

    NTS 下分页规划已按连通组隔离：各组自动独立成页、管架跟随最近管段
    不单独成页，文案改为告知拆页结果；1:1 按比例整图无法拆页，保留
    先拆分再出图的建议。
    """
    try:
        if is_sheet_pcf(path):
            return None
        comps = doc.real_components()
        if not comps:
            return None
        distance = default_split_distance(doc.units_coords)
        groups = ConnectivityGraph(comps, distance).connected_sets()
        if len(groups) > 1:
            head = (f"包含 {len(groups)} 个不连通管段组（间距阈值 {distance:g} "
                    f"{doc.units_coords}）")
            if not_to_scale:
                return head + "，不按比例出图时各组自动拆分独立成页，无需手工拆分"
            return head + "，建议先拆分再出图，否则多段会挤在同一张图上"
    except Exception:
        return None
    return None


# ========== 多进程并行渲染（Windows spawn：worker 必须模块级可 pickle） ==========

_PAR_CTX: dict = {}


def _par_init(file_paths, encoding):
    """worker 进程初始化：整套文档解析 + 续接表。

    接图标注/幻影件需要全邻图（与串行同语义），所以每个进程独立解析
    整套文档一次，之后任务只领走单文件的渲染。"""
    docs = {}
    parse_errors = {}
    for p in file_paths:
        try:
            docs[Path(p).stem] = load(p, encoding=encoding)
        except Exception as e:
            parse_errors[p] = f"解析失败: {e}"
    try:
        cont_map = build_continuation_map(list(docs.items()))
    except Exception:
        cont_map = {}  # 续接解析失败不阻塞出图
    _PAR_CTX.update(docs=docs, cont_map=cont_map, parse_errors=parse_errors)


def _par_render_one(path_str: str, common: dict, weld_override) -> dict:
    """并行 worker 任务：渲染单文件 + 写 CSV/sidecar，返回摘要或错误。"""
    path = Path(path_str)
    try:
        doc = _PAR_CTX["docs"].get(path.stem)
        if doc is None:
            raise RuntimeError(_PAR_CTX["parse_errors"].get(path_str, "解析失败"))
        options = _prepare_options(path, common,
                                   _PAR_CTX["cont_map"].get(path.stem, []),
                                   _PAR_CTX["docs"])
        if weld_override:
            options.weld_number_overrides = weld_override

        out = Path(common["out_dir"])
        pdf_path = out / (path.stem + ".pdf")
        dims_file = sidecar_path(pdf_path)
        if dims_file.is_file():
            options.dims_sidecar = str(dims_file)

        result = _render_write_all(doc, options, pdf_path,
                                   common["csv_encoding"])

        split_warning = _split_warning(path, doc,
                                       not common.get("to_scale", False))
        warnings = list(result.warnings)
        if split_warning:
            warnings.insert(0, split_warning)
        return {
            "pcf": str(path), "pdf": str(pdf_path),
            "welds": len(result.welds), "bom": len(result.bom),
            "cuts": len(result.cut_pieces), "warnings": warnings,
        }
    except Exception as e:
        # 单文件失败不中止整批：错误随结果带回主进程
        return {"pcf": str(path), "error": f"渲染失败: {e}"}


def _render_parallel(files, common, weld_number_overrides, report,
                     failures, total, workers, cancel_event=None) -> list[dict]:
    """进程池批量渲染：worker 各自解析整套文档后按文件分派任务。

    进度按完成顺序上报（先完成的先显示）；摘要与失败清单最终按输入
    文件顺序排列，与串行输出一致。"""
    from concurrent.futures import (ProcessPoolExecutor, wait,
                                     FIRST_COMPLETED)

    path_strs = [str(p) for p in files]
    report(f"启动 {workers} 个渲染进程，解析整套文档...", 0)
    overrides_by_path = {}
    if weld_number_overrides:
        overrides_by_path = {s: weld_number_overrides.get(s) or None
                             for s in path_strs}

    by_pcf: dict[str, dict] = {}
    cancelled = False
    pool = ProcessPoolExecutor(max_workers=workers,
                               initializer=_par_init,
                               initargs=(path_strs, common.get("encoding", "auto")))
    futures = {}
    try:
        futures = {pool.submit(_par_render_one, s, common, overrides_by_path.get(s)): s
                   for s in path_strs}
        done = 0
        pending = set(futures)
        while pending:
            # 短超时等待：取消不必等下一张图渲染完才被注意到
            finished, pending = wait(pending, timeout=0.2,
                                     return_when=FIRST_COMPLETED)
            if not finished:
                if cancel_event is not None and cancel_event.is_set():
                    cancelled = True
                    for f in pending:
                        f.cancel()
                    break
                continue
            for fut in finished:
                if fut.cancelled():
                    # 取消后尚未开始、被 cancel_futures 撤下的任务：不是失败
                    continue
                try:
                    res = fut.result()
                except Exception as e:
                    # 进程池级别异常（如 BrokenProcessPool）不打死整批：
                    # 记为该文件失败，其余文件照常收集
                    res = {"pcf": futures[fut], "error": f"渲染进程异常: {e}"}
                by_pcf[res["pcf"]] = res
                done += 1
                report(res.get("error") or f"渲染 {Path(res['pcf']).name}", done)
            if cancel_event is not None and cancel_event.is_set():
                cancelled = True
                for f in pending:
                    f.cancel()      # 尚未开始的任务取消；在跑的会完成
                break
    finally:
        # wait=True 等在跑的文件写完：返回后 GUI 锁才释放，避免下一批
        # 与上一批残留的子进程同时写同一 drawings 目录
        pool.shutdown(wait=True, cancel_futures=True)

    # failures 与 summaries 一样按输入文件顺序排列（完成顺序仅用于进度显示）
    for s in path_strs:
        res = by_pcf.get(s)
        if res and "error" in res:
            failures.append((Path(s).name, res["error"]))
    summaries = [by_pcf[s] for s in path_strs
                 if s in by_pcf and "error" not in by_pcf[s]]
    report("已取消" if cancelled else "完成", done if cancelled else total)
    return summaries


def main(argv=None) -> int:
    """CLI entry point: parse args and batch-render PCF files to PDF + CSV."""
    parser = argparse.ArgumentParser(description="PCF 轴测图批量渲染")
    parser.add_argument("paths", nargs="+", help=".pcf 文件或目录")
    parser.add_argument("--out-dir", default="drawings", help="输出目录（默认 ./drawings）")
    parser.add_argument("--north-axis", choices=["Y", "X", "Y-decreasing", "X-decreasing"],
                        help="哪根 PCF 轴是 plant north（默认 Y）")
    parser.add_argument("--quadrant", choices=["NE", "NW", "SW", "SE"],
                        help="轴测视角象限（默认 SE：北向标指向左上，同 ISOGEN 默认西偏北30°）")
    parser.add_argument("--paper", choices=["tabloid", "a3", "letter", "a4"],
                        help="图纸尺寸（默认 tabloid = 11x17）")
    parser.add_argument("--project", default="", help="标题栏 PROJECT")
    parser.add_argument("--job", default="", help="标题栏 JOB")
    parser.add_argument("--to-scale", action="store_true", help="按真实比例（默认示意画法）")
    parser.add_argument("--spool-key", metavar="KEY",
                        help="分段属性名（如 SPOOL-IDENTIFIER），跨段焊缝自动判定为现场焊 F.W.")
    parser.add_argument("--detect-ffw", action="store_true", help="检测现场调整焊（贴合接头）")
    parser.add_argument("--encoding", default="auto",
                        choices=["auto", "gbk", "utf-8", "utf-8-sig", "gb18030"],
                        help="PCF 读入编码（默认 auto=GBK 优先，同收集器）")
    parser.add_argument("--csv-encoding", default=None,
                        choices=["utf-8", "utf-8-sig", "gbk", "gb18030"],
                        help="CSV 导出编码（默认跟随 --encoding，auto/utf-8 → utf-8-sig）")
    parser.add_argument("--workers", type=int, default=None, metavar="N",
                        help="并行渲染进程数（默认=CPU 核数封顶 8；1=串行）")
    args = parser.parse_args(argv)

    failures = []
    summaries = render_pcf_files(
        args.paths, args.out_dir,
        north_axis=args.north_axis, quadrant=args.quadrant, paper=args.paper,
        project=args.project, job=args.job, to_scale=args.to_scale,
        spool_key=args.spool_key, detect_ffw=args.detect_ffw,
        encoding=args.encoding, csv_encoding=args.csv_encoding,
        progress_cb=lambda msg, cur, tot: print(f"[{cur}/{tot}] {msg}"),
        failures=failures, workers=args.workers)

    for s in summaries:
        print(f"{Path(s['pcf']).name}: 焊缝{s['welds']} BOM{s['bom']} 切割{s['cuts']} -> {s['pdf']}")
        for w in s["warnings"]:
            print(f"  警告: {w}")
    if failures:
        print(f"失败 {len(failures)} 个文件:")
        for name, err in failures:
            print(f"  {name}: {err}")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

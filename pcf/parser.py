"""Lossless PCF parser.

Structure rules (PCF Reference Guide V13):
- A line starting at column 1 is a record: header keyword, PIPELINE-REFERENCE,
  a component type, a connection record, or MATERIALS.
- An indented line (column 5; tabs normalised to 4 spaces) is an attribute of
  the current record.
- Everything after MATERIALS is the materials section, kept verbatim.

The parser never discards or rewrites a line it does not understand: unknown
records become components with zero typed meaning but full raw fidelity, so
``write_document(parse_document(text)) == text``.
"""

from __future__ import annotations

import os
from pathlib import Path

from .model import AttrLine, Component, PcfDocument, Pipeline
from .units import unknown_unit_warnings

_PIPELINE_KEY = "PIPELINE-REFERENCE"


def _is_indented(line: str) -> bool:
    return line.startswith((" ", "\t"))


def parse_document(text: str, source_path: str | None = None) -> PcfDocument:
    """Parse PCF text into a PcfDocument, keeping every line verbatim."""
    newline = "\r\n" if "\r\n" in text else "\n"
    doc = PcfDocument(newline=newline, source_path=source_path)

    lines = text.split("\n")
    # A trailing newline produces one empty final element; drop it but remember.
    trailing_newline = bool(lines) and lines[-1] == ""
    if trailing_newline:
        lines = lines[:-1]
    lines = [line.rstrip("\r") for line in lines]

    doc._had_trailing_newline = trailing_newline  # type: ignore[attr-defined]

    current_pipeline: Pipeline | None = None
    current_component: Component | None = None
    in_materials = False

    for line in lines:
        stripped = line.strip()
        upper = stripped.upper()

        if in_materials:
            doc.materials_lines.append(line)
            continue

        if stripped == "":
            # Preserve blank lines wherever they sit.
            if current_component is not None:
                current_component.attributes.append(AttrLine(line))
            elif current_pipeline is not None:
                current_pipeline.header_lines.append(AttrLine(line))
            else:
                doc.header_lines.append(line)
            continue

        if not _is_indented(line):
            if upper == "MATERIALS":
                in_materials = True
                doc.materials_lines.append(line)
                current_component = None
                continue
            if upper.startswith(_PIPELINE_KEY):
                reference = stripped[len(_PIPELINE_KEY):].strip()
                current_pipeline = Pipeline(reference=reference)
                current_pipeline.raw_line = line
                doc.pipelines.append(current_pipeline)
                current_component = None
                continue
            if stripped.startswith("!"):
                # ISOGEN 注释行（"! Unable to calculate ..." 等）：不是
                # 组件。夹在属性行中间时若照常建组件会把真实组件拦腰
                # 截断——其后的 END-POINT 全被假组件截胡。原样挂回当前
                # 上下文，write 靠 raw 逐字回放，PCF 往返不变。
                if current_pipeline is None:
                    doc.header_lines.append(line)
                elif current_component is None:
                    current_pipeline.header_lines.append(AttrLine(line))
                else:
                    current_component.attributes.append(AttrLine(line))
                continue
            if current_pipeline is None:
                doc.header_lines.append(line)
                continue
            current_component = Component(type=stripped)
            current_pipeline.components.append(current_component)
            continue

        # Indented attribute line.
        if current_component is not None:
            current_component.attributes.append(AttrLine(line))
        elif current_pipeline is not None:
            current_pipeline.header_lines.append(AttrLine(line))
        else:
            doc.header_lines.append(line)

    # 未识别的单位声明在解析时就收集成文档级告警，渲染时并入
    # result.warnings（stderr 兜底网只对 CLI 可见）
    doc.warnings.extend(unknown_unit_warnings(doc.units_coords,
                                              doc.units_bore))
    return doc


def write_document(doc: PcfDocument) -> str:
    """Emit a PcfDocument as PCF text (round-trips the original file)."""
    out: list[str] = []
    out.extend(doc.header_lines)
    for pipeline in doc.pipelines:
        raw = pipeline.raw_line
        if raw is not None and raw.strip()[len(_PIPELINE_KEY):].strip() == pipeline.reference:
            out.append(raw)
        else:
            out.append(f"{_PIPELINE_KEY} {pipeline.reference}".rstrip())
        out.extend(attr.raw for attr in pipeline.header_lines)
        for comp in pipeline.components:
            out.append(comp.type)
            out.extend(attr.raw for attr in comp.attributes)
    out.extend(doc.materials_lines)

    text = doc.newline.join(out)
    if getattr(doc, "_had_trailing_newline", True) and out:
        text += doc.newline
    return text


def _decode_pcf(raw: bytes, encoding: str) -> tuple[str, str]:
    """PCF 字节 → (文本, 实际使用的编码)。auto 的判定规则：BOM →
    UTF-8-SIG / UTF-16；否则 UTF-8 → GBK → GB18030 依次严格试解；latin-1 兜底。
    UTF-8 必须优先：GBK 双字节序列大量是非法 UTF-8 续字节，GBK 文件几乎
    必然 UTF-8 严格解失败落 GBK 分支；反序（GBK 优先）会让无 BOM UTF-8
    中文字节先被 GBK 双字节"成功"命中，全文静默乱码。GB18030 兜四字节
    字符集文件。"""
    if encoding != "auto":
        text = raw.decode(encoding, errors="replace")
        if text.startswith("\ufeff"):
            # 显式编码也要剥 BOM：否则首行变 \ufeffISOGEN，UNITS 头
            # 匹配失败会静默回退英寸单位
            text = text[1:]
        return text, encoding
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw[3:].decode("utf-8", errors="replace"), "utf-8-sig"
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "utf-16"
    for enc in ("utf-8", "gbk", "gb18030"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1"), "latin-1"


def load(path: str | Path, encoding: str = "auto") -> PcfDocument:
    """Load a PCF file from disk, auto-detecting its encoding."""
    path = Path(path)
    text, used = _decode_pcf(path.read_bytes(), encoding)
    doc = parse_document(text, source_path=str(path))
    # 记住读入编码，save 按原编码写回——GBK 原文件往返不再漂移成 UTF-8
    doc.source_encoding = used
    return doc


def save(doc: PcfDocument, path: str | Path) -> Path:
    """Write a document to disk atomically in its source encoding."""
    path = Path(path)
    enc = getattr(doc, "source_encoding", None) or "utf-8"
    text = write_document(doc)
    tmp = path.with_name(path.name + ".tmp")

    def _write(encoding):
        with open(tmp, "w", encoding=encoding, newline="") as fh:
            fh.write(text)

    try:
        _write(enc)
    except UnicodeEncodeError:
        # 原编码装不下新内容（如 GBK 原文件被编辑加入 GBK 外字符）：
        # 退 UTF-8 带 BOM，读端 auto/utf-8-sig 都能正确识别
        _write("utf-8-sig")
    try:
        # 原子替换：写盘中途失败/断电不会截断损毁原文件
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            tmp.unlink()
    return path

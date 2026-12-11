#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Word 文档（.docx / .docm / .doc）的章节识别与 PDF 渲染。

本模块负责「Word -> 带章节书签的中间 PDF」。默认优先使用 LibreOffice 原生转换
以保留原始排版；未安装时回退内置 OOXML → PyMuPDF Story 渲染。
章节切分、文件命名、书签裁剪与 JSON 报告由 split_file.py / pdf_chapter.py 完成。
旧版 .doc 需要外部转换器（soffice 或 macOS textutil）先转成 .docx。

渲染保真要点：
- w:numPr 自动编号（章节号、列表编号）会补进正文文本；
- w:hyperlink 超链接（外部 URL 与文内书签跳转）渲染为可点击链接；
- w:object / OLE 内嵌对象提取为 PDF 附件（附件名解析自 Ole10Native）；
- 表格按 tblGrid 列宽渲染，支持 gridSpan / vMerge 合并单元格；
- 旧版 .doc 转换后缀不在此列。
"""

from __future__ import annotations

import base64
import html
import io
import mimetypes
import posixpath
import re
import shutil
import statistics
import subprocess
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

import pymupdf

try:  # 以脚本运行或以包导入时都能找到同目录模块
    from pdf_chapter import display_path
except ImportError:  # pragma: no cover
    from .pdf_chapter import display_path


# ========================================
# 常量与命名空间
# ========================================

WORD_SUFFIXES = {".docx", ".docm", ".doc"}
DOCX_SUFFIXES = {".docx", ".docm"}

_HEADING_STYLE_RE = re.compile(r"^(?:heading|标题|h)\s*([1-9])$", re.IGNORECASE)
_TOC_STYLE_RE = re.compile(r"^toc", re.IGNORECASE)
_TOC_LEADER_RE = re.compile(r"[.．·…⋯・•‥_—–\-]\s*\d{1,4}\s*$")

_NUM_HEADING_RE = re.compile(
    r"^(?P<num>\d{1,2})\s*[.、．:：]?\s*(?P<rest>[^0-9\s\-–—.、．:：].*)$"
)
_CN_HEADING_RE = re.compile(r"^第\s*[0-9一二三四五六七八九十百零〇两]+\s*[章篇部]")
_KEYWORD_HEADING_RE = re.compile(
    r"^(appendix|annex|preface|foreword|introduction|contents|table of contents|"
    r"glossary|references|bibliography|index|acknowledg(?:e)?ments?|"
    r"附录|附件|前言|序言|目录|引言|概述|摘要|参考文献|致谢|索引|结语)",
    re.IGNORECASE,
)
_SENTENCE_END_RE = re.compile(r"[。；;：:,，]$")

_IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"}
_MAX_IMAGE_BYTES = 20 * 1024 * 1024

# OLE ProgID -> 常见扩展名
_PROGID_EXTS = (
    ("excel.sheet", ".xlsx"),
    ("word.document", ".docx"),
    ("powerpoint.show", ".pptx"),
    ("powerpoint.presentation", ".pptx"),
    ("visio.drawing", ".vsd"),
    ("acrobate.exch", ".pdf"),
    ("package", ".bin"),
)

_CSS = """
body {
  font-family: "Helvetica Neue", Arial, "PingFang SC", "Songti SC",
               "Microsoft YaHei", "Noto Sans CJK SC", sans-serif;
  font-size: 10.5pt;
  line-height: 1.45;
}
h1 { font-size: 18pt; font-weight: bold; margin: 12pt 0 8pt; }
h2 { font-size: 15pt; font-weight: bold; margin: 10pt 0 6pt; }
h3 { font-size: 13pt; font-weight: bold; margin: 8pt 0 5pt; }
h4, h5, h6 { font-size: 11.5pt; font-weight: bold; margin: 6pt 0 4pt; }
p { margin: 0 0 4pt; }
table { border-collapse: collapse; width: 100%; margin: 6pt 0; }
td, th { border: 0.5pt solid #777; padding: 3pt; vertical-align: top; }
img { max-width: 100%; }
"""


# ========================================
# 数据结构
# ========================================


@dataclass
class PageSetup:
    """页面尺寸与页边距，单位为 pt。"""

    width: float = 595.0
    height: float = 842.0
    left: float = 40.0
    right: float = 40.0
    top: float = 40.0
    bottom: float = 40.0


@dataclass
class WordBlock:
    """Word 正文中的一个段落或表格。"""

    text: str
    html: str
    tag: str = "p"
    level: int | None = None
    size: float = 10.5
    bold: bool = False
    heading_style: str = ""
    page_break_before: bool = False
    # 段落内书签锚点（渲染为可跳转目标）
    anchors: tuple[str, ...] = ()


@dataclass
class WordDocument:
    source: Path
    blocks: list[WordBlock]
    page: PageSetup
    chapters: list[tuple[int, str]] = field(default_factory=list)
    # OLE 内嵌对象提取出的附件 (文件名, 数据)
    attachments: list[tuple[str, bytes]] = field(default_factory=list)


@dataclass
class _NumLevel:
    """numbering.xml 中某一层编号的定义。"""

    start: int = 1
    fmt: str = "decimal"
    text: str = "%1."


# ========================================
# 解析上下文（贯穿段落/表格解析的状态）
# ========================================


@dataclass
class ParseContext:
    """docx 解析过程中共享的状态：样式、关系、编号计数与附件收集。"""

    archive: zipfile.ZipFile
    relations: dict[str, str]
    styles: dict[str, dict]
    default_size: float
    numbering: "NumberingState"
    bookmarks: set[str] = field(default_factory=set)
    attachments: list[tuple[str, bytes]] = field(default_factory=list)
    attachment_names: set[str] = field(default_factory=set)
    # 正文可用宽度（页面宽 - 左右边距），表格超宽时按此缩放
    content_width: float = 0.0


# ========================================
# XML 小工具
# ========================================


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _attr(element: ET.Element, name: str) -> str | None:
    """按本地名取属性，兼容严格/过渡 OOXML 命名空间。"""

    for key, value in element.attrib.items():
        if _local(key) == name:
            return value
    return None


def _children(element: ET.Element, name: str) -> list[ET.Element]:
    return [child for child in element if _local(child.tag) == name]


def _first(element: ET.Element | None, name: str) -> ET.Element | None:
    if element is None:
        return None
    for child in element:
        if _local(child.tag) == name:
            return child
    return None


def _find_all(element: ET.Element, name: str) -> list[ET.Element]:
    return [item for item in element.iter() if _local(item.tag) == name]


def _read_xml(archive: zipfile.ZipFile, name: str) -> ET.Element | None:
    try:
        data = archive.read(name)
    except KeyError:
        return None
    # 拒绝实体声明，避免恶意 docx 通过实体扩展消耗内存
    if b"<!ENTITY" in data or b"<!DOCTYPE" in data:
        raise SystemExit(f"Word 文档包含不受支持的 XML 实体声明：{name}")
    try:
        return ET.fromstring(data)
    except ET.ParseError:
        return None


def _twips(value: str | None, default: float) -> float:
    try:
        return float(value) / 20.0
    except (TypeError, ValueError):
        return default


def _html_id(name: str) -> str:
    """书签名转成合法的 HTML id（同时用作内部链接目标）。"""

    return re.sub(r"[^0-9A-Za-z_\-\u4e00-\u9fff]", "_", (name or "").strip())


# ========================================
# .doc -> .docx
# ========================================


def ensure_docx(source: Path, work_dir: Path) -> Path:
    """返回可直接解析的 .docx；旧版 .doc 借助外部转换器转换。"""

    if source.suffix.lower() in DOCX_SUFFIXES:
        return source

    work_dir.mkdir(parents=True, exist_ok=True)
    target = work_dir / f"{source.stem}.docx"

    commands: list[list[str]] = []
    if shutil.which("soffice"):
        commands.append(
            [
                "soffice",
                "--headless",
                "--convert-to",
                "docx",
                "--outdir",
                str(work_dir),
                str(source),
            ]
        )
    if shutil.which("libreoffice"):
        commands.append(
            [
                "libreoffice",
                "--headless",
                "--convert-to",
                "docx",
                "--outdir",
                str(work_dir),
                str(source),
            ]
        )
    if shutil.which("textutil"):
        commands.append(
            ["textutil", "-convert", "docx", "-output", str(target), str(source)]
        )

    for command in commands:
        try:
            completed = subprocess.run(
                command,
                capture_output=True,
                text=True,
                errors="replace",
                timeout=300,
                stdin=subprocess.DEVNULL,
            )
        except (OSError, subprocess.SubprocessError):
            continue
        if completed.returncode == 0 and target.is_file():
            print(f"[信息] 已将旧版 Word 转换为 docx：{command[0]}")
            return target

    raise SystemExit(
        "无法解析旧版 .doc 文件：请另存为 .docx，或安装 LibreOffice（soffice）后重试"
    )


# ========================================
# 样式
# ========================================


def _read_styles(archive: zipfile.ZipFile) -> tuple[dict[str, dict], float]:
    styles: dict[str, dict] = {}
    default_size = 10.5
    root = _read_xml(archive, "word/styles.xml")
    if root is None:
        return styles, default_size

    doc_defaults = _first(root, "docDefaults")
    rpr_default = _first(doc_defaults, "rPrDefault")
    rpr = _first(rpr_default, "rPr")
    if rpr is not None:
        size = _first(rpr, "sz")
        if size is not None:
            value = _attr(size, "val")
            if value:
                default_size = float(value) / 2

    for style in _children(root, "style"):
        style_id = _attr(style, "styleId") or ""
        name_el = _first(style, "name")
        name = _attr(name_el, "val") if name_el is not None else style_id
        based = _first(style, "basedOn")
        ppr = _first(style, "pPr")
        rpr = _first(style, "rPr")
        outline = _first(ppr, "outlineLvl") if ppr is not None else None
        size = _first(rpr, "sz") if rpr is not None else None
        bold = _first(rpr, "b") if rpr is not None else None
        styles[style_id] = {
            "name": name or style_id,
            "based_on": _attr(based, "val") if based is not None else None,
            "outline": int(_attr(outline, "val")) + 1 if outline is not None else None,
            "size": float(_attr(size, "val")) / 2 if size is not None else None,
            "bold": bold is not None and _attr(bold, "val") not in ("0", "false"),
        }
    return styles, default_size


def _resolve_style(style_id: str | None, styles: dict[str, dict], default_size: float) -> dict:
    result = {"name": "", "outline": None, "size": default_size, "bold": False}
    seen: set[str] = set()
    current = style_id
    while current and current in styles and current not in seen:
        seen.add(current)
        style = styles[current]
        if style["name"] and not result["name"]:
            result["name"] = style["name"]
        if style["outline"] is not None:
            result["outline"] = style["outline"]
        if style["size"] is not None:
            result["size"] = style["size"]
        if style["bold"]:
            result["bold"] = True
        current = style["based_on"]
    return result


def _heading_level(style_name: str, outline: int | None) -> int | None:
    if outline and 1 <= outline <= 9:
        return outline
    match = _HEADING_STYLE_RE.match((style_name or "").strip().casefold())
    return int(match.group(1)) if match else None


# ========================================
# Word 自动编号（w:numPr）
# ========================================

_ROMAN_STEPS = (
    (1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"),
    (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"),
    (5, "v"), (4, "iv"), (1, "i"),
)


def _to_roman(value: int, upper: bool = False) -> str:
    result = ""
    for number, symbol in _ROMAN_STEPS:
        while value >= number:
            result += symbol
            value -= number
    return result.upper() if upper else result


def _format_number(value: int, fmt: str) -> str:
    if fmt == "lowerLetter" or fmt == "upperLetter":
        text = ""
        while value > 0:
            value, remainder = divmod(value - 1, 26)
            text = chr(ord("a") + remainder) + text
        return text.upper() if fmt == "upperLetter" else text
    if fmt == "lowerRoman":
        return _to_roman(value)
    if fmt == "upperRoman":
        return _to_roman(value, upper=True)
    return str(value)


class NumberingState:
    """跟踪 Word 自动编号（w:numPr）的计数状态。

    按 numId 独立计数，深层编号在浅层递进时重置，与 Word 的
    常见“1. / 1.1 / 1.1.1”编号行为一致。
    """

    def __init__(self, archive: zipfile.ZipFile) -> None:
        self._levels: dict[str, dict[int, _NumLevel]] = {}
        self._num_to_abstract: dict[str, str] = {}
        self._counters: dict[str, dict[int, int]] = {}
        root = _read_xml(archive, "word/numbering.xml")
        if root is None:
            return

        for node in root:
            name = _local(node.tag)
            if name == "abstractNum":
                abstract_id = _attr(node, "abstractNumId")
                levels: dict[int, _NumLevel] = {}
                for lvl in _children(node, "lvl"):
                    try:
                        ilvl = int(_attr(lvl, "ilvl") or 0)
                    except ValueError:
                        continue
                    start_el = _first(lvl, "start")
                    fmt_el = _first(lvl, "numFmt")
                    text_el = _first(lvl, "lvlText")
                    levels[ilvl] = _NumLevel(
                        start=int(_attr(start_el, "val") or 1),
                        fmt=(_attr(fmt_el, "val") or "decimal").lower(),
                        text=_attr(text_el, "val") or "",
                    )
                if abstract_id is not None:
                    self._levels[abstract_id] = levels
            elif name == "num":
                num_id = _attr(node, "numId")
                abstract_el = _first(node, "abstractNumId")
                if num_id and abstract_el is not None:
                    self._num_to_abstract[num_id] = _attr(abstract_el, "val") or ""

    def paragraph_number(self, num_id: str | None, ilvl: int) -> str | None:
        """取段落的编号文本（如 “3.” / “1.2” / “•”）；无编号返回 None。"""

        if not num_id or num_id == "0":
            return None
        levels = self._levels.get(self._num_to_abstract.get(num_id, ""))
        if not levels:
            return None
        level = levels.get(ilvl)
        if level is None:
            return None

        counters = self._counters.setdefault(num_id, {})
        counters[ilvl] = counters.get(ilvl, level.start - 1) + 1
        for deeper in [key for key in counters if key > ilvl]:
            del counters[deeper]

        if level.fmt in ("bullet", "none"):
            return "•" if level.fmt == "bullet" else None

        text = level.text or "%1."
        for depth in range(9):
            token = f"%{depth + 1}"
            if token not in text:
                continue
            sub_level = levels.get(depth)
            if depth in counters:
                value = counters[depth]
            else:
                value = sub_level.start if sub_level else 1
            fmt = sub_level.fmt if sub_level else "decimal"
            text = text.replace(token, _format_number(value, fmt))
        return text.strip() or None


# ========================================
# 图片
# ========================================


def _read_relations(archive: zipfile.ZipFile) -> dict[str, str]:
    root = _read_xml(archive, "word/_rels/document.xml.rels")
    if root is None:
        return {}
    relations: dict[str, str] = {}
    for relation in root:
        rid = _attr(relation, "Id")
        target = _attr(relation, "Target")
        if rid and target:
            relations[rid] = target.lstrip("/")
    return relations


def _image_data_uri(ctx: ParseContext, rid: str) -> str:
    target = ctx.relations.get(rid)
    if not target:
        return ""
    if not target.startswith("word/"):
        target = posixpath.normpath(posixpath.join("word", target))
    try:
        info = ctx.archive.getinfo(target)
    except KeyError:
        return ""
    if info.file_size > _MAX_IMAGE_BYTES:
        return ""
    suffix = Path(target).suffix.lower()
    if suffix not in _IMAGE_SUFFIXES:
        return ""
    mime = mimetypes.guess_type(target)[0] or "image/png"
    try:
        data = ctx.archive.read(target)
    except (OSError, RuntimeError):
        return ""
    return f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"


def _drawing_fragments(element: ET.Element, ctx: ParseContext) -> list[str]:
    """从 w:drawing / w:pict 中提取图片标签。"""

    fragments: list[str] = []
    for node in element.iter():
        if _local(node.tag) != "blip" and _local(node.tag) != "imagedata":
            continue
        rid = _attr(node, "embed") or _attr(node, "id") or _attr(node, "link")
        if not rid:
            continue
        uri = _image_data_uri(ctx, rid)
        if not uri:
            continue

        width = height = 0.0
        for extent in _find_all(element, "extent"):
            cx, cy = _attr(extent, "cx"), _attr(extent, "cy")
            if cx and cy:
                try:
                    width, height = int(cx) / 12700.0, int(cy) / 12700.0
                except ValueError:
                    pass
                break
        style = f' style="width:{width:.1f}pt;height:{height:.1f}pt"' if width and height else ""
        fragments.append(f'<img src="{uri}"{style}/>')
    return fragments


# ========================================
# OLE 内嵌对象
# ========================================


def _decode_ansi(raw: bytes) -> str:
    for encoding in ("utf-8", "gbk", "big5", "latin-1"):
        try:
            return raw.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            continue
    return raw.decode("latin-1", "replace")


def _parse_ole10native(raw: bytes) -> tuple[str, bytes]:
    """解析 Ole10Native 流，返回（显示名, 原始数据）。

    结构为：DWORD 总长 + DWORD 标志 + 若干字符串 + DWORD 数据长度 + 数据；
    字符串段因版本而异，因此按数据签名（%PDF / PK / OLE 头）定位数据。
    """

    label = ""
    start = 6 if len(raw) > 6 and raw[6:7] != b"\x00" else 8
    end = raw.find(b"\x00", start)
    if start < end < 256:
        label = _decode_ansi(raw[start:end])

    for signature in (b"%PDF", b"PK\x03\x04", b"\xd0\xcf\x11\xe0"):
        offset = raw.find(signature)
        if offset > 12:
            size = int.from_bytes(raw[offset - 4:offset], "little")
            if 0 < size <= len(raw) - offset:
                return label, raw[offset:offset + size]
    return label, raw[8:] if len(raw) > 8 else b""


def _progid_extension(progid: str) -> str:
    progid = (progid or "").lower()
    for prefix, ext in _PROGID_EXTS:
        if progid.startswith(prefix):
            return ext
    return ""


def _sniff_extension(payload: bytes, progid: str) -> str:
    if payload[:4] == b"%PDF":
        return ".pdf"
    if payload[:4] == b"PK\x03\x04":
        try:
            with zipfile.ZipFile(io.BytesIO(payload)) as inner:
                names = inner.namelist()
            if any(name.startswith("word/") for name in names):
                return ".docx"
            if any(name.startswith("xl/") for name in names):
                return ".xlsx"
            if any(name.startswith("ppt/") for name in names):
                return ".pptx"
            return ".zip"
        except Exception:
            return ".zip"
    if payload[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return _progid_extension(progid) or ".doc"
    return _progid_extension(progid) or ".bin"


def _ole_attachment(data: bytes, progid: str) -> tuple[str, bytes] | None:
    """从 OLE 对象中提取内嵌文件与文件名；无法解析时返回 None。"""

    label = ""
    payload = data
    try:
        import olefile  # 可选依赖

        with olefile.OleFileIO(io.BytesIO(data)) as ole:
            for path in ole.listdir():
                stream_name = path[-1].lower()
                if "ole10native" in stream_name:
                    label, payload = _parse_ole10native(ole.openstream(path).read())
                    break
                if stream_name == "package":
                    raw = ole.openstream(path).read()
                    if raw[:4] in (b"%PDF", b"PK\x03\x04") or raw[:8] == b"\xd0\xcf\x11\xe0":
                        payload = raw
                        break
    except ImportError:
        return None
    except Exception:
        payload = data

    label = (label or "").replace("\\", "/").rsplit("/", 1)[-1].strip()
    if not payload:
        return None
    if label and Path(label).suffix:
        return label, payload
    ext = _sniff_extension(payload, progid)
    return (label + ext) if label else ("", payload)


def _unique_attachment_name(name: str, ctx: ParseContext) -> str:
    if name not in ctx.attachment_names:
        return name
    stem, suffix = Path(name).stem, Path(name).suffix
    counter = 2
    while f"{stem}_{counter}{suffix}" in ctx.attachment_names:
        counter += 1
    return f"{stem}_{counter}{suffix}"


def _object_fragments(element: ET.Element, ctx: ParseContext) -> str:
    """把 w:object 里的 OLE 内嵌文档登记为 PDF 附件，并渲染占位提示。"""

    for node in element.iter():
        if _local(node.tag) != "OLEObject":
            continue
        rid = _attr(node, "id")
        if not rid:
            continue
        target = ctx.relations.get(rid)
        if not target:
            continue
        if not target.startswith("word/"):
            target = posixpath.normpath(posixpath.join("word", target))
        try:
            data = ctx.archive.read(target)
        except KeyError:
            continue

        extracted = _ole_attachment(data, _attr(node, "ProgID") or "")
        if not extracted:
            continue
        label, payload = extracted
        if not label:
            counter = len(ctx.attachments) + 1
            label = f"embedded_object{counter}{_sniff_extension(payload, _attr(node, 'ProgID') or '')}"
        name = _unique_attachment_name(label, ctx)
        ctx.attachment_names.add(name)
        ctx.attachments.append((name, payload))
        return (
            f'<span style="font-weight:bold">［内嵌附件：{html.escape(name)}］</span>'
        )
    return ""


# ========================================
# 段落与表格解析
# ========================================


def _text_fragment(element: ET.Element, max_line_pt: float = 0.0, size_pt: float = 10.5) -> str:
    text = element.text or ""
    if max_line_pt > 0 and _estimate_width(text, size_pt) > max_line_pt * 0.88:
        return _break_long_token(text, max_line_pt, size_pt)
    escaped = html.escape(text, quote=False)
    if _attr(element, "space") == "preserve":
        # 只保留首尾及连续空格，普通空格交给 HTML 正常折行，便于文本检索
        escaped = re.sub(r" {2,}", lambda m: "&nbsp;" * len(m.group()), escaped)
        if escaped.startswith(" "):
            escaped = "&nbsp;" + escaped[1:]
        if escaped.endswith(" "):
            escaped = escaped[:-1] + "&nbsp;"
    return escaped


# Story 在表格单元格内按字断行时会丢失剩余文字，这里按标点预分行规避
_WIDE_CHAR_RE = re.compile(
    r"[\u1100-\u115f\u2e80-\ua4cf\uac00-\ud7a3\uf900-\ufaff"
    r"\ufe30-\ufe6f\uff00-\uffef\u3000-\u303f]"
)
_TOKEN_BREAK_RE = re.compile(r"([,，、;；/／])")


def _estimate_width(text: str, size_pt: float) -> float:
    """按字号估算文本行宽（西文约 0.6em，CJK 约 1em）。"""

    wide = len(_WIDE_CHAR_RE.findall(text))
    return (wide + (len(text) - wide) * 0.6) * size_pt


def _break_long_token(text: str, max_line_pt: float, size_pt: float) -> str:
    """把超过单元格宽度的长词按标点切成多行（<br/>），避免 Story 截断丢字。"""

    capacity = max_line_pt * 0.88
    pieces = _TOKEN_BREAK_RE.split(text)
    lines: list[str] = []
    current = ""
    for piece in pieces:
        # 单段仍超宽且无标点时按宽度硬切
        while _estimate_width(piece, size_pt) > capacity and len(piece) > 1:
            limit = max(4, int(capacity / max(size_pt * 0.6, 1)))
            if current:
                lines.append(current)
                current = ""
            lines.append(piece[:limit])
            piece = piece[limit:]
        candidate = current + piece
        if current and _estimate_width(candidate, size_pt) > capacity:
            lines.append(current)
            current = piece
        else:
            current = candidate
    if current:
        lines.append(current)
    return "<br/>".join(html.escape(line, quote=False) for line in lines if line)


def _run_fragments(
    run: ET.Element, ctx: ParseContext, max_line_pt: float = 0.0
) -> list[str]:
    """渲染一个 run；按其中的分页符拆成多个片段。"""

    rpr = _first(run, "rPr")
    styles: list[str] = []
    run_size = ctx.default_size
    if rpr is not None:
        bold = _first(rpr, "b")
        if bold is not None and _attr(bold, "val") not in ("0", "false"):
            styles.append("font-weight:bold")
        italic = _first(rpr, "i")
        if italic is not None and _attr(italic, "val") not in ("0", "false"):
            styles.append("font-style:italic")
        underline = _first(rpr, "u")
        if underline is not None and _attr(underline, "val") not in ("none",):
            styles.append("text-decoration:underline")
        color = _first(rpr, "color")
        if color is not None:
            value = _attr(color, "val")
            if value and re.fullmatch(r"[0-9A-Fa-f]{6}", value):
                styles.append(f"color:#{value}")
        size = _first(rpr, "sz")
        if size is not None:
            value = _attr(size, "val")
            if value:
                run_size = float(value) / 2
                styles.append(f"font-size:{run_size:.1f}pt")

    chunks: list[str] = [""]
    for child in run:
        name = _local(child.tag)
        if name == "t":
            chunks[-1] += _text_fragment(child, max_line_pt, run_size)
        elif name in ("delText", "instrText"):
            if name == "delText":
                chunks[-1] += _text_fragment(child, max_line_pt, run_size)
        elif name == "tab":
            chunks[-1] += "&nbsp;&nbsp;&nbsp;&nbsp;"
        elif name == "br":
            if _attr(child, "type") == "page":
                chunks.append("")
            else:
                chunks[-1] += "<br/>"
        elif name == "noBreakHyphen":
            chunks[-1] += "-"
        elif name in ("drawing", "pict"):
            chunks[-1] += "".join(_drawing_fragments(child, ctx))
        elif name == "object":
            chunks[-1] += _object_fragments(child, ctx)

    if not styles:
        return chunks
    wrapper = '<span style="%s">%%s</span>' % ";".join(styles)
    return [wrapper % chunk if chunk else "" for chunk in chunks]


def _paragraph_runs(element: ET.Element) -> list[ET.Element]:
    """收集元素（段落或超链接）里的 w: run。"""

    runs: list[ET.Element] = []
    for child in element:
        name = _local(child.tag)
        if name == "r":
            runs.append(child)
        elif name in ("ins", "smartTag", "sdt", "hyperlink"):
            runs.extend(node for node in child.iter() if _local(node.tag) == "r")
    return runs


def _hyperlink_href(element: ET.Element, ctx: ParseContext) -> str | None:
    """把 w:hyperlink 转成 HTML href；外部 URL 或文内书签，其他返回 None。"""

    anchor = _attr(element, "anchor")
    if anchor:
        key = _html_id(anchor)
        return f"#{key}" if key in ctx.bookmarks else None
    rid = _attr(element, "id")
    target = ctx.relations.get(rid) if rid else None
    if not target:
        return None
    if target.startswith(("http://", "https://", "mailto:", "ftp://")):
        return target
    if target.startswith("#"):
        key = _html_id(target[1:])
        return f"#{key}" if key in ctx.bookmarks else None
    return None


def _paragraph_blocks(
    paragraph: ET.Element, ctx: ParseContext, max_line_pt: float = 0.0
) -> list[WordBlock]:
    ppr = _first(paragraph, "pPr")
    style_id = None
    outline = None
    page_break = False
    num_id = None
    ilvl = 0
    if ppr is not None:
        style_el = _first(ppr, "pStyle")
        if style_el is not None:
            style_id = _attr(style_el, "val")
        outline_el = _first(ppr, "outlineLvl")
        if outline_el is not None:
            value = _attr(outline_el, "val")
            if value and value.isdigit():
                outline = int(value) + 1
        page_break = _first(ppr, "pageBreakBefore") is not None
        num_pr = _first(ppr, "numPr")
        if num_pr is not None:
            ilvl_el = _first(num_pr, "ilvl")
            num_el = _first(num_pr, "numId")
            if ilvl_el is not None:
                try:
                    ilvl = int(_attr(ilvl_el, "val") or 0)
                except ValueError:
                    ilvl = 0
            num_id = _attr(num_el, "val") if num_el is not None else None

    resolved = _resolve_style(style_id, ctx.styles, ctx.default_size)
    style_name = resolved["name"]
    level = _heading_level(style_name, outline)
    size = resolved["size"]
    bold = resolved["bold"]

    # 运行中的字号 / 加粗优先，标题判断取该段最大字号
    for run in _paragraph_runs(paragraph):
        rpr = _first(run, "rPr")
        if rpr is None:
            continue
        size_el = _first(rpr, "sz")
        if size_el is not None and _attr(size_el, "val"):
            size = max(size, float(_attr(size_el, "val")) / 2)
        if _first(rpr, "b") is not None:
            bold = True

    number = ctx.numbering.paragraph_number(num_id, ilvl)

    # 段落内的书签作为内部链接锚点
    anchors: list[str] = []
    for node in paragraph:
        if _local(node.tag) != "bookmarkStart":
            continue
        key = _html_id(_attr(node, "name") or "")
        if key and key in ctx.bookmarks and key not in anchors:
            anchors.append(key)
    ctx.bookmarks.update(anchors)  # 允许后出现的链接引用

    segments: list[str] = [""]
    plain_segments: list[str] = [""]
    break_flags: list[bool] = [page_break]

    def _consume_run(run: ET.Element) -> None:
        for node in run:
            if _local(node.tag) == "t" and node.text:
                plain_segments[-1] += node.text
        for index, fragment in enumerate(_run_fragments(run, ctx, max_line_pt)):
            if index > 0:
                segments.append("")
                plain_segments.append("")
                break_flags.append(True)
            segments[-1] += fragment

    for child in paragraph:
        name = _local(child.tag)
        if name == "r":
            _consume_run(child)
        elif name == "hyperlink":
            for node in child.iter():
                if _local(node.tag) == "t" and node.text:
                    plain_segments[-1] += node.text
            inner = []
            for run in _paragraph_runs(child):
                inner.extend(_run_fragments(run, ctx, max_line_pt))
            href = _hyperlink_href(child, ctx)
            body = "".join(inner)
            segments[-1] += f'<a href="{html.escape(href, quote=True)}">{body}</a>' if href else body
        elif name in ("ins", "smartTag", "sdt"):
            for run in _paragraph_runs(child):
                _consume_run(run)

    if number:
        segments[0] = f"{number} {segments[0]}"
        plain_segments[0] = f"{number} {plain_segments[0]}"

    # 去掉纯占位字符后的空段落
    if not any(re.sub(r"&(?:nbsp|#\d+);", "", item).strip() for item in segments):
        segments = [""]
        plain_segments = [""]
        break_flags = [page_break]

    tag = f"h{level}" if level and 1 <= level <= 6 else "p"
    blocks: list[WordBlock] = []
    for inner, plain_text, has_break in zip(segments, plain_segments, break_flags):
        blocks.append(
            WordBlock(
                text=re.sub(r"\s+", " ", plain_text).strip(),
                html=inner,
                tag=tag,
                level=level,
                size=size,
                bold=bold,
                heading_style=style_name,
                page_break_before=has_break,
                anchors=tuple(anchors),
            )
        )
    return blocks


def _cell_content(
    cell: ET.Element, ctx: ParseContext, depth: int, max_line_pt: float = 0.0
) -> str:
    inner: list[str] = []
    for child in cell:
        name = _local(child.tag)
        if name == "p":
            inner.extend(
                _block_html(block)
                for block in _paragraph_blocks(child, ctx, max_line_pt)
            )
        elif name == "tbl":
            inner.append(_table_html(child, ctx, depth + 1, max_line_pt))
    return "".join(inner)


def _table_html(
    table: ET.Element, ctx: ParseContext, depth: int = 0, content_width: float = 0.0
) -> str:
    """按 tblGrid 列宽渲染表格，支持 gridSpan / vMerge 合并单元格。"""

    if depth > 5:
        return ""

    # 列宽（twips -> pt）
    grid_el = _first(table, "tblGrid")
    col_widths: list[float] = []
    if grid_el is not None:
        for col in _children(grid_el, "gridCol"):
            try:
                col_widths.append(int(_attr(col, "w") or 0) / 20.0)
            except ValueError:
                col_widths.append(0.0)
    if col_widths and any(width <= 0 for width in col_widths):
        known = [width for width in col_widths if width > 0]
        fallback = sum(known) / len(known) if known else 50.0
        col_widths = [width if width > 0 else fallback for width in col_widths]

    # 表格宽度；超出正文可用宽度时按比例缩放，保证渲染宽度与列宽定义一致
    style = "border-collapse:collapse;table-layout:fixed;"
    tbl_pr = _first(table, "tblPr")
    tbl_w = _first(tbl_pr, "tblW") if tbl_pr is not None else None
    table_width = 0.0
    if tbl_w is not None:
        value, kind = _attr(tbl_w, "w"), _attr(tbl_w, "type")
        if value and kind == "pct":
            if content_width > 0:
                table_width = content_width * int(value) / 5000
            style += f"width:{int(value) / 50:.0f}%;"
        elif value:
            try:
                table_width = int(value) / 20.0
                style += f"width:{table_width:.0f}pt;"
            except ValueError:
                pass
    total_grid = sum(col_widths)
    if content_width > 0 and (table_width > content_width or total_grid > content_width):
        scale = content_width / max(table_width, total_grid, 1.0)
        col_widths = [width * scale for width in col_widths]
        if table_width > content_width:
            style = re.sub(r"width:[0-9.]+pt;", f"width:{table_width * scale:.0f}pt;", style)

    rows = _children(table, "tr")

    # 预计算每行单元格的网格位置：[(起始列, 跨列数, vMerge, tc)]
    layouts: list[list[tuple[int, int, str | None, ET.Element]]] = []
    for row in rows:
        layout: list[tuple[int, int, str | None, ET.Element]] = []
        col = 0
        for tc in _children(row, "tc"):
            tc_pr = _first(tc, "tcPr")
            span = 1
            vmerge: str | None = None
            if tc_pr is not None:
                grid_span = _first(tc_pr, "gridSpan")
                if grid_span is not None:
                    try:
                        span = max(1, int(_attr(grid_span, "val") or 1))
                    except ValueError:
                        span = 1
                vmerge_el = _first(tc_pr, "vMerge")
                if vmerge_el is not None:
                    vmerge = (_attr(vmerge_el, "val") or "continue").lower()
            layout.append((col, span, vmerge, tc))
            col += span
        layouts.append(layout)

    # vMerge restart 向下统计跨行数
    row_spans: dict[tuple[int, int], int] = {}
    for i, layout in enumerate(layouts):
        for col, span, vmerge, _tc in layout:
            if vmerge != "restart":
                continue
            covered: dict[int, str | None] = {}
            rowspan = 1
            for j in range(i + 1, len(layouts)):
                covered = {}
                for col2, span2, vmerge2, _tc2 in layouts[j]:
                    for grid_col in range(col2, col2 + span2):
                        covered[grid_col] = vmerge2
                if all(covered.get(grid_col) == "continue" for grid_col in range(col, col + span)):
                    rowspan += 1
                else:
                    break
            row_spans[(i, col)] = rowspan

    parts: list[str] = [f"<table style=\"{style}\">"]
    if col_widths:
        parts.append("<colgroup>")
        for width in col_widths:
            parts.append(f'<col style="width:{width:.0f}pt"/>')
        parts.append("</colgroup>")

    for i, layout in enumerate(layouts):
        cells: list[str] = []
        for col, span, vmerge, tc in layout:
            if vmerge == "continue":
                continue  # 已由上方 restart 单元格的 rowspan 覆盖
            attrs = []
            if span > 1:
                attrs.append(f'colspan="{span}"')
            rowspan = row_spans.get((i, col), 1)
            if rowspan > 1:
                attrs.append(f'rowspan="{rowspan}"')
            cell_style = ""
            tc_pr = _first(tc, "tcPr")
            if tc_pr is not None:
                declarations: list[str] = []
                valign = _first(tc_pr, "vAlign")
                if valign is not None and _attr(valign, "val"):
                    declarations.append(f"vertical-align:{_attr(valign, 'val')}")
                shd = _first(tc_pr, "shd")
                if shd is not None:
                    fill = _attr(shd, "fill") or ""
                    if re.fullmatch(r"[0-9A-Fa-f]{6}", fill):
                        declarations.append(f"background-color:#{fill}")
                if declarations:
                    cell_style = f' style="{html.escape(";".join(declarations), quote=True)}"'
            attr_text = (" " + " ".join(attrs)) if attrs else ""
            # 该单元格可用宽度：覆盖列宽合计减去内边距
            if col_widths:
                cell_width = sum(
                    col_widths[grid_col]
                    for grid_col in range(col, min(col + span, len(col_widths)))
                )
                usable = max(cell_width - 8.0, 20.0)
            else:
                usable = 0.0
            content = _cell_content(tc, ctx, depth, usable)
            cells.append(f"<td{attr_text}{cell_style}>{content}</td>")
        if cells:
            parts.append(f"<tr>{''.join(cells)}</tr>")
    parts.append("</table>")
    return "".join(parts)


def _block_html(block: WordBlock, chapter_anchor: str | None = None, chapter_break: bool = False) -> str:
    style = "page-break-before: always;" if (block.page_break_before or chapter_break) else ""
    attr = ""
    if chapter_anchor:
        attr += f' id="{chapter_anchor}"'
    if style:
        attr += f' style="{style}"'
    if attr:
        attr = " " + attr.strip()
    prefix = "".join(f'<span id="{key}"/>' for key in block.anchors)
    return f"<{block.tag}{attr}>{prefix}{block.html}</{block.tag}>"


# ========================================
# 页面设置
# ========================================


def _page_setup(archive: zipfile.ZipFile) -> PageSetup:
    root = _read_xml(archive, "word/document.xml")
    if root is None:
        return PageSetup()
    body = _first(root, "body")
    sect = _first(body, "sectPr") if body is not None else None
    if sect is None:
        sections = _find_all(root, "sectPr")
        sect = sections[0] if sections else None
    if sect is None:
        return PageSetup()

    page = PageSetup()
    size = _first(sect, "pgSz")
    if size is not None:
        width, height = _attr(size, "w"), _attr(size, "h")
        if width and height:
            page.width = _twips(width, page.width)
            page.height = _twips(height, page.height)
    margins = _first(sect, "pgMar")
    if margins is not None:
        for key, attr in (
            ("left", "left"),
            ("right", "right"),
            ("top", "top"),
            ("bottom", "bottom"),
        ):
            value = _attr(margins, attr)
            if value:
                setattr(page, key, _twips(value, getattr(page, key)))
    return page


# ========================================
# Word 章节识别
# ========================================


def _looks_like_toc(block: WordBlock) -> bool:
    if _TOC_STYLE_RE.match((block.heading_style or "").strip().casefold()):
        return True
    return bool(_TOC_LEADER_RE.search(block.text.strip()))


def _heading_pattern(text: str) -> bool:
    text = text.strip()
    if not (2 <= len(text) <= 120):
        return False
    if _SENTENCE_END_RE.search(text):
        return False
    return bool(
        _NUM_HEADING_RE.match(text)
        or _CN_HEADING_RE.match(text)
        or _KEYWORD_HEADING_RE.match(text)
    )


def detect_word_chapters(blocks: list[WordBlock], preferred_level: int = 1) -> list[tuple[int, str]]:
    """识别 Word 章节，返回 (块序号, 标题)。"""

    candidates: list[tuple[int, str, int]] = []
    for index, block in enumerate(blocks):
        if block.tag.startswith("h") and block.level and block.text:
            if not _looks_like_toc(block):
                candidates.append((index, block.text, block.level))

    # 样式缺失时，按字号 + 编号特征兜底
    if len(candidates) < 2:
        sizes = [block.size for block in blocks if block.text.strip()]
        body_size = statistics.median(sizes) if sizes else 10.5
        threshold = max(body_size * 1.15, body_size + 1.5)
        for index, block in enumerate(blocks):
            if block.tag.startswith("h") or not block.text:
                continue
            if block.size < threshold and not block.bold:
                continue
            if not _heading_pattern(block.text) or _looks_like_toc(block):
                continue
            candidates.append((index, block.text, 1))

    if not candidates:
        return []

    levels = sorted({level for _, _, level in candidates})
    preferred = preferred_level if preferred_level in levels else None
    if preferred is not None and sum(1 for _, _, level in candidates if level == preferred) >= 2:
        target = preferred
    elif 1 in levels and sum(1 for _, _, level in candidates if level == 1) >= 2:
        target = 1
    else:
        target = levels[0]

    result: list[tuple[int, str]] = []
    for index, title, level in candidates:
        if level != target:
            continue
        if any(old_index == index for old_index, _ in result):
            continue
        result.append((index, title))
    return result


# ========================================
# 渲染
# ========================================


def parse_docx(path: Path, source: Path | None = None) -> WordDocument:
    """解析 docx，得到按正文顺序排列的块、页面设置与内嵌附件。"""

    with zipfile.ZipFile(path) as archive:
        styles, default_size = _read_styles(archive)
        relations = _read_relations(archive)
        root = _read_xml(archive, "word/document.xml")
        if root is None:
            raise SystemExit(f"Word 文档结构损坏，缺少 document.xml：{path}")

        # 预扫描书签名，作为内部链接的目标集合
        bookmarks: set[str] = set()
        for node in root.iter():
            if _local(node.tag) == "bookmarkStart":
                key = _html_id(_attr(node, "name") or "")
                if key:
                    bookmarks.add(key)

        page = _page_setup(archive)
        ctx = ParseContext(
            archive=archive,
            relations=relations,
            styles=styles,
            default_size=default_size,
            numbering=NumberingState(archive),
            bookmarks=bookmarks,
            content_width=max(page.width - page.left - page.right, 0.0),
        )

        body = _first(root, "body")
        blocks: list[WordBlock] = []
        if body is not None:
            for child in body:
                name = _local(child.tag)
                if name == "p":
                    blocks.extend(_paragraph_blocks(child, ctx))
                elif name == "tbl":
                    inner = _table_html(child, ctx, 0, ctx.content_width)
                    blocks.append(WordBlock(text="", html=inner, tag="div", size=default_size))

        document = WordDocument(source or path, blocks, page)
        document.attachments = list(ctx.attachments)
        return document


def _document_html(
    parsed: WordDocument, chapters: list[tuple[int, str]]
) -> tuple[str, list[str]]:
    """整篇文档的 HTML；返回 (html, 章节标题锚点 id 列表)。

    每个章节标题强制另起新页，保证拆分时章节边界干净、互不共享页面。
    """

    chapter_starts = {index for index, _ in chapters}
    parts = ["<html><head><meta charset='utf-8'><style>", _CSS, "</style></head><body>"]
    anchors: list[str] = []
    for index, block in enumerate(parsed.blocks):
        anchor = None
        chapter_break = False
        if index in chapter_starts:
            anchor = f"chapter{len(anchors) + 1}"
            anchors.append(anchor)
            # 首个章节不强制分页，避免文档开头出现空白页
            chapter_break = index > 0 and not block.page_break_before
        parts.append(_block_html(block, anchor, chapter_break))
    parts.append("</body></html>")
    return "".join(parts), anchors


def _render_plain(
    html_text: str, media: pymupdf.Rect, content: pymupdf.Rect
) -> pymupdf.Document:
    """无链接兜底渲染（Story 链接写出失败时使用）。"""

    story = pymupdf.Story(html=html_text)
    stream = io.BytesIO()
    writer = pymupdf.DocumentWriter(stream)
    more = 1
    guard = 0
    while more and guard < 100000:
        device = writer.begin_page(media)
        more, _filled = story.place(content)
        story.draw(device)
        writer.end_page()
        guard += 1
    writer.close()
    return pymupdf.open("pdf", stream.getvalue())


def _render_document(
    parsed: WordDocument, chapters: list[tuple[int, str]]
) -> tuple[pymupdf.Document, list[int]]:
    """整篇 Word 渲染为一个带链接的 PDF；返回 (PDF, 各章节起始页 0 起始)。"""

    html_text, anchors = _document_html(parsed, chapters)
    page = parsed.page
    media = pymupdf.Rect(0, 0, page.width, page.height)
    content = pymupdf.Rect(
        page.left, page.top, page.width - page.right, page.height - page.bottom
    )
    if content.is_empty:
        content = pymupdf.Rect(20, 20, page.width - 20, page.height - 20)

    def rectfn(_page_num: int, _filled) -> tuple:
        return media, content, pymupdf.Matrix(1, 1)

    positions: list = []
    doc: pymupdf.Document | None = None
    try:
        story = pymupdf.Story(html=html_text)
        doc = story.write_with_links(rectfn, positionfn=positions.append)
    except Exception as exc:
        print(f"[警告] 带链接渲染失败（{exc}），改用无链接渲染")
        doc = None
    if doc is None:
        positions = []
        doc = _render_plain(html_text, media, content)

    # 章节锚点 -> 物理页码（position.page_num 为 1 起始）
    page_by_anchor: dict[str, int] = {}
    for pos in positions:
        pos_id = getattr(pos, "id", None)
        page_num = getattr(pos, "page_num", 0)
        if pos_id and str(pos_id).startswith("chapter") and page_num:
            page_by_anchor.setdefault(str(pos_id), int(page_num) - 1)

    starts: list[int] = []
    last = 0
    for anchor in anchors:
        start = page_by_anchor.get(anchor, last)
        start = max(0, min(start, doc.page_count - 1))
        starts.append(max(start, last))
        last = starts[-1]
    return doc, starts


def render_word_with_story(source: Path, target: Path, level: int = 1) -> int:
    """旧引擎：解析 OOXML 后用 PyMuPDF Story 重排渲染，返回书签数量。"""

    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="word_to_pdf_") as tmp:
        docx_path = ensure_docx(source, Path(tmp))
        parsed = parse_docx(docx_path, source)
        parsed.chapters = detect_word_chapters(parsed.blocks, level)
        chapters = parsed.chapters or []

        if not chapters:
            print("[信息] Word 中未识别到章节标题，交由后续策略处理")
        doc, starts = _render_document(parsed, chapters)
        try:
            if chapters:
                toc = [
                    [1, title, min(starts[index] + 1, doc.page_count)]
                    for index, (_, title) in enumerate(chapters)
                ]
                try:
                    doc.set_toc(toc)
                except Exception:
                    print("[警告] 中间 PDF 写入章节书签失败，将按标题重新识别")
            for name, data in parsed.attachments:
                try:
                    doc.embfile_add(name, data, filename=name, desc="Word 内嵌对象")
                except Exception:
                    continue
            doc.save(str(target), garbage=3, deflate=True)
        finally:
            doc.close()

    return len(chapters)


def find_libreoffice() -> str | None:
    """查找 LibreOffice/soffice 可执行文件。"""

    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    for candidate in (
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        Path("/usr/lib/libreoffice/program/soffice"),
        Path("/opt/libreoffice/program/soffice"),
    ):
        if candidate.is_file():
            return str(candidate)
    return None


def _parse_xml_preserving_ns(xml_bytes: bytes) -> ET.Element:
    """解析 XML 并保留所有原始命名空间前缀，避免 mc:Ignorable 失效。"""

    for _, (prefix, uri) in ET.iterparse(io.BytesIO(xml_bytes), events=["start-ns"]):
        ET.register_namespace(prefix, uri)
    return ET.fromstring(xml_bytes)


def _strip_headers_footers_xml(doc_root: ET.Element) -> int:
    """移除 Word 节属性中的页眉/页脚引用，保留正文内容不变。"""

    removed = 0
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    targets = {f"{{{w_ns}}}headerReference", f"{{{w_ns}}}footerReference"}
    for sect in doc_root.iter(f"{{{w_ns}}}sectPr"):
        for child in list(sect):
            if child.tag in targets:
                sect.remove(child)
                removed += 1
    return removed


def _paragraph_plain_text(p_elem: ET.Element) -> str:
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    return "".join(node.text or "" for node in p_elem.iter(f"{{{w_ns}}}t")).strip()


def _inject_chapter_page_breaks_xml(
    doc_root: ET.Element, chapter_titles: list[str]
) -> int:
    """为每个章节标题段落添加段前分页，确保拆分时章节边界不跨页、不丢内容。"""

    if not chapter_titles:
        return 0

    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    body = doc_root.find(f"{{{w_ns}}}body")
    if body is None:
        return 0

    def _norm(text: str) -> str:
        return re.sub(r"\s+", "", text).strip().casefold()

    targets = [_norm(title) for title in chapter_titles if title.strip()]
    if not targets:
        return 0

    cursor = 0
    inserted = 0
    seen_non_empty = False
    for child in body:
        if child.tag != f"{{{w_ns}}}p":
            if child.tag == f"{{{w_ns}}}tbl":
                seen_non_empty = True
            continue
        text = _paragraph_plain_text(child)
        if not text:
            continue
        norm_text = _norm(text)
        # 跳过目录行（含引导符+页码）
        if _TOC_LEADER_RE.search(text):
            seen_non_empty = True
            continue

        target = targets[cursor]
        # 兼容自动编号标题：detect_word_chapters 可能在标题前补了编号，因此允许后缀匹配
        matched = norm_text == target or (
            len(norm_text) >= 2 and target.endswith(norm_text)
        )
        if matched:
            if seen_non_empty:
                ppr = child.find(f"{{{w_ns}}}pPr")
                if ppr is None:
                    ppr = ET.Element(f"{{{w_ns}}}pPr")
                    child.insert(0, ppr)
                if ppr.find(f"{{{w_ns}}}pageBreakBefore") is None:
                    ET.SubElement(ppr, f"{{{w_ns}}}pageBreakBefore")
                    inserted += 1
            cursor += 1
            if cursor >= len(targets):
                break
        seen_non_empty = True
    return inserted


def _inject_ole_markers_xml(
    doc_root: ET.Element,
    archive: zipfile.ZipFile,
    relations: dict[str, str],
) -> list[tuple[str, bytes, str]]:
    """为每个内嵌 OLE 对象提取附件并注入不可见定位标记，返回 [(文件名, 数据, 描述)]。"""

    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    o_ns = "urn:schemas-microsoft-com:office:office"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    entries: list[tuple[str, bytes, str]] = []
    used_names: set[str] = set()
    used_targets: set[str] = set()

    def _next_unique_name(name: str) -> str:
        if name not in used_names:
            used_names.add(name)
            return name
        stem, suffix = Path(name).stem, Path(name).suffix
        counter = 2
        while f"{stem}_{counter}{suffix}" in used_names:
            counter += 1
        unique = f"{stem}_{counter}{suffix}"
        used_names.add(unique)
        return unique

    for p_elem in doc_root.iter(f"{{{w_ns}}}p"):
        children = list(p_elem)
        offset = 0
        for orig_idx, child in enumerate(children):
            ole_nodes = list(child.iter(f"{{{o_ns}}}OLEObject"))
            if not ole_nodes:
                continue
            for ole in ole_nodes:
                rid = ole.attrib.get(f"{{{r_ns}}}id") or ole.attrib.get("id") or ""
                progid = ole.attrib.get("ProgID", "")
                rel_target = relations.get(rid, "")
                if not rel_target:
                    continue
                zip_member = (
                    rel_target.lstrip("/")
                    if rel_target.startswith("word/")
                    else posixpath.normpath(posixpath.join("word", rel_target))
                )
                try:
                    raw = archive.read(zip_member)
                except KeyError:
                    continue
                extracted = _ole_attachment(raw, progid)
                if not extracted:
                    continue
                label, payload = extracted
                if not label:
                    label = f"{Path(zip_member).stem}{_sniff_extension(payload, progid)}"
                filename = _next_unique_name(label)
                used_targets.add(zip_member)

                marker_idx = len(entries)
                entries.append((filename, payload, f"Word 内嵌文档：{filename}"))

                r_mark = ET.Element(f"{{{w_ns}}}r")
                rpr = ET.SubElement(r_mark, f"{{{w_ns}}}rPr")
                ET.SubElement(rpr, f"{{{w_ns}}}color", {f"{{{w_ns}}}val": "FFFFFF"})
                ET.SubElement(rpr, f"{{{w_ns}}}sz", {f"{{{w_ns}}}val": "2"})
                ET.SubElement(rpr, f"{{{w_ns}}}szCs", {f"{{{w_ns}}}val": "2"})
                t_elem = ET.SubElement(r_mark, f"{{{w_ns}}}t")
                t_elem.text = f"__EMB_{marker_idx}__"
                p_elem.insert(orig_idx + 1 + offset, r_mark)
                offset += 1

    # 兜底：补齐未被 document.xml 直接引用的 embeddings
    for name in archive.namelist():
        if name in used_targets or not re.match(r"word/embeddings/oleObject\d+\.bin$", name, re.I):
            continue
        try:
            extracted = _ole_attachment(archive.read(name), "")
        except (KeyError, OSError, RuntimeError):
            continue
        if not extracted:
            continue
        label, payload = extracted
        if not label:
            label = f"{Path(name).stem}{_sniff_extension(payload, '')}"
        filename = _next_unique_name(label)
        entries.append((filename, payload, f"Word 内嵌文档：{filename}"))

    return entries


def _prepare_docx_for_libreoffice(
    source: Path,
    work_dir: Path,
    level: int,
    *,
    strip_headers_footers: bool = False,
    split_on_chapters: bool = True,
) -> tuple[Path, list[tuple[str, bytes, str]]]:
    """预处理 docx 副本：可选去页眉页脚、章节分页对齐、注入内嵌对象定位标记。"""

    docx_path = ensure_docx(source, work_dir)
    chapter_titles: list[str] = []
    if split_on_chapters:
        try:
            parsed = parse_docx(docx_path, source)
            chapters = detect_word_chapters(parsed.blocks, level)
            chapter_titles = [title for _, title in chapters]
        except Exception:
            chapter_titles = []

    prepared = work_dir / f"{source.stem}.docx"
    if prepared.resolve() == docx_path.resolve():
        prepared = work_dir / f"{source.stem}_prepared.docx"

    ole_entries: list[tuple[str, bytes, str]] = []
    with zipfile.ZipFile(docx_path) as zin:
        doc_bytes = zin.read("word/document.xml")
        doc_root = _parse_xml_preserving_ns(doc_bytes)
        relations = _read_relations(zin)

        if strip_headers_footers:
            removed = _strip_headers_footers_xml(doc_root)
            if removed:
                print(f"[信息] 已移除 Word 页眉/页脚引用：{removed} 处")

        if chapter_titles:
            breaks = _inject_chapter_page_breaks_xml(doc_root, chapter_titles)
            if breaks:
                print(f"[信息] 已为 {breaks} 个章节标题添加段前分页")

        ole_entries = _inject_ole_markers_xml(doc_root, zin, relations)
        new_doc_bytes = ET.tostring(doc_root, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(prepared, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml":
                    zout.writestr(item, new_doc_bytes)
                else:
                    zout.writestr(item, zin.read(item.filename))

    return prepared, ole_entries


def _find_marker_image_rect(page: pymupdf.Page, marker_rect: pymupdf.Rect) -> pymupdf.Rect | None:
    """在标记矩形附近查找内嵌对象的预览图标矩形。"""

    best: pymupdf.Rect | None = None
    best_dist = float("inf")
    for img in page.get_images(full=True):
        xref = img[0]
        try:
            rects = page.get_image_rects(xref)
        except Exception:
            continue
        for rect in rects:
            if rect.is_empty or rect.width < 8 or rect.height < 8:
                continue
            # 跳过整页背景图
            if rect.width > page.rect.width * 0.85 and rect.height > page.rect.height * 0.85:
                continue
            # 优先匹配与标记同一行或紧邻左侧的图标
            v_overlap = min(rect.y1, marker_rect.y1 + 10) - max(rect.y0, marker_rect.y0 - 60)
            if v_overlap <= 0:
                continue
            dx = max(0.0, marker_rect.x0 - rect.x1, rect.x0 - marker_rect.x1)
            dy = abs(rect.y1 - marker_rect.y1)
            dist = dx + dy * 0.5
            if dx <= 120 and dist < best_dist:
                best_dist = dist
                best = rect
    return best


def _ascii_filename(name: str, fallback_index: int = 0) -> str:
    """生成 PDF /F 字段所需的 ASCII 兼容文件名（/UF 保留完整 Unicode 文件名）。"""

    stem = Path(name).stem
    suffix = Path(name).suffix
    safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", stem).strip("_")
    safe_suffix = re.sub(r"[^A-Za-z0-9.]+", "", suffix)
    if not safe_stem:
        safe_stem = f"attachment_{fallback_index}"
    return f"{safe_stem}{safe_suffix}"


def _embedded_mime_subtype(filename: str) -> str:
    """返回 PDF /EmbeddedFile /Subtype 的转义 MIME 类型。"""

    ext = Path(filename).suffix.lower()
    mapping = {
        ".pdf": "/application#2Fpdf",
        ".xlsx": "/application#2Fvnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".xls": "/application#2Fvnd.ms-excel",
        ".docx": "/application#2Fvnd.openxmlformats-officedocument.wordprocessingml.document",
        ".doc": "/application#2Fmsword",
        ".pptx": "/application#2Fvnd.openxmlformats-officedocument.presentationml.presentation",
        ".ppt": "/application#2Fvnd.ms-powerpoint",
        ".zip": "/application#2Fzip",
    }
    return mapping.get(ext, "/application#2Foctet-stream")


def _attach_ole_annotations(
    pdf_path: Path, ole_entries: list[tuple[str, bytes, str]]
) -> int:
    """在 PDF 对应页面位置添加可点击的文件附件批注，并同步写入文档级附件列表。"""

    if not ole_entries:
        return 0

    doc = pymupdf.open(pdf_path)
    attached_pages = 0
    try:
        pages_to_redact: set[int] = set()
        for idx, (filename, data, desc) in enumerate(ole_entries):
            ascii_name = _ascii_filename(filename, idx + 1)
            mime_subtype = _embedded_mime_subtype(filename)
            marker = f"__EMB_{idx}__"
            for pno in range(doc.page_count):
                page = doc[pno]
                rects = page.search_for(marker)
                if not rects:
                    continue
                marker_rect = rects[0]
                icon_rect = _find_marker_image_rect(page, marker_rect)
                if icon_rect is not None:
                    anchor = icon_rect.tl
                else:
                    anchor = pymupdf.Point(
                        min(max(marker_rect.x0, 4.0), page.rect.width - 20.0),
                        min(max(marker_rect.y0 - 14, 4.0), page.rect.height - 20.0),
                    )

                try:
                    annot = page.add_file_annot(
                        anchor,
                        data,
                        ascii_name,
                        ufilename=filename,
                        desc=desc,
                        icon="Paperclip",
                    )
                    if icon_rect is not None:
                        annot.set_opacity(0.0)
                        annot.update()
                        h = page.rect.height
                        pdf_rect = (
                            f"[ {icon_rect.x0:.2f} {h - icon_rect.y1:.2f} "
                            f"{icon_rect.x1:.2f} {h - icon_rect.y0:.2f} ]"
                        )
                        doc.xref_set_key(annot.xref, "Rect", pdf_rect)

                    ef_ref = doc.xref_get_key(annot.xref, "FS/EF/F")
                    if ef_ref[0] == "xref":
                        sx = int(ef_ref[1].split()[0])
                        doc.xref_set_key(sx, "Type", "/EmbeddedFile")
                        doc.xref_set_key(sx, "Subtype", mime_subtype)
                        doc.xref_set_key(annot.xref, "FS/EF/UF", ef_ref[1])

                    attached_pages += 1
                except Exception:
                    pass

                for r in rects:
                    page.add_redact_annot(r, fill=None)
                pages_to_redact.add(pno)
                break

            try:
                doc.embfile_add(
                    filename, data, filename=ascii_name, ufilename=filename, desc=desc
                )
            except Exception:
                pass

        for pno in pages_to_redact:
            try:
                doc[pno].apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE)
            except Exception:
                pass

        tmp_out = pdf_path.with_suffix(".att.pdf")
        doc.save(str(tmp_out), garbage=3, deflate=True)
        tmp_out.replace(pdf_path)
    finally:
        doc.close()

    return attached_pages


def extract_word_attachments(source: Path) -> list[tuple[str, bytes]]:
    """从 docx 中提取 OLE 内嵌对象，作为 PDF 附件补进转换结果。"""

    with tempfile.TemporaryDirectory(prefix="word_att_") as tmp:
        try:
            docx_path = ensure_docx(source, Path(tmp))
        except SystemExit:
            return []
        if not docx_path.is_file():
            return []
        result: list[tuple[str, bytes]] = []
        with zipfile.ZipFile(docx_path) as archive:
            for name in archive.namelist():
                if not re.match(r"word/embeddings/oleObject\d+\.bin$", name, re.I):
                    continue
                try:
                    data = archive.read(name)
                    extracted = _ole_attachment(data, "")
                    if not extracted:
                        continue
                    label, payload = extracted
                    if not label:
                        label = f"{Path(name).stem}{_sniff_extension(payload, '')}"
                    if label not in {item[0] for item in result}:
                        result.append((label, payload))
                except (KeyError, OSError, RuntimeError):
                    continue
        return result


def render_word_with_libreoffice(
    source: Path,
    target: Path,
    level: int = 1,
    *,
    strip_headers_footers: bool = False,
    split_on_chapters: bool = True,
) -> int:
    """高保真引擎：用 LibreOffice 原生导出 PDF（Word 排版），返回书签数量。"""

    soffice = find_libreoffice()
    if not soffice:
        raise SystemExit(
            "未安装 LibreOffice：Word→PDF 原生转换需要 LibreOffice。"
            "macOS 可执行：brew install --cask libreoffice；"
            "或使用 --word-engine story 切换回内置渲染引擎。"
        )

    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="word_lo_") as tmp:
        work = Path(tmp)
        prepared, ole_entries = _prepare_docx_for_libreoffice(
            source,
            work,
            level,
            strip_headers_footers=strip_headers_footers,
            split_on_chapters=split_on_chapters,
        )
        command = [
            soffice,
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf:writer_pdf_Export",
            "--outdir",
            str(work),
            str(prepared),
        ]
        try:
            completed = subprocess.run(
                command,
                capture_output=True,
                text=True,
                errors="replace",
                timeout=600,
                stdin=subprocess.DEVNULL,
            )
        except (OSError, subprocess.SubprocessError) as exc:
            raise SystemExit(f"LibreOffice 转换失败：{exc}") from exc

        generated = work / f"{prepared.stem}.pdf"
        if completed.returncode != 0 or not generated.is_file():
            detail = (completed.stderr or completed.stdout or "").strip()[:300]
            raise SystemExit(f"LibreOffice 未能导出 PDF：{detail or '未知错误'}")
        generated.replace(target)

    if ole_entries:
        _attach_ole_annotations(target, ole_entries)

    doc = pymupdf.open(target)
    try:
        toc = doc.get_toc(simple=True)
    finally:
        doc.close()

    print(f"[信息] LibreOffice 导出 PDF：{len(toc)} 个书签，{len(ole_entries)} 个内嵌附件")
    return len(toc)


def render_word_to_pdf(
    source: Path,
    target: Path,
    level: int = 1,
    engine: str = "auto",
    *,
    strip_headers_footers: bool = False,
    split_on_chapters: bool = True,
) -> int:
    """Word -> 中间 PDF。

    engine:
      - auto: 优先 LibreOffice 原生转换（保真），无 LibreOffice 回退 Story 渲染；
      - libreoffice: 必须原生转换；
      - story: 使用内置 OOXML→Story 引擎。
    返回可用于章节切分的书签数量。
    """

    choice = (engine or "auto").strip().lower()
    if choice not in {"auto", "libreoffice", "story"}:
        raise SystemExit(f"未知的 Word 转换引擎：{engine}（可选 auto/libreoffice/story）")

    use_lo = choice == "libreoffice" or (choice == "auto" and find_libreoffice())
    if use_lo:
        print(f"[信息] Word→PDF 引擎：LibreOffice（原生排版，{source}）")
        bookmarks = render_word_with_libreoffice(
            source,
            target,
            level=level,
            strip_headers_footers=strip_headers_footers,
            split_on_chapters=split_on_chapters,
        )
    else:
        print(f"[信息] Word→PDF 引擎：Story 内置渲染（{source}）")
        bookmarks = render_word_with_story(source, target, level)
    print(f"[信息] 中间 PDF：{display_path(target)}（{bookmarks} 个章节书签）")
    return bookmarks



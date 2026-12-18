#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF 按章节拆分的具体实现。

本模块由 split_file.split_document 调用，负责 PDF 章节识别、页码定位、
分册写出与 JSON 报告。Word 文档先由 word_chapter 渲染为带书签的中间 PDF，
再复用本模块的 split_pdf 完成拆分。
"""

from __future__ import annotations

import json
import os
import re
import statistics
import sys
import unicodedata
from collections import Counter
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path

import pymupdf


SCRIPT_DIR = Path(__file__).resolve().parent


def _detect_project_root(script_dir: Path) -> Path:
    """识别项目根目录，兼容 <root>/src/<包>/ 与 <root>/src/ 两种布局。

    优先级：
    1. 环境变量 SPLIT_PDF_ROOT（服务器上布局特殊时可显式指定）；
    2. 脚本目录及其上级中含 pyproject.toml 的目录；
    3. 脚本直接放在名为 src 的目录下时，取 src 的父目录；
    4. 脚本上级中含 src 子目录的目录（<root>/src/<包> 布局）；
    5. 兜底取脚本目录的父目录。
    """

    override = os.environ.get("SPLIT_PDF_ROOT")
    if override:
        return Path(override).expanduser().resolve()

    if (script_dir / "pyproject.toml").is_file():
        return script_dir

    # 脚本直接位于 src/ 下：<root>/src/xxx.py -> <root>
    if script_dir.name == "src":
        return script_dir.parent

    for candidate in script_dir.parents:
        if (candidate / "pyproject.toml").is_file():
            return candidate

    for candidate in script_dir.parents:
        if (candidate / "src").is_dir():
            return candidate

    return script_dir.parent


# 项目根目录（相对路径均以此目录为基准）
PROJECT_ROOT = _detect_project_root(SCRIPT_DIR)

# 统一配置模块：src/config/config.yaml（各脚本共用）
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

# 同目录的 Word 支持模块（以包方式导入时也能找到）
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from src.config import cfg  # noqa: E402

# 默认输入 / 输出（相对项目根目录；split.input_pdf / split.output_dir）
INPUT_PDF = cfg("split", "input_pdf", "test.pdf")
OUTPUT_DIR = cfg("split", "output_dir", "output/split")

# 以书签的第几层作为章节（split.level）
DEFAULT_LEVEL = int(cfg("split", "level", 1) or 1)

MAX_FILENAME_LEN = int(cfg("split", "max_filename_len", 150) or 150)

# 支持输入的 Word 后缀（PDF 之外的另一种输入格式）
WORD_SUFFIXES = {".docx", ".docm", ".doc"}

# ========================================
# 识别参数（split 段，一般不需要改）
# ========================================

# 正文字号采样页数
BODY_SAMPLE_PAGES = int(cfg("split", "body_sample_pages", 80) or 80)

# 标题字号至少是正文字号的多少倍
HEADING_SIZE_RATIO = float(cfg("split", "heading_size_ratio", 1.15) or 1.15)

# 标题必须位于页面上部该比例区域内
HEADING_TOP_RATIO = float(cfg("split", "heading_top_ratio", 0.35) or 0.35)

# 章节标题在同一文档内的字号应处于同一档（相对于最大标题字号）
HEADING_SIZE_TOLERANCE = float(cfg("split", "heading_size_tolerance", 0.85) or 0.85)

# 少于该数量视为识别失败，继续尝试下一策略
MIN_CHAPTERS = int(cfg("split", "min_chapters", 2) or 2)

# 目录页最多检查前几页
TOC_SCAN_PAGES = int(cfg("split", "toc_scan_pages", 15) or 15)

# 目录页最少需要命中多少条“标题……页码”
TOC_MIN_LINES = int(cfg("split", "toc_min_lines", 3) or 3)

# 目录条目与正文标题的相似度阈值
TOC_ENTRY_SCORE = float(cfg("split", "toc_entry_score", 0.62) or 0.62)

# 书签页码与正文标题匹配页允许的最大偏移（超过则信任书签）
BOOKMARK_ALIGN_DISTANCE = int(cfg("split", "bookmark_align_distance", 2) or 2)

# 无文本内容页面的判定阈值（用于提示扫描版 PDF）
SCANNED_TEXT_THRESHOLD = int(cfg("split", "scanned_text_threshold", 30) or 30)

# PDF 页眉页脚：距页面上下边缘的比例、最少重复页数、重复页占比
HEADER_FOOTER_EDGE_RATIO = float(cfg("split", "header_footer_edge_ratio", 0.10) or 0.10)
HEADER_FOOTER_MIN_PAGES = int(cfg("split", "header_footer_min_pages", 5) or 5)
HEADER_FOOTER_PAGE_RATIO = float(cfg("split", "header_footer_page_ratio", 0.6) or 0.6)

# 兜底切分时每个文件的页数
DEFAULT_PAGES_PER_FILE = int(cfg("split", "pages_per_file", 20) or 20)


# ========================================
# 数据结构
# ========================================


@dataclass(eq=False)
class TextLine:
    """页面中的一行文本。"""

    text: str
    size: float
    bold: bool
    horizontal: bool
    bbox: pymupdf.Rect


@dataclass
class Chapter:
    """一个待输出的章节，页码均为 0 起始。"""

    title: str
    start: int
    end: int = -1
    source: str = ""
    # 书签中标注的页码（0 起始），用于校正过期书签与分册内书签页码
    hint: int | None = None


@dataclass
class TocEntry:
    """目录页上的一行条目。"""

    title: str
    hint: int


# ========================================
# 文本工具
# ========================================

_LEADER_CHARS = "…⋯.．·・•‥_—-– "

_CJK_RE = re.compile(r"[\u3400-\u9fff\uf900-\ufaff]")


def normalize_title(text: str) -> str:
    """归一化标题，用于比较与去重。"""

    text = unicodedata.normalize("NFKC", text)
    text = re.sub(r"\s+", " ", text).strip()
    text = text.strip(_LEADER_CHARS + ":：,，、;；")
    return text.casefold()


def title_similarity(a: str, b: str) -> float:
    """两个标题的相似度（0~1）。"""

    a, b = normalize_title(a), normalize_title(b)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0

    short, long = sorted((a, b), key=len)
    # 书签/目录里的标题常被截短，前缀匹配视为高可信
    if len(short) >= 6 and long.strip(" .,:;、，。").startswith(short.strip(" .,:;、，。")):
        return 0.92
    # 纯包含关系（如缩写出现在单词里）可信度较低
    if len(short) >= max(10, int(len(long) * 0.5)) and short in long:
        return 0.75

    return SequenceMatcher(None, a, b).ratio()


def join_wrapped(a: str, b: str) -> str:
    """拼接被换行拆开的标题，中文直接相连，西文补空格。"""

    if not a:
        return b
    if not b:
        return a
    if _CJK_RE.search(a[-1]) or _CJK_RE.search(b[0]):
        return a + b
    return f"{a} {b}"


def sanitize_filename(title: str, max_len: int = MAX_FILENAME_LEN) -> str:
    """把章节标题转换成跨平台安全的文件名。"""

    name = unicodedata.normalize("NFKC", title or "")
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name)
    name = re.sub(r"\s+", " ", name).strip(" .")
    if not name:
        name = "untitled"
    name = name[:max_len].strip(" .")
    return name or "untitled"


def display_path(path: Path) -> str:
    """优先用相对路径展示，便于阅读。"""

    for base in (Path.cwd(), PROJECT_ROOT):
        try:
            return str(path.relative_to(base))
        except ValueError:
            continue
    return str(path)


def resolve_input(value: str) -> Path:
    """输入路径：相对路径依次在当前目录、项目根目录下查找。"""

    path = Path(value).expanduser()
    if path.is_absolute():
        return path

    for base in (Path.cwd(), PROJECT_ROOT):
        candidate = base / path
        if candidate.exists():
            return candidate
    return PROJECT_ROOT / path


def resolve_output(value: str) -> Path:
    """输出目录：相对路径以项目根目录为基准，避免受运行目录影响。"""

    path = Path(value).expanduser()
    return path if path.is_absolute() else PROJECT_ROOT / path


# ========================================
# PDF 文档封装（带缓存）
# ========================================


class PdfDocument:
    """对 pymupdf.Document 的轻量封装，缓存逐页解析结果。"""

    def __init__(self, path: Path, password: str | None = None) -> None:
        self.path = Path(path)
        try:
            self.doc = pymupdf.open(path)
        except Exception as exc:  # 文件损坏、格式不支持等
            raise SystemExit(f"无法打开 PDF：{path}（{exc}）") from exc

        if self.doc.needs_pass:
            if not self.doc.authenticate(password or ""):
                raise SystemExit("PDF 已加密，请通过 --password 提供打开密码")

        self.page_count = self.doc.page_count
        self._lines: dict[int, list[TextLine]] = {}
        self._ocr_cache: dict[int, list] | None = None
        self.ocr_used = False
        self._top_texts: dict[int, list[str]] = {}
        self._top_blob_cache: dict[int, str] = {}
        self._top_norm: dict[int, list[str]] = {}
        self._obstacles: dict[int, dict[str, list[pymupdf.Rect]]] = {}
        self._toc_pages: list[int] | None = None
        self._body_size: float | None = None
        self._row_groups: dict[int, list[list[TextLine]]] = {}
        self._rows: dict[int, list[TextLine]] = {}

    # ---------- 逐页文本 ----------

    def lines(self, index: int) -> list[TextLine]:
        if index not in self._lines:
            parsed = self._parse_lines(index)
            # 没有文本层的页面（扫描件、文字转曲线的矢量页）回退到 OCR
            if sum(len(line.text) for line in parsed) < SCANNED_TEXT_THRESHOLD:
                ocr = self._ocr_lines(index)
                if ocr:
                    parsed = ocr
                    self.ocr_used = True
            self._lines[index] = parsed
        return self._lines[index]

    def _ocr_lines(self, index: int) -> list[TextLine]:
        """用 OCR 结果构造文本行；字号按行高估算（行高约为字号的 1.25 倍）。"""

        if self._ocr_cache is None:
            try:
                from ocr import ocr_pdf_lines  # 同一目录下的可选模块
            except ImportError:
                self._ocr_cache = {}
            else:
                try:
                    self._ocr_cache = ocr_pdf_lines(self.path)
                except Exception:
                    self._ocr_cache = {}

        converted: list[TextLine] = []
        for x0, y0, x1, y1, text, height in (self._ocr_cache or {}).get(index, []):
            converted.append(
                TextLine(
                    text=text,
                    size=round(height / 1.25, 1),
                    bold=False,
                    horizontal=True,
                    bbox=pymupdf.Rect(x0, y0, x1, y1),
                )
            )
        return converted

    def _parse_lines(self, index: int) -> list[TextLine]:
        result: list[TextLine] = []
        data = self.doc[index].get_text("dict")
        for block in data.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                spans = [s for s in line.get("spans", []) if s.get("text", "").strip()]
                if not spans:
                    continue

                text = re.sub(r"\s+", " ", "".join(s["text"] for s in spans)).strip()
                if not text:
                    continue

                # 用“字符数最多”的字号代表整行，避免上标/下标干扰
                sizes: Counter[float] = Counter()
                bold_chars = 0
                total_chars = 0
                for span in spans:
                    count = len(span["text"].strip())
                    sizes[round(span["size"], 1)] += count
                    total_chars += count
                    font = span.get("font", "").lower()
                    if span.get("flags", 0) & 16 or "bold" in font or "black" in font:
                        bold_chars += count

                direction = line.get("dir", (1.0, 0.0))
                result.append(
                    TextLine(
                        text=text,
                        size=sizes.most_common(1)[0][0],
                        bold=bold_chars * 2 >= max(total_chars, 1),
                        horizontal=abs(direction[0] - 1.0) < 1e-3
                        and abs(direction[1]) < 1e-3,
                        bbox=pymupdf.Rect(line["bbox"]),
                    )
                )
        return result

    def top_texts(self, index: int) -> list[str]:
        """页面顶部区域的文本行，用于与目录/书签标题匹配。"""

        if index not in self._top_texts:
            page = self.doc[index]
            limit = page.rect.height * 0.4
            self._top_texts[index] = [
                line.text
                for line in sorted(
                    (ln for ln in self.lines(index) if ln.horizontal),
                    key=lambda ln: (ln.bbox.y0, ln.bbox.x0),
                )
                if line.bbox.y0 <= limit
            ][:24]
        return self._top_texts[index]

    def top_blob(self, index: int) -> str:
        """顶部区域文字归一化后的拼接结果，用于快速预筛。"""

        if index not in self._top_blob_cache:
            self._top_blob_cache[index] = normalize_title(
                " ".join(self.top_texts(index))
            )
        return self._top_blob_cache[index]

    def top_norm(self, index: int) -> list[str]:
        """顶部区域各行的归一化文本。"""

        if index not in self._top_norm:
            self._top_norm[index] = [normalize_title(text) for text in self.top_texts(index)]
        return self._top_norm[index]

    def body_font_size(self) -> float:
        """正文主体字号：按字符数统计出现次数最多的字号。"""

        if self._body_size is None:
            counter: Counter[float] = Counter()
            step = max(1, self.page_count // BODY_SAMPLE_PAGES)
            for index in range(0, self.page_count, step):
                for line in self.lines(index):
                    if 4.0 <= line.size <= 40.0:
                        counter[line.size] += len(line.text)
            self._body_size = counter.most_common(1)[0][0] if counter else 10.0
        return self._body_size

    # ---------- 插图 / 表格 / 矢量图 ----------

    def obstacles(self, index: int) -> dict[str, list[pymupdf.Rect]]:
        """页面上的图元区域（图片、表格、成片的矢量图）。"""

        if index in self._obstacles:
            return self._obstacles[index]

        page = self.doc[index]
        page_area = page.rect.get_area() or 1.0
        result: dict[str, list[pymupdf.Rect]] = {
            "images": [],
            "tables": [],
            "drawings": [],
        }

        try:
            for info in page.get_image_info():
                rect = pymupdf.Rect(info.get("bbox"))
                if not rect.is_empty and rect.get_area() > 0:
                    result["images"].append(rect)
        except Exception:
            pass

        try:
            for table in page.find_tables().tables:
                rect = pymupdf.Rect(table.bbox)
                if not rect.is_empty and rect.get_area() > 0:
                    result["tables"].append(rect)
        except Exception:
            # find_tables 在个别 PDF 上会失败，忽略即可
            pass

        try:
            for rect in page.cluster_drawings():
                rect = pymupdf.Rect(rect)
                # 只把成片的矢量图当作“图内文字”的判定依据
                if not rect.is_empty and rect.get_area() >= page_area * 0.05:
                    result["drawings"].append(rect)
        except Exception:
            pass

        self._obstacles[index] = result
        return result

    def is_figure_text(
        self,
        index: int,
        line: TextLine,
        include_drawings: bool,
    ) -> bool:
        """判断某行文字是否位于插画/表格/矢量图内部（即图注、元件标注等）。"""

        obstacles = self.obstacles(index)
        rects = obstacles["images"] + obstacles["tables"]
        if include_drawings:
            rects = rects + obstacles["drawings"]

        line_area = line.bbox.get_area() or 1.0
        center = pymupdf.Point(
            (line.bbox.x0 + line.bbox.x1) / 2,
            (line.bbox.y0 + line.bbox.y1) / 2,
        )
        for rect in rects:
            if rect.contains(center):
                return True
            overlap = rect & line.bbox
            if not overlap.is_empty and overlap.get_area() >= line_area * 0.6:
                return True
        return False

    # ---------- 同一行的文本片段 ----------

    def row_groups(self, index: int) -> list[list[TextLine]]:
        """把同一视觉行上的多个文本片段聚成一组（编号、标题、页码常被拆开）。"""

        if index not in self._row_groups:
            groups: list[list[TextLine]] = []
            for line in sorted(
                (ln for ln in self.lines(index) if ln.horizontal),
                key=lambda ln: (ln.bbox.y0, ln.bbox.x0),
            ):
                for group in groups:
                    ref = group[0]
                    tolerance = max(2.0, min(ref.size, line.size) * 0.4)
                    if abs(ref.bbox.y0 - line.bbox.y0) <= tolerance:
                        group.append(line)
                        break
                else:
                    groups.append([line])
            for group in groups:
                group.sort(key=lambda ln: ln.bbox.x0)
            self._row_groups[index] = groups
        return self._row_groups[index]

    def rows(self, index: int) -> list[TextLine]:
        """按视觉行合并后的文本行。"""

        if index not in self._rows:
            merged: list[TextLine] = []
            for group in self.row_groups(index):
                text = ""
                bbox = group[0].bbox
                for line in group:
                    text = join_wrapped(text, line.text) if text else line.text
                    bbox = bbox | line.bbox
                merged.append(
                    TextLine(
                        text=text,
                        size=max(line.size for line in group),
                        bold=any(line.bold for line in group),
                        horizontal=True,
                        bbox=bbox,
                    )
                )
            self._rows[index] = merged
        return self._rows[index]

    # ---------- 目录页 ----------

    def toc_pages(self) -> list[int]:
        """识别正文中的目录页（多行“标题……页码”）。

        额外排除三类误判：条目标题全是纯数字（正文步骤页的编号列）、
        条目页码全部相同（不可能是目录的页码序列），以及正文中带右对齐
        数字的规格表（无章节编号且页面没有“目录/CONTENTS”标题）。
        """

        if self._toc_pages is None:
            pages: list[int] = []
            for index in range(min(self.page_count, TOC_SCAN_PAGES)):
                entries = toc_row_entries(self, index)
                if len(entries) < TOC_MIN_LINES:
                    continue
                titles = [title for _, title, _, _ in entries]
                page_numbers = [page for _, _, page, _ in entries]
                if all(re.fullmatch(r"[\d.\-]+", title or "") for title in titles):
                    continue
                if len(set(page_numbers)) < 2:
                    continue
                numbered = sum(1 for item in entries if item[3])
                if numbered < TOC_MIN_LINES:
                    head_text = " ".join(line.text for line in self.lines(index)[:8])
                    if not re.search(r"目录|目錄|目次|contents|table of contents", head_text, re.I):
                        continue
                pages.append(index)
            self._toc_pages = pages
        return self._toc_pages

    def blank_text_pages(self) -> list[int]:
        """没有文本层的页面（通常是扫描页），标题识别对其无效。"""

        return [
            index
            for index in range(self.page_count)
            if sum(len(line.text) for line in self.lines(index)) < SCANNED_TEXT_THRESHOLD
        ]


# ========================================
# 标题特征
# ========================================

# “1. 标题”“7.标题”“第三章 标题”，排除“3.2.1”“9-1-2”这类多级编号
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


def heading_pattern(text: str) -> tuple[int | None, str] | None:
    """判断文本是否符合章节标题特征，返回（编号, 类型）。"""

    text = text.strip()
    if not (2 <= len(text) <= 120):
        return None

    match = _NUM_HEADING_RE.match(text)
    if match:
        rest = match.group("rest").strip()
        # 纯型号/编号（如 “50PUH7231/96”）不算标题
        if not re.search(r"\s", rest) and re.search(r"\d", rest):
            return None
        if _SENTENCE_END_RE.search(rest):
            return None
        return int(match.group("num")), "num"

    if _CN_HEADING_RE.match(text):
        return None, "cn"

    if _KEYWORD_HEADING_RE.match(text):
        return None, "keyword"

    return None


def merge_wrapped_title(pdf: PdfDocument, index: int, line: TextLine) -> str:
    """把折行的标题合并成一行，例如 “2. Precautions, Notes, and” + “Abbreviation List”。"""

    followers = [
        ln
        for ln in pdf.lines(index)
        if ln.horizontal
        and ln is not line
        and abs(ln.size - line.size) <= 0.8
        # 紧贴在标题下方（允许少量 bbox 重叠）
        and -line.size <= ln.bbox.y0 - line.bbox.y1 <= line.size * 0.9
        # 左对齐，排除双栏排版中另一栏的标题
        and abs(ln.bbox.x0 - line.bbox.x0) <= 8
        and heading_pattern(ln.text) is None
    ]
    if not followers:
        return line.text

    nxt = min(followers, key=lambda ln: ln.bbox.y0)
    title = join_wrapped(line.text, nxt.text)
    return title[:120]


# ========================================
# 书签清洗（占位项 / 附件项 / 失效页码）
# ========================================

_PLACEHOLDER_TITLE_RE = re.compile(r"^[\d\s.\-_()\[\]]+$")
_ATTACHMENT_EXT_RE = re.compile(
    r"\.(pdf|docx?|xlsx?|pptx?|zip|rar|7z|png|jpe?g|gif|dwg|dxf|sch|pcb|brd)\b",
    re.IGNORECASE,
)
_PAGE_NUMBER_RE = re.compile(r"^\d{1,4}$")


def _is_placeholder_title(title: str) -> bool:
    """纯数字/符号书签（如封面上的“1”）不是章节。"""

    return bool(_PLACEHOLDER_TITLE_RE.fullmatch(title.strip()))


def _looks_like_attachment_title(title: str) -> bool:
    """附件型书签（原理图、位号图等文件名）不是正文章节。"""

    text = title.strip()
    if re.match(r"^\d{1,2}\s*[.、．](?!\d)\S", text):
        return False
    if len(text) >= 30 and text.count("_") >= 3:
        return True
    return bool(_ATTACHMENT_EXT_RE.search(text)) and len(text) >= 12


def _bookmark_hint(
    entries: list[tuple[str, int | None]],
    printed: list[TocEntry],
    index: int,
    page_count: int,
) -> int:
    """书签页码失效时，优先用目录页码，其次用相邻书签推算提示页（0 起始）。"""

    title = entries[index][0]
    for entry in printed:
        if title_similarity(title, entry.title) >= 0.82:
            return min(max(entry.hint, 0), page_count - 1)
    for position in range(index - 1, -1, -1):
        hint = entries[position][1]
        if hint is not None:
            return min(hint + 1, page_count - 1)
    for position in range(index + 1, len(entries)):
        hint = entries[position][1]
        if hint is not None:
            return max(hint - 1, 0)
    return 0


# ========================================
# 策略一：PDF 书签 / 大纲
# ========================================


def detect_by_bookmarks(pdf: PdfDocument, level: int) -> list[Chapter]:
    toc = pdf.doc.get_toc(simple=True)
    if not toc:
        print("[信息] 未发现书签，跳过书签识别")
        return []

    levels = sorted({int(row[0]) for row in toc})
    target = level if level in levels else levels[0]

    entries: list[tuple[str, int | None]] = []
    seen_titles: set[str] = set()
    for lvl, title, page in toc:
        title = (title or "").strip()
        if int(lvl) != target or not title:
            continue
        if _is_placeholder_title(title) or _looks_like_attachment_title(title):
            continue
        # 复杂 PDF 的嵌入图纸会重复整套书签，按标题归一去重后再定位
        key = normalize_title(title)
        if key in seen_titles:
            continue
        seen_titles.add(key)
        hint = int(page) - 1 if 1 <= int(page) <= pdf.page_count else None
        entries.append((title, hint))

    if len(entries) < MIN_CHAPTERS:
        print(f"[信息] 书签中第 {target} 层条目不足 {MIN_CHAPTERS} 个，跳过")
        return []

    exclude = set(pdf.toc_pages())
    printed = parse_printed_toc(pdf)
    resolved: list[tuple[str, int]] = []
    for index, (title, hint) in enumerate(entries):
        if hint is None:
            fallback = _bookmark_hint(entries, printed, index, pdf.page_count)
            page, score = align_title(pdf, title, fallback, exclude)
            if page is None or score < TOC_ENTRY_SCORE:
                print(f"[提示] 书签页码失效且正文未定位，已忽略：《{title}》")
                continue
            print(f"[提示] 书签页码失效，按正文定位到 P{page + 1}：《{title}》")
            hint = page
        resolved.append((title, hint))

    # 嵌入图纸常把整套书签指向封面/目录页；有正文章节时丢弃这些前置页书签。
    if len(resolved) > 1:
        front_pages = {0, *exclude}
        resolved = [item for item in resolved if item[1] not in front_pages]
    # 同一页上的简繁/空格变体是同一章节，保留首次出现的标题。
    unique: list[tuple[str, int]] = []
    for title, page in resolved:
        if any(
            page == other_page
            and (
                normalize_title(title) == normalize_title(other_title)
                or title_similarity(title, other_title) >= 0.8
            )
            for other_title, other_page in unique
        ):
            continue
        unique.append((title, page))
    resolved = unique

    chapters: list[Chapter] = []
    matched = 0
    for title, hint in resolved:
        page, score = align_title(pdf, title, hint, exclude)
        # 原生书签页码通常准确；标题全文匹配可能因正文引用而误判，
        # 只在匹配页与书签页相邻时才校正（容忍排版造成的 1~2 页偏移）。
        near = page is not None and abs(page - hint) <= BOOKMARK_ALIGN_DISTANCE
        if score >= TOC_ENTRY_SCORE and near:
            matched += 1
            chapters.append(
                Chapter(title=title, start=page, source="bookmark", hint=hint)
            )
        else:
            chapters.append(Chapter(title=title, start=hint, source="bookmark"))

    if len(resolved) >= 3 and matched / len(resolved) < 0.5:
        print("[信息] 书签标题与正文匹配度过低，书签可能已失效，跳过")
        return []

    return dedupe_chapters(chapters)


# ========================================
# 策略二：正文目录页
# ========================================

_TOC_LINE_RE = re.compile(
    r"^(?P<title>.+?\S)\s*[.．·…⋯・•‥]{2,}\s*(?P<page>\d{1,4})\s*$"
)

# 整段都是引导符（目录排版里常单独成段）
_LEADER_ONLY_RE = re.compile(r"^[.．·…⋯・•‥_\-\s]+$")

_PAGE_NO_RE = re.compile(r"^\d{1,4}$")


def toc_row_entries(pdf: PdfDocument, index: int) -> list[tuple[float, str, int, bool]]:
    """解析某页上的目录条目，兼容三种排版。

    1. 单段：“标题……12”；
    2. 多段同行：“标题” “……” “12”；
    3. 只有“标题”和靠右的“12”（无引导符）。
    返回（左侧缩进 x0, 标题, 页码, 是否带章节编号）。
    """

    entries: list[tuple[float, str, int, bool]] = []
    for group in pdf.row_groups(index):
        parts = [line.text.strip() for line in group if line.text.strip()]
        if not parts:
            continue

        page_no: int | None = None
        title = ""
        if len(parts) >= 2 and _PAGE_NO_RE.match(parts[-1]):
            page_no = int(parts[-1])
            title = strip_leaders(
                " ".join(part for part in parts[:-1] if not _LEADER_ONLY_RE.match(part))
            )
        else:
            match = _TOC_LINE_RE.match(" ".join(parts))
            if match:
                page_no = int(match.group("page"))
                title = strip_leaders(match.group("title"))

        if not title or page_no is None or not (0 < page_no <= 9999):
            continue
        numbered = bool(re.match(r"^\d{1,2}\s*[.、．](?!\d)\s*\S", title))
        entries.append((group[0].bbox.x0, title, page_no, numbered))

    return entries


def parse_printed_toc(pdf: PdfDocument) -> list[TocEntry]:
    """解析正文目录页，取章节级条目。"""

    entries: list[TocEntry] = []

    for index in pdf.toc_pages():
        page_entries = toc_row_entries(pdf, index)
        if len(page_entries) < TOC_MIN_LINES:
            continue

        base_x = min(item[0] for item in page_entries)
        numbered_count = sum(1 for item in page_entries if item[3])
        # 目录里多数条目带章节编号时，未编号的缩进项都是子标题，直接丢弃
        use_numbering = numbered_count >= MIN_CHAPTERS

        for x0, title, page_no, numbered in page_entries:
            keep = numbered if use_numbering else x0 <= base_x + 6
            if keep:
                entries.append(TocEntry(title=title, hint=page_no - 1))

    return entries


def strip_leaders(text: str) -> str:
    return re.sub(r"[\s.．·…⋯・•‥_\-–—]+$", "", text).strip()


def clean_toc_title(text: str) -> str:
    """去掉目录行中的点线引导符和结尾页码，得到纯标题。"""

    text = re.sub(r"[.…⋯·•‥_]{2,}\s*\d{1,4}\s*$", "", text)
    text = re.sub(r"[.…⋯·•‥\s]+$", "", text)
    return text.strip()


def detect_by_ocr_toc(pdf: PdfDocument) -> list[Chapter]:
    """OCR 文档专用：按目录页的一级标题顺序，全文定位各自的起始页。

    OCR 结果里目录的标题列与页码列常被拆散，页码不可靠，因此只取标题，
    再逐条在正文中搜索定位。
    """

    titles: list[str] = []
    for index in pdf.toc_pages():
        for line in pdf.lines(index):
            if not line.horizontal:
                continue
            text = clean_toc_title(line.text.strip())
            match = re.match(r"^(\d{1,2})\s*[.、．]\s*\S", text)
            if not match or re.match(r"^\d{1,2}\s*[.、．]\s*\d", text):
                continue
            # 同一行出现第二个“N. ”多为两栏粘连的识别结果
            if re.search(r"\s\d{1,2}\s*[.、．]\s*\S", text):
                continue
            titles.append(text)

    titles = list(dict.fromkeys(titles))
    if len(titles) < MIN_CHAPTERS:
        print(f"[信息] OCR 目录中只找到 {len(titles)} 个一级标题，跳过")
        return []

    exclude = set(pdf.toc_pages())
    chapters: list[Chapter] = []
    for position, title in enumerate(titles):
        hint = round(position * pdf.page_count / len(titles))
        page, score = align_title(pdf, title, hint, exclude)
        if page is None or score < TOC_ENTRY_SCORE:
            print(f"[提示] OCR 目录条目未在正文定位：《{title}》")
            continue
        chapters.append(Chapter(title=title, start=page, source="ocr_toc"))

    return dedupe_chapters(chapters) if len(chapters) >= MIN_CHAPTERS else []


def detect_by_printed_toc(pdf: PdfDocument) -> list[Chapter]:
    entries = parse_printed_toc(pdf)
    if len(entries) < MIN_CHAPTERS:
        print("[信息] 未发现可用的正文目录页，跳过目录页识别")
        return []

    exclude = set(pdf.toc_pages())
    matched: list[tuple[TocEntry, int | None, float]] = []
    for entry in entries:
        page, score = align_title(pdf, entry.title, entry.hint, exclude)
        matched.append((entry, page, score))

    offsets = [
        page - entry.hint
        for entry, page, score in matched
        if page is not None and score >= 0.9
    ]
    offset = int(statistics.median(offsets)) if offsets else 0

    chapters: dict[int, tuple[float, Chapter]] = {}
    for entry, page, score in matched:
        if score < 0.9 and offset:
            # 目录页码与实际页码常有固定偏移，用偏移后的位置再匹配一次
            page2, score2 = align_title(pdf, entry.title, entry.hint + offset, exclude)
            if score2 > score:
                page, score = page2, score2

        if score < TOC_ENTRY_SCORE or page is None:
            if offset:
                estimate = min(max(entry.hint + offset, 0), pdf.page_count - 1)
                if page_title_score(pdf, estimate, entry.title) >= 0.45:
                    page, score = estimate, 0.5
                    print(f"[提示] 目录条目未精确定位，按页码偏移推算：《{entry.title}》")
                else:
                    print(f"[提示] 目录条目在正文中不存在，已忽略：《{entry.title}》")
                    continue
            else:
                print(f"[提示] 目录条目无法定位，已忽略：《{entry.title}》")
                continue

        existing = chapters.get(page)
        if existing is None or score > existing[0]:
            chapters[page] = (score, Chapter(entry.title, page, source="toc_page"))

    if len(chapters) < MIN_CHAPTERS:
        return []

    result = [chapter for _, chapter in chapters.values()]
    return dedupe_chapters(result)


# ========================================
# 策略三：正文标题样式 + 编号
# ========================================


def detect_by_heading_style(pdf: PdfDocument) -> list[Chapter]:
    body = pdf.body_font_size()
    min_size = max(body * HEADING_SIZE_RATIO, body + 1.5)
    toc_pages = set(pdf.toc_pages())

    candidates: list[tuple[int, TextLine, int | None, str]] = []

    for index in range(pdf.page_count):
        if index in toc_pages:
            continue
        page = pdf.doc[index]
        top_limit = page.rect.height * HEADING_TOP_RATIO
        best: tuple[float, float, TextLine, int | None, str] | None = None

        for line in pdf.lines(index):
            if not line.horizontal:
                continue
            if line.size < min_size and not line.bold:
                continue
            if line.bbox.y0 > top_limit:
                continue

            pattern = heading_pattern(line.text)
            if pattern is None:
                continue
            num, kind = pattern

            # 编号标题允许出现在矢量图上方；关键字标题严格排除图内文字
            if pdf.is_figure_text(index, line, include_drawings=kind != "num"):
                continue

            key = (line.size, -line.bbox.y0)
            if best is None or key > (best[0], best[1]):
                best = (line.size, -line.bbox.y0, line, num, kind)

        if best is not None:
            candidates.append((index, best[2], best[3], best[4]))

    if len(candidates) < MIN_CHAPTERS:
        print(f"[信息] 按字号/编号只找到 {len(candidates)} 个候选标题，跳过")
        return []

    # 只保留最大字号那一档：章节标题通常比小节标题更醒目
    max_size = max(line.size for _, line, _, _ in candidates)
    candidates = [
        item
        for item in candidates
        if item[1].size >= max_size * HEADING_SIZE_TOLERANCE
    ]

    # 去掉每页都出现的页眉页脚式“标题”
    title_counts = Counter(normalize_title(line.text) for _, line, _, _ in candidates)
    repeat_limit = max(3, pdf.page_count // 2)
    candidates = [
        item
        for item in candidates
        if title_counts[normalize_title(item[1].text)] < repeat_limit
    ]

    # 章节编号必须递增，可过滤掉正文里的编号列表项
    chapters: list[Chapter] = []
    last_num = -1
    for index, line, num, _kind in candidates:
        if num is not None:
            if num <= last_num:
                continue
            last_num = num
        title = merge_wrapped_title(pdf, index, line)
        chapters.append(Chapter(title=title, start=index, source="heading"))

    if len(chapters) < MIN_CHAPTERS:
        return []

    warn_number_gaps(chapters)
    return dedupe_chapters(chapters)


def warn_number_gaps(chapters: list[Chapter]) -> None:
    """章节编号不连续时给出提示（多见于删页或合并版手册）。"""

    numbers: list[int] = []
    for chapter in chapters:
        match = re.match(r"^(\d{1,2})\s*[.、．:：]", chapter.title.strip())
        if match:
            numbers.append(int(match.group(1)))
    missing = [
        number
        for number in range(min(numbers), max(numbers) + 1)
        if number not in numbers
    ] if len(numbers) >= 2 else []
    if missing:
        print(f"[提示] 章节编号不连续，缺少：{', '.join(map(str, missing))}")


# ========================================
# 策略四：兜底按页数切分
# ========================================


def detect_by_page_ranges(pdf: PdfDocument, pages_per_file: int) -> list[Chapter]:
    step = max(1, pages_per_file)
    print(f"[警告] 未能识别章节标题，改为每 {step} 页切分一个文件")
    print("[警告] 若为扫描版 PDF，建议先 OCR 或补充书签后再拆分")

    return [
        Chapter(
            title=f"part_{start + 1:03d}-{min(start + step, pdf.page_count):03d}",
            start=start,
            source="pages",
        )
        for start in range(0, pdf.page_count, step)
    ]


# ========================================
# 标题定位与章节整理
# ========================================


def page_title_score(pdf: PdfDocument, index: int, title: str) -> float:
    return max(
        (title_similarity(title, text) for text in pdf.top_norm(index)),
        default=0.0,
    )


def title_tokens(title: str) -> list[str]:
    """取出标题中的关键词，用于全文搜索时预筛页面。"""

    parts = re.findall(r"[\u3400-\u9fff]+|[0-9a-z]+", normalize_title(title))
    return [part for part in parts if len(part) >= 2 or part.isdigit()]


def align_title(
    pdf: PdfDocument,
    title: str,
    hint: int,
    exclude: set[int],
) -> tuple[int | None, float]:
    """在文档中定位标题所在页：先查提示页附近，必要时全文搜索。"""

    hint = min(max(hint, 0), pdf.page_count - 1)
    order = [hint]
    for distance in range(1, 4):
        order.extend([hint - distance, hint + distance])

    best_page: int | None = None
    best_score = 0.0
    for index in order:
        if not (0 <= index < pdf.page_count) or index in exclude:
            continue
        score = page_title_score(pdf, index, title)
        if score > best_score:
            best_page, best_score = index, score
            if score >= 0.999:
                return best_page, best_score

    if best_score >= 0.99:
        return best_page, best_score

    # 全文搜索：先按关键词预筛页面，避免大文档逐页做字符串比对
    tokens = title_tokens(title)
    for index in range(pdf.page_count):
        if index in exclude:
            continue
        if tokens and not any(token in pdf.top_blob(index) for token in tokens):
            continue
        score = page_title_score(pdf, index, title)
        if score > best_score:
            best_page, best_score = index, score
            if score >= 0.999:
                break
    return best_page, best_score


def dedupe_chapters(chapters: list[Chapter]) -> list[Chapter]:
    """按起始页去重。

    同一起始页出现多个不同章节标题（Word 原文里两章同页，LibreOffice 忠实
    排版后书签同页）时合并为一个章节，标题用 “ / ” 连接，避免静默丢章；
    同标题反复出现（页眉式标题）则跳过。
    """

    starts: dict[int, list[Chapter]] = {}
    for chapter in chapters:
        starts.setdefault(chapter.start, []).append(chapter)

    merged_at_page: set[int] = set()
    result: list[Chapter] = []
    for start in sorted(starts):
        group = starts[start]
        titles: list[str] = []
        for chapter in group:
            if any(
                normalize_title(title) == normalize_title(chapter.title)
                or title_similarity(title, chapter.title) >= 0.8
                for title in titles
            ):
                continue
            titles.append(chapter.title)
        if len(titles) > 1:
            merged_at_page.add(start + 1)
            print(
                f"[提示] 第 {start + 1} 页含 {len(titles)} 个章节起始，按页拆分合并保存："
                + " / ".join(titles)
            )
        result.append(Chapter(titles[0] if len(titles) == 1 else " / ".join(titles), start))

    deduped: list[Chapter] = []
    for chapter in result:
        if deduped and normalize_title(deduped[-1].title) == normalize_title(chapter.title):
            continue
        deduped.append(chapter)
    return deduped


def finalize_chapters(chapters: list[Chapter], page_count: int) -> list[Chapter]:
    """补齐结束页，并把首个章节之前的内容作为前置部分输出。"""

    chapters = [
        chapter
        for chapter in dedupe_chapters(chapters)
        if 0 <= chapter.start < page_count
    ]
    if not chapters:
        return []

    if chapters[0].start > 0:
        chapters.insert(
            0,
            Chapter(
                title="front_matter",
                start=0,
                source="front",
            ),
        )

    for position, chapter in enumerate(chapters):
        next_start = (
            chapters[position + 1].start
            if position + 1 < len(chapters)
            else page_count
        )
        chapter.end = next_start - 1
    return chapters


# ========================================
# 主流程
# ========================================


def detect_chapters(
    pdf: PdfDocument,
    level: int,
    pages_per_file: int,
    fallback: bool = True,
) -> tuple[list[Chapter], str]:
    """按优先级依次尝试各种识别方式。

    fallback=True 时全部失败会按页数兜底切分；fallback=False 时返回空列表
    与 "none"，供「只拆分有章节的 PDF」的场景使用。
    """

    bookmark = _run_strategy("书签", lambda: detect_by_bookmarks(pdf, level))
    if bookmark:
        print(f"[信息] 使用「书签」识别到 {len(bookmark)} 个章节")
        return bookmark, "bookmark"

    heading = _run_strategy("正文标题样式", lambda: detect_by_heading_style(pdf))

    if pdf.ocr_used and pdf.toc_pages():
        ocr_toc = _run_strategy("OCR 目录页", lambda: detect_by_ocr_toc(pdf))
        if ocr_toc:
            print(f"[信息] 使用「OCR 目录页」识别到 {len(ocr_toc)} 个章节")
            return ocr_toc, "ocr_toc"

    # 原生文本的目录页标题列与页码列都能对齐，直接用目录页识别
    if pdf.toc_pages() and not pdf.ocr_used:
        toc = _run_strategy("正文目录页", lambda: detect_by_printed_toc(pdf))
        merged = merge_toc_and_heading(toc, heading)
        if len(merged) >= MIN_CHAPTERS:
            print(f"[信息] 结合目录页与正文标题，识别到 {len(merged)} 个章节")
            return merged, "toc_page+heading"

    if heading:
        print(f"[信息] 使用「正文标题样式」识别到 {len(heading)} 个章节")
        return heading, "heading"

    if not fallback:
        print("[信息] 未能识别到章节，按要求不做拆分")
        return [], "none"

    return detect_by_page_ranges(pdf, pages_per_file), "pages"


def _run_strategy(label: str, detector) -> list[Chapter]:
    try:
        chapters = detector()
    except Exception as exc:  # 单个策略异常不影响后续兜底
        print(f"[警告] {label}识别出错：{exc}")
        return []
    if len(chapters) < MIN_CHAPTERS:
        print(f"[信息] {label}未得到有效章节")
        return []
    return chapters


def merge_toc_and_heading(
    toc_chapters: list[Chapter],
    heading_chapters: list[Chapter],
) -> list[Chapter]:
    """以目录页结果为准，用正文标题结果补齐目录中缺失或定位错误的章节。"""

    if not toc_chapters:
        return heading_chapters
    if not heading_chapters:
        return toc_chapters

    starts = {chapter.start for chapter in toc_chapters}
    merged = list(toc_chapters)

    for chapter in heading_chapters:
        if chapter.start in starts:
            continue
        # 目录里没有对应条目（目录过期/漏页），补上正文实际检测到的章节
        if any(
            title_similarity(chapter.title, other.title) >= 0.8
            for other in toc_chapters
        ):
            continue
        merged.append(chapter)
        starts.add(chapter.start)
        print(f"[提示] 目录页缺少该章节，已按正文标题补充：《{chapter.title}》")

    return sorted(merged, key=lambda c: c.start)


def print_chapters(chapters: list[Chapter]) -> None:
    print("-" * 72)
    print(f"{'序号':<4}{'页码':<14}{'来源':<12}标题")
    print("-" * 72)
    for position, chapter in enumerate(chapters):
        pages = f"P{chapter.start + 1}-P{chapter.end + 1}"
        print(f"{position:<6}{pages:<16}{chapter.source:<14}{chapter.title}")
    print("-" * 72)


def toc_slice(toc: list, chapter: Chapter) -> list[list]:
    """把整本书的书签裁剪成当前分册内的书签，并校正过期书签的页码。"""

    start, end = chapter.start, chapter.end
    length = end - start + 1

    rows: list[list] = []
    for level, title, page in toc:
        page = int(page)
        if not (start + 1 <= page <= end + 1):
            continue
        # 书签页码可能整体偏移：按该章节“书签标注页”与“实际页”的差值修正
        offset = chapter.hint if chapter.hint is not None else start
        new_page = max(1, min(page - offset, length))
        rows.append([int(level), str(title), new_page])

    if not rows:
        return []

    base = min(row[0] for row in rows)
    return [[max(1, row[0] - base + 1), row[1], row[2]] for row in rows]


_META_KEYS = {
    "author",
    "producer",
    "creator",
    "title",
    "creationDate",
    "modDate",
    "subject",
    "keywords",
    "trapped",
}


def chapter_metadata(meta: dict | None, title: str) -> dict:
    cleaned = {
        key: str(value)
        for key, value in (meta or {}).items()
        if key in _META_KEYS and value
    }
    cleaned["title"] = title
    return cleaned


def _repair_attachment_name(name: str) -> str:
    """pymupdf 读回的附件名是 UTF-8 字节按 latin-1 解码的结果，还原真实名字。"""

    try:
        return name.encode("latin-1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return name


def _collect_annot_attachment_names(doc: pymupdf.Document) -> set[str]:
    """收集文档所有页面中 FileAttachment 批注的附件名（用于区分未定位的文档级附件）。"""

    names: set[str] = set()
    for pno in range(doc.page_count):
        page = doc[pno]
        for annot in page.annots() or []:
            if annot.type[0] != pymupdf.PDF_ANNOT_FILE_ATTACHMENT:
                continue
            info = annot.file_info or {}
            raw_name = info.get("filename") or info.get("ufilename") or ""
            if raw_name:
                names.add(_repair_attachment_name(raw_name))
    return names


def _ascii_filename(name: str, fallback_index: int = 0) -> str:
    stem = Path(name).stem
    suffix = Path(name).suffix
    safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", stem).strip("_")
    safe_suffix = re.sub(r"[^A-Za-z0-9.]+", "", suffix)
    if not safe_stem:
        safe_stem = f"attachment_{fallback_index}"
    return f"{safe_stem}{safe_suffix}"


def _copy_embedded_files(
    source: pymupdf.Document,
    target: pymupdf.Document,
    placed_names: set[str] | None = None,
) -> None:
    """把本分册页面上的附件及未定位的源文档附件写入拆分后的小 PDF。"""

    added: set[str] = set()
    for pno in range(target.page_count):
        page = target[pno]
        for annot in page.annots() or []:
            if annot.type[0] != pymupdf.PDF_ANNOT_FILE_ATTACHMENT:
                continue
            info = annot.file_info or {}
            fname = _repair_attachment_name(
                info.get("ufilename") or info.get("filename") or ""
            )
            if not fname or fname in added:
                continue
            try:
                data = annot.get_file()
                target.embfile_add(
                    fname,
                    data,
                    filename=_ascii_filename(fname, len(added) + 1),
                    ufilename=fname,
                    desc=info.get("description") or "",
                )
                added.add(fname)
            except Exception:
                continue

    try:
        names = source.embfile_names()
    except Exception:
        return

    skip = placed_names or set()
    for name in names:
        repaired = _repair_attachment_name(name)
        if repaired in added or repaired in skip:
            continue
        try:
            info = source.embfile_info(name)
            fname = _repair_attachment_name(info.get("filename") or name)
            uname = _repair_attachment_name(info.get("ufilename") or fname)
            if fname in skip or uname in skip:
                continue
            target.embfile_add(
                repaired,
                source.embfile_get(name),
                filename=fname,
                ufilename=uname,
                desc=info.get("desc") or "",
            )
            added.add(repaired)
        except Exception:
            continue


# ========================================
# PDF 页眉页脚去除
# ========================================


def detect_edge_text_rects(
    doc: pymupdf.Document,
    *,
    edge_ratio: float = HEADER_FOOTER_EDGE_RATIO,
    min_pages: int = HEADER_FOOTER_MIN_PAGES,
    page_ratio: float = HEADER_FOOTER_PAGE_RATIO,
) -> dict[int, list[pymupdf.Rect]]:
    """找出每页边缘重复出现的文本区域（页眉、页脚、页码）。

    同一文本需在足够多的页面上重复；底部纯数字行按「页码」统一处理，
    即使每页数字不同也能识别。返回按 0 起始页码索引的区域列表。
    """

    if doc.page_count < 2:
        return {}
    grouped: dict[tuple[str, str], dict[int, pymupdf.Rect]] = {}
    for index in range(doc.page_count):
        page = doc[index]
        height = page.rect.height
        top, bottom = height * edge_ratio, height * (1 - edge_ratio)
        for block in page.get_text("dict")["blocks"]:
            if block.get("type") != 0:
                continue
            for line in block["lines"]:
                text = "".join(span["text"] for span in line["spans"]).strip()
                if not text:
                    continue
                rect = pymupdf.Rect(line["bbox"])
                if rect.y1 <= top:
                    band = "top"
                elif rect.y0 >= bottom:
                    band = "bottom"
                else:
                    continue
                key_text = (
                    "<page-number>"
                    if band == "bottom" and _PAGE_NUMBER_RE.fullmatch(text)
                    else re.sub(r"\s+", "", text)
                )
                pages = grouped.setdefault((band, key_text), {})
                previous = pages.get(index)
                pages[index] = rect if previous is None else (previous | rect)

    threshold = max(min(min_pages, doc.page_count), int(doc.page_count * page_ratio))
    result: dict[int, list[pymupdf.Rect]] = {}
    for page_map in grouped.values():
        if len(page_map) < threshold:
            continue
        for index, rect in page_map.items():
            result.setdefault(index, []).append(rect)
    return result


def strip_edge_text(
    doc: pymupdf.Document,
    rects_by_page: dict[int, list[pymupdf.Rect]],
) -> int:
    """按给定区域擦除页面边缘文本，返回实际处理的页数。"""

    touched = 0
    for index, rects in rects_by_page.items():
        if not (0 <= index < doc.page_count) or not rects:
            continue
        page = doc[index]
        for rect in rects:
            page.add_redact_annot(rect, fill=None)
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE)
        touched += 1
    return touched


def write_chapters(
    pdf: PdfDocument,
    chapters: list[Chapter],
    out_dir: Path,
    *,
    strip_headers_footers: bool = False,
) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    toc = pdf.doc.get_toc(simple=True)
    placed_names = _collect_annot_attachment_names(pdf.doc)
    edge_rects = detect_edge_text_rects(pdf.doc) if strip_headers_footers else {}
    used_names: set[str] = set()
    written: list[Path] = []

    for position, chapter in enumerate(chapters):
        stem = sanitize_filename(f"{position:02d}_{chapter.title}")
        filename = f"{stem}.pdf"
        counter = 2
        while filename.casefold() in used_names:
            filename = f"{stem}_{counter}.pdf"
            counter += 1
        used_names.add(filename.casefold())

        target = out_dir / filename
        chunk = pymupdf.open()
        try:
            chunk.insert_pdf(pdf.doc, from_page=chapter.start, to_page=chapter.end)
            if edge_rects:
                chapter_rects = {
                    offset: edge_rects.get(chapter.start + offset, [])
                    for offset in range(chapter.end - chapter.start + 1)
                }
                strip_edge_text(chunk, chapter_rects)
            _copy_embedded_files(pdf.doc, chunk, placed_names)
            chunk.set_metadata(chapter_metadata(pdf.doc.metadata, chapter.title))

            bookmarks = toc_slice(toc, chapter)
            if bookmarks:
                try:
                    chunk.set_toc(bookmarks)
                except Exception:
                    pass

            chunk.save(target, garbage=3, deflate=True)
        finally:
            chunk.close()

        written.append(target)
        print(f"[写出] {display_path(target)}  ({chapter.end - chapter.start + 1} 页)")

    return written


def write_json_report(
    path: Path,
    source: Path,
    page_count: int,
    method: str,
    chapters: list[Chapter],
    written: list[Path],
) -> None:
    """输出结构化结果，供批量脚本统计。"""

    payload = {
        "pdf": str(source),
        "page_count": page_count,
        "method": method,
        "chapter_count": len(chapters),
        "chapters": [
            {
                "index": position,
                "title": chapter.title,
                "start": chapter.start,
                "end": chapter.end,
                "source": chapter.source,
            }
            for position, chapter in enumerate(chapters)
        ],
        "written": [str(item) for item in written],
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )




# ========================================
# 对外接口
# ========================================


@dataclass
class SplitResult:
    """一次拆分的结果，供调用方统计。"""

    source: Path
    output_dir: Path
    page_count: int
    method: str
    chapters: list[Chapter]
    written: list[Path]
    document_format: str = "pdf"

    @property
    def chapter_count(self) -> int:
        return len(self.chapters)

    @property
    def success(self) -> bool:
        return bool(self.written)


def split_pdf(
    source: Path,
    out_dir: Path,
    *,
    level: int = DEFAULT_LEVEL,
    pages_per_file: int = DEFAULT_PAGES_PER_FILE,
    password: str | None = None,
    require_chapters: bool = False,
    dry_run: bool = False,
    json_path: Path | None = None,
    display_source: Path | None = None,
    strip_headers_footers: bool | None = None,
) -> SplitResult:
    """拆分单个 PDF；display_source 用于 Word 场景展示原始文件。"""

    label = display_source or source
    pdf = PdfDocument(source, password)

    print(f"项目根目录：{PROJECT_ROOT}")
    print(f"输入文件：{label}（共 {pdf.page_count} 页）")
    print(f"输出目录：{out_dir}")

    chapters, method = detect_chapters(
        pdf, level, pages_per_file, fallback=not require_chapters
    )
    chapters = finalize_chapters(chapters, pdf.page_count) if chapters else []

    if not chapters:
        print("[结果] 未识别到章节，未做拆分")
        if json_path:
            write_json_report(json_path, label, pdf.page_count, "none", [], [])
        return SplitResult(label, out_dir, pdf.page_count, "none", [], [], "pdf")

    # 仅在没有书签、依赖文本识别时才提示扫描页，避免无谓的全文档解析
    if method != "bookmark":
        blank_pages = pdf.blank_text_pages()
        if blank_pages:
            preview = ", ".join(str(index + 1) for index in blank_pages[:10])
            more = " 等" if len(blank_pages) > 10 else ""
            print(f"[提示] 共 {len(blank_pages)} 页缺少文本层（P{preview}{more}），可能为扫描页")

    print(f"识别方式：{method}")
    print_chapters(chapters)

    written: list[Path] = []
    if dry_run:
        print("[dry-run] 未写出文件")
    else:
        strip_hf = (
            bool(cfg("split", "strip_headers_footers", False))
            if strip_headers_footers is None
            else strip_headers_footers
        )
        written = write_chapters(pdf, chapters, out_dir, strip_headers_footers=strip_hf)
        print(f"完成：共写出 {len(written)} 个 PDF")

    if json_path:
        write_json_report(json_path, label, pdf.page_count, method, chapters, written)

    return SplitResult(label, out_dir, pdf.page_count, method, chapters, written, "pdf")

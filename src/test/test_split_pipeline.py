#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
拆分单元测试流水线：按分类结果中的「需拆分」分组调用拆分接口。

读取 output/classified/classification_results.xlsx 的所有工作表，取「分类结果」
为「需拆分」的行（含合并单元格展开），逐份调用 split_file.split_document，
拆分结果写入 output/split/<分支>/<文件名>/ 下，并按产品类型分 sheet 汇总生成
测试报告。
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote

SCRIPT_DIR = Path(__file__).resolve().parent


def _project_root(start: Path) -> Path:
    """从测试脚本所在目录向上找含 pyproject.toml 的项目根目录。"""

    for candidate in (start, *start.parents):
        if (candidate / "pyproject.toml").is_file():
            return candidate
    return start.parents[1]


# 本脚本已移到 src/test/，拆分接口位于 src/core/split/；同时兼容旧位置
PROJECT_ROOT_GUESS = _project_root(SCRIPT_DIR)
SPLIT_DIR = PROJECT_ROOT_GUESS / "src" / "core" / "split"
if not SPLIT_DIR.is_dir():
    SPLIT_DIR = SCRIPT_DIR
for path in (SPLIT_DIR, PROJECT_ROOT_GUESS):
    if path.is_dir() and str(path) not in sys.path:
        sys.path.insert(0, str(path))

from split_file import (  # noqa: E402
    DEFAULT_LEVEL,
    DEFAULT_PAGES_PER_FILE,
    PROJECT_ROOT,
    SplitResult,
    display_path,
    resolve_input,
    resolve_output,
    sanitize_filename,
    split_document,
)
from compare_split import compare_document  # noqa: E402

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import cfg, config_file  # noqa: E402

# 分类结果表默认位置（classify.output_dir）
DEFAULT_EXCEL = str(
    Path(cfg("classify", "output_dir", "output/classified")) / "classification_results.xlsx"
)
DEFAULT_OUTPUT = "output/split"
NEED_SPLIT = "需拆分"


@dataclass
class SplitJob:
    """分类结果表中的一条待拆分记录。"""

    sheet: str
    row: int
    source: Path
    output_dir: Path
    result: SplitResult | None = None
    error: str = ""
    comparison: dict | None = None
    compare_error: str = ""

    @property
    def ok(self) -> bool:
        return self.error == "" and self.result is not None

    @property
    def compare_ok(self) -> bool:
        return bool(self.comparison and self.comparison.get("passed"))


_SKIP_DIRS = {".git", ".venv", ".codebuddy", "__pycache__", "output"}
_SOURCE_SUFFIXES = {".pdf", ".doc", ".docm", ".docx"}
_SOURCE_FILES: dict[str, list[Path]] | None = None


def _clean_source_text(value: object) -> str:
    """还原 Excel 单元格/超链接里的 URL 编码、Unicode 转义和不换行空格。"""

    text = unquote(unquote(str(value)))
    text = text.replace("\xa0", " ").replace("\u3000", " ").replace("\\", "/")

    def replace_unicode(match: re.Match[str]) -> str:
        try:
            return chr(int(match.group(1), 16))
        except ValueError:
            return match.group(0)

    return re.sub(r"#U([0-9a-fA-F]{4,6})", replace_unicode, text)


def _source_key(value: object) -> str:
    return _clean_source_text(value).casefold()


def _find_exact_source(values: list[object], excel_path: Path) -> Path | None:
    """按单元格文本和超链接目标查找真实文件。"""

    seen: set[str] = set()
    for raw in values:
        for decoded in (str(raw), unquote(str(raw)), _clean_source_text(raw)):
            path = Path(decoded).expanduser()
            bases = (Path("/"),) if path.is_absolute() else (
                excel_path.parent,
                PROJECT_ROOT,
                Path.cwd(),
            )
            for base in bases:
                candidate = path if path.is_absolute() else base / path
                key = str(candidate)
                if key in seen:
                    continue
                seen.add(key)
                if candidate.is_file():
                    return candidate
    return None


def _source_file_index() -> dict[str, list[Path]]:
    """建立源文档文件名索引，用于容忍分类表中的目录层级偏差。"""

    global _SOURCE_FILES
    if _SOURCE_FILES is None:
        index: dict[str, list[Path]] = {}
        for path in PROJECT_ROOT.rglob("*"):
            if not path.is_file() or path.suffix.lower() not in _SOURCE_SUFFIXES:
                continue
            relative = path.relative_to(PROJECT_ROOT)
            if any(part in _SKIP_DIRS for part in relative.parts):
                continue
            index.setdefault(_source_key(path.name), []).append(path)
        _SOURCE_FILES = index
    return _SOURCE_FILES


def _source_match_score(wanted: list[str], candidate: Path) -> int:
    """按目录组件重合度和尾部路径一致程度给同名候选文件打分。"""

    parts = [_source_key(part) for part in candidate.parts]
    score = 0
    for depth, part in enumerate(wanted[:-1]):
        if part not in {"", ".", ".."} and part in parts:
            score += (depth + 1) * 10

    for left, right in zip(reversed(wanted), reversed(parts)):
        if left != right:
            break
        score += 1
    return score


def _match_source_by_name(values: list[object]) -> Path | None:
    """同名文件有多个时，取目录层级与表格记录最接近的一个。"""

    index = _source_file_index()
    best: Path | None = None
    best_score = -1
    for raw in values:
        cleaned = _clean_source_text(raw)
        matches = index.get(_source_key(Path(cleaned).name), [])
        if not matches:
            continue
        wanted = [_source_key(part) for part in Path(cleaned).parts]
        for candidate in matches:
            score = _source_match_score(wanted, candidate)
            if score > best_score:
                best, best_score = candidate, score
    return best


def _source_path(cell, excel_path: Path) -> Path | None:
    """取「原文件」列：单元格文本和超链接目标都作为候选路径。"""

    values: list[object] = []
    if cell.value:
        values.append(cell.value)
    if cell.hyperlink and cell.hyperlink.target:
        values.append(cell.hyperlink.target)
    if not values:
        return None

    exact = _find_exact_source(values, excel_path)
    return exact or _match_source_by_name(values)


def read_need_split(excel_path: Path) -> list[tuple[str, int, Path]]:
    """读取所有「需拆分」文件；分类结果列被合并时按合并区域展开。"""

    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise SystemExit("需要 openpyxl 才能读取分类结果表：pip install openpyxl") from exc

    workbook = load_workbook(excel_path, data_only=True)
    jobs: list[tuple[str, int, Path]] = []

    for sheet in workbook.worksheets:
        headers = {
            str(cell.value).strip(): cell.column
            for cell in sheet[1]
            if cell.value is not None
        }
        category_col = headers.get("分类结果")
        source_col = headers.get("原文件")
        if not category_col or not source_col:
            continue
        stage_col = headers.get("阶段")

        # 分类结果/阶段列同值单元格被合并：只有左上角有值，需扩展到整个区域
        merged_values: dict[tuple[int, int], object] = {}
        for area in sheet.merged_cells.ranges:
            value = sheet.cell(area.min_row, area.min_col).value
            for row_idx in range(area.min_row, area.max_row + 1):
                for col_idx in range(area.min_col, area.max_col + 1):
                    merged_values[(row_idx, col_idx)] = value

        def value_at(row_idx: int, col_idx: int) -> object:
            value = sheet.cell(row_idx, col_idx).value
            return value if value is not None else merged_values.get((row_idx, col_idx))

        for row in range(2, sheet.max_row + 1):
            if stage_col:
                stage = str(value_at(row, stage_col) or "").strip()
                if stage and stage != "初次分类":
                    continue
            category = value_at(row, category_col)
            if str(category).strip() != NEED_SPLIT:
                continue
            source = _source_path(sheet.cell(row, source_col), excel_path)
            if source is None:
                print(f"[警告] {sheet.title}!R{row} 的原文件不存在，已跳过")
                continue
            jobs.append((sheet.title, row, source))

    return jobs


def job_output_dir(base: Path, sheet: str, row: int, source: Path, used: set[str]) -> Path:
    """按 <sheet>/<文件名> 生成输出目录；同名文件才追加行号区分。"""

    sheet_name = sanitize_filename(sheet, 20)
    stem = sanitize_filename(source.stem, 80)
    candidate = stem
    index = 2
    while f"{sheet_name}/{candidate}".casefold() in used:
        candidate = f"{stem}_R{row:02d}" if index == 2 else f"{stem}_R{row:02d}_{index}"
        index += 1
    used.add(f"{sheet_name}/{candidate}".casefold())
    return base / sheet_name / candidate


def _style_sheet(sheet, widths: dict[str, int]) -> None:
    from openpyxl.styles import Font

    for cell in sheet[1]:
        cell.font = Font(bold=True)
    sheet.freeze_panes = "A2"
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width


REPORT_HEADERS = [
    "序号", "分支", "Excel行", "原文件", "输出目录", "拆分文件", "原页码范围",
    "页数", "识别方式", "拆分方法", "像素", "文本", "文件结果", "覆盖页数", "缺失页",
    "跳过页", "疑似缺失页", "文档结果", "拆分状态", "备注",
]


def _pages_text(pages) -> str | None:
    values = list(pages or [])
    return ", ".join(f"P{page}" for page in values) or None


def _report_rows(jobs: list[SplitJob]) -> list[dict]:
    """把拆分和比较结果展平成单 sheet 需要的行。"""

    rows: list[dict] = []
    for job in jobs:
        result = job.result
        summary = job.comparison or {}
        compare_files = summary.get("files") or []
        written = result.written if result else []

        if compare_files:
            entries = [
                (
                    Path(item.get("path") or (job.output_dir / str(item.get("name")))),
                    item,
                )
                for item in compare_files
            ]
        elif written:
            entries = [(Path(path), {}) for path in written]
        else:
            entries = [(None, {})]

        skipped = getattr(result, "skipped_pages", None) or summary.get("skipped_pages") or []
        doc_result = (
            "未比对"
            if job.comparison is None
            else ("通过" if job.compare_ok else "未通过")
        )
        suspected = _pages_text(summary.get("suspected_missing_pages"))

        for split_path, item in entries:
            bad = item.get("bad_pages") or []
            detail = "；".join(
                f"第{page.get('file_page')}页：{page.get('reason')}" for page in bad
            ) or None
            notes = [note for note in (job.error, job.compare_error, detail) if note]

            start_page = item.get("start_page")
            end_page = item.get("end_page")
            page_range = (
                f"P{start_page}-P{end_page}"
                if start_page and end_page
                else (f"P{start_page}" if start_page else None)
            )
            page_count = item.get("page_count")
            if page_count is None and split_path is not None and result is not None:
                position = next(
                    (
                        index
                        for index, path in enumerate(written)
                        if Path(path).resolve() == split_path.resolve()
                    ),
                    -1,
                )
                if 0 <= position < len(result.chapters):
                    chapter = result.chapters[position]
                    page_range = f"P{chapter.start + 1}-P{chapter.end + 1}"
                    page_count = chapter.end - chapter.start + 1

            rows.append(
                {
                    "source": job.source,
                    "output_dir": job.output_dir,
                    "sheet": job.sheet,
                    "row": job.row,
                    "split_path": split_path,
                    "page_range": page_range,
                    "page_count": page_count,
                    "page_total": result.page_count if result else None,
                    "method": result.method if result else None,
                    "split_method": (
                        "llm"
                        if result is not None and result.method == "llm"
                        else "code"
                    ),
                    "pixel_ok": item.get("pixel_ok") if item else None,
                    "text_ok": item.get("text_ok") if item else None,
                    "file_passed": item.get("passed") if item else None,
                    "covered_pages": summary.get("covered_pages"),
                    "missing_pages": summary.get("missing_pages"),
                    "skipped_pages": _pages_text(skipped),
                    "suspected": suspected,
                    "doc_result": doc_result,
                    "status": "成功" if job.ok else "失败",
                    "notes": "；".join(notes) or None,
                }
            )
    return rows


REPORT_WIDTHS = {
    "A": 8, "B": 10, "C": 10, "D": 60, "E": 60, "F": 55, "G": 16,
    "H": 10, "I": 16, "J": 12, "K": 10, "L": 10, "M": 12, "N": 12,
    "O": 10, "P": 20, "Q": 20, "R": 12, "S": 12, "T": 50,
}


def _report_sheet_title(product: str, used: set[str]) -> str:
    """把产品类型转成合法且唯一的 Excel sheet 名。"""

    base = re.sub(r"[\[\]]", "_", sanitize_filename(product, 28))
    title = base
    index = 2
    while title.casefold() in used:
        suffix = f"_{index}"
        title = f"{base[:31 - len(suffix)]}{suffix}"
        index += 1
    used.add(title.casefold())
    return title


def _group_starts(values: list) -> set[int]:
    """返回连续相同值分组的首个元素下标；超链接只挂在合并区左上角。"""

    starts: set[int] = set()
    previous: object = object()
    for index, value in enumerate(values):
        if value != previous:
            starts.add(index)
            previous = value
    return starts


def _merge_equal_cells(sheet, column: int, values: list) -> None:
    """把同一列中连续相同的单元格竖向合并。"""

    start = 0
    for index in range(1, len(values) + 1):
        if index < len(values) and values[index] == values[start]:
            continue
        if index - start >= 2 and values[start]:
            sheet.merge_cells(
                start_row=start + 2,
                start_column=column,
                end_row=index + 1,
                end_column=column,
            )
        start = index


def _fill_report_sheet(sheet, rows: list[dict], path: Path) -> None:
    """填充单个产品 sheet：只写该产品的行，并合并 D/E 列相同单元格。"""

    from src.utils.dedup_file_stats import add_hyperlink

    sheet.append(REPORT_HEADERS)
    display_sources = [display_path(row["source"]) for row in rows]
    display_dirs = [display_path(row["output_dir"]) for row in rows]
    source_starts = _group_starts(display_sources)
    dir_starts = _group_starts(display_dirs)

    for index, row in enumerate(rows):
        sheet.append(
            [
                index + 1,
                row["sheet"],
                row["row"],
                display_sources[index],
                display_dirs[index],
                display_path(row["split_path"]) if row["split_path"] else None,
                row["page_range"],
                row["page_count"],
                row["method"],
                row["split_method"],
                "一致" if row["pixel_ok"] else ("有差异" if row["pixel_ok"] is False else None),
                "一致" if row["text_ok"] else ("有差异" if row["text_ok"] is False else None),
                "通过" if row["file_passed"] else ("未通过" if row["file_passed"] is False else None),
                row["covered_pages"],
                row["missing_pages"],
                row["skipped_pages"],
                row["suspected"],
                row["doc_result"],
                row["status"],
                row["notes"],
            ]
        )
        current = sheet.max_row
        if index in source_starts:
            add_hyperlink(
                sheet.cell(current, 4), row["source"], display_sources[index], path.parent
            )
        if index in dir_starts:
            add_hyperlink(
                sheet.cell(current, 5), row["output_dir"], display_dirs[index], path.parent
            )
        if row["split_path"] is not None:
            add_hyperlink(
                sheet.cell(current, 6),
                row["split_path"],
                row["split_path"].name,
                path.parent,
            )

    _merge_equal_cells(sheet, 4, display_sources)
    _merge_equal_cells(sheet, 5, display_dirs)
    _style_sheet(sheet, REPORT_WIDTHS)


def write_report(path: Path, jobs: list[SplitJob]) -> None:
    """写出按产品类型分 sheet 的报告：每个 sheet 只填充该产品的拆分结果。

    同一产品内 D 列（原文件）和 E 列（输出目录）连续相同的单元格会竖向合并，
    超链接保留在合并区左上角。
    """

    rows = _report_rows(jobs)
    try:
        from openpyxl import Workbook
    except ImportError:
        lines = ["\t".join(REPORT_HEADERS)]
        for index, row in enumerate(rows, start=1):
            lines.append(
                "\t".join(
                    str(value or "")
                    for value in (
                        index,
                        row["sheet"],
                        row["row"],
                        row["source"],
                        row["output_dir"],
                        row["split_path"] or "",
                        row["page_range"] or "",
                        row["page_count"] or "",
                        row["method"] or "",
                        row["split_method"] or "",
                        row["pixel_ok"] if row["pixel_ok"] is not None else "",
                        row["text_ok"] if row["text_ok"] is not None else "",
                        row["file_passed"] if row["file_passed"] is not None else "",
                        row["covered_pages"] or "",
                        row["missing_pages"] or "",
                        row["skipped_pages"] or "",
                        row["suspected"] or "",
                        row["doc_result"],
                        row["status"],
                        row["notes"] or "",
                    )
                )
            )
        fallback = path.with_name(f"{path.stem}_拆分测试记录.txt")
        fallback.write_text("\n".join(lines) + "\n", encoding="utf-8")
        print("[提示] 未安装 openpyxl，报告已写为文本文件")
        return

    grouped: dict[str, list[dict]] = {}
    for row in rows:
        grouped.setdefault(row["sheet"], []).append(row)

    workbook = Workbook()
    used_titles: set[str] = set()
    for position, (product, product_rows) in enumerate(grouped.items()):
        if position == 0:
            sheet = workbook.active
            sheet.title = _report_sheet_title(product, used_titles)
        else:
            sheet = workbook.create_sheet(_report_sheet_title(product, used_titles))
        _fill_report_sheet(sheet, product_rows, path)

    if not grouped:
        sheet = workbook.active
        sheet.title = "拆分报告"
        sheet.append(REPORT_HEADERS)
        _style_sheet(sheet, REPORT_WIDTHS)

    workbook.properties.title = "拆分测试报告"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="按分类结果中的「需拆分」文件逐份调用拆分接口（单元测试流水线）",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "--excel",
        default=DEFAULT_EXCEL,
        help="分类结果 Excel，相对路径以项目根目录为基准",
    )
    parser.add_argument(
        "-o",
        "--output",
        default=DEFAULT_OUTPUT,
        help="拆分结果根目录，相对路径以项目根目录为基准",
    )
    parser.add_argument("--level", type=int, default=DEFAULT_LEVEL, help="章节层级")
    parser.add_argument(
        "--pages-per-file",
        type=int,
        default=DEFAULT_PAGES_PER_FILE,
        help="兼容旧参数；拆分逻辑优先使用真实章节",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=0,
        help="只处理前 N 份文件（0 表示全部，便于单元测试）",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="只打印章节划分结果，不写出 PDF",
    )
    parser.add_argument("--no-llm", action="store_true", help="无章节时禁用大模型兜底")
    parser.add_argument(
        "--llm-config",
        default=str(config_file()),
        help="非敏感参数的配置文件（连接参数请写在 .env），默认 src/config/config.yaml",
    )
    parser.add_argument("--llm-base-url", default=None, help="覆盖大模型接口地址")
    parser.add_argument("--llm-api-key", default=None, help="覆盖大模型密钥")
    parser.add_argument("--llm-model", default=None, help="覆盖大模型名称")
    parser.add_argument(
        "--word-engine",
        default=cfg("split", "word_engine", "python"),
        choices=("python", "libreoffice", "auto", "story"),
        help="Word→PDF 引擎：python 为纯 Python 内置渲染（默认），libreoffice 为原生转换",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    excel_path = resolve_input(args.excel)
    if not excel_path.is_file():
        raise SystemExit(f"分类结果文件不存在：{excel_path}")

    targets = read_need_split(excel_path)
    if args.limit > 0:
        targets = targets[: args.limit]

    print(f"项目根目录：{PROJECT_ROOT}")
    print(f"分类结果：{excel_path}")
    print(f"输出目录：{resolve_output(args.output)}")
    print(f"待拆分文件：{len(targets)} 个")
    if not targets:
        print("[结果] 分类结果中没有「需拆分」文件")
        return

    base = resolve_output(args.output)
    base.mkdir(parents=True, exist_ok=True)
    used: set[str] = set()
    jobs: list[SplitJob] = []

    for position, (sheet, row, source) in enumerate(targets, start=1):
        out_dir = job_output_dir(base, sheet, row, source, used)
        job = SplitJob(sheet=sheet, row=row, source=source, output_dir=out_dir)
        print()
        print(f"[{position}/{len(targets)}] {sheet}!R{row} {display_path(source)}")
        try:
            job.result = split_document(
                source,
                out_dir,
                level=args.level,
                pages_per_file=args.pages_per_file,
                dry_run=args.dry_run,
                json_path=out_dir / "split_result.json",
                use_llm=not args.no_llm,
                llm_config=args.llm_config,
                llm_base_url=args.llm_base_url,
                llm_api_key=args.llm_api_key,
                llm_model=args.llm_model,
                word_engine=args.word_engine,
            )
            if not job.result.written and not args.dry_run:
                job.error = "未写出任何章节 PDF"
        except SystemExit as exc:
            job.error = str(exc)
        except Exception as exc:  # 单份失败不影响其他文件
            job.error = f"拆分异常：{exc}"
        if job.error:
            print(f"  [失败] {job.error}")
        elif not args.dry_run:
            print(f"  拆分完成，开始比对原文档与拆分结果")
            try:
                page_ranges = [
                    (chapter.start, chapter.end) for chapter in job.result.chapters
                ]
                job.comparison = compare_document(
                    source,
                    out_dir,
                    page_ranges=page_ranges,
                    word_engine=args.word_engine,
                )
            except SystemExit as exc:
                job.compare_error = str(exc)
            except Exception as exc:
                job.compare_error = f"比对异常：{exc}"
            if not job.compare_ok:
                print(f"  [比对失败] {job.compare_error or '结果不一致'}")
        jobs.append(job)

    report = base / "report.xlsx"
    write_report(report, jobs)

    failed = [job for job in jobs if not job.ok]
    compared = [job for job in jobs if job.comparison is not None]
    compare_failed = [job for job in compared if not job.compare_ok]
    print()
    print("=" * 72)
    print(
        f"拆分测试：共 {len(jobs)} 份，拆分成功 {len(jobs) - len(failed)} 份，"
        f"拆分失败 {len(failed)} 份"
    )
    print(
        f"比对结果：已比对 {len(compared)} 份，通过 {len(compared) - len(compare_failed)} 份，"
        f"未通过 {len(compare_failed)} 份"
    )
    print(f"报告：{display_path(report)}")
    if failed or compare_failed:
        sys.exit(1)


if __name__ == "__main__":
    main()

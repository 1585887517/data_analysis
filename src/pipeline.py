#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
数据流水线：分类 → 拆分「需拆分」文档 → 对拆分结果再分类 → 提取。

前三个阶段分别复用现有调试脚本（子进程调用，单阶段失败不影响其他阶段）：
1. src/test/test_classify_pipeline.py：对源目录做第一次分类，输出 classification_results.xlsx；
2. src/test/test_split_pipeline.py：读取第一次分类表中「需拆分」的文件逐份拆分；
3. src/test/test_classify_pipeline.py：对拆分产物再分类，剔除初次分类中的「需拆分」行，
   把拆分小文档按类别归并到同一份 classification_results.xlsx，并附统计 sheet；
4. 阶段 4「提取转 markdown」仍是 TODO（pending，不计入失败）。

配置：模型连接参数读 .env / 环境变量，非敏感参数读 src/config/config.yaml；
取值优先级：命令行参数 > 环境变量 / .env > config.yaml > 代码内置默认。
"""

from __future__ import annotations

import argparse
import subprocess
import sys
import time
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote, urlparse
from urllib.request import url2pathname

SCRIPT_DIR = Path(__file__).resolve().parent


def detect_project_root(script_dir: Path) -> Path:
    """向上查找含 pyproject.toml 的目录作为项目根目录。"""

    for candidate in [script_dir, *script_dir.parents]:
        if (candidate / "pyproject.toml").is_file():
            return candidate
    return script_dir.parent


PROJECT_ROOT = detect_project_root(SCRIPT_DIR)

# 统一配置模块：src/config/config.yaml（各脚本共用）
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import cfg, config_file  # noqa: E402

# 各阶段调用的脚本（与现有调试入口保持一致）
CLASSIFY_SCRIPT = SCRIPT_DIR / "test" / "test_classify_pipeline.py"
SPLIT_SCRIPT = SCRIPT_DIR / "test" / "test_split_pipeline.py"

CLASSIFY_REPORT_NAME = "classification_results.xlsx"
STAGE_COLUMN = "阶段"
INITIAL_STAGE = "初次分类"
SPLIT_STAGE = "拆分后分类"
NEED_SPLIT = "需拆分"
STATS_SHEET = "统计"

# 流水线默认输入（pipeline.input，缺省回退 classify.input）
DEFAULT_INPUT = cfg("pipeline", "input") or cfg("classify", "input", "2026-11-23")

# 流水线输出根目录（分类/拆分/提取结果都写在其下）
DEFAULT_OUTPUT_DIR = cfg("pipeline", "output_dir", "output/pipeline")

# 阶段 1 分类时是否启用大模型兜底
DEFAULT_USE_LLM = bool(cfg("pipeline", "llm", True))

# 拆分参数沿用 split 段配置
DEFAULT_LEVEL = int(cfg("split", "level", 1) or 1)
DEFAULT_PAGES_PER_FILE = int(cfg("split", "pages_per_file", 20) or 20)
DEFAULT_JOBS = int(cfg("common", "jobs", 16) or 16)
DEFAULT_WORD_ENGINE = cfg("split", "word_engine", "python") or "python"

# 各阶段开关（pipeline.stage_*），--skip 可再跳过单个阶段
STAGE_FLAGS = {
    "classify": bool(cfg("pipeline", "stage_classify", True)),
    "split": bool(cfg("pipeline", "stage_split", True)),
    "reclassify": bool(cfg("pipeline", "stage_reclassify", True)),
    "extract": bool(cfg("pipeline", "stage_extract", True)),
}


@dataclass
class StageResult:
    """单个阶段的执行结果。"""

    name: str
    ok: bool
    note: str = ""
    duration: float = 0.0
    # 阶段尚未实现（伪代码 TODO）时置 True：不把整条流水线记为失败
    pending: bool = False


@dataclass
class PipelineContext:
    """整条流水线的运行参数。"""

    input_dir: Path
    output_dir: Path
    use_llm: bool
    dry_run: bool
    level: int = DEFAULT_LEVEL
    pages_per_file: int = DEFAULT_PAGES_PER_FILE
    jobs: int = DEFAULT_JOBS
    word_engine: str = DEFAULT_WORD_ENGINE


# ---------------------------------------------------------------------------
# 通用工具
# ---------------------------------------------------------------------------


def resolve_path(value: str) -> Path:
    """相对路径按项目根目录解析。"""

    path = Path(value).expanduser()
    return path if path.is_absolute() else PROJECT_ROOT / path


def run_script(script: Path, args: list[str]) -> tuple[int, str]:
    """调用项目内脚本，返回退出码与合并后的输出。"""

    completed = subprocess.run(
        [sys.executable, str(script), *args],
        capture_output=True,
        text=True,
        errors="replace",
    )
    return completed.returncode, (completed.stdout or "") + (completed.stderr or "")


def display_path(path: Path) -> str:
    """项目内路径显示为相对路径。"""

    try:
        return str(path.relative_to(PROJECT_ROOT))
    except ValueError:
        return str(path)


def llm_args(ctx: PipelineContext) -> list[str]:
    """两个调试脚本共用的大模型参数。"""

    args = ["--llm-config", str(config_file())]
    if not ctx.use_llm:
        args.append("--no-llm")
    return args


def stage_note(code: int, log: str, report: Path | None = None) -> str:
    """优先展示报告路径；失败时附上脚本输出的末尾便于排查。"""

    if code == 0 and report is not None and report.exists():
        return f"报告：{display_path(report)}"
    tail = log.strip().splitlines()
    return tail[-1] if tail else "脚本未输出信息"


# ---------------------------------------------------------------------------
# 分类结果整合（剔除「需拆分」，按类别归并拆分小文档并给出统计）
# ---------------------------------------------------------------------------

REPORT_HEADERS = [
    "序号", "产品", "文件名", "分类结果", "判定方式", "命中关键字", "置信度", "说明",
    "文档总结", "分组依据", "原文件",
]


@dataclass
class ReportRow:
    """分类结果表中的一行记录。"""

    values: list[object]  # 与 REPORT_HEADERS 一一对应
    stage: str
    source: Path | None
    source_text: str


@dataclass
class MergeStats:
    """整合前后的文档数量统计（按分支明细）。"""

    original_total: int = 0
    need_split: int = 0
    split_docs: int = 0
    by_branch: dict[str, dict[str, int]] = field(default_factory=dict)

    @property
    def kept_original(self) -> int:
        return self.original_total - self.need_split

    @property
    def final_total(self) -> int:
        return self.kept_original + self.split_docs

    def branch_entry(self, name: str) -> dict[str, int]:
        return self.by_branch.setdefault(
            name, {"original": 0, "need_split": 0, "split_docs": 0}
        )

    def summary_text(self) -> str:
        return (
            f"原文件 {self.original_total} 份，需拆分 {self.need_split} 份，"
            f"保留原文档 {self.kept_original} 份 + 拆分小文档 {self.split_docs} 份 "
            f"= 最终 {self.final_total} 份"
        )


def merge_same_cells(sheet, column: int, start_row: int, end_row: int) -> None:
    """把同一列中相邻且值相同的连续行合并为一个单元格。"""

    from openpyxl.styles import Alignment

    if end_row <= start_row:
        return
    group_start = start_row
    previous = sheet.cell(row=start_row, column=column).value
    for row in range(start_row + 1, end_row + 1):
        value = sheet.cell(row=row, column=column).value
        if value != previous:
            if row - group_start > 1:
                sheet.merge_cells(
                    start_row=group_start, start_column=column, end_row=row - 1, end_column=column
                )
            group_start = row
            previous = value
    if end_row > group_start:
        sheet.merge_cells(
            start_row=group_start, start_column=column, end_row=end_row, end_column=column
        )
    for row in range(start_row, end_row + 1):
        sheet.cell(row=row, column=column).alignment = Alignment(vertical="center")


def _resolve_link(raw: object, excel_path: Path) -> Path | None:
    """把单元格文本或超链接目标还原为真实文件路径。"""

    text = str(raw or "").strip()
    if not text:
        return None
    if text.startswith("file:"):
        decoded = url2pathname(urlparse(text).path)
    else:
        decoded = unquote(unquote(text))
    path = Path(decoded).expanduser()
    bases = (Path("/"),) if path.is_absolute() else (excel_path.parent, PROJECT_ROOT)
    for base in bases:
        candidate = path if path.is_absolute() else base / path
        if candidate.is_file():
            return candidate.resolve()
    return None


def _read_classification_report(
    report: Path, default_stage: str, drop_need_split: bool = False
) -> tuple[dict[str, list[ReportRow]], dict[str, dict[str, int]]]:
    """读取一份分类结果 Excel，展开合并单元格并给每行补上「阶段」。

    返回 (各 sheet 的行, 各 sheet 的 {total, need_split} 计数)；计数在剔除前统计。
    """

    from openpyxl import load_workbook

    workbook = load_workbook(report)
    data: dict[str, list[ReportRow]] = {}
    counts: dict[str, dict[str, int]] = {}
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

        merged: dict[tuple[int, int], object] = {}
        for area in sheet.merged_cells.ranges:
            value = sheet.cell(area.min_row, area.min_col).value
            for row_idx in range(area.min_row, area.max_row + 1):
                for col_idx in range(area.min_col, area.max_col + 1):
                    merged[(row_idx, col_idx)] = value

        def value_at(row_idx: int, col_idx: int) -> object:
            value = sheet.cell(row_idx, col_idx).value
            return value if value is not None else merged.get((row_idx, col_idx))

        stage_col = headers.get(STAGE_COLUMN)
        rows = data.setdefault(sheet.title, [])
        sheet_counts = counts.setdefault(sheet.title, {"total": 0, "need_split": 0})
        for row_idx in range(2, sheet.max_row + 1):
            if str(value_at(row_idx, 1) or "").strip() == "合计":
                continue
            values = [value_at(row_idx, col) for col in range(1, len(REPORT_HEADERS) + 1)]
            if not any(values):
                continue
            stage_value = value_at(row_idx, stage_col) if stage_col else None
            stage = str(stage_value).strip() if stage_value else default_stage
            # 已整合的报告中可能残留旧一轮的拆分后分类行，避免重复归并
            if default_stage == INITIAL_STAGE and stage == SPLIT_STAGE:
                continue
            sheet_counts["total"] += 1
            category = str(values[category_col - 1] or "").strip()
            is_need_split = category == NEED_SPLIT
            if is_need_split:
                sheet_counts["need_split"] += 1
            if drop_need_split and is_need_split:
                continue
            source_cell = sheet.cell(row_idx, source_col)
            source_text = str(values[source_col - 1] or "")
            source = _resolve_link(
                source_cell.hyperlink.target if source_cell.hyperlink else None, report
            ) or _resolve_link(source_text, report)
            rows.append(ReportRow(values=values, stage=stage, source=source, source_text=source_text))
    return data, counts


def _read_previous_stats(report: Path) -> tuple[int, int, dict[str, dict[str, int]]] | None:
    """从已有「统计」sheet 读取原始口径（用于 --skip classify 重跑时保留统计）。"""

    from openpyxl import load_workbook

    if not report.is_file():
        return None
    workbook = load_workbook(report, read_only=True)
    if STATS_SHEET not in workbook.sheetnames:
        return None
    overall: dict[str, int] = {}
    branches: dict[str, dict[str, int]] = {}
    in_branch_table = False
    sheet = workbook[STATS_SHEET]
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        key = str(row[0]).strip()
        if key == "分支":
            in_branch_table = True
            continue
        if key in ("原文件总数", "其中：需拆分") and isinstance(row[1], int):
            overall[key] = row[1]
        elif in_branch_table and key != "合计" and isinstance(row[1], int) and isinstance(row[2], int):
            branches[key] = {"original": row[1], "need_split": row[2]}
    if "原文件总数" in overall and "其中：需拆分" in overall:
        return overall["原文件总数"], overall["其中：需拆分"], branches
    return None


def _write_stats_sheet(workbook, stats: MergeStats) -> None:
    """写出统计 sheet：总体口径 + 各分支明细。"""

    from openpyxl.styles import Font

    sheet = workbook.create_sheet(STATS_SHEET)
    sheet.append(["统计项", "数量", "说明"])
    sheet.append(["原文件总数", stats.original_total, "初次分类纳入的原始文件总数（已按 MD5 去重）"])
    sheet.append(["其中：需拆分", stats.need_split, "初次分类判定为「需拆分」的原文件数，已从最终清单中剔除"])
    sheet.append(["保留原文档", stats.kept_original, "原文件总数 − 需拆分，即无需拆分的原文档"])
    sheet.append(["拆分小文档", stats.split_docs, "拆分后再分类得到的小文档数，已按类别归并"])
    sheet.append(["最终文档总数", stats.final_total, "保留原文档 + 拆分小文档"])
    sheet.append([])
    branch_header = ["分支", "原文件", "需拆分", "保留原文档", "拆分小文档", "最终文档"]
    sheet.append(branch_header)
    for cell in sheet[sheet.max_row]:
        cell.font = Font(bold=True)
    for name, entry in stats.by_branch.items():
        kept = entry["original"] - entry["need_split"]
        sheet.append([
            name, entry["original"], entry["need_split"], kept,
            entry["split_docs"], kept + entry["split_docs"],
        ])
    sheet.append([
        "合计", stats.original_total, stats.need_split, stats.kept_original,
        stats.split_docs, stats.final_total,
    ])
    for cell in sheet[sheet.max_row]:
        cell.font = Font(bold=True)
    sheet.column_dimensions["A"].width = 20
    sheet.column_dimensions["B"].width = 14
    sheet.column_dimensions["C"].width = 72
    for letter in "DEF":
        sheet.column_dimensions[letter].width = 16
    sheet.freeze_panes = "A2"


def combine_classification_reports(target: Path, sources: list[tuple[Path, str]]) -> MergeStats:
    """整合分类结果：剔除「需拆分」，把拆分小文档按类别归并到原文档中，并附统计。"""

    from openpyxl import Workbook
    from openpyxl.styles import Font
    from src.utils.dedup_file_stats import add_hyperlink, autofit_columns, style_header

    stats = MergeStats()
    sheet_order: list[str] = []
    combined: dict[str, list[ReportRow]] = {}
    category_order: dict[str, int] = {}
    for report, default_stage in sources:
        data, counts = _read_classification_report(
            report, default_stage, drop_need_split=(default_stage == INITIAL_STAGE)
        )
        for name, rows in data.items():
            if name not in combined:
                combined[name] = []
                sheet_order.append(name)
            combined[name].extend(rows)
            for item in rows:
                category = str(item.values[3] or "").strip()
                category_order.setdefault(category, len(category_order))
        if default_stage == INITIAL_STAGE:
            stats.original_total += sum(entry["total"] for entry in counts.values())
            stats.need_split += sum(entry["need_split"] for entry in counts.values())
            for name, entry in counts.items():
                branch = stats.branch_entry(name)
                branch["original"] += entry["total"]
                branch["need_split"] += entry["need_split"]
        else:
            stats.split_docs += sum(entry["total"] for entry in counts.values())
            for name, entry in counts.items():
                stats.branch_entry(name)["split_docs"] += entry["total"]

    # 若初次分类报告已是上一轮整合结果（无「需拆分」行），沿用统计 sheet 中的原始口径
    if stats.need_split == 0 and sources:
        previous = _read_previous_stats(sources[0][0])
        if previous:
            original, need_split, branches = previous
            stats.original_total, stats.need_split = original, need_split
            for name, entry in branches.items():
                stats.branch_entry(name).update(entry)

    stage_order = {INITIAL_STAGE: 0, SPLIT_STAGE: 1}
    workbook = Workbook()
    for index, name in enumerate(sheet_order):
        sheet = workbook.active if index == 0 else workbook.create_sheet()
        assert sheet is not None
        sheet.title = name
        sheet.append(REPORT_HEADERS + [STAGE_COLUMN])
        rows = sorted(
            combined[name],
            key=lambda item: (
                category_order.get(str(item.values[3] or "").strip(), len(category_order)),
                stage_order.get(item.stage, len(stage_order)),
                str(item.values[1] or ""),
                str(item.values[2] or ""),
            ),
        )
        for position, item in enumerate(rows, start=1):
            values = list(item.values)
            values[0] = position
            values[len(REPORT_HEADERS) - 1] = item.source_text or None
            sheet.append(values + [item.stage])
            if item.source is not None:
                add_hyperlink(
                    sheet.cell(row=sheet.max_row, column=len(REPORT_HEADERS)),
                    item.source,
                    item.source_text or display_path(item.source),
                    target.parent,
                )

        # 同类文档归并为连续区块，合并「分类结果」列及同阶段内的「阶段」列
        merge_same_cells(sheet, 4, 2, sheet.max_row)
        stage_column = len(REPORT_HEADERS) + 1
        start = 2
        for row in range(3, sheet.max_row + 2):
            if row <= sheet.max_row and sheet.cell(row, stage_column).value == sheet.cell(start, stage_column).value:
                continue
            merge_same_cells(sheet, stage_column, start, row - 1)
            start = row

        # 底部统计行：汇总当前 sheet 内归并后的全部记录
        total = len(rows)
        products = len({item.values[1] for item in rows if item.values[1]})
        categories = len({item.values[3] for item in rows})
        methods: dict[str, int] = {}
        for item in rows:
            key = str(item.values[4] or "")
            methods[key] = methods.get(key, 0) + 1
        method_text = "、".join(f"{key}{value}" for key, value in sorted(methods.items()))
        keywords = len({item.values[5] for item in rows if item.values[5]})
        confidences = [item.values[6] for item in rows if isinstance(item.values[6], (int, float))]
        average = round(sum(confidences) / len(confidences), 2) if confidences else None
        notes = sum(1 for item in rows if item.values[7])
        summaries = sum(1 for item in rows if item.values[8])
        bases = sum(1 for item in rows if item.values[9])
        stages = "、".join(dict.fromkeys(item.stage for item in rows))
        sheet.append(
            [
                "合计", f"{products}款产品", f"{total}个文件", f"{categories}类",
                method_text, f"{keywords}个关键字", average, f"{notes}条说明",
                f"{summaries}条总结", f"{bases}条依据", f"{total}个链接", stages,
            ]
        )
        for cell in sheet[sheet.max_row]:
            cell.font = Font(bold=True)

        style_header(sheet)
        autofit_columns(sheet, limit=60)
        sheet.column_dimensions["C"].width = 55
        sheet.column_dimensions["H"].width = 45
        sheet.column_dimensions["I"].width = 60
        sheet.column_dimensions["J"].width = 45
        sheet.column_dimensions["K"].width = 70
        sheet.column_dimensions["L"].width = 16

    _write_stats_sheet(workbook, stats)
    workbook.properties.title = "分类结果"
    target.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(target)
    return stats


# ---------------------------------------------------------------------------
# 阶段 1：分类
# ---------------------------------------------------------------------------


def stage_classify(ctx: PipelineContext) -> StageResult:
    """第一次分类：调用 test_classify_pipeline.py 对源目录分类。"""

    started = time.monotonic()
    out_dir = ctx.output_dir / "classified"
    args = ["-i", str(ctx.input_dir), "-o", str(out_dir), "-j", str(ctx.jobs)]
    args.extend(llm_args(ctx))
    report = out_dir / CLASSIFY_REPORT_NAME

    if ctx.dry_run:
        return StageResult(
            "分类", True,
            f"[dry-run] 计划运行 {CLASSIFY_SCRIPT.name} {' '.join(args)}",
        )

    code, log = run_script(CLASSIFY_SCRIPT, args)
    if code != 0:
        print(log.strip()[-2000:])
    return StageResult(
        "分类", code == 0, note=stage_note(code, log, report),
        duration=time.monotonic() - started,
    )


# ---------------------------------------------------------------------------
# 阶段 2：拆分
# ---------------------------------------------------------------------------


def stage_split(ctx: PipelineContext) -> StageResult:
    """按第一次分类表中的「需拆分」逐份调用 test_split_pipeline.py。"""

    started = time.monotonic()
    report = ctx.output_dir / "classified" / "classification_results.xlsx"
    split_root = ctx.output_dir / "split"
    args = [
        "--excel", str(report),
        "-o", str(split_root),
        "--level", str(ctx.level),
        "--pages-per-file", str(ctx.pages_per_file),
        "--word-engine", ctx.word_engine,
    ]
    args.extend(llm_args(ctx))

    if ctx.dry_run:
        return StageResult(
            "拆分", True,
            f"[dry-run] 按 {display_path(report)} 中的「需拆分」执行拆分",
        )
    if not report.is_file():
        return StageResult("拆分", False, f"缺少第一次分类结果：{display_path(report)}")

    code, log = run_script(SPLIT_SCRIPT, args)
    if code != 0:
        print(log.strip()[-2000:])
    split_report = split_root / "report.xlsx"
    return StageResult(
        "拆分", code == 0, note=stage_note(code, log, split_report),
        duration=time.monotonic() - started,
    )


# ---------------------------------------------------------------------------
# 阶段 3：拆分结果再分类
# ---------------------------------------------------------------------------


def stage_reclassify(ctx: PipelineContext) -> StageResult:
    """对拆分产物再分类，剔除「需拆分」后按类别归并到同一份 Excel 并统计。"""

    started = time.monotonic()
    split_root = ctx.output_dir / "split"
    out_dir = ctx.output_dir / "classified_split"
    first_report = ctx.output_dir / "classified" / CLASSIFY_REPORT_NAME
    args = ["-i", str(split_root), "-o", str(out_dir), "-j", str(ctx.jobs)]
    args.extend(llm_args(ctx))

    if ctx.dry_run:
        return StageResult(
            "再分类", True,
            f"[dry-run] 计划对 {display_path(split_root)} 再分类，剔除「{NEED_SPLIT}」后归并到 {display_path(first_report)}",
        )
    if not split_root.is_dir():
        return StageResult("再分类", False, f"拆分目录不存在：{display_path(split_root)}")

    code, log = run_script(CLASSIFY_SCRIPT, args)
    note = stage_note(code, log, first_report)
    if code == 0:
        generated = out_dir / CLASSIFY_REPORT_NAME
        if generated.is_file():
            stats = combine_classification_reports(
                first_report,
                [(first_report, INITIAL_STAGE), (generated, SPLIT_STAGE)],
            )
            generated.unlink()  # 删除中间文件，只保留一份整合后的分类 Excel
            print(f"统计：{stats.summary_text()}")
            note = f"报告：{display_path(first_report)}；{stats.summary_text()}"
        legacy = out_dir / "classification_results_after_split.xlsx"
        if legacy.is_file():
            legacy.unlink()
    else:
        print(log.strip()[-2000:])
    return StageResult(
        "再分类", code == 0, note=note, duration=time.monotonic() - started
    )


# ---------------------------------------------------------------------------
# 阶段 4：提取
# ---------------------------------------------------------------------------


def stage_extract(ctx: PipelineContext) -> StageResult:
    """提取：按功能类别把内容转为 markdown（伪代码，待实现）。

    伪代码：
    1. 读取阶段 3 的分类结果（小 PDF → 功能类别）；
    2. 按文件格式抽取内容：PDF 取文本与页面图片（pymupdf），
       docx/pptx/xlsx 复用 llm_classify.office_text 的 XML 文本抽取；
    3. 渲染为 markdown：类别名写 frontmatter，正文 + 图片相对路径；
    4. 输出到 <output_dir>/markdown/<分支>/<类别>/<文件名>.md，
       供 dify QA 入库。
    """

    # TODO: 未实现
    return StageResult("提取", False, "TODO：提取转 markdown（伪代码见函数 docstring）", pending=True)


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

STAGES: list[tuple[str, Callable[[PipelineContext], StageResult]]] = [
    ("classify", stage_classify),
    ("split", stage_split),
    ("reclassify", stage_reclassify),
    ("extract", stage_extract),
]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="数据流水线：分类 → 拆分 → 拆分结果再分类 → 提取（相对路径以项目根目录为基准）",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("-i", "--input", default=DEFAULT_INPUT, help="待处理源目录（其下应有 TV/PD/MNT 一级目录）")
    parser.add_argument("-o", "--output-dir", default=DEFAULT_OUTPUT_DIR, help="流水线输出根目录")
    parser.add_argument("--no-llm", action="store_true", help="各阶段均不启用大模型兜底")
    parser.add_argument("--dry-run", action="store_true", help="只打印各阶段计划，不调用任何脚本")
    parser.add_argument(
        "--skip",
        action="append",
        default=[],
        choices=[name for name, _ in STAGES],
        help="跳过指定阶段（可重复传：--skip split --skip extract）",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    input_dir = resolve_path(args.input)
    if not input_dir.is_dir():
        print(f"目录不存在：{input_dir}")
        return 1

    ctx = PipelineContext(
        input_dir=input_dir,
        output_dir=resolve_path(args.output_dir),
        use_llm=DEFAULT_USE_LLM and not args.no_llm,
        dry_run=args.dry_run,
    )

    print(f"项目根目录：{PROJECT_ROOT}")
    print(f"输入目录：{ctx.input_dir}")
    print(f"输出目录：{ctx.output_dir}")
    print(f"大模型兜底：{'开' if ctx.use_llm else '关'}")
    print()

    started_at = datetime.now()
    results: list[StageResult] = []
    for name, handler in STAGES:
        if not STAGE_FLAGS[name] or name in args.skip:
            results.append(StageResult(name, True, "已跳过（未启用）"))
            continue
        print(f"===== 阶段「{name}」开始 =====")
        results.append(handler(ctx))
        result = results[-1]
        status = (
            "待实现" if result.pending else ("通过" if result.ok else "失败")
        )
        print(f"===== 阶段「{name}」结束：{status} {result.note}\n")

    # ---------- 控制台汇总 ----------
    print("=" * 60)
    print("流水线汇总")
    print("=" * 60)
    failed = [item for item in results if not item.ok and not item.pending]
    pending = [item for item in results if item.pending]
    for item in results:
        status = "已跳过" if item.note == "已跳过（未启用）" else (
            "待实现" if item.pending else ("通过" if item.ok else "失败")
        )
        print(f"  {item.name:<6}{status:<6}{item.note}")

    if failed:
        print(f"\n结论：{len(failed)} 个阶段失败，请检查上面的输出")
        return 1
    if pending:
        names = "、".join(item.name for item in pending)
        print(f"\n结论：已完成的阶段全部通过；{len(pending)} 个阶段为伪代码待实现（{names}）")
        return 0
    print("\n结论：全部阶段通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())

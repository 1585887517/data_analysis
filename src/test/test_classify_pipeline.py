#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""调试入口：依次调用 filename_classifier 和 llm_classify，结果汇总到一份 Excel。

目录约定：<输入目录>/<TV|PD|MNT>/<机型>/<版本>/...
先按 MD5 去重，再用文件名关键字分类，把「未分类」列表交给 llm_classify：
全文命中 service manual 直接归「需拆分」，其余通读全文由模型总结后分组（--no-llm 可跳过），
最终写入 <输出目录>/classification_results.xlsx，每个产品分支一个 sheet。
"""

from __future__ import annotations

import argparse
import logging
import os
import sys
from dataclasses import dataclass
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
# 本文件从 src/core/classification 移到 src/test 后，向上两级才是项目根目录
PROJECT_ROOT = next(
    (path for path in (SCRIPT_DIR, *SCRIPT_DIR.parents) if (path / "pyproject.toml").is_file()),
    SCRIPT_DIR.parents[1],
)
# filename_classifier / llm_classify 仍留在 src/core/classification，需显式加入搜索路径
CLASSIFICATION_DIR = PROJECT_ROOT / "src" / "core" / "classification"
for path in (SCRIPT_DIR, PROJECT_ROOT, CLASSIFICATION_DIR):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))

from filename_classifier import (  # noqa: E402
    BRANCHES,
    NEED_FILTER,
    NEED_SPLIT,
    UNCLASSIFIED,
    Branch,
    FilenameClassifier,
    match_keyword,
    product_of,
)
from src.config import cfg, config_file  # noqa: E402
from src.utils.dedup_file_stats import (  # noqa: E402
    add_hyperlink,
    autofit_columns,
    group_by_md5,
    style_header,
)

DEFAULT_INPUT = cfg("classify", "input", "2026-11-23")
DEFAULT_OUTPUT_DIR = cfg("classify", "output_dir", "output/classified")
DEFAULT_LLM_CONFIG = str(config_file())
DEFAULT_JOBS = min(os.cpu_count() or 1, int(cfg("common", "jobs", 16) or 16))
REPORT_NAME = "classification_results.xlsx"

# 拆分流程产生的报告/中间文件不是待分类文档（对 output/split 再分类时尤其重要）
_SKIP_FILE_NAMES = {"split_result.json", "llm_split_plan.json", "report.xlsx"}
_SKIP_NAME_SUFFIXES = (".converted.pdf",)


@dataclass
class Result:
    """单个文件的最终分类结果。"""

    source: Path
    product: str
    category: str
    keyword: str = ""
    method: str = "文件名关键字"
    confidence: float = 0.0
    note: str = ""
    summary: str = ""
    basis: str = ""


def resolve_path(value: str) -> Path:
    """相对路径按项目根目录解析。"""

    path = Path(value).expanduser()
    return path if path.is_absolute() else PROJECT_ROOT / path


def display_path(path: Path) -> str:
    """项目内路径显示为相对路径，项目外显示绝对路径。"""

    try:
        return str(path.relative_to(PROJECT_ROOT))
    except ValueError:
        return str(path)


def iter_files(root: Path) -> list[Path]:
    """递归收集待分类文件：跳过隐藏项与拆分/分类流程产生的中间文件。"""

    files: list[Path] = []
    for path in root.rglob("*"):
        if not path.is_file():
            continue
        if any(part.startswith(".") for part in path.relative_to(root).parts):
            continue
        name = path.name.casefold()
        if name in _SKIP_FILE_NAMES or name.endswith(_SKIP_NAME_SUFFIXES):
            continue
        files.append(path)
    return sorted(files)


def dedup_files(files: list[Path], branch: Branch, jobs: int) -> list[Path]:
    """按 MD5 去重，每组保留一个代表文件（优先选命中靠前类别规则的文件）。"""

    groups = group_by_md5(files, jobs)
    for group in groups:
        def score(path: Path) -> tuple[int, str]:
            for index, rule in enumerate(branch.rules):
                if any(match_keyword(path.name, key) for key in rule.keywords):
                    return index, str(path)
            return len(branch.rules), str(path)

        group.paths.sort(key=score)
    return [group.primary for group in groups]


def call_filename_classifier(
    root: Path, branches: list[str], jobs: int = DEFAULT_JOBS
) -> dict[str, list[Result]]:
    """先按 MD5 去重，再调用 FilenameClassifier，打印结果，返回各分支的分类结果。"""

    results: dict[str, list[Result]] = {}
    for name in branches:
        branch_root = root / name
        all_files = iter_files(branch_root) if branch_root.is_dir() else []
        files = dedup_files(all_files, BRANCHES[name], jobs)
        print(f"\n[{name}] 原始 {len(all_files)} 个文件，去重后 {len(files)} 个（合并副本 "
              f"{len(all_files) - len(files)} 个）")
        hits = FilenameClassifier(BRANCHES[name], branch_root).classify(files)
        results[name] = [
            Result(
                source=path,
                product=product_of(path, branch_root),
                category=hit.category,
                keyword=hit.keyword,
                method=hit.method,
            )
            for path, hit in hits.items()
        ]
        need_split = sum(1 for item in results[name] if item.category == NEED_SPLIT)
        unclassified = sum(1 for item in results[name] if item.category == UNCLASSIFIED)
        print(f"  其中需拆分 {need_split} 个、未分类 {unclassified} 个")
        for item in results[name]:
            detail = f"（关键字「{item.keyword}」）" if item.keyword else ""
            print(f"  {item.category:<24}{item.source.name}{detail}")
    return results


def call_llm_classifier(name: str, items: list[Result], args: argparse.Namespace) -> None:
    """把未分类列表交给 llm_classify：全文命中 service manual 直接需拆分，其余由模型读全文总结后分组。"""

    pending = [item for item in items if item.category == UNCLASSIFIED]
    if not pending:
        return
    import llm_classify

    settings = llm_classify.load_settings(
        resolve_path(args.llm_config),
        base_url=args.llm_base_url,
        api_key=args.llm_api_key,
        model=args.llm_model,
    )
    branch = BRANCHES[name]
    llm_enabled = bool(settings.api_key and settings.model)
    if not llm_enabled:
        print("未启用大模型：.env / 环境变量缺少 LLM_API_KEY / LLM_MODEL（仅执行 service manual 关键词规则）")

    cache_path = resolve_path(args.output) / llm_classify.DECISIONS_FILE
    cache = llm_classify.load_decisions(cache_path)
    print(f"\n[{name}] 未分类兜底：{len(pending)} 个文件（{settings.model or '未配置'}）")
    for index, item in enumerate(pending, start=1):
        path = item.source
        try:
            decision = llm_classify.classify_content(
                path,
                settings,
                cache,
                cache_path,
                cache_key=f"{name}:{llm_classify.file_md5(path)}",
                categories=branch.categories + [NEED_SPLIT],
                hints=branch.hints(),
                product=item.product,
                llm_enabled=llm_enabled,
            )
        except Exception as exc:
            item.method = "大模型失败"
            item.note = str(exc)
            print(f"  [{index}/{len(pending)}] {path.name} → 失败：{exc}")
            continue
        item.category = decision.category
        item.keyword = decision.keyword
        item.method = decision.method
        item.confidence = decision.confidence
        item.note = decision.reason or decision.status
        item.summary = decision.summary
        item.basis = decision.basis
        print(f"  [{index}/{len(pending)}] {path.name} → {item.category}"
              f"（{item.method}：{item.note}）")
    keyword_hits = sum(1 for item in pending if item.method == "内容关键词规则")
    print(f"  其中全文关键词直接归「需拆分」{keyword_hits} 个")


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


def write_results_excel(path: Path, results: dict[str, list[Result]]) -> Path:
    """写一份 classification_results.xlsx：每个产品分支一个 sheet，按分类结果排序并合并同类单元格，末尾附统计行。"""

    from openpyxl import Workbook
    from openpyxl.styles import Font

    workbook = Workbook()
    for index, (name, items) in enumerate(results.items()):
        sheet = workbook.active if index == 0 else workbook.create_sheet()
        sheet.title = name
        sheet.append(
            ["序号", "产品", "文件名", "分类结果", "判定方式", "命中关键字", "置信度", "说明",
             "文档总结", "分组依据", "原文件"]
        )
        order = {category: position for position, category in enumerate(BRANCHES[name].categories)}
        order[NEED_SPLIT] = len(order)
        order[NEED_FILTER] = len(order)
        order[UNCLASSIFIED] = len(order)
        for position, item in enumerate(
            sorted(
                items,
                key=lambda item: (
                    order.get(item.category, len(order)), item.product, item.source.name
                ),
            ),
            start=1,
        ):
            sheet.append(
                [
                    position,
                    item.product or None,
                    item.source.name,
                    item.category,
                    item.method,
                    item.keyword or None,
                    round(item.confidence, 2) if item.confidence else None,
                    item.note or None,
                    item.summary or None,
                    item.basis or None,
                    None,
                ]
            )
            row = sheet.max_row
            add_hyperlink(
                sheet.cell(row=row, column=11), item.source, display_path(item.source), path.parent
            )
        merge_same_cells(sheet, 4, 2, sheet.max_row)

        # 底部统计行：逐列给出汇总信息
        total = len(items)
        products = len({item.product for item in items if item.product})
        categories = len({item.category for item in items})
        methods: dict[str, int] = {}
        for item in items:
            methods[item.method] = methods.get(item.method, 0) + 1
        method_text = "、".join(f"{key}{value}" for key, value in sorted(methods.items()))
        keywords = len({item.keyword for item in items if item.keyword})
        confidences = [item.confidence for item in items if item.confidence]
        average = round(sum(confidences) / len(confidences), 2) if confidences else None
        notes = sum(1 for item in items if item.note)
        summaries = sum(1 for item in items if item.summary)
        bases = sum(1 for item in items if item.basis)
        sheet.append(
            [
                "合计",
                f"{products}款产品",
                f"{total}个文件",
                f"{categories}类",
                method_text,
                f"{keywords}个关键字",
                average,
                f"{notes}条说明",
                f"{summaries}条总结",
                f"{bases}条依据",
                f"{total}个链接",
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
    workbook.properties.title = "分类结果"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="调试 filename_classifier / llm_classify：先按文件名分类，再对未分类文件调用大模型",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("-i", "--input", default=DEFAULT_INPUT, help="输入目录（其下为 TV/PD/MNT）")
    parser.add_argument(
        "-b", "--branch", action="append", choices=sorted(BRANCHES),
        help="只处理指定分支，可重复；默认全部",
    )
    parser.add_argument("-o", "--output", default=DEFAULT_OUTPUT_DIR, help="结果 Excel 与大模型缓存目录")
    parser.add_argument("-j", "--jobs", type=int, default=DEFAULT_JOBS, help="计算 MD5 的并行任务数")
    parser.add_argument("--no-llm", action="store_true", help="只运行文件名分类")
    parser.add_argument("--llm-config", default=DEFAULT_LLM_CONFIG, help="大模型配置文件")
    parser.add_argument("--llm-base-url", default=None, help="覆盖接口地址")
    parser.add_argument("--llm-api-key", default=None, help="覆盖密钥")
    parser.add_argument("--llm-model", default=None, help="覆盖模型名")
    parser.add_argument("-v", "--verbose", action="store_true", help="打印分类器 DEBUG 日志")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.WARNING, format="%(message)s")
    root = resolve_path(args.input)
    if not root.is_dir():
        print(f"目录不存在：{display_path(root)}")
        return 1
    branches = args.branch or sorted(BRANCHES)
    results = call_filename_classifier(root, branches, args.jobs)
    if not args.no_llm:
        for name in branches:
            call_llm_classifier(name, results[name], args)
    report = write_results_excel(resolve_path(args.output) / REPORT_NAME, results)
    print(f"\n分类结果：{display_path(report)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

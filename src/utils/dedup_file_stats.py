#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按 MD5 去重统计目录中的文件，结果导出为 Excel。

统计口径:
1. 递归遍历目标目录下所有文件，逐个计算 MD5；MD5 相同即视为同一份文件，
   只保留一条去重记录，其余副本记为该记录的「引用目录」；
2. 按文件后缀汇总: 去重后的文件数、原始文件总数、重复副本数、占用空间；
3. 明细表按副本分行: MD5 与文件名分列显示，同一 MD5 的这几列纵向合并，
   每个副本各占一行，行内「所在目录」「副本文件」都是可点击的超链接。

相对路径以项目根目录为基准；MD5 并行计算。
"""

from __future__ import annotations

import argparse
import hashlib
import os
import sys
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

SCRIPT_DIR = Path(__file__).resolve().parent

# 跳过的目录名（隐藏目录另行跳过）
SKIP_DIRS = {"__pycache__", "node_modules", ".git", ".venv", "venv", "output"}

# 无后缀文件的显示名
NO_SUFFIX = "(无后缀)"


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

from src.config import cfg  # noqa: E402

# 默认输入目录（相对项目根目录；dedup.input）
DEFAULT_INPUT = cfg("dedup", "input", "2026-11-23")

# 默认输出目录（相对项目根目录；dedup.output_dir）
DEFAULT_OUTPUT_DIR = cfg("dedup", "output_dir", "output/dedup_file_stats")

# 并行计算 MD5 的任务数（common.jobs 为上限）
DEFAULT_JOBS = min(os.cpu_count() or 1, int(cfg("common", "jobs", 16) or 16))


@dataclass
class FileGroup:
    """一组 MD5 相同的文件（同一份内容的所有副本）。"""

    md5: str
    size: int
    paths: list[Path] = field(default_factory=list)

    @property
    def primary(self) -> Path:
        return self.paths[0]

    @property
    def suffix(self) -> str:
        return self.primary.suffix.lower() or NO_SUFFIX

    @property
    def names(self) -> list[str]:
        """组内出现过的不同文件名。"""

        return sorted({path.name for path in self.paths})


def resolve_path(value: str) -> Path:
    """相对路径按项目根目录解析。"""

    path = Path(value).expanduser()
    return path if path.is_absolute() else (PROJECT_ROOT / path)


def display_path(path: Path) -> str:
    """项目内路径显示为相对路径，项目外显示绝对路径。"""

    try:
        return str(path.relative_to(PROJECT_ROOT))
    except ValueError:
        return str(path)


def file_md5(path: Path) -> str:
    digest = hashlib.md5()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def iter_files(root: Path, exclude: list[Path], warnings: list[str]) -> list[Path]:
    """递归收集文件，跳过隐藏文件/目录、虚拟环境与输出目录。"""

    excluded = {path.resolve() for path in exclude}
    found: list[Path] = []

    def on_error(error: OSError) -> None:
        warnings.append(f"{error.filename}：{error.strerror}")

    for dirpath, dirnames, filenames in os.walk(root, onerror=on_error):
        current = Path(dirpath)
        dirnames[:] = [
            name
            for name in dirnames
            if not name.startswith(".")
            and name not in SKIP_DIRS
            and (current / name).resolve() not in excluded
        ]
        found.extend(
            current / name for name in filenames
            if not name.startswith(".") and (current / name).is_file()
        )

    return sorted(found)


def group_by_md5(files: list[Path], jobs: int) -> list[FileGroup]:
    """并行计算 MD5 并按内容分组。"""

    with ThreadPoolExecutor(max_workers=max(1, jobs)) as pool:
        digests = list(pool.map(file_md5, files))

    grouped: dict[str, list[Path]] = defaultdict(list)
    for path, digest in zip(files, digests):
        grouped[digest].append(path)

    groups: list[FileGroup] = []
    for digest, paths in grouped.items():
        paths.sort()
        groups.append(
            FileGroup(md5=digest, size=paths[0].stat().st_size, paths=paths)
        )
    return groups


def excel_width(text: str) -> int:
    """按中英文宽度估算显示宽度，用于设置列宽。"""

    return sum(2 if ord(char) > 127 else 1 for char in str(text))


def autofit_columns(sheet, limit: int = 60) -> None:
    from openpyxl.utils import get_column_letter

    for column in sheet.columns:
        letter = get_column_letter(column[0].column)
        width = max(excel_width(cell.value or "") for cell in column)
        sheet.column_dimensions[letter].width = min(max(10, width + 2), limit)


def style_header(sheet) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill

    fill = PatternFill("solid", fgColor="D9E1F2")
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"


def add_hyperlink(cell, target: Path, text: str, base: Path | None = None) -> None:
    """把单元格变成指向本地文件/目录的超链接。

    base 为 Excel 所在目录时写相对路径，报表随项目目录整体移动后仍可点击打开；
    否则写绝对路径（仅本机有效）。
    """

    cell.value = text
    resolved = target.expanduser().resolve()
    if base is not None:
        try:
            relative = Path(os.path.relpath(resolved, base.expanduser().resolve()))
            cell.hyperlink = quote(relative.as_posix(), safe="/._-~")
        except ValueError:
            cell.hyperlink = resolved.as_uri()
    else:
        cell.hyperlink = resolved.as_uri()
    cell.style = "Hyperlink"


def suffix_buckets(groups: list[FileGroup]) -> dict[str, list[FileGroup]]:
    """按后缀归组。"""

    buckets: dict[str, list[FileGroup]] = defaultdict(list)
    for group in groups:
        buckets[group.suffix].append(group)
    return buckets


def write_excel(
    path: Path, root: Path, groups: list[FileGroup], total_files: int
) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font

    workbook = Workbook()

    # ---------- 按后缀统计 ----------
    sheet = workbook.active
    sheet.title = "按后缀统计"
    sheet.append(
        [
            "文件后缀",
            "去重文件数",
            "原始文件数",
            "重复副本数",
            "去重后大小(MB)",
            "原始总大小(MB)",
            "占去重文件数比例",
        ]
    )

    buckets = suffix_buckets(groups)

    unique_total = len(groups)
    for suffix in sorted(buckets, key=lambda key: (-len(buckets[key]), key)):
        items = buckets[suffix]
        copies = sum(len(group.paths) for group in items)
        unique_size = sum(group.size for group in items)
        total_size = sum(group.size * len(group.paths) for group in items)
        sheet.append(
            [
                suffix,
                len(items),
                copies,
                copies - len(items),
                round(unique_size / 1024 / 1024, 2),
                round(total_size / 1024 / 1024, 2),
                round(len(items) / unique_total, 4) if unique_total else 0,
            ]
        )
        sheet.cell(row=sheet.max_row, column=7).number_format = "0.00%"

    sheet.append(
        [
            "合计",
            unique_total,
            total_files,
            total_files - unique_total,
            round(sum(group.size for group in groups) / 1024 / 1024, 2),
            round(
                sum(group.size * len(group.paths) for group in groups) / 1024 / 1024, 2
            ),
            1 if unique_total else 0,
        ]
    )
    for cell in sheet[sheet.max_row]:
        cell.font = Font(bold=True)
    sheet.cell(row=sheet.max_row, column=7).number_format = "0.00%"

    style_header(sheet)
    autofit_columns(sheet)

    # ---------- 去重明细（按副本分行） ----------
    detail = workbook.create_sheet("去重明细")
    detail.append(
        ["序号", "MD5", "文件名", "后缀", "大小(MB)", "所在目录", "副本文件"]
    )

    ordered = sorted(
        groups, key=lambda group: (group.suffix, -group.size, group.md5)
    )
    for index, group in enumerate(ordered, start=1):
        names = group.names
        label = group.primary.name
        if len(names) > 1:
            label = f"{label}（共 {len(names)} 个不同文件名）"
        start = detail.max_row + 1
        for copy_index, copy in enumerate(group.paths):
            detail.append(
                [
                    index if copy_index == 0 else None,
                    group.md5 if copy_index == 0 else None,
                    label if copy_index == 0 else None,
                    group.suffix if copy_index == 0 else None,
                    round(group.size / 1024 / 1024, 2) if copy_index == 0 else None,
                    None,
                    None,
                ]
            )
            row = detail.max_row
            add_hyperlink(detail.cell(row=row, column=6), copy.parent, str(copy.parent), path.parent)
            add_hyperlink(detail.cell(row=row, column=7), copy, copy.name, path.parent)

        if len(group.paths) > 1:
            for column in range(1, 6):
                detail.merge_cells(
                    start_row=start, start_column=column,
                    end_row=detail.max_row, end_column=column,
                )
        detail.cell(row=start, column=2).alignment = Alignment(vertical="center")
        detail.cell(row=start, column=3).alignment = Alignment(
            vertical="center", wrap_text=True
        )
        detail.cell(row=start, column=5).alignment = Alignment(vertical="center")
        detail.cell(row=start, column=6).alignment = Alignment(vertical="center")
        detail.cell(row=start, column=7).alignment = Alignment(vertical="center")

    style_header(detail)
    autofit_columns(detail, limit=90)
    detail.column_dimensions["B"].width = 34
    detail.column_dimensions["C"].width = 60
    detail.column_dimensions["F"].width = 70

    # ---------- 运行信息 ----------
    info = workbook.create_sheet("运行信息")
    info.append(["项目", "内容"])
    info.append(["统计目录", str(root)])
    info.append(["生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    info.append(["原始文件数", total_files])
    info.append(["去重文件数", unique_total])
    info.append(["重复副本数", total_files - unique_total])
    style_header(info)
    autofit_columns(info)

    workbook.properties.title = "文件去重统计"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="按 MD5 去重统计目录中的文件并导出 Excel（相对路径以项目根目录为基准）",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "-i", "--input", default=DEFAULT_INPUT, help="待统计目录，会递归遍历"
    )
    parser.add_argument(
        "-o",
        "--output",
        default=None,
        help="输出 Excel 路径，留空则写入默认输出目录",
    )
    parser.add_argument(
        "-j", "--jobs", type=int, default=DEFAULT_JOBS, help="并行任务数"
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    root = resolve_path(args.input)
    if not root.is_dir():
        print(f"目录不存在：{root}")
        return 1

    output = (
        resolve_path(args.output)
        if args.output
        else PROJECT_ROOT
        / DEFAULT_OUTPUT_DIR
        / f"dedup_file_stats_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    )

    warnings: list[str] = []
    print(f"统计目录：{root}")
    print("正在扫描文件并计算 MD5 ...")
    files = iter_files(root, [output.parent], warnings)
    if not files:
        print("目录中没有文件")
        return 1

    groups = group_by_md5(files, args.jobs)
    duplicates = len(files) - len(groups)
    buckets = suffix_buckets(groups)

    print(
        f"原始文件 {len(files)} 个，去重后 {len(groups)} 个，重复副本 {duplicates} 个"
    )
    for suffix in sorted(buckets, key=lambda key: (-len(buckets[key]), key)):
        items = buckets[suffix]
        print(
            f"  {suffix:<10} 去重 {len(items):>4} 个 / 原始 "
            f"{sum(len(group.paths) for group in items):>4} 个 / "
            f"{sum(group.size for group in items) / 1024 / 1024:.1f} MB"
        )
    for warning in warnings[:20]:
        print(f"  [无法读取] {warning}")

    saved = write_excel(output.resolve(), root, groups, len(files))
    print(f"\nExcel 已生成：{saved}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

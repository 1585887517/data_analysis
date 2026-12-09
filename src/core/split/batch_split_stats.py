#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按去重统计结果批量拆分 PDF。

流程:
1. 读取去重统计 Excel（默认取 output/dedup_file_stats 下最新的一个）的「去重明细」
   工作表，取出所有去重后的 PDF，各复制一份到 pdfs/（同名同大小视为已复制，跳过）；
2. 遍历 pdfs/ 中的 PDF，仅当其能识别出真实章节（书签 / 正文目录页 / 正文标题样式）
   时才按章节拆分为小 PDF，按原 PDF 名存放到 output/split/<原 PDF 文件名>/；
   识别不到章节的 PDF 不做任何拆分；
3. 结果汇总为一份 Excel，含「拆分的pdf」与「未拆分的pdf」两个工作表，
   文件名与目录均为可点击超链接。

每个 PDF 由 split_by_chapter.py 子进程处理，单个文件异常不会影响其余文件。
相对路径以项目根目录为基准。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from split_by_chapter import (  # noqa: E402
    DEFAULT_PAGES_PER_FILE,
    PROJECT_ROOT,
    display_path,
    resolve_output,
)

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import cfg  # noqa: E402

SPLIT_SCRIPT = SCRIPT_DIR / "split_by_chapter.py"

# 去重统计结果所在目录（取其中最新的一个 xlsx；batch_split_stats.stats_dir）
STATS_DIR = cfg("batch_split_stats", "stats_dir", "output/dedup_file_stats")

# 去重后 PDF 的存放目录（batch_split_stats.pdf_dir）
PDF_DIR = cfg("batch_split_stats", "pdf_dir", "pdfs")

# pdfs 下按有无章节划分的两个子目录
HAS_CHAPTER_DIR = cfg("batch_split_stats", "has_chapter_dir", "有章节")
NO_CHAPTER_DIR = cfg("batch_split_stats", "no_chapter_dir", "无章节")

# 章节拆分结果目录（统计 Excel 也写在该目录下）
SPLIT_DIR = cfg("batch_split_stats", "split_dir", "output/split")

# 统计 Excel 放在拆分结果目录的根目录下
REPORT_DIR = SPLIT_DIR

# 以书签第几层作为章节（batch_split_stats.level）
DEFAULT_LEVEL = int(cfg("batch_split_stats", "level", 1) or 1)

DEFAULT_JOBS = min(os.cpu_count() or 1, int(cfg("common", "jobs", 8) or 8))


@dataclass
class SplitOutcome:
    """单个 PDF 的拆分结果。"""

    pdf: Path
    pages: int = 0
    method: str = "none"
    chapter_count: int = 0
    split_files: list[Path] = field(default_factory=list)
    output_dir: Path | None = None
    note: str = ""

    @property
    def split(self) -> bool:
        return bool(self.split_files)


def latest_stats_xlsx() -> Path | None:
    """取去重统计目录下最新的 xlsx。"""

    directory = PROJECT_ROOT / STATS_DIR
    if not directory.is_dir():
        return None
    files = sorted(directory.glob("*.xlsx"))
    return files[-1] if files else None


def read_unique_pdfs(xlsx: Path) -> list[tuple[Path, str]]:
    """从「去重明细」读取每个去重 PDF 的（代表文件路径, MD5），每组仅一条记录。"""

    from openpyxl import load_workbook

    workbook = load_workbook(xlsx, read_only=True, data_only=True)
    if "去重明细" not in workbook.sheetnames:
        raise SystemExit(f"统计表缺少「去重明细」工作表：{xlsx}")

    rows = workbook["去重明细"].iter_rows(values_only=True)
    header = list(next(rows))
    index = {name: position for position, name in enumerate(header)}

    pdfs: list[tuple[Path, str]] = []
    for row in rows:
        # 每组只在首行写入「序号」，据此取出每个去重文件的一条记录
        if row[index["序号"]] is None:
            continue
        if (row[index["后缀"]] or "").lower() != ".pdf":
            continue
        directory = row[index["所在目录"]]
        filename = row[index["副本文件"]]
        digest = (row[index["MD5＋文件名"]] or "").split("\n")[0].strip()
        if not directory or not filename or not digest:
            continue
        pdfs.append((Path(directory) / filename, digest))

    workbook.close()
    return pdfs


def unique_target(target: Path) -> Path:
    """目标文件重名时追加序号。"""

    if not target.exists():
        return target
    index = 2
    while True:
        candidate = target.with_name(f"{target.stem}_{index}{target.suffix}")
        if not candidate.exists():
            return candidate
        index += 1


def file_md5(path: Path) -> str:
    digest = hashlib.md5()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def list_pdfs(directory: Path) -> list[Path]:
    """递归列出目录下的 PDF（扩展名不区分大小写）。"""

    if not directory.is_dir():
        return []
    return sorted(
        path
        for path in directory.rglob("*")
        if path.is_file() and path.suffix.lower() == ".pdf"
    )


def copy_unique_pdfs(
    pdfs: list[tuple[Path, str]], pdf_dir: Path
) -> tuple[int, list[tuple[Path, str]]]:
    """把去重后的 PDF 各复制一份到 pdf_dir，返回（新增数量, 失败列表）。

    以 MD5 判断目标目录是否已有同一份内容：已有则跳过；同名但内容不同时
    追加序号另存，避免互相覆盖。
    """

    pdf_dir.mkdir(parents=True, exist_ok=True)
    known: dict[str, Path] = {}
    for path in list_pdfs(pdf_dir):
        try:
            known.setdefault(file_md5(path), path)
        except OSError:
            continue

    copied = 0
    failed: list[tuple[Path, str]] = []
    for source, digest in pdfs:
        if not source.is_file():
            failed.append((source, "源文件不存在"))
            continue
        if digest in known:
            continue

        target = pdf_dir / source.name
        if target.exists():
            target = unique_target(target)
        try:
            shutil.copy2(str(source), str(target))
        except OSError as exc:
            failed.append((source, str(exc)))
            continue
        known[digest] = target
        copied += 1
    return copied, failed


def last_messages(log: str, limit: int = 2) -> str:
    """从拆分日志中提取最后几条提示，作为未拆分原因。"""

    lines = [
        line.strip()
        for line in log.splitlines()
        if line.strip().startswith(("[信息]", "[警告]", "[提示]", "[结果]"))
    ]
    return "；".join(lines[-limit:])


def organize_pdfs(outcomes: list[SplitOutcome], pdf_dir: Path) -> None:
    """按有无章节把 pdfs 下的 PDF 移入两个子目录，并同步更新记录中的路径。"""

    has_dir = pdf_dir / HAS_CHAPTER_DIR
    no_dir = pdf_dir / NO_CHAPTER_DIR
    has_dir.mkdir(parents=True, exist_ok=True)
    no_dir.mkdir(parents=True, exist_ok=True)

    for item in outcomes:
        target_dir = has_dir if item.split else no_dir
        if item.pdf.parent == target_dir:
            continue
        target = target_dir / item.pdf.name
        if target.exists():
            target = unique_target(target)
        shutil.move(str(item.pdf), str(target))
        item.pdf = target


def split_one(
    pdf_path: Path,
    split_dir: Path,
    work_dir: Path,
    level: int,
    password: str | None,
) -> SplitOutcome:
    """调用 split_by_chapter.py 识别章节并拆分单个 PDF；无章节则原样返回。"""

    digest = hashlib.sha1(str(pdf_path).encode()).hexdigest()[:10]
    json_path = work_dir / f"{digest}.json"
    json_path.unlink(missing_ok=True)

    command = [
        sys.executable,
        str(SPLIT_SCRIPT),
        str(pdf_path),
        "-o",
        str(split_dir / pdf_path.stem),
        "--level",
        str(level),
        "--pages-per-file",
        str(DEFAULT_PAGES_PER_FILE),
        "--require-chapters",
        "--json",
        str(json_path),
    ]
    if password:
        command.extend(["--password", password])

    completed = subprocess.run(
        command, capture_output=True, text=True, errors="replace"
    )
    log = (completed.stdout or "") + (completed.stderr or "")

    outcome = SplitOutcome(pdf=pdf_path)
    if json_path.is_file():
        try:
            data = json.loads(json_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            data = None
        if data:
            outcome.pages = data.get("page_count") or 0
            outcome.method = data.get("method") or "none"
            outcome.chapter_count = data.get("chapter_count") or 0
            outcome.split_files = [Path(item) for item in data.get("written") or []]
            if outcome.split_files:
                outcome.output_dir = outcome.split_files[0].parent
            elif outcome.method == "none":
                outcome.note = "未识别到章节，按规则不拆分"
        json_path.unlink(missing_ok=True)

    if completed.returncode != 0 and not outcome.split:
        outcome.note = f"处理失败：{last_messages(log) or log.strip()[-200:]}"
    elif not outcome.note and not outcome.split:
        outcome.note = last_messages(log) or "未识别到章节，按规则不拆分"
    return outcome


def excel_width(text: str) -> int:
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


def add_hyperlink(cell, target: Path, text: str) -> None:
    cell.value = text
    cell.hyperlink = target.resolve().as_uri()
    cell.style = "Hyperlink"


def write_report(path: Path, outcomes: list[SplitOutcome]) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Font

    workbook = Workbook()
    split_done = [item for item in outcomes if item.split]
    not_split = [item for item in outcomes if not item.split]

    # ---------- 拆分的pdf ----------
    sheet = workbook.active
    sheet.title = "拆分的pdf"
    sheet.append(
        [
            "序号",
            "PDF 文件名",
            "原页数",
            "识别方式",
            "章节数",
            "拆分文件数",
            "输出目录",
            "备注",
        ]
    )
    for position, item in enumerate(split_done, start=1):
        sheet.append(
            [
                position,
                None,
                item.pages or None,
                item.method,
                item.chapter_count,
                len(item.split_files),
                None,
                item.note or None,
            ]
        )
        row = sheet.max_row
        add_hyperlink(sheet.cell(row=row, column=2), item.pdf, item.pdf.name)
        if item.output_dir:
            add_hyperlink(
                sheet.cell(row=row, column=7),
                item.output_dir,
                display_path(item.output_dir),
            )
    sheet.append(
        [
            "合计",
            f"{len(split_done)} 个 PDF",
            None,
            None,
            sum(item.chapter_count for item in split_done),
            sum(len(item.split_files) for item in split_done),
            None,
            None,
        ]
    )
    for cell in sheet[sheet.max_row]:
        cell.font = Font(bold=True)
    style_header(sheet)
    autofit_columns(sheet, limit=70)

    # ---------- 未拆分的pdf ----------
    other = workbook.create_sheet("未拆分的pdf")
    other.append(["序号", "PDF 文件名", "页数", "未拆分原因"])
    for position, item in enumerate(not_split, start=1):
        other.append([position, None, item.pages or None, item.note or None])
        add_hyperlink(
            other.cell(row=other.max_row, column=2), item.pdf, item.pdf.name
        )
    other.append(["合计", f"{len(not_split)} 个 PDF", None, None])
    for cell in other[other.max_row]:
        cell.font = Font(bold=True)
    style_header(other)
    autofit_columns(other, limit=70)

    workbook.properties.title = "PDF 章节拆分统计"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="按去重统计结果复制并拆分 PDF（相对路径以项目根目录为基准）",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "--stats", default=None, help="去重统计 xlsx，留空则取目录下最新一个"
    )
    parser.add_argument("--pdf-dir", default=PDF_DIR, help="去重后 PDF 存放目录")
    parser.add_argument("--split-dir", default=SPLIT_DIR, help="章节拆分结果目录")
    parser.add_argument("--level", type=int, default=DEFAULT_LEVEL, help="以书签第几层作为章节")
    parser.add_argument(
        "-j", "--jobs", type=int, default=DEFAULT_JOBS, help="并行任务数"
    )
    parser.add_argument("--password", default=None, help="PDF 打开密码")
    parser.add_argument(
        "--skip-copy",
        action="store_true",
        help="跳过复制步骤，直接拆分 pdfs/ 中已有文件",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    pdf_dir = resolve_output(args.pdf_dir)
    split_dir = resolve_output(args.split_dir)
    work_dir = Path(tempfile.mkdtemp(prefix="split_work_"))

    copy_failed: list[tuple[Path, str]] = []
    if not args.skip_copy:
        stats = resolve_output(args.stats) if args.stats else latest_stats_xlsx()
        if stats is None or not stats.is_file():
            print(f"未找到去重统计 xlsx：{stats}")
            return 1
        print(f"去重统计：{stats}")
        try:
            unique_pdfs = read_unique_pdfs(stats)
        except ImportError:
            print("缺少 openpyxl，请先安装：uv add openpyxl")
            return 1
        print(
            f"去重后 PDF：{len(unique_pdfs)} 个，复制到 {display_path(pdf_dir)} ..."
        )
        copied, copy_failed = copy_unique_pdfs(unique_pdfs, pdf_dir)
        print(f"复制完成：新增 {copied} 个，失败 {len(copy_failed)} 个")
        for source, reason in copy_failed:
            print(f"  [复制失败] {source}：{reason}")

    pdfs = list_pdfs(pdf_dir)
    if not pdfs:
        print(f"{display_path(pdf_dir)} 中没有 PDF")
        return 1

    work_dir.mkdir(parents=True, exist_ok=True)
    print(f"\n开始识别并拆分 {len(pdfs)} 个 PDF（并行 {args.jobs}）...")
    outcomes: list[SplitOutcome] = []
    with ThreadPoolExecutor(max_workers=max(1, args.jobs)) as pool:
        futures = [
            pool.submit(split_one, pdf, split_dir, work_dir, args.level, args.password)
            for pdf in pdfs
        ]
        for index, future in enumerate(futures, start=1):
            item = future.result()
            outcomes.append(item)
            status = f"拆分 {len(item.split_files)} 个" if item.split else "未拆分"
            print(
                f"  [{index}/{len(pdfs)}] [{status}] {item.pdf.name}"
                f"（{item.pages} 页）{item.note}"
            )

    outcomes.sort(key=lambda item: item.pdf.name)
    organize_pdfs(outcomes, pdf_dir)
    report = (
        resolve_output(REPORT_DIR)
        / f"split_report_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    )
    write_report(report, outcomes)

    split_done = [item for item in outcomes if item.split]
    print(
        f"\n完成：共 {len(outcomes)} 个 PDF，拆分 {len(split_done)} 个"
        f"（{sum(len(item.split_files) for item in split_done)} 个小 PDF），"
        f"未拆分 {len(outcomes) - len(split_done)} 个"
    )
    print(f"分类目录：{display_path(pdf_dir / HAS_CHAPTER_DIR)}"
          f"（{len(split_done)} 个）、"
          f"{display_path(pdf_dir / NO_CHAPTER_DIR)}"
          f"（{len(outcomes) - len(split_done)} 个）")
    print(f"拆分结果：{display_path(split_dir)}")
    print(f"统计 Excel：{report}")
    shutil.rmtree(work_dir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())

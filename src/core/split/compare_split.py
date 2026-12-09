#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
校验按章节拆分后的 PDF 是否与原 PDF 完整对应。

做法：
1. 按文件名前缀的序号排序拆分文件，按页数累加得到每个文件对应的原 PDF 页码区间；
2. 逐页比对页面尺寸、文本层，以及渲染后的像素（可覆盖插图、表格、矢量图）；
3. 汇总覆盖页数，报告未覆盖的页、错位的页、内容不一致的页。

相对路径以项目根目录为基准，与 split_by_chapter.py 保持一致。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

import pymupdf

# 允许以脚本方式直接运行（python src/core/split/compare_split.py）
sys.path.insert(0, str(Path(__file__).resolve().parent))

from split_by_chapter import (  # noqa: E402
    INPUT_PDF,
    OUTPUT_DIR,
    PROJECT_ROOT,
    display_path,
    resolve_input,
    resolve_output,
)

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import cfg  # noqa: E402

# 像素比对分辨率，越高越严格但越慢（compare.dpi）
DEFAULT_DPI = int(cfg("compare", "dpi", 100) or 100)

# 每个文件最多展示多少条不一致明细（compare.max_detail_per_file）
MAX_DETAIL_PER_FILE = int(cfg("compare", "max_detail_per_file", 5) or 5)


@dataclass
class PageCheck:
    """单页比对结果。"""

    file_page: int
    source_page: int
    size_ok: bool
    text_ok: bool
    pixel_ok: bool | None
    pixel_diff: float | None = None
    note: str = ""

    @property
    def ok(self) -> bool:
        if self.pixel_ok is False:
            return False
        return self.size_ok and self.text_ok


@dataclass
class FileCheck:
    """单个拆分文件的比对结果。"""

    path: Path
    start: int
    page_checks: list[PageCheck] = field(default_factory=list)

    @property
    def page_count(self) -> int:
        return len(self.page_checks)

    @property
    def end(self) -> int:
        return self.start + self.page_count - 1

    @property
    def ok(self) -> bool:
        return all(check.ok for check in self.page_checks)

    @property
    def bad_pages(self) -> list[PageCheck]:
        return [check for check in self.page_checks if not check.ok]


def natural_key(path: Path) -> list[tuple[int, object]]:
    """按文件名中的数字序号排序（00_、01_、…），数字按数值比较。"""

    parts = re.split(r"(\d+)", path.name)
    return [(0, int(part)) if part.isdigit() else (1, part.casefold()) for part in parts]


def rect_key(page: pymupdf.Page) -> tuple[float, float]:
    """页面显示尺寸（四舍五入到 0.1pt，容忍浮点误差）。"""

    return round(page.rect.width, 1), round(page.rect.height, 1)


def page_text(page: pymupdf.Page) -> str:
    """页面文本（压缩空白后用于比较）。"""

    return re.sub(r"\s+", " ", page.get_text("text")).strip()


def render_digest(page: pymupdf.Page, dpi: int) -> tuple[str, pymupdf.Pixmap]:
    """渲染页面并返回像素摘要（含像素尺寸）。"""

    pixmap = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
    digest = hashlib.sha256(pixmap.samples).hexdigest()
    return f"{pixmap.width}x{pixmap.height}:{digest}", pixmap


def pixel_diff_ratio(a: pymupdf.Pixmap, b: pymupdf.Pixmap) -> float:
    """两张位图不同像素的占比（0~1）。"""

    if (a.width, a.height) != (b.width, b.height):
        return 1.0

    import numpy as np

    left = np.frombuffer(a.samples, dtype=np.uint8)
    right = np.frombuffer(b.samples, dtype=np.uint8)
    if left.shape != right.shape:
        return 1.0
    return float(np.count_nonzero(left != right)) / float(left.size)


def check_file(
    original: pymupdf.Document,
    chunk: pymupdf.Document,
    path: Path,
    start: int,
    dpi: int,
    text_only: bool,
) -> FileCheck:
    """逐页比对单个拆分文件与原 PDF 的对应区间。"""

    result = FileCheck(path=path, start=start)

    for offset in range(chunk.page_count):
        source_index = start + offset
        if source_index >= original.page_count:
            result.page_checks.append(
                PageCheck(
                    file_page=offset + 1,
                    source_page=source_index,
                    size_ok=False,
                    text_ok=False,
                    pixel_ok=None,
                    note="原 PDF 已无对应页（拆分文件页数超出）",
                )
            )
            continue

        source_page = original[source_index]
        chunk_page = chunk[offset]

        size_ok = rect_key(source_page) == rect_key(chunk_page)
        text_ok = page_text(source_page) == page_text(chunk_page)

        pixel_ok: bool | None = None
        diff: float | None = None
        note = ""

        if text_only:
            if not text_ok and page_matches_next(
                original, chunk_page, source_index, text_only=True
            ):
                note = (
                    f"本页实际对应原 P{source_index + 2}，"
                    f"疑似原 P{source_index + 1} 缺失"
                )
        else:
            src_digest, src_pix = render_digest(source_page, dpi)
            dst_digest, dst_pix = render_digest(chunk_page, dpi)
            pixel_ok = src_digest == dst_digest
            if not pixel_ok:
                diff = pixel_diff_ratio(src_pix, dst_pix)
                if page_matches_next(
                    original, chunk_page, source_index, dpi=dpi, dst_digest=dst_digest
                ):
                    note = (
                        f"本页实际对应原 P{source_index + 2}，"
                        f"疑似原 P{source_index + 1} 缺失"
                    )

        result.page_checks.append(
            PageCheck(
                file_page=offset + 1,
                source_page=source_index,
                size_ok=size_ok,
                text_ok=text_ok,
                pixel_ok=pixel_ok,
                pixel_diff=diff,
                note=note,
            )
        )

    return result


def page_matches_next(
    original: pymupdf.Document,
    chunk_page: pymupdf.Page,
    source_index: int,
    text_only: bool = False,
    dpi: int = DEFAULT_DPI,
    dst_digest: str | None = None,
) -> bool:
    """判断该拆分页是否等于原 PDF 的下一页（用于识别“缺失一页”造成的错位）。"""

    next_index = source_index + 1
    if next_index >= original.page_count:
        return False

    if text_only:
        return page_text(original[next_index]) == page_text(chunk_page)

    if dst_digest is None:
        dst_digest, _ = render_digest(chunk_page, dpi)
    next_digest, _ = render_digest(original[next_index], dpi)
    return next_digest == dst_digest


def describe_check(check: PageCheck) -> str:
    """单页不一致的具体原因。"""

    if check.note:
        return check.note

    reasons: list[str] = []
    if not check.size_ok:
        reasons.append("页面尺寸不同")
    if not check.text_ok:
        reasons.append("文本内容不同")
    if check.pixel_ok is False:
        if check.pixel_diff is None:
            reasons.append("像素不同")
        else:
            reasons.append(f"像素差异 {check.pixel_diff * 100:.2f}%")
    return "、".join(reasons) or "内容不同"


def build_summary(
    original_path: Path,
    original_pages: int,
    directory: Path,
    checks: list[FileCheck],
    dpi: int,
    text_only: bool,
    passed: bool,
) -> dict:
    """汇总为可序列化的比对结果，供 Excel 报告等下游使用。"""

    files: list[dict] = []
    for check in checks:
        files.append(
            {
                "name": check.path.name,
                "start_page": check.start + 1,
                "end_page": check.end + 1 if check.page_count else None,
                "page_count": check.page_count,
                "passed": check.ok,
                "pixel_ok": all(
                    page.pixel_ok is not False for page in check.page_checks
                ),
                "text_ok": all(page.text_ok for page in check.page_checks),
                "bad_pages": [
                    {
                        "file_page": page.file_page,
                        "source_page": page.source_page + 1,
                        "reason": describe_check(page),
                    }
                    for page in check.bad_pages
                ],
            }
        )

    covered = sum(check.page_count for check in checks)
    raw_suspected = sorted(
        {
            page.source_page + 1
            for check in checks
            for page in check.page_checks
            if page.note.startswith("本页实际对应原")
        }
    )
    # 只保留错位链的起点，后续页都是同一处缺失引起的
    suspected = [
        page
        for index, page in enumerate(raw_suspected)
        if index == 0 or page != raw_suspected[index - 1] + 1
    ]

    return {
        "original": str(original_path),
        "original_pages": original_pages,
        "directory": str(directory),
        "dpi": dpi,
        "text_only": text_only,
        "passed": passed,
        "covered_pages": covered,
        "missing_pages": max(original_pages - covered, 0),
        "extra_pages": max(covered - original_pages, 0),
        "suspected_missing_pages": suspected,
        "files": files,
    }


def write_summary(path: Path, summary: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def print_report(
    original_path: Path,
    original_pages: int,
    directory: Path,
    checks: list[FileCheck],
    dpi: int,
    text_only: bool,
) -> bool:
    """打印比对结果，返回是否全部通过。"""

    covered = sum(check.page_count for check in checks)
    name_width = max(
        [len(check.path.name) for check in checks] + [len("文件名"), 12]
    )

    print(f"项目根目录：{PROJECT_ROOT}")
    print(f"原文件：{original_path}（{original_pages} 页）")
    mode = "仅文本" if text_only else f"像素 {dpi}dpi + 文本"
    print(f"拆分目录：{directory}（{len(checks)} 个 PDF，合计 {covered} 页）")
    print(f"比对方式：{mode}")
    print()

    header = (
        f"{'序号':<5}{'文件名':<{name_width}}  {'原页码':<12}{'页数':<6}"
        f"{'像素':<10}{'文本':<8}结果"
    )
    print(header)
    print("-" * len(header))

    all_ok = True
    for position, check in enumerate(checks):
        if check.page_count == 0:
            print(f"{position:<6}{check.path.name:<{name_width}}  -")
            all_ok = False
            continue

        if all(page.pixel_ok is not False for page in check.page_checks):
            pixel_label = "一致" if not text_only else "-"
        else:
            bad = sum(1 for page in check.page_checks if page.pixel_ok is False)
            pixel_label = f"{bad} 页差异"

        text_label = (
            "一致" if all(page.text_ok for page in check.page_checks) else "有差异"
        )
        pages = f"P{check.start + 1}-P{check.end + 1}"
        verdict = "通过" if check.ok else "未通过"

        print(
            f"{position:<6}{check.path.name:<{name_width}}  {pages:<12}"
            f"{check.page_count:<6}{pixel_label:<10}{text_label:<8}{verdict}"
        )

        if not check.ok:
            all_ok = False
            for page in check.bad_pages[:MAX_DETAIL_PER_FILE]:
                print(
                    f"      -> 第 {page.file_page} 页（对应原 P{page.source_page + 1}）："
                    f"{describe_check(page)}"
                )
            hidden = len(check.bad_pages) - MAX_DETAIL_PER_FILE
            if hidden > 0:
                print(f"      -> 另有 {hidden} 页不一致，未展开")

    print("-" * len(header))

    missing = original_pages - covered
    if missing > 0:
        all_ok = False
        print(f"缺失页：拆分文件合计比原 PDF 少 {missing} 页（存在未覆盖内容）")
    elif missing < 0:
        all_ok = False
        print(f"多余页：拆分文件合计比原 PDF 多 {-missing} 页")

    suspected = sorted(
        {
            page.source_page + 1
            for check in checks
            for page in check.page_checks
            if page.note.startswith("本页实际对应原")
        }
    )
    if suspected:
        all_ok = False
        # 只保留错位链的起点：后续页的错位都是同一处缺失引起的
        starts = [
            page
            for index, page in enumerate(suspected)
            if index == 0 or page != suspected[index - 1] + 1
        ]
        preview = ", ".join(f"P{page}" for page in starts[:20])
        more = " 等" if len(starts) > 20 else ""
        print(f"疑似缺失页：{preview}{more}（其后页面整体错位，由该处缺失引起）")

    if all_ok:
        print(f"结论：通过，{original_pages} 页全部覆盖且内容与原 PDF 一致")
    else:
        print("结论：未通过，请检查上面标记的文件或页面")
    return all_ok


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="比对拆分后的 PDF 与原 PDF 是否完整一致（相对路径以项目根目录为基准）",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "original",
        nargs="?",
        default=INPUT_PDF,
        help="原 PDF，相对路径优先按当前目录、其次项目根目录查找",
    )
    parser.add_argument(
        "-d",
        "--directory",
        default=OUTPUT_DIR,
        help="拆分结果目录，相对路径以项目根目录为基准",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=DEFAULT_DPI,
        help="像素比对时使用的渲染分辨率",
    )
    parser.add_argument(
        "--text-only",
        action="store_true",
        help="只比对文本层，速度更快但无法发现图片/矢量图差异",
    )
    parser.add_argument("--password", default=None, help="原 PDF 打开密码")
    parser.add_argument(
        "--json",
        default=None,
        help="把结构化比对结果写入指定 JSON 文件（相对路径以项目根目录为基准）",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    original_path = resolve_input(args.original)
    if not original_path.is_file():
        raise SystemExit(f"原 PDF 不存在：{original_path}")

    directory = resolve_output(args.directory)
    if not directory.is_dir():
        raise SystemExit(f"拆分目录不存在：{directory}")

    split_files = sorted(
        (
            path
            for path in directory.iterdir()
            if path.is_file() and path.suffix.lower() == ".pdf"
        ),
        key=natural_key,
    )
    if not split_files:
        raise SystemExit(f"拆分目录中没有 PDF：{directory}")

    try:
        original = pymupdf.open(original_path)
    except Exception as exc:
        raise SystemExit(f"无法打开原 PDF：{original_path}（{exc}）") from exc

    if original.needs_pass and not original.authenticate(args.password or ""):
        raise SystemExit("原 PDF 已加密，请通过 --password 提供打开密码")

    checks: list[FileCheck] = []
    cursor = 0
    for path in split_files:
        try:
            chunk = pymupdf.open(path)
        except Exception as exc:
            broken = FileCheck(path=path, start=cursor)
            broken.page_checks.append(
                PageCheck(1, cursor, False, False, None, note=f"无法打开：{exc}")
            )
            checks.append(broken)
            continue

        try:
            page_count = chunk.page_count
            checks.append(
                check_file(original, chunk, path, cursor, args.dpi, args.text_only)
            )
        finally:
            chunk.close()
        cursor += page_count

    passed = print_report(
        original_path,
        original.page_count,
        directory,
        checks,
        args.dpi,
        args.text_only,
    )

    if args.json:
        json_path = Path(args.json).expanduser()
        if not json_path.is_absolute():
            json_path = PROJECT_ROOT / json_path
        write_summary(
            json_path,
            build_summary(
                original_path,
                original.page_count,
                directory,
                checks,
                args.dpi,
                args.text_only,
                passed,
            ),
        )
        print(f"结构化结果已保存：{display_path(json_path)}")

    original.close()

    sys.exit(0 if passed else 1)


if __name__ == "__main__":
    main()

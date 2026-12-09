#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
批量处理流水线：导入去重 → 按章节拆分 → 逐份校验 → 生成报告。

步骤：
1. 递归遍历输入目录，先解压其中的 zip / rar（含嵌套压缩包），再找出所有 PDF；
   按文件哈希（可选按文本指纹）去重，把去重后的 PDF 移动到项目根目录的 pdfs/
   下（解压出来的 PDF 是复制，保留解压结果）；
2. 遍历 pdfs/，逐个调用 split_by_chapter.py，拆分结果放到 output/<pdf 文件名>/；
3. 逐个调用 compare_split.py 与原 PDF 逐页比对；
4. 汇总报告写入 output/batch_report_<时间戳>.txt 与同名 .xlsx（含汇总统计、
   不一致明细、原 PDF 使用位置、导入记录等工作表），每份 PDF 的完整比对结果
   另存为 output/<pdf 文件名>/compare_report.txt。

相对路径以项目根目录为基准；所有 PDF 处理均并行执行，便于在服务器上提速。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pymupdf

# 允许以脚本方式直接运行（python src/core/split/batch_split.py）
sys.path.insert(0, str(Path(__file__).resolve().parent))

from split_by_chapter import (  # noqa: E402
    PROJECT_ROOT,
    display_path,
    resolve_input,
    resolve_output,
)

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import cfg  # noqa: E402

SCRIPT_DIR = Path(__file__).resolve().parent
SPLIT_SCRIPT = SCRIPT_DIR / "split_by_chapter.py"
COMPARE_SCRIPT = SCRIPT_DIR / "compare_split.py"

# 默认输入目录（相对项目根目录；batch_split.input）
DEFAULT_INPUT = cfg("batch_split", "input", "")

# 去重后的 PDF 存放目录（相对项目根目录；batch_split.pdf_dir）
PDF_DIR = cfg("batch_split", "pdf_dir", "pdfs")

# 拆分与报告输出目录（相对项目根目录；batch_split.output_dir）
OUTPUT_DIR = cfg("batch_split", "output_dir", "output")

# 并行任务数（common.jobs 为上限）
DEFAULT_JOBS = min(os.cpu_count() or 1, int(cfg("common", "jobs", 16) or 16))

# 文本指纹去重时，文档至少需要多少字符才参与比较（避免扫描件误判为重复）
MIN_TEXT_CHARS = int(cfg("batch_split", "min_text_chars", 500) or 500)

# 支持自动解压的压缩包后缀（小写）
ARCHIVE_SUFFIXES = {".zip", ".rar"}

# PDF 后缀（统一按小写比较，兼容 Linux 上 .PDF 大写扩展名）
PDF_SUFFIXES = {".pdf"}

# 压缩包解压目录（位于 output 下；batch_split.extract_dir_name）
EXTRACT_DIR_NAME = cfg("batch_split", "extract_dir_name", "_extracted")

# 嵌套压缩包最多展开的层数（batch_split.max_archive_depth）
MAX_ARCHIVE_DEPTH = int(cfg("batch_split", "max_archive_depth", 3) or 3)


@dataclass
class ImportResult:
    """导入/去重结果。"""

    found: int = 0
    # 通过有效性检查、进入后续流程的数量
    readable: int = 0
    # (来源路径, 移入 pdfs/ 后的路径)
    moved: list[tuple[Path, Path]] = field(default_factory=list)
    # (重复文件路径, 归属的原 PDF 路径, 原因)
    duplicates: list[tuple[Path, Path | None, str]] = field(default_factory=list)
    failed: list[tuple[Path, str]] = field(default_factory=list)
    # 发现的压缩包数量
    archives_found: int = 0
    # (压缩包, 解压目录, 是否为复用的既有解压结果)
    archives: list[tuple[Path, Path, bool]] = field(default_factory=list)
    archive_failed: list[tuple[Path, str]] = field(default_factory=list)


@dataclass
class JobResult:
    """单个 PDF 的拆分 + 校验结果。"""

    pdf: Path
    output_dir: Path
    pages: int = 0
    split_ok: bool = False
    compare_ok: bool | None = None
    skipped: bool = False
    duration: float = 0.0
    note: str = ""
    split_log: str = ""
    compare_report: str = ""
    compare_data: dict | None = None


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def content_fingerprint(path: Path) -> str | None:
    """按页面文本、尺寸、插图数量和书签生成内容指纹。

    文本过少（如扫描件）时返回 None，不参与深度去重，避免误合并。
    """

    try:
        doc = pymupdf.open(path)
    except Exception:
        return None

    try:
        parts: list[str] = []
        total_text = 0
        for page in doc:
            text = re.sub(r"\s+", " ", page.get_text("text")).strip()
            total_text += len(text)
            rect = page.rect
            parts.append(
                f"{round(rect.width, 1)}x{round(rect.height, 1)}"
                f"|{len(page.get_images(full=True))}|{text}"
            )
        if total_text < MIN_TEXT_CHARS:
            return None
        parts.append(repr(doc.get_toc(simple=True)))
    finally:
        doc.close()

    return hashlib.sha256("\n".join(parts).encode("utf-8")).hexdigest()


def probe_pdf(path: Path, password: str | None) -> tuple[int, str | None]:
    """打开 PDF 做有效性检查，返回（页数, 错误信息）。"""

    try:
        doc = pymupdf.open(path)
    except Exception as exc:
        return 0, f"无法打开：{exc}"

    try:
        if doc.needs_pass and not doc.authenticate(password or ""):
            return 0, "PDF 已加密，请通过 --password 提供密码"
        if doc.page_count <= 0:
            return 0, "PDF 没有页面"
        return doc.page_count, None
    finally:
        doc.close()


def iter_files(
    root: Path,
    suffixes: set[str],
    exclude: list[Path],
    warnings: list[str] | None = None,
) -> list[Path]:
    """递归查找指定后缀的文件，跳过隐藏目录、虚拟环境与被排除目录。

    followlinks=True 便于输入目录是软链接挂载的情况；用 realpath 防止循环。
    """

    excluded = {path.resolve() for path in exclude}
    found: list[Path] = []
    visited: set[Path] = set()

    def on_error(error: OSError) -> None:
        if warnings is not None:
            warnings.append(f"{error.filename}：{error.strerror}")

    for dirpath, dirnames, filenames in os.walk(
        root, followlinks=True, onerror=on_error
    ):
        current = Path(dirpath)
        real = current.resolve()
        if real in visited:
            dirnames[:] = []
            continue
        visited.add(real)

        dirnames[:] = [
            name
            for name in dirnames
            if not name.startswith(".")
            and name not in {"__pycache__", "node_modules"}
            and (current / name).resolve() not in excluded
        ]
        found.extend(
            current / name
            for name in filenames
            if Path(name).suffix.lower() in suffixes
        )

    return sorted(found)


def iter_pdfs(
    root: Path,
    exclude: list[Path],
    warnings: list[str] | None = None,
) -> list[Path]:
    """递归查找 PDF。"""

    return iter_files(root, PDF_SUFFIXES, exclude, warnings)


def find_archives(
    root: Path,
    exclude: list[Path],
    warnings: list[str] | None = None,
) -> list[Path]:
    """递归查找 zip / rar 压缩包。"""

    return iter_files(root, ARCHIVE_SUFFIXES, exclude, warnings)


def zip_member_name(member: zipfile.ZipInfo) -> str:
    """还原 zip 成员名：未标记 UTF-8 的中文名常被按 cp437 解码。"""

    name = member.filename
    if not member.flag_bits & 0x800:
        try:
            name = name.encode("cp437").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    return name


def safe_extract_zip(path: Path, dest: Path, password: str | None) -> None:
    """解压 zip，拒绝路径穿越成员，支持统一密码。"""

    with zipfile.ZipFile(path) as archive:
        for member in archive.infolist():
            if member.is_dir():
                continue
            name = zip_member_name(member)
            if name.startswith("/") or ".." in Path(name).parts:
                continue
            target = dest / name
            target.parent.mkdir(parents=True, exist_ok=True)
            try:
                if password:
                    with archive.open(member, pwd=password.encode()) as src:
                        target.write_bytes(src.read())
                else:
                    target.write_bytes(archive.read(member))
            except RuntimeError as exc:
                raise RuntimeError(f"解压失败（可能需要密码）：{exc}") from exc


def extract_rar(path: Path, dest: Path) -> None:
    """解压 rar：依次尝试 rarfile、unar、unrar、7z、bsdtar 等可用工具。"""

    try:
        import rarfile  # 可选依赖，需配合系统 unrar
    except ImportError:
        rarfile = None

    if rarfile is not None:
        try:
            with rarfile.RarFile(path) as archive:
                archive.extractall(dest)
            return
        except Exception:
            pass

    commands = [
        ["unar", "-f", "-o", str(dest), str(path)],
        ["unrar", "x", "-o+", "-y", str(path), str(dest)],
        ["7z", "x", "-y", f"-o{dest}", str(path)],
        ["bsdtar", "-xf", str(path), "-C", str(dest)],
    ]
    attempted: list[str] = []
    for command in commands:
        if not shutil.which(command[0]):
            continue
        attempted.append(command[0])
        completed = subprocess.run(
            command,
            capture_output=True,
            text=True,
            errors="replace",
            stdin=subprocess.DEVNULL,
        )
        if completed.returncode == 0:
            return

    if attempted:
        raise RuntimeError(
            f"已尝试 {', '.join(attempted)}，均无法解压该 rar（可能加密或工具不支持）"
        )
    raise RuntimeError(
        "没有可用的 rar 解压工具：请安装 unrar / unar / 7z 之一，"
        "或 pip install rarfile"
    )


def sanitize_folder(name: str) -> str:
    """把压缩包名转成安全的目录名。"""

    cleaned = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name).strip(" .")
    return cleaned[:80] or "archive"


def archive_dest(archive_path: Path, work_dir: Path) -> Path:
    """压缩包对应的稳定解压目录（同名不同路径的压缩包互不覆盖）。"""

    digest = hashlib.sha1(str(archive_path.resolve()).encode()).hexdigest()[:8]
    return work_dir / f"{sanitize_folder(archive_path.stem)}_{digest}"


def extract_archives(
    archives: list[Path],
    work_dir: Path,
    password: str | None,
) -> tuple[list[Path], list[tuple[Path, Path, bool]], list[tuple[Path, str]]]:
    """解压压缩包（含嵌套压缩包）。

    解压结果缓存在 work_dir 下：已解压过的压缩包（存在 .done 标记）直接复用，
    重复运行不会重复解压。返回 (扫描根目录, 解压记录, 失败列表)。
    """

    roots: list[Path] = []
    done: list[tuple[Path, Path, bool]] = []
    failed: list[tuple[Path, str]] = []
    queue: list[tuple[Path, int]] = [(path, 0) for path in archives]
    visited: set[Path] = set()

    while queue:
        archive_path, depth = queue.pop(0)
        real = archive_path.resolve()
        if real in visited:
            continue
        visited.add(real)

        dest = archive_dest(archive_path, work_dir)
        marker = dest / ".done"
        reused = marker.is_file()

        if not reused:
            try:
                if dest.exists():
                    shutil.rmtree(dest)
                dest.mkdir(parents=True, exist_ok=True)
                if archive_path.suffix.lower() == ".zip":
                    safe_extract_zip(archive_path, dest, password)
                else:
                    extract_rar(archive_path, dest)
                if not any(dest.iterdir()):
                    raise RuntimeError("解压后没有内容")
                marker.write_text(
                    f"{archive_path}\n{datetime.now():%Y-%m-%d %H:%M:%S}\n",
                    encoding="utf-8",
                )
            except Exception as exc:
                failed.append((archive_path, str(exc)))
                continue

        roots.append(dest)
        done.append((archive_path, dest, reused))

        if depth + 1 < MAX_ARCHIVE_DEPTH:
            queue.extend((path, depth + 1) for path in find_archives(dest, []))

    return roots, done, failed


def pdf_files(directory: Path) -> list[Path]:
    """列出目录下的 PDF（扩展名不区分大小写，兼容 Linux）。"""

    if not directory.is_dir():
        return []
    return sorted(
        path
        for path in directory.iterdir()
        if path.is_file() and path.suffix.lower() == ".pdf"
    )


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


def import_pdfs(
    roots: list[Path],
    pdf_dir: Path,
    output_dir: Path,
    jobs: int,
    deep_dedupe: bool,
    dry_run: bool,
    password: str | None,
    warnings: list[str] | None = None,
    preserve: list[Path] | None = None,
) -> ImportResult:
    """查找、去重并把 PDF 移动到 pdfs/。

    roots 可包含解压出来的目录；preserve 下的文件改为复制，保留解压结果，
    便于重复运行与追溯压缩包来源。
    """

    result = ImportResult()
    preserved = [path.resolve() for path in (preserve or [])]

    def is_preserved(path: Path) -> bool:
        real = path.resolve()
        return any(real == root or root in real.parents for root in preserved)

    candidates: list[Path] = []
    for root in roots:
        candidates.extend(iter_pdfs(root, [pdf_dir, output_dir], warnings))
    candidates = sorted(set(candidates))
    result.found = len(candidates)
    if not candidates:
        return result

    # 先校验可读性，损坏或加密的文件不导入
    with ThreadPoolExecutor(max_workers=jobs) as pool:
        probes = list(pool.map(lambda path: probe_pdf(path, password), candidates))

    readable: list[Path] = []
    for path, (_pages, error) in zip(candidates, probes):
        if error:
            result.failed.append((path, error))
        else:
            readable.append(path)

    result.readable = len(readable)
    if not readable:
        return result

    with ThreadPoolExecutor(max_workers=jobs) as pool:
        hashes = list(pool.map(file_sha256, readable))

    if not dry_run:
        pdf_dir.mkdir(parents=True, exist_ok=True)

    known_hash: dict[str, Path] = {}
    for existing in pdf_files(pdf_dir):
        try:
            known_hash[file_sha256(existing)] = existing
        except OSError:
            continue

    fingerprint_owner: dict[str, Path] = {}
    if deep_dedupe:
        existing_files = pdf_files(pdf_dir)
        with ThreadPoolExecutor(max_workers=jobs) as pool:
            existing_fps = list(pool.map(content_fingerprint, existing_files))
        for path, fingerprint in zip(existing_files, existing_fps):
            if fingerprint:
                fingerprint_owner.setdefault(fingerprint, path)

    with ThreadPoolExecutor(max_workers=jobs) as pool:
        fingerprints = (
            list(pool.map(content_fingerprint, readable))
            if deep_dedupe
            else [None] * len(readable)
        )

    for path, digest, fingerprint in zip(readable, hashes, fingerprints):
        if digest in known_hash:
            owner = known_hash[digest]
            result.duplicates.append(
                (path, owner, f"与 {display_path(owner)} 相同")
            )
            continue

        if fingerprint and fingerprint in fingerprint_owner:
            owner = fingerprint_owner[fingerprint]
            result.duplicates.append(
                (path, owner, f"内容与 {display_path(owner)} 相同")
            )
            continue

        if dry_run:
            result.moved.append((path, pdf_dir / path.name))
            known_hash[digest] = path
            if fingerprint:
                fingerprint_owner[fingerprint] = path
            continue

        target = unique_target(pdf_dir / path.name)
        try:
            if is_preserved(path):
                shutil.copy2(str(path), str(target))
            else:
                shutil.move(str(path), str(target))
        except OSError as exc:
            result.failed.append((path, str(exc)))
            continue

        result.moved.append((path, target))
        known_hash[digest] = target
        if fingerprint:
            fingerprint_owner[fingerprint] = target

    return result


def run_script(script: Path, args: list[str]) -> tuple[int, str]:
    """调用项目内脚本，返回退出码与合并后的输出。"""

    completed = subprocess.run(
        [sys.executable, str(script), *args],
        capture_output=True,
        text=True,
        errors="replace",
    )
    return completed.returncode, (completed.stdout or "") + (completed.stderr or "")


def archive_existing(output_dir: Path) -> str:
    """已存在的拆分结果先改名备份，避免新旧文件混在一起影响比对。"""

    if not output_dir.exists():
        return ""
    if not any(output_dir.iterdir()):
        return ""

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = output_dir.with_name(f"{output_dir.name}.bak.{stamp}")
    shutil.move(str(output_dir), str(backup))
    return f"旧结果已备份为 {backup.name}"


def process_pdf(
    pdf: Path,
    output_dir: Path,
    skip_existing: bool,
    password: str | None,
) -> JobResult:
    """拆分并校验单个 PDF。"""

    started = time.monotonic()
    result = JobResult(pdf=pdf, output_dir=output_dir)

    try:
        with pymupdf.open(pdf) as doc:
            result.pages = doc.page_count
    except Exception as exc:
        result.note = f"无法打开：{exc}"
        result.duration = time.monotonic() - started
        return result

    if skip_existing and pdf_files(output_dir):
        result.skipped = True
        result.split_ok = True
        result.note = "已存在拆分结果，跳过"
        result.duration = time.monotonic() - started
        return result
    note = archive_existing(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    password_args = ["--password", password] if password else []

    code, log = run_script(
        SPLIT_SCRIPT, [str(pdf), "-o", str(output_dir), *password_args]
    )
    result.split_log = log
    (output_dir / "split_log.txt").write_text(log, encoding="utf-8")
    result.split_ok = code == 0

    if result.split_ok:
        json_path = output_dir / "compare_result.json"
        code, report = run_script(
            COMPARE_SCRIPT,
            [
                str(pdf),
                "-d",
                str(output_dir),
                "--json",
                str(json_path),
                *password_args,
            ],
        )
        result.compare_report = report
        result.compare_ok = code == 0
        (output_dir / "compare_report.txt").write_text(report, encoding="utf-8")
        result.compare_data = read_compare_json(json_path)
    else:
        result.note = "拆分失败，未执行比对"

    if note:
        result.note = f"{note}；{result.note}" if result.note else note

    result.duration = time.monotonic() - started
    return result


def read_compare_json(path: Path) -> dict | None:
    """读取比对脚本输出的结构化结果，失败时返回 None。"""

    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None


def build_report(
    input_dir: Path,
    pdf_dir: Path,
    output_dir: Path,
    imported: ImportResult,
    jobs: list[JobResult],
    started_at: datetime,
    finished_at: datetime,
) -> str:
    """生成汇总报告文本。"""

    lines: list[str] = [
        "PDF 批量拆分报告",
        "=" * 78,
        f"生成时间：{finished_at:%Y-%m-%d %H:%M:%S}",
        f"耗时总计：{(finished_at - started_at).total_seconds():.1f} 秒",
        f"项目根目录：{PROJECT_ROOT}",
        f"输入目录：{input_dir}",
        f"PDF 目录：{pdf_dir}",
        f"输出目录：{output_dir}",
        "",
        "一、压缩包与导入",
        "-" * 78,
        f"发现压缩包：{imported.archives_found}"
        f"（成功解压 {len(imported.archives)}，含嵌套展开）",
        f"发现 PDF：{imported.found}（可读 {imported.readable}）",
        f"导入成功：{len(imported.moved)}",
        f"重复跳过：{len(imported.duplicates)}",
        f"导入失败：{len(imported.failed)}",
    ]

    if imported.archives:
        lines.append("")
        lines.append("已解压：")
        lines.extend(
            f"  + {archive} -> {dest}"
            + ("（复用上次解压结果）" if reused else "")
            for archive, dest, reused in imported.archives
        )

    if imported.archive_failed:
        lines.append("")
        lines.append("压缩包解压失败：")
        lines.extend(
            f"  ! {archive}：{reason}"
            for archive, reason in imported.archive_failed
        )

    if imported.failed:
        encrypted = sum(1 for _path, reason in imported.failed if "加密" in reason)
        if encrypted:
            lines.append(
                f"  其中加密文件 {encrypted} 个：可用 --password 提供统一密码后重试"
            )

    if imported.moved:
        lines.append("")
        lines.append(f"已移动到 {pdf_dir}：")
        lines.extend(
            f"  + {target}（来自 {source}）"
            for source, target in imported.moved
        )

    if imported.duplicates:
        lines.append("")
        lines.append("重复文件（保留原文件，未移动）：")
        lines.extend(
            f"  - {path}：{reason}"
            for path, _owner, reason in imported.duplicates
        )

    if imported.failed:
        lines.append("")
        lines.append("导入失败：")
        lines.extend(
            f"  ! {path}：{reason}" for path, reason in imported.failed
        )

    lines.extend(["", "二、拆分与比对", "-" * 78])
    if not jobs:
        lines.append("（本次没有需要处理的 PDF）")
    else:
        header = (
            f"{'序号':<5}{'PDF':<34}{'页数':<6}{'拆分':<8}{'比对':<8}"
            f"{'耗时':<9}备注"
        )
        lines.append(header)
        lines.append("-" * 78)
        for position, job in enumerate(jobs, start=1):
            split_label = "跳过" if job.skipped else ("成功" if job.split_ok else "失败")
            if job.compare_ok is None:
                compare_label = "-" if job.split_ok else "未执行"
            else:
                compare_label = "一致" if job.compare_ok else "不一致"
            lines.append(
                f"{position:<6}{job.pdf.name[:32]:<34}{job.pages:<6}"
                f"{split_label:<8}{compare_label:<8}{job.duration:<9.1f}{job.note}"
            )

        failed_split = [job for job in jobs if not job.split_ok]
        failed_compare = [job for job in jobs if job.compare_ok is False]
        if failed_split:
            lines.append("")
            lines.append("拆分失败：")
            lines.extend(
                f"  ! {job.pdf.name}：{job.note or '详见 split_log.txt'}"
                for job in failed_split
            )
        if failed_compare:
            lines.append("")
            lines.append("比对未通过（完整结果见各自目录下 compare_report.txt）：")
            for job in failed_compare:
                detail = "\n".join(
                    "    " + line
                    for line in job.compare_report.strip().splitlines()[-6:]
                )
                lines.append(f"  ! {job.pdf.name} -> {display_path(job.output_dir)}")
                lines.append(detail)

    passed = [
        job
        for job in jobs
        if not job.skipped and job.split_ok and job.compare_ok is True
    ]
    lines.extend(
        [
            "",
            "三、结论",
            "-" * 78,
            f"处理 PDF：{len(jobs)}，拆分成功："
            f"{sum(1 for job in jobs if job.split_ok)}，比对通过：{len(passed)}",
        ]
    )

    ok = (
        all(job.split_ok for job in jobs)
        and all(job.compare_ok is not False for job in jobs)
        and not imported.failed
    )
    lines.append("整体结果：通过" if ok else "整体结果：存在未通过项，请检查上面的明细")
    return "\n".join(lines) + "\n"


def excel_width(text: str) -> int:
    """按中英文宽度估算显示宽度，用于设置列宽。"""

    return sum(2 if ord(char) > 127 else 1 for char in str(text))


def autofit_columns(sheet) -> None:
    from openpyxl.utils import get_column_letter

    for column in sheet.columns:
        letter = get_column_letter(column[0].column)
        width = max(excel_width(cell.value or "") for cell in column)
        sheet.column_dimensions[letter].width = min(max(10, width + 2), 60)


def style_header(sheet) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill

    fill = PatternFill("solid", fgColor="D9E1F2")
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"


def write_excel(
    path: Path,
    input_dir: Path,
    pdf_dir: Path,
    output_dir: Path,
    imported: ImportResult,
    jobs: list[JobResult],
    started_at: datetime,
    finished_at: datetime,
) -> Path | None:
    """把批量处理结果导出为 Excel（每个 PDF 一行，另附不一致明细与导入记录）。"""

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font
    except ImportError:
        print("[提示] 未安装 openpyxl，已跳过 Excel 报告（pip install openpyxl）")
        return None

    workbook = Workbook()

    # ---------- 汇总 ----------
    summary = workbook.active
    summary.title = "汇总"
    summary.append(
        [
            "序号",
            "PDF 文件名",
            "原页数",
            "分册数",
            "拆分结果",
            "比对结果",
            "覆盖页数",
            "不一致页数",
            "疑似缺失页",
            "耗时(秒)",
            "输出目录",
            "备注",
        ]
    )

    red = Font(color="C00000")
    for position, job in enumerate(jobs, start=1):
        data = job.compare_data or {}
        files = data.get("files") or []
        bad_pages = sum(len(item.get("bad_pages") or []) for item in files)
        suspected = data.get("suspected_missing_pages") or []
        missing = data.get("missing_pages")

        if job.skipped:
            split_label = "跳过"
        else:
            split_label = "成功" if job.split_ok else "失败"

        if job.skipped:
            compare_label = "跳过"
        elif job.compare_ok is None:
            compare_label = "-" if job.split_ok else "未执行"
        else:
            compare_label = "通过" if job.compare_ok else "未通过"

        row = [
            position,
            job.pdf.name,
            job.pages or None,
            len(files) or (len(pdf_files(job.output_dir)) if job.split_ok else None),
            split_label,
            compare_label,
            data.get("covered_pages"),
            bad_pages if data else None,
            "、".join(f"P{page}" for page in suspected) or None,
            round(job.duration, 1),
            display_path(job.output_dir),
            job.note or None,
        ]
        summary.append(row)

        if split_label == "失败":
            summary.cell(row=summary.max_row, column=5).font = red
        if compare_label == "未通过":
            summary.cell(row=summary.max_row, column=6).font = red
        if missing:
            summary.cell(row=summary.max_row, column=7).font = red

    style_header(summary)
    summary.auto_filter.ref = summary.dimensions
    autofit_columns(summary)

    # ---------- 不一致明细 ----------
    detail = workbook.create_sheet("不一致明细")
    detail.append(["PDF 文件名", "分册文件", "分册页码", "原页码", "不一致原因"])
    for job in jobs:
        for item in (job.compare_data or {}).get("files") or []:
            for page in item.get("bad_pages") or []:
                detail.append(
                    [
                        job.pdf.name,
                        item.get("name"),
                        page.get("file_page"),
                        page.get("source_page"),
                        page.get("reason"),
                    ]
                )
    style_header(detail)
    autofit_columns(detail)

    # ---------- 原PDF使用位置 ----------
    usage = workbook.create_sheet("原PDF使用位置")
    usage.append(["原 PDF 文件名", "原 PDF 路径", "位置类型", "位置", "说明"])
    for job in jobs:
        pdf = job.pdf
        data = job.compare_data or {}
        ranges = {
            item.get("name"): item for item in (data.get("files") or [])
        }

        usage.append(
            [
                pdf.name,
                str(pdf),
                "源文件（去重后）",
                str(pdf),
                f"{job.pages} 页",
            ]
        )

        for source, owner, reason in imported.duplicates:
            if owner is not None and owner.resolve() == pdf.resolve():
                usage.append([pdf.name, str(pdf), "重复副本（未处理）", str(source), reason])

        if job.split_ok:
            split_files = pdf_files(job.output_dir)
            usage.append(
                [
                    pdf.name,
                    str(pdf),
                    "拆分输出目录",
                    str(job.output_dir),
                    f"分册 {len(split_files)} 个",
                ]
            )
            for split_file in split_files:
                info = ranges.get(split_file.name) or {}
                if info.get("page_count"):
                    note = (
                        f"原 P{info['start_page']}-P{info['end_page']}，"
                        f"{info['page_count']} 页"
                    )
                else:
                    note = None
                usage.append([pdf.name, str(pdf), "分册文件", str(split_file), note])

            for extra, label in (
                ("split_log.txt", "拆分日志"),
                ("compare_report.txt", "比对报告"),
                ("compare_result.json", "结构化结果"),
            ):
                extra_path = job.output_dir / extra
                if extra_path.exists():
                    usage.append([pdf.name, str(pdf), label, str(extra_path), None])

    style_header(usage)
    autofit_columns(usage)

    # ---------- 导入记录 ----------
    imported_sheet = workbook.create_sheet("导入记录")
    imported_sheet.append(["处理结果", "文件路径", "来源", "说明"])
    for archive, dest, reused in imported.archives:
        imported_sheet.append(
            [
                "压缩包复用" if reused else "压缩包已解压",
                str(archive),
                None,
                f"解压到 {dest}",
            ]
        )
    for archive, reason in imported.archive_failed:
        imported_sheet.append(["压缩包解压失败", str(archive), None, reason])
    for source, target in imported.moved:
        imported_sheet.append(["已移入 pdfs/", str(target), str(source), None])
    for source, owner, reason in imported.duplicates:
        imported_sheet.append(
            ["重复跳过", str(source), str(owner) if owner else None, reason]
        )
    for source, reason in imported.failed:
        imported_sheet.append(["导入失败", str(source), None, reason])
    style_header(imported_sheet)
    autofit_columns(imported_sheet)

    # ---------- 文件属性 ----------
    workbook.properties.title = "PDF 批量拆分与比对报告"
    workbook.properties.created = finished_at
    info = workbook.create_sheet("运行信息")
    info.append(["项目", "内容"])
    info.append(["开始时间", started_at.strftime("%Y-%m-%d %H:%M:%S")])
    info.append(["结束时间", finished_at.strftime("%Y-%m-%d %H:%M:%S")])
    info.append(["耗时(秒)", round((finished_at - started_at).total_seconds(), 1)])
    info.append(["输入目录", str(input_dir)])
    info.append(["PDF 目录", display_path(pdf_dir)])
    info.append(["输出目录", display_path(output_dir)])
    info.append(["发现压缩包", imported.archives_found])
    info.append(["解压成功", len(imported.archives)])
    info.append(["解压失败", len(imported.archive_failed)])
    info.append(["发现 PDF", imported.found])
    info.append(["可读 PDF", imported.readable])
    info.append(["导入成功", len(imported.moved)])
    info.append(["重复跳过", len(imported.duplicates)])
    info.append(["导入失败", len(imported.failed)])
    info.append(["处理 PDF", len(jobs)])
    info.append(["比对通过", sum(1 for job in jobs if job.compare_ok is True)])
    info.append(["比对未通过", sum(1 for job in jobs if job.compare_ok is False)])
    style_header(info)
    autofit_columns(info)

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="批量导入、拆分并校验 PDF（相对路径以项目根目录为基准）",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
        epilog="项目根目录默认自动识别；若目录结构特殊，可用环境变量 "
        "SPLIT_PDF_ROOT 显式指定。",
    )
    parser.add_argument(
        "-i",
        "--input",
        default=DEFAULT_INPUT,
        help="待处理 PDF 所在目录，会递归查找（默认取 config.yaml 的 batch_split.input）",
    )
    parser.add_argument(
        "--pdf-dir",
        default=PDF_DIR,
        help="去重后 PDF 的存放目录",
    )
    parser.add_argument(
        "--output-dir",
        default=OUTPUT_DIR,
        help="拆分结果与报告的根目录",
    )
    parser.add_argument(
        "-j",
        "--jobs",
        type=int,
        default=DEFAULT_JOBS,
        help="并行处理的任务数",
    )
    parser.add_argument(
        "--deep-dedupe",
        action="store_true",
        help="额外按正文文本指纹去重（可发现改名后重新保存的同一文档）",
    )
    parser.add_argument(
        "--skip-existing",
        action="store_true",
        help="输出目录已有拆分结果时跳过该 PDF",
    )
    parser.add_argument(
        "--password", default=None, help="PDF 打开密码，同时用于加密的 zip"
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="只显示导入与去重计划，不移动文件、不执行拆分",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    if not args.input:
        raise SystemExit("未指定输入目录：请在 config.yaml 配置 batch_split.input，或用 -i 传入")

    input_dir = resolve_input(args.input)
    if not input_dir.is_dir():
        raise SystemExit(f"输入目录不存在：{input_dir}")

    pdf_dir = resolve_output(args.pdf_dir)
    output_dir = resolve_output(args.output_dir)
    for directory in (pdf_dir, output_dir):
        try:
            directory.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise SystemExit(f"无法创建目录 {directory}：{exc}") from exc

    started_at = datetime.now()
    print(f"项目根目录：{PROJECT_ROOT}")
    print(f"输入目录：{input_dir}")
    print(f"PDF 目录：{pdf_dir}")
    print(f"输出目录：{output_dir}")
    print(f"并行任务：{args.jobs}")
    print()

    scan_warnings: list[str] = []

    # 先解压输入目录中的 zip / rar（含嵌套），再统一遍历 PDF
    extract_dir = output_dir / EXTRACT_DIR_NAME
    archives = find_archives(
        input_dir, [pdf_dir, output_dir, extract_dir], scan_warnings
    )
    roots = [input_dir]
    done_archives: list[tuple[Path, Path]] = []
    failed_archives: list[tuple[Path, str]] = []

    if archives:
        if args.dry_run:
            print(f"发现 {len(archives)} 个压缩包（dry-run 不解压，未计入 PDF 统计）")
        else:
            print(f"发现 {len(archives)} 个压缩包，开始解压 ...")
            extracted_roots, done_archives, failed_archives = extract_archives(
                archives, extract_dir, args.password
            )
            for archive_path, dest, reused in done_archives:
                label = "复用" if reused else "解压"
                print(f"  [{label}] {archive_path.name} -> {dest}")
            for archive_path, reason in failed_archives:
                print(f"  [解压失败] {archive_path}：{reason}")
            roots.extend(extracted_roots)

    imported = import_pdfs(
        roots,
        pdf_dir,
        output_dir,
        max(1, args.jobs),
        args.deep_dedupe,
        args.dry_run,
        args.password,
        scan_warnings,
        [extract_dir],
    )
    imported.archives_found = len(archives)
    imported.archives = done_archives
    imported.archive_failed = failed_archives
    if archives:
        print(
            f"压缩包：发现 {len(archives)} 个，成功解压 {len(done_archives)} 个"
            f"（含嵌套展开），失败 {len(failed_archives)} 个"
        )
    else:
        print("压缩包：未发现 zip / rar")
    print(
        f"导入：发现 {imported.found} 个 PDF（可读 {imported.readable}），"
        f"移动 {len(imported.moved)} 个，重复 {len(imported.duplicates)} 个，"
        f"失败 {len(imported.failed)} 个"
    )
    for path, owner, reason in imported.duplicates:
        print(f"  [重复] {display_path(path)}：{reason}")
    for path, reason in imported.failed:
        print(f"  [失败] {display_path(path)}：{reason}")
    for warning in scan_warnings[:20]:
        print(f"  [无法读取] {warning}")
    if imported.found == 0:
        if args.dry_run and archives:
            print(
                f"\n[dry-run] 压缩包未解压（{len(archives)} 个），"
                "压缩包内的 PDF 未计入统计"
            )
        else:
            print(f"\n输入目录中没有找到任何 PDF：{input_dir}")
        return

    if args.dry_run:
        for source, target in imported.moved:
            print(f"  [计划移动] {display_path(source)} -> {display_path(target)}")
        print("\n[dry-run] 未移动文件，也未执行拆分")
        return

    pdfs = pdf_files(pdf_dir)
    if not pdfs:
        print("\n没有需要拆分的 PDF")
        return

    # 同名 PDF 输出目录冲突时追加序号，避免互相覆盖
    claimed: dict[str, int] = {}
    jobs_spec: list[tuple[Path, Path]] = []
    for pdf in pdfs:
        stem = pdf.stem
        count = claimed.get(stem, 0)
        claimed[stem] = count + 1
        folder = stem if count == 0 else f"{stem}_{count + 1}"
        jobs_spec.append((pdf, output_dir / folder))

    print(f"\n开始拆分并校验 {len(jobs_spec)} 个 PDF ...")
    results: list[JobResult] = []
    with ThreadPoolExecutor(max_workers=max(1, args.jobs)) as pool:
        futures = {
            pool.submit(
                process_pdf,
                pdf,
                folder,
                args.skip_existing,
                args.password,
            ): (pdf, folder)
            for pdf, folder in jobs_spec
        }
        for future in as_completed(futures):
            pdf, folder = futures[future]
            try:
                job = future.result()
            except Exception as exc:  # 单个任务异常不影响其余 PDF
                job = JobResult(
                    pdf=pdf,
                    output_dir=folder,
                    note=f"处理异常：{exc}",
                )
            results.append(job)
            split_label = "跳过" if job.skipped else ("成功" if job.split_ok else "失败")
            compare_label = (
                "-" if job.compare_ok is None else ("一致" if job.compare_ok else "不一致")
            )
            print(
                f"  [{split_label}/{compare_label}] {job.pdf.name} "
                f"({job.pages} 页, {job.duration:.1f}s) {job.note}"
            )

    results.sort(key=lambda job: (job.pdf.name, str(job.output_dir)))
    finished_at = datetime.now()

    report = build_report(
        input_dir,
        pdf_dir,
        output_dir,
        imported,
        results,
        started_at,
        finished_at,
    )
    report_path = output_dir / f"batch_report_{finished_at:%Y%m%d_%H%M%S}.txt"
    report_path.write_text(report, encoding="utf-8")

    print("\n" + report)
    print(f"报告已保存：{display_path(report_path)}")

    excel_path = write_excel(
        report_path.with_suffix(".xlsx"),
        input_dir,
        pdf_dir,
        output_dir,
        imported,
        results,
        started_at,
        finished_at,
    )
    if excel_path:
        print(f"Excel 报告已保存：{display_path(excel_path)}")

    failed = [
        job
        for job in results
        if not job.split_ok or job.compare_ok is False
    ]
    if failed or imported.failed:
        sys.exit(1)


if __name__ == "__main__":
    main()

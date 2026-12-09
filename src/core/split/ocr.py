#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
对没有文本层的 PDF 页面做 OCR（macOS Vision），供章节识别使用。

部分 PDF（如 CorelDRAW / Illustrator 导出的手册、扫描件）把文字转成了曲线或位图，
pymupdf 取不到任何文本。这里用系统自带的 Vision 框架离线识别，首次调用时把内置的
Swift 源码编译成缓存可执行文件，之后直接复用。

对外只暴露 ocr_image(path)，返回 (x0, y0, 宽度, 高度, 文本) 列表，
坐标已归一化到 0~1（原点在左上角）。
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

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

from src.config import cfg  # noqa: E402

# 编译产物缓存目录（ocr.cache_dir；相对项目根目录）
CACHE_DIR = PROJECT_ROOT / cfg("ocr", "cache_dir", "output/.cache/vision_ocr")

# 需要识别的语言（ocr.languages；繁体/简体中文 + 英文）
LANGUAGES = list(cfg("ocr", "languages", ["zh-Hant", "zh-Hans", "en-US"]) or [])

# 渲染 DPI（ocr.dpi）
DEFAULT_DPI = int(cfg("ocr", "dpi", 200) or 200)

_SWIFT_SOURCE = """
import Foundation
import Vision
import AppKit

var languages: [String] = ["zh-Hant", "zh-Hans", "en-US"]
var paths: [String] = []
for argument in CommandLine.arguments.dropFirst() {
    if argument.hasPrefix("lang=") {
        languages = String(argument.dropFirst(5)).split(separator: ",").map(String.init)
    } else {
        paths.append(argument)
    }
}

for path in paths {
    print("###\\(path)")
    guard let image = NSImage(contentsOfFile: path),
          let cg = image.cgImage(forProposedRect: nil, context: nil, hints: nil) else {
        continue
    }
    let request = VNRecognizeTextRequest()
    request.recognitionLevel = .accurate
    request.recognitionLanguages = languages
    request.usesLanguageCorrection = false
    let handler = VNImageRequestHandler(cgImage: cg, options: [:])
    try? handler.perform([request])
    for observation in (request.results ?? []) {
        guard let candidate = observation.topCandidates(1).first else { continue }
        let box = observation.boundingBox
        let text = candidate.string.replacingOccurrences(of: "\\n", with: " ")
        print(String(format: "%.5f %.5f %.5f %.5f|%@",
                     box.minX, 1 - box.maxY, box.width, box.height, text))
    }
}
"""


def _binary() -> Path | None:
    """返回可用的 Vision OCR 可执行文件，必要时编译一次并缓存。"""

    if shutil.which("swiftc") is None:
        return None

    target = CACHE_DIR / "vision_ocr"
    if target.is_file():
        return target

    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    source = CACHE_DIR / "vision_ocr.swift"
    source.write_text(_SWIFT_SOURCE, encoding="utf-8")

    completed = subprocess.run(
        ["swiftc", "-O", str(source), "-o", str(target)],
        capture_output=True,
        text=True,
    )
    if completed.returncode != 0 or not target.is_file():
        return None
    return target


def ocr_images(paths: list[Path]) -> dict[Path, list[tuple[float, float, float, float, str]]]:
    """批量识别图片，返回 {图片路径: [(x0, y0, w, h, 文本)]}。"""

    result: dict[Path, list[tuple[float, float, float, float, str]]] = {}
    binary = _binary()
    if binary is None or not paths:
        return result

    command = [str(binary), f"lang={','.join(LANGUAGES)}", *map(str, paths)]
    completed = subprocess.run(
        command, capture_output=True, text=True, errors="replace"
    )
    if completed.returncode != 0:
        return result

    current: list[tuple[float, float, float, float, str]] | None = None
    for line in completed.stdout.splitlines():
        if line.startswith("###"):
            current = result.setdefault(Path(line[3:]), [])
            continue
        if current is None or "|" not in line:
            continue
        box, text = line.split("|", 1)
        parts = box.split()
        if len(parts) != 4 or not text.strip():
            continue
        try:
            x0, y0, width, height = (float(value) for value in parts)
        except ValueError:
            continue
        current.append((x0, y0, width, height, text.strip()))

    return result


def ocr_page_images(pdf_path: Path, pages: list[int], dpi: int = DEFAULT_DPI) -> dict[int, list]:
    """渲染并识别指定的 PDF 页面，返回 {页码: [(x0, y0, w, h, 文本)]}。"""

    import pymupdf

    images: list[Path] = []
    index_map: dict[Path, int] = {}
    with tempfile.TemporaryDirectory(prefix="ocr_") as tmp:
        with pymupdf.open(pdf_path) as doc:
            for index in pages:
                if not (0 <= index < doc.page_count):
                    continue
                target = Path(tmp) / f"p{index:05d}.png"
                doc[index].get_pixmap(dpi=dpi).save(target)
                images.append(target)
                index_map[target] = index

        recognized = ocr_images(images)

    return {
        index_map[image]: lines
        for image, lines in recognized.items()
        if image in index_map
    }


def ocr_pdf_lines(
    pdf_path: Path, dpi: int = DEFAULT_DPI
) -> dict[int, list[tuple[float, float, float, float, str, float]]]:
    """识别整个 PDF，返回 {页码: [(x0, y0, x1, y1, 文本, 字号)]}。

    坐标与字号统一换算到 PDF 点（pymupdf 坐标系，原点左上、y 向下），
    结果按文件内容缓存在 output/.cache/vision_ocr 下，重复运行不再识别。
    """

    import hashlib
    import json

    import pymupdf

    digest = hashlib.md5(
        f"{pdf_path.stat().st_size}:{pdf_path.stat().st_mtime_ns}:{dpi}".encode()
    ).hexdigest()
    cache_file = CACHE_DIR / f"{digest}.json"
    if cache_file.is_file():
        try:
            raw = json.loads(cache_file.read_text(encoding="utf-8"))
            return {int(k): [tuple(item) for item in v] for k, v in raw.items()}
        except (OSError, json.JSONDecodeError, ValueError):
            pass

    with pymupdf.open(pdf_path) as doc:
        sizes = [(page.rect.width, page.rect.height) for page in doc]
        recognized = ocr_page_images(pdf_path, list(range(doc.page_count)), dpi=dpi)

    result: dict[int, list[tuple[float, float, float, float, str, float]]] = {}
    for index, lines in recognized.items():
        width, height = sizes[index]
        converted: list[tuple[float, float, float, float, str, float]] = []
        for x0, y0, w, h, text in lines:
            converted.append(
                (
                    x0 * width,
                    y0 * height,
                    (x0 + w) * width,
                    (y0 + h) * height,
                    text,
                    h * height,
                )
            )
        result[index] = converted

    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_file.write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")
    return result

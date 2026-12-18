#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按章节拆分文档的统一调用接口。

输入支持 PDF 与 Word（.docx / .docm / .doc），输出统一为 PDF，并以章节命名。

拆分策略：
1. 先用现有章节识别器（书签 / 正文标题 / 目录页 / OCR）查找真实章节；
2. 有真实章节时只保存各章节内容，封面、目录等前置内容不保存；
3. 没有真实章节时把文档逐页文本（可选页面图片）交给大模型，由模型返回
   拆分思路和每段起始页，再按该方案写出多份小 PDF。

既可作为命令行工具使用：

    python src/core/split/split_file.py 输入.pdf -o output/split

也可供流水线直接调用：

    from split_file import split_document
    result = split_document("输入.docx", "output/split")
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import tempfile
from dataclasses import replace
from pathlib import Path

import pymupdf

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from pdf_chapter import (  # noqa: E402
    DEFAULT_LEVEL,
    DEFAULT_PAGES_PER_FILE,
    OUTPUT_DIR,
    PROJECT_ROOT,
    Chapter,
    PdfDocument,
    SplitResult,
    detect_chapters,
    display_path,
    finalize_chapters,
    print_chapters,
    resolve_input,
    resolve_output,
    sanitize_filename,
    write_chapters,
    write_json_report,
)

if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import cfg, config_file  # noqa: E402
from src.llm import LLMClient, load_settings  # noqa: E402

# 保留旧调用方可能读取的默认输入配置
INPUT_PDF = cfg("split", "input_pdf", "test.pdf")

# 由 Word 实现模块处理的后缀
WORD_SUFFIXES = {".docx", ".docm", ".doc"}

# 送给大模型的正文/图片上限
MAX_TEXT_CHARS = int(cfg("llm", "max_text_chars", 12000) or 12000)
MAX_VISION_PAGES = int(cfg("llm", "max_vision_pages", 20) or 20)

LLM_SYSTEM_PROMPT = """你是文档拆分规划器。请通读给定的逐页文本和页面图片，把文档按不同内容主题拆成多份小文档。
只输出一个 JSON 对象，不要输出 Markdown 代码块或解释文字。格式如下：
{
  "idea": "一句话说明整体拆分思路",
  "segments": [
    {"start_page": 1, "title": "封面目录（跳过）", "skip": true, "reason": "封面/目录"},
    {"start_page": 5, "title": "拆机步骤", "skip": false, "reason": "正文第一主题"}
  ]
}
规则：
1. start_page 必须是 PDF 的 1 起始页码，且覆盖 1 到文档总页数；
2. segments 必须按 start_page 升序，每段描述一个新内容主题的开始；
3. 封面、目录、空白页、版权页、版本记录等前置内容标记 skip=true，不保存为小文档；
4. 正文主题标记 skip=false，至少给出 2 个 skip=false 的段落；
5. title 简短、可区分内容主题，不含斜杠等文件名非法字符；
6. reason 用一句话说明为什么从这里开始新文档。"""

SKIP_WORDS = {"是", "跳过", "skip", "true", "yes", "front", "cover", "toc"}


def _page_texts(pdf: PdfDocument) -> list[str]:
    """逐页提取文本；PdfDocument 内在文本层不足时会自动 OCR。"""

    return [
        " ".join(line.text for line in pdf.lines(index)).strip()
        for index in range(pdf.page_count)
    ]


def _build_llm_prompt(pdf: PdfDocument, texts: list[str]) -> str:
    """组装逐页文本，保留页边界并控制总长度。"""

    chunks: list[str] = []
    used = 0
    for index, text in enumerate(texts, start=1):
        head = f"=== PDF 第 {index} 页 / 共 {pdf.page_count} 页 ==="
        body = text[:1500]
        block = f"{head}\n{body or '（本页无可提取文本，请参考页面图片）'}"
        if used + len(block) > MAX_TEXT_CHARS:
            chunks.append(f"\n=== 后续页文本已截断，共 {pdf.page_count} 页 ===")
            break
        chunks.append(block)
        used += len(block)
    return "\n\n".join(
        [
            f"文档共 {pdf.page_count} 页。以下是逐页文本：",
            *chunks,
            "请按内容主题给出拆分方案，只输出 JSON。",
        ]
    )


def _render_page_images(pdf: PdfDocument, settings, limit: int) -> list[bytes]:
    """按配置渲染前若干页图片，供视觉模型检查扫描件。"""

    images: list[bytes] = []
    for index in range(min(pdf.page_count, limit)):
        page = pdf.doc[index]
        rect = page.rect
        scale = min(settings.max_edge / max(rect.width, rect.height), 2.0)
        scale = max(scale, 0.15)
        pixmap = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
        images.append(pixmap.tobytes("png"))
    return images


def _parse_llm_reply(reply: str, page_count: int) -> dict:
    """从模型回复中提取并归一化拆分方案。"""

    match = re.search(r"\{.*\}", reply, re.S)
    if not match:
        raise SystemExit("大模型回复中没有 JSON 拆分方案")
    try:
        data = json.loads(match.group(0))
    except json.JSONDecodeError as exc:
        raise SystemExit(f"大模型回复 JSON 解析失败：{exc}") from exc

    raw_segments = data.get("segments") or data.get("拆分方案") or []
    if not isinstance(raw_segments, list) or len(raw_segments) < 2:
        raise SystemExit("大模型未返回至少 2 个拆分段落")

    segments: list[dict] = []
    seen_starts: set[int] = set()
    for item in raw_segments:
        if not isinstance(item, dict):
            continue
        raw_start = item.get("start_page", item.get("start", item.get("page")))
        try:
            start = int(raw_start)
        except (TypeError, ValueError):
            continue
        if start < 1 or start > page_count or start in seen_starts:
            continue
        seen_starts.add(start)
        raw_skip = item.get("skip", False)
        skip = raw_skip is True or str(raw_skip).strip().casefold() in SKIP_WORDS
        title = str(item.get("title") or item.get("name") or f"part_{start:03d}").strip()
        segments.append(
            {
                "start_page": start,
                "title": sanitize_filename(title, 80),
                "skip": skip,
                "reason": str(item.get("reason") or "").strip()[:200],
            }
        )

    segments.sort(key=lambda item: item["start_page"])
    if not segments or segments[0]["start_page"] != 1:
        segments.insert(
            0,
            {"start_page": 1, "title": "前置内容", "skip": True, "reason": "未覆盖的前置页"},
        )
    if sum(1 for item in segments if not item["skip"]) < 2:
        raise SystemExit("大模型拆分方案中可保存的正文段落少于 2 个")
    return {"idea": str(data.get("idea") or "").strip()[:500], "segments": segments}


def _plan_with_llm(
    pdf: PdfDocument,
    *,
    llm_config: Path,
    llm_base_url: str | None,
    llm_api_key: str | None,
    llm_model: str | None,
) -> dict:
    """调用大模型检查文档并返回拆分方案。"""

    settings = load_settings(
        llm_config,
        base_url=llm_base_url,
        api_key=llm_api_key,
        model=llm_model,
    )
    if not settings.api_key or not settings.model:
        raise SystemExit(
            "未配置大模型：请在项目根目录 .env 中配置 LLM_API_KEY / LLM_MODEL，"
            "或传入 --llm-api-key / --llm-model"
        )

    texts = _page_texts(pdf)
    user_prompt = _build_llm_prompt(pdf, texts)
    images = _render_page_images(pdf, settings, MAX_VISION_PAGES) if settings.vision else []

    print(f"[大模型] 检查文档：{settings.model} @ {settings.base_url}（{len(images)} 页图片）")
    client = LLMClient(settings)
    try:
        reply = client.chat(LLM_SYSTEM_PROMPT, user_prompt, images=images, temperature=0)
    except RuntimeError as exc:
        if "IMAGE_UNSUPPORTED" not in str(exc) or not images:
            raise
        fallback_model = settings.fallback_model or settings.model
        print("[大模型] 接口不支持图片，改用纯文本重试")
        text_settings = replace(settings, model=fallback_model, vision=False)
        reply = LLMClient(text_settings).chat(
            LLM_SYSTEM_PROMPT, user_prompt, images=[], temperature=0
        )

    plan = _parse_llm_reply(reply, pdf.page_count)
    print(f"[大模型] 拆分思路：{plan['idea'] or '未提供'}")
    for item in plan["segments"]:
        label = "跳过" if item["skip"] else "保存"
        print(
            f"[大模型] P{item['start_page']} {label} {item['title']}"
            + (f"（{item['reason']}）" if item["reason"] else "")
        )
    return plan


def _chapters_from_plan(plan: dict, page_count: int) -> tuple[list[Chapter], list[int]]:
    """把模型方案转成 Chapter 列表；跳过的段落不生成小文档。"""

    segments = plan["segments"]
    chapters: list[Chapter] = []
    skipped_pages: list[int] = []
    for index, segment in enumerate(segments):
        start = segment["start_page"] - 1
        end = (
            segments[index + 1]["start_page"] - 2
            if index + 1 < len(segments)
            else page_count - 1
        )
        if end < start:
            continue
        if segment["skip"]:
            skipped_pages.extend(range(start + 1, end + 2))
            continue
        chapters.append(
            Chapter(
                title=segment["title"],
                start=start,
                end=end,
                source="llm",
                hint=segment["reason"],
            )
        )
    return chapters, skipped_pages


def _skipped_pages(chapters: list[Chapter], page_count: int) -> list[int]:
    """按实际章节范围反推未保存的页码（1 起始）。"""

    covered = {page for chapter in chapters for page in range(chapter.start, chapter.end + 1)}
    return [page + 1 for page in range(page_count) if page not in covered]


def _finish_split(
    pdf: PdfDocument,
    chapters: list[Chapter],
    *,
    method: str,
    display_source: Path,
    out_dir: Path,
    json_path: Path | None,
    dry_run: bool,
    document_format: str,
    strip_headers_footers: bool = False,
    plan: dict | None = None,
) -> SplitResult:
    """打印、写出并返回统一结果。"""

    print(f"识别方式：{method}")
    print_chapters(chapters)

    written: list[Path] = []
    if dry_run:
        print("[dry-run] 未写出文件")
    else:
        written = write_chapters(
            pdf, chapters, out_dir, strip_headers_footers=strip_headers_footers
        )
        print(f"完成：共写出 {len(written)} 个 PDF")

    skipped = _skipped_pages(chapters, pdf.page_count)
    if skipped:
        preview = ", ".join(f"P{page}" for page in skipped[:20])
        more = " 等" if len(skipped) > 20 else ""
        print(f"[跳过] 封面/目录等未保存 {len(skipped)} 页：{preview}{more}")

    if json_path:
        write_json_report(json_path, display_source, pdf.page_count, method, chapters, written)
    if plan and not dry_run:
        out_dir.mkdir(parents=True, exist_ok=True)
        plan_path = out_dir / "llm_split_plan.json"
        plan_path.write_text(
            json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        print(f"[大模型] 拆分方案已保存：{display_path(plan_path)}")

    result = SplitResult(
        display_source,
        out_dir,
        pdf.page_count,
        method,
        chapters,
        written,
        document_format,
    )
    result.skipped_pages = skipped
    result.llm_plan = plan
    return result


def _split_pdf_document(
    pdf: PdfDocument,
    out_dir: Path,
    *,
    level: int,
    pages_per_file: int,
    password: str | None,
    display_source: Path,
    json_path: Path | None,
    dry_run: bool,
    document_format: str,
    use_llm: bool,
    llm_config: Path,
    llm_base_url: str | None,
    llm_api_key: str | None,
    llm_model: str | None,
    strip_headers_footers: bool,
) -> SplitResult:
    """PDF/Word 中间 PDF 共用的拆分流程。"""

    print(f"项目根目录：{PROJECT_ROOT}")
    print(f"输入文件：{display_source}（共 {pdf.page_count} 页）")
    print(f"输出目录：{out_dir}")

    chapters, method = detect_chapters(
        pdf, level, pages_per_file, fallback=False
    )
    if chapters:
        chapters = finalize_chapters(chapters, pdf.page_count) if chapters else []
        # 封面、目录、前言统一落在 front_matter，不保存
        chapters = [chapter for chapter in chapters if chapter.source != "front"]
        if chapters:
            return _finish_split(
                pdf,
                chapters,
                method=method,
                display_source=display_source,
                out_dir=out_dir,
                json_path=json_path,
                dry_run=dry_run,
                document_format=document_format,
                strip_headers_footers=strip_headers_footers,
            )

    print("[信息] 未识别到真实章节，改用大模型规划拆分")
    if not use_llm:
        raise SystemExit("未识别到章节，且已通过 --no-llm 禁用大模型兜底")
    plan = _plan_with_llm(
        pdf,
        llm_config=llm_config,
        llm_base_url=llm_base_url,
        llm_api_key=llm_api_key,
        llm_model=llm_model,
    )
    chapters, _ = _chapters_from_plan(plan, pdf.page_count)
    return _finish_split(
        pdf,
        chapters,
        method="llm",
        display_source=display_source,
        out_dir=out_dir,
        json_path=json_path,
        dry_run=dry_run,
        document_format=document_format,
        strip_headers_footers=strip_headers_footers,
        plan=plan,
    )


def split_document(
    source: str | Path,
    output_dir: str | Path | None = None,
    *,
    level: int | None = None,
    pages_per_file: int | None = None,
    password: str | None = None,
    require_chapters: bool = False,
    dry_run: bool = False,
    json_path: str | Path | None = None,
    use_llm: bool = True,
    llm_config: str | Path | None = None,
    llm_base_url: str | None = None,
    llm_api_key: str | None = None,
    llm_model: str | None = None,
    word_engine: str = "auto",
    strip_headers_footers: bool | None = None,
) -> SplitResult:
    """拆分单个文档并返回结构化结果。

    相对路径以当前目录为基准查找输入（其次项目根目录），输出相对路径以项目
    根目录为基准。始终优先查找真实章节，没有章节时才调用大模型兜底。
    require_chapters 为兼容旧调用方保留，新逻辑无论其取值都只保存实际内容章节。
    """

    src = resolve_input(str(source))
    if not src.is_file():
        raise SystemExit(f"输入文件不存在：{src}")

    out_dir = resolve_output(str(output_dir)) if output_dir is not None else resolve_output(OUTPUT_DIR)
    report_path = resolve_output(str(json_path)) if json_path else None
    chapter_level = DEFAULT_LEVEL if level is None else level
    step = DEFAULT_PAGES_PER_FILE if pages_per_file is None else pages_per_file
    config_path = resolve_input(str(llm_config)) if llm_config else config_file()
    strip_hf = (
        bool(cfg("split", "strip_headers_footers", False))
        if strip_headers_footers is None
        else strip_headers_footers
    )

    common = dict(
        level=chapter_level,
        pages_per_file=step,
        password=password,
        display_source=src,
        json_path=report_path,
        dry_run=dry_run,
        use_llm=use_llm,
        llm_config=config_path,
        llm_base_url=llm_base_url,
        llm_api_key=llm_api_key,
        llm_model=llm_model,
        strip_headers_footers=strip_hf,
    )

    if src.suffix.lower() in WORD_SUFFIXES:
        from word_chapter import render_word_to_pdf

        with tempfile.TemporaryDirectory(prefix="split_word_") as tmp:
            intermediate = Path(tmp) / f"{src.stem}.pdf"
            print(f"[信息] Word 输入，先转换为中间 PDF：{src}")
            bookmarks = render_word_to_pdf(
                src,
                intermediate,
                chapter_level,
                engine=word_engine,
                strip_headers_footers=strip_hf,
                split_on_chapters=True,
            )
            print(f"[信息] 已写入 {bookmarks} 个章节书签")
            pdf = PdfDocument(intermediate, password)
            result = _split_pdf_document(pdf, out_dir, document_format="word", **common)

        return result

    pdf = PdfDocument(src, password)
    return _split_pdf_document(pdf, out_dir, document_format="pdf", **common)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="拆分 PDF / Word：优先按真实章节，未识别到章节时由大模型规划拆分",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "input",
        nargs="?",
        default=INPUT_PDF,
        help="输入 PDF 或 Word（.docx/.docm/.doc），相对路径优先按当前目录、其次项目根目录查找",
    )
    parser.add_argument(
        "-o",
        "--output",
        default=OUTPUT_DIR,
        help="输出目录，相对路径以项目根目录为基准",
    )
    parser.add_argument(
        "--level",
        type=int,
        default=DEFAULT_LEVEL,
        help="以书签的第几层作为章节（书签不存在该层时自动取最浅层）",
    )
    parser.add_argument(
        "--pages-per-file",
        type=int,
        default=DEFAULT_PAGES_PER_FILE,
        help="保留参数；新逻辑不会用它替代章节拆分",
    )
    parser.add_argument("--password", default=None, help="PDF 打开密码")
    parser.add_argument(
        "--require-chapters",
        action="store_true",
        help="兼容旧参数；新逻辑始终只保存真实章节或大模型规划的正文段落",
    )
    parser.add_argument(
        "--json",
        default=None,
        help="把识别结果写入该 JSON 文件（供批量脚本统计）",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="只打印章节划分结果，不写文件",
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
        default=cfg("split", "word_engine", "auto"),
        choices=("auto", "libreoffice", "story"),
        help="Word→PDF 引擎：auto 优先 LibreOffice 原生转换，story 为内置渲染",
    )
    parser.add_argument(
        "--strip-headers-footers",
        dest="strip_headers_footers",
        action="store_true",
        default=None,
        help="拆分 PDF/Word 时去掉页眉和页脚（Word 正文内容不变）",
    )
    parser.add_argument(
        "--keep-headers-footers",
        dest="strip_headers_footers",
        action="store_false",
        help="拆分 PDF/Word 时保留页眉和页脚",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    result = split_document(
        args.input,
        args.output,
        level=args.level,
        pages_per_file=args.pages_per_file,
        password=args.password,
        require_chapters=args.require_chapters,
        dry_run=args.dry_run,
        json_path=args.json,
        use_llm=not args.no_llm,
        llm_config=args.llm_config,
        llm_base_url=args.llm_base_url,
        llm_api_key=args.llm_api_key,
        llm_model=args.llm_model,
        word_engine=args.word_engine,
        strip_headers_footers=args.strip_headers_footers,
    )

    print("-" * 72)
    print(
        f"[汇总] 文件：{result.source.name} | 格式：{result.document_format} "
        f"| 识别方式：{result.method}"
    )
    print(
        f"[汇总] 页数：{result.page_count} | 章节数：{result.chapter_count} "
        f"| 写出 PDF：{len(result.written)}"
    )
    print(f"[汇总] 输出目录：{result.output_dir}")


if __name__ == "__main__":
    main()

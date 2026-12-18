#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
大模型兜底分类（按 TV / PD / MNT 分支）。

使用场景:
    上游按文件名规则分完后，未分类文件交给本脚本。本脚本完全不看文件名，
    只读取文档内容：先全文检索 service manual，命中即归入「需拆分」；未命中则通读
    全文（PDF / Word / Excel / PPT / 文本等），由大模型给出文档总结与分组依据后归类。

要点:
1. 默认只处理 TV 分支的「未分类」目录，可用 --branch 指定 MNT / PD；
   目录为空时直接退出；
2. 接口调用封装在 src/llm 包（LLMClient）：外部传入 system prompt、
   user prompt 及可选图片即可使用；连接参数（接口地址/密钥/模型）在项目根目录
   .env 中配置，非敏感参数在 src/config/config.yaml 的 llm 段，
   优先级：命令行 > 环境变量/.env > config.yaml > 内置默认；
3. 先只抽全文文本（扫描件可用 RapidOCR），在文档开头（前几页对应文本）判断 service manual，
   命中即归「需拆分」，不渲染图片、不调用模型；未命中才渲染 PDF 页面图片交给视觉模型，
   不支持图片时回退纯文本模型；两者都拿不到内容时直接标记「无法分类」；
4. 判定成功写 llm_decisions.json（键为 分支:MD5），分类流水线第 2 步直接复用；
   判定失败写 llm_failures.json，记录原因并避免反复重试；
5. 本次明细写 llm_report_<分支>_<时间>.xlsx（含文档总结与分组依据），
   仍无法分类的在「未分类」目录写「未分类统计.xlsx」。
"""

from __future__ import annotations

import argparse
import html
import json
import re
import shutil
import sys
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parents[2]  # 含 pyproject.toml 的项目根目录
for path in (SCRIPT_DIR, PROJECT_ROOT):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))

from filename_classifier import (  # noqa: E402
    BRANCHES,
    NEED_SPLIT,
    UNCLASSIFIED,
    matched_split,
)
from src.config import cfg, config_file  # noqa: E402
from src.llm import LLMClient, Settings, load_settings  # noqa: E402
from src.utils.dedup_file_stats import (  # noqa: E402
    add_hyperlink,
    autofit_columns,
    display_path,
    file_md5,
    resolve_path,
    style_header,
)

DEFAULT_OUTPUT_DIR = cfg("classify", "output_dir", "output/classified")

# 默认分支（classify.default_branch）
DEFAULT_BRANCH = cfg("classify", "default_branch", "TV")

# 大模型判定结果缓存 / 失败记录（分类流水线复用）
DECISIONS_FILE = cfg("classify", "llm_decisions_file", "llm_decisions.json")
FAILURES_FILE = cfg("classify", "llm_failures_file", "llm_failures.json")

# 配置文件（默认为包内统一配置 config.yaml）
DEFAULT_CONFIG = str(config_file())

# 送给模型的正文上限（llm.max_text_chars）
MAX_TEXT_CHARS = int(cfg("llm", "max_text_chars", 3000) or 3000)

# 视觉模型最多渲染前几页图片；全文文本不受此限制
MAX_VISION_PAGES = int(cfg("llm", "max_vision_pages", 20) or 20)

# Excel 全文抽取上限（行/列），避免超大表格拖慢分类
MAX_XLSX_ROWS = int(cfg("llm", "max_xlsx_rows", 2000) or 2000)
MAX_XLSX_COLS = int(cfg("llm", "max_xlsx_cols", 50) or 50)

# 扫描版 PDF：文本过少时尝试 OCR（需服务器安装 tesseract 与语言包）
OCR_LANGUAGES = cfg("llm", "ocr_languages", "eng+chi_sim") or "eng+chi_sim"
OCR_MIN_CHARS = int(cfg("llm", "ocr_min_chars", 50) or 50)

# service manual 只匹配文档开头（前几页）文本，避免正文后段引用误判
KEYWORD_SCAN_CHARS = int(cfg("llm", "keyword_scan_chars", 8000) or 8000)

# 排查用：打印每个文件的文本/图片抽取情况
VERBOSE = bool(cfg("llm", "verbose", False))


# 文件落位（同名不同内容时按 tag 另存）
def same_content(left: Path, right: Path) -> bool:
    try:
        if left.stat().st_size != right.stat().st_size:
            return False
        return file_md5(left) == file_md5(right)
    except OSError:
        return False


def _unique_target(directory: Path, source: Path) -> tuple[Path, str, bool]:
    candidate = directory / source.name
    renamed = False
    if candidate.exists() and not same_content(source, candidate):
        renamed = True
        index = 2
        while candidate.exists() and not same_content(source, candidate):
            candidate = directory / f"{source.stem}_{index}{source.suffix}"
            index += 1
    if candidate.exists():
        note = "同名文件内容不同，已按另存名保存" if renamed else "输出目录已有同名同内容文件，跳过复制"
        return candidate, note, False
    directory.mkdir(parents=True, exist_ok=True)
    shutil.copy2(str(source), str(candidate))
    note = "同名文件内容不同，已按另存名保存" if renamed else ""
    return candidate, note, True


def place_file(source: Path, directory: Path) -> tuple[Path, str, bool]:
    """把文件平铺复制到分类目录，返回（输出文件, 备注, 是否新复制）。"""

    candidate = directory / source.name
    if candidate.exists() and not same_content(source, candidate):
        return _unique_target(directory, source)
    if candidate.exists():
        return candidate, "输出目录已有同名同内容文件，跳过复制", False
    directory.mkdir(parents=True, exist_ok=True)
    shutil.copy2(str(source), str(candidate))
    return candidate, "", True


# 类别说明（分支规则里的 note 优先）
CATEGORY_HINTS: dict[str, str] = {
    "说明书": "整机用户说明书/用户手册，多页图文，讲安装与使用方法",
    "QSG": "快速安装指南/快速入门（Quick Start Guide），通常 1-2 页图示",
    "快速安装指南": "快速安装指南/快速入门（Quick Start Guide），通常 1-2 页图示",
    "规格表": "产品规格书/Brief Spec/参数规格表",
    "六面图": "整机外形尺寸图/六面视图（SixView），带尺寸与公差标注的工程图",
    "爆炸图": "整机或部件的爆炸分解图（Exploded View），带零件序号",
    "拆机SOP": "拆机/拆解流程与步骤（Disassembly）",
    "软体烧录SOP": "软体烧录/升级、固件烧录、主板升级、进入工厂模式、EDID 烧录",
    "烧录SOP": "固件烧录、升级、进入工厂模式的操作说明",
    "PCB线路图": "原理图/PCB 布线图/电路图/电源板图",
    "板子点位图、原理图": "板子点位图 / 原理图 / PCB 布线图",
    "Trouble Shooting故障排除": "故障现象与排查、排除流程（Troubleshooting Guide）",
    "产品宣传单页": "产品宣传海报/单页/彩页/折页等营销物料",
    "产品安装与使用场景介绍": "安装方式与使用场景讲解、产品介绍类文档",
    NEED_SPLIT: "合并的服务手册（Service Manual），包含多个功能章节，需要拆分后使用",
}

SYSTEM_PROMPT = (
    "你是显示类产品（电视 TV / 显示器 MNT / 充电器适配器 PD）售后资料分类助手。"
    "只依据文档的实际内容分类，不要依据文件名推测；"
    "从给定类别中选出最符合的一个，并给出文档总结与分组依据；"
    "确实无法判断时输出「未分类」。只输出 JSON，不要输出解释性文字。"
)


@dataclass
class Decision:
    """单个文件的判定结果。"""

    source: Path
    category: str = UNCLASSIFIED
    confidence: float = 0.0
    reason: str = ""
    md5: str = ""
    target: Path | None = None
    status: str = "未处理"
    product: str = ""
    keyword: str = ""
    method: str = "大模型"
    summary: str = ""
    basis: str = ""


@dataclass
class FileContent:
    """送给模型的素材：文本描述 + 页面图片。"""

    text: str = ""
    images: list[bytes] = field(default_factory=list)
    pages: int = 0
    note: str = ""


def rapidocr_text(images: list[bytes]) -> str:
    """纯 Python OCR（ONNX Runtime），无需系统 tesseract；未安装时返回空串。"""

    try:
        import numpy as np
        import pymupdf
        from rapidocr_onnxruntime import RapidOCR

        engine = RapidOCR()
        parts: list[str] = []
        for png in images:
            pixmap = pymupdf.Pixmap(png)
            array = np.frombuffer(pixmap.samples, dtype=np.uint8).reshape(
                pixmap.height, pixmap.width, pixmap.n
            )
            if pixmap.n == 4:
                array = array[:, :, :3]
            result, _ = engine(array)
            if result:
                parts.extend(str(item[1]) for item in result)
        return "\n".join(part for part in parts if part.strip()).strip()
    except Exception:  # 未安装或运行时缺依赖时静默降级
        return ""


def tesseract_ocr_text(document, limit: int) -> str:
    """PyMuPDF 的 OCR 通道（需系统 tesseract），失败返回空串。"""

    parts: list[str] = []
    for index in range(limit):
        try:
            textpage = document[index].get_textpage_ocr(
                language=OCR_LANGUAGES, dpi=200, full=True
            )
            parts.append(document[index].get_text(textpage=textpage).strip())
        except Exception:
            break
    return "\n".join(part for part in parts if part).strip()


def pdf_content(
    path: Path, max_edge: int, render_images: bool = True
) -> FileContent:
    """PDF：通读全文文本；文本稀疏时渲染页面图片给视觉模型。

    图片最多取 MAX_VISION_PAGES 页，避免请求过大。
    """

    import pymupdf

    content = FileContent()
    with pymupdf.open(path) as document:
        content.pages = document.page_count
        limit = document.page_count
        texts: list[str] = []
        for index in range(limit):
            texts.append(document[index].get_text().strip())
        content.text = "\n".join(text for text in texts if text).strip()

        # 扫描版 PDF 没有文本层：渲染页面后用纯 Python OCR 补文本（无需 sudo）
        need_ocr = bool(limit and len(content.text) < OCR_MIN_CHARS * limit)
        image_limit = min(limit, MAX_VISION_PAGES) if (need_ocr or render_images) else 0
        pixmaps = []
        for index in range(image_limit):
            page = document[index]
            rect = page.rect
            scale = min(max_edge / max(rect.width, rect.height), 2.0)
            scale = max(scale, 0.15)
            pixmaps.append(page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False))

        if need_ocr:
            ocr_text = rapidocr_text([pixmap.tobytes("png") for pixmap in pixmaps])
            if not ocr_text:
                ocr_text = tesseract_ocr_text(document, limit)
            if len(ocr_text) > len(content.text):
                content.text = ocr_text
                content.note = (content.note + "；" if content.note else "") + "已用 OCR 提取扫描页文本"
            else:
                content.note = (
                    (content.note + "；" if content.note else "")
                    + "OCR 不可用：请执行 uv sync 安装 rapidocr-onnxruntime，或安装 tesseract"
                )

        if render_images:
            content.images.extend(pixmap.tobytes("png") for pixmap in pixmaps)
            if image_limit < limit:
                content.note = (
                    (content.note + "；" if content.note else "")
                    + f"仅渲染前 {image_limit}/{limit} 页图片，全文文本不受限制"
                )
    return content


def docx_text(archive: zipfile.ZipFile) -> str:
    """读取 Word 正文、页眉页脚、脚注尾注中的文字。"""

    names = [
        name for name in archive.namelist()
        if re.fullmatch(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml", name)
    ]
    parts: list[str] = []
    for name in names:
        raw = archive.read(name).decode("utf-8", errors="ignore")
        parts.extend(
            html.unescape(text)
            for text in re.findall(r"<w:t[^>]*>(.*?)</w:t>", raw, re.S)
        )
    return "\n".join(part for part in parts if part.strip())


def pptx_text(archive: zipfile.ZipFile) -> str:
    """读取所有幻灯片与备注页的文字。"""

    names = sorted(
        (name for name in archive.namelist()
         if re.fullmatch(r"ppt/(slides/slide|notesSlides/notesSlide)\d+\.xml", name)),
        key=lambda name: (name.split("/")[1], int(re.findall(r"\d+", name)[0])),
    )
    parts: list[str] = []
    for name in names:
        raw = archive.read(name).decode("utf-8", errors="ignore")
        parts.extend(html.unescape(text) for text in re.findall(r"<a:t[^>]*>(.*?)</a:t>", raw, re.S))
    return "\n".join(part for part in parts if part.strip())


def xlsx_text(path: Path) -> str:
    """读取 Excel 所有 sheet 的单元格值（含数字与公式结果）。"""

    from openpyxl import load_workbook

    workbook = load_workbook(path, read_only=True, data_only=True)
    lines: list[str] = []
    try:
        for sheet in workbook.worksheets:
            lines.append(f"[{sheet.title}]")
            for row in sheet.iter_rows(
                max_row=MAX_XLSX_ROWS, max_col=MAX_XLSX_COLS, values_only=True
            ):
                values = [str(value) for value in row if value is not None]
                if values:
                    lines.append(" | ".join(values))
    finally:
        workbook.close()
    return "\n".join(lines)


def office_text(path: Path) -> str:
    """按文档格式抽取全文：Office 读 XML/单元格，纯文本格式直接解码。"""

    suffix = path.suffix.lower()
    try:
        if suffix == ".docx":
            with zipfile.ZipFile(path) as archive:
                return docx_text(archive)
        if suffix == ".pptx":
            with zipfile.ZipFile(path) as archive:
                return pptx_text(archive)
        if suffix == ".xlsx":
            return xlsx_text(path)
        if suffix in {".txt", ".md", ".csv", ".json", ".xml", ".log", ".html", ".htm"}:
            return path.read_text(encoding="utf-8", errors="ignore")
    except (zipfile.BadZipFile, OSError, ValueError):
        return ""
    return ""


def pdf_images(path: Path, max_edge: int) -> tuple[list[bytes], str]:
    """只渲染 PDF 页面图片（关键词规则不需要图片，未命中时才调用）。"""

    import pymupdf

    images: list[bytes] = []
    note = ""
    with pymupdf.open(path) as document:
        limit = min(document.page_count, MAX_VISION_PAGES)
        for index in range(limit):
            page = document[index]
            rect = page.rect
            scale = min(max_edge / max(rect.width, rect.height), 2.0)
            scale = max(scale, 0.15)
            pixmap = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
            images.append(pixmap.tobytes("png"))
        if limit < document.page_count:
            note = f"仅渲染前 {limit}/{document.page_count} 页图片，全文文本不受限制"
    return images, note


def build_content(
    path: Path, max_edge: int = 1600, render_images: bool = False,
) -> FileContent:
    """按格式准备全文素材：PDF 给全文文本＋可选页面图片，Office/文本给全文文本。"""

    suffix = path.suffix.lower()
    if suffix == ".pdf":
        try:
            return pdf_content(path, max_edge, render_images)
        except Exception as exc:  # 单个文件异常不影响整体
            return FileContent(note=f"PDF 解析失败：{exc}")
    text = office_text(path)
    if text:
        return FileContent(text=text)
    return FileContent(note=f"未抽取到文本或暂不支持的格式：{suffix or '无后缀'}")


def build_user_prompt(
    decision: Decision,
    content: FileContent,
    categories: list[str],
    hints: dict[str, str] | None = None,
    product: str = "",
) -> str:
    """组装 user prompt 文本（类别清单、文件信息、输出要求）；图片由 LLMClient 内联。"""

    hints = hints or {}
    category_text = "\n".join(
        f"- {name}：{hints.get(name) or CATEGORY_HINTS.get(name, '')}" for name in categories
    )
    info = [f"文件大小：{decision.source.stat().st_size / 1024 / 1024:.2f} MB"]
    if product:
        info.insert(0, f"产品型号：{product}")
    if content.pages:
        info.append(f"PDF 页数：{content.pages}")
    if content.text:
        info.append(f"文档全文（最多 {MAX_TEXT_CHARS} 字）：\n{content.text[:MAX_TEXT_CHARS]}")
    else:
        info.append("未能抽取文本，请依据页面图片判断文档内容与类别。")
    if content.note:
        info.append(f"抽取说明：{content.note}")

    return (
        "类别清单：\n" + category_text + "\n\n"
        "文档信息：\n" + "\n".join(info) + "\n\n"
        "请通读上面的内容后选出最符合的一个类别，并写明文档总结与分组依据。"
        "按如下 JSON 输出："
        '{"category": "类别名", "confidence": 0~1 之间的小数, '
        '"summary": "不超过80字的文档总结", "basis": "不超过40字的分组依据"}'
    )


def parse_reply(reply: str) -> tuple[str, float, str, str, str]:
    """解析模型 JSON：返回（类别, 置信度, 说明, 文档总结, 分组依据）。"""

    match = re.search(r"\{.*\}", reply, re.S)
    if not match:
        return UNCLASSIFIED, 0.0, "回复无法解析", "", ""
    try:
        data = json.loads(match.group(0))
    except json.JSONDecodeError:
        return UNCLASSIFIED, 0.0, "JSON 解析失败", "", ""
    category = str(data.get("category", "")).strip()
    try:
        confidence = float(data.get("confidence") or 0)
    except (TypeError, ValueError):
        confidence = 0.0
    summary = str(data.get("summary", "")).strip()[:200]
    basis = str(data.get("basis", "")).strip()[:120]
    reason = str(data.get("reason", "")).strip()[:60] or basis
    return category, confidence, reason, summary, basis


def load_decisions(path: Path) -> dict[str, dict]:
    if not path.is_file():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8")).get("decisions", {})
    except json.JSONDecodeError:
        return {}


def save_decisions(path: Path, decisions: dict[str, dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps({"updated": datetime.now().isoformat(timespec="seconds"), "decisions": decisions},
                   ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def load_failures(path: Path) -> dict[str, dict]:
    if not path.is_file():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8")).get("failures", {})
    except json.JSONDecodeError:
        return {}


def save_failures(path: Path, failures: dict[str, dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps({"updated": datetime.now().isoformat(timespec="seconds"), "failures": failures},
                   ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def resolve_settings(args: argparse.Namespace) -> Settings:
    return load_settings(
        resolve_path(args.config),
        base_url=args.base_url,
        api_key=args.api_key,
        model=args.model,
        vision=args.vision,
        max_edge=args.max_edge,
        timeout=args.timeout,
    )


def call_model(
    settings: Settings, user_prompt: str, images: list[bytes]
) -> tuple[str, Settings, bool]:
    """优先用多模态模型；报「不支持图片」时切到纯文本模型重试一次。

    返回（模型回复, 实际使用的配置, 是否发生回退）。
    """

    try:
        reply = LLMClient(settings).chat(SYSTEM_PROMPT, user_prompt, images=images)
        return reply, settings, False
    except RuntimeError as exc:
        if not images or "IMAGE_UNSUPPORTED" not in str(exc):
            raise
        fallback_model = settings.fallback_model or settings.model
        text_settings = Settings(
            base_url=settings.base_url,
            api_key=settings.api_key,
            model=fallback_model,
            fallback_model=settings.fallback_model,
            vision=False,
            max_edge=settings.max_edge,
            timeout=settings.timeout,
            source=settings.source,
        )
        print(f"[模型回退] {settings.model} 不支持图片，改用纯文本模型 {fallback_model}")
        reply = LLMClient(text_settings).chat(SYSTEM_PROMPT, user_prompt, images=[])
        return reply, text_settings, True


def classify_content(
    path: Path,
    settings: Settings,
    cache: dict[str, dict],
    cache_path: Path | None = None,
    cache_key: str = "",
    categories: list[str] | None = None,
    hints: dict[str, str] | None = None,
    product: str = "",
    llm_enabled: bool = True,
) -> Decision:
    """通读文档内容分类：全文命中 service manual 直接需拆分，其余由模型总结后分组。

    不读取文件名；先只抽文本并在文档开头（前几页）判断 service manual，命中即返回，不渲染图片、不调用模型；
    未命中且启用视觉时才渲染页面图片交给模型；llm_enabled=False 时未命中保持未分类。
    """

    categories = categories or []
    decision = Decision(source=path, product=product)
    decision.md5 = file_md5(path)

    # 第一步：只抽文本做关键词判断，不渲染图片、不调用模型
    content = build_content(path, settings.max_edge, render_images=False)
    opening_text = content.text[:KEYWORD_SCAN_CHARS]
    keyword = matched_split(opening_text) if opening_text else ""
    if keyword:
        return Decision(
            source=path,
            category=NEED_SPLIT,
            keyword=keyword,
            method="内容关键词规则",
            confidence=1.0,
            reason="文档开头命中 service manual",
            summary="文档开头（前几页）命中 service manual，属于合并的服务手册，需拆分后使用",
            basis=f"关键词「{keyword}」命中固定拆分列表",
            status="关键词规则判定",
            md5=decision.md5,
            product=product,
        )

    # 第二步：未命中 service manual 且需要视觉模型时才渲染页面图片
    if settings.vision and path.suffix.lower() == ".pdf":
        try:
            images, note = pdf_images(path, settings.max_edge)
            content.images = images
            if note:
                content.note = (content.note + "；" if content.note else "") + note
        except Exception as exc:
            content.note = (content.note + "；" if content.note else "") + f"页面渲染失败：{exc}"
    images = content.images if settings.vision else []
    if VERBOSE:
        print(f"  [内容诊断] {path.name}：文本 {len(content.text)} 字，图片 {len(images)} 张"
              + (f"，{content.note}" if content.note else ""))
    if not content.text and not images:
        decision.category = UNCLASSIFIED
        decision.method = "无法分类"
        decision.reason = "文档无可抽取文本，且未启用视觉/OCR"
        decision.summary = "未能从文档中抽取到文本或页面图片"
        decision.basis = "缺少可识别内容，无法依据实际内容分类"
        decision.status = "无可读内容"
        return decision

    if not llm_enabled:
        decision.status = "未启用大模型"
        decision.method = "大模型未分类"
        return decision

    user_prompt = build_user_prompt(decision, content, categories, hints, product)
    reply, used_settings, used_fallback = call_model(settings, user_prompt, images)

    category, confidence, reason, summary, basis = parse_reply(reply)
    decision.category = category
    decision.confidence = confidence
    decision.reason = reason
    decision.summary = summary
    decision.basis = basis
    method = "大模型（纯文本回退）" if used_fallback else "大模型"
    decision.method = method if category in categories else f"{method}未分类"
    key = cache_key or decision.md5
    if category in categories:
        decision.status = "已判定"
        if used_fallback:
            decision.status = f"已判定（模型回退至 {used_settings.model}）"
        cache[key] = {
            "category": category,
            "confidence": confidence,
            "reason": reason,
            "summary": summary,
            "basis": basis,
            "model": used_settings.model,
            "time": datetime.now().isoformat(timespec="seconds"),
        }
        if cache_path is not None:
            save_decisions(cache_path, cache)
    elif category and category != UNCLASSIFIED:
        decision.status = f"模型判定为「{category}」，不属于本分支类别"
    elif reason:
        decision.status = f"模型无法判定：{reason}"
    else:
        decision.status = "模型未能给出可用类别"
    return decision


def write_report(path: Path, results: list[Decision], model: str, base_url: str, branch: str) -> Path:
    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "大模型分类结果"
    sheet.append([
        "序号", "文件名", "判定类别", "判定方式", "置信度", "文档总结", "分组依据", "状态", "原文件", "分类后位置",
    ])
    for index, item in enumerate(results, start=1):
        sheet.append(
            [
                index,
                item.source.name,
                item.category,
                item.method,
                round(item.confidence, 2),
                item.summary or None,
                item.basis or None,
                item.status,
                None,
                None,
            ]
        )
        row = sheet.max_row
        add_hyperlink(sheet.cell(row=row, column=9), item.source, item.source.name, path.parent)
        if item.target is not None:
            add_hyperlink(sheet.cell(row=row, column=10), item.target, display_path(item.target), path.parent)
        sheet.cell(row=row, column=5).number_format = "0.00"
    style_header(sheet)
    autofit_columns(sheet, limit=90)
    sheet.column_dimensions["B"].width = 60
    sheet.column_dimensions["F"].width = 60
    sheet.column_dimensions["G"].width = 45
    sheet.column_dimensions["I"].width = 70
    sheet.column_dimensions["J"].width = 70

    info = workbook.create_sheet("运行信息")
    info.append(["项目", "内容"])
    info.append(["分支", branch])
    info.append(["接口地址", base_url])
    info.append(["模型", model])
    info.append(["生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    info.append(["处理文件数", len(results)])
    info.append(["成功判定", sum(1 for item in results if item.status.startswith("已移动"))])
    info.append(["无法判定", sum(1 for item in results if item.category == UNCLASSIFIED)])
    info.append(["失败", sum(1 for item in results if item.status.startswith("失败"))])
    style_header(info)
    autofit_columns(info)

    workbook.properties.title = "大模型兜底分类"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def write_unclassified_report(
    directory: Path,
    results: list[Decision],
    base_url: str = "",
    model: str = "",
    branch: str = "",
) -> Path:
    """在「未分类」目录下写统计表：仍无法分类的文件及原因。"""

    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "无法分类的文件"
    sheet.append(
        ["序号", "产品", "文件名", "MD5", "大小(MB)", "原文件", "模型判定类别", "置信度", "未分类原因"]
    )
    ordered = sorted(results, key=lambda item: (item.product, item.source.name.lower()))
    for index, item in enumerate(ordered, start=1):
        category = item.category if item.category not in ("", UNCLASSIFIED) else ""
        reason = item.status or item.reason or "未识别"
        sheet.append(
            [
                index,
                item.product or None,
                item.source.name,
                item.md5,
                round(item.source.stat().st_size / 1024 / 1024, 2),
                None,
                category or None,
                round(item.confidence, 2) if item.confidence else None,
                reason,
            ]
        )
        row = sheet.max_row
        add_hyperlink(sheet.cell(row=row, column=6), item.source, item.source.name, directory)
        if item.confidence:
            sheet.cell(row=row, column=8).number_format = "0.00"

    sheet.append(["合计", f"{len(ordered)} 个文件"])
    for cell in sheet[sheet.max_row]:
        cell.font = Font(bold=True)
    style_header(sheet)
    autofit_columns(sheet, limit=90)
    sheet.column_dimensions["C"].width = 60
    sheet.column_dimensions["F"].width = 60
    sheet.column_dimensions["I"].width = 60
    for row in sheet.iter_rows(min_row=2, max_row=sheet.max_row):
        row[8].alignment = Alignment(vertical="center", wrap_text=True)

    info = workbook.create_sheet("运行信息")
    info.append(["项目", "内容"])
    info.append(["分支", branch or "-"])
    info.append(["接口地址", base_url or "-"])
    info.append(["模型", model or "(未配置)"])
    info.append(["生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    info.append(["无法分类文件数", len(ordered)])
    info.append(["说明", "这些文件已依次经过文件名关键字规则与大模型内容判定，仍无法归入任何类别"])
    style_header(info)
    autofit_columns(info)

    workbook.properties.title = "未分类统计"
    path = directory / "未分类统计.xlsx"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="对某个分支「未分类」目录里的文件调用大模型兜底分类",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--branch", default=DEFAULT_BRANCH, choices=sorted(BRANCHES), help="产品类别分支")
    parser.add_argument("-i", "--input", default=None, help="待处理目录（默认 <分支>/未分类）")
    parser.add_argument("-o", "--output", default=DEFAULT_OUTPUT_DIR, help="分类结果根目录")
    parser.add_argument(
        "-c", "--config", default=DEFAULT_CONFIG, help="非敏感参数的配置文件（默认包内 config.yaml）"
    )
    parser.add_argument("--base-url", default=None, help="OpenAI 兼容接口地址，覆盖 .env / 环境变量")
    parser.add_argument("--api-key", default=None, help="接口密钥，覆盖 .env / 环境变量")
    parser.add_argument("--model", default=None, help="模型名，覆盖 .env / 环境变量")
    parser.add_argument(
        "--vision",
        action=argparse.BooleanOptionalAction,
        default=None,
        help="是否把页面渲染成图片发送（--vision / --no-vision）",
    )
    parser.add_argument("--max-edge", type=int, default=None, help="页面图片最长边像素")
    parser.add_argument("--timeout", type=int, default=None, help="单次请求超时秒数")
    parser.add_argument("--limit", type=int, default=0, help="只处理前 N 个文件，0 表示全部")
    parser.add_argument("--dry-run", action="store_true", help="只打印素材摘要，不调用接口、不移动文件")
    parser.add_argument("--report", default=None, help="报告 Excel 路径，留空写入分类结果目录")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    settings = resolve_settings(args)
    branch = BRANCHES[args.branch]
    categories = branch.categories + [NEED_SPLIT]
    hints = branch.hints()

    output_root = resolve_path(args.output)
    input_dir = (
        resolve_path(args.input)
        if args.input
        else output_root / branch.name / UNCLASSIFIED
    )
    if not input_dir.is_dir():
        print(f"目录不存在：{input_dir}")
        return 1

    files = sorted(
        path for path in input_dir.rglob("*")
        if path.is_file() and not path.name.startswith(".") and path.suffix.lower() != ".xlsx"
    )
    if not files:
        print(f"「{display_path(input_dir)}」为空，无需大模型兜底分类")
        return 0
    if args.limit:
        files = files[: args.limit]

    print(
        f"分支：{branch.name}   配置：{settings.source}   接口：{settings.base_url}"
        f"   模型：{settings.model or '(未配置)'}   回退：{settings.fallback_model or '同模型纯文本'}"
        f"   视觉：{'开' if settings.vision else '关'}"
    )
    if not args.dry_run and not (settings.api_key and settings.model):
        print(
            "缺少大模型配置：请在项目根目录 .env 中配置 LLM_API_KEY / LLM_MODEL，"
            "或传入 --api-key / --model"
        )
        return 1

    decisions_path = output_root / DECISIONS_FILE
    failures_path = output_root / FAILURES_FILE
    cache = load_decisions(decisions_path)
    failures = load_failures(failures_path)

    print(f"待分类文件：{len(files)} 个")
    results: list[Decision] = []
    for index, path in enumerate(files, start=1):
        try:
            relative = path.relative_to(input_dir)
            product = relative.parts[0] if len(relative.parts) > 1 else ""
        except ValueError:
            relative, product = Path(path.name), ""
        decision = Decision(source=path, product=product)
        decision.md5 = file_md5(path)
        key = f"{branch.name}:{decision.md5}"
        cached = cache.get(key)
        if cached and cached.get("category") in categories:
            decision.category = cached["category"]
            decision.confidence = float(cached.get("confidence") or 0)
            decision.reason = cached.get("reason") or ""
            decision.summary = cached.get("summary") or ""
            decision.basis = cached.get("basis") or ""
            decision.method = "大模型"

        if args.dry_run:
            content = build_content(path, settings.max_edge, settings.vision)
            prompt = build_user_prompt(decision, content, categories, hints)
            image_count = len(content.images) if settings.vision else 0
            text_len = len(prompt)
            print(
                f"  [{index}/{len(files)}] {path.name}  文本 {text_len} 字，图片 {image_count} 张，"
                f"页数 {content.pages or '-'}"
                + (f"，缓存判定 {decision.category}" if cached else "")
            )
            results.append(decision)
            continue

        if not (cached and cached.get("category") in categories):
            try:
                decision = classify_content(
                    path,
                    settings,
                    cache,
                    decisions_path,
                    cache_key=key,
                    categories=categories,
                    hints=hints,
                    product=product,
                )
            except Exception as exc:
                decision.status = f"失败：{exc}"
                results.append(decision)
                print(f"  [{index}/{len(files)}] {path.name}  → {decision.status}")
                continue

        if decision.category in categories:
            target_dir = output_root / branch.name / decision.category
            target, note, _ = place_file(path, target_dir)
            decision.target = target
            if path.exists():
                path.unlink()
            decision.status = "已移动" + (f"（{note}）" if note else "")
            print(
                f"  [{index}/{len(files)}] {path.name}  → {decision.category}"
                f"（{decision.confidence:.2f}）{decision.reason}"
            )
        else:
            failures[key] = {
                "reason": decision.status or "无法判定",
                "file": path.name,
                "branch": branch.name,
                "time": datetime.now().isoformat(timespec="seconds"),
            }
            save_failures(failures_path, failures)
            print(f"  [{index}/{len(files)}] {path.name}  → 无法分类：{decision.status}")
        results.append(decision)

    if args.dry_run:
        print("dry-run：未调用接口，未移动文件")
        return 0

    unresolved = [item for item in results if item.category not in categories]
    moved = len(results) - len(unresolved)
    print(f"\n完成：判定并移动 {moved} 个，无法分类 {len(unresolved)} 个（保留在「未分类」）")

    report = (
        resolve_path(args.report)
        if args.report
        else output_root / f"llm_report_{branch.name}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    )
    write_report(report, results, settings.model, settings.base_url, branch.name)
    print(f"明细报告：{display_path(report)}")

    if unresolved:
        detail = write_unclassified_report(
            input_dir, unresolved, settings.base_url, settings.model, branch=branch.name
        )
        print(f"未分类统计：{display_path(detail)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

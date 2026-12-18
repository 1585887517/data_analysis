#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
数据流水线：分类 → 拆分「需拆分」文档 → 对拆分结果再分类 → 提取。

前三个阶段分别复用现有调试脚本（子进程调用，单阶段失败不影响其他阶段）：
1. src/test/test_classify_pipeline.py：对源目录做第一次分类，输出 classification_results.xlsx；
2. src/test/test_split_pipeline.py：读取第一次分类表中「需拆分」的文件逐份拆分；
3. src/test/test_classify_pipeline.py：对拆分产物再分类，结果另存一份 Excel，不覆盖第一次报告；
4. 阶段 4「提取转 markdown」仍是 TODO（pending，不计入失败）。

配置：模型连接参数读 .env / 环境变量，非敏感参数读 src/config/config.yaml；
取值优先级：命令行参数 > 环境变量 / .env > config.yaml > 代码内置默认。
"""

from __future__ import annotations

import argparse
import subprocess
import sys
import time
from dataclasses import dataclass
from datetime import datetime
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

from src.config import cfg, config_file  # noqa: E402

# 各阶段调用的脚本（与现有调试入口保持一致）
CLASSIFY_SCRIPT = SCRIPT_DIR / "test" / "test_classify_pipeline.py"
SPLIT_SCRIPT = SCRIPT_DIR / "test" / "test_split_pipeline.py"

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
# 阶段 1：分类
# ---------------------------------------------------------------------------


def stage_classify(ctx: PipelineContext) -> StageResult:
    """第一次分类：调用 test_classify_pipeline.py 对源目录分类。"""

    started = time.monotonic()
    out_dir = ctx.output_dir / "classified"
    args = ["-i", str(ctx.input_dir), "-o", str(out_dir), "-j", str(ctx.jobs)]
    args.extend(llm_args(ctx))
    report = out_dir / "classification_results.xlsx"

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
    """对拆分产物再分类，结果另存 Excel，不覆盖第一次分类报告。"""

    started = time.monotonic()
    split_root = ctx.output_dir / "split"
    out_dir = ctx.output_dir / "classified_split"
    first_report = ctx.output_dir / "classified" / "classification_results.xlsx"
    final_report = out_dir / "classification_results_after_split.xlsx"
    args = ["-i", str(split_root), "-o", str(out_dir), "-j", str(ctx.jobs)]
    args.extend(llm_args(ctx))

    if ctx.dry_run:
        return StageResult(
            "再分类", True,
            f"[dry-run] 计划对 {display_path(split_root)} 再分类，另存 {display_path(final_report)}",
        )
    if not split_root.is_dir():
        return StageResult("再分类", False, f"拆分目录不存在：{display_path(split_root)}")

    code, log = run_script(CLASSIFY_SCRIPT, args)
    if code == 0:
        generated = out_dir / "classification_results.xlsx"
        if generated.is_file():
            generated.replace(final_report)
    else:
        print(log.strip()[-2000:])

    note = stage_note(code, log, final_report)
    if code == 0:
        note += f"；第一次分类：{display_path(first_report)}"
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

STAGES: list[tuple[str, object]] = [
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

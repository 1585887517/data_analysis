#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
数据流水线：按 README 的执行步骤串联 分类 → 拆分 → 拆分结果再分类 → 提取。

README 约定的流程：
1. 先执行分类（core/classification/classify_files.py，输出 Excel 报告）；
2. 再执行拆分（core/split/split_by_chapter.py，只处理「合并为一份 Service
   Manual」的 PDF，按章节拆成多个小文件）；
3. 拆分成功后，对拆分出来的小文件再做一次分类；
4. 最后执行提取（按文件格式与功能类别抽取内容，转 markdown，供 dify QA 入库）。

当前为伪代码骨架（全部代码尚未完全调试）：
- 阶段 1「分类」已对接 classify_files.py（子进程调用，可直接运行）；
- 阶段 2 的「说明书定位」、阶段 3「再分类」、阶段 4「提取转 markdown」
  以 TODO 伪代码标注，返回 pending 状态（不计入失败），待后续逐阶段替换。

配置：src/config/config.yaml 的 pipeline 段；
取值优先级：命令行参数 > config.yaml > 代码内置默认。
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

from src.config import cfg  # noqa: E402

# 各阶段调用的脚本（与本项目其他脚本一致：子进程方式调用，单个阶段异常不影响整体）
CLASSIFY_SCRIPT = SCRIPT_DIR / "core" / "classification" / "classify_files.py"
SPLIT_SCRIPT = SCRIPT_DIR / "core" / "split" / "split_by_chapter.py"

# 流水线默认输入（pipeline.input，缺省回退 classify.input）
DEFAULT_INPUT = cfg("pipeline", "input") or cfg("classify", "input", "2026-11-23")

# 流水线输出根目录（分类/拆分/提取结果都写在其下）
DEFAULT_OUTPUT_DIR = cfg("pipeline", "output_dir", "output/pipeline")

# 阶段 1 分类时是否启用大模型兜底
DEFAULT_USE_LLM = bool(cfg("pipeline", "llm", True))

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


# ---------------------------------------------------------------------------
# 阶段 1：分类
# ---------------------------------------------------------------------------


def stage_classify(ctx: PipelineContext) -> StageResult:
    """分类：调用 classify_files.py 对源目录按 TV/PD/MNT 分支分类。

    输出位于 <output_dir>/classified/：step1_result.xlsx、
    classify_report_<时间>.xlsx 与同名 .log，以及大模型的判定缓存。
    """

    started = time.monotonic()
    out_dir = ctx.output_dir / "classified"
    args = ["-i", str(ctx.input_dir), "-o", str(out_dir)]
    if not ctx.use_llm:
        args.append("--no-llm")

    if ctx.dry_run:
        return StageResult(
            "分类", True,
            f"[dry-run] 计划运行 {CLASSIFY_SCRIPT.name} {' '.join(args)}",
        )

    code, log = run_script(CLASSIFY_SCRIPT, args)
    note = log.strip().splitlines()[-1] if log.strip() else ""
    return StageResult(
        "分类", code == 0, note=note, duration=time.monotonic() - started
    )


# ---------------------------------------------------------------------------
# 阶段 2：拆分
# ---------------------------------------------------------------------------


def find_service_manuals(ctx: PipelineContext) -> list[Path]:
    """TODO（伪代码）：定位待拆分的「合并 Service Manual」PDF。

    伪代码：
    1. 读取阶段 1 的分类结果（<output_dir>/classified/step1_result.xlsx，
       或 llm_classify 落盘的分类目录）；
    2. 取出类别为「说明书」的 PDF 路径列表（即合并为一份的 Service Manual）；
    3. 返回该列表，供 stage_split 逐个拆分。
    """

    # TODO: 未实现；实现后 stage_split 即可真实运行
    return []


def stage_split(ctx: PipelineContext) -> StageResult:
    """拆分：对每个 Service Manual 调用 split_by_chapter.py 按章节拆分。

    输出位于 <output_dir>/split/<手册名>/，每个章节一个小 PDF；
    识别不到章节的手册不拆分（--require-chapters）。
    """

    started = time.monotonic()
    manuals = find_service_manuals(ctx)

    if ctx.dry_run:
        return StageResult(
            "拆分", True,
            f"[dry-run] 将拆分 {len(manuals)} 个说明书 PDF（定位逻辑 TODO）",
        )

    if not manuals:
        return StageResult(
            "拆分", False, "未定位到待拆分的说明书 PDF（find_service_manuals 待实现）",
            pending=True,
        )

    split_root = ctx.output_dir / "split"
    failed: list[str] = []
    for pdf in manuals:
        out_dir = split_root / pdf.stem
        code, log = run_script(
            SPLIT_SCRIPT, [str(pdf), "-o", str(out_dir), "--require-chapters"]
        )
        if code != 0:
            failed.append(pdf.name)

    note = f"拆分 {len(manuals)} 个手册" + (f"，失败：{'、'.join(failed)}" if failed else "")
    return StageResult(
        "拆分", not failed, note=note, duration=time.monotonic() - started
    )


# ---------------------------------------------------------------------------
# 阶段 3：拆分结果再分类
# ---------------------------------------------------------------------------


def stage_reclassify(ctx: PipelineContext) -> StageResult:
    """再分类：对拆分出的小文件再做一次分类（伪代码，待实现）。

    伪代码：
    1. 收集 <output_dir>/split/<手册名>/ 下拆分出的各章节小 PDF；
    2. 复用 core/classification 的规则（FilenameClassifier 关键字 →
       大模型兜底），按小文件的章节标题与内容判定功能类别
       （说明书/QSG/拆机SOP/软体烧录SOP/PCB线路图 等）；
    3. 结果写入 <output_dir>/classified_split_result.xlsx，
       供阶段 4 提取使用。
    """

    # TODO: 未实现
    return StageResult("再分类", False, "TODO：拆分结果再分类（伪代码见函数 docstring）", pending=True)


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
    parser.add_argument("--no-llm", action="store_true", help="阶段 1 分类不启用大模型兜底")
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

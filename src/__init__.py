def main() -> None:
    """console script 入口（pyproject 的 data-analysis 命令）：运行数据流水线。

    流程见 README：分类 → 拆分 → 拆分结果再分类 → 提取。
    """

    import sys

    from .pipeline import main as pipeline_main

    sys.exit(pipeline_main())

"""大模型接口配置：连接参数读取环境变量/.env，其他参数读取 config.yaml。

连接参数（base_url / api_key / model / fallback_model）不写入 config.yaml，
避免密钥随代码提交；取值优先级：传入参数 > 环境变量/.env > 内置默认。
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path

from src.config import dotenv_file, load_dotenv

# 未配置时的默认接口
DEFAULT_BASE_URL = "https://api.openai.com/v1"

# 单次请求超时（秒）
DEFAULT_TIMEOUT = 120

# 渲染最长边像素（llm 段的 max_edge）
DEFAULT_MAX_EDGE = 1600


@dataclass
class Settings:
    """合并后的运行配置。"""

    base_url: str
    api_key: str
    model: str
    fallback_model: str
    vision: bool
    max_edge: int
    timeout: int
    source: str = ""


def load_config(path: Path) -> dict:
    """读取 config.yaml（缺文件或缺 PyYAML 时返回空配置）。"""

    if not path.is_file():
        return {}
    try:
        import yaml
    except ImportError:
        print("未安装 PyYAML，跳过配置文件（uv add pyyaml 后可用）")
        return {}
    data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    if not isinstance(data, dict):
        print(f"配置文件格式不正确：{path}")
        return {}
    return data


def config_value(config: dict, section: str, key: str, default=None):
    part = config.get(section) or {}
    return default if part.get(key) is None else part.get(key)


def load_settings(
    config_path: Path,
    base_url: str | None = None,
    api_key: str | None = None,
    model: str | None = None,
    fallback_model: str | None = None,
    vision: bool | None = None,
    max_edge: int | None = None,
    timeout: int | None = None,
) -> Settings:
    """合并配置：传入参数 > 环境变量/.env > config.yaml（非敏感参数）> 内置默认。"""

    # 即使调用方未先导入 src.config，也确保 .env 已加载
    load_dotenv()
    config = load_config(config_path)

    resolved_url = (
        base_url
        or os.getenv("LLM_BASE_URL")
        or os.getenv("OPENAI_BASE_URL")
        or DEFAULT_BASE_URL
    )
    resolved_key = api_key or os.getenv("LLM_API_KEY") or os.getenv("OPENAI_API_KEY") or ""
    resolved_model = model or os.getenv("LLM_MODEL") or ""
    resolved_fallback = fallback_model or os.getenv("LLM_FALLBACK_MODEL") or ""

    if vision is not None:
        resolved_vision = vision
    else:
        raw_vision = config_value(config, "llm", "vision")
        resolved_vision = True if raw_vision is None else bool(raw_vision)

    env_file = dotenv_file()
    source = f"环境变量 / {env_file}" if env_file.is_file() else "环境变量"

    return Settings(
        base_url=resolved_url,
        api_key=resolved_key,
        model=resolved_model,
        fallback_model=resolved_fallback,
        vision=resolved_vision,
        max_edge=int(max_edge or config_value(config, "llm", "max_edge") or DEFAULT_MAX_EDGE),
        timeout=int(timeout or config_value(config, "llm", "timeout") or DEFAULT_TIMEOUT),
        source=source,
    )

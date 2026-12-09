"""统一配置加载：读取本目录下的 config.yaml，供各脚本获取路径与参数。

用法（各脚本头部已自动接入）::

    from src.config import cfg, config_file

    value = cfg("classify", "input", "2026-11-23")  # 段.键，缺省时用内置默认
    path = config_file()                             # 实际使用的配置文件路径

取值优先级与各脚本一致：命令行参数 > config.yaml > 代码内置默认。
配置文件位置优先级：环境变量 DATA_ANALYSIS_CONFIG > 包内 config.yaml。
"""

from __future__ import annotations

import datetime
import os
from pathlib import Path

# 配置文件所在目录（本文件所在目录）
CONFIG_DIR = Path(__file__).resolve().parent

# 默认配置文件：随包分发、与各平台源码一起部署的 config.yaml
DEFAULT_CONFIG_FILE = CONFIG_DIR / "config.yaml"

# 环境变量：显式指定其他配置文件（跨平台部署时可指向外部配置）
ENV_CONFIG_FILE = "DATA_ANALYSIS_CONFIG"


def config_file() -> Path:
    """返回实际使用的配置文件路径。"""

    override = os.getenv(ENV_CONFIG_FILE)
    if override:
        return Path(override).expanduser()
    return DEFAULT_CONFIG_FILE


def _read_yaml(path: Path) -> dict:
    """读取 YAML 配置；缺文件或缺 PyYAML 时返回空配置（用内置默认值）。"""

    if not path.is_file():
        print(f"[配置] 配置文件不存在，使用内置默认值：{path}")
        return {}
    try:
        import yaml
    except ImportError:
        print("[配置] 未安装 PyYAML，使用内置默认值（uv add pyyaml 后可用）")
        return {}
    try:
        data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except Exception as exc:  # noqa: BLE001 - 配置损坏不阻断运行
        print(f"[配置] 配置文件解析失败，使用内置默认值：{path}（{exc}）")
        return {}
    if not isinstance(data, dict):
        print(f"[配置] 配置文件格式不正确，使用内置默认值：{path}")
        return {}
    return data


# 模块导入时读取一次；各脚本的模块级常量据此初始化
CONFIG: dict = _read_yaml(config_file())


def cfg(section: str, key: str, default=None):
    """读取配置段 section 中的 key；未配置或为空时返回 default。

    YAML 未加引号的日期（如 2026-11-23）会被解析成 date 对象，这里统一转成字符串。
    """

    part = CONFIG.get(section)
    if not isinstance(part, dict):
        return default
    value = part.get(key)
    if value is None:
        return default
    if isinstance(value, (datetime.date, datetime.datetime)):
        return value.isoformat()
    return value


def section(name: str) -> dict:
    """读取整个配置段（未配置时返回空字典）。"""

    part = CONFIG.get(name)
    return part if isinstance(part, dict) else {}

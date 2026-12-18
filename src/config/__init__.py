"""统一配置加载：.env（密钥）+ 本目录下的 config.yaml（非敏感参数）。

用法（各脚本头部已自动接入）::

    from src.config import cfg, config_file

    value = cfg("classify", "input", "2026-11-23")  # 段.键，缺省时用内置默认
    path = config_file()                             # 实际使用的配置文件路径

取值优先级：命令行参数 > 环境变量 / .env > config.yaml > 代码内置默认。
模型连接参数（LLM_BASE_URL / LLM_API_KEY / LLM_MODEL / LLM_FALLBACK_MODEL）
只从环境变量或 .env 读取，不写入 config.yaml，避免密钥泄漏。
.env 位置优先级：环境变量 ENV_FILE > 从本文件向上查找到的第一个 .env。
配置文件位置优先级：环境变量 DATA_ANALYSIS_CONFIG > 包内 config.yaml。
"""

from __future__ import annotations

import datetime
import os
import re
from pathlib import Path

# 配置文件所在目录（本文件所在目录）
CONFIG_DIR = Path(__file__).resolve().parent

# 默认配置文件：随包分发、与各平台源码一起部署的 config.yaml
DEFAULT_CONFIG_FILE = CONFIG_DIR / "config.yaml"

# 环境变量：显式指定其他配置文件（跨平台部署时可指向外部配置）
ENV_CONFIG_FILE = "DATA_ANALYSIS_CONFIG"

# 环境变量：显式指定其他 .env 文件（默认使用项目根目录的 .env）
ENV_DOTENV_FILE = "ENV_FILE"


def dotenv_file() -> Path:
    """返回实际使用的 .env 路径（文件可能不存在）。"""

    override = os.getenv(ENV_DOTENV_FILE)
    if override:
        return Path(override).expanduser()
    for base in (CONFIG_DIR, *CONFIG_DIR.parents):
        candidate = base / ".env"
        if candidate.is_file():
            return candidate
    return CONFIG_DIR.parent.parent / ".env"


_VAR_PATTERN = re.compile(
    r"\$\{([A-Za-z_][A-Za-z0-9_]*)(?::-([^}]*))?\}|\$([A-Za-z_][A-Za-z0-9_]*)"
)
_ESCAPE = re.compile(r"\\([ntr\"'\\])")


def _parse_dotenv(text: str) -> dict[str, str]:
    """解析 KEY=VALUE 文本：支持 export、引号、行尾注释与 ${VAR:-默认} 引用。"""

    parsed: dict[str, str] = {}
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        if line.startswith("export "):
            line = line[len("export ") :].strip()
        if "=" not in line:
            continue
        key, value = (part.strip() for part in line.split("=", 1))
        if not key or not (key[0].isalpha() or key[0] == "_"):
            continue

        if value[:1] in ("'", '"'):
            # 找到结束引号（双引号内允许 \" 转义）；引号之后的内容视为行尾注释
            quote = value[0]
            idx = 1
            while idx < len(value):
                if quote == '"' and value[idx] == "\\" and idx + 1 < len(value):
                    idx += 2
                    continue
                if value[idx] == quote:
                    break
                idx += 1
            raw = value[1:idx]
            if quote == '"':
                raw = _ESCAPE.sub(
                    lambda m: {"n": "\n", "t": "\t", "r": "\r"}.get(m.group(1), m.group(1)), raw
                )
            value = raw
        else:
            for marker in (" #", "\t#"):
                pos = value.find(marker)
                if pos >= 0:
                    value = value[:pos].rstrip()
                    break

        def replace(match: re.Match[str]) -> str:
            name = match.group(1) or match.group(3)
            found = parsed.get(name, os.environ.get(name))
            if not found:
                found = match.group(2) or ""
            return found

        parsed[key] = _VAR_PATTERN.sub(replace, value)
    return parsed


def load_dotenv(path: Path | None = None, override: bool = False) -> dict[str, str]:
    """把 .env 中的变量写入 os.environ（默认不覆盖已有环境变量）。

    返回本次解析到的键值对；文件不存在或不可读时返回空字典，不阻断运行。
    """

    target = dotenv_file() if path is None else Path(path).expanduser()
    if not target.is_file():
        return {}
    try:
        # utf-8-sig 兼容带 BOM 的 .env
        parsed = _parse_dotenv(target.read_text(encoding="utf-8-sig"))
    except OSError as exc:
        print(f"[配置] 无法读取 .env，使用现有环境变量：{target}（{exc}）")
        return {}
    for key, value in parsed.items():
        if override or key not in os.environ:
            os.environ[key] = value
    return parsed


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


# 先加载 .env：其中可能指定 DATA_ANALYSIS_CONFIG / ENV_FILE，影响后续配置读取
load_dotenv()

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

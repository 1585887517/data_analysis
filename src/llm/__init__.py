"""大模型封装包：外部传入 system prompt / user prompt 即可调用 OpenAI 兼容接口。

    from src.llm import LLMClient, Settings, load_settings

    # 接口地址/密钥/模型从 .env 或环境变量读取，config.yaml 只放非敏感参数
    settings = load_settings(Path("src/config/config.yaml"), base_url=..., model=...)
    client = LLMClient(settings)
    reply = client.chat(system_prompt="……", user_prompt="……", images=[png_bytes])
"""

from .client import LLMClient
from .settings import Settings, load_settings

__all__ = ["LLMClient", "Settings", "load_settings"]

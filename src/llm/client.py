"""OpenAI 兼容大模型客户端：传入 system prompt、user prompt（及可选图片）即可使用。"""

from __future__ import annotations

import base64
import json
import urllib.error
import urllib.request

from .settings import Settings


class LLMClient:
    """/chat/completions 客户端封装。

    用法:
        client = LLMClient(settings)
        reply = client.chat(system_prompt="你是……", user_prompt="请……", images=[png_bytes])

    说明:
    1. user_prompt 传字符串或字符串列表（列表自动换行拼接）；
    2. images 为 PNG 字节列表，以 data URL 内联发送；
    3. 接口不支持图片时抛 IMAGE_UNSUPPORTED，由调用方切换到纯文本模型重试；
    4. 返回模型的回复文本。
    """

    def __init__(self, settings: Settings) -> None:
        self.settings = settings

    # ------------------------------------------------------------------
    # 对外主入口
    # ------------------------------------------------------------------

    def chat(
        self,
        system_prompt: str,
        user_prompt: str | list[str],
        images: list[bytes] | None = None,
        temperature: float = 0,
        timeout: int | None = None,
    ) -> str:
        """发送一次对话请求，返回回复文本；不支持图片时抛 IMAGE_UNSUPPORTED。"""

        text = user_prompt if isinstance(user_prompt, str) else "\n".join(user_prompt)
        messages = self._build_messages(system_prompt, text, images or [])
        return self._request(messages, temperature, timeout)

    # ------------------------------------------------------------------
    # 内部实现
    # ------------------------------------------------------------------

    @staticmethod
    def _build_messages(system_prompt: str, user_prompt: str, images: list[bytes]) -> list[dict]:
        """组装 messages（图片以 data URL 内联在 user content 里）。"""

        parts: list[dict] = [{"type": "text", "text": user_prompt}]
        for image in images:
            encoded = base64.b64encode(image).decode()
            parts.append(
                {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{encoded}"}}
            )
        return [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": parts},
        ]

    def _request(
        self, messages: list[dict], temperature: float, timeout: int | None
    ) -> str:
        """调用 OpenAI 兼容接口，返回回复文本。

        不支持图片时抛 IMAGE_UNSUPPORTED，由 chat() 决定是否降级重试。
        """

        settings = self.settings
        url = settings.base_url.rstrip("/") + "/chat/completions"
        payload = {
            "model": settings.model,
            "messages": messages,
            "temperature": temperature,
        }
        request = urllib.request.Request(
            url,
            data=json.dumps(payload).encode(),
            headers={
                "Content-Type": "application/json",
                "Authorization": f"Bearer {settings.api_key}",
            },
            method="POST",
        )
        try:
            with urllib.request.urlopen(request, timeout=timeout or settings.timeout) as response:
                data = json.loads(response.read().decode())
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode(errors="replace")[:500]
            if exc.code in (400, 415, 422) and "image" in detail.lower():
                raise RuntimeError(f"IMAGE_UNSUPPORTED：{detail}") from exc
            raise RuntimeError(f"HTTP {exc.code}：{detail}") from exc
        return data["choices"][0]["message"]["content"]

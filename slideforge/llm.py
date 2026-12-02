"""A tiny OpenAI-compatible chat client.

SlideForge ships as a single executable, so this module deliberately uses only
``urllib`` from the standard library — no ``openai`` package, no new dependency
and no growth of the packaged binary.

The default endpoint is Zhipu's free ``glm-4.7-flash`` model. Any OpenAI
compatible server works by pointing ``SLIDEFORGE_LLM_BASE`` at it (Ollama,
SiliconFlow, a self-hosted gateway, ...).
"""

from __future__ import annotations

import json
import os
import re
import urllib.error
import urllib.request
from dataclasses import dataclass
from typing import Any, Dict, List, Optional

DEFAULT_BASE_URL = "https://open.bigmodel.cn/api/paas/v4"
DEFAULT_MODEL = "glm-4.7-flash"

#: Tried in order when no explicit base URL is given.
ENV_KEY_NAMES = ("SLIDEFORGE_LLM_KEY", "ZHIPU_API_KEY", "ZHIPUAI_API_KEY")


class LlmError(RuntimeError):
    """Anything that went wrong while talking to the model."""


@dataclass
class LlmConfig:
    api_key: str
    base_url: str = DEFAULT_BASE_URL
    model: str = DEFAULT_MODEL
    timeout: float = 60.0

    @classmethod
    def from_env(cls) -> Optional["LlmConfig"]:
        key = ""
        for name in ENV_KEY_NAMES:
            key = (os.environ.get(name) or "").strip()
            if key:
                break
        if not key:
            return None
        return cls(
            api_key=key,
            base_url=(os.environ.get("SLIDEFORGE_LLM_BASE") or DEFAULT_BASE_URL).strip(),
            model=(os.environ.get("SLIDEFORGE_LLM_MODEL") or DEFAULT_MODEL).strip(),
        )


def _endpoint(base_url: str) -> str:
    base = base_url.rstrip("/")
    if base.endswith("/chat/completions"):
        return base
    return base + "/chat/completions"


def _error_message(payload: Any) -> str:
    if isinstance(payload, dict):
        err = payload.get("error")
        if isinstance(err, dict):
            return str(err.get("message") or err.get("code") or err)
        if err:
            return str(err)
        if payload.get("message"):
            return str(payload["message"])
    return ""


def chat(
    config: LlmConfig,
    messages: List[Dict[str, str]],
    *,
    temperature: float = 0.2,
    max_tokens: int = 1600,
    json_mode: bool = False,
) -> str:
    """Send one chat completion and return the assistant text."""
    body: Dict[str, Any] = {
        "model": config.model,
        "messages": messages,
        "temperature": temperature,
        "max_tokens": max_tokens,
        "stream": False,
    }
    if json_mode:
        body["response_format"] = {"type": "json_object"}

    request = urllib.request.Request(
        _endpoint(config.base_url),
        data=json.dumps(body, ensure_ascii=False).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "Authorization": "Bearer " + config.api_key,
            "Accept": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=config.timeout) as response:
            raw = response.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as exc:  # 401 / 429 / 5xx
        detail = exc.read().decode("utf-8", "replace")[:400]
        try:
            detail = _error_message(json.loads(detail)) or detail
        except Exception:  # noqa: BLE001 - the body may not be JSON at all
            pass
        raise LlmError(f"模型接口返回 {exc.code}：{detail}") from exc
    except urllib.error.URLError as exc:
        raise LlmError(f"连不上模型接口（{config.base_url}）：{exc.reason}") from exc
    except TimeoutError as exc:
        raise LlmError(f"模型接口超时（{config.timeout:.0f}s）") from exc

    try:
        payload = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise LlmError("模型返回的不是 JSON：" + raw[:200]) from exc

    choices = payload.get("choices") or []
    if not choices:
        raise LlmError("模型没有返回内容：" + (_error_message(payload) or raw[:200]))
    message = choices[0].get("message") or {}
    text = message.get("content")
    if isinstance(text, list):  # some gateways return content parts
        text = "".join(str(part.get("text", "")) for part in text if isinstance(part, dict))
    return (text or "").strip()


_JSON_BLOCK = re.compile(r"\{.*\}", re.S)


def parse_json_reply(text: str) -> Any:
    """Best-effort JSON out of a model reply (fences, prose around it, ...)."""
    cleaned = text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```[a-zA-Z]*\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        pass
    match = _JSON_BLOCK.search(cleaned)
    if match:
        try:
            return json.loads(match.group(0))
        except json.JSONDecodeError:
            pass
    raise LlmError("模型返回的格式无法解析：" + text[:200])

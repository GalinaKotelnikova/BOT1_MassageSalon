from __future__ import annotations

import json
import logging
import time
from typing import Any

import requests


logger = logging.getLogger(__name__)


class LLMError(RuntimeError):
    """Безопасная ошибка обращения к ProxyAPI."""


class ProxyAPIClient:
    """Минимальный клиент OpenAI-совместимого API ProxyAPI."""

    def __init__(
        self,
        *,
        base_url: str,
        api_key: str,
        model: str,
        timeout: int = 90,
        max_retries: int = 3,
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.url = f"{self.base_url}/chat/completions"
        self.model = model
        self.timeout = timeout
        self.max_retries = max_retries
        self._session = requests.Session()
        self._session.headers.update(
            {
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
                "Accept": "application/json",
                "User-Agent": "MilanaVK/1.0",
            }
        )

    def close(self) -> None:
        self._session.close()

    def chat(
        self,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]] | None = None,
        *,
        max_tokens: int = 900,
    ) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "model": self.model,
            "messages": messages,
            "max_tokens": max_tokens,
        }
        if tools:
            payload["tools"] = tools
            payload["tool_choice"] = "auto"

        last_error = "неизвестная ошибка"
        for attempt in range(self.max_retries + 1):
            try:
                response = self._session.post(
                    self.url,
                    json=payload,
                    timeout=(10, self.timeout),
                )
            except requests.RequestException as exc:
                last_error = "сетевая ошибка"
                logger.warning("ProxyAPI network error: %s", type(exc).__name__)
                if attempt < self.max_retries:
                    time.sleep(min(2**attempt, 8))
                    continue
                raise LLMError("Не удалось связаться с ProxyAPI.") from exc

            if response.status_code == 200:
                return self._extract_message(response)

            # Некоторые модели OpenAI требуют max_completion_tokens вместо max_tokens.
            if response.status_code == 400 and "max_tokens" in response.text and "max_tokens" in payload:
                payload["max_completion_tokens"] = payload.pop("max_tokens")
                continue

            # Некоторые reasoning-модели не принимают temperature.
            if response.status_code == 400 and "temperature" in response.text and "temperature" in payload:
                payload.pop("temperature", None)
                continue

            if response.status_code in {408, 409, 425, 429, 500, 502, 503, 504}:
                last_error = f"HTTP {response.status_code}"
                retry_after = response.headers.get("Retry-After")
                delay = min(2**attempt, 15)
                if retry_after and retry_after.isdigit():
                    delay = min(int(retry_after), 30)
                logger.warning("ProxyAPI temporary error HTTP %s", response.status_code)
                if attempt < self.max_retries:
                    time.sleep(delay)
                    continue
                raise LLMError(f"ProxyAPI временно недоступен ({last_error}).")

            detail = self._safe_error_detail(response)
            logger.error("ProxyAPI error HTTP %s: %s", response.status_code, detail)
            raise LLMError(f"ProxyAPI вернул ошибку HTTP {response.status_code}.")

        raise LLMError(f"ProxyAPI не ответил: {last_error}.")

    @staticmethod
    def _extract_message(response: requests.Response) -> dict[str, Any]:
        try:
            data = response.json()
            message = data["choices"][0]["message"]
        except (ValueError, KeyError, IndexError, TypeError) as exc:
            raise LLMError("ProxyAPI вернул неожиданный формат ответа.") from exc
        if not isinstance(message, dict):
            raise LLMError("ProxyAPI вернул пустое сообщение.")
        if message.get("content") is None and not message.get("tool_calls"):
            message["content"] = ""
        return message

    @staticmethod
    def _safe_error_detail(response: requests.Response) -> str:
        try:
            data = response.json()
            error = data.get("error", {})
            if isinstance(error, dict):
                message = str(error.get("message") or "")
            else:
                message = str(error)
            return message[:300].replace("\n", " ")
        except (ValueError, TypeError):
            return response.text[:300].replace("\n", " ")


def dumps_tool_result(result: Any) -> str:
    return json.dumps(result, ensure_ascii=False, separators=(",", ":"))

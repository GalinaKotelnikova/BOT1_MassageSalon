from __future__ import annotations

import json
import logging
import re
import secrets
import time
from typing import Any

import requests

from .security import is_safe_long_poll_url


logger = logging.getLogger(__name__)

VK_API_ROOT = "https://api.vk.com/method/"
MAX_MESSAGE_LEN = 3900


class VKError(RuntimeError):
    def __init__(self, message: str, code: int | None = None) -> None:
        super().__init__(message)
        self.code = code


class VKClient:
    def __init__(
        self,
        *,
        token: str,
        group_id: int,
        api_version: str = "5.199",
        timeout: int = 30,
    ) -> None:
        self.token = token
        self.group_id = int(group_id)
        self.api_version = api_version
        self.timeout = timeout
        self._session = requests.Session()
        self._session.headers.update({"User-Agent": "MilanaVK/1.0"})

    def close(self) -> None:
        self._session.close()

    # ------------------------------------------------------------------ API
    def call(self, method: str, params: dict[str, Any] | None = None, timeout: int | None = None) -> Any:
        data = dict(params or {})
        data["access_token"] = self.token
        data["v"] = self.api_version
        try:
            response = self._session.post(
                VK_API_ROOT + method,
                data=data,
                timeout=timeout or self.timeout,
                allow_redirects=False,
            )
        except requests.RequestException as exc:
            raise VKError("Не удалось связаться с API ВКонтакте.") from exc

        if response.status_code != 200:
            raise VKError(f"ВКонтакте вернул HTTP {response.status_code}.")

        try:
            payload = response.json()
        except ValueError as exc:
            raise VKError("ВКонтакте вернул некорректный JSON.") from exc

        if "error" in payload:
            error = payload.get("error") or {}
            code = int(error.get("error_code") or 0)
            message = str(error.get("error_msg") or "Ошибка VK API")[:300]
            raise VKError(message, code=code)
        if "response" not in payload:
            raise VKError("ВКонтакте не вернул поле response.")
        return payload["response"]

    # ------------------------------------------------------------------ Long Poll
    def get_long_poll_server(self) -> dict[str, Any]:
        response = self.call("groups.getLongPollServer", {"group_id": self.group_id})
        if not isinstance(response, dict) or not all(key in response for key in ("server", "key", "ts")):
            raise VKError("ВКонтакте вернул неполные данные Long Poll.")
        server = str(response["server"])
        if not is_safe_long_poll_url(server):
            raise VKError("ВКонтакте вернул недопустимый адрес Long Poll.")
        return response

    def long_poll(self, server: str, key: str, ts: str, wait: int = 25) -> dict[str, Any]:
        if not is_safe_long_poll_url(server):
            raise VKError("Недопустимый адрес Long Poll.")
        try:
            response = self._session.get(
                server,
                params={"act": "a_check", "key": key, "ts": ts, "wait": wait},
                timeout=wait + 15,
                allow_redirects=False,
            )
        except requests.RequestException as exc:
            raise VKError("Long Poll соединение прервано.") from exc
        if response.status_code != 200:
            raise VKError(f"Long Poll вернул HTTP {response.status_code}.")
        try:
            payload = response.json()
        except ValueError as exc:
            raise VKError("Long Poll вернул некорректный JSON.") from exc
        if not isinstance(payload, dict):
            raise VKError("Long Poll вернул неожиданный ответ.")
        return payload

    # ------------------------------------------------------------------ Messages
    def send_message(
        self,
        peer_id: int,
        text: str,
        *,
        keyboard: dict[str, Any] | None = None,
    ) -> list[Any]:
        text = (text or "").strip()
        if not text:
            return []
        results: list[Any] = []
        for chunk in split_text(text):
            params: dict[str, Any] = {
                "peer_id": int(peer_id),
                "message": chunk,
                "random_id": secrets.randbelow(2**31),
                "disable_mentions": 1,
            }
            if keyboard:
                params["keyboard"] = json.dumps(keyboard, ensure_ascii=False, separators=(",", ":"))
            results.append(self.call("messages.send", params))
        return results

    def set_activity(self, peer_id: int, activity_type: str = "typing") -> None:
        try:
            self.call(
                "messages.setActivity",
                {
                    "peer_id": int(peer_id),
                    "group_id": self.group_id,
                    "type": activity_type,
                },
                timeout=10,
            )
        except VKError:
            # Индикатор набора не критичен для работы бота.
            logger.debug("Не удалось отправить typing activity")


def split_text(text: str, limit: int = MAX_MESSAGE_LEN) -> list[str]:
    text = (text or "").strip()
    if not text:
        return []
    if len(text) <= limit:
        return [text]

    chunks: list[str] = []
    current = ""
    # Сначала пробуем резать по абзацам, затем по строкам и предложениям.
    parts = re.split(r"(\n{2,})", text)
    for part in parts:
        if not part:
            continue
        if len(current) + len(part) <= limit:
            current += part
            continue
        if current:
            chunks.append(current.strip())
            current = ""
        if len(part) <= limit:
            current = part
            continue
        for sentence in re.split(r"(?<=[.!?])\s+", part):
            if len(current) + len(sentence) + 1 <= limit:
                current = (current + " " + sentence).strip()
            else:
                if current:
                    chunks.append(current.strip())
                current = sentence
                while len(current) > limit:
                    chunks.append(current[:limit].strip())
                    current = current[limit:]
    if current.strip():
        chunks.append(current.strip())
    return [chunk for chunk in chunks if chunk]

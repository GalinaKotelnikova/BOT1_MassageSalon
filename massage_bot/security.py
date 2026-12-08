from __future__ import annotations

import hashlib
import re
from datetime import datetime
from urllib.parse import urlparse


_CONTROL_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_ZERO_WIDTH = re.compile(r"[\u200b-\u200f\u202a-\u202e\u2060\ufeff]")
_PHONE_DIGITS = re.compile(r"\D+")
_MULTI_NEWLINE = re.compile(r"\n{3,}")


def sanitize_text(value: object, max_chars: int = 2000) -> str:
    """Убирает управляющие символы и ограничивает длину."""
    if value is None:
        return ""
    text = str(value)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = _CONTROL_CHARS.sub("", text)
    text = _ZERO_WIDTH.sub("", text)
    text = _MULTI_NEWLINE.sub("\n\n", text).strip()
    if len(text) > max_chars:
        text = text[: max_chars - 1].rstrip() + "…"
    return text


def normalize_phone(raw: object) -> str | None:
    """Приводит российский номер к виду +7XXXXXXXXXX. Возвращает None, если номер неверный."""
    if raw is None:
        return None
    digits = _PHONE_DIGITS.sub("", str(raw))
    if len(digits) == 10:
        # Клиент часто пишет номер без +7: 9XX XXX-XX-XX.
        if not digits.startswith("9"):
            return None
        digits = "7" + digits
    elif len(digits) == 11:
        if digits.startswith("8"):
            # 8XXXXXXXXXX -> +7XXXXXXXXXX
            digits = "7" + digits[1:]
        elif not digits.startswith("7"):
            return None
    else:
        return None
    # Не принимаем очевидно мусорные номера вроде +70000000000.
    if len(set(digits[1:])) <= 2:
        return None
    return "+" + digits


def mask_phone(phone: str | None) -> str:
    if not phone:
        return "—"
    digits = _PHONE_DIGITS.sub("", str(phone))
    if len(digits) < 6:
        return "—"
    return f"+{digits[0]} *** ***-{digits[-4:-2]}-{digits[-2:]}"


def mask_secret(secret: str, visible: int = 4) -> str:
    if not secret:
        return "—"
    if len(secret) <= visible * 2:
        return "*" * len(secret)
    return f"{secret[:visible]}…{secret[-visible:]}"


def hash_identifier(value: object) -> str:
    """Короткий хеш для логов: не раскрывает ID пользователя."""
    return hashlib.sha256(str(value).encode("utf-8")).hexdigest()[:12]


def safe_excel_text(value: object, max_chars: int = 32000) -> str:
    """Текст для ячейки Excel без управляющих символов и с ограничением длины."""
    text = sanitize_text(value, max_chars=max_chars)
    return text.replace("\x00", "")


def is_formula_like(value: str) -> bool:
    return bool(value) and value[0] in "=+-@"


def is_safe_long_poll_url(url: str) -> bool:
    """Разрешает только HTTPS-адреса VK. Защита от SSRF при подмене ответа API."""
    try:
        parsed = urlparse(url)
    except ValueError:
        return False
    if parsed.scheme != "https":
        return False
    if parsed.username or parsed.password:
        return False
    if parsed.port not in (None, 443):
        return False
    host = (parsed.hostname or "").lower()
    return host == "vk.com" or host.endswith(".vk.com") or host == "vk.me" or host.endswith(".vk.me")


def parse_iso_datetime(value: str, tz) -> datetime | None:
    """Парсит ISO-дату и, если нет часового пояса, считает её локальной."""
    try:
        parsed = datetime.fromisoformat(str(value).strip().replace("Z", "+00:00"))
    except (TypeError, ValueError):
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=tz)
    return parsed

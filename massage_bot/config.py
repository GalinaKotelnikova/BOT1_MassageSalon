from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from dotenv import load_dotenv

PROJECT_ROOT = Path(__file__).resolve().parent.parent
load_dotenv(PROJECT_ROOT / ".env")


class ConfigError(RuntimeError):
    """Ошибка конфигурации. Сообщение безопасно показывать администратору."""


def _env(name: str, default: str = "") -> str:
    return (os.getenv(name) or default).strip()


def _env_int(name: str, default: int | None = None) -> int | None:
    raw = _env(name)
    if not raw:
        return default
    try:
        return int(raw)
    except ValueError as exc:
        raise ConfigError(f"{name} должен быть целым числом") from exc


def _required(name: str, label: str) -> str:
    value = _env(name)
    if not value or value.lower() in {"changeme", "your_token_here", "xxx"}:
        raise ConfigError(f"Не заполнено: {label} ({name})")
    return value


@dataclass(frozen=True)
class Settings:
    vk_group_token: str
    vk_group_id: int
    vk_api_version: str
    vk_admin_peer_id: int | None

    proxyapi_key: str
    proxyapi_base_url: str
    proxyapi_model: str
    proxyapi_timeout: int

    data_dir: Path
    excel_file: Path
    system_prompt_file: Path
    knowledge_file: Path

    max_user_messages_per_minute: int
    max_user_messages_per_day: int
    max_input_chars: int
    log_level: str
    studio_tz: ZoneInfo


def load_settings() -> Settings:
    token = _required("VK_GROUP_TOKEN", "ключ доступа сообщества ВКонтакте")
    group_id = _env_int("VK_GROUP_ID")
    if not group_id or group_id <= 0:
        raise ConfigError("Не заполнен или неверен VK_GROUP_ID (числовой ID сообщества)")

    proxy_key = _required("PROXYAPI_KEY", "ключ ProxyAPI")
    base_url = _env("PROXYAPI_BASE_URL", "https://api.proxyapi.ru/openai/v1").rstrip("/")
    if not base_url.startswith("https://"):
        raise ConfigError("PROXYAPI_BASE_URL должен начинаться с https://")

    model = _env("PROXYAPI_MODEL", "gpt-5.4-nano")
    if not model:
        raise ConfigError("Не заполнен PROXYAPI_MODEL")

    timeout = _env_int("PROXYAPI_TIMEOUT", 90) or 90
    if timeout < 10 or timeout > 300:
        raise ConfigError("PROXYAPI_TIMEOUT должен быть от 10 до 300 секунд")

    data_dir = Path(_env("DATA_DIR", "./data")).expanduser()
    if not data_dir.is_absolute():
        data_dir = PROJECT_ROOT / data_dir
    data_dir = data_dir.resolve()
    data_dir.mkdir(parents=True, exist_ok=True)

    excel_raw = _env("EXCEL_FILE")
    excel_file = Path(excel_raw).expanduser() if excel_raw else data_dir / "MILANA_CRM.xlsx"
    if not excel_file.is_absolute():
        excel_file = PROJECT_ROOT / excel_file
    excel_file = excel_file.resolve()
    excel_file.parent.mkdir(parents=True, exist_ok=True)

    def _project_path(name: str, default: str) -> Path:
        raw = _env(name, default)
        path = Path(raw).expanduser()
        if not path.is_absolute():
            path = PROJECT_ROOT / path
        return path.resolve()

    system_prompt_file = _project_path("SYSTEM_PROMPT_FILE", "./SYSTEM_PROMPT_MILANA.md")
    knowledge_file = _project_path("KNOWLEDGE_FILE", "./БАЗА ЗНАНИЙ.docx")
    if not system_prompt_file.is_file():
        raise ConfigError(f"Не найден системный промпт: {system_prompt_file}")
    if not knowledge_file.is_file():
        raise ConfigError(f"Не найден файл базы знаний: {knowledge_file}")

    per_minute = _env_int("MAX_USER_MESSAGES_PER_MINUTE", 20) or 20
    per_day = _env_int("MAX_USER_MESSAGES_PER_DAY", 300) or 300
    if per_minute < 1 or per_minute > 120:
        raise ConfigError("MAX_USER_MESSAGES_PER_MINUTE должен быть от 1 до 120")
    if per_day < per_minute or per_day > 5000:
        raise ConfigError("MAX_USER_MESSAGES_PER_DAY должен быть больше минутного лимита и не больше 5000")

    max_input = _env_int("MAX_INPUT_CHARS", 2000) or 2000
    if max_input < 200 or max_input > 10000:
        raise ConfigError("MAX_INPUT_CHARS должен быть от 200 до 10000")

    tz_name = _env("STUDIO_TZ", "Europe/Moscow")
    try:
        studio_tz = ZoneInfo(tz_name)
    except ZoneInfoNotFoundError as exc:
        raise ConfigError(f"Неизвестный часовой пояс: {tz_name}") from exc

    log_level = _env("LOG_LEVEL", "INFO").upper()
    if log_level not in {"DEBUG", "INFO", "WARNING", "ERROR"}:
        raise ConfigError("LOG_LEVEL должен быть DEBUG, INFO, WARNING или ERROR")

    admin_raw = _env("VK_ADMIN_PEER_ID")
    admin_peer_id = int(admin_raw) if admin_raw.isdigit() else None

    return Settings(
        vk_group_token=token,
        vk_group_id=group_id,
        vk_api_version=_env("VK_API_VERSION", "5.199"),
        vk_admin_peer_id=admin_peer_id,
        proxyapi_key=proxy_key,
        proxyapi_base_url=base_url,
        proxyapi_model=model,
        proxyapi_timeout=timeout,
        data_dir=data_dir,
        excel_file=excel_file,
        system_prompt_file=system_prompt_file,
        knowledge_file=knowledge_file,
        max_user_messages_per_minute=per_minute,
        max_user_messages_per_day=per_day,
        max_input_chars=max_input,
        log_level=log_level,
        studio_tz=studio_tz,
    )

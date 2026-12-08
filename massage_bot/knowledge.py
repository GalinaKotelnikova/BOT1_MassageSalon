from __future__ import annotations

import re
import zipfile
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree

from .domain import format_date_full_ru, format_time


WORD_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def extract_docx_text(path: Path) -> str:
    """Достаёт текст из .docx без сторонних библиотек."""
    try:
        with zipfile.ZipFile(path) as archive:
            xml_bytes = archive.read("word/document.xml")
    except (KeyError, OSError, zipfile.BadZipFile) as exc:
        raise RuntimeError(f"Не удалось прочитать базу знаний: {path.name}") from exc

    try:
        root = ElementTree.fromstring(xml_bytes)
    except ElementTree.ParseError as exc:
        raise RuntimeError(f"Повреждён XML внутри базы знаний: {path.name}") from exc

    lines: list[str] = []
    for paragraph in root.iter(f"{WORD_NS}p"):
        parts = [node.text or "" for node in paragraph.iter(f"{WORD_NS}t")]
        line = "".join(parts).strip()
        if line:
            lines.append(line)
    return "\n".join(lines)


def strip_admin_appendix(prompt: str) -> str:
    """Убирает служебный раздел 13: он только для администратора, не для роли бота."""
    match = re.search(r"^#{1,6}\s*13\.", prompt, flags=re.MULTILINE)
    if match:
        return prompt[: match.start()].rstrip()
    return prompt.strip()


def build_system_prompt(prompt_path: Path, knowledge_path: Path) -> str:
    prompt = strip_admin_appendix(prompt_path.read_text(encoding="utf-8"))
    knowledge = extract_docx_text(knowledge_path).strip()
    return (
        f"{prompt}\n\n"
        "---\n\n"
        "## АКТУАЛЬНАЯ ВЫДЕРЖКА ИЗ ФАЙЛА «БАЗА ЗНАНИЙ.docx»\n\n"
        "Используй эти данные как дополнительный источник фактов о студии. "
        "Если в системном промпте и этой выдержке есть расхождение — "
        "не выдумывай, а уточни у администратора.\n"
        "Обозначения «Мастер 1», «Мастер 2», «Мастер 3» в выдержке — это роли. "
        "Клиенту называй только имена мастеров из системного промпта.\n\n"
        f"{knowledge}\n"
    )


def render_runtime_context(system_prompt: str, now: datetime, channel: str = "ВКонтакте") -> str:
    return (
        f"{system_prompt}\n\n"
        "---\n\n"
        "## ТЕКУЩИЙ КОНТЕКСТ\n\n"
        f"Сейчас: {format_date_full_ru(now.date())}, {format_time(now.time())}. "
        "Часовой пояс: Europe/Moscow (Казань, UTC+3).\n"
        f"Канал общения: {channel}.\n"
        "Используй актуальную дату для расчёта «сегодня», «завтра» и дней недели. "
        "Не придумывай даты и свободные слоты — проверяй их инструментами.\n"
    )

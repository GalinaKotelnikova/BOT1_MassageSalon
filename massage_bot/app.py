from __future__ import annotations

import json
import logging
import re
import sys
import threading
import time
from datetime import datetime, timedelta, timezone
from typing import Any

from .config import ConfigError, Settings, load_settings
from .domain import STUDIO_TZ
from .excel_store import ExcelStore, ExcelStoreError
from .knowledge import build_system_prompt, render_runtime_context
from .llm import LLMError, ProxyAPIClient
from .security import hash_identifier, parse_iso_datetime, sanitize_text
from .storage import Storage
from .tools import TOOL_DEFINITIONS, ToolContext, Toolbox
from .vk_client import VKClient, VKError


logger = logging.getLogger(__name__)

MAX_TOOL_ROUNDS = 6
FALLBACK_MESSAGE = "Секунду, я уточню расписание и вернусь с ответом 🌿"
TOO_LONG_MESSAGE = "Сообщение получилось слишком длинным. Сократите, пожалуйста, — так я быстрее помогу."
EMPTY_MESSAGE = "Пока я могу принять только текстовое сообщение. Напишите, пожалуйста, что вас интересует."
RATE_MINUTE_MESSAGE = "Вы пишете очень часто. Давайте немного помедленнее — я здесь и никуда не спешу 🌿"
RATE_DAY_MESSAGE = "На сегодня лимит сообщений. Напишите, пожалуйста, завтра — я с радостью помогу."
ERROR_MESSAGE = "Простите, у меня возникла небольшая заминка. Попробуйте написать ещё раз или чуть позже."

# Согласие на обработку персональных данных фиксируется на сервере,
# а не только словами модели в аргументе инструмента.
_CONSENT_TOPIC = re.compile(
    r"(обработк\w*\s+персональн|персональн\w*\s+данн|обработк\w*\s+данн)",
    re.IGNORECASE,
)
_CONSENT_DIRECT = re.compile(
    r"(соглас(?:ен|на|ны)|даю\s+согласие|подтверждаю\s+согласие)",
    re.IGNORECASE,
)
_CONSENT_YES = re.compile(
    r"^\s*(да|ага|ок|окей|хорошо|подтверждаю|согласен|согласна|согласны|верно|"
    r"да,?\s*верно|да,?\s*согласен|да,?\s*согласна)[\s.!,]*$",
    re.IGNORECASE,
)
_CONSENT_NO = re.compile(
    r"^\s*(нет|не\s+согласен|не\s+согласна|отказываюсь|не\s+подтверждаю)[\s.!,]*$",
    re.IGNORECASE,
)


def detect_consent(text: str, last_assistant: str) -> tuple[bool, bool]:
    """Возвращает (согласие_дано, согласие_отозвано) по реплике клиента."""
    asked = bool(_CONSENT_TOPIC.search(last_assistant)) and bool(
        re.search(r"соглас", last_assistant, re.IGNORECASE)
    )
    if _CONSENT_DIRECT.search(text) and (
        _CONSENT_TOPIC.search(text) or asked
    ):
        return True, False
    if asked and _CONSENT_YES.match(text):
        return True, False
    if asked and _CONSENT_NO.match(text):
        return False, True
    return False, False



class MilanaBot:
    def __init__(
        self,
        *,
        settings: Settings,
        storage: Storage,
        excel: ExcelStore,
        vk: VKClient,
        llm: ProxyAPIClient,
        toolbox: Toolbox,
        system_prompt: str,
    ) -> None:
        self.settings = settings
        self.storage = storage
        self.excel = excel
        self.vk = vk
        self.llm = llm
        self.toolbox = toolbox
        self.system_prompt = system_prompt
        self._stop = threading.Event()

    # ------------------------------------------------------------------ long poll
    def run(self) -> None:
        logger.info("Бот запущен для сообщества %s", self.settings.vk_group_id)
        self._start_reminder_worker()
        server = key = ts = None
        backoff = 1
        try:
            while not self._stop.is_set():
                try:
                    if not server or not key or not ts:
                        lp = self.vk.get_long_poll_server()
                        server, key, ts = str(lp["server"]), str(lp["key"]), str(lp["ts"])

                    payload = self.vk.long_poll(server, key, ts, wait=25)
                    failed = payload.get("failed")
                    if failed:
                        code = int(failed)
                        if code == 1:
                            ts = str(payload.get("ts") or ts)
                            continue
                        lp = self.vk.get_long_poll_server()
                        server, key, ts = str(lp["server"]), str(lp["key"]), str(lp["ts"])
                        continue

                    ts = str(payload.get("ts") or ts)
                    for update in payload.get("updates", []):
                        try:
                            self.handle_update(update)
                        except Exception as exc:  # noqa: BLE001
                            logger.exception("Ошибка обработки события: %s", type(exc).__name__)
                            continue
                    backoff = 1
                except VKError as exc:
                    if exc.code in {5, 15, 27, 100}:
                        logger.error("Критическая ошибка VK API: %s", exc)
                        raise
                    logger.warning("VK временно недоступен: %s", exc)
                    self._stop.wait(backoff)
                    backoff = min(backoff * 2, 30)
                except Exception as exc:  # noqa: BLE001
                    logger.exception("Ошибка Long Poll: %s", type(exc).__name__)
                    self._stop.wait(backoff)
                    backoff = min(backoff * 2, 30)
        except KeyboardInterrupt:
            logger.info("Остановка по сигналу")
        finally:
            self._stop.set()
            self.close()

    def close(self) -> None:
        for resource in (self.llm, self.vk, self.storage):
            try:
                resource.close()
            except Exception:  # noqa: BLE001
                pass

    # ------------------------------------------------------------------ updates
    def handle_update(self, update: dict[str, Any]) -> None:
        if not isinstance(update, dict) or update.get("type") != "message_new":
            return
        event_id = str(update.get("event_id") or "")
        if not self.storage.mark_event(event_id):
            return
        obj = update.get("object") or {}
        message = obj.get("message") or {}
        if not isinstance(message, dict) or message.get("out"):
            return

        from_id = int(message.get("from_id") or 0)
        peer_id = int(message.get("peer_id") or from_id or 0)
        if from_id <= 0 or peer_id <= 0:
            return

        raw_text = str(message.get("text") or "")
        if len(raw_text) > self.settings.max_input_chars:
            self.safe_send(peer_id, TOO_LONG_MESSAGE)
            return
        text = sanitize_text(raw_text, max_chars=self.settings.max_input_chars)
        if not text:
            if message.get("attachments"):
                self.safe_send(peer_id, EMPTY_MESSAGE)
            return

        allowed, reason = self.storage.consume_rate(
            peer_id,
            self.settings.max_user_messages_per_minute,
            self.settings.max_user_messages_per_day,
        )
        if not allowed:
            self.safe_send(peer_id, RATE_MINUTE_MESSAGE if reason == "minute" else RATE_DAY_MESSAGE)
            return

        history_snapshot = self.storage.get_history(peer_id, limit=8)
        last_assistant = next(
            (item["content"] for item in reversed(history_snapshot) if item.get("role") == "assistant"),
            "",
        )

        lowered = text.lower()
        if lowered in {"/start", "start", "начать", "/reset", "reset"}:
            self.storage.clear_history(peer_id)
            self.storage.revoke_consent(peer_id)
            if lowered in {"/reset", "reset"}:
                self.safe_send(peer_id, "История обновлена. Здравствуйте! Чем могу помочь?")
                return
            text = "Здравствуйте!"

        consent_granted, consent_revoked = detect_consent(text, last_assistant)
        if consent_granted:
            self.storage.grant_consent(peer_id)
        elif consent_revoked:
            self.storage.revoke_consent(peer_id)

        logger.info("Новое сообщение от %s", hash_identifier(peer_id))
        self.storage.add_message(peer_id, "user", text)
        admin_peer = self.settings.vk_admin_peer_id
        is_admin = bool(admin_peer) and (from_id == admin_peer or peer_id == admin_peer)
        ctx = ToolContext(
            peer_id=peer_id,
            user_id=from_id,
            source="ВКонтакте",
            consent_granted=self.storage.has_recent_consent(peer_id),
            is_admin=is_admin,
        )

        try:
            self.vk.set_activity(peer_id, "typing")
        except VKError:
            pass

        try:
            answer = self._generate_answer(peer_id, text, ctx)
        except LLMError as exc:
            logger.error("Ошибка модели: %s", exc)
            answer = ERROR_MESSAGE
        except Exception as exc:  # noqa: BLE001
            logger.exception("Ошибка обработки сообщения: %s", type(exc).__name__)
            answer = ERROR_MESSAGE

        answer = sanitize_text(answer, max_chars=4000) or FALLBACK_MESSAGE
        self.storage.add_message(peer_id, "assistant", answer)
        self.safe_send(peer_id, answer)

    # ------------------------------------------------------------------ LLM
    def _generate_answer(self, peer_id: int, text: str, ctx: ToolContext) -> str:
        now = datetime.now(self.settings.studio_tz)
        system_prompt = render_runtime_context(self.system_prompt, now)
        history = self.storage.get_history(peer_id, limit=20)
        messages: list[dict[str, Any]] = [{"role": "system", "content": system_prompt}, *history]

        for _ in range(MAX_TOOL_ROUNDS):
            message = self.llm.chat(messages, TOOL_DEFINITIONS)
            tool_calls = message.get("tool_calls") or []
            if not tool_calls:
                return str(message.get("content") or "").strip()

            assistant_message: dict[str, Any] = {
                "role": "assistant",
                "content": message.get("content") or "",
                "tool_calls": tool_calls,
            }
            messages.append(assistant_message)

            for index, call in enumerate(tool_calls):
                if not isinstance(call, dict):
                    continue
                call_id = str(call.get("id") or f"call_{index}")
                function = call.get("function") or {}
                name = str(function.get("name") or "")
                raw_args = function.get("arguments") or "{}"
                try:
                    args = json.loads(raw_args) if isinstance(raw_args, str) else dict(raw_args)
                except (ValueError, TypeError):
                    args = {}
                    result = {"ok": False, "error": "invalid_arguments", "message": "Некорректные аргументы инструмента."}
                else:
                    result = self.toolbox.dispatch(name, args, ctx)
                messages.append(
                    {
                        "role": "tool",
                        "tool_call_id": call_id,
                        "name": name,
                        "content": json.dumps(result, ensure_ascii=False, separators=(",", ":")),
                    }
                )
        return FALLBACK_MESSAGE

    # ------------------------------------------------------------------ sending
    def safe_send(self, peer_id: int, text: str) -> None:
        for attempt in range(2):
            try:
                self.vk.send_message(peer_id, text)
                return
            except VKError as exc:
                if exc.code in {6, 9, 10} and attempt == 0:
                    time.sleep(1.5)
                    continue
                logger.warning("Не удалось отправить сообщение: %s", exc)
                return

    # ------------------------------------------------------------------ reminders
    def _start_reminder_worker(self) -> None:
        thread = threading.Thread(target=self._reminder_loop, name="reminders", daemon=True)
        thread.start()

    def _reminder_loop(self) -> None:
        last_prune = 0.0
        while not self._stop.is_set():
            try:
                now = datetime.now(timezone.utc)
                if now.timestamp() - last_prune > 86400:
                    self.storage.prune_old_data()
                    last_prune = now.timestamp()
                due = self.storage.due_reminders()
                for reminder in due:
                    at = parse_iso_datetime(str(reminder.get("at_utc") or ""), timezone.utc)
                    if at and at < now - timedelta(hours=6):
                        self.storage.mark_reminder(int(reminder["id"]), "expired")
                        continue
                    if int(reminder.get("attempts") or 0) >= 5:
                        self.storage.mark_reminder(int(reminder["id"]), "failed")
                        continue
                    try:
                        self.vk.send_message(int(reminder["peer_id"]), str(reminder["text"]))
                        self.storage.mark_reminder(int(reminder["id"]), "sent")
                        try:
                            self.excel.mark_reminder(str(reminder["booking_id"]), "Отправлено")
                        except Exception:  # noqa: BLE001 - Excel не должен ломать отправку
                            pass
                    except Exception as exc:  # noqa: BLE001
                        # Увеличиваем счётчик попыток, чтобы не повторять бесконечно.
                        self.storage.mark_reminder(int(reminder["id"]), "pending")
                        logger.warning("Напоминание не отправлено: %s", type(exc).__name__)
            except Exception as exc:  # noqa: BLE001
                logger.exception("Ошибка воркера напоминаний: %s", type(exc).__name__)
            self._stop.wait(30)


def _configure_logging(level: str) -> None:
    logging.basicConfig(
        level=getattr(logging, level, logging.INFO),
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )


def _check(settings: Settings) -> int:
    try:
        storage = Storage(settings.data_dir / "bot.sqlite3")
        try:
            excel = ExcelStore(settings.excel_file)
        finally:
            storage.close()
    except Exception as exc:  # noqa: BLE001 - показываем безопасный текст
        print(f"Ошибка проверки: {exc}", file=sys.stderr)
        return 3
    print("Конфигурация в порядке.")
    print(f"Excel: {excel.path}")
    print(f"База данных: {settings.data_dir / 'bot.sqlite3'}")
    return 0


def main() -> int:
    try:
        settings = load_settings()
    except ConfigError as exc:
        print(f"Ошибка конфигурации: {exc}", file=sys.stderr)
        print("Заполните .env по образцу .env.example.", file=sys.stderr)
        return 2

    _configure_logging(settings.log_level)

    if "--check" in sys.argv:
        return _check(settings)

    storage = Storage(settings.data_dir / "bot.sqlite3")
    try:
        excel = ExcelStore(settings.excel_file)
    except ExcelStoreError as exc:
        print(f"Ошибка Excel: {exc}", file=sys.stderr)
        storage.close()
        return 3

    vk = VKClient(
        token=settings.vk_group_token,
        group_id=settings.vk_group_id,
        api_version=settings.vk_api_version,
    )
    llm = ProxyAPIClient(
        base_url=settings.proxyapi_base_url,
        api_key=settings.proxyapi_key,
        model=settings.proxyapi_model,
        timeout=settings.proxyapi_timeout,
    )
    toolbox = Toolbox(
        excel=excel,
        storage=storage,
        vk=vk,
        admin_peer_id=settings.vk_admin_peer_id,
        tz=settings.studio_tz,
    )
    try:
        system_prompt = build_system_prompt(settings.system_prompt_file, settings.knowledge_file)
    except Exception as exc:  # noqa: BLE001
        print(f"Не удалось собрать системный промпт: {exc}", file=sys.stderr)
        storage.close()
        return 4

    bot = MilanaBot(
        settings=settings,
        storage=storage,
        excel=excel,
        vk=vk,
        llm=llm,
        toolbox=toolbox,
        system_prompt=system_prompt,
    )
    bot.run()
    return 0

from __future__ import annotations

import logging
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from typing import Any, Callable

from .domain import (
    MASTERS,
    SERVICES,
    STUDIO_ADDRESS,
    STUDIO_TZ,
    Master,
    Service,
    find_master_by_name,
    format_date_full_ru,
    format_date_ru,
    format_time,
    get_master,
    get_service,
    weekday_ru,
)
from .excel_store import ExcelStore, ExcelStoreError
from .schedule import (
    booking_end,
    booking_start,
    cancel_allowed,
    check_slot,
    combine,
    find_free_slots,
    parse_date,
    parse_time,
)
from .security import (
    mask_phone,
    normalize_phone,
    parse_iso_datetime,
    sanitize_text,
)
from .storage import Storage
from .vk_client import VKClient, VKError


logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class ToolContext:
    peer_id: int
    user_id: int
    source: str = "ВКонтакте"
    consent_granted: bool = False
    is_admin: bool = False

    @property
    def chat_id(self) -> str:
        return str(self.peer_id)


def _error(code: str, message: str, **extra: Any) -> dict[str, Any]:
    return {"ok": False, "error": code, "message": message, **extra}


def _ok(**data: Any) -> dict[str, Any]:
    return {"ok": True, **data}


def _service_from_booking(booking: dict) -> Service | None:
    name = str(booking.get("service") or "").strip().lower()
    for service in SERVICES.values():
        if service.name.lower() == name:
            return service
    return None


def _resolve_master(service: Service, args: dict[str, Any]) -> tuple[Master | None, str | None]:
    master_id = str(args.get("master_id") or "").strip()
    master_name = str(args.get("master_name") or "").strip()
    master: Master | None = None
    if master_id:
        master = get_master(master_id)
    elif master_name:
        master = find_master_by_name(master_name)
    elif len(service.master_ids) == 1:
        master = MASTERS.get(service.master_ids[0])
    if not master:
        return None, "Не удалось определить мастера. Выберите мастера из свободных слотов."
    if master.id not in service.master_ids:
        return None, f"Мастер {master.name} не выполняет услугу «{service.name}»."
    return master, None


TOOL_DEFINITIONS: list[dict[str, Any]] = [
    {
        "type": "function",
        "function": {
            "name": "get_datetime",
            "description": "Текущие дата, время, день недели и часовой пояс студии.",
            "parameters": {"type": "object", "properties": {}, "additionalProperties": False},
        },
    },
    {
        "type": "function",
        "function": {
            "name": "get_free_slots",
            "description": (
                "Найти только реально свободные слоты у квалифицированных мастеров. "
                "Вызывай перед каждым предложением времени клиенту."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "service_id": {"type": "string", "enum": list(SERVICES.keys())},
                    "date_from": {"type": "string", "description": "Дата начала в формате YYYY-MM-DD"},
                    "date_to": {"type": "string", "description": "Дата окончания в формате YYYY-MM-DD"},
                    "preferred_time": {"type": "string", "description": "Желаемое время, HH:MM"},
                    "master_id": {"type": "string", "enum": list(MASTERS.keys())},
                },
                "required": ["service_id", "date_from", "date_to"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "book_slot",
            "description": (
                "Создать подтверждённую запись и строку в Excel. Вызывать только после явного согласия "
                "клиента, проверки всех данных и согласия на обработку персональных данных."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "client_name": {"type": "string", "description": "Имя клиента"},
                    "phone": {
                        "type": "string",
                        "description": (
                            "Телефон клиента в любом виде: +7XXXXXXXXXX, 8XXXXXXXXXX или 9XXXXXXXXX. "
                            "Инструмент сам нормализует номер для Excel."
                        ),
                    },
                    "service_id": {"type": "string", "enum": list(SERVICES.keys())},
                    "master_id": {"type": "string", "enum": list(MASTERS.keys())},
                    "master_name": {"type": "string", "description": "Имя мастера, если ID не передан"},
                    "date": {"type": "string", "description": "Дата визита YYYY-MM-DD"},
                    "start": {"type": "string", "description": "Время начала HH:MM"},
                    "comment": {"type": "string", "description": "Пожелания и противопоказания"},
                    "consent_pd": {"type": "boolean", "description": "Клиент явно согласен на обработку ПД"},
                },
                "required": ["client_name", "phone", "service_id", "date", "start", "consent_pd"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "find_bookings",
            "description": "Найти будущие и прошлые записи клиента по номеру телефона.",
            "parameters": {
                "type": "object",
                "properties": {
                    "phone": {
                        "type": "string",
                        "description": "Телефон в любом виде: +7..., 8... или 9... Инструмент нормализует сам.",
                    }
                },
                "required": ["phone"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "cancel_booking",
            "description": "Отменить запись. Разрешено не позднее чем за 3 часа до начала.",
            "parameters": {
                "type": "object",
                "properties": {
                    "booking_id": {"type": "string"},
                    "reason": {"type": "string"},
                    "initiator": {"type": "string", "enum": ["client", "admin"]},
                },
                "required": ["booking_id", "reason"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "reschedule_booking",
            "description": "Перенести существующую запись на новый свободный слот.",
            "parameters": {
                "type": "object",
                "properties": {
                    "booking_id": {"type": "string"},
                    "new_date": {"type": "string", "description": "YYYY-MM-DD"},
                    "new_start": {"type": "string", "description": "HH:MM"},
                    "master_id": {"type": "string", "enum": list(MASTERS.keys())},
                    "reason": {"type": "string"},
                },
                "required": ["booking_id", "new_date", "new_start"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "save_lead",
            "description": "Сохранить лид, если клиент не готов записаться сейчас.",
            "parameters": {
                "type": "object",
                "properties": {
                    "client_name": {"type": "string"},
                    "phone": {
                        "type": "string",
                        "description": "Телефон в любом виде: +7..., 8... или 9... Инструмент нормализует сам.",
                    },
                    "interest": {"type": "string"},
                    "preferred_time": {"type": "string"},
                    "reason_not_booked": {"type": "string"},
                    "next_contact_at": {"type": "string", "description": "ISO-дата следующего касания"},
                    "consent_pd": {"type": "boolean"},
                    "comment": {"type": "string"},
                },
                "required": ["client_name", "interest", "consent_pd"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "escalate_to_admin",
            "description": "Передать диалог администратору: беременность, острая боль, жалоба, сложный запрос.",
            "parameters": {
                "type": "object",
                "properties": {
                    "reason": {"type": "string"},
                    "summary": {"type": "string"},
                    "client_name": {"type": "string"},
                    "phone": {
                        "type": "string",
                        "description": "Телефон в любом виде: +7..., 8... или 9... Инструмент нормализует сам.",
                    },
                    "urgency": {"type": "string", "enum": ["low", "normal", "high"]},
                },
                "required": ["reason", "summary"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "schedule_reminder",
            "description": "Запланировать напоминание клиенту о визите.",
            "parameters": {
                "type": "object",
                "properties": {
                    "booking_id": {"type": "string"},
                    "at": {"type": "string", "description": "ISO-дата и время напоминания"},
                    "channel": {"type": "string", "enum": ["vk"]},
                },
                "required": ["booking_id", "at"],
                "additionalProperties": False,
            },
        },
    },
]


class Toolbox:
    def __init__(
        self,
        *,
        excel: ExcelStore,
        storage: Storage,
        vk: VKClient | None = None,
        admin_peer_id: int | None = None,
        tz=STUDIO_TZ,
        now_fn: Callable[[], datetime] | None = None,
    ) -> None:
        self.excel = excel
        self.storage = storage
        self.vk = vk
        self.admin_peer_id = admin_peer_id
        self.tz = tz
        self._now_fn = now_fn or (lambda: datetime.now(tz))

    def now(self) -> datetime:
        return self._now_fn()

    @staticmethod
    def _is_admin(ctx: ToolContext) -> bool:
        return bool(ctx.is_admin)

    def _owns_booking(self, booking: dict, ctx: ToolContext) -> bool:
        """Клиент может управлять только записями, созданными в его чате."""
        if self._is_admin(ctx):
            return True
        owner = str(booking.get("chat_id") or "").strip()
        return bool(owner) and owner == ctx.chat_id

    def _has_consent(self, ctx: ToolContext) -> bool:
        if self._is_admin(ctx):
            return True
        if ctx.consent_granted:
            return True
        return self.storage.has_recent_consent(ctx.peer_id)

    def _notify_admin_about_booking(
        self,
        result: dict[str, Any],
        *,
        name: str,
        phone: str,
        service: Service,
        master: Master,
        day: date,
        start: time,
        comment: str,
    ) -> bool:
        """Сообщает администратору в личные сообщения ВК о новой записи."""
        if not self.vk or not self.admin_peer_id:
            return False
        text = (
            "✅ Новая запись в студии «МИЛАНА»\n"
            f"№: {result.get('booking_id', '—')}\n"
            f"Клиент: {name}\n"
            f"Телефон: {phone}\n"
            f"Услуга: {service.name} ({service.duration_min} мин)\n"
            f"Мастер: {master.name}\n"
            f"Дата: {format_date_full_ru(day)}\n"
            f"Время: {format_time(start)}–{result.get('end', '—')}\n"
            f"Стоимость: {service.price} ₽\n"
            f"Комментарий: {comment}"
        )
        try:
            self.vk.send_message(self.admin_peer_id, text)
            return True
        except Exception as exc:  # noqa: BLE001 - уведомление не должно ломать запись
            logger.warning("Не удалось уведомить администратора о записи: %s", type(exc).__name__)
            return False

    def dispatch(self, name: str, args: dict[str, Any] | None, ctx: ToolContext) -> dict[str, Any]:
        args = args if isinstance(args, dict) else {}
        handler = getattr(self, f"_tool_{name}", None)
        if handler is None:
            return _error("unknown_tool", f"Неизвестный инструмент: {name}")
        try:
            return handler(args, ctx)
        except ExcelStoreError as exc:
            logger.error("Excel tool error: %s", exc)
            return _error(
                "excel_error",
                "Не удалось сохранить данные в Excel. Передайте запрос администратору.",
            )
        except Exception as exc:  # noqa: BLE001 - наружу отдаём безопасный текст
            logger.exception("Tool %s failed: %s", name, type(exc).__name__)
            return _error("internal_error", "Внутренняя ошибка. Передайте запрос администратору.")

    # ------------------------------------------------------------------ tools
    def _tool_get_datetime(self, args: dict[str, Any], ctx: ToolContext) -> dict[str, Any]:
        now = self.now()
        return _ok(
            datetime=now.isoformat(),
            date=now.date().isoformat(),
            date_display=format_date_ru(now.date()),
            weekday=weekday_ru(now.date()),
            time=format_time(now.time()),
            timezone="Europe/Moscow",
        )

    def _tool_get_free_slots(self, args: dict[str, Any], ctx: ToolContext) -> dict[str, Any]:
        service = get_service(args.get("service_id", ""))
        if not service:
            return _error("unknown_service", "Неизвестная услуга. Выберите услугу из списка.")
        date_from = parse_date(args.get("date_from"))
        date_to = parse_date(args.get("date_to"))
        now = self.now()
        if not date_from:
            date_from = now.date()
        if not date_to:
            date_to = date_from + timedelta(days=7)
        if (date_to - date_from).days > 31:
            return _error("date_range_too_large", "Слишком большой диапазон дат. Максимум 31 день.")

        master_id = str(args.get("master_id") or "").strip() or None
        if master_id:
            master = get_master(master_id)
            if not master:
                return _error("unknown_master", "Неизвестный мастер.")
            if master.id not in service.master_ids:
                return _error("master_not_qualified", f"Мастер {master.name} не выполняет эту услугу.")

        bookings = self.excel.all_bookings()
        slots = find_free_slots(
            service,
            date_from,
            date_to,
            bookings,
            now,
            self.tz,
            master_id=master_id,
            preferred_time=args.get("preferred_time"),
            limit=8,
        )
        return _ok(
            service_id=service.id,
            service_name=service.name,
            duration_min=service.duration_min,
            price=service.price,
            slots=slots,
            count=len(slots),
        )

    def _tool_book_slot(self, args: dict[str, Any], ctx: ToolContext) -> dict[str, Any]:
        if not bool(args.get("consent_pd")) or not self._has_consent(ctx):
            return _error(
                "consent_required",
                "Нужно явное согласие клиента на обработку персональных данных. "
                "Спросите: «Подтверждаете согласие на обработку персональных данных?»",
            )
        name = sanitize_text(args.get("client_name"), max_chars=80)
        if len(name) < 2:
            return _error("invalid_name", "Уточните, пожалуйста, имя клиента.")
        phone = normalize_phone(args.get("phone"))
        if not phone:
            return _error("invalid_phone", "Проверьте номер телефона: нужен российский номер из 10–11 цифр.")
        service = get_service(args.get("service_id", ""))
        if not service:
            return _error("unknown_service", "Неизвестная услуга.")
        master, master_error = _resolve_master(service, args)
        if not master:
            return _error("master_required", master_error or "Выберите мастера.")
        day = parse_date(args.get("date"))
        start = parse_time(args.get("start"))
        if not day or not start:
            return _error("invalid_datetime", "Проверьте дату и время. Нужны YYYY-MM-DD и HH:MM.")
        now = self.now()
        bookings = self.excel.all_bookings()

        reason = check_slot(service, master, day, start, bookings, now, self.tz)
        if reason:
            alternatives = []
            if reason == "slot_taken":
                alternatives = find_free_slots(
                    service,
                    day,
                    day + timedelta(days=3),
                    bookings,
                    now,
                    self.tz,
                    master_id=master.id,
                    preferred_time=start,
                    limit=3,
                )
            return _error(
                reason,
                self._slot_reason_text(reason),
                alternatives=alternatives,
            )

        starts_at = combine(day, start, self.tz)
        ends_at = starts_at + timedelta(minutes=service.duration_min)
        for existing in bookings:
            if normalize_phone(existing.get("phone")) != phone:
                continue
            if str(existing.get("status") or "").strip().lower() in {
                "отменена клиентом",
                "отменена администратором",
                "отменена",
                "не пришёл",
                "не пришел",
            }:
                continue
            existing_start = booking_start(existing, self.tz)
            existing_end = booking_end(existing, self.tz)
            if existing_start and existing_end and starts_at < existing_end and existing_start < ends_at:
                return _error(
                    "client_time_conflict",
                    "У клиента уже есть другая запись на это время.",
                )

        comment = sanitize_text(args.get("comment"), max_chars=1000) or "Без особенностей"
        result = self.excel.book_slot(
            client_name=name,
            phone=phone,
            service=service,
            master=master,
            day=day,
            start=start,
            comment=comment,
            consent_pd=True,
            consent_at=now,
            source=ctx.source,
            chat_id=ctx.chat_id,
            created_at=now,
        )
        if not result.get("ok"):
            return result

        reminder_scheduled = self._schedule_initial_reminder(
            result["booking_id"],
            ctx.peer_id,
            service,
            master,
            day,
            start,
            now,
        )
        result["reminder_scheduled"] = reminder_scheduled
        result["client_name"] = name
        result["phone_masked"] = mask_phone(phone)
        result["admin_notified"] = self._notify_admin_about_booking(
            result,
            name=name,
            phone=phone,
            service=service,
            master=master,
            day=day,
            start=start,
            comment=comment,
        )
        return result

    def _tool_find_bookings(self, args: dict[str, Any], ctx: ToolContext) -> dict[str, Any]:
        phone = normalize_phone(args.get("phone"))
        if not phone:
            return _error("invalid_phone", "Проверьте номер телефона.")
        bookings = self.excel.find_bookings(phone)
        public = []
        for booking in bookings:
            if not self._owns_booking(booking, ctx):
                continue
            public.append(
                {
                    "booking_id": booking["id"],
                    "service": booking["service"],
                    "master": booking["master"],
                    "date": booking["date"],
                    "weekday": booking["weekday"],
                    "start": booking["start"],
                    "end": booking["end"],
                    "status": booking["status"],
                    "comment": booking["comment"],
                }
            )
            if len(public) >= 10:
                break
        note = None
        if not public:
            note = (
                "В этом чате записей с таким номером нет. Если запись оформляли "
                "по телефону или в другом чате — передайте запрос администратору."
            )
        return _ok(phone_masked=mask_phone(phone), bookings=public, count=len(public), note=note)

    def _tool_cancel_booking(self, args: dict[str, Any], ctx: ToolContext) -> dict[str, Any]:
        booking_id = str(args.get("booking_id") or "").strip()
        booking = self.excel.find_booking(booking_id)
        if not booking:
            return _error("not_found", "Запись не найдена.")
        if not self._owns_booking(booking, ctx):
            return _error(
                "forbidden",
                "Эта запись оформлена не в вашем чате. Передайте запрос администратору.",
            )
        if str(booking.get("status") or "").strip().lower() in {
            "отменена клиентом",
            "отменена администратором",
            "отменена",
        }:
            return _error("already_cancelled", "Запись уже отменена.")
        now = self.now()
        if not cancel_allowed(booking, now, self.tz):
            return _error(
                "too_late_to_cancel",
                "До начала меньше 3 часов. Нужно позвонить администратору.",
            )
        reason = sanitize_text(args.get("reason"), max_chars=500) or "Клиент не сможет прийти"
        result = self.excel.cancel_booking(
            booking_id,
            reason,
            now,
            by_admin=self._is_admin(ctx),
        )
        if result.get("ok"):
            self.storage.cancel_reminders(booking_id)
        return result

    def _tool_reschedule_booking(self, args: dict[str, Any], ctx: ToolContext) -> dict[str, Any]:
        booking_id = str(args.get("booking_id") or "").strip()
        booking = self.excel.find_booking(booking_id)
        if not booking:
            return _error("not_found", "Запись не найдена.")
        if not self._owns_booking(booking, ctx):
            return _error(
                "forbidden",
                "Эта запись оформлена не в вашем чате. Передайте запрос администратору.",
            )
        service = _service_from_booking(booking)
        if not service:
            return _error("unknown_service", "Не удалось определить услугу записи.")
        now = self.now()
        if not cancel_allowed(booking, now, self.tz):
            return _error("too_late_to_reschedule", "До начала меньше 3 часов. Нужно позвонить администратору.")
        day = parse_date(args.get("new_date"))
        start = parse_time(args.get("new_start"))
        if not day or not start:
            return _error("invalid_datetime", "Проверьте новую дату и время.")
        master_id = str(args.get("master_id") or "").strip()
        if master_id:
            master = get_master(master_id)
        else:
            master = find_master_by_name(booking.get("master", ""))
        if not master:
            return _error("master_required", "Не удалось определить мастера.")
        if master.id not in service.master_ids:
            return _error("master_not_qualified", f"Мастер {master.name} не выполняет эту услугу.")

        bookings = self.excel.all_bookings()
        reason = check_slot(
            service,
            master,
            day,
            start,
            bookings,
            now,
            self.tz,
            ignore_booking_id=booking_id,
        )
        if reason:
            alternatives = []
            if reason == "slot_taken":
                alternatives = find_free_slots(
                    service,
                    day,
                    day + timedelta(days=3),
                    bookings,
                    now,
                    self.tz,
                    master_id=master.id,
                    preferred_time=start,
                    limit=3,
                )
            return _error(reason, self._slot_reason_text(reason), alternatives=alternatives)

        end_time = (datetime.combine(day, start) + timedelta(minutes=service.duration_min)).time()
        result = self.excel.reschedule_booking(
            booking_id,
            day=day,
            start=start,
            end=end_time,
            master=master,
            now=now,
            reason=sanitize_text(args.get("reason"), max_chars=500) or "Перенос по просьбе клиента",
        )
        if not result.get("ok"):
            return result
        self.storage.cancel_reminders(booking_id)
        result["reminder_scheduled"] = self._schedule_initial_reminder(
            booking_id,
            ctx.peer_id,
            service,
            master,
            day,
            start,
            now,
        )
        return result

    def _tool_save_lead(self, args: dict[str, Any], ctx: ToolContext) -> dict[str, Any]:
        name = sanitize_text(args.get("client_name"), max_chars=80) or "Без имени"
        phone_raw = str(args.get("phone") or "").strip()
        phone = ""
        consent = bool(args.get("consent_pd"))
        if consent and not self._has_consent(ctx):
            return _error(
                "consent_required",
                "Нужно явное согласие клиента на обработку персональных данных.",
            )
        if not consent:
            # Без согласия не сохраняем имя и телефон — только обезличенный интерес.
            name = "Без имени"
        if phone_raw:
            normalized = normalize_phone(phone_raw)
            if not normalized:
                return _error("invalid_phone", "Проверьте номер телефона.")
            if not consent:
                return _error(
                    "consent_required",
                    "Для сохранения номера нужно явное согласие клиента на обработку данных.",
                )
            phone = normalized
        now = self.now()
        next_contact = sanitize_text(args.get("next_contact_at"), max_chars=60) or "—"
        result = self.excel.save_lead(
            client_name=name,
            phone=phone,
            interest=sanitize_text(args.get("interest"), max_chars=500) or "Не указано",
            preferred_time=sanitize_text(args.get("preferred_time"), max_chars=300) or "—",
            reason_not_booked=sanitize_text(args.get("reason_not_booked"), max_chars=500) or "—",
            next_contact_at=next_contact,
            status="Новый",
            consent_pd=consent,
            comment=sanitize_text(args.get("comment"), max_chars=1000) or "—",
            chat_id=ctx.chat_id,
            created_at=now,
        )
        return result

    def _tool_escalate_to_admin(self, args: dict[str, Any], ctx: ToolContext) -> dict[str, Any]:
        reason = sanitize_text(args.get("reason"), max_chars=300) or "Не указана"
        summary = sanitize_text(args.get("summary"), max_chars=2000) or "Без описания"
        name = sanitize_text(args.get("client_name"), max_chars=80) or "Не указано"
        phone = normalize_phone(args.get("phone")) or ""
        urgency = str(args.get("urgency") or "normal")
        if urgency not in {"low", "normal", "high"}:
            urgency = "normal"
        escalation_id = self.storage.add_escalation(
            reason=reason,
            summary=summary,
            client_name=name,
            phone=phone,
            urgency=urgency,
        )
        if self.vk and self.admin_peer_id:
            text = (
                "🔔 Эскалация из бота «Милана»\n"
                f"Причина: {reason}\n"
                f"Срочность: {urgency}\n"
                f"Клиент: {name}\n"
                f"Телефон: {phone or 'не указан'}\n"
                f"Кратко: {summary}"
            )
            try:
                self.vk.send_message(self.admin_peer_id, text)
            except VKError:
                logger.warning("Не удалось отправить эскалацию администратору")
        return _ok(escalation_id=escalation_id, status="Передано администратору")

    def _tool_schedule_reminder(self, args: dict[str, Any], ctx: ToolContext) -> dict[str, Any]:
        booking_id = str(args.get("booking_id") or "").strip()
        booking = self.excel.find_booking(booking_id)
        if not booking:
            return _error("not_found", "Запись не найдена.")
        if not self._owns_booking(booking, ctx):
            return _error(
                "forbidden",
                "Эта запись оформлена не в вашем чате. Передайте запрос администратору.",
            )
        at = parse_iso_datetime(str(args.get("at") or ""), self.tz)
        if not at:
            return _error("invalid_datetime", "Проверьте дату напоминания.")
        now = self.now()
        if at <= now:
            return _error("reminder_in_past", "Время напоминания уже прошло.")
        service = _service_from_booking(booking)
        if not service:
            service_name = booking.get("service") or "массаж"
        else:
            service_name = service.name
        text = (
            f"Напоминаю: {booking.get('date')} в {booking.get('start')} у вас "
            f"{service_name} к мастеру {booking.get('master')}. "
            f"Адрес: {STUDIO_ADDRESS}. Если планы изменятся, напишите не позднее чем за 3 часа."
        )
        reminder_id = self.storage.add_reminder(booking_id, ctx.peer_id, text, at)
        self.excel.mark_reminder(booking_id, "Запланировано")
        return _ok(reminder_id=reminder_id, at=at.isoformat(), status="Запланировано")

    # ------------------------------------------------------------------ helpers
    def _schedule_initial_reminder(
        self,
        booking_id: str,
        peer_id: int,
        service: Service,
        master: Master,
        day: date,
        start: time,
        now: datetime,
    ) -> bool:
        at = combine(day, start, self.tz) - timedelta(hours=24)
        if at <= now:
            return False
        text = (
            f"Напоминаю: {format_date_full_ru(day)} в {start.strftime('%H:%M')} у вас "
            f"{service.name} к мастеру {master.name}. "
            f"Адрес: {STUDIO_ADDRESS}. Если планы изменятся, напишите не позднее чем за 3 часа."
        )
        try:
            self.storage.add_reminder(booking_id, peer_id, text, at)
            self.excel.mark_reminder(booking_id, "Запланировано")
            return True
        except Exception as exc:  # noqa: BLE001 - напоминание не должно ломать запись
            logger.warning("Не удалось запланировать напоминание: %s", type(exc).__name__)
            return False

    @staticmethod
    def _slot_reason_text(reason: str) -> str:
        return {
            "slot_taken": "Это время уже занято.",
            "master_not_qualified": "Мастер не выполняет эту услугу.",
            "master_day_off": "Мастер не работает в этот день.",
            "date_in_past": "Дата уже прошла.",
            "date_too_far": "Дата слишком далеко.",
            "outside_working_hours": "Время вне часов работы студии.",
            "too_late_to_book": "До начала слишком мало времени.",
        }.get(reason, "Это время недоступно.")

from __future__ import annotations

import os
import shutil
from datetime import date, datetime, time, timedelta
from pathlib import Path
from threading import RLock
from typing import Any, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .domain import Master, Service, format_date_excel, weekday_ru
from .security import normalize_phone, safe_excel_text


BOOKING_HEADERS = [
    "ID записи",
    "Создано",
    "Имя клиента",
    "Телефон",
    "Услуга",
    "Длительность, мин",
    "Цена, ₽",
    "Мастер",
    "Дата визита",
    "День недели",
    "Время начала",
    "Время окончания",
    "Статус",
    "Комментарий",
    "Источник",
    "Согласие ПД",
    "Время согласия",
    "ID чата",
    "Напоминание за 24 ч",
    "Заметка администратора",
]

LEAD_HEADERS = [
    "ID лида",
    "Создано",
    "Имя",
    "Телефон",
    "Что интересует",
    "Удобное время",
    "Почему не записался",
    "Следующий контакт",
    "Статус",
    "Согласие ПД",
    "Комментарий",
    "ID чата",
]

JOURNAL_HEADERS = [
    "Дата и время",
    "ID записи",
    "Событие",
    "Было",
    "Стало",
    "Причина",
    "Кто",
]

SHEET_BOOKINGS = "Записи"
SHEET_LEADS = "Лиды"
SHEET_JOURNAL = "Журнал"

_COLUMN_WIDTHS = {
    SHEET_BOOKINGS: [18, 16, 18, 18, 30, 14, 10, 14, 14, 14, 14, 14, 18, 36, 14, 14, 18, 16, 18, 28],
    SHEET_LEADS: [16, 16, 18, 18, 30, 22, 30, 18, 14, 14, 30, 16],
    SHEET_JOURNAL: [18, 18, 16, 22, 22, 30, 18],
}


class ExcelStoreError(RuntimeError):
    """Безопасная ошибка Excel-хранилища."""


def _as_display_date(value: Any) -> str:
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    return str(value or "").strip()


def _as_display_time(value: Any) -> str:
    if isinstance(value, datetime):
        return value.strftime("%H:%M")
    if isinstance(value, time):
        return value.strftime("%H:%M")
    text = str(value or "").strip()
    return text[:5] if len(text) >= 5 else text


def _display_now(value: datetime) -> str:
    return value.strftime("%d.%m.%Y %H:%M")


def _safe_int(value: Any, default: int = 0) -> int:
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return default


class ExcelStore:
    """Потокобезопасное Excel-хранилище записей, лидов и журнала."""

    def __init__(self, path: Path) -> None:
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.backup_dir = self.path.parent / "backups"
        self._lock = RLock()
        self._ensure()

    # ------------------------------------------------------------------ setup
    def _ensure(self) -> None:
        with self._lock:
            if self.path.exists():
                try:
                    wb = load_workbook(self.path)
                except Exception as exc:
                    raise ExcelStoreError(
                        "Не удалось открыть Excel-файл. Проверьте, что он не повреждён."
                    ) from exc
                changed = False
                changed |= self._ensure_sheet(wb, SHEET_BOOKINGS, BOOKING_HEADERS)
                changed |= self._ensure_sheet(wb, SHEET_LEADS, LEAD_HEADERS)
                changed |= self._ensure_sheet(wb, SHEET_JOURNAL, JOURNAL_HEADERS)
                if changed:
                    self._save(wb, backup=False)
            else:
                wb = Workbook()
                wb.remove(wb.active)
                for name, headers in (
                    (SHEET_BOOKINGS, BOOKING_HEADERS),
                    (SHEET_LEADS, LEAD_HEADERS),
                    (SHEET_JOURNAL, JOURNAL_HEADERS),
                ):
                    ws = wb.create_sheet(name)
                    ws.append(headers)
                    self._style_sheet(ws, headers)
                self._save(wb, backup=False)

    def _ensure_sheet(self, wb, name: str, headers: list[str]) -> bool:
        if name in wb.sheetnames:
            ws = wb[name]
            if ws.max_row == 1 and all(ws.cell(1, i + 1).value is None for i in range(len(headers))):
                ws.append(headers)
                self._style_sheet(ws, headers)
                return True
            return False
        ws = wb.create_sheet(name)
        ws.append(headers)
        self._style_sheet(ws, headers)
        return True

    def _style_sheet(self, ws, headers: list[str]) -> None:
        header_fill = PatternFill("solid", fgColor="1F4E78")
        header_font = Font(bold=True, color="FFFFFF")
        for index, _ in enumerate(headers, start=1):
            cell = ws.cell(1, index)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
        widths = _COLUMN_WIDTHS.get(ws.title, [18] * len(headers))
        for index, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(index)].width = width

    # ------------------------------------------------------------------ I/O
    def _load(self):
        try:
            return load_workbook(self.path)
        except Exception as exc:
            raise ExcelStoreError("Excel-файл недоступен или повреждён.") from exc

    def _save(self, wb, backup: bool = True) -> None:
        if backup and self.path.exists():
            self._backup_once_per_day()
        temp = self.path.with_name(self.path.name + ".tmp")
        try:
            wb.save(temp)
            os.replace(temp, self.path)
        except PermissionError as exc:
            raise ExcelStoreError(
                "Excel-файл открыт другой программой. Закройте его и попробуйте снова."
            ) from exc
        except Exception as exc:
            raise ExcelStoreError("Не удалось сохранить Excel-файл.") from exc
        finally:
            try:
                if temp.exists():
                    temp.unlink()
            except OSError:
                pass

    def _backup_once_per_day(self) -> None:
        try:
            self.backup_dir.mkdir(parents=True, exist_ok=True)
            backup = self.backup_dir / f"{self.path.stem}_{date.today():%Y%m%d}.xlsx"
            if not backup.exists() and self.path.exists():
                shutil.copy2(self.path, backup)
            # Не храним резервные копии бесконечно (персональные данные).
            cutoff = datetime.now().timestamp() - 30 * 86400
            for old in self.backup_dir.glob(f"{self.path.stem}_*.xlsx"):
                if old == backup:
                    continue
                try:
                    if old.stat().st_mtime < cutoff:
                        old.unlink()
                except OSError:
                    continue
        except OSError:
            # Резервная копия не должна ломать запись клиента.
            pass

    def _sheet(self, wb, name: str, headers: list[str]):
        if name not in wb.sheetnames:
            ws = wb.create_sheet(name)
            ws.append(headers)
            self._style_sheet(ws, headers)
            return ws
        return wb[name]

    def _append(self, ws, values: Iterable[Any]) -> int:
        row_index = ws.max_row + 1
        for col_index, value in enumerate(values, start=1):
            cell = ws.cell(row_index, col_index)
            if value is None:
                cell.value = "—"
                cell.data_type = "s"
            elif isinstance(value, (int, float)) and not isinstance(value, bool):
                cell.value = value
            else:
                text = safe_excel_text(value)
                cell.value = text
                # Явно оставляем строкой: защита от формул Excel (=, +, -, @).
                cell.data_type = "s"
            cell.alignment = Alignment(vertical="top", wrap_text=False)
        return row_index

    def _rows(self, ws) -> Iterable[dict]:
        headers = [ws.cell(1, i + 1).value for i in range(ws.max_column)]
        for row_index in range(2, ws.max_row + 1):
            values = [ws.cell(row_index, i + 1).value for i in range(len(headers))]
            if all(value in (None, "") for value in values):
                continue
            yield {str(header): value for header, value in zip(headers, values) if header}

    # ------------------------------------------------------------------ IDs
    def _next_id(self, ws, prefix: str, day: date) -> str:
        base = f"{prefix}-{day:%Y%m%d}-"
        max_seq = 0
        for row in self._rows(ws):
            value = str(row.get("ID записи") or row.get("ID лида") or "")
            if value.startswith(base):
                try:
                    max_seq = max(max_seq, int(value.rsplit("-", 1)[1]))
                except (ValueError, IndexError):
                    continue
        return f"{base}{max_seq + 1:04d}"

    # ------------------------------------------------------------------ bookings
    def all_bookings(self) -> list[dict]:
        with self._lock:
            wb = self._load()
            ws = self._sheet(wb, SHEET_BOOKINGS, BOOKING_HEADERS)
            result: list[dict] = []
            for row in self._rows(ws):
                result.append(
                    {
                        "id": str(row.get("ID записи") or "").strip(),
                        "created": str(row.get("Создано") or "").strip(),
                        "name": str(row.get("Имя клиента") or "").strip(),
                        "phone": str(row.get("Телефон") or "").strip(),
                        "service": str(row.get("Услуга") or "").strip(),
                        "duration": _safe_int(row.get("Длительность, мин")),
                        "price": _safe_int(row.get("Цена, ₽")),
                        "master": str(row.get("Мастер") or "").strip(),
                        "date": _as_display_date(row.get("Дата визита")),
                        "weekday": str(row.get("День недели") or "").strip(),
                        "start": _as_display_time(row.get("Время начала")),
                        "end": _as_display_time(row.get("Время окончания")),
                        "status": str(row.get("Статус") or "").strip(),
                        "comment": str(row.get("Комментарий") or "").strip(),
                        "source": str(row.get("Источник") or "").strip(),
                        "consent": str(row.get("Согласие ПД") or "").strip(),
                        "consent_at": str(row.get("Время согласия") or "").strip(),
                        "chat_id": str(row.get("ID чата") or "").strip(),
                        "reminder": str(row.get("Напоминание за 24 ч") or "").strip(),
                        "note": str(row.get("Заметка администратора") or "").strip(),
                        "row": row,
                    }
                )
            return result

    def find_bookings(self, phone: str) -> list[dict]:
        normalized = normalize_phone(phone)
        if not normalized:
            return []
        result = []
        for booking in self.all_bookings():
            if normalize_phone(booking.get("phone")) == normalized:
                result.append(booking)

        def _sort_key(item: dict):
            try:
                day = datetime.strptime(str(item.get("date") or ""), "%d.%m.%Y")
            except ValueError:
                day = datetime.min
            return day, str(item.get("start") or "")

        result.sort(key=_sort_key)
        return result

    def find_booking(self, booking_id: str) -> dict | None:
        target = str(booking_id or "").strip()
        if not target:
            return None
        for booking in self.all_bookings():
            if booking.get("id") == target:
                return booking
        return None

    def book_slot(
        self,
        *,
        client_name: str,
        phone: str,
        service: Service,
        master: Master,
        day: date,
        start: time,
        comment: str,
        consent_pd: bool,
        consent_at: datetime,
        source: str,
        chat_id: str,
        created_at: datetime,
    ) -> dict:
        with self._lock:
            wb = self._load()
            ws = self._sheet(wb, SHEET_BOOKINGS, BOOKING_HEADERS)
            normalized = normalize_phone(phone)
            if not normalized:
                raise ExcelStoreError("Неверный номер телефона.")

            # Идемпотентность: не создаём второй ряд на ту же запись.
            for existing in self._rows(ws):
                if (
                    normalize_phone(existing.get("Телефон")) == normalized
                    and _as_display_date(existing.get("Дата визита")) == format_date_excel(day)
                    and _as_display_time(existing.get("Время начала")) == start.strftime("%H:%M")
                    and str(existing.get("Статус") or "").strip().lower()
                    not in {"отменена клиентом", "отменена администратором", "отменена", "не пришёл", "не пришел"}
                ):
                    return {
                        "ok": False,
                        "error": "duplicate_booking",
                        "message": "У клиента уже есть запись на это время.",
                        "booking_id": str(existing.get("ID записи") or ""),
                    }

            booking_id = self._next_id(ws, "MIL", day)
            end_dt = datetime.combine(day, start) + timedelta(minutes=service.duration_min)
            end_time = end_dt.time()
            values = [
                booking_id,
                _display_now(created_at),
                client_name,
                normalized,
                service.name,
                service.duration_min,
                service.price,
                master.name,
                format_date_excel(day),
                weekday_ru(day),
                start.strftime("%H:%M"),
                end_time.strftime("%H:%M"),
                "Подтверждена",
                comment or "—",
                source or "ВКонтакте",
                "Да" if consent_pd else "Нет",
                _display_now(consent_at),
                str(chat_id),
                "Нет",
                "—",
            ]
            self._append(ws, values)
            self._append_journal(
                wb,
                created_at,
                booking_id,
                "Создана",
                "—",
                "Подтверждена",
                "Запись создана ботом",
                "Милана-бот",
            )
            self._save(wb)
            return {
                "ok": True,
                "booking_id": booking_id,
                "status": "Подтверждена",
                "date": day.isoformat(),
                "date_display": format_date_excel(day),
                "start": start.strftime("%H:%M"),
                "end": end_time.strftime("%H:%M"),
                "master_name": master.name,
                "service": service.name,
                "price": service.price,
            }

    def cancel_booking(
        self,
        booking_id: str,
        reason: str,
        now: datetime,
        *,
        by_admin: bool = False,
    ) -> dict:
        with self._lock:
            wb = self._load()
            ws = self._sheet(wb, SHEET_BOOKINGS, BOOKING_HEADERS)
            new_status = "Отменена администратором" if by_admin else "Отменена клиентом"
            who = "Администратор (через бота)" if by_admin else "Милана-бот"
            for row_index in range(2, ws.max_row + 1):
                if str(ws.cell(row_index, 1).value or "").strip() != str(booking_id):
                    continue
                old_status = str(ws.cell(row_index, 13).value or "—")
                if old_status.strip().lower() in {"отменена клиентом", "отменена администратором", "отменена"}:
                    return {"ok": False, "error": "already_cancelled", "message": "Запись уже отменена."}
                ws.cell(row_index, 13).value = new_status
                ws.cell(row_index, 13).data_type = "s"
                ws.cell(row_index, 19).value = "Отменено"
                ws.cell(row_index, 19).data_type = "s"
                self._append_journal(
                    wb,
                    now,
                    booking_id,
                    "Отменена",
                    old_status,
                    new_status,
                    reason or "Клиент не сможет прийти",
                    who,
                )
                self._save(wb)
                return {"ok": True, "booking_id": booking_id, "status": new_status}
        return {"ok": False, "error": "not_found", "message": "Запись не найдена."}

    def reschedule_booking(
        self,
        booking_id: str,
        *,
        day: date,
        start: time,
        end: time,
        master: Master,
        now: datetime,
        reason: str = "Перенос по просьбе клиента",
    ) -> dict:
        with self._lock:
            wb = self._load()
            ws = self._sheet(wb, SHEET_BOOKINGS, BOOKING_HEADERS)
            for row_index in range(2, ws.max_row + 1):
                if str(ws.cell(row_index, 1).value or "").strip() != str(booking_id):
                    continue
                old = (
                    f"{_as_display_date(ws.cell(row_index, 9).value)} "
                    f"{_as_display_time(ws.cell(row_index, 11).value)}"
                )
                ws.cell(row_index, 8).value = master.name
                ws.cell(row_index, 8).data_type = "s"
                ws.cell(row_index, 9).value = format_date_excel(day)
                ws.cell(row_index, 9).data_type = "s"
                ws.cell(row_index, 10).value = weekday_ru(day)
                ws.cell(row_index, 10).data_type = "s"
                ws.cell(row_index, 11).value = start.strftime("%H:%M")
                ws.cell(row_index, 11).data_type = "s"
                ws.cell(row_index, 12).value = end.strftime("%H:%M")
                ws.cell(row_index, 12).data_type = "s"
                ws.cell(row_index, 13).value = "Перенесена"
                ws.cell(row_index, 13).data_type = "s"
                ws.cell(row_index, 19).value = "Нет"
                ws.cell(row_index, 19).data_type = "s"
                new = f"{format_date_excel(day)} {start.strftime('%H:%M')}"
                self._append_journal(wb, now, booking_id, "Перенесена", old, new, reason, "Милана-бот")
                self._save(wb)
                return {
                    "ok": True,
                    "booking_id": booking_id,
                    "date": day.isoformat(),
                    "date_display": format_date_excel(day),
                    "start": start.strftime("%H:%M"),
                    "end": end.strftime("%H:%M"),
                    "master_name": master.name,
                    "status": "Перенесена",
                }
        return {"ok": False, "error": "not_found", "message": "Запись не найдена."}

    # ------------------------------------------------------------------ leads
    def save_lead(
        self,
        *,
        client_name: str,
        phone: str,
        interest: str,
        preferred_time: str,
        reason_not_booked: str,
        next_contact_at: str,
        status: str,
        consent_pd: bool,
        comment: str,
        chat_id: str,
        created_at: datetime,
    ) -> dict:
        with self._lock:
            wb = self._load()
            ws = self._sheet(wb, SHEET_LEADS, LEAD_HEADERS)
            lead_id = self._next_id(ws, "LEAD", created_at.date())
            values = [
                lead_id,
                _display_now(created_at),
                client_name,
                normalize_phone(phone) if phone else "",
                interest,
                preferred_time,
                reason_not_booked,
                next_contact_at,
                status or "Новый",
                "Да" if consent_pd else "Нет",
                comment,
                str(chat_id),
            ]
            self._append(ws, [value or "—" for value in values])
            self._save(wb)
            return {"ok": True, "lead_id": lead_id, "status": status or "Новый"}

    # ------------------------------------------------------------------ reminders
    def mark_reminder(self, booking_id: str, status: str) -> bool:
        with self._lock:
            wb = self._load()
            ws = self._sheet(wb, SHEET_BOOKINGS, BOOKING_HEADERS)
            for row_index in range(2, ws.max_row + 1):
                if str(ws.cell(row_index, 1).value or "").strip() == str(booking_id):
                    ws.cell(row_index, 19).value = status
                    ws.cell(row_index, 19).data_type = "s"
                    self._save(wb)
                    return True
        return False

    # ------------------------------------------------------------------ journal
    def _append_journal(
        self,
        wb,
        now: datetime,
        booking_id: str,
        event: str,
        before: str,
        after: str,
        reason: str,
        who: str,
    ) -> None:
        ws = self._sheet(wb, SHEET_JOURNAL, JOURNAL_HEADERS)
        self._append(
            ws,
            [
                _display_now(now),
                booking_id,
                event,
                before,
                after,
                reason,
                who,
            ],
        )

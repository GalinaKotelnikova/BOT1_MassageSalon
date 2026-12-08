from __future__ import annotations

from datetime import date, datetime, time, timedelta
from typing import Iterable

from .domain import (
    BUFFER_MIN,
    HORIZON_DAYS,
    INACTIVE_STATUSES,
    MASTER_WORKDAYS,
    MASTERS,
    MIN_LEAD_MIN,
    SLOT_STEP_MIN,
    WORK_END,
    WORK_START,
    Master,
    Service,
    find_master_by_name,
    format_date_full_ru,
    format_date_ru,
    format_time,
    weekday_ru,
)


def parse_date(value: object) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value or "").strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def parse_time(value: object) -> time | None:
    if isinstance(value, datetime):
        return value.time().replace(second=0, microsecond=0)
    if isinstance(value, time):
        return value.replace(second=0, microsecond=0)
    text = str(value or "").strip()
    for fmt in ("%H:%M", "%H:%M:%S"):
        try:
            return datetime.strptime(text, fmt).time()
        except ValueError:
            continue
    return None


def combine(day: date, at: time, tz) -> datetime:
    return datetime.combine(day, at, tzinfo=tz)


def to_minutes(value: time) -> int:
    return value.hour * 60 + value.minute


def from_minutes(total: int) -> time:
    total = max(0, min(total, 23 * 60 + 59))
    return time(total // 60, total % 60)


def is_active_status(status: object) -> bool:
    return str(status or "").strip().lower() not in INACTIVE_STATUSES


def _row_master(booking: dict) -> Master | None:
    return find_master_by_name(booking.get("master", ""))


def _row_interval(booking: dict, tz) -> tuple[datetime, datetime] | None:
    day = parse_date(booking.get("date"))
    start = parse_time(booking.get("start"))
    end = parse_time(booking.get("end"))
    if not day or not start or not end:
        return None
    return combine(day, start, tz), combine(day, end, tz)


def booking_start(booking: dict, tz) -> datetime | None:
    day = parse_date(booking.get("date"))
    start = parse_time(booking.get("start"))
    if not day or not start:
        return None
    return combine(day, start, tz)


def booking_end(booking: dict, tz) -> datetime | None:
    day = parse_date(booking.get("date"))
    end = parse_time(booking.get("end"))
    if not day or not end:
        return None
    return combine(day, end, tz)


def check_slot(
    service: Service,
    master: Master,
    day: date,
    start: time,
    bookings: Iterable[dict],
    now: datetime,
    tz,
    ignore_booking_id: str | None = None,
) -> str | None:
    """Возвращает код причины, почему слот недоступен, или None, если слот свободен."""
    if master.id not in service.master_ids:
        return "master_not_qualified"
    if day.weekday() not in MASTER_WORKDAYS.get(master.id, set()):
        return "master_day_off"
    if day < now.date():
        return "date_in_past"
    if day > now.date() + timedelta(days=HORIZON_DAYS):
        return "date_too_far"

    start_min = to_minutes(start)
    end_min = start_min + service.duration_min
    if start_min < to_minutes(WORK_START) or end_min > to_minutes(WORK_END):
        return "outside_working_hours"

    starts_at = combine(day, start, tz)
    if starts_at < now + timedelta(minutes=MIN_LEAD_MIN):
        return "too_late_to_book"

    candidate_start = starts_at
    candidate_end = starts_at + timedelta(minutes=service.duration_min)
    candidate_block_end = candidate_end + timedelta(minutes=BUFFER_MIN)

    for booking in bookings:
        if ignore_booking_id and str(booking.get("id")) == str(ignore_booking_id):
            continue
        if not is_active_status(booking.get("status")):
            continue
        row_master = _row_master(booking)
        if not row_master or row_master.id != master.id:
            continue
        interval = _row_interval(booking, tz)
        if not interval:
            continue
        existing_start, existing_end = interval
        existing_block_end = existing_end + timedelta(minutes=BUFFER_MIN)
        if candidate_start < existing_block_end and existing_start < candidate_block_end:
            return "slot_taken"
    return None


def find_free_slots(
    service: Service,
    date_from: object,
    date_to: object,
    bookings: Iterable[dict],
    now: datetime,
    tz,
    master_id: str | None = None,
    preferred_time: object | None = None,
    limit: int = 8,
) -> list[dict]:
    start_day = parse_date(date_from) or now.date()
    end_day = parse_date(date_to) or (start_day + timedelta(days=7))

    today = now.date()
    start_day = max(start_day, today)
    end_day = min(end_day, today + timedelta(days=HORIZON_DAYS))
    if end_day < start_day:
        return []

    bookings_list = list(bookings)
    master_ids = [master_id] if master_id else list(service.master_ids)
    preferred = parse_time(preferred_time)
    preferred_min = to_minutes(preferred) if preferred else None

    found: list[dict] = []
    seen_slots: set[tuple[str, str]] = set()
    current = start_day
    while current <= end_day:
        for mid in master_ids:
            master = MASTERS.get(mid)
            if not master or current.weekday() not in MASTER_WORKDAYS.get(master.id, set()):
                continue
            cursor = to_minutes(WORK_START)
            last_start = to_minutes(WORK_END) - service.duration_min
            while cursor <= last_start:
                slot_time = from_minutes(cursor)
                cursor += SLOT_STEP_MIN
                key = (current.isoformat(), slot_time.strftime("%H:%M"))
                if key in seen_slots:
                    continue
                reason = check_slot(service, master, current, slot_time, bookings_list, now, tz)
                if reason is not None:
                    continue
                end_time = (datetime.combine(current, slot_time) + timedelta(minutes=service.duration_min)).time()
                seen_slots.add(key)
                found.append(
                    {
                        "date": current.isoformat(),
                        "date_display": format_date_ru(current),
                        "weekday": weekday_ru(current),
                        "date_full": format_date_full_ru(current),
                        "start": slot_time.strftime("%H:%M"),
                        "end": end_time.strftime("%H:%M"),
                        "master_id": master.id,
                        "master_name": master.name,
                    }
                )
        current += timedelta(days=1)

    if preferred_min is not None:
        def score(slot: dict) -> tuple[int, str, str]:
            slot_min = to_minutes(parse_time(slot["start"]) or time(0, 0))
            return abs(slot_min - preferred_min), slot["date"], slot["start"]

        found.sort(key=score)
    else:
        found.sort(key=lambda slot: (slot["date"], slot["start"], slot["master_name"]))

    return found[:limit]


def cancel_allowed(booking: dict, now: datetime, tz, min_hours: int = 3) -> bool:
    start = booking_start(booking, tz)
    if not start:
        return False
    return start - now >= timedelta(hours=min_hours)


def format_slot_summary(slot: dict, service: Service, master_name: str) -> str:
    return (
        f"{slot['date_full']} в {slot['start']} — {service.name}, "
        f"{service.duration_min} мин, мастер {master_name}"
    )

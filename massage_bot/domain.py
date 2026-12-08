from __future__ import annotations

from dataclasses import dataclass
from datetime import date, time
from typing import Iterable

from zoneinfo import ZoneInfo


STUDIO_NAME = "Студия массажа «МИЛАНА»"
STUDIO_ADDRESS = "г. Казань, ул. Примерная, д. 10, вход со двора"
STUDIO_TZ = ZoneInfo("Europe/Moscow")

WORK_START = time(10, 0)
WORK_END = time(21, 0)
SLOT_STEP_MIN = 30
BUFFER_MIN = 15
MIN_LEAD_MIN = 120
HORIZON_DAYS = 60

# Статусы, при которых запись больше не занимает слот.
INACTIVE_STATUSES = {
    "отменена клиентом",
    "отменена администратором",
    "отменена",
    "не пришёл",
    "не пришел",
}

WEEKDAYS_RU = (
    "понедельник",
    "вторник",
    "среда",
    "четверг",
    "пятница",
    "суббота",
    "воскресенье",
)

MONTHS_RU_GENITIVE = (
    "",
    "января",
    "февраля",
    "марта",
    "апреля",
    "мая",
    "июня",
    "июля",
    "августа",
    "сентября",
    "октября",
    "ноября",
    "декабря",
)


@dataclass(frozen=True)
class Service:
    id: str
    name: str
    duration_min: int
    price: int
    master_ids: tuple[str, ...]
    description: str


@dataclass(frozen=True)
class Master:
    id: str
    name: str
    profile: str
    service_ids: tuple[str, ...]
    description: str


SERVICES: dict[str, Service] = {
    "S1": Service(
        id="S1",
        name="Классический массаж тела",
        duration_min=60,
        price=3000,
        master_ids=("M1",),
        description="Общее оздоровление, снятие усталости, улучшение тонуса мышц.",
    ),
    "S2": Service(
        id="S2",
        name="Расслабляющий СПА-массаж",
        duration_min=90,
        price=4500,
        master_ids=("M1", "M3"),
        description="Глубокая релаксация с ароматическими маслами и горячими полотенцами.",
    ),
    "S3": Service(
        id="S3",
        name="Спортивный массаж",
        duration_min=60,
        price=3500,
        master_ids=("M2",),
        description="Восстановление после тренировок, проработка глубоких мышц, снятие боли.",
    ),
    "S4": Service(
        id="S4",
        name="Лимфодренажный массаж",
        duration_min=60,
        price=3800,
        master_ids=("M1",),
        description="Снятие отёков, улучшение микроциркуляции, лёгкий дренажный эффект.",
    ),
    "S5": Service(
        id="S5",
        name="Антицеллюлитный массаж",
        duration_min=60,
        price=3500,
        master_ids=("M1",),
        description="Активная проработка проблемных зон, улучшение рельефа кожи.",
    ),
    "S6": Service(
        id="S6",
        name="Массаж спины и шеи",
        duration_min=30,
        price=2000,
        master_ids=("M2",),
        description="Экспресс-помощь при сидячей работе, зажимах и напряжении.",
    ),
    "S7": Service(
        id="S7",
        name="Тайский традиционный массаж",
        duration_min=90,
        price=5000,
        master_ids=("M3",),
        description="Работа с энергетическими линиями, растяжка, восстановление гибкости.",
    ),
    "S8": Service(
        id="S8",
        name="Массаж лица и головы",
        duration_min=30,
        price=1800,
        master_ids=("M3",),
        description="Снятие напряжения мимических мышц, улучшение цвета лица, помощь при головной боли.",
    ),
}

MASTERS: dict[str, Master] = {
    "M1": Master(
        id="M1",
        name="Анна",
        profile="Универсал",
        service_ids=("S1", "S2", "S4", "S5"),
        description="Универсальный мастер, комфортный темп, хорошо подходит для первого визита.",
    ),
    "M2": Master(
        id="M2",
        name="Дмитрий",
        profile="Спортивный / лечебный",
        service_ids=("S3", "S6"),
        description="Глубоко прорабатывает мышцы, специализируется на спине и шее.",
    ),
    "M3": Master(
        id="M3",
        name="Алина",
        profile="СПА и экзотика",
        service_ids=("S2", "S7", "S8"),
        description="СПА и тайский массаж, мягкая глубокая релаксация, работа с лицом и головой.",
    ),
}

SERVICE_BY_ID = {key.lower(): value for key, value in SERVICES.items()}
MASTER_BY_ID = {key.lower(): value for key, value in MASTERS.items()}
MASTER_BY_NAME = {master.name.lower(): master for master in MASTERS.values()}

# По умолчанию все мастера работают ежедневно. Если нужно — замените наборы дней.
# 0 = понедельник, 6 = воскресенье.
MASTER_WORKDAYS: dict[str, set[int]] = {master_id: set(range(7)) for master_id in MASTERS}


def get_service(service_id: str) -> Service | None:
    return SERVICE_BY_ID.get(str(service_id).strip().lower())


def get_master(master_id: str) -> Master | None:
    return MASTER_BY_ID.get(str(master_id).strip().lower())


def find_master_by_name(name: str) -> Master | None:
    return MASTER_BY_NAME.get(str(name).strip().lower())


def service_masters(service: Service) -> Iterable[Master]:
    for master_id in service.master_ids:
        master = MASTERS.get(master_id)
        if master:
            yield master


def weekday_ru(value: date) -> str:
    return WEEKDAYS_RU[value.weekday()]


def format_date_ru(value: date) -> str:
    return f"{value.day} {MONTHS_RU_GENITIVE[value.month]} {value.year}"


def format_date_full_ru(value: date) -> str:
    return f"{weekday_ru(value)}, {format_date_ru(value)}"


def format_date_excel(value: date) -> str:
    return value.strftime("%d.%m.%Y")


def format_time(value: time) -> str:
    return value.strftime("%H:%M")


def format_price(value: int) -> str:
    return f"{value:,}".replace(",", " ") + " ₽"

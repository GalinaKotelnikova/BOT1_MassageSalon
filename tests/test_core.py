from __future__ import annotations

import tempfile
import unittest
from datetime import date, datetime, time
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

from massage_bot.domain import MASTERS, SERVICES
from massage_bot.excel_store import ExcelStore
from massage_bot.schedule import check_slot, find_free_slots
from massage_bot.security import (
    is_safe_long_poll_url,
    normalize_phone,
    safe_excel_text,
)
from massage_bot.storage import Storage
from massage_bot.tools import ToolContext, Toolbox
from massage_bot.vk_client import split_text


TZ = ZoneInfo("Europe/Moscow")
NOW = datetime(2026, 12, 5, 10, 0, tzinfo=TZ)


class CoreTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.excel = ExcelStore(self.root / "MILANA_CRM.xlsx")
        self.storage = Storage(self.root / "bot.sqlite3")
        self.toolbox = Toolbox(
            excel=self.excel,
            storage=self.storage,
            tz=TZ,
            now_fn=lambda: NOW,
        )
        self.ctx = ToolContext(peer_id=123456, user_id=654321, consent_granted=True)

    def tearDown(self) -> None:
        self.storage.close()
        self.tmp.cleanup()

    def test_phone_normalization(self) -> None:
        self.assertEqual(normalize_phone("8 (900) 123-45-67"), "+79001234567")
        self.assertEqual(normalize_phone("89001234567"), "+79001234567")
        self.assertEqual(normalize_phone("+7 900 123 45 67"), "+79001234567")
        self.assertEqual(normalize_phone("9001234567"), "+79001234567")
        self.assertEqual(normalize_phone("9 001 234-56-7"), "+79001234567")
        self.assertIsNone(normalize_phone("123"))
        self.assertIsNone(normalize_phone("1234567890"))
        self.assertIsNone(normalize_phone("+7 000 000 00 00"))

    def test_vk_url_allowlist(self) -> None:
        self.assertTrue(is_safe_long_poll_url("https://lp.vk.com/wh123"))
        self.assertTrue(is_safe_long_poll_url("https://im.vk.com/abc"))
        self.assertFalse(is_safe_long_poll_url("http://lp.vk.com/wh123"))
        self.assertFalse(is_safe_long_poll_url("https://evil.example.com/"))
        self.assertFalse(is_safe_long_poll_url("https://lp.vk.com.evil.example/"))

    def test_slot_busy_and_buffer(self) -> None:
        service = SERVICES["S1"]
        master = MASTERS["M1"]
        result = self.excel.book_slot(
            client_name="Ольга",
            phone="+79001234567",
            service=service,
            master=master,
            day=date(2026, 12, 6),
            start=time(12, 0),
            comment="Тест",
            consent_pd=True,
            consent_at=NOW,
            source="test",
            chat_id="1",
            created_at=NOW,
        )
        self.assertTrue(result["ok"])

        bookings = self.excel.all_bookings()
        self.assertIsNotNone(
            check_slot(service, master, date(2026, 12, 6), time(12, 30), bookings, NOW, TZ)
        )
        self.assertIsNotNone(
            check_slot(service, master, date(2026, 12, 6), time(13, 0), bookings, NOW, TZ)
        )
        self.assertIsNone(
            check_slot(service, master, date(2026, 12, 6), time(13, 30), bookings, NOW, TZ)
        )

        slots = find_free_slots(
            service,
            date(2026, 12, 6),
            date(2026, 12, 6),
            bookings,
            NOW,
            TZ,
            limit=50,
        )
        starts = {slot["start"] for slot in slots}
        self.assertNotIn("12:00", starts)
        self.assertNotIn("13:00", starts)
        self.assertIn("13:30", starts)

    def test_working_hours(self) -> None:
        service = SERVICES["S1"]
        master = MASTERS["M1"]
        self.assertEqual(
            check_slot(service, master, date(2026, 12, 6), time(20, 30), [], NOW, TZ),
            "outside_working_hours",
        )
        self.assertEqual(
            check_slot(service, master, date(2026, 12, 6), time(9, 0), [], NOW, TZ),
            "outside_working_hours",
        )

    def test_duplicate_booking_prevented(self) -> None:
        service = SERVICES["S1"]
        master = MASTERS["M1"]
        first = self.excel.book_slot(
            client_name="Ольга",
            phone="+79001234567",
            service=service,
            master=master,
            day=date(2026, 12, 6),
            start=time(12, 0),
            comment="",
            consent_pd=True,
            consent_at=NOW,
            source="test",
            chat_id="1",
            created_at=NOW,
        )
        second = self.excel.book_slot(
            client_name="Ольга",
            phone="+79001234567",
            service=service,
            master=master,
            day=date(2026, 12, 6),
            start=time(12, 0),
            comment="",
            consent_pd=True,
            consent_at=NOW,
            source="test",
            chat_id="1",
            created_at=NOW,
        )
        self.assertTrue(first["ok"])
        self.assertFalse(second["ok"])
        self.assertEqual(second["error"], "duplicate_booking")

    def test_excel_formula_injection_is_text(self) -> None:
        payload = '=HYPERLINK("https://evil.example","click")'
        self.excel.save_lead(
            client_name=payload,
            phone="",
            interest=payload,
            preferred_time="",
            reason_not_booked="",
            next_contact_at="",
            status="Новый",
            consent_pd=False,
            comment=payload,
            chat_id="1",
            created_at=NOW,
        )
        wb = load_workbook(self.excel.path)
        ws = wb["Лиды"]
        cell = ws.cell(2, 3)
        self.assertEqual(cell.data_type, "s")
        self.assertEqual(cell.value, safe_excel_text(payload))
        # В книге не должно быть вычисляемых формул из пользовательских данных.
        for row in ws.iter_rows(min_row=2):
            for item in row:
                self.assertNotEqual(item.data_type, "f")

    def test_booking_tool_requires_consent(self) -> None:
        result = self.toolbox.dispatch(
            "book_slot",
            {
                "client_name": "Ольга",
                "phone": "+79001234567",
                "service_id": "S1",
                "master_id": "M1",
                "date": "2026-12-06",
                "start": "12:00",
                "consent_pd": False,
            },
            self.ctx,
        )
        self.assertFalse(result["ok"])
        self.assertEqual(result["error"], "consent_required")

    def test_booking_tool_creates_excel_row_and_reminder(self) -> None:
        result = self.toolbox.dispatch(
            "book_slot",
            {
                "client_name": "Ольга",
                "phone": "+7 900 123-45-67",
                "service_id": "S2",
                "master_id": "M3",
                "date": "2026-12-07",
                "start": "18:30",
                "comment": "Среднее давление",
                "consent_pd": True,
            },
            self.ctx,
        )
        self.assertTrue(result["ok"], result)
        self.assertTrue(result["booking_id"].startswith("MIL-20261207-"))
        self.assertTrue(result["reminder_scheduled"])
        bookings = self.excel.all_bookings()
        self.assertEqual(len(bookings), 1)
        self.assertEqual(bookings[0]["master"], "Алина")
        self.assertEqual(bookings[0]["status"], "Подтверждена")
        due = self.storage.due_reminders(datetime(2026, 12, 7, 18, 0, tzinfo=TZ))
        self.assertEqual(len(due), 1)

    def test_booking_notifies_admin(self) -> None:
        class FakeVK:
            def __init__(self) -> None:
                self.sent: list[tuple[int, str]] = []

            def send_message(self, peer_id: int, text: str, **_: object):
                self.sent.append((int(peer_id), text))
                return [1]

        vk = FakeVK()
        toolbox = Toolbox(
            excel=self.excel,
            storage=self.storage,
            vk=vk,
            admin_peer_id=16008857,
            tz=TZ,
            now_fn=lambda: NOW,
        )
        result = toolbox.dispatch(
            "book_slot",
            {
                "client_name": "Ольга",
                "phone": "9001234567",
                "service_id": "S1",
                "master_id": "M1",
                "date": "2026-12-10",
                "start": "12:00",
                "comment": "Без особенностей",
                "consent_pd": True,
            },
            self.ctx,
        )
        self.assertTrue(result["ok"], result)
        self.assertTrue(result["admin_notified"])
        self.assertEqual(len(vk.sent), 1)
        self.assertEqual(vk.sent[0][0], 16008857)
        self.assertIn("Новая запись", vk.sent[0][1])
        self.assertIn("+79001234567", vk.sent[0][1])
        # В Excel номер тоже сохранён в нормализованном виде.
        self.assertEqual(self.excel.all_bookings()[0]["phone"], "+79001234567")

    def test_booking_accepts_phone_starting_with_8(self) -> None:
        result = self.toolbox.dispatch(
            "book_slot",
            {
                "client_name": "Ольга",
                "phone": "8 900 123-45-67",
                "service_id": "S1",
                "master_id": "M1",
                "date": "2026-12-11",
                "start": "12:00",
                "consent_pd": True,
            },
            self.ctx,
        )
        self.assertTrue(result["ok"], result)
        self.assertEqual(self.excel.all_bookings()[0]["phone"], "+79001234567")

    def test_rate_limit(self) -> None:
        allowed, _ = self.storage.consume_rate(1, 2, 10)
        self.assertTrue(allowed)
        allowed, _ = self.storage.consume_rate(1, 2, 10)
        self.assertTrue(allowed)
        allowed, reason = self.storage.consume_rate(1, 2, 10)
        self.assertFalse(allowed)
        self.assertEqual(reason, "minute")

    def test_text_splitting(self) -> None:
        chunks = split_text("А" * 9000, limit=3900)
        self.assertGreaterEqual(len(chunks), 3)
        self.assertTrue(all(len(chunk) <= 3900 for chunk in chunks))

    def test_booking_requires_server_side_consent(self) -> None:
        ctx = ToolContext(peer_id=777, user_id=777, consent_granted=False)
        args = {
            "client_name": "Ольга",
            "phone": "+79001234567",
            "service_id": "S1",
            "master_id": "M1",
            "date": "2026-12-08",
            "start": "11:00",
            "consent_pd": True,
        }
        blocked = self.toolbox.dispatch("book_slot", args, ctx)
        self.assertFalse(blocked["ok"])
        self.assertEqual(blocked["error"], "consent_required")

        self.storage.grant_consent(ctx.peer_id)
        allowed = self.toolbox.dispatch("book_slot", args, ctx)
        self.assertTrue(allowed["ok"], allowed)

    def test_client_cannot_manage_foreign_booking(self) -> None:
        created = self.toolbox.dispatch(
            "book_slot",
            {
                "client_name": "Ольга",
                "phone": "+79001234567",
                "service_id": "S1",
                "master_id": "M1",
                "date": "2026-12-09",
                "start": "12:00",
                "consent_pd": True,
            },
            self.ctx,
        )
        self.assertTrue(created["ok"], created)
        booking_id = created["booking_id"]

        stranger = ToolContext(peer_id=999, user_id=999, consent_granted=True)
        foreign = self.toolbox.dispatch(
            "cancel_booking",
            {"booking_id": booking_id, "reason": "Чужая отмена"},
            stranger,
        )
        self.assertFalse(foreign["ok"])
        self.assertEqual(foreign["error"], "forbidden")

        own = self.toolbox.dispatch(
            "cancel_booking",
            {"booking_id": booking_id, "reason": "Планы изменились"},
            self.ctx,
        )
        self.assertTrue(own["ok"], own)
        self.assertEqual(own["status"], "Отменена клиентом")

    def test_owner_can_find_only_own_bookings(self) -> None:
        created = self.toolbox.dispatch(
            "book_slot",
            {
                "client_name": "Ольга",
                "phone": "+79001234567",
                "service_id": "S1",
                "master_id": "M1",
                "date": "2026-12-10",
                "start": "12:00",
                "consent_pd": True,
            },
            self.ctx,
        )
        self.assertTrue(created["ok"], created)

        stranger = ToolContext(peer_id=999, user_id=999, consent_granted=True)
        foreign = self.toolbox.dispatch("find_bookings", {"phone": "+79001234567"}, stranger)
        self.assertEqual(foreign["count"], 0)
        self.assertTrue(foreign["note"])

        own = self.toolbox.dispatch("find_bookings", {"phone": "+79001234567"}, self.ctx)
        self.assertEqual(own["count"], 1)

    def test_lead_without_consent_is_anonymized(self) -> None:
        blocked = self.toolbox.dispatch(
            "save_lead",
            {
                "client_name": "Ольга",
                "phone": "+79001234567",
                "interest": "СПА",
                "consent_pd": True,
            },
            ToolContext(peer_id=555, user_id=555, consent_granted=False),
        )
        self.assertFalse(blocked["ok"])
        self.assertEqual(blocked["error"], "consent_required")

        anonymous = self.toolbox.dispatch(
            "save_lead",
            {
                "client_name": "Ольга",
                "interest": "СПА",
                "consent_pd": False,
            },
            ToolContext(peer_id=555, user_id=555, consent_granted=False),
        )
        self.assertTrue(anonymous["ok"], anonymous)
        wb = load_workbook(self.excel.path)
        ws = wb["Лиды"]
        self.assertEqual(ws.cell(2, 3).value, "Без имени")

    def test_consent_detection(self) -> None:
        from massage_bot.app import detect_consent

        question = "Для записи нужно ваше согласие на обработку персональных данных. Подтверждаете?"
        self.assertEqual(detect_consent("Да", question), (True, False))
        self.assertEqual(detect_consent("Нет", question), (False, True))
        self.assertEqual(
            detect_consent("Согласна на обработку персональных данных", ""),
            (True, False),
        )
        self.assertEqual(detect_consent("Да", "Всё верно?"), (False, False))


if __name__ == "__main__":
    unittest.main()

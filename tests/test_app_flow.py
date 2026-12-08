from __future__ import annotations

import json
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path
from types import SimpleNamespace

from massage_bot.app import MilanaBot
from massage_bot.domain import STUDIO_TZ
from massage_bot.excel_store import ExcelStore
from massage_bot.storage import Storage
from massage_bot.tools import Toolbox


class FakeVK:
    def __init__(self) -> None:
        self.sent: list[tuple[int, str]] = []

    def send_message(self, peer_id: int, text: str, **_: object):
        self.sent.append((int(peer_id), text))
        return [1]

    def set_activity(self, peer_id: int, activity_type: str = "typing") -> None:
        return None


class FakeLLM:
    def __init__(self, arguments: dict) -> None:
        self.arguments = arguments
        self.calls = 0

    def chat(self, messages, tools=None, *, max_tokens: int = 900):
        self.calls += 1
        if self.calls == 1:
            return {
                "role": "assistant",
                "content": "",
                "tool_calls": [
                    {
                        "id": "call_1",
                        "type": "function",
                        "function": {
                            "name": "book_slot",
                            "arguments": json.dumps(self.arguments, ensure_ascii=False),
                        },
                    }
                ],
            }
        return {"role": "assistant", "content": "Готово, записала вас 🌿"}


class AppFlowTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.storage = Storage(self.root / "bot.sqlite3")
        self.excel = ExcelStore(self.root / "MILANA_CRM.xlsx")
        self.vk = FakeVK()
        self.peer_id = 123456

    def tearDown(self) -> None:
        self.storage.close()
        self.tmp.cleanup()

    def test_consent_then_booking_tool_flow(self) -> None:
        visit = date.today() + timedelta(days=7)
        arguments = {
            "client_name": "Ольга",
            "phone": "+79001234567",
            "service_id": "S1",
            "master_id": "M1",
            "date": visit.isoformat(),
            "start": "12:00",
            "comment": "Без особенностей",
            "consent_pd": True,
        }
        llm = FakeLLM(arguments)
        settings = SimpleNamespace(
            vk_group_id=1,
            vk_admin_peer_id=None,
            max_input_chars=2000,
            studio_tz=STUDIO_TZ,
            max_user_messages_per_minute=20,
            max_user_messages_per_day=300,
        )
        toolbox = Toolbox(
            excel=self.excel,
            storage=self.storage,
            vk=self.vk,
            admin_peer_id=None,
            tz=STUDIO_TZ,
        )
        bot = MilanaBot(
            settings=settings,
            storage=self.storage,
            excel=self.excel,
            vk=self.vk,
            llm=llm,
            toolbox=toolbox,
            system_prompt="Ты Милана.",
        )

        # Бот ранее задал вопрос о согласии, клиент отвечает «Да».
        self.storage.add_message(
            self.peer_id,
            "assistant",
            "Для записи нужно ваше согласие на обработку персональных данных. Подтверждаете?",
        )
        bot.handle_update(
            {
                "type": "message_new",
                "event_id": "evt-1",
                "object": {
                    "message": {
                        "from_id": self.peer_id,
                        "peer_id": self.peer_id,
                        "out": 0,
                        "text": "Да",
                    }
                },
            }
        )

        bookings = self.excel.all_bookings()
        self.assertEqual(len(bookings), 1, bookings)
        self.assertEqual(bookings[0]["name"], "Ольга")
        self.assertEqual(bookings[0]["status"], "Подтверждена")
        self.assertTrue(self.storage.has_recent_consent(self.peer_id))
        self.assertTrue(self.vk.sent)
        self.assertIn("записала", self.vk.sent[-1][1].lower())

    def test_duplicate_event_is_ignored(self) -> None:
        visit = date.today() + timedelta(days=8)
        llm = FakeLLM(
            {
                "client_name": "Ольга",
                "phone": "+79001234567",
                "service_id": "S1",
                "master_id": "M1",
                "date": visit.isoformat(),
                "start": "13:00",
                "consent_pd": True,
            }
        )
        settings = SimpleNamespace(
            vk_group_id=1,
            vk_admin_peer_id=None,
            max_input_chars=2000,
            studio_tz=STUDIO_TZ,
            max_user_messages_per_minute=20,
            max_user_messages_per_day=300,
        )
        toolbox = Toolbox(
            excel=self.excel,
            storage=self.storage,
            vk=self.vk,
            admin_peer_id=None,
            tz=STUDIO_TZ,
        )
        bot = MilanaBot(
            settings=settings,
            storage=self.storage,
            excel=self.excel,
            vk=self.vk,
            llm=llm,
            toolbox=toolbox,
            system_prompt="Ты Милана.",
        )
        self.storage.grant_consent(self.peer_id)
        update = {
            "type": "message_new",
            "event_id": "evt-dup",
            "object": {
                "message": {
                    "from_id": self.peer_id,
                    "peer_id": self.peer_id,
                    "out": 0,
                    "text": "Запишите меня",
                }
            },
        }
        bot.handle_update(update)
        bot.handle_update(update)
        self.assertEqual(len(self.excel.all_bookings()), 1)
        self.assertEqual(llm.calls, 2)


if __name__ == "__main__":
    unittest.main()

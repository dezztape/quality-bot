"""Exercise the production SELECTs and Telegram response using only in-memory data."""
import os
from datetime import date, datetime, timezone
from io import BytesIO
from unittest import IsolatedAsyncioTestCase
from unittest.mock import AsyncMock, patch

from openpyxl import load_workbook
from sqlalchemy import create_engine
from sqlalchemy.orm import Session

with patch.dict(os.environ, BOT_TOKEN="123:test", DATABASE_URL="postgresql+asyncpg://localhost/unused",
                ADMIN_IDS="", STATISTICIAN_IDS="", MODERATOR_IDS=""):
    import main


class ReportFlow(IsolatedAsyncioTestCase):
    async def test_range_isolation_permissions_and_drilldown(self):
        engine = create_engine("sqlite://", execution_options={"schema_translate_map": {main.DB_SCHEMA: None}})
        self.addCleanup(engine.dispose)
        main.Base.metadata.create_all(engine)
        db = Session(engine)
        self.addCleanup(db.close)
        db.add_all([main.User(id=i, telegram_id=i, city="Павлодар", full_name=f"User{i}",
                              is_whitelisted=i!=3) for i in (1,2,3)])
        for i in (1,2,3):
            day = date(2026,12,i)
            ts = datetime(2026,12,i,9,tzinfo=timezone.utc)
            db.add(main.Test(id=i, test_date=day, title="Test"))
            db.add(main.Question(id=i,test_id=i,test_type="control",question_order=1,
                                 image_file_id="img",correct_answer=1))
            db.add(main.TestSession(id=i,test_id=i,user_id=1,test_type="control",completed=True,
                                    started_at=ts,completed_at=ts))
            db.add(main.TestAttempt(id=i,session_id=i,attempt_number=1,completed_at=ts))
            db.add(main.Answer(id=i,attempt_id=i,user_id=1,question_id=i,answer=int(i==2),
                               correct_answer_at_time=1,is_correct=i==2))
        db.commit()

        class LocalSession:
            async def __aenter__(self): return self
            async def __aexit__(self, *args): pass
            async def execute(self, query): return db.execute(query)

        with patch.object(main, "async_session", LocalSession), patch.object(main, "ADMIN_IDS", [2]):
            day = date(2026,12,2)
            start,end,current,old = await main.read_quality_report(day,day)
            self.assertEqual(list(current.people),[1])
            self.assertEqual((current.score().rate,old.score().rate),(1,0))
            self.assertEqual(old.score().tasks,1)
            message = AsyncMock()
            await main.show_statistics_for_range(message,start,end)
            args = message.answer.await_args
            buttons = [b for row in args.kwargs["reply_markup"].inline_keyboard for b in row]
            cb = AsyncMock()
            cb.from_user.id = 3
            cb.data = next(b.callback_data for b in buttons if b.callback_data.startswith("qc:book:"))
            await main.quality_view(cb)
            cb.message.answer_document.assert_not_awaited()
            cb.from_user.id = 2
            await main.quality_view(cb)
            content = cb.message.answer_document.await_args.args[0].data
            self.assertEqual(load_workbook(BytesIO(content))["Города"]["B3"].value,1)

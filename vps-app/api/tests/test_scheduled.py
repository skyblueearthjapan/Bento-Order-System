"""定期処理の枠（worker.py。実装仕様 5-2）: 時刻・曜日・枠の長さ・sync_runs で 2 回動かない・起動直後の書き出しの見送り・
手で動かす口・罠 73（__main__）。"""
from dataclasses import replace
from datetime import datetime
from pathlib import Path

import pytest

from app import worker
from app.models import SyncRun
from app.timeutil import JST
from app.worker import SCHEDULES, Scheduler, slot_start


def jst(text: str) -> datetime:
    return datetime.strptime(text, "%Y-%m-%d %H:%M:%S").replace(tzinfo=JST)


def slot(name: str, now: str, until: str = "") -> str | None:
    s = slot_start(SCHEDULES[name], jst(now), until)
    return None if s is None else s.strftime("%Y-%m-%d %H:%M")


def test_schedule_table_matches_spec():
    assert list(SCHEDULES) == ["syncAll", "settingsIntake", "dailyReportJob", "saturdayDeadlineMailJob",
                               "updateAdminSheetsForToday", "exportAll", "purge"]
    assert SCHEDULES["syncAll"].hook == ("app.services.sync", "sync_all")
    assert SCHEDULES["settingsIntake"].hook == ("app.services.settings_intake", "intake_settings")
    assert not SCHEDULES["settingsIntake"].skip_at_startup
    assert SCHEDULES["dailyReportJob"].hook == ("app.services.report", "daily_report_job")
    assert SCHEDULES["saturdayDeadlineMailJob"].hook == ("app.services.report", "saturday_deadline_mail_job")
    assert SCHEDULES["updateAdminSheetsForToday"].hook == ("app.services.report", "update_admin_sheets_for_today")
    assert SCHEDULES["exportAll"].hook == ("app.services.sheets", "export_all")
    assert SCHEDULES["exportAll"].skip_at_startup and not SCHEDULES["dailyReportJob"].skip_at_startup


@pytest.mark.parametrize("name,now,expected", [
    ("syncAll", "2026-12-03 07:59:59", None),
    ("syncAll", "2026-12-03 08:00:00", "2026-12-03 08:00"),
    ("syncAll", "2026-12-03 08:59:59", "2026-12-03 08:00"),
    ("syncAll", "2026-12-03 09:00:00", None),
    ("dailyReportJob", "2026-12-03 08:04:59", None),
    ("dailyReportJob", "2026-12-03 08:05:00", "2026-12-03 08:05"),
    ("dailyReportJob", "2026-12-03 08:29:59", "2026-12-03 08:05"),
    # 8:05 の tick を逃しても（8:00 の syncAll が長引いたなど）、その日のうちは同じ枠（記録が無ければ 1 回送る）
    ("dailyReportJob", "2026-12-03 08:30:00", "2026-12-03 08:05"),
    ("dailyReportJob", "2026-12-03 10:59:59", "2026-12-03 08:05"),
    ("dailyReportJob", "2026-12-03 11:00:00", None),  # 11:00 を過ぎたら送らない（昼の配達の後は役に立たない）
    ("dailyReportJob", "2026-12-04 00:00:00", None),  # 次の日の 0 時からは前の日の分を送らない
    ("dailyReportJob", "2026-12-06 08:05:00", "2026-12-06 08:05"),  # 日曜も送る（土日祝も送る）
    ("saturdayDeadlineMailJob", "2026-12-04 15:01:59", None),  # 金曜
    ("saturdayDeadlineMailJob", "2026-12-04 15:02:00", "2026-12-04 15:02"),
    ("saturdayDeadlineMailJob", "2026-12-04 15:59:59", "2026-12-04 15:02"),
    ("saturdayDeadlineMailJob", "2026-12-04 16:00:00", None),
    ("saturdayDeadlineMailJob", "2026-12-03 15:02:00", None),  # 木曜は動かない
    ("saturdayDeadlineMailJob", "2026-12-05 15:02:00", None),  # 土曜も動かない
    ("updateAdminSheetsForToday", "2026-12-03 00:10:00", "2026-12-03 00:10"),
    ("updateAdminSheetsForToday", "2026-12-03 04:09:59", None),
    ("updateAdminSheetsForToday", "2026-12-03 12:30:00", "2026-12-03 12:10"),
    ("updateAdminSheetsForToday", "2026-12-03 20:10:00", "2026-12-03 20:10"),
    ("updateAdminSheetsForToday", "2026-12-03 23:59:00", None),
    ("exportAll", "2026-12-03 02:00:00", "2026-12-03 02:00"),
    ("exportAll", "2026-12-03 03:00:00", None),
    ("purge", "2026-12-03 03:30:00", "2026-12-03 03:30"),
    # settingsIntake は 5 分ごと（日次メールの 8:05 の枠と同じ時刻にも枠がある）
    ("settingsIntake", "2026-12-03 00:00:00", "2026-12-03 00:00"),
    ("settingsIntake", "2026-12-03 08:04:59", "2026-12-03 08:00"),
    ("settingsIntake", "2026-12-03 08:05:00", "2026-12-03 08:05"),
    ("settingsIntake", "2026-12-03 23:59:59", "2026-12-03 23:55"),
])
def test_slots(name, now, expected):
    assert slot(name, now) == expected


def test_export_is_hourly_at_30_until_the_setting():
    until = "2026-12-10 18:00"
    assert slot("exportAll", "2026-12-03 10:29:59", until) == "2026-12-03 09:30"
    assert slot("exportAll", "2026-12-03 10:30:00", until) == "2026-12-03 10:30"
    assert slot("exportAll", "2026-12-10 17:59:00", until) == "2026-12-10 17:30"
    assert slot("exportAll", "2026-12-10 18:00:00", until) is None  # 期限の後は毎晩 2:00 だけ
    assert slot("exportAll", "2026-12-11 02:10:00", until) == "2026-12-11 02:00"


class Clock:
    def __init__(self, text):
        self.now = jst(text)

    def __call__(self):
        return self.now


def others(ran):
    """5 分ごとの settingsIntake を除いた、動いた予定。"""
    return [r for r in ran if r[0] != "settingsIntake"]


@pytest.fixture
def ran(monkeypatch):
    calls = []

    def fake_run(session_factory, name, *, marker=None, slot=None):
        calls.append((name, slot.strftime("%H:%M") if slot else None))
        with session_factory() as db:
            row = db.get(SyncRun, marker)
            row.ok, row.message = True, "fake"
            db.commit()

    monkeypatch.setattr(worker, "run_task", fake_run)
    return calls


def test_same_slot_runs_once_even_after_restart(session_factory, ran):
    clock = Clock("2026-12-03 08:05:30")
    Scheduler(session_factory, now=clock).tick()
    # 同じ tick の中で、シートの 3 タブを読み込んでから日次メール
    assert ran == [("syncAll", "08:00"), ("settingsIntake", "08:05"), ("dailyReportJob", "08:05")]
    clock.now = jst("2026-12-03 08:06:00")
    Scheduler(session_factory, now=clock).tick()  # worker を再起動しても同じ枠では動かない
    assert len(ran) == 3
    clock.now = jst("2026-12-03 08:10:00")
    s = Scheduler(session_factory, now=clock)
    s.tick()
    assert ran[-1] == ("updateAdminSheetsForToday", "08:10")
    clock.now = jst("2026-12-04 08:05:00")
    s.tick()
    assert ("dailyReportJob", "08:05") == ran[-1] and ran.count(("dailyReportJob", "08:05")) == 2


def test_export_skipped_in_the_startup_slot_then_runs_next_slot(session_factory, ran):
    clock = Clock("2026-12-03 02:10:00")
    s = Scheduler(session_factory, now=clock)
    s.tick()
    assert others(ran) == []
    with session_factory() as db:
        row = db.query(SyncRun).filter(SyncRun.kind == "schedule:exportAll").one()
        assert row.ok and row.message.startswith("skipped")
    clock.now = jst("2026-12-03 02:20:00")
    s.tick()
    assert others(ran) == []  # 同じ枠では動かない
    clock.now = jst("2026-12-04 02:00:05")
    s.tick()
    assert others(ran) == [("exportAll", "02:00")]


def test_export_hourly_skips_only_the_first_slot(session_factory, ran):
    clock = Clock("2026-12-03 10:45:00")
    s = Scheduler(session_factory, hourly_export_until="2026-12-10 18:00", now=clock)
    s.tick()
    assert [r for r in others(ran) if r[0] == "exportAll"] == []
    clock.now = jst("2026-12-03 11:30:00")
    s.tick()
    assert [r for r in others(ran) if r[0] == "exportAll"] == [("exportAll", "11:30")]


def test_mail_job_runs_after_restart_inside_window(session_factory, ran):
    """8:05 に worker が止まっていても、8:30 までに起動すれば送る（起動直後でも見送らない）。"""
    Scheduler(session_factory, now=Clock("2026-12-03 08:20:00")).tick()
    assert ("dailyReportJob", "08:05") in ran
    # 遅れて送るときも、直前に 3 タブを読み込む
    assert ran.index(("settingsIntake", "08:20")) < ran.index(("dailyReportJob", "08:05"))


def test_daily_mail_still_sent_when_sync_runs_past_the_morning(session_factory, ran, monkeypatch):
    """8:00 の syncAll が 8:40 まで長引いても、次の tick でその日の日次メールを 1 回送る。2 回目は送らない。"""
    clock = Clock("2026-12-03 08:00:00")
    s = Scheduler(session_factory, now=clock)

    def slow_sync(session_factory, name, *, marker=None, slot=None):
        ran.append((name, slot.strftime("%H:%M")))
        with session_factory() as db:
            row = db.get(SyncRun, marker)
            row.ok, row.message = True, "fake"
            db.commit()
        if name == "syncAll":
            clock.now = jst("2026-12-03 08:40:00")  # 同期が 40 分かかった

    monkeypatch.setattr(worker, "run_task", slow_sync)
    s.tick()
    assert ("dailyReportJob", "08:05") not in ran
    s.tick()
    assert ran.count(("dailyReportJob", "08:05")) == 1
    clock.now = jst("2026-12-03 15:00:00")
    s.tick()
    assert ran.count(("dailyReportJob", "08:05")) == 1


def test_run_task_records_not_implemented(session_factory, monkeypatch):
    sched = worker.SCHEDULES["dailyReportJob"]
    monkeypatch.setitem(worker.SCHEDULES, "dailyReportJob", replace(sched, hook=("app.services.not_yet", "fn")))
    row = worker.run_task(session_factory, "dailyReportJob")
    assert row.ok is False and "not implemented yet: app.services.not_yet.fn" in row.message


def test_run_task_calls_hook_with_db_and_slot(session_factory, monkeypatch):
    seen = {}

    def hook(db, slot_start):
        seen["slot"] = slot_start
        from app.models import AppConfig

        db.add(AppConfig(key="by-task", value="1"))
        return {"success": True, "rowCount": 7}

    monkeypatch.setattr(worker, "_resolve", lambda h: hook)
    row = worker.run_task(session_factory, "updateAdminSheetsForToday", slot=jst("2026-12-03 12:10:00"))
    assert row.ok and row.row_count == 7 and row.finished_at is not None
    assert seen["slot"] == jst("2026-12-03 12:10:00")
    with session_factory() as db:
        from app.models import AppConfig

        assert db.query(AppConfig).one().key == "by-task"  # worker が commit する


@pytest.mark.parametrize("result,ok", [({"success": False, "error": "x"}, False), (None, True), (3, True)])
def test_run_task_result_and_errors(session_factory, monkeypatch, result, ok):
    monkeypatch.setattr(worker, "_resolve", lambda h: (lambda db: result))
    assert worker.run_task(session_factory, "syncAll").ok is ok


def test_run_task_exception_is_recorded_and_rolled_back(session_factory, monkeypatch):
    def boom(db):
        from app.models import AppConfig

        db.add(AppConfig(key="lost", value="1"))
        db.flush()
        raise RuntimeError("sheet down")

    monkeypatch.setattr(worker, "_resolve", lambda h: boom)
    row = worker.run_task(session_factory, "syncAll")
    assert not row.ok and "RuntimeError: sheet down" in row.message
    with session_factory() as db:
        from app.models import AppConfig

        assert db.query(AppConfig).count() == 0


def test_purge_task(session_factory):
    row = worker.run_task(session_factory, "purge")
    assert row.ok and "idempotencyKeys" in row.message


def test_schedule_summary_lists_every_schedule():
    summary = worker.schedule_summary()
    assert len(summary) == len(SCHEDULES)
    assert any(s.startswith("purge@03:30:ready") for s in summary)
    assert any(s.startswith("dailyReportJob@08:05:") for s in summary)
    assert any(s.startswith("saturdayDeadlineMailJob@15:02(weekday 4)") for s in summary)


def test_load_registrations_skips_missing_modules():
    assert isinstance(worker.load_registrations(), list)


def test_main_entry_avoids_trap_73():
    """`python -m app.worker` は __main__ ではなく app.worker の main を呼ぶ（罠 73）。"""
    source = (Path(worker.__file__)).read_text(encoding="utf-8")
    tail = source.split('if __name__ == "__main__":', 1)[1]
    assert "from app import worker as _worker_module" in tail and "_worker_module.main()" in tail

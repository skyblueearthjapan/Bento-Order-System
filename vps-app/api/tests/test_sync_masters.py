"""マスタ同期 services.sync.sync_all（担当 D）。偽の外部マスタで確かめる（外へはつながない）。"""
from datetime import date

import pytest
from sqlalchemy import select

from app import worker
from app.config import MASTER_CALENDAR_GID, MASTER_SOURCE_SPREADSHEET_ID_FIXED, MASTER_WORKER_GID
from app.models import CalendarDay, SyncRun, Worker
from app.services import sheets
from app.services.sync import sync_all

from fake_sheets import FakeSheets, serial

MASTER = MASTER_SOURCE_SPREADSHEET_ID_FIXED
WORKER_TAB = "作業員マスタ"
CAL_TAB = "社内カレンダー"


def master_book():
    return {
        "表紙": [["説明"]],
        WORKER_TAB: [
            ["作業員コード", "氏名", "部署", "担当業務", "拠点", "スタッフ種類", "メモ"],
            [1001, " 山田 太郎 ", "製造部", "溶接", "新工場", "工場", "x"],
            ["", "コードなし", "", "", "", ""],
            [0, "ゼロ", "", "", "", ""],
            ["0042", "佐藤", "設計部", "", "本社工場", "事務所"],
            [1001.0, "山田 太郎（2）", "製造部", "", "本社工場", "工場"],
            ["   ", "空白だけ", "", "", "", ""],
        ],
        CAL_TAB: [
            ["日付", "区分", "曜日", "備考"],
            [serial("2026-12-12"), "出勤土曜", "土", ""],
            ["2026-12-23", "祝日", "水", "古い行"],
            ["2026/12/24", "休日", "木", "形が違う"],
            ["2026-12-23", "休日", "水", "新しい行"],
            [serial("2026-12-29"), "休日", "火", 12],
        ],
    }


def make_fake(book=None, **kw):
    return FakeSheets({MASTER: book or master_book()},
                      sheet_ids={MASTER: {"表紙": 0, WORKER_TAB: MASTER_WORKER_GID, CAL_TAB: MASTER_CALENDAR_GID}}, **kw)


@pytest.fixture
def existing(db):
    db.add(Worker(seq=1, code="9999", name="前の人"))
    db.add(CalendarDay(date=date(2026, 1, 1), type="休日"))
    db.commit()


def workers(db):
    return [(w.seq, w.code, w.name, w.location) for w in db.scalars(select(Worker).order_by(Worker.seq))]


def calendar(db):
    return [(c.date, c.type, c.note) for c in db.scalars(select(CalendarDay).order_by(CalendarDay.date))]


def test_sync_replaces_workers_and_calendar(db, settings, existing):
    fake = make_fake()
    result = sync_all(db, api=fake.api(settings), app_settings=settings)
    db.commit()
    assert result["success"] is True
    assert result["workers"] == {"count": 3} and result["calendar"] == {"count": 3} and result["count"] == 6
    # 同じコードの行も残す（seq は元の行の順）。数値のセルのコードは '1001'
    assert workers(db) == [(1, "1001", "山田 太郎", "新工場"), (2, "0042", "佐藤", "本社工場"),
                           (3, "1001", "山田 太郎（2）", "本社工場")]
    assert calendar(db) == [(date(2026, 12, 12), "出勤土曜", ""), (date(2026, 12, 23), "休日", "新しい行"),
                            (date(2026, 12, 29), "休日", "12")]
    assert any("2026/12/24" in w for w in result["warnings"])
    assert any("重なっています" in w for w in result["warnings"])
    assert fake.writes() == []  # 外部マスタには書かない
    # 読んだのは gid で引いたタブの A〜F・A〜D
    ranges = [c[1].rsplit("/values/", 1)[-1] for c in fake.calls if "/values/" in c[1]]
    assert all("A2%3AF" in r or "A2%3AD" in r for r in ranges)


def test_gmt_master_dates(db, settings):
    book = master_book()
    book[CAL_TAB] = [book[CAL_TAB][0], [serial("2026-12-11 15:00:00"), "出勤土曜", "土", ""]]
    result = sync_all(db, api=make_fake(book, time_zone="GMT").api(settings), app_settings=settings)
    assert result["calendar"] == {"count": 1}
    assert calendar(db) == [(date(2026, 12, 12), "出勤土曜", "")]


@pytest.mark.parametrize("change", ["empty", "header_only", "no_valid_rows"])
def test_empty_source_does_not_overwrite(db, settings, existing, change):
    book = master_book()
    if change == "empty":
        book[WORKER_TAB] = []
        book[CAL_TAB] = []
    elif change == "header_only":
        book[WORKER_TAB] = book[WORKER_TAB][:1]
        book[CAL_TAB] = book[CAL_TAB][:1]
    else:
        book[WORKER_TAB] = [book[WORKER_TAB][0], ["", "x"], [0, "y"]]
        book[CAL_TAB] = [book[CAL_TAB][0], ["12月1日", "休日"]]
    result = sync_all(db, api=make_fake(book).api(settings), app_settings=settings)
    db.commit()
    assert result["success"] is False and "error" in result["workers"] and "error" in result["calendar"]
    assert workers(db) == [(1, "9999", "前の人", "")]
    assert calendar(db) == [(date(2026, 1, 1), "休日", "")]


def test_missing_tab_or_read_error_keeps_that_table(db, settings, existing):
    book = master_book()
    del book[CAL_TAB]
    fake = make_fake(book)
    fake.fail_get.add(WORKER_TAB)
    result = sync_all(db, api=fake.api(settings), app_settings=settings)
    assert result["success"] is False
    assert "gid=757513238" in result["calendar"]["error"] and "SheetsError" in result["workers"]["error"]
    assert workers(db) == [(1, "9999", "前の人", "")] and len(calendar(db)) == 1


def test_one_table_failure_does_not_stop_the_other(db, settings, existing):
    book = master_book()
    book[CAL_TAB] = []
    result = sync_all(db, api=make_fake(book).api(settings), app_settings=settings)
    assert result["success"] is False and result["workers"] == {"count": 3}
    assert [w[1] for w in workers(db)] == ["1001", "0042", "1001"]
    assert calendar(db) == [(date(2026, 1, 1), "休日", "")]


def test_unreadable_spreadsheet_changes_nothing(db, settings, existing):
    fake = FakeSheets({})  # 404
    result = sync_all(db, api=fake.api(settings), app_settings=settings)
    assert result["success"] is False and "外部マスタを読めません" in result["workers"]["error"]
    assert len(workers(db)) == 1


def test_worker_runs_sync_all(session_factory, settings, monkeypatch):
    fake = make_fake()
    monkeypatch.setattr(sheets.SheetsApi, "for_db", classmethod(lambda cls, db, app_settings=None: fake.api(settings)))
    row = worker.run_task(session_factory, "syncAll")
    assert row.ok is True and row.row_count == 6
    with session_factory() as db:
        assert len(workers(db)) == 3
        assert db.scalars(select(SyncRun.kind)).all() == ["schedule:syncAll"]

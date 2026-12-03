"""移行ツール tools/migrate_from_sheets.py（担当 D）。偽の Sheets と SQLite で確かめる（外へはつながない）。"""
import json
import sys
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pytest
from sqlalchemy import select

from app.config import MASTER_SOURCE_SPREADSHEET_ID_FIXED, PROD_SPREADSHEET_ID_FIXED
from app.db import Base, make_engine
from app.models import (AdminLog, AdminUser, CalendarDay, MailRecipient, MenuPeriod, Notice, OperationLog,
                        Reservation, Tokuben, Worker)
from app.services import sheet_codec as codec
from app.timeutil import JST

from fake_sheets import FakeSheets, production_like_book

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))
import migrate_from_sheets as mig  # noqa: E402

PROD = PROD_SPREADSHEET_ID_FIXED


@pytest.fixture
def fake():
    return FakeSheets({PROD: production_like_book()})


def reads_from(fake, settings):
    return mig.read_from_sheets(PROD, fake.api(settings))


def test_migrate_production_like_sheet(fake, settings, engine, db, tmp_path):
    snap = tmp_path / "snapshot.json"
    report = mig.run(reads_from(fake, settings), engine, dry_run=False, snapshot_out=str(snap), source="sheets")
    assert fake.writes() == []  # 移す元には何も書かない
    assert report["verifyProblems"] == []
    s = report["summary"]
    assert s["counts"] == {"reservations": 4, "workers": 3, "calendar": 2, "menu_periods": 1, "tokuben": 1,
                           "admin_users": 2, "admin_log": 1, "operation_log": 1, "notices": 2,
                           "mail_recipients": 1, "app_config": 0}
    assert s["reservationsByState"] == {"bento": 1, "men": 1, "okazu": 1, "toku": 1}
    assert s["reservationsByDate"] == {"2026-12-07": 1, "2026-12-08": 1, "2026-12-09": 1, "2026-12-10": 1}
    excluded = [(e["sheet"], e["row"]) for e in report["excludedRows"]]
    assert excluded == [("reservations", 2), ("reservations", 5), ("calendar_cache", 3), ("menu_periods", 3)]
    dup = report["excludedRows"][0]
    assert "4 行目と重なる" in dup["reason"]
    assert dup["values"][:6] == ["1001", "山田 太郎", "製造部", "工場", "2026-12-07", "bento"]
    assert report["sheetTimeZone"] == "Asia/Tokyo"
    assert any("2026/12/9" in w for w in report["warnings"])

    # 予約: 重なりは新しい行（men）を残し、その行の位置（seq）の順
    rows = db.scalars(select(Reservation).order_by(Reservation.seq)).all()
    assert [(r.worker_code, r.date.isoformat(), r.order_state, r.seq) for r in rows] == [
        ("1002", "2026-12-08", "okazu", 1), ("1001", "2026-12-07", "men", 2), ("0042", "2026-12-09", "bento", 3),
        ("1002", "2026-12-10", "toku", 4)]
    assert rows[1].updated_at == datetime(2026, 12, 3, 8, 0, tzinfo=JST)
    assert rows[3].updated_at == datetime(2026, 12, 2, 12, 0, tzinfo=JST)
    # 作業員: 同じコードの行も残す
    workers = db.scalars(select(Worker).order_by(Worker.seq)).all()
    assert [(w.seq, w.code, w.name) for w in workers] == [(1, "1001", "山田 太郎"), (2, "1002", "鈴木"),
                                                         (3, "1001", "山田 太郎（2）")]
    cal = db.scalars(select(CalendarDay).order_by(CalendarDay.date)).all()
    assert [(c.date, c.type, c.note) for c in cal] == [(date(2026, 12, 12), "出勤土曜", ""),
                                                       (date(2026, 12, 23), "休日", "新しい行")]
    period = db.get(MenuPeriod, "P20261101100000123")
    assert (period.start_date, period.end_date, period.active) == (date(2026, 12, 1), date(2026, 12, 31), "ON")
    toku = db.get(Tokuben, "T20261101100000456")
    assert toku.price == Decimal(600) and toku.active == "on" and toku.updated_at == datetime(2026, 11, 30, 10, tzinfo=JST)
    assert [a.active for a in db.scalars(select(AdminUser).order_by(AdminUser.seq))] == ["ON", " on "]
    assert db.scalars(select(AdminLog)).one().text == "期間を追加：麺「冬の麺」 "
    op = db.scalars(select(OperationLog)).one()
    assert (op.worker_code, op.date, op.action) == ("1001", date(2026, 12, 7), "upsert")
    assert [n.expires for n in db.scalars(select(Notice).order_by(Notice.seq))] == [None, date(2026, 12, 31)]
    assert db.scalars(select(MailRecipient)).one().email == "soumu@lineworks.co.jp"
    # admin_users を移したので、api が初期の 2 人を入れない印を立てる
    from app.constants import KV_ADMIN_USERS_SEEDED
    from app.domain import store

    assert (store.kv_get(db, KV_ADMIN_USERS_SEEDED) or "").startswith("migrated ")

    snapshot =json.loads(snap.read_text(encoding="utf-8"))
    assert snapshot["reservations"][1] == {
        "workerCode": "1001", "workerName": "山田 太郎", "dept": "製造部", "staffType": "工場", "date": "2026-12-07",
        "orderState": "men", "location": "新工場", "updatedAt": "2026-12-03 08:00:00",
        "updatedBy": "yamada@lineworks-local.info"}


def test_dry_run_writes_nothing(fake, settings, engine, db):
    report = mig.run(reads_from(fake, settings), None, dry_run=True)
    assert report["dryRun"] is True and "verifyProblems" not in report
    assert report["summary"]["counts"]["reservations"] == 4
    assert db.scalars(select(Reservation)).all() == []
    from app.constants import KV_ADMIN_USERS_SEEDED
    from app.domain import store

    assert store.kv_get(db, KV_ADMIN_USERS_SEEDED) is None


def test_refuses_other_spreadsheets(fake, settings):
    with pytest.raises(mig.MigrationStop, match="外部マスタ"):
        mig.read_from_sheets(MASTER_SOURCE_SPREADSHEET_ID_FIXED, fake.api(settings))
    with pytest.raises(mig.MigrationStop, match="本番データのシートの ID ではありません"):
        mig.read_from_sheets("staging-sheet-id", fake.api(settings))
    assert fake.calls == []  # 読みにも行かない


@pytest.mark.parametrize("sid", [MASTER_SOURCE_SPREADSHEET_ID_FIXED, "some-other-id"])
def test_main_refuses_before_touching_db(sid, capsys):
    assert mig.main(["--source", "sheets", "--spreadsheet-id", sid, "--dry-run"]) == 2
    assert "止めました" in capsys.readouterr().err


def test_stops_when_target_db_not_empty(fake, settings, engine, db):
    db.add(Notice(type="notice", content="x", active="ON"))
    db.commit()
    with pytest.raises(mig.MigrationStop, match="空ではありません"):
        mig.run(reads_from(fake, settings), engine, dry_run=False)
    assert db.scalars(select(Reservation)).all() == []


@pytest.mark.parametrize("tab", ["reservations", "workers_cache"])
def test_stops_when_primary_table_empty(tab, settings):
    book = production_like_book()
    book[tab] = book[tab][:1]
    with pytest.raises(mig.MigrationStop, match="0 行"):
        mig.run(reads_from(FakeSheets({PROD: book}), settings), None, dry_run=True)


def test_stops_on_header_mismatch_and_missing_tab(settings):
    book = production_like_book()
    book["reservations"][0][4] = "日付け"
    with pytest.raises(codec.CodecError, match="見出しの並び"):
        reads_from(FakeSheets({PROD: book}), settings)
    book = production_like_book()
    del book["admin_log"]
    with pytest.raises(mig.SheetsError, match="admin_log"):
        reads_from(FakeSheets({PROD: book}), settings)


def test_stops_on_duplicate_period_id(settings):
    book = production_like_book()
    book["menu_periods"][2][0] = book["menu_periods"][1][0]
    with pytest.raises(mig.MigrationStop, match="同じ ID"):
        mig.run(reads_from(FakeSheets({PROD: book}), settings), None, dry_run=True)


def test_gmt_sheet_reads_dates_in_sheet_zone_and_warns(settings):
    book = production_like_book()
    # JST 0 時の Date を書いたセル（GMT では前日 15:00）
    from fake_sheets import serial
    book["calendar_cache"][1][0] = serial("2026-12-11 15:00:00")
    reads = reads_from(FakeSheets({PROD: book}, time_zone="GMT"), settings)
    report = mig.run(reads, None, dry_run=True)
    assert reads["calendar"].rows[0]["date"] == date(2026, 12, 12)
    assert any("時間帯が 'GMT'" in w for w in report["warnings"])


def test_main_sheets_end_to_end_and_verify_mismatch(fake, settings, tmp_path, monkeypatch, capsys):
    url = f"sqlite:///{(tmp_path / 'm.db').as_posix()}"
    eng = make_engine(url)
    Base.metadata.create_all(eng)
    monkeypatch.setattr(mig, "_sheets_api", lambda engine: fake.api(settings))
    out = tmp_path / "report.json"
    assert mig.main(["--source", "sheets", "--database-url", url, "--report-out", str(out)]) == 0
    assert json.loads(out.read_text(encoding="utf-8"))["verifyProblems"] == []
    # 2 回目は DB が空でないので止める
    assert mig.main(["--source", "sheets", "--database-url", url]) == 2
    assert "空ではありません" in capsys.readouterr().err
    # 照合が合わなければ 1
    Base.metadata.drop_all(eng)
    Base.metadata.create_all(eng)
    monkeypatch.setattr(mig, "verify_in_db", lambda engine, tables: ["counts: 違う"])
    assert mig.main(["--source", "sheets", "--database-url", url]) == 1
    eng.dispose()


def test_verify_detects_changed_rows(fake, settings, engine, db):
    reads = reads_from(fake, settings)
    mig.run(reads, engine, dry_run=False)
    row = db.scalars(select(Reservation).where(Reservation.worker_code == "0042")).one()
    row.order_state = "okazu"
    db.commit()
    problems = mig.verify_in_db(engine, mig.prepare(reads)["tables"])
    assert any(p.startswith("reservationsByState") for p in problems)
    assert any(p.startswith("reservations: 行の中身") for p in problems)


def test_xlsx_source_for_local_trial(tmp_path, engine, db):
    import openpyxl

    book = production_like_book()
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, rows in book.items():
        ws = wb.create_sheet(title)
        for row in rows:
            ws.append([codec.serial_to_datetime(v, JST).replace(tzinfo=None) if type(v).__name__ == "DateSerial"
                       else v for v in row])
    path = tmp_path / "data.xlsx"
    wb.save(path)
    reads = mig.read_from_xlsx(str(path))
    report = mig.run(reads, engine, dry_run=False, source="xlsx")
    assert report["verifyProblems"] == []
    assert report["summary"]["counts"]["reservations"] == 4
    assert db.get(Reservation, ("1001", date(2026, 12, 7))).order_state == "men"

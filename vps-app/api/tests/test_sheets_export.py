"""書き出し services.sheets.export_all（担当 D）。偽の Sheets で確かめる（外へはつながない）。"""
import sys
from pathlib import Path

import pytest
from sqlalchemy import delete, select

from app import worker
from app.config import MASTER_SOURCE_SPREADSHEET_ID_FIXED, PROD_SPREADSHEET_ID_FIXED
from app.models import AdminLog, MenuPeriod, Reservation, SyncRun, Worker
from app.safety import UnsafeWriteError
from app.services import sheets
from app.services.sheets import ExportStopped, export_all, export_tables, read_db_tables

from conftest import prod_settings
from fake_sheets import FakeSheets, production_like_book

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))
import migrate_from_sheets as mig  # noqa: E402

PROD = PROD_SPREADSHEET_ID_FIXED
STAGING = "staging-sheet-id"


@pytest.fixture
def migrated(settings, engine, db):
    """本番に似せたシートを DB に移した状態。"""
    source = FakeSheets({PROD: production_like_book()})
    report = mig.run(mig.read_from_sheets(PROD, source.api(settings)), engine, dry_run=False)
    assert report["verifyProblems"] == []


def target_book():
    """書き出し先（今のシートと同じタブ。予約は前回の行が 1 行多く、右の列にメモがある）。"""
    book = production_like_book()
    book["reservations"][1].append("右の列のメモ")
    return book


def touched_ranges(fake):
    out = []
    for method, url, params, body in fake.writes():
        out += [d["range"] for d in body["data"]] if "data" in body else body["ranges"]
    return out


def test_export_writes_eight_tabs_raw(migrated, db, settings):
    fake = FakeSheets({STAGING: target_book()})
    result = export_all(db, api=fake.api(settings), app_settings=settings)
    assert result["spreadsheetId"] == STAGING
    # シートが正の 3 タブ（notices・admin_users・mail_recipients）は書かない
    assert result["counts"] == {"reservations": 4, "workers_cache": 3, "calendar_cache": 2, "menu_periods": 1,
                                "tokuben": 1, "admin_log": 1, "operation_log": 1, "app_config": 0}
    assert result["rowCount"] == 13
    # 書いたのは 8 タブの決まりの列の中だけ。データを書いてから余りを消す（2 回の書き込み）
    assert [c[1].rsplit("/", 1)[-1] for c in fake.writes()] == ["values:batchUpdate", "values:batchClear"]
    assert not any(r.startswith(("'Sheet1'", "'notices'", "'admin_users'", "'mail_recipients'"))
                   for r in touched_ranges(fake))
    book = fake.books[STAGING]
    res = book["reservations"]
    assert res[1][:9] == ["1002", "鈴木", "総務部", "事務所", "2026-12-08", "okazu", "本社工場", "2026-12-03 07:10:00",
                          "suzuki@lineworks-local.info"]
    assert res[1][9] == "右の列のメモ"  # 右の列には触れない
    assert res[2][:9] == ["1001", "山田 太郎", "製造部", "工場", "2026-12-07", "men", "新工場", "2026-12-03 08:00:00",
                          "yamada@lineworks-local.info"]
    assert res[3][4] == "2026-12-09"
    assert all(c == "" for row in res[5:] for c in row[:9])  # 余りの行は消えた
    assert book["tokuben"][1] == ["T20261101100000456", "2026-12-10", "カツ弁当", 600, "on", "", "",
                                  "2026-11-30 10:00:00", "admin-01@lineworks-local.info"]
    assert book["calendar_cache"][1][:4] == ["2026-12-12", "出勤土曜", "土", ""]
    assert book["operation_log"][1] == ["2026-12-03 07:00:00", "yamada@lineworks-local.info", "upsert", "1001",
                                        "2026-12-07", "bento", "新工場"]


def test_export_twice_is_same(migrated, db, settings):
    fake = FakeSheets({STAGING: target_book()})
    export_all(db, api=fake.api(settings), app_settings=settings)
    first = {t: [list(r) for r in rows] for t, rows in fake.books[STAGING].items()}
    export_all(db, api=fake.api(settings), app_settings=settings)
    assert fake.books[STAGING] == first


def test_writes_header_on_empty_tab(migrated, db, settings):
    book = target_book()
    book["app_config"] = []
    fake = FakeSheets({STAGING: book})
    export_all(db, api=fake.api(settings), app_settings=settings)
    assert fake.books[STAGING]["app_config"][0] == ["キー", "値"]


@pytest.mark.parametrize("model", [Reservation, Worker])
def test_stops_when_primary_table_is_empty(migrated, db, settings, model):
    db.execute(delete(model))
    db.commit()
    fake = FakeSheets({STAGING: target_book()})
    with pytest.raises(ExportStopped, match="0 行"):
        export_all(db, api=fake.api(settings), app_settings=settings)
    assert fake.calls == [] and fake.writes() == []


def test_stops_when_reservations_less_than_half_of_sheet(migrated, db, settings):
    book = target_book()
    book["reservations"] += [[str(2000 + i), "x", "", "", "2026-11-01", "bento", "", "", ""] for i in range(4)]
    fake = FakeSheets({STAGING: book})  # シート 10 行、DB 4 行
    with pytest.raises(ExportStopped, match="reservations（4 行）.*半分未満"):
        export_all(db, api=fake.api(settings), app_settings=settings)
    assert fake.writes() == []


def test_reservations_may_shrink_by_cancel(migrated, db, settings):
    db.execute(delete(Reservation).where(Reservation.worker_code == "0042"))
    db.commit()
    fake = FakeSheets({STAGING: target_book()})  # シート 6 行、DB 3 行（半分ちょうどは止めない）
    assert export_all(db, api=fake.api(settings), app_settings=settings)["counts"]["reservations"] == 3


def test_stops_when_log_has_fewer_rows_than_sheet(migrated, db, settings):
    db.execute(delete(AdminLog))
    db.commit()
    fake = FakeSheets({STAGING: target_book()})
    with pytest.raises(ExportStopped, match="admin_log（0 行）.*より少ない"):
        export_all(db, api=fake.api(settings), app_settings=settings)
    assert fake.writes() == []


def test_deleting_a_period_does_not_block_export(migrated, db, settings):
    db.execute(delete(MenuPeriod))
    db.commit()
    fake = FakeSheets({STAGING: target_book()})  # シート 2 行 → DB 0 行（減ったのは 2 行。止めない）
    assert export_all(db, api=fake.api(settings), app_settings=settings)["counts"]["menu_periods"] == 0
    assert all(c == "" for row in fake.books[STAGING]["menu_periods"][1:] for c in row[:10])


def test_stops_on_header_mismatch_and_missing_tab(migrated, db, settings):
    book = target_book()
    book["admin_log"][0] = ["日時", "ユーザー", "中身"]
    fake = FakeSheets({STAGING: book})
    with pytest.raises(ExportStopped, match="admin_log: 見出しの並び"):
        export_all(db, api=fake.api(settings), app_settings=settings)
    assert fake.writes() == []
    book = target_book()
    del book["tokuben"]
    fake = FakeSheets({STAGING: book})
    with pytest.raises(sheets.SheetsError, match="tokuben"):
        export_all(db, api=fake.api(settings), app_settings=settings)
    assert fake.writes() == []


def test_sheet_owned_tabs_are_never_written(migrated, db, settings):
    """notices・admin_users・mail_recipients はシートが正。DB と違っても、見出しが違っても、タブが無くても触れない。"""
    from app.models import AdminUser, MailRecipient, Notice

    db.execute(delete(Notice))
    db.execute(delete(AdminUser))
    db.add(MailRecipient(seq=9, name="DB だけ", email="db-only@lineworks.co.jp", active="ON"))
    db.commit()
    book = target_book()
    book["notices"][0] = ["メモ"]
    del book["mail_recipients"]
    before = {t: [list(r) for r in book[t]] for t in ("notices", "admin_users")}
    fake = FakeSheets({STAGING: book})
    result = export_all(db, api=fake.api(settings), app_settings=settings)
    assert set(result["counts"]).isdisjoint({"notices", "admin_users", "mail_recipients"})
    assert {t: fake.books[STAGING][t] for t in before} == before
    assert not any(r.startswith(("'notices'", "'admin_users'", "'mail_recipients'")) for r in touched_ranges(fake))


def test_production_exports_to_production_sheet(migrated, db):
    s = prod_settings()
    fake = FakeSheets({PROD: target_book()})
    assert export_all(db, api=fake.api(s), app_settings=s)["spreadsheetId"] == PROD
    assert fake.writes()


@pytest.mark.parametrize("target", [PROD, MASTER_SOURCE_SPREADSHEET_ID_FIXED])
def test_safety_refuses_wrong_target_before_writing(migrated, db, settings, target):
    # staging から本番のシート・外部マスタへは書けない（書く直前の照合）
    fake = FakeSheets({target: target_book()})
    with pytest.raises(UnsafeWriteError):
        export_tables(fake.api(settings), target, read_db_tables(db))
    assert fake.writes() == []


def test_worker_runs_export_and_records_sync_runs(migrated, session_factory, settings, monkeypatch):
    fake = FakeSheets({STAGING: target_book()})
    monkeypatch.setattr(sheets.SheetsApi, "for_db", classmethod(lambda cls, db, app_settings=None: fake.api(settings)))
    row = worker.run_task(session_factory, "exportAll")
    assert row.ok is True and row.row_count == 13 and "reservations" in row.message
    with session_factory() as db:
        db.execute(delete(Reservation))
        db.commit()
    row = worker.run_task(session_factory, "exportAll")
    assert row.ok is False and "ExportStopped" in row.message
    with session_factory() as db:
        kinds = db.scalars(select(SyncRun.kind)).all()
    assert kinds == ["schedule:exportAll", "schedule:exportAll"]

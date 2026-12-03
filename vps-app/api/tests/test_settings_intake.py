"""シートが正の 3 タブの読み込み services.settings_intake.intake_settings（担当 I）。偽の Sheets で確かめる。"""
from datetime import date

import pytest
from sqlalchemy import event, select

from app import worker
from app.models import AdminUser, MailRecipient, Notice, SyncRun
from app.services import sheets
from app.services.settings_intake import intake_settings

from fake_sheets import FakeSheets, production_like_book, serial

STAGING = "staging-sheet-id"


@pytest.fixture
def existing(db):
    """DB の今の行（前回読み込んだ内容。シートとは違う）。"""
    db.add(Notice(seq=1, type="notice", content="古いお知らせ", expires=None, active="ON"))
    db.add(AdminUser(seq=1, email="old-admin@lineworks-local.info", name="前の人", active="ON"))
    db.add(MailRecipient(seq=1, name="前の宛先", email="old@lineworks.co.jp", active="ON"))
    db.commit()


def run(db, settings, book=None, fake=None):
    fake = fake or FakeSheets({STAGING: book or production_like_book()})
    result = intake_settings(db, api=fake.api(settings), app_settings=settings)
    db.commit()
    return result, fake


def notices(db):
    return [(n.seq, n.type, n.content, n.expires, n.active) for n in db.scalars(select(Notice).order_by(Notice.seq))]


def admins(db):
    return [(a.seq, a.email, a.name, a.active) for a in db.scalars(select(AdminUser).order_by(AdminUser.seq))]


def recipients(db):
    return [(m.seq, m.name, m.email, m.active)
            for m in db.scalars(select(MailRecipient).order_by(MailRecipient.seq))]


class Writes:
    """DB に書いた文（INSERT・UPDATE・DELETE）を数える。"""

    def __init__(self, engine):
        self.statements = []
        self.engine = engine
        event.listen(engine, "before_cursor_execute", self._on)

    def _on(self, conn, cursor, statement, params, context, executemany):
        if statement.lstrip().upper().startswith(("INSERT", "UPDATE", "DELETE")):
            self.statements.append(statement)

    def close(self):
        event.remove(self.engine, "before_cursor_execute", self._on)


def test_replaces_three_tables_in_sheet_order(db, settings, existing):
    result, fake = run(db, settings)
    assert result["success"] is True
    assert result["count"] == 5 and result["changed"] == 3
    assert result["notices"] == {"count": 2, "changed": True}
    assert notices(db) == [(1, "notice", "価格改定のお知らせ", None, "ON"),
                           (2, "warning", "幕ノ内等はご注文いただけません", date(2026, 12, 31), "ON")]
    # メールは保存時の値のまま、有効フラグはシートの文字のまま
    assert admins(db) == [(1, "imaizumi@lineworks-local.info", "今泉", "ON"),
                          (2, "Admin-01@lineworks-local.info", "管理者", " on ")]
    assert recipients(db) == [(1, "総務", "soumu@lineworks.co.jp", "ON")]
    assert fake.writes() == []  # シートには書かない


def test_reads_the_export_target_sheet(db, settings, existing):
    _, fake = run(db, settings)
    ranges = [c[1].rsplit("/values/", 1)[-1] for c in fake.calls if "/values/" in c[1]]
    assert ranges and all(c[1].split("/spreadsheets/")[1].startswith(STAGING) for c in fake.calls)
    assert {r.split("%27")[1] for r in ranges} == {"notices", "admin_users", "mail_recipients"}


def test_no_db_write_when_nothing_changed(db, engine, settings, existing):
    run(db, settings)
    writes = Writes(engine)
    try:
        result, _ = run(db, settings)
    finally:
        writes.close()
    assert result["success"] is True and result["changed"] == 0
    assert all(result[t]["changed"] is False for t in ("notices", "admin_users", "mail_recipients"))
    assert writes.statements == []


def test_only_the_changed_table_is_replaced(db, engine, settings, existing):
    run(db, settings)
    book = production_like_book()
    book["mail_recipients"].append(["経理", "keiri@lineworks.co.jp", "ON"])
    writes = Writes(engine)
    try:
        result, _ = run(db, settings, book)
    finally:
        writes.close()
    assert result["changed"] == 1 and result["mail_recipients"] == {"count": 2, "changed": True}
    assert writes.statements and all("mail_recipients" in s for s in writes.statements)
    assert recipients(db)[-1] == (2, "経理", "keiri@lineworks.co.jp", "ON")


def test_header_mismatch_leaves_that_table(db, settings, existing):
    book = production_like_book()
    book["notices"][0] = ["種別", "内容", "期限", "有効フラグ"]
    result, _ = run(db, settings, book)
    assert result["success"] is False
    assert "見出しの並び" in result["notices"]["error"]
    assert notices(db) == [(1, "notice", "古いお知らせ", None, "ON")]  # 触れない
    # ほかの表は読み込む
    assert result["admin_users"]["changed"] and result["mail_recipients"]["changed"]
    assert recipients(db) == [(1, "総務", "soumu@lineworks.co.jp", "ON")]


def test_empty_tab_without_header_leaves_that_table(db, settings, existing):
    book = production_like_book()
    book["mail_recipients"] = []
    result, _ = run(db, settings, book)
    assert result["success"] is False and "見出し" in result["mail_recipients"]["error"]
    assert recipients(db) == [(1, "前の宛先", "old@lineworks.co.jp", "ON")]


def test_missing_tab_leaves_that_table(db, settings, existing):
    book = production_like_book()
    del book["admin_users"]
    result, _ = run(db, settings, book)
    assert result["success"] is False and "admin_users" in result["admin_users"]["error"]
    assert admins(db) == [(1, "old-admin@lineworks-local.info", "前の人", "ON")]
    assert result["notices"]["changed"]


def test_admin_users_with_zero_rows_is_not_replaced(db, settings, existing):
    book = production_like_book()
    book["admin_users"] = [book["admin_users"][0]]
    result, _ = run(db, settings, book)
    assert result["success"] is False and "0 行" in result["admin_users"]["error"]
    assert admins(db) == [(1, "old-admin@lineworks-local.info", "前の人", "ON")]


def test_notices_and_recipients_with_zero_rows_are_replaced(db, settings, existing):
    book = production_like_book()
    book["notices"] = [book["notices"][0]]
    book["mail_recipients"] = [book["mail_recipients"][0], ["", "", ""]]
    result, _ = run(db, settings, book)
    assert result["success"] is True
    assert result["notices"] == {"count": 0, "changed": True}
    assert notices(db) == [] and recipients(db) == []


def test_unreadable_notice_expiry_is_read_like_gas(db, settings, existing):
    # 有効期限の読めない文字は止めずに読み込む（GAS の文字の比較で '来月' は「期限なし」と同じ → 空）
    book = production_like_book()
    book["notices"].append(["notice", "期限が読めない", "来月", "ON"])
    result, _ = run(db, settings, book)
    assert result["success"] is True
    assert notices(db)[-1] == (len(notices(db)), "notice", "期限が読めない", None, "ON")


def test_read_failure_touches_nothing(db, settings, existing):
    fake = FakeSheets({STAGING: production_like_book()})
    fake.fail_get.add("admin_users")
    result, _ = run(db, settings, fake=fake)
    assert result["success"] is False and "SheetsError" in result["admin_users"]["error"]
    assert admins(db) == [(1, "old-admin@lineworks-local.info", "前の人", "ON")]
    # 読めない（シートそのものが無い）ときは 3 表とも触れない
    result, _ = run(db, settings, fake=FakeSheets({"other-sheet": production_like_book()}))
    assert result["success"] is False and result["changed"] == 0
    assert all("シートを読めません" in result[t]["error"] for t in ("notices", "admin_users", "mail_recipients"))
    assert admins(db) == [(1, "old-admin@lineworks-local.info", "前の人", "ON")]


def test_date_cell_and_text_expires(db, settings, existing):
    book = production_like_book()
    book["notices"] = [book["notices"][0], ["notice", "日付のセル", serial("2027-01-05"), "ON"],
                       ["warning", "文字の日付", "2027-01-06", "on"]]
    run(db, settings, book)
    assert [(n[3], n[4]) for n in notices(db)] == [(date(2027, 1, 5), "ON"), (date(2027, 1, 6), "on")]


def test_worker_runs_settings_intake_and_records_sync_runs(session_factory, settings, monkeypatch):
    fake = FakeSheets({STAGING: production_like_book()})
    monkeypatch.setattr(sheets.SheetsApi, "for_db", classmethod(lambda cls, db, app_settings=None: fake.api(settings)))
    row = worker.run_task(session_factory, "settingsIntake")
    assert row.ok is True and row.row_count == 5 and "mail_recipients" in row.message
    with session_factory() as db:
        assert len(recipients(db)) == 1
        assert db.scalars(select(SyncRun.kind)).all() == ["schedule:settingsIntake"]
    fake.fail_get.add("notices")
    row = worker.run_task(session_factory, "settingsIntake")
    assert row.ok is False and "notices" in row.message

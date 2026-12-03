"""月度ファイル・日次メール・金曜メールの仕事の決まり（二重送信の防止、失敗のとき、出力フォルダの外へ書かない、作り直し）。"""
from __future__ import annotations

import json

import pytest
from sqlalchemy import select

from app import safety, worker
from app.domain.store import kv_get
from app.models import MailLog, MailRecipient
from app.services import report
from app.services.drive import SPREADSHEET_MIME
from conftest import freeze_jst
from fake_google import FakeGoogle
from test_report_golden import FIXTURES, ROOT, load, mutate
import w_fake


@pytest.fixture
def google(monkeypatch, settings):
    g = FakeGoogle(folders={ROOT: None, "prod-folder-id": None, "outside-folder": None})
    monkeypatch.setattr(report, "make_drive", lambda db: g.drive(settings))
    monkeypatch.setattr(report, "make_sheets", lambda db: g.sheets(settings))
    return g


@pytest.fixture
def data(db, monkeypatch):
    w_fake.install(monkeypatch)
    load(db, json.loads(json.dumps(FIXTURES["base"])))


def _mails(db):
    return db.scalars(select(MailLog).order_by(MailLog.id)).all()


def test_daily_twice_in_same_day_sends_once_and_keeps_snapshot(db, monkeypatch, google, data, fake_transport):
    freeze_jst(monkeypatch, "2026-12-04 08:05:30")
    first = report.daily_report_job(db)
    assert first["sent"] == 2 and first["satDate"] == "2026-12-05" and first["attachment"] is True
    snapshot = kv_get(db, "sat_snapshot_2026-12-05")
    assert len(fake_transport.sent) == 2
    # 予約が変わってから手で動かし直しても、同じ日の分は送らない。朝に送った内容の控えも変えない
    mutate(db, {"delete": [["W002", "2026-12-05"]]})
    freeze_jst(monkeypatch, "2026-12-04 10:00:00")
    second = report.daily_report_job(db)
    assert second["sent"] == 0 and second["alreadySent"] == 2
    assert len(fake_transport.sent) == 2
    assert kv_get(db, "sat_snapshot_2026-12-05") == snapshot
    assert {m.slot for m in _mails(db)} == {"2026-12-04"}
    # 次の日は送る
    freeze_jst(monkeypatch, "2026-12-05 08:05:30")
    assert report.daily_report_job(db)["sent"] == 2


def test_saturday_twice_sends_once(db, monkeypatch, google, data, fake_transport):
    freeze_jst(monkeypatch, "2026-12-04 08:05:30")
    report.daily_report_job(db)
    freeze_jst(monkeypatch, "2026-12-04 15:02:10")
    r1 = report.saturday_deadline_mail_job(db)
    assert r1["sent"] == 2 and r1["hasChanges"] is False
    assert kv_get(db, "sat_snapshot_2026-12-05") is None  # 最後に控えを消す
    r2 = report.saturday_deadline_mail_job(db)
    assert r2["sent"] == 0 and r2["alreadySent"] == 2
    assert len(fake_transport.sent) == 4  # 朝 2 通 ＋ 金曜 2 通
    sat = [m for m in _mails(db) if m.kind == "saturdayDeadlineMailJob"]
    assert {m.slot for m in sat} == {"2026-12-05"}
    # 一時ファイルは出力フォルダの中に作り、ゴミ箱へ移した
    temps = [f for f in google.files.values() if f["name"].startswith("お弁当予約_土曜最終_")]
    assert temps and all(f["parents"] == [ROOT] and f["trashed"] for f in temps)


def test_staging_mail_goes_to_redirect(db, monkeypatch, google, data, fake_transport):
    freeze_jst(monkeypatch, "2026-12-03 08:05:30")
    report.daily_report_job(db)
    assert [m["To"] for m in fake_transport.sent] == ["redirect@lineworks-local.info"] * 2
    assert all(str(m["Subject"]).startswith("【テスト転送】") for m in fake_transport.sent)
    att = [p.get_filename() for p in fake_transport.sent[0].iter_attachments()]
    assert att == ["お弁当注文一覧_20261203.xlsx"]


def test_rebuild_failure_sends_no_mail(db, monkeypatch, google, data, fake_transport):
    freeze_jst(monkeypatch, "2026-12-03 08:05:30")
    google.fail_create = True  # 月度ファイルが作れない
    result = report.daily_report_job(db)
    assert result["success"] is False and result["step"] == "updateAdminSheetsForToday"
    assert fake_transport.sent == [] and _mails(db) == []


def test_export_failure_sends_without_attachment(db, monkeypatch, google, data, fake_transport):
    freeze_jst(monkeypatch, "2026-12-03 08:05:30")
    monkeypatch.setattr(report, "export_xlsx", lambda db, sid: (_ for _ in ()).throw(RuntimeError("export failed")))
    result = report.daily_report_job(db)
    assert result["sent"] == 2 and result["attachment"] is False
    assert all(m.attachment_names == "" for m in _mails(db))


def test_one_recipient_failure_does_not_stop_others(db, monkeypatch, google, data, fake_transport):
    db.add(MailRecipient(name="外", email="someone@example.com", active="ON"))  # 許可していないドメイン
    db.commit()
    freeze_jst(monkeypatch, "2026-12-03 08:05:30")
    result = report.daily_report_job(db)
    assert result["failed"] == 1 and result["sent"] == 2
    assert result["success"] is False  # 送れなかった宛先があれば sync_runs に失敗として残す


def test_saturday_send_failure_is_recorded_as_failure(db, monkeypatch, google, data, fake_transport):
    freeze_jst(monkeypatch, "2026-12-04 08:05:30")
    assert report.daily_report_job(db)["success"] is True
    db.add(MailRecipient(name="外", email="someone@example.com", active="ON"))
    db.commit()
    freeze_jst(monkeypatch, "2026-12-04 15:02:10")
    result = report.saturday_deadline_mail_job(db)
    assert result["success"] is False and result["failed"] == 1 and result["sent"] == 2


def test_worker_records_send_failure_in_sync_runs(session_factory, monkeypatch, google, fake_transport):
    from app.models import SyncRun

    w_fake.install(monkeypatch)
    with session_factory() as db:
        load(db, json.loads(json.dumps(FIXTURES["base"])))
        db.add(MailRecipient(name="外", email="someone@example.com", active="ON"))
        db.commit()
    freeze_jst(monkeypatch, "2026-12-03 08:06:00")
    row = worker.run_task(session_factory, "dailyReportJob")
    assert row.ok is False and "'failed': 1" in row.message
    with session_factory() as db:
        assert db.scalars(select(SyncRun).where(SyncRun.kind == "schedule:dailyReportJob")).one().ok is False


@pytest.mark.parametrize("name,expected", [("", "owner@lineworks-local.info"),
                                           ("今泉 太郎", "今泉 太郎 <owner@lineworks-local.info>")])
def test_from_name_comes_from_env(db, monkeypatch, google, data, fake_transport, settings, name, expected):
    # 差出人の表示名は .env の MAIL_FROM_NAME（空なら今までどおりアドレスだけ）
    monkeypatch.setattr(report, "get_settings", lambda: settings.model_copy(update={"mail_from_name": name}))
    freeze_jst(monkeypatch, "2026-12-03 08:05:30")
    report.daily_report_job(db)
    assert {str(m["From"]) for m in fake_transport.sent} == {expected}


def test_no_recipients_sends_nothing_and_keeps_no_snapshot(db, monkeypatch, google, data, fake_transport):
    for r in db.scalars(select(MailRecipient)).all():
        r.active = "OFF"
    db.commit()
    freeze_jst(monkeypatch, "2026-12-04 08:05:30")
    result = report.daily_report_job(db)
    assert result["sent"] == 0 and kv_get(db, "sat_snapshot_2026-12-05") is None
    # 月度ファイルは作り直している（GAS と同じく、宛先が無くても updateAdminSheetsForToday は動く）
    assert google.find("お弁当予約_総務管理_2026年12月度")


def test_month_file_switches_on_16th(db, monkeypatch, google, data):
    freeze_jst(monkeypatch, "2026-12-15 23:59:59")
    a = report.update_admin_sheets_for_today(db)
    freeze_jst(monkeypatch, "2026-12-16 00:10:00")
    b = report.update_admin_sheets_for_today(db)
    assert (a["monthKey"], b["monthKey"]) == ("2026年12月度", "2027年01月度")
    assert a["spreadsheetId"] != b["spreadsheetId"] and a["created"] and b["created"]
    head = google.books[b["spreadsheetId"]].by_title("新工場").values
    assert head[(1, 3)] == "2026-12-16" and head[(1, 33)] == "2027-01-15"


def test_rebuild_existing_file_clears_and_keeps_order(db, monkeypatch, google, data, settings):
    """2 回目は同じファイルを探して作り直す（前の値・色を消す）。シートの並びとほかのシートはそのまま。"""
    freeze_jst(monkeypatch, "2026-12-04 08:05:30")
    first = report.update_admin_sheets_for_today(db)
    book = google.books[first["spreadsheetId"]]
    assert [s.title for s in book.sheets] == ["新工場", "本社工場", "全拠点合計"]  # シート1 は消した
    dump1 = book.dump()
    sheet = book.by_title("新工場")
    sheet.values[(40, 5)] = "古い値"
    sheet.bg[(40, 5)] = "#ff0000"
    sheet.bold.add((41, 1))
    book.sheets.insert(0, book.sheets.pop(2))  # 人が並べ替えた
    book.sheets.append(type(sheet)(77, "メモ"))
    second = report.update_admin_sheets_for_today(db)
    assert second["spreadsheetId"] == first["spreadsheetId"] and second["created"] is False
    assert [s.title for s in book.sheets] == ["全拠点合計", "新工場", "本社工場", "メモ"]
    assert {s["name"]: s for s in book.dump()["sheets"] if s["name"] != "メモ"} == {s["name"]: s for s in dump1["sheets"]}


def test_rebuild_widens_narrow_existing_sheet(db, monkeypatch, google, data):
    """前からある 26 列のシートでも、日付の列（32 列以上）が書ける（Sheets API はグリッドの外に書けない）。"""
    fid = google.add_file("お弁当予約_総務管理_2026年12月度", ROOT)
    google.books[fid].sheets[0].title = "新工場"
    freeze_jst(monkeypatch, "2026-12-04 08:05:30")
    report.update_admin_sheets_for_today(db)
    sheet = google.books[fid].by_title("新工場")
    assert sheet.cols >= 32 and sheet.values[(1, 32)] == "2026-12-15"
    appended = [r for c in google.calls if c[3] and "requests" in c[3] for r in c[3]["requests"] if "appendDimension" in r]
    assert appended and appended[0]["appendDimension"]["dimension"] == "COLUMNS"


def test_month_file_requests_shape(db, monkeypatch, google, data):
    """値は USER_ENTERED（見出しの日付が日付として入る）、書式は色・太字・固定・列幅の自動調整。"""
    freeze_jst(monkeypatch, "2026-12-04 08:05:30")
    report.update_admin_sheets_for_today(db)
    value_calls = [c for c in google.calls if c[1].endswith("/values:batchUpdate")]
    assert len(value_calls) == 1 and value_calls[0][3]["valueInputOption"] == "USER_ENTERED"
    ranges = [d["range"] for d in value_calls[0][3]["data"]]
    assert ranges == ["'新工場'!A1:AF12", "'本社工場'!A1:AF11", "'全拠点合計'!A1:AG19"]
    reqs = [r for c in google.calls if c[1].endswith(":batchUpdate") and not c[1].endswith("values:batchUpdate")
            for r in c[3]["requests"]]
    kinds = {next(iter(r)) for r in reqs}
    assert {"addSheet", "deleteSheet", "repeatCell", "updateCells", "updateSheetProperties",
            "autoResizeDimensions"} <= kinds
    frozen = [r["updateSheetProperties"]["properties"]["gridProperties"] for r in reqs if "updateSheetProperties" in r]
    assert frozen == [{"frozenRowCount": 1, "frozenColumnCount": 2}] * 3


def test_never_writes_outside_output_folder(db, monkeypatch, google, data, settings):
    """出力フォルダの外のスプレッドシートには書かない（書く前に Drive の parents で確かめる）。"""
    outside = google.add_file("お弁当予約_総務管理_2026年12月度", "outside-folder")
    before = len(google.calls)
    with pytest.raises(safety.UnsafeWriteError):
        report.write_sheets(google.sheets(settings), outside, [report.SheetDraft("新工場")])
    assert not any(c[0] == "POST" for c in google.calls[before:])
    # staging から本番の出力フォルダにも作らない
    with pytest.raises(safety.UnsafeWriteError):
        google.drive(settings).create_spreadsheet_in("prod-folder-id", "x")
    # 外にある同じ名前のファイルは使わず、出力フォルダの中に作る
    freeze_jst(monkeypatch, "2026-12-04 08:05:30")
    info = report.update_admin_sheets_for_today(db)
    assert info["spreadsheetId"] != outside and google.files[info["spreadsheetId"]]["parents"] == [ROOT]
    assert google.books[outside].dump()["sheets"][0]["values"] == {}


def test_find_uses_spreadsheet_mime(db, monkeypatch, google, data):
    google.add_file("お弁当予約_総務管理_2026年12月度", ROOT, mime="application/pdf")
    freeze_jst(monkeypatch, "2026-12-04 08:05:30")
    info = report.update_admin_sheets_for_today(db)
    assert google.files[info["spreadsheetId"]]["mimeType"] == SPREADSHEET_MIME


def test_worker_schedules_point_to_report():
    for name, fn in (("dailyReportJob", report.daily_report_job),
                     ("saturdayDeadlineMailJob", report.saturday_deadline_mail_job),
                     ("updateAdminSheetsForToday", report.update_admin_sheets_for_today)):
        assert worker._resolve(worker.SCHEDULES[name].hook) is fn
    summary = "\n".join(worker.schedule_summary())
    assert "dailyReportJob@08:05:ready" in summary and "saturdayDeadlineMailJob@15:02(weekday 4):ready" in summary


def test_worker_runs_daily_job_once_per_slot(session_factory, monkeypatch, google, fake_transport):
    """worker の枠（sync_runs）から動かしても 1 回だけ。結果は sync_runs に残る。"""
    w_fake.install(monkeypatch)
    with session_factory() as db:
        load(db, json.loads(json.dumps(FIXTURES["base"])))
    moment = freeze_jst(monkeypatch, "2026-12-03 08:06:00")
    sched = worker.Scheduler(session_factory, now=lambda: moment)
    ran = sched.tick()
    assert "dailyReportJob" in ran and "updateAdminSheetsForToday" not in ran
    assert sched.tick() == []
    assert len(fake_transport.sent) == 2

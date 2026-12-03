"""日次メール・出勤土曜の最終確定メール・月度ファイル・金曜の一時ファイルを、GAS 版のコードの出力と 1 文字ずつ比べる。

期待値（tests/gas_golden/golden.json）は、src/*.gs をそのまま Node で動かして作ったもの（tests/gas_golden/run_gas.js）。
入力（fixtures.json）は GAS と VPS 版の両方に同じものを入れる。Node と src/ がある手元では、golden.json が
今の src/ の出力と同じか（古くなっていないか）も確かめる。
"""
from __future__ import annotations

import json
import shutil
import subprocess
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from sqlalchemy import select

from app.models import CalendarDay, KeyValue, MailLog, MailRecipient, MenuPeriod, Reservation, Tokuben, Worker
from app.services import report
from conftest import freeze_jst
from fake_google import FakeGoogle
import w_fake

HERE = Path(__file__).parent / "gas_golden"
FIXTURES = json.loads((HERE / "fixtures.json").read_text(encoding="utf-8"))
GOLDEN = json.loads((HERE / "golden.json").read_text(encoding="utf-8"))
_PARENTS = Path(__file__).resolve().parents
SRC = _PARENTS[3] / "src" if len(_PARENTS) > 3 else Path("/nonexistent-src")  # イメージの中（/app/tests）では src が無い
ROOT = "staging-folder-id"


def _d(text: str):
    return date.fromisoformat(text) if text else None


def load(db, data: dict) -> None:
    for i, r in enumerate(data["workers"]):
        db.add(Worker(code=r[0], name=r[1], dept=r[2], task=r[3], location=r[4], staff_type=r[5]))
    for r in data["calendar"]:
        db.add(CalendarDay(date=_d(r[0]), type=r[1], weekday=r[2], note=r[3]))
    for i, r in enumerate(data["menu_periods"]):
        db.add(MenuPeriod(id=r[0], menu=r[1], name=r[2], start_date=_d(r[3]), end_date=_d(r[4]), active=r[5],
                          flyer_file_id=r[6], flyer_file_name=r[7], updated_by=r[9], seq=i + 1))
    for i, r in enumerate(data["tokuben"]):
        db.add(Tokuben(id=r[0], date=_d(r[1]), name=r[2], price=Decimal(str(r[3])), active=r[4], flyer_file_id=r[5],
                       flyer_file_name=r[6], seq=i + 1))
    for r in data["mail_recipients"]:
        db.add(MailRecipient(name=r[0], email=r[1], active=r[2]))
    for i, r in enumerate(data["reservations"]):
        add_reservation(db, r, i + 1)
    db.commit()


def add_reservation(db, r: list, seq: int) -> None:
    db.add(Reservation(worker_code=r[0], worker_name=r[1], dept=r[2], staff_type=r[3], date=_d(r[4]), order_state=r[5],
                       location=r[6], updated_by=r[8], seq=seq))


def mutate(db, step: dict) -> None:
    for code, ymd in step.get("delete", []):
        db.delete(db.get(Reservation, (code, _d(ymd))))
    for code, ymd, state in step.get("set", []):
        db.get(Reservation, (code, _d(ymd))).order_state = state
    seq = max(r.seq for r in db.scalars(select(Reservation)).all()) + 1
    for r in step.get("add", []):
        add_reservation(db, r, seq)
        seq += 1
    db.commit()


@pytest.fixture
def google(monkeypatch, settings):
    g = FakeGoogle(folders={ROOT: None, "prod-folder-id": None})
    monkeypatch.setattr(report, "make_drive", lambda db: g.drive(settings))
    monkeypatch.setattr(report, "make_sheets", lambda db: g.sheets(settings))
    return g


def run_scenario(db, monkeypatch, google, scenario: dict) -> list[dict]:
    w_fake.install(monkeypatch)
    data = json.loads(json.dumps(FIXTURES["base"]))
    data.update(scenario.get("data", {}))
    load(db, data)
    out = []
    seen_mail = 0
    for step in scenario["steps"]:
        if step["op"] == "mutate":
            mutate(db, step)
            out.append({"op": "mutate"})
            continue
        freeze_jst(monkeypatch, step["now"])
        before = set(google.files)
        if step["op"] == "daily":
            result = report.daily_report_job(db)
        else:
            result = report.saturday_deadline_mail_job(db)
        assert result.get("success") is not False, result
        logs = db.scalars(select(MailLog).order_by(MailLog.id)).all()
        mails = [{"to": m.to_addrs, "subject": m.subject, "body": m.body_text,
                  "attachments": [a for a in m.attachment_names.split(", ") if a]} for m in logs[seen_mail:]]
        assert all(m.sent for m in logs[seen_mail:])
        seen_mail = len(logs)
        props = {k.key: k.value for k in db.scalars(select(KeyValue)).all() if k.key.startswith("sat_snapshot_")}
        item = {"op": step["op"], "now": step["now"], "mails": mails, "props": props}
        if step["op"] == "daily":
            key = report.get_month_key(step["now"][:10])
            item["monthFile"] = google.book_by_name("お弁当予約_総務管理_" + key).dump()
        else:
            new = [fid for fid in google.files if fid not in before and fid in google.books]
            item["tempFiles"] = [dict(google.books[fid].dump(), trashed=google.files[fid]["trashed"]) for fid in new]
        out.append(item)
    return out


@pytest.mark.parametrize("name", [s["name"] for s in FIXTURES["scenarios"]])
def test_matches_gas(name, db, monkeypatch, google, fake_transport):
    scenario = next(s for s in FIXTURES["scenarios"] if s["name"] == name)
    got = run_scenario(db, monkeypatch, google, scenario)
    want = GOLDEN["scenarios"][name]
    assert len(got) == len(want)
    for g, w in zip(got, want):
        assert g["op"] == w["op"]
        if g["op"] == "mutate":
            continue
        assert len(g["mails"]) == len(w["mails"])
        for gm, wm in zip(g["mails"], w["mails"]):
            assert gm["to"] == wm["to"]
            assert gm["subject"] == wm["subject"]
            assert gm["body"].split("\n") == wm["body"].split("\n")  # 行ごとに比べる（違いが読みやすい）
            assert gm["body"] == wm["body"]
            assert gm["attachments"] == wm["attachments"]
        assert g["props"] == w["props"]
        if g["op"] == "daily":
            assert g["monthFile"] == w["monthFile"]
        else:
            assert g["tempFiles"] == w["tempFiles"]


def test_month_keys_match_gas():
    for ymd, key in GOLDEN["monthKeys"].items():
        assert report.get_month_key(ymd) == key
    assert report.get_month_range("2027年01月度") == ("2026-12-16", "2027-01-15")
    assert report.get_month_range("2026年12月度") == ("2026-11-16", "2026-12-15")
    assert report.get_month_range("12月度") is None


def test_golden_is_current(tmp_path):
    """src/*.gs と Node がある手元では、golden.json を作り直して同じか確かめる（期待値が古くないこと）。"""
    node = shutil.which("node")
    if node is None or not (SRC / "MailService.gs").exists():
        pytest.skip("Node か src/ が無い")
    out = tmp_path / "golden.json"
    subprocess.run([node, str(HERE / "run_gas.js"), str(SRC), str(HERE / "fixtures.json"), str(out)], check=True,
                   timeout=120)
    assert json.loads(out.read_text(encoding="utf-8")) == GOLDEN

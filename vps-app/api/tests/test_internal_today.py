"""ダッシュボード向けの読み取り入口 GET /api/internal/today（app/internal.py）。"""
from __future__ import annotations

import datetime as dt

import pytest

from app import models
from app.config import get_settings
from conftest import freeze_jst, make_settings

TOKEN = "dash-token-for-tests-0123456789"
URL = "/api/internal/today"


@pytest.fixture
def with_token(app):
    app.dependency_overrides[get_settings] = lambda: make_settings(dashboard_read_token=TOKEN)


def _auth(token: str = TOKEN) -> dict:
    return {"Authorization": f"Bearer {token}"}


def _add(db, code: str, day: str, state: str, **kw) -> None:
    db.add(models.Reservation(
        worker_code=code, date=dt.date.fromisoformat(day), worker_name=kw.get("name", "氏名" + code),
        dept=kw.get("dept", "製造部"), staff_type=kw.get("staff_type", "工場"), order_state=state,
        location=kw.get("location", "新工場"), updated_by="someone@lineworks-local.info",
        updated_at=dt.datetime(2026, 12, 15, 23, 0, tzinfo=dt.timezone.utc),
    ))
    db.commit()


def test_not_configured_is_404(client):
    r = client.get(URL, headers=_auth())
    assert r.status_code == 404


def test_missing_or_wrong_token_is_401(client, with_token):
    assert client.get(URL).status_code == 401
    assert client.get(URL, headers=_auth("wrong")).status_code == 401
    assert client.get(URL, headers={"Authorization": TOKEN}).status_code == 401
    assert client.get(URL, headers={"Authorization": f"Basic {TOKEN}"}).status_code == 401


def test_bad_date_is_400(client, with_token):
    for bad in ("2026-1-5", "20261216", "2026-13-01", "2026-02-30", "x"):
        r = client.get(URL, params={"date": bad}, headers=_auth())
        assert r.status_code == 400, bad


def test_request_through_proxy_is_404(client, with_token):
    for h in ("X-Forwarded-For", "CF-Connecting-IP", "X-Real-IP"):
        r = client.get(URL, headers={**_auth(), h: "203.0.113.5"})
        assert r.status_code == 404, h


def test_returns_only_that_days_orders_and_allowed_fields(client, db, with_token, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-16 10:31:05")
    _add(db, "1002", "2026-12-16", "okazu", location="本社工場", staff_type="事務所")
    _add(db, "1001", "2026-12-16", "bento")
    _add(db, "1003", "2026-12-16", "")  # 注文なし（空）は返さない
    _add(db, "1004", "2026-12-17", "don")  # ほかの日
    r = client.get(URL, headers=_auth())
    assert r.status_code == 200
    assert r.headers["cache-control"] == "no-store"
    body = r.json()
    assert body["app"] == "bento"
    assert body["date"] == "2026-12-16"
    assert body["generatedAt"] == "2026-12-16T10:31:05+09:00"
    assert body["confirmed"] is True
    assert set(body) == {"app", "date", "generatedAt", "confirmed", "items"}
    assert [i["workerCode"] for i in body["items"]] == ["1001", "1002"]
    assert body["items"][1] == {
        "workerCode": "1002", "workerName": "氏名1002", "dept": "製造部", "staffType": "事務所",
        "location": "本社工場", "orderState": "okazu",
    }
    assert "someone@" not in r.text  # 更新者のメールは出さない


def test_cancelled_order_is_not_returned(client, db, with_token, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-16 07:00:00")
    _add(db, "1001", "2026-12-16", "bento")
    db.delete(db.get(models.Reservation, ("1001", dt.date(2026, 12, 16))))  # 取消は行の削除
    db.commit()
    body = client.get(URL, params={"date": "2026-12-16"}, headers=_auth()).json()
    assert body["items"] == []


@pytest.mark.parametrize("now, day, expected", [
    ("2026-12-16 08:04:59", "2026-12-16", False),
    ("2026-12-16 08:05:00", "2026-12-16", True),
    ("2026-12-16 23:00:00", "2026-12-17", False),
    ("2026-12-16 06:00:00", "2026-12-15", True),
])
def test_confirmed_flag(client, with_token, monkeypatch, now, day, expected):
    freeze_jst(monkeypatch, now)
    body = client.get(URL, params={"date": day}, headers=_auth()).json()
    assert body["confirmed"] is expected
    assert body["date"] == day


def test_does_not_write(client, db, with_token, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-16 09:00:00")
    _add(db, "1001", "2026-12-16", "bento")
    before = db.query(models.OperationLog).count()
    client.get(URL, headers=_auth())
    assert db.query(models.OperationLog).count() == before
    assert db.query(models.UserSession).count() == 0

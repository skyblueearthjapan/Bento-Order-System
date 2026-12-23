"""社内ポータルの窓口の入口 /api/agent/*（app/agent_api.py）。"""
from __future__ import annotations

import datetime as dt

import pytest

from app import models
from app.config import get_settings
from conftest import freeze_jst, make_settings

TOKEN = "agent-token-for-tests-0123456789"
H = {"Authorization": f"Bearer {TOKEN}", "X-Agent-User": "taro%40lineworks-local.info"}


@pytest.fixture
def agent(app, db, monkeypatch):
    app.dependency_overrides[get_settings] = lambda: make_settings(agent_api_token=TOKEN)
    freeze_jst(monkeypatch, "2026-12-23 07:00:00")  # 水曜
    db.add_all([
        models.Worker(code="1001", name="山田 太郎", dept="製造部", location="新工場", staff_type="工場"),
        models.Worker(code="1002", name="佐藤 花子", dept="総務部", location="本社工場", staff_type="事務所"),
        models.MenuPeriod(id="P1", menu="men", name="冬の麺", start_date=dt.date(2026, 12, 24),
                          end_date=dt.date(2026, 12, 31), active="ON", seq=1),
        models.CalendarDay(date=dt.date(2026, 12, 25), type="祝日", weekday="金", note=""),
    ])
    db.commit()


def post(client, path, body, key="k1", headers=None):
    h = dict(H)
    if key:
        h["X-Idempotency-Key"] = key
    h.update(headers or {})
    return client.post(path, json=body, headers=h)


def orders(db):
    return {(r.worker_code, r.date.isoformat()): r for r in db.query(models.Reservation).all()}


def test_not_configured_is_404(client):
    assert client.get("/api/agent/options", headers=H).status_code == 404
    assert client.post("/api/agent/order", json={}, headers=H).status_code == 404


def test_wrong_token_is_401_and_proxy_is_404(client, agent):
    assert client.get("/api/agent/options").status_code == 401
    assert client.get("/api/agent/options", headers={"Authorization": "Bearer x"}).status_code == 401
    assert client.get("/api/agent/options", headers={**H, "X-Forwarded-For": "1.2.3.4"}).status_code == 404


def test_options(client, agent):
    r = client.get("/api/agent/options", headers=H)
    assert r.status_code == 200 and r.headers["cache-control"] == "no-store"
    b = r.json()
    assert b["today"] == "2026-12-23" and b["lastDate"] == "2027-01-06"
    assert [p["workerCode"] for p in b["people"]] == ["1001", "1002"]
    assert b["depts"] == ["製造部", "総務部"]
    assert b["locations"] == ["新工場", "本社工場"]
    days = {d["date"]: d for d in b["days"]}
    assert [m["key"] for m in days["2026-12-23"]["menus"]] == ["bento", "okazu"]
    assert days["2026-12-23"]["menus"][0] == {"key": "bento", "label": "弁当（450円）",
                                              "deadline": "2026-12-23 08:00", "open": True}
    men = [m for m in days["2026-12-24"]["menus"] if m["key"] == "men"][0]
    assert men["deadline"] == "2026-12-23 08:00" and men["open"] is True
    assert days["2026-12-25"]["holiday"] is True and days["2026-12-25"]["menus"] == []


def test_order_dry_run_then_send(client, db, agent):
    body = {"workerCode": "1001", "date": "2026-12-24", "orderState": "bento", "dryRun": True}
    r = post(client, "/api/agent/order", body, key=None)
    assert r.status_code == 200
    b = r.json()
    assert b["dryRun"] is True and b["expectOrderState"] == ""
    assert b["message"] == "12/24(木) の 山田 太郎（1001） さんに「弁当（450円）・新工場」を注文します。"
    assert orders(db) == {}

    body.update(dryRun=False, expectOrderState="")
    r = post(client, "/api/agent/order", body)
    assert r.status_code == 200, r.text
    assert r.json()["ok"] is True and r.json()["id"] == "1001_2026-12-24"
    row = orders(db)[("1001", "2026-12-24")]
    assert (row.order_state, row.location, row.worker_name) == ("bento", "新工場", "山田 太郎")
    assert row.updated_by == "窓口:taro@lineworks-local.info"
    log = db.query(models.OperationLog).one()
    assert log.user_email == "窓口:taro@lineworks-local.info" and log.action == "upsert"

    # 同じキーの 2 回目は 1 回目の返事（二重に書かない）
    again = post(client, "/api/agent/order", body)
    assert again.json() == r.json() and db.query(models.OperationLog).count() == 1


def test_idempotency_key_required(client, agent):
    r = post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-24", "orderState": "bento"}, key=None)
    assert r.status_code == 400 and "X-Idempotency-Key" in r.json()["error"]


def test_overwrite_warning_and_expect_conflict(client, db, agent):
    post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-24", "orderState": "okazu"}, key="a")
    b = post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-24", "orderState": "men",
                                          "dryRun": True}, key=None).json()
    assert b["expectOrderState"] == "okazu"
    assert any("上書き" in w for w in b["warnings"]) and any("取消もできません" in w for w in b["warnings"])
    r = post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-24", "orderState": "men",
                                          "expectOrderState": ""}, key="b")
    assert r.status_code == 409 and r.json()["current"]["orderState"] == "okazu"
    assert "pending" not in r.json()
    assert orders(db)[("1001", "2026-12-24")].order_state == "okazu"


def test_same_key_in_progress_is_409_pending(client, db, agent):
    # 同じキーを処理中（まだ終わっていない）なら 409 に pending: true。先に変わった 409 と見分けられる
    db.add(models.IdempotencyKey(user_email="agent", key="busy", fn="agent_order", response_json="",
                                 completed=False, created_at=dt.datetime.now(dt.timezone.utc)))
    db.commit()
    r = post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-24", "orderState": "bento"},
             key="busy")
    assert r.status_code == 409
    assert r.json() == {"ok": False, "error": "同じ操作をいま処理しています。", "pending": True}
    assert orders(db) == {}


def test_same_order_is_no_change(client, db, agent):
    post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-24", "orderState": "bento"}, key="a")
    r = post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-24", "orderState": "bento"}, key="b")
    assert r.json()["changed"] is False and db.query(models.OperationLog).count() == 1


@pytest.mark.parametrize("body, field, text", [
    ({"workerCode": "9999", "date": "2026-12-24", "orderState": "bento"}, "workerCode", "いません"),
    ({"workerCode": "1001", "date": "2026-12-24", "orderState": "sushi"}, "orderState", "メニュー"),
    ({"workerCode": "1001", "date": "2026/12/24", "orderState": "bento"}, "date", "YYYY-MM-DD"),
    ({"workerCode": "1001", "date": "2026-12-24", "orderState": "bento", "location": "東京"}, "location", "拠点"),
    ({"workerCode": "1001", "date": "2026-12-22", "orderState": "bento"}, None, "過去"),
    ({"workerCode": "1001", "date": "2027-01-07", "orderState": "bento"}, None, "2週間"),
    ({"workerCode": "1001", "date": "2026-12-25", "orderState": "bento"}, None, "休日"),
    ({"workerCode": "1001", "date": "2026-12-23", "orderState": "men"}, None, "受付していません"),
    ({"workerCode": "1001", "date": "2026-12-24", "orderState": "bento", "who": "x"}, "who", "知らない項目"),
])
def test_rejects(client, db, agent, body, field, text):
    r = post(client, "/api/agent/order", body)
    assert r.status_code == 400, r.text
    assert text in r.json()["error"]
    if field:
        assert r.json()["field"] == field
    assert orders(db) == {}


def test_deadline_passed(client, db, agent, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-23 08:00:00")
    r = post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-23", "orderState": "bento"})
    assert r.status_code == 400 and "締切" in r.json()["error"]
    r = post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-24", "orderState": "men"}, key="m")
    assert r.status_code == 400 and "締切" in r.json()["error"]


def test_body_must_be_json_object(client, agent):
    h = {**H, "X-Idempotency-Key": "z", "Content-Type": "text/plain"}
    assert client.post("/api/agent/order", content="a", headers=h).status_code == 415
    assert post(client, "/api/agent/order", ["x"]).status_code == 400
    assert post(client, "/api/agent/order", {"workerCode": 1001}).status_code == 400
    big = {"workerCode": "1001", "date": "2026-12-24", "orderState": "x" * 20000}
    assert post(client, "/api/agent/order", big).status_code == 413


def test_cancel_and_orders(client, db, agent):
    post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-24", "orderState": "bento"}, key="a")
    post(client, "/api/agent/order", {"workerCode": "1001", "date": "2026-12-28", "orderState": "okazu",
                                      "location": "本社工場"}, key="b")
    b = client.get("/api/agent/orders", params={"workerCode": "1001"}, headers=H).json()
    assert [o["date"] for o in b["orders"]] == ["2026-12-24", "2026-12-28"]
    assert b["orders"][1] == {"date": "2026-12-28", "orderState": "okazu", "label": "おかずのみ（350円）",
                              "location": "本社工場", "dateLabel": "12/28(月)", "deadline": "2026-12-28 08:00",
                              "canChange": True}
    assert "updatedBy" not in b["orders"][0]

    d = post(client, "/api/agent/cancel", {"workerCode": "1001", "date": "2026-12-24", "dryRun": True}, key=None)
    assert d.json()["message"] == "12/24(木) の 山田 太郎（1001） さんの注文「弁当（450円）」を取り消します。"
    r = post(client, "/api/agent/cancel", {"workerCode": "1001", "date": "2026-12-24", "expectOrderState": "bento"},
             key="c")
    assert r.status_code == 200 and r.json()["message"].endswith("取り消しました。")
    assert ("1001", "2026-12-24") not in orders(db)
    # ほかの人の分は取り消せない（その人の注文が無い）
    r = post(client, "/api/agent/cancel", {"workerCode": "1002", "date": "2026-12-28"}, key="d")
    assert r.status_code == 400 and "ありません" in r.json()["error"]
    assert ("1001", "2026-12-28") in orders(db)


def test_orders_requires_worker_and_valid_range(client, agent):
    assert client.get("/api/agent/orders", headers=H).status_code == 400
    assert client.get("/api/agent/orders", params={"workerCode": "9999"}, headers=H).status_code == 400
    r = client.get("/api/agent/orders", params={"workerCode": "1001", "from": "2026-12-01", "to": "2027-03-01"},
                   headers=H)
    assert r.status_code == 400


def test_uvicorn_access_log_drops_the_query_string(app):
    """uvicorn のアクセスログに ?workerCode= や日付、/auth/callback の ?code= を残さない。"""
    import logging

    from app.main import DropQueryString, create_app

    create_app(load_handlers=False)  # app の分と合わせて二度作っても一つだけ
    access = logging.getLogger("uvicorn.access")
    assert len([f for f in access.filters if isinstance(f, DropQueryString)]) == 1
    for path, shown in (("/api/agent/orders?workerCode=1001&from=2026-12-24&to=2027-01-06", "/api/agent/orders"),
                        ("/auth/callback?code=x&state=y?z", "/auth/callback"), ("/healthz", "/healthz")):
        record = logging.LogRecord("uvicorn.access", logging.INFO, "", 0, '%s - "%s %s HTTP/%s" %d',
                                   ("10.96.0.10:1", "GET", path, "1.1", 200), None)
        assert access.filter(record)
        assert record.getMessage() == f'10.96.0.10:1 - "GET {shown} HTTP/1.1" 200'

"""domain/reservations.py（Code.gs・SheetService.gs の移植）: api_bootstrap・api_applyPatch・お知らせ・一覧。

呼び出しは rpc.dispatch を通す（JSON の形とトランザクションまで確かめる）。2026-12-03 は木曜。
"""
import json
from datetime import date, datetime, timezone

import pytest
from sqlalchemy import select

from app import rpc
from app.auth import user_from_email
from app.constants import DEFAULT_NOTICE, DEFAULT_WARNING
from app.domain import reservations
from app.models import AdminUser, CalendarDay, MenuPeriod, Notice, OperationLog, Reservation, Tokuben, Worker

from conftest import freeze_jst

ME = "tanaka@lineworks-local.info"


@pytest.fixture(autouse=True)
def handlers():
    rpc.reset_registry()
    assert len(rpc.load_domain_handlers()) == 12
    yield


def call(db, settings, fn, *args, email=ME):
    resp = rpc.dispatch(fn, list(json.loads(json.dumps(args))), db=db, user=user_from_email(email), settings=settings)
    body = json.loads(resp.body)
    return resp.status_code, body


@pytest.fixture
def seeded(db):
    db.add_all([
        Worker(seq=1, code="1001", name="山田 太郎", dept="製造部", location="新工場", staff_type="工場"),
        Worker(seq=2, code="1002", name="佐藤 花子", dept="総務部", location="本社工場", staff_type="事務所"),
        Worker(seq=3, code="1001", name="山田 太郎", dept="営業部", location="本社工場", staff_type="事務所"),
        CalendarDay(date=date(2026, 12, 7), type="祝日"),
        CalendarDay(date=date(2026, 12, 12), type="出勤土曜"),
        MenuPeriod(id="P1", menu="men", name="冬の麺", start_date=date(2026, 12, 1), end_date=date(2026, 12, 31),
                   active="ON", seq=1),
        Tokuben(id="T1", date=date(2026, 12, 10), name="うなぎ", price=1200, active="ON", seq=1),
        Reservation(worker_code="1002", worker_name="佐藤 花子", date=date(2026, 12, 4), order_state="bento",
                    location="本社工場", seq=5, updated_at=datetime(2026, 12, 1, 0, 0, tzinfo=timezone.utc),
                    updated_by="sato@lineworks-local.info"),
    ])
    db.commit()
    return db


def ch(date_, order="bento", code="1001", name="山田 太郎", location="新工場"):
    return {"workerCode": code, "workerName": name, "date": date_, "orderState": order, "location": location}


def rows(db):
    return [(r.worker_code, r.date.isoformat(), r.order_state, r.seq)
            for r in db.execute(select(Reservation).order_by(Reservation.seq)).scalars()]


# ===== api_applyPatch =====


def test_apply_patch_result_shape_and_rows(seeded, settings, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 07:30:00")
    status, body = call(seeded, settings, "api_applyPatch", [
        ch("2026-12-04"),                                     # 新しい行
        ch("2026-12-02"),                                     # 過去日
        ch("2026-12-04", "", code="1002", name="佐藤 花子"),     # 取消 = 行の削除
    ])
    assert status == 200 and body["ok"] is True
    ok, past, cancel = body["result"]
    assert ok == {
        "success": True, "workerCode": "1001", "date": "2026-12-04", "error": None,
        "row": {"workerCode": "1001", "workerName": "山田 太郎", "dept": "製造部", "staffType": "工場",
                "date": "2026-12-04", "orderState": "bento", "location": "新工場",
                "updatedAt": "2026-12-03 07:30:00", "updatedBy": ME},
    }
    assert past == {"success": False, "workerCode": "1001", "date": "2026-12-02", "row": None,
                    "error": "過去の日付は変更できません", "permanent": True, "current": None}
    assert cancel == {"success": True, "workerCode": "1002", "date": "2026-12-04", "row": None, "error": None}
    seeded.expire_all()
    # 新しい行は seq が末尾（既存の最大 5 の次）。部署・スタッフ種類は同じコードの最初の行から
    assert rows(seeded) == [("1001", "2026-12-04", "bento", 6)]
    r = seeded.get(Reservation, ("1001", date(2026, 12, 4)))
    assert (r.dept, r.staff_type, r.updated_by) == ("製造部", "工場", ME)
    logs = seeded.execute(select(OperationLog).order_by(OperationLog.seq)).scalars().all()
    assert [(x.action, x.worker_code, x.date.isoformat(), x.order_state, x.location, x.user_email) for x in logs] == [
        ("upsert", "1001", "2026-12-04", "bento", "新工場", ME),
        ("upsert", "1002", "2026-12-04", "", "新工場", ME),  # 取消も送った拠点のまま記録（GAS と同じ）
    ]


def test_apply_patch_failure_returns_current(seeded, settings, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-04 08:00:00")
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04", "okazu", code="1002", name="")])
    assert status == 200
    [res] = body["result"]
    assert res["success"] is False and res["permanent"] is True
    assert res["error"] == "当日分の締切(AM8:00)を過ぎています"
    assert res["current"] == {"workerCode": "1002", "workerName": "佐藤 花子", "dept": "", "staffType": "",
                              "date": "2026-12-04", "orderState": "bento", "location": "本社工場",
                              "updatedAt": "2026-12-01 09:00:00", "updatedBy": "sato@lineworks-local.info"}


def test_update_keeps_name_when_empty_and_refreshes_dept(seeded, settings, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 09:00:00")
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04", "okazu", code="1002", name="")])
    assert body["result"][0]["success"] is True
    assert body["result"][0]["row"]["workerName"] == ""  # 戻り値は GAS と同じく送った名前（空）
    seeded.expire_all()
    r = seeded.get(Reservation, ("1002", date(2026, 12, 4)))
    assert (r.worker_name, r.order_state, r.dept, r.staff_type, r.seq) == ("佐藤 花子", "okazu", "総務部", "事務所", 5)


def test_same_key_twice_in_one_patch_uses_latest(seeded, settings, monkeypatch):
    # 同じ日を続けて送ると、後の件は前の件の結果を「いまの予約」として判定する
    freeze_jst(monkeypatch, "2026-12-02 07:00:00")
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04", "men"), ch("2026-12-04", "bento")])
    assert [r["success"] for r in body["result"]] == [True, True]
    seeded.expire_all()
    assert seeded.get(Reservation, ("1001", date(2026, 12, 4))).order_state == "bento"


def test_one_failure_does_not_roll_back_others(seeded, settings, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")
    original = reservations.upsert_reservation

    def flaky(db, change, ctx, email):
        row = original(db, change, ctx, email)
        if change["date"] == "2026-12-08":
            raise RuntimeError("シートに書けませんでした")
        return row

    monkeypatch.setattr(reservations, "upsert_reservation", flaky)
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04"), ch("2026-12-08"), ch("2026-12-09")])
    assert status == 200
    assert [r["success"] for r in body["result"]] == [True, False, True]
    assert body["result"][1] == {"success": False, "workerCode": "1001", "date": "2026-12-08", "row": None,
                                 "error": "保存できませんでした。時間をおいてもう一度お試しください。",
                                 "permanent": False, "current": None}
    seeded.expire_all()
    assert [r[1] for r in rows(seeded) if r[0] == "1001"] == ["2026-12-04", "2026-12-09"]


def test_row_rpc_error_message_is_kept(seeded, settings, monkeypatch):
    # 業務エラー（RpcError）の文はそのまま返す。ほかの例外の中身（上の test）は利用者に見せない
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")

    def busy(db, change, ctx, email):
        raise rpc.RpcError("業務の文")

    monkeypatch.setattr(reservations, "upsert_reservation", busy)
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04")])
    assert status == 200 and body["result"][0]["error"] == "業務の文" and body["result"][0]["permanent"] is False


def test_apply_patch_rejects_more_than_200_changes(seeded, settings, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04")] * 201)
    assert (status, body) == (400, {"ok": False, "error": "一度に保存できるのは200件までです。"})
    assert rows(seeded) == [("1002", "2026-12-04", "bento", 5)]
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04")] * 200)
    assert status == 200 and len(body["result"]) == 200


def test_unknown_worker_cannot_make_new_reservation(seeded, settings, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04", code="9999", name="だれか"),
                                                             ch("2026-12-04")])
    assert status == 200
    assert body["result"][0] == {"success": False, "workerCode": "9999", "date": "2026-12-04", "row": None,
                                 "error": "作業員が見つかりません。", "permanent": True, "current": None}
    assert body["result"][1]["success"] is True
    assert all(r[0] != "9999" for r in rows(seeded))


def test_retired_worker_with_reservation_can_change_and_cancel(seeded, settings, monkeypatch):
    # 作業員マスタから外れた人（1002 を消す）でも、DB に予約があれば変更・取消は今のまま通す
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")
    seeded.query(Worker).filter(Worker.code == "1002").delete()
    seeded.commit()
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04", "okazu", code="1002", name="")])
    assert body["result"][0]["success"] is True
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-04", "", code="1002", name="")])
    assert body["result"][0]["success"] is True
    assert rows(seeded) == []


def test_apply_patch_empty(seeded, settings):
    assert call(seeded, settings, "api_applyPatch", [])[1] == {"ok": True, "result": []}
    assert call(seeded, settings, "api_applyPatch", None)[1] == {"ok": True, "result": []}


def test_numeric_worker_code_is_text(seeded, settings, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")
    status, body = call(seeded, settings, "api_applyPatch", [ch("2026-12-09", code=1001)])
    assert body["result"][0]["success"] is True and body["result"][0]["workerCode"] == 1001
    seeded.expire_all()
    assert seeded.get(Reservation, ("1001", date(2026, 12, 9))) is not None


# ===== 一覧 =====


def test_list_in_range(seeded, settings):
    seeded.add(Reservation(worker_code=" 1003 ", date=date(2026, 11, 30), order_state="bento", seq=1))
    seeded.commit()
    assert [r["date"] for r in reservations.list_in_range(seeded, "0000-00-00", "9999-99-99")] == [
        "2026-11-30", "2026-12-04"]  # seq の順
    assert reservations.list_in_range(seeded, "2026-11-30", "2026-11-30")[0]["workerCode"] == "1003"
    assert reservations.list_in_range(seeded, "2026-12-01", "2026-12-03") == []
    assert reservations.list_in_range(seeded, None, "2026-12-31") == []
    status, body = call(seeded, settings, "api_getReservationsInRange", "2026-12-04", "2026-12-04")
    assert [r["workerCode"] for r in body["result"]] == ["1002"]


def test_workers_helpers(seeded):
    ws = reservations.workers_in_order(seeded)
    assert [w["dept"] for w in ws] == ["製造部", "総務部", "営業部"]
    assert [w["dept"] for w in reservations.unique_workers_by_code(ws)] == ["製造部", "総務部"]
    assert set(ws[0]) == {"code", "name", "dept", "location", "staffType"}


# ===== api_bootstrap =====


def test_bootstrap_keys_and_values(seeded, settings, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 10:00:00")
    status, body = call(seeded, settings, "api_bootstrap")
    assert status == 200
    res = body["result"]
    assert list(res) == ["workers", "calendar", "reservations", "notice", "warning", "rules", "menus", "menuPeriods",
                         "tokus", "isAdmin", "adminUrl", "currentUser", "today"]
    assert res["notice"] == DEFAULT_NOTICE and res["warning"] == DEFAULT_WARNING
    assert res["rules"] == {"deadlineHour": 8, "satDeadlineHour": 15, "earlyDeadlineHour": 8,
                            "reservationWindowDays": 14, "monthStartDay": 16}
    assert [m["key"] for m in res["menus"]] == ["bento", "okazu", "men", "don", "toku"]
    assert res["menuPeriods"] == [{"id": "P1", "menu": "men", "name": "冬の麺", "from": "2026-12-01",
                                   "to": "2026-12-31", "flyerId": ""}]
    assert res["tokus"] == [{"id": "T1", "date": "2026-12-10", "name": "うなぎ", "price": 1200, "flyerId": ""}]
    assert res["isAdmin"] is False
    assert res["adminUrl"] == "https://bento.lineworks-local.net/?page=admin"
    assert res["currentUser"] == {"email": ME, "name": ""} and res["today"] == "2026-12-03"
    assert len(res["workers"]) == 3 and res["calendar"][0] == {"date": "2026-12-07", "type": "祝日", "weekday": "",
                                                                "note": ""}
    assert [r["date"] for r in res["reservations"]] == ["2026-12-04"]
    # admin_users が空だったので初期の 2 人が入る（SheetService.initSheets → ensureAdminSheet）
    assert [a.email for a in seeded.execute(select(AdminUser).order_by(AdminUser.seq)).scalars()] == [
        "imaizumi@lineworks-local.info", "admin-01@lineworks-local.info"]
    assert call(seeded, settings, "api_bootstrap", email="admin-01@lineworks-local.info")[1]["result"]["isAdmin"]


def test_bootstrap_range_is_45_days_and_month_start(seeded, settings, monkeypatch):
    seeded.add_all([
        Reservation(worker_code="1001", date=date(2026, 10, 19), order_state="bento", seq=10),
        Reservation(worker_code="1001", date=date(2026, 10, 18), order_state="bento", seq=11),
        Reservation(worker_code="1001", date=date(2027, 1, 17), order_state="bento", seq=12),
        Reservation(worker_code="1001", date=date(2027, 1, 18), order_state="bento", seq=13),
        MenuPeriod(id="P0", menu="don", start_date=date(2026, 11, 1), end_date=date(2026, 11, 30), active="ON", seq=0),
    ])
    seeded.commit()
    freeze_jst(monkeypatch, "2026-12-03 10:00:00")
    res = call(seeded, settings, "api_bootstrap")[1]["result"]
    assert [r["date"] for r in res["reservations"]] == ["2026-12-04", "2026-10-19", "2027-01-17"]
    assert [p["id"] for p in res["menuPeriods"]] == ["P1"]  # 今月 1 日より前に終わった期間は出さない


def test_notices_later_row_wins_expiry_and_flag(seeded, settings, monkeypatch):
    seeded.add_all([
        Notice(seq=1, type="notice", content="古いお知らせ", active="ON"),
        Notice(seq=2, type="notice", content=" 新しいお知らせ ", active=" on "),
        Notice(seq=3, type="notice", content="止めたお知らせ", active="OFF"),
        Notice(seq=4, type="warning", content="期限切れ", expires=date(2026, 12, 2), active="ON"),
        Notice(seq=5, type="warning", content="今日まで", expires=date(2026, 12, 3), active="ON"),
    ])
    seeded.commit()
    freeze_jst(monkeypatch, "2026-12-03 10:00:00")
    res = call(seeded, settings, "api_bootstrap")[1]["result"]
    assert res["notice"] == "新しいお知らせ" and res["warning"] == "今日まで"
    freeze_jst(monkeypatch, "2026-12-04 10:00:00")
    assert call(seeded, settings, "api_bootstrap")[1]["result"]["warning"] == DEFAULT_WARNING

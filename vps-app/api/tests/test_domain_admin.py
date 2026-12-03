"""domain/admin.py（AdminApi.gs の移植）: 権限・外れる予約の確認（needConfirm）・特弁・締切後の修正・チラシ。

呼び出しは rpc.dispatch を通す（管理者の確かめ・業務エラーの 400・ロールバックまで）。2026-12-03 は木曜。
"""
import json
import re
import sys
import types
from datetime import date

import pytest
from sqlalchemy import select

from app import rpc
from app.auth import user_from_email
from app.constants import ERR_NOT_ADMIN
from app.models import AdminLog, AdminUser, CalendarDay, MenuPeriod, OperationLog, Reservation, Tokuben, Worker

from conftest import freeze_jst

ADMIN = "soumu@lineworks-local.info"
USER = "tanaka@lineworks-local.info"


@pytest.fixture(autouse=True)
def handlers():
    rpc.reset_registry()
    assert len(rpc.load_domain_handlers()) == 12
    yield


def call(db, settings, fn, *args, email=ADMIN):
    resp = rpc.dispatch(fn, list(json.loads(json.dumps(args))), db=db, user=user_from_email(email), settings=settings)
    return resp.status_code, json.loads(resp.body)


@pytest.fixture
def seeded(db, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 10:00:00")
    db.add_all([
        AdminUser(email="Soumu@lineworks-local.info", name="総務", active="ON"),
        Worker(seq=1, code="1001", name="山田 太郎", dept="製造部", location="新工場", staff_type="工場"),
        Worker(seq=2, code="1002", name="佐藤 花子", dept="総務部", location="本社工場", staff_type="事務所"),
        Worker(seq=3, code="1001", name="山田 太郎（営業）", dept="営業部", location="本社工場", staff_type="事務所"),
        CalendarDay(date=date(2026, 12, 7), type="祝日"),
        MenuPeriod(id="P1", menu="men", name="冬の麺", start_date=date(2026, 12, 1), end_date=date(2026, 12, 31),
                   active="ON", seq=1),
        Tokuben(id="T1", date=date(2026, 12, 10), name="うなぎ", price=1200, active="ON", seq=1),
        Reservation(worker_code="1001", worker_name="", date=date(2026, 12, 4), order_state="men", location="新工場",
                    seq=1),
        Reservation(worker_code="1002", worker_name="佐藤 花子", date=date(2026, 12, 20), order_state="men",
                    location="", seq=2),
        Reservation(worker_code="1002", worker_name="佐藤 花子", date=date(2026, 12, 10), order_state="toku",
                    location="本社工場", seq=3),
        Reservation(worker_code="1002", worker_name="佐藤 花子", date=date(2026, 12, 1), order_state="men",
                    location="本社工場", seq=4),  # 過去の予約は数えない
    ])
    db.commit()
    return db


def period(db, pid="P1"):
    db.expire_all()
    return db.get(MenuPeriod, pid)


def res_state(db, code, ymd):
    db.expire_all()
    r = db.get(Reservation, (code, date.fromisoformat(ymd)))
    return r.order_state if r else None


def logs(db):
    return [x.text for x in db.execute(select(AdminLog).order_by(AdminLog.seq)).scalars()]


def ops(db):
    return [(x.action, x.worker_code, x.date.isoformat(), x.order_state, x.location)
            for x in db.execute(select(OperationLog).order_by(OperationLog.seq)).scalars()]


SHRINK = {"id": "P1", "menu": "men", "name": "冬の麺", "from": "2026-12-01", "to": "2026-12-15", "active": True,
          "flyerId": "", "flyerName": ""}
SHRINK_LOG = "期間を編集：麺「冬の麺」 2026-12-01〜2026-12-15"


# ===== 権限 =====


@pytest.mark.parametrize("fn, args", [
    ("api_admin_bootstrap", []), ("api_admin_uploadFlyer", [{}]), ("api_admin_savePeriod", [SHRINK]),
    ("api_admin_setPeriodActive", ["P1", False]), ("api_admin_deletePeriod", ["P1"]),
    ("api_admin_saveToku", [{"date": "2026-12-11", "name": "x"}]), ("api_admin_deleteToku", ["T1"]),
    ("api_admin_getReservation", ["1001", "2026-12-04"]),
    ("api_admin_fixReservation", [{"workerCode": "1001", "date": "2026-12-04", "orderState": "", "reason": "x"}]),
])
def test_non_admin_is_refused(seeded, settings, fn, args):
    assert call(seeded, settings, fn, *args, email=USER) == (400, {"ok": False, "error": ERR_NOT_ADMIN})
    assert period(seeded).end_date == date(2026, 12, 31) and logs(seeded) == []


def test_bootstrap_admin_from_settings_is_admin(seeded, settings):
    status, body = call(seeded, settings, "api_admin_bootstrap", email="owner@lineworks-local.info")
    assert status == 200 and body["result"]["me"] == "owner@lineworks-local.info"


# ===== 設定画面のデータ =====


def test_admin_bootstrap_shape(seeded, settings):
    seeded.add(AdminLog(at=None, user_email="a", text="古い"))
    seeded.commit()
    status, body = call(seeded, settings, "api_admin_bootstrap")
    res = body["result"]
    assert list(res) == ["me", "today", "nowIso", "menus", "periods", "tokus", "workers", "calendar", "log"]
    assert res["me"] == ADMIN and res["today"] == "2026-12-03" and res["nowIso"] == "2026-12-03T01:00:00.000Z"
    assert res["periods"] == [{"id": "P1", "menu": "men", "name": "冬の麺", "from": "2026-12-01", "to": "2026-12-31",
                               "active": True, "flyerId": "", "flyerName": "", "count": 3}]
    assert res["tokus"] == [{"id": "T1", "date": "2026-12-10", "name": "うなぎ", "price": 1200, "active": True,
                             "flyerId": "", "flyerName": "", "count": 1}]
    assert res["workers"][0] == {"code": "1001", "name": "山田 太郎", "dept": "製造部", "location": "新工場"}
    assert res["calendar"] == [{"date": "2026-12-07", "type": "祝日", "weekday": "", "note": ""}]
    assert res["log"] == [{"at": "", "who": "a", "text": "古い"}]


# ===== 外れる予約の確認 =====


def test_save_period_needs_confirm_then_bento(seeded, settings):
    status, body = call(seeded, settings, "api_admin_savePeriod", SHRINK)
    assert status == 200
    assert body["result"] == {
        "ok": False, "needConfirm": True, "changed": False,
        # 名前が空の予約は作業員マスタの名前（getWorkersMap = 同じコードの最後の行）
        "affected": [{"key": "1002_2026-12-20", "date": "2026-12-20", "name": "佐藤 花子", "menu": "men",
                      "ordered": False}],
    }
    assert period(seeded).end_date == date(2026, 12, 31)  # 巻き戻した
    assert logs(seeded) == [] and ops(seeded) == []

    status, body = call(seeded, settings, "api_admin_savePeriod", SHRINK, {"how": "bento", "keys": ["1002_2026-12-20"]})
    assert status == 200 and body["result"]["ok"] is True and "data" in body["result"]
    assert period(seeded).end_date == date(2026, 12, 15) and period(seeded).updated_by == ADMIN
    assert res_state(seeded, "1002", "2026-12-20") == "bento"
    assert ops(seeded) == [("admin_period_bento", "1002", "2026-12-20", "bento", "")]
    assert logs(seeded) == [SHRINK_LOG + "（外れた予約1件を弁当に切替）"]


def test_keys_changed_while_confirming(seeded, settings):
    status, body = call(seeded, settings, "api_admin_savePeriod", SHRINK, {"how": "cancel", "keys": []})
    assert body["result"]["needConfirm"] is True and body["result"]["changed"] is True
    assert period(seeded).end_date == date(2026, 12, 31)
    status, body = call(seeded, settings, "api_admin_savePeriod", SHRINK, {"how": "cancel", "keys": ["1002_2026-12-20"]})
    assert body["result"]["ok"] is True
    assert res_state(seeded, "1002", "2026-12-20") is None  # 取消 = 行の削除
    assert logs(seeded) == [SHRINK_LOG + "（外れた予約1件を取消）"]


def test_keep_and_string_impact(seeded, settings):
    status, body = call(seeded, settings, "api_admin_savePeriod", SHRINK, "keep")
    assert body["result"]["ok"] is True
    assert res_state(seeded, "1002", "2026-12-20") == "men" and ops(seeded) == []
    assert logs(seeded) == [SHRINK_LOG + "（外れた予約1件を残す）"]


def test_bad_impact(seeded, settings):
    assert call(seeded, settings, "api_admin_savePeriod", SHRINK, {"how": "drop", "keys": []}) == (
        400, {"ok": False, "error": "外れる予約の扱いが正しくありません。"})


def test_ordered_flag_after_deadline(seeded, settings, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 08:00:00")  # 12-04 の麺の締切ちょうど
    status, body = call(seeded, settings, "api_admin_setPeriodActive", "P1", False)
    affected = {a["key"]: a for a in body["result"]["affected"]}
    assert affected["1001_2026-12-04"]["ordered"] is True and affected["1002_2026-12-20"]["ordered"] is False
    assert affected["1001_2026-12-04"]["name"] == "山田 太郎（営業）"
    assert period(seeded).active == "ON"


def test_save_period_new_and_no_affected(seeded, settings):
    p = {"menu": "don", "name": "", "from": "2026/12/1", "to": "2026-12-05", "active": False}
    status, body = call(seeded, settings, "api_admin_savePeriod", p)
    assert status == 200 and body["result"]["ok"] is True
    seeded.expire_all()
    new = seeded.execute(select(MenuPeriod).where(MenuPeriod.menu == "don")).scalar_one()
    assert re.fullmatch(r"P20261203100000\d{1,3}", new.id)
    assert (new.start_date, new.active, new.seq) == (date(2026, 12, 1), "OFF", 2)
    assert logs(seeded) == ["期間を追加：丼 2026-12-01〜2026-12-05（停止中）"]


@pytest.mark.parametrize("p, message", [
    (None, "メニューを選んでください。"),
    ({"menu": "bento"}, "メニューを選んでください。"),
    ({"menu": "men", "from": "", "to": "2026-12-05"}, "開始日と終了日を入れてください。"),
    ({"menu": "men", "from": "2026-12-06", "to": "2026-12-05"}, "終了日が開始日より前になっています。"),
    ({"menu": "men", "from": "2026-02-30", "to": "2026-03-05"}, "開始日と終了日を入れてください。"),
    ({"id": "P9", "menu": "men", "from": "2026-12-01", "to": "2026-12-05"},
     "この期間は、ほかの人が削除したようです。画面を開き直してください。"),
])
def test_save_period_errors(seeded, settings, p, message):
    assert call(seeded, settings, "api_admin_savePeriod", p) == (400, {"ok": False, "error": message})
    assert seeded.execute(select(MenuPeriod)).scalars().all().__len__() == 1


def test_set_active_and_delete_period(seeded, settings):
    assert call(seeded, settings, "api_admin_setPeriodActive", "P9", True) == (
        400, {"ok": False, "error": "期間が見つかりません。"})
    status, body = call(seeded, settings, "api_admin_setPeriodActive", "P1", False, "keep")
    assert body["result"]["ok"] is True and period(seeded).active == "OFF"
    status, body = call(seeded, settings, "api_admin_setPeriodActive", "P1", True)
    assert body["result"]["ok"] is True and period(seeded).active == "ON"
    status, body = call(seeded, settings, "api_admin_deletePeriod", "P1", "cancel")
    assert body["result"]["ok"] is True and period(seeded) is None
    assert res_state(seeded, "1001", "2026-12-04") is None and res_state(seeded, "1002", "2026-12-01") == "men"
    assert logs(seeded) == ["期間を一時停止：P1（外れた予約2件を残す）", "期間を有効化：P1",
                            "期間を削除：P1（外れた予約2件を取消）"]
    # 無い ID の削除はそのまま通る（GAS と同じ）
    assert call(seeded, settings, "api_admin_deletePeriod", "P1")[1]["result"]["ok"] is True


# ===== 特弁 =====


def test_save_toku_rules(seeded, settings):
    def err(t):
        return call(seeded, settings, "api_admin_saveToku", t)[1]["error"]

    assert err(None) == "入力が空です。"
    assert err({"date": "12/11", "name": "x"}) == "日付を入れてください。"
    assert err({"date": "2026-12-11", "name": "  "}) == "名前を入れてください。"
    assert err({"date": "2026-12-07", "name": "x"}) == "2026-12-07 は休日です。営業日を選んでください。"
    assert err({"date": "2026-12-06", "name": "x"}) == "2026-12-06 は休日です。営業日を選んでください。"
    assert err({"date": "2026-12-10", "name": "x"}) == "2026-12-10 にはすでに特弁「うなぎ」があります。1日に1つまでです。"
    assert err({"id": "T9", "date": "2026-12-11", "name": "x"}) == "この特弁は、ほかの人が削除したようです。画面を開き直してください。"

    status, body = call(seeded, settings, "api_admin_saveToku", {"date": "2026-12-11", "name": " カツ ", "price": "2.5"})
    assert body["result"]["ok"] is True
    seeded.expire_all()
    new = seeded.execute(select(Tokuben).where(Tokuben.name == "カツ")).scalar_one()
    assert re.fullmatch(r"T20261203100000\d{1,3}", new.id) and int(new.price) == 3 and new.active == "ON"
    assert logs(seeded)[-1] == "特弁を追加：2026-12-11  カツ  ¥3"
    # 自分自身は重なりに数えない。価格は負なら 0
    status, body = call(seeded, settings, "api_admin_saveToku", {"id": "T1", "date": "2026-12-10", "name": "うな重",
                                                                 "price": -5})
    assert body["result"]["ok"] is True
    seeded.expire_all()
    assert int(seeded.get(Tokuben, "T1").price) == 0 and logs(seeded)[-1] == "特弁を編集：2026-12-10 うな重 ¥0"


def test_move_toku_needs_confirm_and_delete(seeded, settings):
    status, body = call(seeded, settings, "api_admin_saveToku", {"id": "T1", "date": "2026-12-11", "name": "うなぎ",
                                                                 "price": 1200})
    assert [a["key"] for a in body["result"]["affected"]] == ["1002_2026-12-10"]
    seeded.expire_all()
    assert seeded.get(Tokuben, "T1").date == date(2026, 12, 10)
    status, body = call(seeded, settings, "api_admin_deleteToku", "T1", {"how": "bento", "keys": ["1002_2026-12-10"]})
    assert body["result"]["ok"] is True
    assert res_state(seeded, "1002", "2026-12-10") == "bento"
    assert logs(seeded) == ["特弁を削除：T1（外れた予約1件を弁当に切替）"]


# ===== 締切後の修正 =====


def test_get_reservation(seeded, settings, monkeypatch):
    assert call(seeded, settings, "api_admin_getReservation", "1001", "2026-12-04")[1]["result"] == {
        "orderState": "men", "location": "新工場", "ordered": True}
    assert call(seeded, settings, "api_admin_getReservation", "1001", "2026-12-05")[1]["result"] == {
        "orderState": "", "location": "", "ordered": False}
    freeze_jst(monkeypatch, "2026-12-03 07:59:59")
    assert call(seeded, settings, "api_admin_getReservation", 1001, "2026-12-04")[1]["result"]["ordered"] is False


def test_fix_reservation(seeded, settings):
    def err(fix):
        return call(seeded, settings, "api_admin_fixReservation", fix)[1]["error"]

    assert err({"workerCode": "1001", "date": "2026-12-04", "reason": " "}) == "理由を入れてください（履歴に残ります）。"
    assert err({"workerCode": "9999", "date": "2026-12-04", "reason": "x"}) == "作業員が見つかりません。"
    assert err({"workerCode": "1001", "date": "2026-12-06", "orderState": "bento", "reason": "x"}) == "休日は注文できません"
    assert err({"workerCode": "1001", "date": "2026-12-04", "orderState": "men", "reason": "x"}) == "いまの予約と同じです。"

    status, body = call(seeded, settings, "api_admin_fixReservation",
                        {"workerCode": "1001", "date": "2026-12-04", "orderState": "", "reason": " 体調不良 "})
    res = body["result"]
    assert status == 200 and res["ok"] is True and res["ordered"] is True and res["fromLabel"] == "麺"
    assert list(res["data"]) == ["me", "today", "nowIso", "menus", "periods", "tokus", "workers", "calendar", "log"]
    assert res_state(seeded, "1001", "2026-12-04") is None
    assert ops(seeded) == [("admin_fix", "1001", "2026-12-04", "", "新工場")]
    assert logs(seeded) == ["締切後の修正：2026-12-04 山田 太郎 麺 → なし（取消）（理由：体調不良）"]

    # 新しい予約は作業員マスタ（最初の行）の名前・拠点で入る（締切は見ない）
    status, body = call(seeded, settings, "api_admin_fixReservation",
                        {"workerCode": "1001", "date": "2026-12-03", "orderState": "bento", "reason": "電話"})
    assert body["result"]["ordered"] is False and body["result"]["fromLabel"] == ""
    seeded.expire_all()
    r = seeded.get(Reservation, ("1001", date(2026, 12, 3)))
    assert (r.worker_name, r.location, r.dept, r.order_state) == ("山田 太郎", "新工場", "製造部", "bento")
    assert logs(seeded)[-1] == "締切後の修正：2026-12-03 山田 太郎 なし（取消） → 弁当（理由：電話）"


# ===== チラシ =====


def test_upload_flyer_calls_service_and_logs(seeded, settings, monkeypatch):
    seen = {}

    def upload_flyer(db, f, actor):
        seen["args"] = (f, actor)
        return {"fileId": "file-1", "fileName": f["name"], "shared": False}

    monkeypatch.setitem(sys.modules, "app.services.flyer", types.SimpleNamespace(upload_flyer=upload_flyer))
    status, body = call(seeded, settings, "api_admin_uploadFlyer", {"name": "a.pdf", "mimeType": "application/pdf",
                                                                    "base64": "AA=="})
    assert body == {"ok": True, "result": {"fileId": "file-1", "fileName": "a.pdf", "shared": False}}
    assert seen["args"][1] == ADMIN
    assert logs(seeded) == ["チラシを保存：a.pdf（社内共有の設定に失敗。ドライブで共有設定をご確認ください）"]


def test_upload_flyer_business_error_passes_through(seeded, settings, monkeypatch):
    def upload_flyer(db, f, actor):
        raise rpc.RpcError("PDF か画像のファイルを選んでください。")

    monkeypatch.setitem(sys.modules, "app.services.flyer", types.SimpleNamespace(upload_flyer=upload_flyer))
    assert call(seeded, settings, "api_admin_uploadFlyer", {"name": "a.txt", "mimeType": "text/plain"}) == (
        400, {"ok": False, "error": "PDF か画像のファイルを選んでください。"})
    assert logs(seeded) == []

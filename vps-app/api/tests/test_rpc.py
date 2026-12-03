"""RPC の契約（実装仕様 2-2）: 閉じたリスト 12 関数・応答の形・管理者・冪等キー・Origin。"""
import pytest
from sqlalchemy import func, select

from app import rpc
from app.domain import register as domain_register
from app.models import AppConfig, IdempotencyKey

from conftest import ORIGIN

ME = "tanaka@lineworks-local.info"
ADMIN = "soumu@lineworks-local.info"


@pytest.fixture
def logged_in(client, login_as):
    login_as(ME)
    return client


@pytest.fixture
def as_admin(client, login_as, make_admin):
    make_admin(ADMIN.upper(), active=" on ")  # メールの大文字・フラグの空白と小文字は GAS と同じく許す
    login_as(ADMIN)
    return client


def count(db, model):
    return db.execute(select(func.count()).select_from(model)).scalar()


def test_exactly_12_gas_functions_are_public():
    assert len(rpc.RPC_FUNCTIONS) == 12 == len(set(rpc.RPC_FUNCTIONS))
    assert set(rpc.RPC_FUNCTIONS) == set(domain_register.HANDLERS)
    assert rpc.READ_ONLY_FUNCTIONS | rpc.WRITE_FUNCTIONS == set(rpc.RPC_FUNCTIONS)
    assert not rpc.READ_ONLY_FUNCTIONS & rpc.WRITE_FUNCTIONS
    assert rpc.READ_ONLY_FUNCTIONS == {"api_bootstrap", "api_getReservationsInRange", "api_admin_bootstrap",
                                       "api_admin_getReservation"}
    # トリガー用・手で動かす関数は公開しない（計画書 4-3 の 2）
    for name in ("syncAll", "dailyReportJob", "saturdayDeadlineMailJob", "updateAdminSheetsForToday", "setupTriggers",
                 "firstTimeSetup", "previewDailyMail", "debugMailSetup", "sendSampleDailyMail", "include", "doGet",
                 "logOperation_", "exportAll"):
        assert name not in rpc.RPC_FUNCTIONS
        with pytest.raises(ValueError):
            rpc.register(name, lambda ctx: None)


def test_register_all_skips_missing_modules():
    seen = []
    done = domain_register.register_all(lambda name, h: seen.append(name))
    assert done == seen  # 担当 W のモジュールがまだ無ければ空（501 のまま）


def test_unknown_function_is_404(logged_in):
    assert logged_in.post("/api/rpc/syncAll", json=[]).status_code == 404
    assert logged_in.post("/api/rpc/__init__", json=[]).status_code == 404


def test_unregistered_function_is_501(logged_in):
    resp = logged_in.post("/api/rpc/api_applyPatch", json=[[]])
    assert resp.status_code == 501
    assert resp.json()["ok"] is False


def test_success_shape_and_context(logged_in):
    seen = {}

    def bootstrap(ctx):
        seen["user"], seen["fn"], seen["admin"] = ctx.user, ctx.fn, ctx.is_admin
        return {"today": "2026-12-03", "n": 1}

    rpc.register("api_bootstrap", bootstrap)
    resp = logged_in.post("/api/rpc/api_bootstrap", json=[])
    assert resp.status_code == 200
    assert resp.json() == {"ok": True, "result": {"today": "2026-12-03", "n": 1}}
    assert resp.headers["cache-control"] == "no-store"
    assert seen["user"].email == ME and seen["fn"] == "api_bootstrap" and seen["admin"] is False


def test_dates_and_decimals_become_gas_strings_and_numbers(logged_in):
    from datetime import date, datetime, timezone
    from decimal import Decimal

    rpc.register("api_getReservationsInRange", lambda ctx, a, b: {
        "d": date(2026, 12, 3), "t": datetime(2026, 12, 2, 23, 0, tzinfo=timezone.utc), "p": Decimal("450"),
        "q": Decimal("1.5")})
    body = logged_in.post("/api/rpc/api_getReservationsInRange", json=["a", "b"]).json()
    assert body["result"] == {"d": "2026-12-03", "t": "2026-12-03 08:00:00", "p": 450, "q": 1.5}


def test_business_error_is_400_and_rolls_back(logged_in, db):
    def apply_patch(ctx, changes):
        ctx.db.add(AppConfig(key="k", value="x"))
        ctx.db.flush()
        raise rpc.RpcError("他のユーザーが更新中です。数秒後に再試行してください。")

    rpc.register("api_applyPatch", apply_patch)
    resp = logged_in.post("/api/rpc/api_applyPatch", json=[[{"a": 1}]])
    assert resp.status_code == 400
    assert resp.json() == {"ok": False, "error": "他のユーザーが更新中です。数秒後に再試行してください。"}
    assert count(db, AppConfig) == 0


def test_unexpected_error_is_500_without_details(logged_in):
    def boom(ctx):
        raise KeyError("secret detail")

    rpc.register("api_bootstrap", boom)
    resp = logged_in.post("/api/rpc/api_bootstrap", json=[])
    assert resp.status_code == 500
    assert "secret" not in resp.text


def test_optional_args_and_wrong_arity(as_admin):
    rpc.register("api_admin_savePeriod", lambda ctx, p, impact=None: [p, impact])
    assert as_admin.post("/api/rpc/api_admin_savePeriod", json=[{"menu": "men"}]).json()["result"] == [{"menu": "men"}, None]
    assert as_admin.post("/api/rpc/api_admin_savePeriod", json=[{}, "keep"]).json()["result"] == [{}, "keep"]
    assert as_admin.post("/api/rpc/api_admin_savePeriod", json=[]).status_code == 400
    assert as_admin.post("/api/rpc/api_admin_savePeriod", json=[{}, None, "extra"]).status_code == 400


# ===== 管理者（api_admin_*） =====


def test_admin_functions_refuse_non_admin_with_gas_message(logged_in, db):
    called = []
    rpc.register("api_admin_bootstrap", lambda ctx: called.append(1) or "x")
    resp = logged_in.post("/api/rpc/api_admin_bootstrap", json=[])
    assert resp.status_code == 400
    assert resp.json() == {"ok": False, "error": "総務設定を使う権限がありません。"}
    assert called == []
    # 未実装（501）より先に権限を見る（GAS の assertAdmin は最初の行）
    assert logged_in.post("/api/rpc/api_admin_deleteToku", json=["T1"]).json()["error"] == "総務設定を使う権限がありません。"


def test_admin_functions_allow_active_admin_users(as_admin):
    rpc.register("api_admin_bootstrap", lambda ctx: {"me": ctx.user.email, "admin": ctx.is_admin})
    assert as_admin.post("/api/rpc/api_admin_bootstrap", json=[]).json()["result"] == {"me": ADMIN, "admin": True}


def test_inactive_admin_row_is_not_admin(client, login_as, make_admin):
    make_admin(ME, active="OFF")
    login_as(ME)
    rpc.register("api_admin_bootstrap", lambda ctx: "x")
    assert client.post("/api/rpc/api_admin_bootstrap", json=[]).status_code == 400


def test_bootstrap_admin_is_admin_even_with_empty_list(client, login_as):
    login_as("owner@lineworks-local.info")
    rpc.register("api_admin_bootstrap", lambda ctx: "ok")
    assert client.post("/api/rpc/api_admin_bootstrap", json=[]).json()["result"] == "ok"


def test_empty_admin_list_does_not_make_everyone_admin(logged_in, db):
    from app.auth import is_admin

    assert is_admin(db, ME) is False
    assert is_admin(db, "") is False


# ===== 本文・入口の確認 =====


@pytest.mark.parametrize("body", [b"{}", b"\"x\"", b"not json", b"123"])
def test_body_must_be_json_array(logged_in, body):
    rpc.register("api_bootstrap", lambda ctx, *a: None)
    resp = logged_in.post("/api/rpc/api_bootstrap", content=body, headers={"content-type": "application/json"})
    assert resp.status_code == 400


def test_empty_body_means_no_args(logged_in):
    rpc.register("api_bootstrap", lambda ctx: "ok")
    resp = logged_in.post("/api/rpc/api_bootstrap", content=b"", headers={"content-type": "application/json"})
    assert resp.json() == {"ok": True, "result": "ok"}


def test_content_type_must_be_json(logged_in):
    rpc.register("api_bootstrap", lambda ctx: "ok")
    assert logged_in.post("/api/rpc/api_bootstrap").status_code == 415
    assert logged_in.post("/api/rpc/api_bootstrap", content=b"[]",
                          headers={"content-type": "text/plain"}).status_code == 415
    ok = logged_in.post("/api/rpc/api_bootstrap", content=b"[]",
                        headers={"content-type": "application/json; charset=utf-8"})
    assert ok.status_code == 200


def test_missing_origin_requires_same_origin_fetch(logged_in):
    rpc.register("api_bootstrap", lambda ctx: "ok")
    for site in ("cross-site", "same-site", "none"):
        assert logged_in.post("/api/rpc/api_bootstrap", json=[], headers={"sec-fetch-site": site}).status_code == 403
    del logged_in.headers["sec-fetch-site"]
    assert logged_in.post("/api/rpc/api_bootstrap", json=[]).status_code == 403
    assert logged_in.post("/api/rpc/api_bootstrap", json=[], headers={"origin": ORIGIN}).status_code == 200


def test_cross_origin_is_rejected(logged_in):
    rpc.register("api_bootstrap", lambda ctx: "ok")
    for origin in ("https://evil.example.com", "https://script.google.com", "null"):
        assert logged_in.post("/api/rpc/api_bootstrap", json=[], headers={"origin": origin}).status_code == 403
    assert logged_in.post("/api/rpc/api_bootstrap", json=[], headers={"origin": ORIGIN + "/"}).status_code == 200


# ===== 冪等キー =====


def test_idempotency_key_replays_first_result(as_admin, db):
    calls = []

    def save_toku(ctx, t, impact=None):
        calls.append(t)
        ctx.db.add(AppConfig(key=f"k{len(calls)}", value="v"))
        return {"ok": True, "id": f"T{len(calls)}"}

    rpc.register("api_admin_saveToku", save_toku)
    h = {"X-Idempotency-Key": "abcdefgh-1234"}
    first = as_admin.post("/api/rpc/api_admin_saveToku", json=[{"a": 1}], headers=h)
    second = as_admin.post("/api/rpc/api_admin_saveToku", json=[{"a": 1}], headers=h)
    assert first.status_code == second.status_code == 200
    assert first.json() == second.json() == {"ok": True, "result": {"ok": True, "id": "T1"}}
    assert len(calls) == 1 and count(db, AppConfig) == 1
    third = as_admin.post("/api/rpc/api_admin_saveToku", json=[{"a": 1}], headers={"X-Idempotency-Key": "abcdefgh-5678"})
    assert third.json()["result"]["id"] == "T2"
    rpc.register("api_admin_deleteToku", lambda ctx, tid, impact=None: "deleted")
    assert as_admin.post("/api/rpc/api_admin_deleteToku", json=["T1"], headers=h).status_code == 400  # 別の操作のキー


def test_in_progress_key_is_409(as_admin, db):
    from app.timeutil import now_utc

    rpc.register("api_admin_deletePeriod", lambda ctx, pid, impact=None: "x")
    db.add(IdempotencyKey(user_email=ADMIN, key="busy-key-0001", fn="api_admin_deletePeriod", created_at=now_utc()))
    db.commit()
    resp = as_admin.post("/api/rpc/api_admin_deletePeriod", json=["P1"], headers={"X-Idempotency-Key": "busy-key-0001"})
    assert resp.status_code == 409


def test_read_only_functions_ignore_key(as_admin, db):
    rpc.register("api_admin_bootstrap", lambda ctx: {"n": 1})
    as_admin.post("/api/rpc/api_admin_bootstrap", json=[], headers={"X-Idempotency-Key": "read-key-0001"})
    assert count(db, IdempotencyKey) == 0


def test_apply_patch_works_without_key(logged_in, db):
    rpc.register("api_applyPatch", lambda ctx, changes: [{"success": True}])
    assert logged_in.post("/api/rpc/api_applyPatch", json=[[{}]]).json() == {"ok": True, "result": [{"success": True}]}
    assert count(db, IdempotencyKey) == 0


def test_failed_call_does_not_store_key(as_admin, db):
    state = {"n": 0}

    def set_active(ctx, pid, active, impact=None):
        state["n"] += 1
        if state["n"] == 1:
            raise rpc.RpcError("期間が見つかりません。")
        return "ok"

    rpc.register("api_admin_setPeriodActive", set_active)
    h = {"X-Idempotency-Key": "retry-key-0001"}
    assert as_admin.post("/api/rpc/api_admin_setPeriodActive", json=["P", True], headers=h).status_code == 400
    assert as_admin.post("/api/rpc/api_admin_setPeriodActive", json=["P", True], headers=h).json() == {"ok": True, "result": "ok"}
    assert count(db, IdempotencyKey) == 1


def test_bad_idempotency_key_is_400(as_admin):
    rpc.register("api_admin_fixReservation", lambda ctx, p: "x")
    assert as_admin.post("/api/rpc/api_admin_fixReservation", json=[{}], headers={"X-Idempotency-Key": "short"}).status_code == 400


def test_idempotency_is_per_user(client, login_as, make_admin):
    make_admin("a@lineworks-local.info")
    make_admin("b@lineworks-local.info")
    calls = []
    rpc.register("api_admin_fixReservation", lambda ctx, p: calls.append(ctx.user.email) or len(calls))
    h = {"X-Idempotency-Key": "shared-key-0001"}
    login_as("a@lineworks-local.info")
    assert client.post("/api/rpc/api_admin_fixReservation", json=[{}], headers=h).json()["result"] == 1
    client.cookies.clear()
    login_as("b@lineworks-local.info")
    assert client.post("/api/rpc/api_admin_fixReservation", json=[{}], headers=h).json()["result"] == 2


def test_purge_idempotency_keys(db):
    from datetime import timedelta

    from app.timeutil import now_utc

    now = now_utc()
    db.add(IdempotencyKey(user_email=ME, key="old-key-0001", fn="x", created_at=now - timedelta(hours=25)))
    db.add(IdempotencyKey(user_email=ME, key="new-key-0001", fn="x", created_at=now - timedelta(hours=1)))
    db.commit()
    assert rpc.purge_idempotency_keys(db, now) == 1
    db.commit()
    assert count(db, IdempotencyKey) == 1


def test_healthz(client):
    resp = client.get("/healthz")
    assert resp.status_code == 200 and resp.json() == {"ok": True, "env": "staging"}

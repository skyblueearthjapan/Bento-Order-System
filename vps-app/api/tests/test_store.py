"""domain/store.py: report_lock（SQLite では何もしない）・next_seq・kv。"""
import inspect

import pytest

from app.domain import store
from app.models import AdminLog, KeyValue
from app.rpc import RpcError


def test_report_lock_is_noop_on_sqlite(db):
    if store.is_postgres(db):  # PostgreSQL の結合テストでは、本物のロックが取れることを確かめる
        store.report_lock(db)
        store.report_lock(db)
        return
    store.report_lock(db)
    store.report_lock(db)  # 同じトランザクションで 2 回でもよい


def test_next_seq(db):
    assert store.next_seq(db, AdminLog) == 1
    db.add(AdminLog(seq=5, text="x"))
    db.flush()
    assert store.next_seq(db, AdminLog) == 6


def test_kv(db):
    assert store.kv_get(db, "flyerFolderId") is None
    store.kv_set(db, "flyerFolderId", "abc")
    store.kv_set(db, "flyerFolderId", "def")
    db.commit()
    assert store.kv_get(db, "flyerFolderId") == "def" and db.query(KeyValue).count() == 1
    store.kv_delete(db, "flyerFolderId")
    db.commit()
    assert store.kv_get(db, "flyerFolderId") is None


class _FakePgSession:
    """PostgreSQL のふりをするセッション（実行した SQL を控え、advisory lock で lock_timeout を起こせる）。"""

    def __init__(self, timeout: bool):
        self.timeout = timeout
        self.sql: list[str] = []

    def get_bind(self):
        class _Bind:
            class dialect:  # noqa: N801
                name = "postgresql"
        return _Bind()

    def execute(self, clause, params=None):
        sql = str(clause)
        self.sql.append(sql)
        if "pg_advisory_xact_lock" in sql and self.timeout:
            from sqlalchemy.exc import OperationalError

            class LockNotAvailable(Exception):
                sqlstate = "55P03"

            raise OperationalError(sql, params, LockNotAvailable("canceling statement due to lock timeout"))


def test_report_lock_sets_lock_timeout_and_resets_on_postgres():
    db = _FakePgSession(timeout=False)
    store.report_lock(db)
    assert db.sql == ["SET LOCAL lock_timeout = '15s'", "SELECT pg_advisory_xact_lock(:k)",
                      "SET LOCAL lock_timeout TO DEFAULT"]
    db = _FakePgSession(timeout=False)
    store.report_lock(db, timeout_seconds=30, busy_message=store.LOCK_BUSY_MAIL)
    assert db.sql[0] == "SET LOCAL lock_timeout = '30s'"


def test_report_lock_timeout_raises_gas_message_per_caller():
    with pytest.raises(RpcError) as info:
        store.report_lock(_FakePgSession(timeout=True))
    assert info.value.message == "他のユーザーが更新中です。数秒後に再試行してください。"  # Code.gs:122
    with pytest.raises(RpcError) as info:
        store.report_lock(_FakePgSession(timeout=True), busy_message=store.LOCK_BUSY_ADMIN)
    assert info.value.message == "他の人が更新中です。数秒後にもう一度お試しください。"  # AdminApi.gs:167,219
    assert store.LOCK_BUSY_BOOTSTRAP == "他のユーザーがデータを更新中です。数秒後に再試行してください。"  # Code.gs:59


def test_lock_callers_pass_their_gas_message():
    # 総務の 2 か所は AdminApi.gs の文、予約の保存は Code.gs の文、初期の 2 人は 5 秒、朝メールの集計は 30 秒
    from app.domain import admin, calendar, reservations
    from app.services import report

    assert inspect.getsource(admin).count("store.report_lock(db, busy_message=store.LOCK_BUSY_ADMIN)") == 2
    assert "busy_message=store.LOCK_BUSY_APPLY_PATCH" in inspect.getsource(reservations.api_apply_patch)
    assert "timeout_seconds=5, busy_message=store.LOCK_BUSY_BOOTSTRAP" in inspect.getsource(calendar.ensure_admin_users)
    assert "report_lock(db, timeout_seconds=30, busy_message=LOCK_BUSY_MAIL)" in inspect.getsource(
        report.send_daily_report)

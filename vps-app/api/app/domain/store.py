"""表の読み書きの小道具（担当 F の土台）。業務の判断とエラー文は calendar.py・validation.py・reservations.py・admin.py（担当 W）。

- report_lock(db): GAS の LockService.getDocumentLock の代わり。全体の advisory lock をこのトランザクションの間だけ持つ
  （PostgreSQL の pg_advisory_xact_lock。commit / rollback で外れる）。予約の保存（api_applyPatch）・総務の修正・
  朝メールの集計が同じ lock を取る（集計の直前に入った保存を取りこぼさない）。SQLite（テスト）では何もしない。
  GAS の tryLock(15000)・waitLock(30000) と同じく待つ時間に上限を付け（SET LOCAL lock_timeout）、時間切れなら
  呼ぶ側ごとの GAS と同じ文で RpcError にする（呼んだ側のトランザクションは rollback が要る）。
- next_seq(db, Model): seq（シートの行の順番）の末尾の次の番号。新しい行は末尾（GAS の appendRow と同じ）。
- kv_get / kv_set / kv_delete: GAS のスクリプトのプロパティの代わり（flyer_folder_id、sat_snapshot_<日付>）。
"""
from __future__ import annotations

from sqlalchemy import func, select, text
from sqlalchemy.exc import DBAPIError
from sqlalchemy.orm import Session

from app.models import KeyValue
from app.timeutil import now_utc

# pg_advisory_xact_lock の鍵（このアプリの DB の中で 1 つだけ。値に意味はない）
REPORT_LOCK_KEY = 960_310_001

# lock を待つ時間の上限で時間切れになったときの文（GAS の呼ぶ側ごとの文。1 字も変えない）
LOCK_BUSY_APPLY_PATCH = "他のユーザーが更新中です。数秒後に再試行してください。"  # Code.gs api_applyPatch（15 秒）
LOCK_BUSY_BOOTSTRAP = "他のユーザーがデータを更新中です。数秒後に再試行してください。"  # Code.gs api_bootstrap（5 秒）
LOCK_BUSY_ADMIN = "他の人が更新中です。数秒後にもう一度お試しください。"  # AdminApi.gs（15 秒）
# MailService.sendDailyReport の lock.waitLock(30000) が投げる GAS の文（ログにだけ出る）
LOCK_BUSY_MAIL = "Lock timeout: another process was holding the lock for too long."
LOCK_NOT_AVAILABLE = "55P03"  # PostgreSQL の lock_timeout の SQLSTATE


def is_postgres(db: Session) -> bool:
    return db.get_bind().dialect.name == "postgresql"


def report_lock(db: Session, *, timeout_seconds: int = 15, busy_message: str = LOCK_BUSY_APPLY_PATCH) -> None:
    """予約の保存と同じ全体の lock を、このトランザクションの終わりまで取る（timeout_seconds まで待つ）。

    時間切れなら RpcError(busy_message)。待つ上限はこの lock を取る間だけで、取れたら元に戻す。
    """
    if not is_postgres(db):
        return
    db.execute(text(f"SET LOCAL lock_timeout = '{int(timeout_seconds)}s'"))
    try:
        db.execute(text("SELECT pg_advisory_xact_lock(:k)"), {"k": REPORT_LOCK_KEY})
    except DBAPIError as exc:
        if getattr(exc.orig, "sqlstate", None) == LOCK_NOT_AVAILABLE:
            from app.rpc import RpcError

            raise RpcError(busy_message) from None
        raise
    db.execute(text("SET LOCAL lock_timeout TO DEFAULT"))


def next_seq(db: Session, model: type) -> int:
    """model.seq の最大 + 1（空なら 1）。report_lock の中で呼ぶ（同時に 2 つが同じ番号を取らないように）。"""
    current = db.scalar(select(func.max(model.seq)))
    return int(current or 0) + 1


def kv_get(db: Session, key: str) -> str | None:
    row = db.get(KeyValue, key)
    return None if row is None else row.value


def kv_set(db: Session, key: str, value: str) -> None:
    row = db.get(KeyValue, key)
    if row is None:
        db.add(KeyValue(key=key, value=value, updated_at=now_utc()))
    else:
        row.value = value
        row.updated_at = now_utc()
    db.flush()


def kv_delete(db: Session, key: str) -> bool:
    row = db.get(KeyValue, key)
    if row is None:
        return False
    db.delete(row)
    db.flush()
    return True

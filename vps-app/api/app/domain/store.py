"""表の読み書きの小道具（担当 F の土台）。業務の判断とエラー文は calendar.py・validation.py・reservations.py・admin.py（担当 W）。

- report_lock(db): GAS の LockService.getDocumentLock の代わり。全体の advisory lock をこのトランザクションの間だけ持つ
  （PostgreSQL の pg_advisory_xact_lock。commit / rollback で外れる）。予約の保存（api_applyPatch）・総務の修正・
  朝メールの集計が同じ lock を取る（集計の直前に入った保存を取りこぼさない）。SQLite（テスト）では何もしない。
- next_seq(db, Model): seq（シートの行の順番）の末尾の次の番号。新しい行は末尾（GAS の appendRow と同じ）。
- kv_get / kv_set / kv_delete: GAS のスクリプトのプロパティの代わり（flyer_folder_id、sat_snapshot_<日付>）。
"""
from __future__ import annotations

from sqlalchemy import func, select, text
from sqlalchemy.orm import Session

from app.models import KeyValue
from app.timeutil import now_utc

# pg_advisory_xact_lock の鍵（このアプリの DB の中で 1 つだけ。値に意味はない）
REPORT_LOCK_KEY = 960_310_001


def is_postgres(db: Session) -> bool:
    return db.get_bind().dialect.name == "postgresql"


def report_lock(db: Session) -> None:
    """予約の保存と同じ全体の lock を、このトランザクションの終わりまで取る（取れるまで待つ）。"""
    if is_postgres(db):
        db.execute(text("SELECT pg_advisory_xact_lock(:k)"), {"k": REPORT_LOCK_KEY})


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

"""domain/store.py: report_lock（SQLite では何もしない）・next_seq・kv。"""
from app.domain import store
from app.models import AdminLog, KeyValue


def test_report_lock_is_noop_on_sqlite(db):
    assert not store.is_postgres(db)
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

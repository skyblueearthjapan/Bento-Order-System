"""DB の表（実装仕様 3 章）。シートと 1 対 1 の 12 表と、土台の 6 表。

- 列名は snake_case。JSON のキー（camelCase）への変換は serialize.py と各担当。
- 文字の列は NOT NULL DEFAULT ''（GAS 版のセルの空と同じ扱い）。
- 日付は date（空は NULL）、日時は timestamptz（空は NULL。JSON・メール・書き出しは JST の 'yyyy-MM-dd HH:mm:ss'）。
- 有効フラグはシートの文字のまま text（'ON'・'on'・'OFF'・'' など）。判定は GAS と同じく trim＋大文字で 'ON' と比べる。
- seq はシートの行の順番。書き出しはこの順で行を並べる。新しい行は末尾（domain/store.next_seq）。
"""
from __future__ import annotations

import datetime as dt
from decimal import Decimal

from sqlalchemy import BigInteger, Boolean, CheckConstraint, Date, ForeignKey, Index, Integer, Numeric, String, Text
from sqlalchemy.orm import Mapped, mapped_column

from app.constants import JOB_STATES
from app.db import Base, UTCDateTime

# 自動で増える整数の主キー（PostgreSQL は BIGINT、SQLite は INTEGER でないと自動採番されない）
BigIntPK = BigInteger().with_variant(Integer, "sqlite")
# 数（価格など。空は NULL）
Num = Numeric(18, 4)


def _in(column: str, values: tuple[str, ...]) -> str:
    quoted = ", ".join("'" + v.replace("'", "''") + "'" for v in values)
    return f"{column} IN ({quoted})"


def _text(**kw):
    return mapped_column(Text, nullable=False, default="", server_default="", **kw)


def _str(length: int, **kw):
    return mapped_column(String(length), nullable=False, default="", server_default="", **kw)


def _seq_pk():
    return mapped_column(BigIntPK, primary_key=True, autoincrement=True)


def _seq():
    """主キーでない並び順（予約・期間・特弁）。domain/store.next_seq で末尾の番号を振る。"""
    return mapped_column(BigInteger, nullable=False, default=0, server_default="0")


# ===== シートと 1 対 1 の表 =====


class Reservation(Base):
    """予約（reservations・9 列）。作業員コード＋日付で 1 行。取消は行の削除（GAS と同じ）。"""

    __tablename__ = "reservations"

    worker_code: Mapped[str] = mapped_column(String(64), primary_key=True)
    date: Mapped[dt.date] = mapped_column(Date, primary_key=True)
    worker_name: Mapped[str] = _text()
    dept: Mapped[str] = _text()
    staff_type: Mapped[str] = _text()
    order_state: Mapped[str] = _str(16)
    location: Mapped[str] = _text()
    updated_at: Mapped[dt.datetime | None] = mapped_column(UTCDateTime, nullable=True)
    updated_by: Mapped[str] = _str(256)
    seq: Mapped[int] = _seq()

    __table_args__ = (
        Index("ix_reservations_date", "date"),
        Index("ix_reservations_seq", "seq"),
    )


class Worker(Base):
    """作業員マスタのキャッシュ（workers_cache・6 列）。同じコードが複数行ある（code は一意にしない）。seq がシートの行順。"""

    __tablename__ = "workers"

    seq: Mapped[int] = _seq_pk()
    code: Mapped[str] = _text()
    name: Mapped[str] = _text()
    dept: Mapped[str] = _text()
    task: Mapped[str] = _text()  # 担当業務（アプリでは未使用）
    location: Mapped[str] = _text()
    staff_type: Mapped[str] = _text()

    __table_args__ = (Index("ix_workers_code", "code"),)


class CalendarDay(Base):
    """社内カレンダーのキャッシュ（calendar_cache・4 列）。"""

    __tablename__ = "calendar"

    date: Mapped[dt.date] = mapped_column(Date, primary_key=True)
    type: Mapped[str] = _text()  # 休日・出勤土曜・祝日
    weekday: Mapped[str] = _text()
    note: Mapped[str] = _text()


class MenuPeriod(Base):
    """麺・丼の受付期間（menu_periods・10 列）。"""

    __tablename__ = "menu_periods"

    id: Mapped[str] = mapped_column(String(64), primary_key=True)
    menu: Mapped[str] = _str(16)
    name: Mapped[str] = _text()
    start_date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    end_date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    active: Mapped[str] = _str(16)  # 有効フラグ（シートの文字のまま）
    flyer_file_id: Mapped[str] = _str(256)
    flyer_file_name: Mapped[str] = _text()
    updated_at: Mapped[dt.datetime | None] = mapped_column(UTCDateTime, nullable=True)
    updated_by: Mapped[str] = _str(256)
    seq: Mapped[int] = _seq()

    __table_args__ = (Index("ix_menu_periods_seq", "seq"),)


class Tokuben(Base):
    """特弁（tokuben・9 列）。"""

    __tablename__ = "tokuben"

    id: Mapped[str] = mapped_column(String(64), primary_key=True)
    date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    name: Mapped[str] = _text()
    price: Mapped[Decimal | None] = mapped_column(Num, nullable=True)
    active: Mapped[str] = _str(16)
    flyer_file_id: Mapped[str] = _str(256)
    flyer_file_name: Mapped[str] = _text()
    updated_at: Mapped[dt.datetime | None] = mapped_column(UTCDateTime, nullable=True)
    updated_by: Mapped[str] = _str(256)
    seq: Mapped[int] = _seq()

    __table_args__ = (Index("ix_tokuben_seq", "seq"),)


class AdminUser(Base):
    """総務設定を開ける人（admin_users・3 列）。メールは保存時の値のまま（判定のときに小文字にする）。"""

    __tablename__ = "admin_users"

    seq: Mapped[int] = _seq_pk()
    email: Mapped[str] = _str(256)
    name: Mapped[str] = _text()
    active: Mapped[str] = _str(16)


class AdminLog(Base):
    """総務設定の変更履歴（admin_log・3 列）。"""

    __tablename__ = "admin_log"

    seq: Mapped[int] = _seq_pk()
    at: Mapped[dt.datetime | None] = mapped_column(UTCDateTime, nullable=True)
    user_email: Mapped[str] = _str(256)
    text: Mapped[str] = _text()


class OperationLog(Base):
    """操作ログ（operation_log・7 列）。"""

    __tablename__ = "operation_log"

    seq: Mapped[int] = _seq_pk()
    at: Mapped[dt.datetime | None] = mapped_column(UTCDateTime, nullable=True)
    user_email: Mapped[str] = _str(256)
    action: Mapped[str] = _str(32)
    worker_code: Mapped[str] = _str(64)
    date: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    order_state: Mapped[str] = _str(16)
    location: Mapped[str] = _text()


class Notice(Base):
    """お知らせ（notices・4 列）。後の行が勝つ（seq の順に読む）。"""

    __tablename__ = "notices"

    seq: Mapped[int] = _seq_pk()
    type: Mapped[str] = _str(32)  # notice・warning
    content: Mapped[str] = _text()
    expires: Mapped[dt.date | None] = mapped_column(Date, nullable=True)
    active: Mapped[str] = _str(16)


class MailRecipient(Base):
    """メール送信先（mail_recipients・3 列）。"""

    __tablename__ = "mail_recipients"

    seq: Mapped[int] = _seq_pk()
    name: Mapped[str] = _text()
    email: Mapped[str] = _str(256)
    active: Mapped[str] = _str(16)


class AppConfig(Base):
    """アプリ設定（app_config・2 列）。使われていないが書き出しのために持つ。"""

    __tablename__ = "app_config"

    seq: Mapped[int] = _seq_pk()
    key: Mapped[str] = _text()
    value: Mapped[str] = _text()


class KeyValue(Base):
    """GAS のスクリプトのプロパティの代わり（flyer_folder_id、sat_snapshot_<日付> の JSON 文字列）。"""

    __tablename__ = "kv"

    key: Mapped[str] = mapped_column(String(128), primary_key=True)
    value: Mapped[str] = _text()
    updated_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False)


# ===== 土台の表 =====


class Job(Base):
    """後回しの仕事（outbox）。kind は jobs.register_kind で登録した名前。"""

    __tablename__ = "jobs"

    id: Mapped[int] = mapped_column(BigIntPK, primary_key=True, autoincrement=True)
    kind: Mapped[str] = mapped_column(String(64), nullable=False)
    args_json: Mapped[str] = mapped_column(Text, nullable=False, default="[]", server_default="[]")
    state: Mapped[str] = mapped_column(String(16), nullable=False, default="pending", server_default="pending")
    attempts: Mapped[int] = mapped_column(Integer, nullable=False, default=0, server_default="0")
    last_error: Mapped[str] = _text()
    run_after: Mapped[dt.datetime | None] = mapped_column(UTCDateTime, nullable=True)
    created_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False)
    updated_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False)
    finished_at: Mapped[dt.datetime | None] = mapped_column(UTCDateTime, nullable=True)

    __table_args__ = (
        CheckConstraint(_in("state", JOB_STATES), name="ck_jobs_state"),
        Index("ix_jobs_state_run_after", "state", "run_after"),
    )


class MailLog(Base):
    """メール 1 通ずつの記録（services/mail.send_mail が書く）。

    (kind, slot, to_addrs) で送れた記録があれば、同じ枠では二重に送らない（日次メール・金曜メールの二重送信の防止）。
    """

    __tablename__ = "mail_log"

    id: Mapped[int] = mapped_column(BigIntPK, primary_key=True, autoincrement=True)
    job_id: Mapped[int | None] = mapped_column(ForeignKey("jobs.id", ondelete="SET NULL"), nullable=True, index=True)
    kind: Mapped[str] = _str(64)
    slot: Mapped[str] = _str(64)  # 枠（日次メールはその日 'yyyy-MM-dd'、金曜メールはその土曜）
    to_addrs: Mapped[str] = _text()  # 本来の宛先（", " 連結）
    cc_addrs: Mapped[str] = _text()
    subject: Mapped[str] = _text()
    body_text: Mapped[str] = _text()
    attachment_names: Mapped[str] = _text()  # 添付のファイル名（", " 連結。中身は持たない）
    redirected_to: Mapped[str] = _str(256)  # staging の転送で実際に送った先（転送なしは ''）
    sent: Mapped[bool] = mapped_column(Boolean, nullable=False, default=False, server_default="false")
    sent_at: Mapped[dt.datetime | None] = mapped_column(UTCDateTime, nullable=True)
    gmail_message_id: Mapped[str] = _str(128)
    # 送る前に決めた Message-ID。時間切れなどの後は、これで送信済みかを確かめてから送り直す
    message_id_header: Mapped[str] = _str(256)
    attempts: Mapped[int] = mapped_column(Integer, nullable=False, default=0, server_default="0")
    last_error: Mapped[str] = _text()
    created_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False)
    updated_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False)

    __table_args__ = (
        Index("ix_mail_log_sent_created", "sent", "created_at"),
        Index("ix_mail_log_kind_slot", "kind", "slot"),
    )


class GoogleCredential(Base):
    """委任トークン（DELEGATE_EMAIL の Gmail・Drive・Sheets の権限）。リフレッシュトークンは Fernet で暗号化。"""

    __tablename__ = "google_credentials"

    name: Mapped[str] = mapped_column(String(32), primary_key=True)  # 'delegate'
    account_email: Mapped[str] = _str(256)
    refresh_token_encrypted: Mapped[str] = mapped_column(Text, nullable=False)
    scopes: Mapped[str] = _text()  # 空白区切り
    granted_by_email: Mapped[str] = _str(256)
    granted_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False)
    updated_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False)


class IdempotencyKey(Base):
    """二重押し対策。同じ人の同じキーの 2 回目は、1 回目の結果を返す。"""

    __tablename__ = "idempotency_keys"

    user_email: Mapped[str] = mapped_column(String(256), primary_key=True)
    key: Mapped[str] = mapped_column(String(128), primary_key=True)
    fn: Mapped[str] = mapped_column(String(64), nullable=False)
    response_json: Mapped[str] = _text()
    completed: Mapped[bool] = mapped_column(Boolean, nullable=False, default=False, server_default="false")
    created_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False, index=True)


class UserSession(Base):
    """ログインのセッション。クッキーには署名付きの乱数を入れ、DB には その SHA-256 だけを置く。"""

    __tablename__ = "sessions"

    token_hash: Mapped[str] = mapped_column(String(64), primary_key=True)
    email: Mapped[str] = mapped_column(String(256), nullable=False, index=True)
    name: Mapped[str] = _text()
    created_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False)
    expires_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False, index=True)


class SyncRun(Base):
    """定期処理の記録。worker は kind='schedule:<名前>' で予定の枠を判定する。"""

    __tablename__ = "sync_runs"

    id: Mapped[int] = mapped_column(BigIntPK, primary_key=True, autoincrement=True)
    kind: Mapped[str] = mapped_column(String(64), nullable=False)
    started_at: Mapped[dt.datetime] = mapped_column(UTCDateTime, nullable=False)
    finished_at: Mapped[dt.datetime | None] = mapped_column(UTCDateTime, nullable=True)
    ok: Mapped[bool] = mapped_column(Boolean, nullable=False, default=False, server_default="false")
    row_count: Mapped[int] = mapped_column(Integer, nullable=False, default=0, server_default="0")
    message: Mapped[str] = _text()

    __table_args__ = (Index("ix_sync_runs_kind_started", "kind", "started_at"),)


# シートと 1 対 1 の表（書き出し・移行の対象。並びは Config.gs の SHEET_* と同じ意味）
SHEET_TABLES = (
    "reservations", "workers", "calendar", "menu_periods", "tokuben", "admin_users", "admin_log",
    "operation_log", "notices", "mail_recipients", "app_config",
)
FOUNDATION_TABLES = ("sessions", "google_credentials", "idempotency_keys", "jobs", "mail_log", "sync_runs")

__all__ = [
    "AdminLog",
    "AdminUser",
    "AppConfig",
    "CalendarDay",
    "FOUNDATION_TABLES",
    "GoogleCredential",
    "IdempotencyKey",
    "Job",
    "KeyValue",
    "MailLog",
    "MailRecipient",
    "MenuPeriod",
    "Notice",
    "OperationLog",
    "Reservation",
    "SHEET_TABLES",
    "SyncRun",
    "Tokuben",
    "UserSession",
    "Worker",
]

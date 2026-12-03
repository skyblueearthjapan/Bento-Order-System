"""後回しの仕事（outbox）の仕組み: 積む・取り出す・実行する・送り直す。担当 F の土台。

GAS 版のお弁当予約には画面の操作から後回しにする仕事が無い（メールと月度ファイルは worker の予定で動く）。
後回しが要るようになったときのための口として置く。kind ごとの実行は登録式（担当 M・D が worker の起動時に呼ぶ）:

    from app.jobs import JobContext, SkipJob, register_kind

    def run_something(ctx: JobContext) -> None:
        ...                      # ctx.db で読み書き（commit は仕組みが行う）。出さずに捨てるときは SkipJob

    register_kind("something", run_something, on_exhausted=None)

決まり:
- 実行は 1 本ずつ 1 つのトランザクション。ハンドラーが正常に戻ったら done にして commit する。
  SkipJob を投げたら skipped。それ以外の例外は rollback して 5 分・30 分・2 時間後に送り直す（最大 4 回）。
  尽きたら failed にして on_exhausted を別のトランザクションで呼ぶ。
- 取り出しは FOR UPDATE SKIP LOCKED（SQLite では何もしない）。running のまま 15 分を過ぎたものは拾い直す。
- ハンドラーが登録されていない種類は取り出さない（pending のまま残る）。
"""
from __future__ import annotations

import json
import logging
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import Any, Callable, Sequence

from sqlalchemy import and_, delete, or_, select
from sqlalchemy.orm import Session

from app import models
from app.timeutil import now_utc

log = logging.getLogger(__name__)

RETRY_DELAYS = (timedelta(minutes=5), timedelta(minutes=30), timedelta(hours=2))
MAX_ATTEMPTS = len(RETRY_DELAYS) + 1  # 最初の 1 回 + 送り直し 3 回
RUNNING_LEASE = timedelta(minutes=15)


class SkipJob(Exception):
    """出さずに捨てる（skipped）。"""


@dataclass
class JobContext:
    """ハンドラーに渡す。db はこの仕事のトランザクション（commit は仕組みが行う）。"""

    db: Session
    job_id: int
    kind: str
    args: list
    attempt: int  # 1 から
    now: datetime
    app_settings: Any = None

    def commit(self) -> None:
        """途中の確定（例: メールを送る前に Message-ID を記録する）。send_mail(commit=ctx.commit) に渡す。"""
        self.db.commit()

    @property
    def last_attempt(self) -> bool:
        return self.attempt >= MAX_ATTEMPTS


JobHandler = Callable[[JobContext], None]
ExhaustedHandler = Callable[[JobContext, str], None]


@dataclass
class JobKind:
    handler: JobHandler
    on_exhausted: ExhaustedHandler | None = None


_kinds: dict[str, JobKind] = {}


def register_kind(kind: str, handler: JobHandler, *, on_exhausted: ExhaustedHandler | None = None) -> None:
    if not kind or len(kind) > 64:
        raise ValueError(f"仕事の名前が正しくありません: {kind!r}")
    _kinds[kind] = JobKind(handler=handler, on_exhausted=on_exhausted)


def unregister_all() -> None:
    """テスト用: 差し込んだ実行を外す。"""
    _kinds.clear()


def registered_kinds() -> list[str]:
    return sorted(_kinds)


# ---------------------------------------------------------------------------
# 積む・一覧・送り直し・掃除
# ---------------------------------------------------------------------------

def enqueue(db: Session, kind: str, args: Sequence[Any] = (), *, now: datetime | None = None,
            run_after: datetime | None = None) -> models.Job:
    """仕事を 1 件積む（commit は呼び出し側）。登録前の種類も積める（worker が登録してから動かす）。"""
    now = now or now_utc()
    job = models.Job(kind=kind, args_json=json.dumps(list(args), ensure_ascii=False, default=str), state="pending",
                     attempts=0, last_error="", run_after=run_after or now, created_at=now, updated_at=now)
    db.add(job)
    db.flush()
    return job


def list_failed(db: Session) -> list[dict]:
    J = models.Job
    rows = db.scalars(select(J).where(J.state == "failed").order_by(J.id)).all()
    return [{"jobId": r.id, "kind": r.kind, "attempts": r.attempts, "error": r.last_error or ""} for r in rows]


def retry_failed(db: Session, job_id: int, now: datetime | None = None) -> bool:
    """失敗した仕事をもう一度動かす（送れたメールは mail_log を見て送り直さない）。commit は呼び出し側。"""
    job = db.get(models.Job, job_id)
    if job is None or job.state != "failed":
        return False
    now = now or now_utc()
    job.state, job.attempts, job.run_after, job.finished_at, job.updated_at = "pending", 0, now, None, now
    return True


def purge_done(db: Session, older_than: timedelta = timedelta(days=90), now: datetime | None = None) -> int:
    """終わった（done・skipped）仕事のうち古いものを消す。commit は呼び出し側。"""
    cutoff = (now or now_utc()) - older_than
    J = models.Job
    # mail_log.job_id は SET NULL（SQLite は外部キーを見ないので先に外す）
    old_ids = select(J.id).where(J.state.in_(("done", "skipped")), J.finished_at < cutoff)
    db.execute(models.MailLog.__table__.update().where(models.MailLog.job_id.in_(old_ids)).values(job_id=None))
    result = db.execute(delete(J).where(J.state.in_(("done", "skipped")), J.finished_at < cutoff))
    return int(result.rowcount or 0)


# ---------------------------------------------------------------------------
# 取り出し・実行
# ---------------------------------------------------------------------------

@dataclass
class JobView:
    id: int
    kind: str
    args: list
    attempts: int


@dataclass
class JobRunner:
    session_factory: Callable[[], Session]
    app_settings: Any = None
    now: Callable[[], datetime] = now_utc
    kinds: dict[str, JobKind] = field(default_factory=lambda: _kinds)

    def claim(self, limit: int = 10) -> list[JobView]:
        now = self.now()
        J = models.Job
        runnable = list(self.kinds)
        if not runnable:
            return []
        due_now = or_(J.run_after.is_(None), J.run_after <= now)
        claimed: list[JobView] = []
        with self.session_factory() as s, s.begin():
            rows = s.scalars(
                select(J).where(J.kind.in_(runnable),
                                or_(and_(J.state == "pending", due_now),
                                    and_(J.state == "running", J.updated_at < now - RUNNING_LEASE)))
                .order_by(J.id).limit(limit).with_for_update(skip_locked=True)).all()
            for job in rows:
                job.state, job.updated_at, job.attempts = "running", now, (job.attempts or 0) + 1
                try:
                    args = json.loads(job.args_json or "[]")
                except ValueError:
                    args = []
                claimed.append(JobView(id=job.id, kind=job.kind, args=args if isinstance(args, list) else [],
                                       attempts=job.attempts))
        return claimed

    def run_once(self, limit: int = 10) -> dict[str, int]:
        result = {"done": 0, "skipped": 0, "retry": 0, "failed": 0}
        for job in self.claim(limit):
            result[self.run_job(job)] += 1
        return result

    def _ctx(self, db: Session, job: JobView) -> JobContext:
        return JobContext(db=db, job_id=job.id, kind=job.kind, args=list(job.args), attempt=job.attempts,
                          now=self.now(), app_settings=self.app_settings)

    def _finish(self, job_id: int, **fields: Any) -> None:
        with self.session_factory() as s, s.begin():
            row = s.get(models.Job, job_id)
            for k, v in fields.items():
                setattr(row, k, v)
            row.updated_at = self.now()

    def run_job(self, job: JobView) -> str:
        spec = self.kinds[job.kind]
        with self.session_factory() as db:
            try:
                spec.handler(self._ctx(db, job))
                row = db.get(models.Job, job.id)
                row.state, row.finished_at, row.last_error, row.updated_at = "done", self.now(), "", self.now()
                db.commit()
                return "done"
            except SkipJob as skip:
                db.rollback()
                log.info("job %s skipped: %s", job.id, skip)
                self._finish(job.id, state="skipped", finished_at=self.now(), last_error=str(skip)[:1000])
                return "skipped"
            except Exception as error:  # noqa: BLE001 - すべて送り直しの対象
                db.rollback()
                log.exception("job %s (%s) failed", job.id, job.kind)
                message = f"{type(error).__name__}: {error}"[:1000]
        if job.attempts < MAX_ATTEMPTS:
            self._finish(job.id, state="pending", run_after=self.now() + RETRY_DELAYS[job.attempts - 1],
                         last_error=message)
            return "retry"
        self._finish(job.id, state="failed", finished_at=self.now(), last_error=message)
        if spec.on_exhausted is not None:
            with self.session_factory() as db:
                try:
                    spec.on_exhausted(self._ctx(db, job), message)
                    db.commit()
                except Exception:  # noqa: BLE001
                    db.rollback()
                    log.exception("job %s: on_exhausted failed", job.id)
        return "failed"

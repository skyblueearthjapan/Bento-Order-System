"""後回しの仕事（jobs.py）の仕組み: 積む・実行・送り直し・尽きたとき・登録の無い種類・掃除。"""
from datetime import datetime, timedelta, timezone

from app import jobs, models
from app.jobs import JobRunner, SkipJob


class Clock:
    def __init__(self):
        self.now = datetime(2026, 12, 3, 0, 0, tzinfo=timezone.utc)

    def __call__(self):
        return self.now


def enqueue(session_factory, kind="k", args=(1, "a"), now=None):
    with session_factory() as db:
        job = jobs.enqueue(db, kind, args, now=now)
        db.commit()
        return job.id


def state(session_factory, job_id):
    with session_factory() as db:
        return db.get(models.Job, job_id)


def test_done_and_args(session_factory):
    seen = []
    jobs.register_kind("k", lambda ctx: seen.append((ctx.args, ctx.attempt, ctx.kind)))
    jid = enqueue(session_factory)
    assert JobRunner(session_factory).run_once() == {"done": 1, "skipped": 0, "retry": 0, "failed": 0}
    assert seen == [([1, "a"], 1, "k")]
    assert state(session_factory, jid).state == "done"


def test_handler_writes_are_committed_and_rolled_back_on_error(session_factory):
    def ok(ctx):
        ctx.db.add(models.AppConfig(key="ok", value="1"))

    def bad(ctx):
        ctx.db.add(models.AppConfig(key="bad", value="1"))
        ctx.db.flush()
        raise RuntimeError("boom")

    jobs.register_kind("ok", ok)
    jobs.register_kind("bad", bad)
    enqueue(session_factory, "ok")
    enqueue(session_factory, "bad")
    JobRunner(session_factory).run_once()
    with session_factory() as db:
        assert [r.key for r in db.query(models.AppConfig).all()] == ["ok"]


def test_skip(session_factory):
    def skip(ctx):
        raise SkipJob("not needed")

    jobs.register_kind("k", skip)
    jid = enqueue(session_factory)
    assert JobRunner(session_factory).run_once()["skipped"] == 1
    row = state(session_factory, jid)
    assert row.state == "skipped" and "not needed" in row.last_error


def test_retry_then_fail_and_on_exhausted(session_factory):
    clock = Clock()
    exhausted = []

    def boom(ctx):
        raise RuntimeError("down")

    jobs.register_kind("k", boom, on_exhausted=lambda ctx, msg: exhausted.append((ctx.attempt, msg)))
    jid = enqueue(session_factory, now=clock.now)
    runner = JobRunner(session_factory, now=clock)
    results = []
    for delay in (timedelta(0),) + jobs.RETRY_DELAYS:
        clock.now += delay
        # 送り直しの時刻の前は動かない
        results.append(runner.run_once())
        assert runner.run_once() == {"done": 0, "skipped": 0, "retry": 0, "failed": 0}
    assert [r["retry"] for r in results] == [1, 1, 1, 0] and results[-1]["failed"] == 1
    row = state(session_factory, jid)
    assert row.state == "failed" and row.attempts == jobs.MAX_ATTEMPTS and "down" in row.last_error
    assert exhausted == [(4, "RuntimeError: down")]
    with session_factory() as db:
        assert jobs.list_failed(db)[0]["jobId"] == jid
        assert jobs.retry_failed(db, jid)
        db.commit()
    assert state(session_factory, jid).state == "pending"


def test_unregistered_kind_stays_pending(session_factory):
    jid = enqueue(session_factory, "nobody")
    assert JobRunner(session_factory).run_once() == {"done": 0, "skipped": 0, "retry": 0, "failed": 0}
    assert state(session_factory, jid).state == "pending"


def test_stale_running_job_is_picked_up_again(session_factory):
    clock = Clock()
    jobs.register_kind("k", lambda ctx: None)
    jid = enqueue(session_factory, now=clock.now)
    with session_factory() as db:
        row = db.get(models.Job, jid)
        row.state, row.updated_at = "running", clock.now
        db.commit()
    runner = JobRunner(session_factory, now=clock)
    assert runner.run_once()["done"] == 0
    clock.now += jobs.RUNNING_LEASE + timedelta(seconds=1)
    assert runner.run_once()["done"] == 1


def test_purge_done(session_factory):
    jobs.register_kind("k", lambda ctx: None)
    old = enqueue(session_factory)
    JobRunner(session_factory).run_once()
    with session_factory() as db:
        db.get(models.Job, old).finished_at = datetime(2026, 1, 1, tzinfo=timezone.utc)
        db.add(models.MailLog(job_id=old, kind="x", created_at=datetime(2026, 1, 1, tzinfo=timezone.utc),
                              updated_at=datetime(2026, 1, 1, tzinfo=timezone.utc)))
        db.commit()
        pending = jobs.enqueue(db, "other", [])
        db.commit()
        assert jobs.purge_done(db, now=datetime(2026, 12, 3, tzinfo=timezone.utc)) == 1
        db.commit()
        assert db.get(models.Job, pending.id) is not None
        assert db.query(models.MailLog).one().job_id is None

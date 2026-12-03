"""worker: 定期処理（GAS の時刻のトリガーの代わり）と後回しの仕事（jobs）を回す。`python -m app.worker`。

予定（実装仕様 5-2。時刻は日本時間。中身は担当 M・D の関数。ここは予定表と呼び出し口だけ）:

| 名前 | 時刻 | 呼ぶ関数 |
|---|---|---|
| syncAll | 毎日 8:00 | app.services.sync.sync_all(db)（担当 D） |
| settingsIntake | 5 分ごと | app.services.settings_intake.intake_settings(db)（担当 I） |
| dailyReportJob | 毎日 8:05（逃したら 11:00 までに 1 回） | app.services.report.daily_report_job(db)（担当 M） |
| saturdayDeadlineMailJob | 金曜 15:02 | app.services.report.saturday_deadline_mail_job(db)（担当 M） |
| updateAdminSheetsForToday | 0・4・8・12・16・20 時の 10 分 | app.services.report.update_admin_sheets_for_today(db)（担当 M） |
| exportAll | 毎日 2:00（EXPORT_HOURLY_UNTIL までは毎時 30 分） | app.services.sheets.export_all(db)（担当 D） |
| purge | 毎日 3:30 | このファイルの purge(db)（冪等キー・期限切れのセッション・古い仕事） |

- 関数の形は fn(db) -> dict（結果は sync_runs.message に残る）。引数に slot_start があれば、枠の始まり
  （日本時間の datetime）も渡す。戻り値が {"success": False, ...} なら失敗として記録する。
  worker は関数が戻ったら commit する（例外なら rollback）。途中で確定したいときは関数の中で db.commit() してよい。
- 予定の枠は sync_runs（kind='schedule:<名前>'）で判定する。枠を始めるときに行を書いて確定してから動かすので、
  同じ枠では 1 回だけ（失敗しても次の枠まで待つ。worker を再起動しても同じ枠で動き直さない）。
  枠は「時刻から window 分の間」。その外で起動しても、過ぎた枠は動かさない。
- 書き出し（exportAll）は、worker を起動した直後の枠では動かさない（記録だけ残して見送る。罠 24）。
  確かめたいときは `python -m app.worker run exportAll` で手で動かす。
- 後回しの仕事の種類は、REGISTRATION_MODULES のモジュールの register_worker() が jobs.register_kind で登録する。
- 起動は罠 73 を避ける（このファイルの末尾）。起動ログに予定の一覧を出す。
"""
from __future__ import annotations

import importlib
import inspect
import logging
import signal
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import Any, Callable

from sqlalchemy import delete, select
from sqlalchemy.orm import Session

from app import timeutil
from app.models import SyncRun

log = logging.getLogger(__name__)

POLL_SECONDS = 2.0
SCHEDULE_PREFIX = "schedule:"
FRIDAY = 4  # datetime.weekday()


@dataclass(frozen=True)
class Schedule:
    name: str
    hook: tuple[str, str]  # (モジュール, 関数)
    times: tuple[tuple[int, int], ...]  # 日本時間の (時, 分)
    window_minutes: int = 60  # 枠の長さ
    weekdays: frozenset[int] | None = None  # 曜日（月=0）。None は毎日
    hourly_minute: int | None = None  # EXPORT_HOURLY_UNTIL までは毎時この分
    skip_at_startup: bool = False  # 起動した直後の枠では動かさない


SCHEDULES: dict[str, Schedule] = {
    s.name: s
    for s in (
        Schedule("syncAll", ("app.services.sync", "sync_all"), times=((8, 0),)),
        # シートが正の 3 タブ（notices・admin_users・mail_recipients）を 5 分ごとに読み込む。dailyReportJob より前に
        # 置くので、8:05 の枠では同じ tick の中で読み込み → 日次メールの順に動く（メールは直前に読んだ宛先で送る）
        Schedule("settingsIntake", ("app.services.settings_intake", "intake_settings"),
                 times=tuple((h, m) for h in range(24) for m in range(0, 60, 5)), window_minutes=5),
        # GAS は 8:00〜8:30 の枠（お弁当屋さんへの電話の前に送る）。ふだんは 8:05 の tick で送る。
        # 8:00 の syncAll が長引いた・worker が止まっていたなどで 8:05 の tick を逃しても、その日の枠の記録が
        # 無ければ、11:00 までに一度は送る（昼の配達の後に届いても役に立たず、混乱を招くため）。宛先ごとの送信済みの記録（mail_log の kind・slot・宛先）が
        # あれば送り直さない
        Schedule("dailyReportJob", ("app.services.report", "daily_report_job"), times=((8, 5),),
                 window_minutes=11 * 60 - (8 * 60 + 5)),
        Schedule("saturdayDeadlineMailJob", ("app.services.report", "saturday_deadline_mail_job"), times=((15, 2),),
                 window_minutes=58, weekdays=frozenset({FRIDAY})),
        Schedule("updateAdminSheetsForToday", ("app.services.report", "update_admin_sheets_for_today"),
                 times=tuple((h, 10) for h in (0, 4, 8, 12, 16, 20))),
        Schedule("exportAll", ("app.services.sheets", "export_all"), times=((2, 0),), hourly_minute=30,
                 skip_at_startup=True),
        Schedule("purge", ("app.worker", "purge"), times=((3, 30),)),
    )
}

# 後回しの仕事の種類を登録するモジュール（register_worker() があれば呼ぶ。モジュールが無ければ飛ばす）
REGISTRATION_MODULES: tuple[str, ...] = (
    "app.services.report",
    "app.services.mailbody",
    "app.services.flyer",
    "app.services.sync",
    "app.services.sheets",
)


def slot_start(sched: Schedule, now: datetime, hourly_until: str = "") -> datetime | None:
    """今の時刻が予定の枠の中なら、その枠の始まり（日本時間）。枠の外なら None。"""
    jst = timeutil.to_jst(now)
    if sched.hourly_minute is not None:
        until = timeutil.parse_jst_until(hourly_until)
        if until is not None and jst < until:
            start = jst.replace(minute=sched.hourly_minute, second=0, microsecond=0)
            if start > jst:
                start -= timedelta(hours=1)
            return start
    best: datetime | None = None
    for hour, minute in sched.times:
        for back in (0, 1):
            start = jst.replace(hour=hour, minute=minute, second=0, microsecond=0) - timedelta(days=back)
            if start > jst or jst - start >= timedelta(minutes=sched.window_minutes):
                continue
            if sched.weekdays is not None and start.weekday() not in sched.weekdays:
                continue
            if best is None or start > best:
                best = start
    return best


def _slot_taken(db: Session, name: str, start: datetime) -> bool:
    return db.scalars(select(SyncRun.id).where(SyncRun.kind == SCHEDULE_PREFIX + name,
                                               SyncRun.started_at >= start).limit(1)).first() is not None


def _resolve(hook: tuple[str, str]) -> Callable[..., Any] | None:
    module_name, attr = hook
    try:
        module = importlib.import_module(module_name)
    except ModuleNotFoundError as exc:
        if exc.name == module_name:
            return None
        raise
    return getattr(module, attr, None)


def _row_count(result: Any) -> int:
    if isinstance(result, bool):
        return 0
    if isinstance(result, int):
        return result
    if isinstance(result, dict):
        for key in ("rowCount", "count", "syncedCount", "sent"):
            if isinstance(result.get(key), int) and not isinstance(result.get(key), bool):
                return result[key]
    return 0


def run_task(session_factory: Callable[[], Session], name: str, *, marker: int | None = None,
             slot: datetime | None = None) -> SyncRun:
    """予定を 1 つ動かし、sync_runs（kind='schedule:<名前>'）に結果を書く。marker は先に書いた行の id。"""
    sched = SCHEDULES[name]
    started = timeutil.now_utc()
    with session_factory() as db:
        if marker is None:
            row = SyncRun(kind=SCHEDULE_PREFIX + name, started_at=started, ok=False, row_count=0, message="running")
            db.add(row)
            db.commit()
            marker = row.id
    fn = _resolve(sched.hook)
    ok, count, message = False, 0, ""
    if fn is None:
        message = "not implemented yet: " + ".".join(sched.hook)
        log.warning("scheduled task %s: %s", name, message)
    else:
        with session_factory() as db:
            try:
                kwargs = {}
                if "slot_start" in inspect.signature(fn).parameters:
                    kwargs["slot_start"] = timeutil.to_jst(slot or started)
                result = fn(db, **kwargs)
                db.commit()
                ok = not (isinstance(result, dict) and result.get("success") is False)
                count = _row_count(result)
                message = str(result)[:2000] if result is not None else ""
            except Exception as error:  # noqa: BLE001 - 記録して次の枠を待つ
                db.rollback()
                log.exception("scheduled task failed: %s", name)
                message = f"{type(error).__name__}: {error}"[:2000]
    with session_factory() as db:
        row = db.get(SyncRun, marker)
        row.finished_at, row.ok, row.row_count, row.message = timeutil.now_utc(), ok, count, message
        db.commit()
        return row


@dataclass
class Scheduler:
    session_factory: Callable[[], Session]
    hourly_export_until: str = ""
    now: Callable[[], datetime] = timeutil.now_utc
    started: bool = False

    def due(self) -> list[tuple[str, int, datetime]]:
        """今の枠で動かす予定（名前・先に書いた sync_runs の id・枠の始まり）。枠の行はここで書いて確定する。"""
        now = self.now()
        first = not self.started
        self.started = True
        out: list[tuple[str, int, datetime]] = []
        with self.session_factory() as db:
            for name, sched in SCHEDULES.items():
                start = slot_start(sched, now, self.hourly_export_until)
                if start is None or _slot_taken(db, name, start):
                    continue
                if first and sched.skip_at_startup:
                    db.add(SyncRun(kind=SCHEDULE_PREFIX + name, started_at=now, finished_at=now, ok=True,
                                   row_count=0, message="skipped: worker started in this slot"))
                    db.commit()
                    log.info("scheduled task %s skipped at startup", name)
                    continue
                row = SyncRun(kind=SCHEDULE_PREFIX + name, started_at=now, ok=False, row_count=0, message="running")
                db.add(row)
                db.commit()
                out.append((name, row.id, start))
        return out

    def tick(self) -> list[str]:
        ran = []
        for name, marker, start in self.due():
            log.info("scheduled task start: %s", name)
            run_task(self.session_factory, name, marker=marker, slot=start)
            ran.append(name)
        return ran


# ===== F の予定: purge（毎日 3:30） =====


def purge(db: Session) -> dict:
    """冪等キー 24 時間・期限切れのセッション・終わった仕事 90 日を消す（mail_log・sync_runs は消さない）。"""
    from app import jobs, rpc
    from app.models import UserSession

    now = timeutil.now_utc()
    keys = rpc.purge_idempotency_keys(db, now)
    sessions = int(db.execute(delete(UserSession).where(UserSession.expires_at < now)).rowcount or 0)
    done = jobs.purge_done(db, now=now)
    return {"idempotencyKeys": keys, "sessions": sessions, "doneJobs": done, "count": keys + sessions + done}


def load_registrations() -> list[str]:
    """担当 M・D のモジュールの register_worker() を呼ぶ（後回しの仕事の種類の登録）。呼べたモジュール名を返す。"""
    loaded = []
    for module_name in REGISTRATION_MODULES:
        try:
            module = importlib.import_module(module_name)
        except ModuleNotFoundError as exc:
            if exc.name == module_name:
                continue
            raise
        hook = getattr(module, "register_worker", None)
        if callable(hook):
            hook()
            loaded.append(module_name)
    return loaded


def schedule_summary() -> list[str]:
    """起動ログ用: 予定の名前・時刻・中身が用意できているか。"""
    out = []
    for s in SCHEDULES.values():
        times = ",".join(f"{h:02d}:{m:02d}" for h, m in s.times)
        days = "" if s.weekdays is None else "(weekday " + ",".join(str(d) for d in sorted(s.weekdays)) + ")"
        ready = "ready" if _resolve(s.hook) is not None else "NOT IMPLEMENTED"
        out.append(f"{s.name}@{times}{days}:{ready}")
    return out


@dataclass
class Worker:
    scheduler: Scheduler
    run_jobs_once: Callable[[], dict]  # JobRunner.run_once
    stopping: bool = False
    sleep: Callable[[float], None] = field(default=time.sleep)

    def tick(self) -> None:
        try:
            self.scheduler.tick()
        except Exception:
            log.exception("scheduler failed")
        try:
            self.run_jobs_once()
        except Exception:
            log.exception("job loop failed")

    def run_forever(self) -> None:
        signal.signal(signal.SIGTERM, lambda *_: setattr(self, "stopping", True))
        signal.signal(signal.SIGINT, lambda *_: setattr(self, "stopping", True))
        while not self.stopping:
            self.tick()
            self.sleep(POLL_SECONDS)


def main(argv: list[str] | None = None) -> None:  # pragma: no cover - VPS で動かす
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s %(message)s")
    from app import jobs, safety
    from app.config import get_settings
    from app.db import get_sessionmaker

    settings = get_settings()  # fail-closed
    safety.verify_startup(settings)
    sf = get_sessionmaker()
    loaded = load_registrations()
    args = list(sys.argv[1:] if argv is None else argv)
    if args[:1] == ["run"] and len(args) == 2 and args[1] in SCHEDULES:
        row = run_task(sf, args[1])
        print(f"{args[1]}: ok={row.ok} rows={row.row_count} {row.message}")
        sys.exit(0 if row.ok else 1)
    if args:
        sys.exit("usage: python -m app.worker [run <" + "|".join(SCHEDULES) + ">]")
    log.info("starting bento worker (APP_ENV=%s, modules=%s, kinds=%s, schedules=%s)", settings.app_env, loaded,
             jobs.registered_kinds(), schedule_summary())
    runner = jobs.JobRunner(sf, app_settings=settings)
    Worker(scheduler=Scheduler(sf, hourly_export_until=settings.export_hourly_until),
           run_jobs_once=runner.run_once).run_forever()


if __name__ == "__main__":  # pragma: no cover
    # 罠 73: `python -m app.worker` では、このファイルが `__main__` と `app.worker` の 2 つのモジュールとして読まれる。
    # 登録（register_worker）は `app.worker` 側に入るので、必ず app.worker の main を呼ぶ。
    from app import worker as _worker_module

    _worker_module.main()

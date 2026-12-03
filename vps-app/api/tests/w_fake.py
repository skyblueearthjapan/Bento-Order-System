"""担当 W の業務の関数（domain.calendar・domain.reservations）の偽物。担当 M のテストで使う。

実装仕様 7 章の名前・引数のとおりに、GAS 版（MenuService.gs・SheetService.gs）と同じ動きを DB から作る。
    install(monkeypatch)  # sys.modules の app.domain.calendar・app.domain.reservations をこの偽物にする
"""
from __future__ import annotations

import sys
import types
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta

from sqlalchemy import select

from app import timeutil
from app.models import CalendarDay, MenuPeriod, Reservation, Tokuben, Worker
from app.serialize import flag_on, fmt_date, js_number


@dataclass
class Ctx:
    cal_map: dict = field(default_factory=dict)
    periods: list = field(default_factory=list)
    tokus: list = field(default_factory=list)


def load_context(db) -> Ctx:
    ctx = Ctx()
    for c in db.scalars(select(CalendarDay)).all():
        ctx.cal_map[c.date.isoformat()] = c.type.strip()
    for p in db.scalars(select(MenuPeriod).order_by(MenuPeriod.seq)).all():
        item = {"id": p.id.strip(), "menu": p.menu.strip(), "name": p.name.strip(), "from": fmt_date(p.start_date),
                "to": fmt_date(p.end_date), "active": flag_on(p.active), "flyerId": p.flyer_file_id}
        if item["id"] and item["menu"] in ("men", "don") and item["from"] and item["to"]:
            ctx.periods.append(item)
    for t in db.scalars(select(Tokuben).order_by(Tokuben.seq)).all():
        item = {"id": t.id.strip(), "date": fmt_date(t.date), "name": t.name.strip(), "price": js_number(t.price),
                "active": flag_on(t.active), "flyerId": t.flyer_file_id}
        if item["id"] and item["date"]:
            ctx.tokus.append(item)
    return ctx


def _dow(ymd: str) -> int:
    return (date.fromisoformat(ymd).weekday() + 1) % 7


def _add(ymd: str, n: int) -> str:
    return (date.fromisoformat(ymd) + timedelta(days=n)).isoformat()


def is_work_saturday(ctx, ymd):
    return ctx.cal_map.get(ymd) == "出勤土曜"


def _off(ctx, ymd):
    return ctx.cal_map.get(ymd) in ("休日", "祝日")


def is_holiday(ctx, ymd):
    w = _dow(ymd)
    return _off(ctx, ymd) or w == 0 or (w == 6 and not is_work_saturday(ctx, ymd))


def _weekday_biz(ctx, ymd):
    w = _dow(ymd)
    return 1 <= w <= 5 and not _off(ctx, ymd)


def prev_weekday_biz(ctx, ymd):
    d = _add(ymd, -1)
    for _ in range(30):
        if _weekday_biz(ctx, d):
            return d
        d = _add(d, -1)
    return d


def early_deadline(ctx, ymd) -> datetime:
    pd = date.fromisoformat(prev_weekday_biz(ctx, ymd))
    return datetime(pd.year, pd.month, pd.day, 8, 0, tzinfo=timeutil.JST)


def days_due_on(ctx, today):
    if not _weekday_biz(ctx, today):
        return []
    out = []
    for i in range(1, 21):
        d = _add(today, i)
        if is_holiday(ctx, d):
            continue
        pd = prev_weekday_biz(ctx, d)
        if pd == today:
            out.append(d)
        elif pd > today:
            break
    return out


def public_periods(ctx, from_ymd):
    return [{k: p[k] for k in ("id", "menu", "name", "from", "to", "flyerId")}
            for p in ctx.periods if p["active"] and p["to"] >= from_ymd]


def public_tokus(ctx, from_ymd):
    return [{k: t[k] for k in ("id", "date", "name", "price", "flyerId")}
            for t in ctx.tokus if t["active"] and t["date"] >= from_ymd]


def list_in_range(db, from_ymd, to_ymd):
    rows = db.scalars(select(Reservation).where(Reservation.date >= date.fromisoformat(from_ymd),
                                                Reservation.date <= date.fromisoformat(to_ymd))
                      .order_by(Reservation.seq)).all()
    return [{"workerCode": r.worker_code.strip(), "workerName": r.worker_name.strip(), "dept": r.dept.strip(),
             "staffType": r.staff_type.strip(), "date": r.date.isoformat(), "orderState": r.order_state.strip(),
             "location": r.location.strip(), "updatedAt": "", "updatedBy": r.updated_by} for r in rows]


def workers_in_order(db):
    rows = db.scalars(select(Worker).order_by(Worker.seq)).all()
    return [{"code": w.code.strip(), "name": w.name.strip(), "dept": w.dept.strip(), "location": w.location.strip(),
             "staffType": w.staff_type.strip()} for w in rows if w.code]


def unique_workers_by_code(workers):
    seen, out = set(), []
    for w in workers:
        if not w["code"] or w["code"] in seen:
            continue
        seen.add(w["code"])
        out.append(w)
    return out


def install(monkeypatch) -> None:
    cal = types.ModuleType("app.domain.calendar")
    for name in ("load_context", "is_holiday", "prev_weekday_biz", "early_deadline", "is_work_saturday", "days_due_on",
                 "public_periods", "public_tokus"):
        setattr(cal, name, globals()[name])
    rez = types.ModuleType("app.domain.reservations")
    for name in ("list_in_range", "workers_in_order", "unique_workers_by_code"):
        setattr(rez, name, globals()[name])
    monkeypatch.setitem(sys.modules, "app.domain.calendar", cal)
    monkeypatch.setitem(sys.modules, "app.domain.reservations", rez)

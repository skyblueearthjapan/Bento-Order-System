"""MenuService.gs の移植（担当 W）: 社内カレンダー・締切・麺丼の受付期間・特弁・権限。

日付は GAS と同じく JST の 'yyyy-MM-dd' 文字列で扱い、比較は辞書順。
担当 M（メール・帳票）もここを呼ぶ（実装仕様 7 章「担当をまたぐ関数」）:
  load_context(db) -> Ctx、is_holiday(ctx, ymd)、prev_weekday_biz(ctx, ymd)、early_deadline(ctx, ymd)、
  is_work_saturday(ctx, ymd)、days_due_on(ctx, ymd)、public_periods(ctx, from_ymd)、public_tokus(ctx, from_ymd)。
受付の判定 is_offered / any_early_offered / has_upcoming / toku_on / period_of も同じ形で使える。
"""
from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal
from typing import Any

from sqlalchemy import select
from sqlalchemy.orm import Session

from app import timeutil
from app.constants import (
    CALENDAR_TYPE_HOLIDAY,
    CALENDAR_TYPE_NATIONAL,
    CALENDAR_TYPE_WORK_SAT,
    EARLY_DEADLINE_HOUR,
    EARLY_MENU_KEYS,
    get_menu_def,
)
from app.models import CalendarDay, MenuPeriod, Tokuben, Worker
from app.serialize import calendar_row, flag_on, fmt_date, fmt_text, js_number, worker_row

# 「設定できる人」を新しく作るときの初期登録（Config.gs INITIAL_ADMIN_USERS）
INITIAL_ADMIN_USERS = (
    ("imaizumi@lineworks-local.info", "今泉", "ON"),
    ("admin-01@lineworks-local.info", "管理者", "ON"),
)

# JS の /^\d{4}-\d{2}-\d{2}$/ と同じ（\d は半角の数字だけ。末尾の改行も許さないので fullmatch で使う）
YMD_RE = re.compile(r"\d{4}-\d{2}-\d{2}", re.ASCII)
_TO_YMD_RE = re.compile(r"(\d{4})-(\d{1,2})-(\d{1,2})", re.ASCII)


# ===== JS（GAS）と同じ値の読み方 =====


def js_str(value: Any) -> str:
    """String(value)。null は 'null'、真偽値は 'true'/'false'、整数の数は小数点を付けない。"""
    if value is None:
        return "null"
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (float, Decimal)):
        if value == value and value not in (math.inf, -math.inf) and value == int(value):
            return str(int(value))
        return str(value)
    if isinstance(value, dict):
        return "[object Object]"
    if isinstance(value, (list, tuple)):
        return ",".join("" if v is None else js_str(v) for v in value)
    return str(value)


def js_truthy(value: Any) -> bool:
    """JS の真偽（''・0・null・NaN・false は偽。空の配列・オブジェクトは真）。"""
    if value is None or value is False:
        return False
    if isinstance(value, bool):
        return True
    if isinstance(value, (int, float, Decimal)):
        return value == value and value != 0
    if isinstance(value, str):
        return value != ""
    return True


def js_or_str(value: Any) -> str:
    """String(v || '')。"""
    return js_str(value) if js_truthy(value) else ""


# ===== 日付ヘルパー（JST の YYYY-MM-DD 文字列） =====


def _parse(ymd: str) -> date | None:
    if not isinstance(ymd, str) or not YMD_RE.fullmatch(ymd):
        return None
    try:
        return date(int(ymd[0:4]), int(ymd[5:7]), int(ymd[8:10]))
    except ValueError:
        return None


def add_days(ymd: str, n: int) -> str:
    """MenuService._addDays。暦に無い日は ValueError（GAS は Invalid Date で例外になる）。"""
    d = _parse(ymd)
    if d is None:
        raise ValueError("日付形式が不正です (YYYY-MM-DD)")
    return (d + timedelta(days=n)).strftime("%Y-%m-%d")


def dow(ymd: str) -> int | None:
    """MenuService._dow（0=日曜 … 6=土曜）。暦に無い日は None（GAS の NaN）。"""
    d = _parse(ymd)
    return None if d is None else (d.weekday() + 1) % 7


def to_ymd(value: Any) -> str:
    """MenuService._toYmd: '/' を '-' にし、1 桁の月日を 0 埋めする。形が違えばそのまま（trim 済み）。"""
    if isinstance(value, datetime):
        return fmt_date(value)
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    s = js_or_str(value).strip().replace("/", "-")
    m = _TO_YMD_RE.fullmatch(s)
    if not m:
        return s
    return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"


# ===== ルール判定に使うデータ =====


@dataclass
class Ctx:
    """MenuService.loadContext() の結果（＋作業員）。

    - cal_map: {'yyyy-MM-dd': {date,type,weekday,note}}（SheetService.getCalendar の形）
    - periods: getPeriods の形（id・menu・name・from・to・active(bool)・flyerId・flyerName）
    - tokus: getTokus の形（id・date・name・price・active(bool)・flyerId・flyerName）
    - workers: getWorkers の形（code・name・dept・location・staffType。シートの行の順）
    - existing: api_applyPatch が足す {code_date: 予約}（None なら validate_change が自分で読む）
    """

    cal_map: dict[str, dict]
    periods: list[dict]
    tokus: list[dict]
    workers: list[dict]
    existing: dict[str, dict | None] | None = field(default=None)


def read_workers(db: Session) -> list[dict]:
    """SheetService.getWorkers: 行の順に、コードが空でない行。"""
    rows = db.execute(select(Worker).order_by(Worker.seq)).scalars()
    return [worker_row(w) for w in rows if fmt_text(w.code)]


def read_calendar(db: Session) -> list[dict]:
    """SheetService.getCalendar（日付が主キーなので日付の順）。"""
    rows = db.execute(select(CalendarDay).order_by(CalendarDay.date)).scalars()
    return [calendar_row(c) for c in rows if c.date is not None]


def read_periods(db: Session) -> list[dict]:
    """MenuService.getPeriods。"""
    out = []
    for r in db.execute(select(MenuPeriod).order_by(MenuPeriod.seq)).scalars():
        p = {
            "id": fmt_text(r.id).strip(),
            "menu": fmt_text(r.menu).strip(),
            "name": fmt_text(r.name).strip(),
            "from": to_ymd(r.start_date),
            "to": to_ymd(r.end_date),
            "active": flag_on(r.active),
            "flyerId": fmt_text(r.flyer_file_id).strip(),
            "flyerName": fmt_text(r.flyer_file_name).strip(),
        }
        if p["id"] and p["menu"] in ("men", "don") and p["from"] and p["to"]:
            out.append(p)
    return out


def read_tokus(db: Session) -> list[dict]:
    """MenuService.getTokus。"""
    out = []
    for r in db.execute(select(Tokuben).order_by(Tokuben.seq)).scalars():
        t = {
            "id": fmt_text(r.id).strip(),
            "date": to_ymd(r.date),
            "name": fmt_text(r.name).strip(),
            "price": js_number(r.price),
            "active": flag_on(r.active),
            "flyerId": fmt_text(r.flyer_file_id).strip(),
            "flyerName": fmt_text(r.flyer_file_name).strip(),
        }
        if t["id"] and t["date"]:
            out.append(t)
    return out


def calendar_map(db: Session) -> dict[str, dict]:
    """MenuService.getCalendarMap。"""
    return {c["date"]: c for c in read_calendar(db)}


def load_context(db: Session) -> Ctx:
    """ルール判定に必要なデータを 1 回で読む（workers・calendar・menu_periods・tokuben）。"""
    return Ctx(cal_map=calendar_map(db), periods=read_periods(db), tokus=read_tokus(db), workers=read_workers(db))


def worker_by_code(workers: list[dict], code: Any) -> dict | None:
    """SheetService.getWorkerByCode: 同じコードが複数行あれば最初の行。"""
    target = js_str(code)
    for w in workers:
        if w["code"] == target:
            return w
    return None


def workers_map(workers: list[dict]) -> dict[str, dict]:
    """SheetService.getWorkersMap: 同じコードが複数行あれば最後の行。"""
    return {w["code"]: w for w in workers}


# ===== 社内カレンダー =====


def _cal(ctx_or_map: Ctx | dict) -> dict[str, dict]:
    return ctx_or_map.cal_map if isinstance(ctx_or_map, Ctx) else ctx_or_map


def is_work_saturday(ctx: Ctx | dict, ymd: str) -> bool:
    """MenuService.isWorkSat。"""
    c = _cal(ctx).get(ymd)
    return bool(c and c["type"] == CALENDAR_TYPE_WORK_SAT)


def is_off_master(ctx: Ctx | dict, ymd: str) -> bool:
    c = _cal(ctx).get(ymd)
    return bool(c and c["type"] in (CALENDAR_TYPE_HOLIDAY, CALENDAR_TYPE_NATIONAL))


def is_holiday(ctx: Ctx | dict, ymd: str) -> bool:
    """休日（注文できない日）か: マスタの休日・祝日、日曜、出勤土曜以外の土曜。"""
    w = dow(ymd)
    if is_off_master(ctx, ymd):
        return True
    if w == 0:
        return True
    if w == 6 and not is_work_saturday(ctx, ymd):
        return True
    return False


def is_weekday_biz(ctx: Ctx | dict, ymd: str) -> bool:
    """平日の営業日か（月〜金で休日・祝日でない）。出勤土曜は含めない。"""
    w = dow(ymd)
    return w is not None and 1 <= w <= 5 and not is_off_master(ctx, ymd)


def prev_weekday_biz(ctx: Ctx | dict, ymd: str) -> str:
    """前の平日。30 日さかのぼって見つからなければ 31 日前を返す（GAS と同じ打ち切り）。"""
    d = add_days(ymd, -1)
    for _ in range(30):
        if is_weekday_biz(ctx, d):
            return d
        d = add_days(d, -1)
    return d


def early_deadline(ctx: Ctx | dict, ymd: str) -> datetime:
    """麺・丼・特弁の締切: 前の平日の 8:00（日本時間・時差付き）。"""
    pd = _parse(prev_weekday_biz(ctx, ymd))
    return datetime(pd.year, pd.month, pd.day, EARLY_DEADLINE_HOUR, 0, 0, tzinfo=timeutil.JST)


def days_due_on(ctx: Ctx | dict, ymd: str) -> list[str]:
    """本日 8:00 が締切になる日（= 本日の朝メールで注文する日）の一覧。"""
    if not is_weekday_biz(ctx, ymd):
        return []
    out = []
    for i in range(1, 21):
        d = add_days(ymd, i)
        if is_holiday(ctx, d):
            continue
        pd = prev_weekday_biz(ctx, d)
        if pd == ymd:
            out.append(d)
        elif pd > ymd:
            break
    return out


# ===== 麺・丼の受付期間・特弁 =====


def period_of(key: str, ymd: str, ctx: Ctx) -> dict | None:
    for p in ctx.periods:
        if p["active"] and p["menu"] == key and p["from"] <= ymd <= p["to"]:
            return p
    return None


def toku_on(ymd: str, ctx: Ctx) -> dict | None:
    for t in ctx.tokus:
        if t["active"] and t["date"] == ymd:
            return t
    return None


def is_early(key: Any) -> bool:
    return key in EARLY_MENU_KEYS


def is_offered(key: Any, ymd: str, ctx: Ctx) -> bool:
    """そのメニューをその日に受け付けているか（締切は見ない）。"""
    d = get_menu_def(key) if isinstance(key, str) else None
    if not d:
        return False
    if d["kind"] == "always":
        return True
    if d["kind"] == "day":
        return toku_on(ymd, ctx) is not None
    return period_of(key, ymd, ctx) is not None


def any_early_offered(ymd: str, ctx: Ctx) -> bool:
    return any(is_offered(k, ymd, ctx) for k in EARLY_MENU_KEYS)


def has_upcoming(today_ymd: str, ctx: Ctx) -> bool:
    """今日以降に有効な麺・丼の期間か特弁が 1 つでもあるか。"""
    return any(p["active"] and p["to"] >= today_ymd for p in ctx.periods) or any(
        t["active"] and t["date"] >= today_ymd for t in ctx.tokus
    )


def public_periods(ctx: Ctx, from_ymd: str) -> list[dict]:
    """画面へ渡す形（有効で、終了日が from 以降）。"""
    return [
        {"id": p["id"], "menu": p["menu"], "name": p["name"], "from": p["from"], "to": p["to"], "flyerId": p["flyerId"]}
        for p in ctx.periods
        if p["active"] and p["to"] >= from_ymd
    ]


def public_tokus(ctx: Ctx, from_ymd: str) -> list[dict]:
    return [
        {"id": t["id"], "date": t["date"], "name": t["name"], "price": t["price"], "flyerId": t["flyerId"]}
        for t in ctx.tokus
        if t["active"] and t["date"] >= from_ymd
    ]


def menu_label(key: Any) -> str:
    """getMenuDef(k).label（無ければキーそのもの）。"""
    d = get_menu_def(key) if isinstance(key, str) else None
    return d["label"] if d else js_str(key)


# ===== 設定できる人 =====


def ensure_admin_users(db: Session) -> None:
    """MenuService._ensureAdminSheet: 一覧が空なら初期の 2 人を入れる（SheetService.initSheets から呼ばれる）。

    GAS はシートを作ったとき（最初の 1 回）だけ入れる。VPS では kv の印（KV_ADMIN_USERS_SEEDED）が無く、かつ
    表が空のときだけ入れ、入れたら印を立てる（移行ツールも印を立てる）。印があれば表が空でも入れ直さない。
    """
    from app.constants import KV_ADMIN_USERS_SEEDED
    from app.domain import store
    from app.models import AdminUser

    def seeded_or_not_empty() -> bool:
        return (store.kv_get(db, KV_ADMIN_USERS_SEEDED) is not None
                or db.scalar(select(AdminUser.seq).limit(1)) is not None)

    if seeded_or_not_empty():
        return
    # 同時に 2 つが入れないように、取ってから確かめ直す（GAS の api_bootstrap の tryLock(5000) と同じ文）
    store.report_lock(db, timeout_seconds=5, busy_message=store.LOCK_BUSY_BOOTSTRAP)
    if seeded_or_not_empty():
        return
    for email, name, active in INITIAL_ADMIN_USERS:
        db.add(AdminUser(email=email, name=name, active=active))
    db.flush()
    store.kv_set(db, KV_ADMIN_USERS_SEEDED, timeutil.now_jst().strftime("%Y-%m-%d %H:%M:%S"))


def is_admin(db: Session, email: str, settings: Any = None) -> bool:
    """MenuService.isAdmin（＋BOOTSTRAP_ADMINS。実装仕様 4 章）。"""
    from app.auth import is_admin as _is_admin

    return _is_admin(db, email, settings)

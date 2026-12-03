"""Code.gs と SheetService.gs（予約・作業員・お知らせ・操作ログ）の移植（担当 W）。

公開する関数（register.py が登録する）: api_bootstrap、api_apply_patch、api_get_reservations_in_range。
担当 M も使う: list_in_range(db, from_ymd, to_ymd)、workers_in_order(db)、unique_workers_by_code(workers)。

GAS の DocumentLock の代わりに store.report_lock（全体の advisory lock）を保存の間だけ持つ。
1 件ずつ savepoint で反映し、1 件の失敗で他の件を巻き戻さない（GAS と同じ）。
"""
from __future__ import annotations

import logging
from datetime import date, timedelta
from typing import Any

from sqlalchemy import select
from sqlalchemy.orm import Session

from app import timeutil
from app.constants import (
    DEADLINE_HOUR,
    DEFAULT_NOTICE,
    DEFAULT_WARNING,
    EARLY_DEADLINE_HOUR,
    MONTH_START_DAY,
    RESERVATION_WINDOW_DAYS,
    SATURDAY_DEADLINE_HOUR,
    menu_defs,
)
from app.domain import calendar as cal
from app.domain import store
from app.domain.calendar import js_str, js_truthy
from app.models import Notice, OperationLog, Reservation
from app.rpc import RpcError
from app.serialize import flag_on, fmt_date, fmt_datetime, fmt_text, parse_ymd, reservation_row

log = logging.getLogger(__name__)

# api_applyPatch の歯止め（GAS には無い。VPS で足した文）
MAX_CHANGES_PER_CALL = 200
ERR_TOO_MANY_CHANGES = "一度に保存できるのは200件までです。"
ERR_WORKER_NOT_FOUND = "作業員が見つかりません。"  # AdminApi.gs api_admin_fixReservation と同じ文
ERR_SAVE_FAILED = "保存できませんでした。時間をおいてもう一度お試しください。"


# ===== 作業員 =====


def workers_in_order(db: Session) -> list[dict]:
    """SheetService.getWorkers: workers_cache の行の順（同じコードが複数行あればそのまま）。"""
    return cal.read_workers(db)


def unique_workers_by_code(workers: list[dict]) -> list[dict]:
    """ReportService._uniqueWorkersByCode: 作業員コードごとに先頭の行だけ（コードが空の行は除く）。"""
    seen: set[str] = set()
    out = []
    for w in workers:
        code = w.get("code")
        if not code or code in seen:
            continue
        seen.add(code)
        out.append(w)
    return out


# ===== 予約 =====


def _ymd_or_none(value: str) -> date | None:
    try:
        return parse_ymd(value)
    except ValueError:
        return None


def list_in_range(db: Session, from_ymd: Any, to_ymd: Any) -> list[dict]:
    """SheetService.getReservationsInRange: from ≦ 日付 ≦ to（'yyyy-MM-dd' の辞書順）の予約を行の順に。

    '0000-00-00'・'9999-99-99' のような日付でない端も GAS と同じく文字の比較で扱う。文字でない端は 0 件（JS の比較が偽）。
    """
    if not isinstance(from_ymd, str) or not isinstance(to_ymd, str):
        return []
    stmt = select(Reservation).order_by(Reservation.seq)
    lo, hi = _ymd_or_none(from_ymd), _ymd_or_none(to_ymd)
    if lo is not None:
        stmt = stmt.where(Reservation.date >= lo)
    if hi is not None:
        stmt = stmt.where(Reservation.date <= hi)
    out = []
    for r in db.execute(stmt).scalars():
        row = reservation_row(r)
        if row["workerCode"].strip() and row["date"] and from_ymd <= row["date"] <= to_ymd:
            row["workerCode"] = row["workerCode"].strip()
            out.append(row)
    return out


def _find_reservation(db: Session, worker_code: str, ymd: str) -> Reservation | None:
    d = parse_ymd(ymd)
    return db.get(Reservation, (worker_code, d))


def upsert_reservation(db: Session, change: dict, ctx: cal.Ctx, email: str) -> dict | None:
    """SheetService.upsertReservation。取消（注文状態が空）は行の削除で None を返す。

    部署・スタッフ種類は作業員マスタから引き直す（getWorkerByCode = 同じコードの最初の行）。
    名前が空なら、更新のときは名前を変えない。新しい行は seq を末尾にする。
    """
    worker_code = js_str(change.get("workerCode"))
    ymd = js_str(change.get("date"))
    existing = _find_reservation(db, worker_code, ymd)
    now = timeutil.now_jst()

    order_state = change.get("orderState")
    if not js_truthy(order_state):
        if existing is not None:
            db.delete(existing)
            db.flush()
        return None

    worker = cal.worker_by_code(ctx.workers, change.get("workerCode"))
    dept = worker["dept"] if worker else ""
    staff_type = worker["staffType"] if worker else ""
    name = change.get("workerName")
    location = js_str(change.get("location")) if js_truthy(change.get("location")) else ""

    if existing is not None:
        existing.order_state = order_state
        existing.location = location
        existing.updated_at = now
        existing.updated_by = email
        if js_truthy(name):
            existing.worker_name = js_str(name)
        existing.dept = dept
        existing.staff_type = staff_type
    else:
        db.add(Reservation(
            worker_code=worker_code,
            worker_name=js_str(name) if js_truthy(name) else "",
            dept=dept,
            staff_type=staff_type,
            date=parse_ymd(ymd),
            order_state=order_state,
            location=location,
            updated_at=now,
            updated_by=email,
            seq=store.next_seq(db, Reservation),
        ))
    db.flush()

    return {
        "workerCode": change.get("workerCode"),
        "workerName": name if js_truthy(name) else "",
        "dept": dept,
        "staffType": staff_type,
        "date": change.get("date"),
        "orderState": order_state,
        "location": change.get("location") if js_truthy(change.get("location")) else "",
        "updatedAt": fmt_datetime(now),
        "updatedBy": email,
    }


def log_operation(db: Session, action: str, data: dict, email: str) -> None:
    """Code.gs logOperation_: operation_log に 1 行足す。失敗しても呼び出し元は止めない。"""
    try:
        with db.begin_nested():
            raw_date = data.get("date")
            db.add(OperationLog(
                at=timeutil.now_jst(),
                user_email=email,
                action=action,
                worker_code=js_str(data.get("workerCode")) if js_truthy(data.get("workerCode")) else "",
                date=parse_ymd(raw_date) if js_truthy(raw_date) else None,
                order_state=js_str(data.get("orderState")) if js_truthy(data.get("orderState")) else "",
                location=js_str(data.get("location")) if js_truthy(data.get("location")) else "",
            ))
            db.flush()
    except Exception as exc:  # noqa: BLE001 - GAS と同じく記録の失敗は無視する
        log.warning("logOperation_ error: %s", exc)


# ===== お知らせ =====


def get_notice(db: Session) -> dict:
    """SheetService.getNotice: 有効（ON）で期限内の行。同じ種別は後の行が勝つ。"""
    result = {"notice": "", "warning": ""}
    today = timeutil.today_str()
    for r in db.execute(select(Notice).order_by(Notice.seq)).scalars():
        kind = fmt_text(r.type).strip()
        content = fmt_text(r.content).strip()
        expire = fmt_date(r.expires)
        if not flag_on(r.active):
            continue
        if expire and expire < today:
            continue
        if kind == "notice":
            result["notice"] = content
        if kind == "warning":
            result["warning"] = content
    return result


# ===== 公開 API =====


def api_bootstrap(ctx) -> dict:
    """Code.gs api_bootstrap: 初回ロード時の一括データ。"""
    db = ctx.db
    cal.ensure_admin_users(db)  # SheetService.initSheets（admin_users が空なら初期の 2 人）

    now = timeutil.now_jst()
    today = now.date()
    today_str = today.strftime("%Y-%m-%d")
    from_str = (today - timedelta(days=45)).strftime("%Y-%m-%d")
    to_str = (today + timedelta(days=45)).strftime("%Y-%m-%d")

    workers = cal.read_workers(db)
    calendar = cal.read_calendar(db)
    reservations = list_in_range(db, from_str, to_str)
    notice = get_notice(db)
    menu_ctx = cal.load_context(db)
    month_start = today.replace(day=1).strftime("%Y-%m-%d")
    email = ctx.user.email

    return {
        "workers": workers,
        "calendar": calendar,
        "reservations": reservations,
        "notice": notice["notice"] or DEFAULT_NOTICE,
        "warning": notice["warning"] or DEFAULT_WARNING,
        "rules": {
            "deadlineHour": DEADLINE_HOUR,
            "satDeadlineHour": SATURDAY_DEADLINE_HOUR,
            "earlyDeadlineHour": EARLY_DEADLINE_HOUR,
            "reservationWindowDays": RESERVATION_WINDOW_DAYS,
            "monthStartDay": MONTH_START_DAY,
        },
        "menus": menu_defs(),
        "menuPeriods": cal.public_periods(menu_ctx, month_start),
        "tokus": cal.public_tokus(menu_ctx, month_start),
        "isAdmin": ctx.is_admin,
        "adminUrl": ctx.settings.admin_url,
        "currentUser": {"email": email, "name": ""},
        "today": today_str,
    }


def _reservation_map_for_changes(db: Session, changes: list) -> dict[str, dict | None]:
    """Code.gs _reservationMapForChanges_: 変更の日付の範囲の予約を {code_date: 予約} で。"""
    dates = sorted(js_str(c.get("date")) for c in changes if isinstance(c, dict) and js_truthy(c.get("date")))
    if not dates:
        return {}
    return {r["workerCode"] + "_" + r["date"]: r for r in list_in_range(db, dates[0], dates[-1])}


def _is_unknown_new_worker(db: Session, change: dict, vctx: cal.Ctx) -> bool:
    """作業員マスタに無いコードで、DB に予約が 1 件も無い人の新しい予約を作る変更か。

    既存の予約がある人の変更・取消は通す（退職して作業員マスタから外れた人の取消を止めない）。
    """
    if not js_truthy(change.get("orderState")):
        return False
    if cal.worker_by_code(vctx.workers, change.get("workerCode")) is not None:
        return False
    code = js_str(change.get("workerCode"))
    return db.scalar(select(Reservation.worker_code).where(Reservation.worker_code == code).limit(1)) is None


def api_apply_patch(ctx, changes=None) -> list[dict]:
    """Code.gs api_applyPatch: 予約変更の一括保存。

    戻り値は 1 件ずつ [{success, workerCode, date, row, error, permanent, current}]（成功の件は GAS と同じく
    success・workerCode・date・row・error の 5 つ）。失敗の current はサーバーに残っている予約（無ければ None）。
    """
    db = ctx.db
    if isinstance(changes, list) and len(changes) > MAX_CHANGES_PER_CALL:
        raise RpcError(ERR_TOO_MANY_CHANGES)
    store.report_lock(db, busy_message=store.LOCK_BUSY_APPLY_PATCH)
    if not isinstance(changes, list) or len(changes) == 0:
        return []
    log.info("api_applyPatch: %d changes", len(changes))

    from app.domain.validation import validate_change

    vctx = cal.load_context(db)
    vctx.existing = _reservation_map_for_changes(db, changes)
    email = ctx.user.email

    results = []
    for change in changes:
        c = change if isinstance(change, dict) else {}
        key = js_str(c.get("workerCode")) + "_" + js_str(c.get("date"))
        try:
            v = validate_change(change, vctx, db)
            if not v["valid"]:
                results.append({
                    "success": False, "workerCode": c.get("workerCode"), "date": c.get("date"), "row": None,
                    "error": v["message"], "permanent": v["permanent"], "current": vctx.existing.get(key),
                })
                continue
            if _is_unknown_new_worker(db, c, vctx):
                results.append({
                    "success": False, "workerCode": c.get("workerCode"), "date": c.get("date"), "row": None,
                    "error": ERR_WORKER_NOT_FOUND, "permanent": True, "current": vctx.existing.get(key),
                })
                continue
            with db.begin_nested():
                row = upsert_reservation(db, c, vctx, email)
            vctx.existing[key] = row
            log_operation(db, "upsert", c, email)
            results.append({"success": True, "workerCode": c.get("workerCode"), "date": c.get("date"), "row": row,
                            "error": None})
        except Exception as exc:  # noqa: BLE001 - GAS と同じく 1 件の失敗は permanent:false で返す
            # 業務エラーの文はそのまま、ほかの例外の中身は利用者に見せずログにだけ残す
            log.warning("applyPatch row error: %r", exc)
            results.append({
                "success": False, "workerCode": c.get("workerCode"), "date": c.get("date"), "row": None,
                "error": exc.message if isinstance(exc, RpcError) else ERR_SAVE_FAILED, "permanent": False,
                "current": vctx.existing.get(key),
            })
    return results


def api_get_reservations_in_range(ctx, from_date=None, to_date=None) -> list[dict]:
    """Code.gs api_getReservationsInRange（手動リフレッシュ用。画面からは未使用）。"""
    return list_in_range(ctx.db, from_date, to_date)


__all__ = [
    "api_apply_patch",
    "api_bootstrap",
    "api_get_reservations_in_range",
    "get_notice",
    "list_in_range",
    "log_operation",
    "unique_workers_by_code",
    "upsert_reservation",
    "workers_in_order",
]

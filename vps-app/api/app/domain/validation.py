"""Validation.gs の移植（担当 W）。判定の順とエラー文は GAS と 1 字も変えない。

戻り値は GAS と同じ {valid, message, permanent}。permanent=True は「何度送っても通らない」変更。
時刻は timeutil.now_jst()（日本時間）。日付の比較は 'yyyy-MM-dd' 文字列の辞書順。
"""
from __future__ import annotations

from typing import Any

from sqlalchemy.orm import Session

from app import timeutil
from app.constants import (
    DEADLINE_HOUR,
    LOCATION_HONSHA,
    LOCATION_SHIN,
    MENU_KEYS,
    RESERVATION_WINDOW_DAYS,
    SATURDAY_DEADLINE_HOUR,
)
from app.domain import calendar as cal
from app.domain.calendar import YMD_RE, js_str, js_truthy


def _ng(message: str, permanent: bool) -> dict:
    return {"valid": False, "message": message, "permanent": bool(permanent)}


def _ok() -> dict:
    return {"valid": True, "message": "", "permanent": False}


def _get(change: Any, key: str) -> Any:
    return change.get(key) if isinstance(change, dict) else None


def validate_change(change: Any, ctx: cal.Ctx | None = None, db: Session | None = None) -> dict:
    """予約変更の検証（Validation.validateChange）。

    ctx は calendar.load_context(db) の結果。ctx.existing（{code_date: 予約}）が無ければ db から自分で読む。
    """
    if not js_truthy(change):
        return _ng("変更データが空です", True)
    worker_code = _get(change, "workerCode")
    if not js_truthy(worker_code):
        return _ng("作業員コードが必要です", True)
    raw_date = _get(change, "date")
    if not js_truthy(raw_date) or not YMD_RE.fullmatch(js_str(raw_date)):
        return _ng("日付形式が不正です (YYYY-MM-DD)", True)
    order_state = _get(change, "orderState")
    nxt = order_state if js_truthy(order_state) else ""
    if nxt != "" and nxt not in MENU_KEYS:
        return _ng("注文状態が不正です: " + js_str(nxt), True)
    location = _get(change, "location")
    if js_truthy(location) and location != LOCATION_SHIN and location != LOCATION_HONSHA:
        return _ng("配達拠点が不正です: " + js_str(location), True)

    if ctx is None:
        ctx = cal.load_context(db)
    now = timeutil.now_jst()
    today = now.strftime("%Y-%m-%d")
    date = js_str(raw_date)

    # 過去日（今日より前）への変更は拒否
    if date < today:
        return _ng("過去の日付は変更できません", True)
    # 予約できるのは本日から2週間まで
    if date > cal.add_days(today, RESERVATION_WINDOW_DAYS):
        return _ng("予約できるのは2週間先までです", True)
    # 休日に注文は入れられない（取消は通す）
    if nxt != "" and cal.is_holiday(ctx, date):
        return _ng("休日は注文できません", True)

    key = js_str(worker_code) + "_" + date
    if ctx.existing is not None:
        existing = ctx.existing.get(key)
    else:
        # 呼び出し元が渡していなくても、締切後の変更制限が効くように自分で読む
        from app.domain.reservations import list_in_range

        existing = next((r for r in list_in_range(db, date, date) if r["workerCode"] == js_str(worker_code)), None)
    prev = (existing.get("orderState") or "") if existing else ""
    location_changed = False
    if existing and js_truthy(location) and cal.is_early(prev):
        # 保存済みの拠点が空なら、作業員マスタの拠点と比べる
        cur_loc = existing.get("location")
        if not cur_loc:
            w = cal.worker_by_code(ctx.workers, worker_code)
            cur_loc = w["location"] if w else ""
        location_changed = bool(cur_loc) and location != cur_loc

    # 当日分は8時以降は変更不可（弁当・おかずのみの締切）
    if date == today and now.hour >= DEADLINE_HOUR:
        return _ng("当日分の締切(AM8:00)を過ぎています", True)
    # 出勤土曜分は前日金曜15時以降は変更不可
    if cal.is_work_saturday(ctx, date):
        fri = cal.add_days(date, -1)
        if today > fri or (today == fri and now.hour >= SATURDAY_DEADLINE_HOUR):
            return _ng("出勤土曜分の締切(前日金曜15:00)を過ぎています", True)

    # 麺・丼・特弁: 前の平日の朝8:00が締切。締切後は追加も変更・取消もできない
    deadline = cal.early_deadline(ctx, date)
    if prev and cal.is_early(prev) and (prev != nxt or location_changed) and now >= deadline:
        return _ng(cal.menu_label(prev) + "は西原屋さんへ注文済みのため変更できません（締切: 前の平日の朝8:00）", True)
    # 同じメニューのまま（拠点だけの変更など）は受付の確認をしない。期間変更で残した予約も通す
    if nxt and cal.is_early(nxt) and prev != nxt:
        if not cal.is_offered(nxt, date, ctx):
            return _ng(cal.menu_label(nxt) + "はこの日は受付していません", True)
        if prev != nxt and now >= deadline:
            return _ng(cal.menu_label(nxt) + "の締切（前の平日の朝8:00）を過ぎています", True)
    return _ok()


def validate_admin_fix(change: Any, ctx: cal.Ctx | None = None, db: Session | None = None) -> dict:
    """総務による締切後の修正の検証（Validation.validateAdminFix。締切は見ない）。"""
    if not js_truthy(change) or not js_truthy(_get(change, "workerCode")):
        return _ng("名前を選んでください", True)
    raw_date = _get(change, "date")
    if not js_truthy(raw_date) or not YMD_RE.fullmatch(js_str(raw_date)):
        return _ng("日付形式が不正です", True)
    order_state = _get(change, "orderState")
    nxt = order_state if js_truthy(order_state) else ""
    if nxt != "" and nxt not in MENU_KEYS:
        return _ng("注文状態が不正です: " + js_str(nxt), True)
    if ctx is None:
        ctx = cal.load_context(db)
    date = js_str(raw_date)
    if nxt != "" and cal.is_holiday(ctx, date):
        return _ng("休日は注文できません", True)
    if nxt != "" and not cal.is_offered(nxt, date, ctx):
        return _ng(cal.menu_label(nxt) + "はこの日は受付していません", True)
    return _ok()

"""スタッフ状況ダッシュボード向けの読み取り専用の入口（2026-12-16 今泉オーナーの決定）。

取り決め: office-toolset/-inout-board/docs/staff-dashboard/02-internal-api-spec.md

GET /api/internal/today?date=YYYY-MM-DD
Authorization: Bearer <DASHBOARD_READ_TOKEN>

- 合言葉が未設定なら 404（入口が無いのと同じ）。違えば 401。比べるのは hmac.compare_digest。
- 通り道は VPS の中だけ（docker ネットワーク office-dash）。web（nginx）は /api/internal/ を 404 にする。
  念のため、nginx を通ってきた要求（X-Forwarded-For・CF-Connecting-IP 付き）もここで 404 にする。
- ログインのセッション・Origin の確認は通さない。読むだけ（DB にもシートにも書かない）。
- 返すのはその日の注文（取消は行が消えるので出ない）。更新者のメール・操作ログは返さない。
"""
from __future__ import annotations

import hmac
import logging
import re
from datetime import date, datetime

from fastapi import APIRouter, Depends, Request
from fastapi.responses import Response
from sqlalchemy import select
from sqlalchemy.orm import Session

from app import rpc, timeutil
from app.config import Settings, get_settings
from app.constants import MENU_KEYS
from app.db import get_db
from app.models import Reservation

log = logging.getLogger(__name__)

router = APIRouter()

_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
# 当日分の日次メール（dailyReportJob）を送る時刻。これ以降は当日分が確定している
CONFIRM_HOUR, CONFIRM_MINUTE = 8, 5
_PROXY_HEADERS = ("x-forwarded-for", "cf-connecting-ip", "x-real-ip")


def _not_found() -> Response:
    return rpc.json_response({"ok": False, "error": "not found"}, 404)


def _confirmed(day: date, now: datetime) -> bool:
    """当日分が締まって確定したか。過去の日は true、先の日は false、今日は 8:05 以降なら true。"""
    today = now.date()
    if day != today:
        return day < today
    return (now.hour, now.minute) >= (CONFIRM_HOUR, CONFIRM_MINUTE)


@router.get("/api/internal/today", include_in_schema=False)
def internal_today(
    request: Request,
    db: Session = Depends(get_db),
    settings: Settings = Depends(get_settings),
) -> Response:
    token = settings.dashboard_read_token
    if not token or any(h in request.headers for h in _PROXY_HEADERS):
        return _not_found()
    auth = request.headers.get("authorization", "")
    scheme, _, given = auth.partition(" ")
    if scheme.lower() != "bearer" or not hmac.compare_digest(given.strip().encode(), token.encode()):
        return rpc.json_response({"ok": False, "error": "unauthorized"}, 401)

    now = timeutil.now_jst()
    raw = request.query_params.get("date")
    if raw is None or raw == "":
        day = now.date()
    else:
        try:
            if not _DATE_RE.match(raw):
                raise ValueError
            day = date.fromisoformat(raw)
        except ValueError:
            return rpc.json_response({"ok": False, "error": "date は YYYY-MM-DD で指定してください"}, 400)

    rows = db.execute(
        select(Reservation).where(Reservation.date == day, Reservation.order_state.in_(MENU_KEYS))
        .order_by(Reservation.worker_code)
    ).scalars().all()
    items = [
        {
            "workerCode": r.worker_code,
            "workerName": r.worker_name,
            "dept": r.dept,
            "staffType": r.staff_type,
            "location": r.location,
            "orderState": r.order_state,
        }
        for r in rows
    ]
    log.info("internal today: date=%s items=%d", day.isoformat(), len(items))
    return rpc.json_response({
        "app": "bento",
        "date": day.isoformat(),
        "generatedAt": now.replace(microsecond=0).isoformat(),
        "confirmed": _confirmed(day, now),
        "items": items,
    })

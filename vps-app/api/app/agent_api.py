"""社内ポータル「おてつだい窓口」から呼ぶ入口（2026-12-23 今泉オーナーの決定）。

共通の型: office-staff-dashboard/docs/ai-assistant/plan.md 2 章。窓口向けの説明: vps-app/docs/agent-api.md。

- GET  /api/agent/options                 人・部署・メニュー・拠点・今日から 14 日の受付と締切
- GET  /api/agent/orders?workerCode=…     その人の注文（既定は今日から 14 日先まで）
- POST /api/agent/order   {workerCode, date, orderState, location?, expectOrderState?, dryRun?}   注文・変更
- POST /api/agent/cancel  {workerCode, date, expectOrderState?, dryRun?}                          取消

決まり
- `Authorization: Bearer <AGENT_API_TOKEN>`。未設定なら 404、違えば 401（hmac.compare_digest）。
- 通り道は VPS の中（office-dash）だけ。nginx は /api/agent/ を 404 にし、nginx を通った要求（X-Forwarded-For など付き）も 404。
- 人は workerCode（作業員マスタ）で決める。名前のあいまい一致では書かない。
- 押した人は X-Agent-User（ポータルのログインのメール）。予約の「更新者」と操作ログに「窓口:<メール>」で残す。
- POST は JSON だけ（415）、16 KB まで（413）、知らない項目は 400。dryRun 以外は X-Idempotency-Key が必須。
- 検査と書き込みは画面の保存（api_applyPatch）と同じ: 全体の lock・validate_change・upsert_reservation・log_operation。
- 返事は成功 {ok:true, message, id}、失敗 {ok:false, error, field?}。400 入力・締切、409 先に変わった（同じキーを処理中なら pending: true）、503 混雑。
"""
from __future__ import annotations

import hmac
import json
import logging
import re
import urllib.parse
from datetime import date, datetime
from typing import Any

from fastapi import APIRouter, Depends, Request
from fastapi.responses import Response
from sqlalchemy.exc import IntegrityError
from sqlalchemy.orm import Session

from app import rpc, timeutil
from app.config import Settings, get_settings
from app.constants import (
    DEADLINE_HOUR,
    LOCATION_HONSHA,
    LOCATION_SHIN,
    MENU_KEYS,
    RESERVATION_WINDOW_DAYS,
    SATURDAY_DEADLINE_HOUR,
    get_menu_def,
    menu_defs,
)
from app.db import get_db
from app.domain import calendar as cal
from app.domain import store
from app.domain.reservations import (
    _find_reservation,
    list_in_range,
    log_operation,
    unique_workers_by_code,
    upsert_reservation,
)
from app.domain.validation import validate_change
from app.models import IdempotencyKey

log = logging.getLogger(__name__)

router = APIRouter()

BODY_LIMIT = 16 * 1024
USER_MAX = 64
KEY_MAX = 128
RANGE_MAX_DAYS = 62
IDEM_SCOPE = "agent"  # idempotency_keys.user_email に入れる（画面のキーと混ざらない）
RECORD_PREFIX = "窓口:"
LOCATIONS = (LOCATION_SHIN, LOCATION_HONSHA)
ORDER_KEYS = frozenset({"workerCode", "date", "orderState", "location", "expectOrderState", "dryRun"})
CANCEL_KEYS = frozenset({"workerCode", "date", "expectOrderState", "dryRun"})
WEEKDAYS = "月火水木金土日"
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_USER_BAD_RE = re.compile(r"[^\w.@\-]")
_PROXY_HEADERS = ("x-forwarded-for", "cf-connecting-ip", "x-real-ip")

ERR_BUSY = "混み合っています。少し待ってから、もう一度お試しください。"


class AgentError(Exception):
    def __init__(self, message: str, status: int = 400, **extra: Any):
        super().__init__(message)
        self.message, self.status, self.extra = message, status, extra


def _fail(exc: AgentError) -> Response:
    return rpc.json_response({"ok": False, "error": exc.message, **exc.extra}, exc.status)


def _check_auth(request: Request, settings: Settings) -> Response | None:
    token = settings.agent_api_token
    if not token or any(h in request.headers for h in _PROXY_HEADERS):
        return rpc.json_response({"ok": False, "error": "見つかりません。"}, 404)
    value = request.headers.get("authorization", "")
    given = value[7:].strip() if value[:7].lower() == "bearer " else ""
    if not given or not hmac.compare_digest(given.encode("utf-8"), token.encode("utf-8")):
        return rpc.json_response({"ok": False, "error": "合言葉が違います。"}, 401)
    return None


def agent_user(request: Request) -> str:
    """X-Agent-User → 記録に書ける形（URL の形をほどき、文字・数字・. @ _ - 以外は _。64 字まで。無ければ -）。"""
    raw = urllib.parse.unquote(request.headers.get("x-agent-user", "")[: USER_MAX * 12], errors="replace")
    return _USER_BAD_RE.sub("_", raw.strip())[:USER_MAX] or "-"


# ===== 日付と締切 =====


def _md(ymd: str) -> str:
    d = date.fromisoformat(ymd)
    return f"{d.month}/{d.day}({WEEKDAYS[d.weekday()]})"


def _hm(moment: datetime) -> str:
    return moment.strftime("%Y-%m-%d %H:%M")


def deadline_of(ctx: cal.Ctx, key: str, ymd: str) -> datetime:
    """そのメニューのその日の締切（validate_change と同じ決まり）。"""
    if cal.is_early(key):
        return cal.early_deadline(ctx, ymd)
    d = date.fromisoformat(ymd)
    if cal.is_work_saturday(ctx, ymd):
        fri = date.fromisoformat(cal.add_days(ymd, -1))
        return datetime(fri.year, fri.month, fri.day, SATURDAY_DEADLINE_HOUR, 0, tzinfo=timeutil.JST)
    return datetime(d.year, d.month, d.day, DEADLINE_HOUR, 0, tzinfo=timeutil.JST)


def _menu_label(key: str, ymd: str, ctx: cal.Ctx) -> str:
    """弁当（450円）・特弁「名前」（600円）のような一言。"""
    m = get_menu_def(key)
    if m is None:
        return key
    if key == "toku":
        t = cal.toku_on(ymd, ctx)
        if t:
            price = f"（{t['price']}円）" if t.get("price") else ""
            return f"特弁「{t['name']}」{price}" if t.get("name") else f"特弁{price}"
    return f"{m['label']}（{m['price']}円）"


# ===== 本文 =====


async def _read_body(request: Request, allowed: frozenset[str]) -> dict[str, Any]:
    if "application/json" not in request.headers.get("content-type", "").lower():
        raise AgentError("本文は JSON で送ってください。", 415)
    raw = await request.body()
    if len(raw) > BODY_LIMIT:
        raise AgentError("本文が大きすぎます。", 413)
    try:
        body = json.loads(raw.decode("utf-8") or "null")
    except (UnicodeDecodeError, ValueError):
        raise AgentError("本文の JSON が読めません。") from None
    if not isinstance(body, dict):
        raise AgentError("本文は JSON のオブジェクトで送ってください。")
    unknown = sorted(set(body) - allowed)
    if unknown:
        raise AgentError("知らない項目があります: " + ", ".join(unknown), field=unknown[0])
    for k, v in body.items():
        if k == "dryRun":
            if not isinstance(v, bool):
                raise AgentError("dryRun は true か false です。", field=k)
        elif not isinstance(v, str):
            raise AgentError(f"{k} は文字で送ってください。", field=k)
    return body


def _need(body: dict[str, Any], key: str, label: str) -> str:
    value = (body.get(key) or "").strip()
    if not value:
        raise AgentError(f"{label}が必要です。", field=key)
    return value


def _date_in_window(value: str, today: str) -> str:
    if not _DATE_RE.match(value):
        raise AgentError("日付は YYYY-MM-DD で指定してください。", field="date")
    try:
        date.fromisoformat(value)
    except ValueError:
        raise AgentError("日付がありません。", field="date") from None
    return value


def _worker(ctx: cal.Ctx, code: str) -> dict[str, Any] | None:
    return cal.worker_by_code(ctx.workers, code)


def _order_out(row: dict[str, Any] | None, ctx: cal.Ctx) -> dict[str, Any] | None:
    if not row:
        return None
    return {
        "date": row["date"],
        "orderState": row["orderState"],
        "label": _menu_label(row["orderState"], row["date"], ctx),
        "location": row.get("location") or "",
    }


# ===== 読む =====


@router.get("/api/agent/options", include_in_schema=False)
def agent_options(request: Request, db: Session = Depends(get_db),
                  settings: Settings = Depends(get_settings)) -> Response:
    denied = _check_auth(request, settings)
    if denied is not None:
        return denied
    ctx = cal.load_context(db)
    now = timeutil.now_jst()
    today = now.strftime("%Y-%m-%d")
    people = [
        {"workerCode": w["code"], "name": w["name"], "dept": w["dept"], "location": w["location"],
         "staffType": w["staffType"]}
        for w in unique_workers_by_code(ctx.workers)
    ]
    if not people:
        return _fail(AgentError("作業員マスタをまだ読めていません。しばらくしてからもう一度お試しください。", 503))
    depts: list[str] = []
    for p in people:
        if p["dept"] and p["dept"] not in depts:
            depts.append(p["dept"])
    days = []
    for i in range(RESERVATION_WINDOW_DAYS + 1):
        ymd = cal.add_days(today, i)
        holiday = cal.is_holiday(ctx, ymd)
        menus = []
        for m in menu_defs():
            offered = not holiday and cal.is_offered(m["key"], ymd, ctx)
            if not offered:
                continue
            dl = deadline_of(ctx, m["key"], ymd)
            menus.append({"key": m["key"], "label": _menu_label(m["key"], ymd, ctx), "deadline": _hm(dl),
                          "open": now < dl})
        days.append({"date": ymd, "label": _md(ymd), "holiday": holiday,
                     "workSaturday": cal.is_work_saturday(ctx, ymd), "menus": menus})
    return rpc.json_response({
        "ok": True,
        "app": "bento",
        "now": now.replace(microsecond=0).isoformat(),
        "today": today,
        "lastDate": cal.add_days(today, RESERVATION_WINDOW_DAYS),
        "depts": depts,
        "people": people,
        "menus": [{"key": m["key"], "label": m["label"], "price": m["price"], "kind": m["kind"]} for m in menu_defs()],
        "locations": list(LOCATIONS),
        "days": days,
        "rules": [
            "予約できるのは今日から14日先まで。過去の日と休日は注文できません（取消はできます）。",
            "弁当・おかずのみの締切は当日の朝8:00。出勤土曜の分は前の金曜15:00。",
            "麺・丼・特弁の締切は前の平日の朝8:00。締切の後は変更も取消もできません。",
            "1人1日1件。注文があれば上書きになります。",
        ],
    })


@router.get("/api/agent/orders", include_in_schema=False)
def agent_orders(request: Request, db: Session = Depends(get_db),
                 settings: Settings = Depends(get_settings)) -> Response:
    denied = _check_auth(request, settings)
    if denied is not None:
        return denied
    try:
        q = request.query_params
        code = (q.get("workerCode") or "").strip()
        if not code:
            raise AgentError("作業員コード（workerCode）が必要です。", field="workerCode")
        ctx = cal.load_context(db)
        today = timeutil.today_str()
        lo = q.get("from") or today
        hi = q.get("to") or cal.add_days(lo if _DATE_RE.match(lo) else today, RESERVATION_WINDOW_DAYS)
        for key, value in (("from", lo), ("to", hi)):
            if not _DATE_RE.match(value):
                raise AgentError("日付は YYYY-MM-DD で指定してください。", field=key)
            try:
                date.fromisoformat(value)
            except ValueError:
                raise AgentError("日付がありません。", field=key) from None
        if hi < lo or (date.fromisoformat(hi) - date.fromisoformat(lo)).days > RANGE_MAX_DAYS:
            raise AgentError(f"期間は {RANGE_MAX_DAYS} 日までにしてください。", field="to")
        worker = _worker(ctx, code)
        rows = [r for r in list_in_range(db, lo, hi) if r["workerCode"] == code and r["orderState"] in MENU_KEYS]
        if worker is None and not rows:
            raise AgentError("その作業員コードの人がいません。", field="workerCode")
        now = timeutil.now_jst()
        orders = []
        for r in sorted(rows, key=lambda x: x["date"]):
            dl = deadline_of(ctx, r["orderState"], r["date"])
            item = _order_out(r, ctx)
            item.update({"dateLabel": _md(r["date"]), "deadline": _hm(dl),
                         "canChange": r["date"] >= today and now < dl})
            orders.append(item)
        return rpc.json_response({
            "ok": True,
            "workerCode": code,
            "name": worker["name"] if worker else (rows[0]["workerName"] if rows else ""),
            "from": lo,
            "to": hi,
            "orders": orders,
        })
    except AgentError as exc:
        return _fail(exc)


# ===== 書く =====


def _pending() -> Response:
    """同じ X-Idempotency-Key を処理中（先に変わった 409 と見分けるため pending: true を付ける）。"""
    return _fail(AgentError("同じ操作をいま処理しています。", 409, pending=True))


def _replay(db: Session, key: str, fn: str) -> Response | None:
    row = db.get(IdempotencyKey, (IDEM_SCOPE, key))
    if row is None:
        return None
    if row.fn != fn:
        return _fail(AgentError("この X-Idempotency-Key は別の操作に使われています。"))
    if not row.completed:
        return _pending()
    return rpc.json_response(row.response_json)


def _write(request: Request, db: Session, body: dict[str, Any], *, cancel: bool) -> Response:
    fn = "agent_cancel" if cancel else "agent_order"
    code = _need(body, "workerCode", "作業員コード（workerCode）")
    ymd = _date_in_window(_need(body, "date", "日付（date）"), timeutil.today_str())
    dry = bool(body.get("dryRun"))
    user = agent_user(request)

    idem_key = (request.headers.get("x-idempotency-key") or "").strip()
    key_row: IdempotencyKey | None = None
    if not dry:
        if not idem_key or len(idem_key) > KEY_MAX:
            raise AgentError(f"X-Idempotency-Key（{KEY_MAX} 字まで）が必要です。")
        replay = _replay(db, idem_key, fn)
        if replay is not None:
            db.rollback()
            return replay
        key_row = IdempotencyKey(user_email=IDEM_SCOPE, key=idem_key, fn=fn, created_at=timeutil.now_utc())
        db.add(key_row)
        try:
            db.flush()
        except IntegrityError:
            db.rollback()
            replay = _replay(db, idem_key, fn)
            db.rollback()
            return replay or _pending()
        # 画面の保存と同じ全体の lock（日次メールの集計とも重ならない）
        try:
            store.report_lock(db)
        except rpc.RpcError:
            raise AgentError(ERR_BUSY, 503) from None

    ctx = cal.load_context(db)
    worker = _worker(ctx, code)
    existing = _find_reservation(db, code, ymd)
    current = None
    if existing is not None and existing.order_state in MENU_KEYS:
        current = {"date": ymd, "orderState": existing.order_state, "location": existing.location or ""}
    cur_state = current["orderState"] if current else ""

    if "expectOrderState" in body and (body["expectOrderState"] or "").strip() != cur_state:
        raise AgentError("確かめた後に、この日の注文が変わりました。もう一度確かめてください。", 409,
                         current=_order_out(current, ctx))

    name = worker["name"] if worker else (existing.worker_name if existing is not None else "")
    who = f"{name}（{code}）" if name else code
    when = _md(ymd)

    if cancel:
        if current is None:
            raise AgentError(f"{when} の {who} さんの注文はありません。", field="date")
        change = {"workerCode": code, "date": ymd, "orderState": "", "location": ""}
        label = _menu_label(cur_state, ymd, ctx)
        confirm = f"{when} の {who} さんの注文「{label}」を取り消します。"
        warnings: list[str] = []
    else:
        if worker is None:
            raise AgentError("その作業員コードの人が作業員マスタにいません。", field="workerCode")
        state = _need(body, "orderState", "メニュー（orderState）")
        if state not in MENU_KEYS:
            raise AgentError("メニューは " + "・".join(MENU_KEYS) + " のどれかです。", field="orderState")
        location = (body.get("location") or "").strip()
        if location and location not in LOCATIONS:
            raise AgentError("配達拠点は " + "・".join(LOCATIONS) + " のどちらかです。", field="location")
        if not location:
            location = worker["location"] if worker["location"] in LOCATIONS else ""
        change = {"workerCode": code, "workerName": name, "date": ymd, "orderState": state, "location": location}
        label = _menu_label(state, ymd, ctx)
        place = f"・{location}" if location else ""
        confirm = f"{when} の {who} さんに「{label}{place}」を注文します。"
        warnings = []
        if current is not None:
            if cur_state == state and (current["location"] or "") == location:
                return rpc.json_response({"ok": True, "dryRun": dry, "changed": False, "id": f"{code}_{ymd}",
                                          "message": f"{when} の {who} さんは、もう「{label}{place}」で注文済みです。",
                                          "current": _order_out(current, ctx)})
            warnings.append(f"この日はすでに「{_menu_label(cur_state, ymd, ctx)}」の注文があります。上書きします。")
        if cal.is_early(state):
            dl = deadline_of(ctx, state, ymd)
            warnings.append(f"{get_menu_def(state)['label']}は締切（{_md(dl.strftime('%Y-%m-%d'))} {dl:%H:%M}）の後は、"
                            "変更も取消もできません。")

    if not cancel and cal.is_early(cur_state) and cur_state != change["orderState"]:
        warnings.append(f"今の「{get_menu_def(cur_state)['label']}」は、締切の後は変えられません。")

    ctx.existing = {f"{code}_{ymd}": ({"orderState": cur_state, "location": current["location"]} if current else None)}
    v = validate_change(change, ctx, db)
    if not v["valid"]:
        raise AgentError(v["message"], field="date" if "日" in v["message"] or "締切" in v["message"] else "orderState")

    if dry:
        db.rollback()
        return rpc.json_response({"ok": True, "dryRun": True, "message": confirm, "warnings": warnings,
                                  "id": f"{code}_{ymd}", "expectOrderState": cur_state,
                                  "current": _order_out(current, ctx)})

    record = (RECORD_PREFIX + user)[:256]
    with db.begin_nested():
        row = upsert_reservation(db, change, ctx, record)
    log_operation(db, "upsert", change, record)
    done = confirm.replace("取り消します。", "取り消しました。").replace("注文します。", "注文しました。")
    body_out = rpc._dumps({"ok": True, "message": done, "id": f"{code}_{ymd}",
                           "order": _order_out(row, ctx) if row else None})
    key_row.response_json = body_out
    key_row.completed = True
    db.commit()
    log.info("agent %s: user=%s worker=%s date=%s", fn, user, code, ymd)
    return rpc.json_response(body_out)


async def _post(request: Request, db: Session, settings: Settings, *, cancel: bool) -> Response:
    denied = _check_auth(request, settings)
    if denied is not None:
        return denied
    try:
        body = await _read_body(request, CANCEL_KEYS if cancel else ORDER_KEYS)
        return _write(request, db, body, cancel=cancel)
    except AgentError as exc:
        db.rollback()
        return _fail(exc)
    except Exception:
        log.exception("agent %s failed", "cancel" if cancel else "order")
        db.rollback()
        return rpc.json_response({"ok": False, "error": "保存できませんでした。もう一度お試しください。"}, 500)


@router.post("/api/agent/order", include_in_schema=False)
async def agent_order(request: Request, db: Session = Depends(get_db),
                      settings: Settings = Depends(get_settings)) -> Response:
    return await _post(request, db, settings, cancel=False)


@router.post("/api/agent/cancel", include_in_schema=False)
async def agent_cancel(request: Request, db: Session = Depends(get_db),
                       settings: Settings = Depends(get_settings)) -> Response:
    return await _post(request, db, settings, cancel=True)

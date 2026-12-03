"""AdminApi.gs の移植（担当 W）: 総務設定画面（?page=admin）から呼ばれる 9 関数。

管理者でない人は rpc.dispatch が関数を呼ぶ前に「総務設定を使う権限がありません。」の 400 で断る
（MenuService.assertAdmin と同じ。ここでは二重に確かめない）。

期間・特弁の保存は GAS の _withLockAndImpact_ と同じ流れ: savepoint で反映 → 外れる予約を数える →
確認が要れば savepoint を巻き戻して needConfirm を返す（GAS はシートの中身を控えて書き戻していた）。
"""
from __future__ import annotations

import json
import logging
import math
import random
import re
from datetime import datetime, timedelta
from decimal import Decimal
from typing import Any

from sqlalchemy import select
from sqlalchemy.orm import Session

from app import timeutil
from app.constants import ORDER_BENTO, menu_defs
from app.domain import calendar as cal
from app.domain import store
from app.domain.calendar import YMD_RE, js_str, js_truthy
from app.domain.reservations import list_in_range, log_operation, upsert_reservation
from app.domain.validation import validate_admin_fix
from app.models import AdminLog, MenuPeriod, Tokuben
from app.rpc import RpcError
from app.serialize import fmt_datetime, parse_ymd

log = logging.getLogger(__name__)

IMPACT_HOW = {"keep": "残す", "bento": "弁当に切替", "cancel": "取消"}


# ===== 変更履歴（admin_log） =====


def admin_log(db: Session, text: str, email: str) -> None:
    """MenuService.log: admin_log に 1 行足す。失敗しても止めない。"""
    try:
        with db.begin_nested():
            db.add(AdminLog(at=timeutil.now_jst(), user_email=email, text=text))
            db.flush()
    except Exception as exc:  # noqa: BLE001 - GAS と同じく記録の失敗は無視する
        log.warning("admin log error: %s", exc)


def get_log(db: Session, limit: int = 50) -> list[dict]:
    """MenuService.getLog: 新しい順に limit 件。"""
    rows = db.execute(select(AdminLog).order_by(AdminLog.seq.desc()).limit(limit)).scalars()
    return [{"at": fmt_datetime(r.at), "who": r.user_email or "", "text": r.text or ""} for r in rows]


# ===== 共通 =====


def _now_iso() -> str:
    """new Date().toISOString()（UTC・ミリ秒・Z）。"""
    n = timeutil.now_utc()
    return n.strftime("%Y-%m-%dT%H:%M:%S.") + f"{n.microsecond // 1000:03d}Z"


def _new_id(prefix: str) -> str:
    """AdminApi._newId_: P/T + yyyyMMddHHmmss（日本時間）+ 0〜999 の乱数。"""
    return prefix + timeutil.now_jst().strftime("%Y%m%d%H%M%S") + str(random.randrange(1000))


def _find_by_id(db: Session, model: type, id_value: Any):
    """AdminApi._findRowById_: 行の順に、id（trim）が String(id) と同じ最初の行。"""
    target = js_str(id_value)
    for r in db.execute(select(model).order_by(model.seq)).scalars():
        if (r.id or "").strip() == target:
            return r
    return None


_NUM_RE = re.compile(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", re.ASCII)


def _price(value: Any) -> int:
    """Math.max(0, Math.round(Number(v) || 0))。数にならない値・Infinity は 0 とみなす。"""
    if isinstance(value, bool):
        num = 1.0 if value else 0.0
    elif isinstance(value, (int, float, Decimal)):
        num = float(value)
    elif value is None:
        num = 0.0
    elif isinstance(value, str):
        s = value.strip()
        if s == "":
            num = 0.0
        elif _NUM_RE.fullmatch(s):
            num = float(s)
        elif re.fullmatch(r"0[xX][0-9a-fA-F]+", s):
            num = float(int(s, 16))
        else:
            num = 0.0
    else:
        num = 0.0
    if not math.isfinite(num):
        num = 0.0
    return max(0, math.floor(num + 0.5))  # Math.round は .5 を大きい側へ


def _ymd_date(ymd: str, message: str):
    """'yyyy-MM-dd' → date。形は合っているが暦に無い日（2 月 30 日など）は message の業務エラー（DB に入らないため）。"""
    try:
        return parse_ymd(ymd)
    except ValueError:
        raise RpcError(message) from None


def is_already_ordered(menu_key: str, ymd: str, cal_map) -> bool:
    """AdminApi._isAlreadyOrdered_: そのメニューが、すでに西原屋さんへ注文済みの時刻を過ぎているか。"""
    now = timeutil.now_jst()
    if cal.is_early(menu_key):
        return now >= cal.early_deadline(cal_map, ymd)
    d = parse_ymd(ymd)
    if cal.is_work_saturday(cal_map, ymd):
        fri = d - timedelta(days=1)
        return now >= datetime(fri.year, fri.month, fri.day, 15, 0, 0, tzinfo=timeutil.JST)
    return now >= datetime(d.year, d.month, d.day, 8, 0, 0, tzinfo=timeutil.JST)


def admin_data(db: Session, email: str) -> dict:
    """AdminApi._adminData_: 設定画面のデータ。"""
    cal.ensure_admin_users(db)  # SheetService.initSheets
    ctx = cal.load_context(db)
    counts: dict[tuple[str, str], int] = {}
    for r in list_in_range(db, "0000-00-00", "9999-99-99"):
        k = (r["orderState"], r["date"])
        counts[k] = counts.get(k, 0) + 1

    def count_range(menu: str, frm: str, to: str) -> int:
        return sum(n for (m, d), n in counts.items() if m == menu and frm <= d <= to)

    return {
        "me": email,
        "today": timeutil.today_str(),
        "nowIso": _now_iso(),
        "menus": menu_defs(),
        "periods": [
            {"id": p["id"], "menu": p["menu"], "name": p["name"], "from": p["from"], "to": p["to"],
             "active": p["active"], "flyerId": p["flyerId"], "flyerName": p["flyerName"],
             "count": count_range(p["menu"], p["from"], p["to"])}
            for p in ctx.periods
        ],
        "tokus": [
            {"id": t["id"], "date": t["date"], "name": t["name"], "price": t["price"], "active": t["active"],
             "flyerId": t["flyerId"], "flyerName": t["flyerName"], "count": count_range("toku", t["date"], t["date"])}
            for t in ctx.tokus
        ],
        "workers": [{"code": w["code"], "name": w["name"], "dept": w["dept"], "location": w["location"]}
                    for w in ctx.workers],
        "calendar": cal.read_calendar(db),
        "log": get_log(db, 50),
    }


def _js_sorted_json(keys: list) -> str:
    """JSON.stringify(keys.slice().sort())（JS の sort は文字にして比べる）。"""
    return json.dumps(sorted(keys, key=lambda v: "undefined" if v is None else js_str(v)), ensure_ascii=False)


def _with_lock_and_impact(rctx, impact_arg: Any, log_text: str, apply_fn) -> dict:
    """AdminApi._withLockAndImpact_: 設定を変えたときに、受付から外れる予約を確かめてから反映する。

    - impact 未指定で外れる予約があれば、反映せずに {ok:false, needConfirm:true, affected, changed} を返す
    - impact: 'keep' 残す / 'bento' 弁当に切替 / 'cancel' 取消（文字、または {how, keys}）
    """
    db: Session = rctx.db
    email = rctx.user.email
    impact = None
    confirmed_keys = None
    if js_truthy(impact_arg):
        if isinstance(impact_arg, str):
            impact = impact_arg
        else:
            impact = impact_arg.get("how") if isinstance(impact_arg, dict) else None
            raw_keys = impact_arg.get("keys") if isinstance(impact_arg, dict) else None
            confirmed_keys = raw_keys if js_truthy(raw_keys) else []
            if not isinstance(confirmed_keys, list):
                confirmed_keys = []
        if impact not in IMPACT_HOW:
            raise RpcError("外れる予約の扱いが正しくありません。")

    store.report_lock(db, busy_message=store.LOCK_BUSY_ADMIN)
    today = timeutil.today_str()
    before = cal.load_context(db)
    reservations = [r for r in list_in_range(db, today, "9999-99-99") if cal.is_early(r["orderState"])]
    offered_before = {r["workerCode"] + "_" + r["date"]: cal.is_offered(r["orderState"], r["date"], before)
                      for r in reservations}

    # 反映してから、外れる予約を数える（確認が必要なら savepoint を巻き戻す）
    sp = db.begin_nested()
    try:
        apply_fn()
        db.flush()
    except BaseException:
        sp.rollback()
        raise
    after = cal.load_context(db)
    affected = [r for r in reservations
                if offered_before[r["workerCode"] + "_" + r["date"]]
                and not cal.is_offered(r["orderState"], r["date"], after)]

    # 確認画面を見ている間に対象の予約が変わっていたら、もう一度確かめてもらう
    keys_now = sorted(r["workerCode"] + "_" + r["date"] for r in affected)
    changed = confirmed_keys is not None and json.dumps(keys_now, ensure_ascii=False) != _js_sorted_json(confirmed_keys)
    if affected and (not impact or changed):
        sp.rollback()
        wm = cal.workers_map(after.workers)
        return {
            "ok": False,
            "needConfirm": True,
            "affected": [
                {"key": r["workerCode"] + "_" + r["date"], "date": r["date"],
                 "name": r["workerName"] or (wm[r["workerCode"]]["name"] if r["workerCode"] in wm else r["workerCode"]),
                 "menu": r["orderState"], "ordered": is_already_ordered(r["orderState"], r["date"], after.cal_map)}
                for r in affected
            ],
            "changed": changed,
        }
    sp.commit()

    if affected and impact != "keep":
        state = ORDER_BENTO if impact == "bento" else ""
        for r in affected:
            upsert_reservation(db, {"workerCode": r["workerCode"], "workerName": r["workerName"], "date": r["date"],
                                    "orderState": state, "location": r["location"]}, after, email)
            log_operation(db, "admin_period_" + impact,
                          {"workerCode": r["workerCode"], "date": r["date"], "orderState": state,
                           "location": r["location"]}, email)
    how = IMPACT_HOW.get(impact or "", "")
    admin_log(db, log_text + (f"（外れた予約{len(affected)}件を{how}）" if affected else ""), email)
    return {"ok": True, "data": admin_data(db, email)}


# ===== 公開 API =====


def api_admin_bootstrap(ctx) -> dict:
    """設定画面の初期データ。"""
    return admin_data(ctx.db, ctx.user.email)


def api_admin_upload_flyer(ctx, f=None) -> dict:
    """チラシ（PDF・画像）を保存する。保存は services.flyer.save_flyer（MenuService.saveFlyer）、記録はここ。"""
    from app.services.flyer import save_flyer

    res = save_flyer(ctx.db, f)  # 記録（admin_log）はここで 1 回だけ書く（GAS の api_admin_uploadFlyer と同じ）
    admin_log(ctx.db, "チラシを保存：" + js_str(res.get("fileName"))
              + ("" if res.get("shared") else "（社内共有の設定に失敗。ドライブで共有設定をご確認ください）"), ctx.user.email)
    return res


# ----- 麺・丼の受付期間 -----


def api_admin_save_period(ctx, p=None, impact=None) -> dict:
    """期間を追加・更新。p = {id?, menu, name, from, to, active, flyerId, flyerName}。"""
    if not js_truthy(p) or not isinstance(p, dict) or (p.get("menu") != "men" and p.get("menu") != "don"):
        raise RpcError("メニューを選んでください。")
    frm, to = cal.to_ymd(p.get("from")), cal.to_ymd(p.get("to"))
    if not YMD_RE.fullmatch(frm) or not YMD_RE.fullmatch(to):
        raise RpcError("開始日と終了日を入れてください。")
    if to < frm:
        raise RpcError("終了日が開始日より前になっています。")
    label = cal.menu_label(p["menu"])
    pid, name, active = p.get("id"), p.get("name"), js_truthy(p.get("active"))
    text = (("期間を編集：" if js_truthy(pid) else "期間を追加：") + label
            + ("「" + js_str(name) + "」" if js_truthy(name) else "") + " " + frm + "〜" + to
            + ("" if active else "（停止中）"))
    start_date = _ymd_date(frm, "開始日と終了日を入れてください。")
    end_date = _ymd_date(to, "開始日と終了日を入れてください。")

    def apply() -> None:
        db = ctx.db
        target = _find_by_id(db, MenuPeriod, pid) if js_truthy(pid) else None
        if js_truthy(pid) and target is None:
            raise RpcError("この期間は、ほかの人が削除したようです。画面を開き直してください。")
        if target is None:
            target = MenuPeriod(id=_new_id("P"), seq=store.next_seq(db, MenuPeriod))
            db.add(target)
        target.menu = p["menu"]
        target.name = js_str(name) if js_truthy(name) else ""
        target.start_date = start_date
        target.end_date = end_date
        target.active = "ON" if active else "OFF"
        target.flyer_file_id = js_str(p.get("flyerId")) if js_truthy(p.get("flyerId")) else ""
        target.flyer_file_name = js_str(p.get("flyerName")) if js_truthy(p.get("flyerName")) else ""
        target.updated_at = timeutil.now_jst()
        target.updated_by = ctx.user.email

    return _with_lock_and_impact(ctx, impact, text, apply)


def api_admin_set_period_active(ctx, id=None, active=None, impact=None) -> dict:  # noqa: A002 - GAS と同じ名前
    def apply() -> None:
        row = _find_by_id(ctx.db, MenuPeriod, id)
        if row is None:
            raise RpcError("期間が見つかりません。")
        row.active = "ON" if js_truthy(active) else "OFF"
        row.updated_at = timeutil.now_jst()
        row.updated_by = ctx.user.email

    text = ("期間を有効化：" if js_truthy(active) else "期間を一時停止：") + js_str(id)
    return _with_lock_and_impact(ctx, impact, text, apply)


def api_admin_delete_period(ctx, id=None, impact=None) -> dict:  # noqa: A002
    def apply() -> None:
        row = _find_by_id(ctx.db, MenuPeriod, id)
        if row is not None:
            ctx.db.delete(row)

    return _with_lock_and_impact(ctx, impact, "期間を削除：" + js_str(id), apply)


# ----- 特弁 -----


def api_admin_save_toku(ctx, t=None, impact=None) -> dict:
    """特弁を追加・更新。t = {id?, date, name, price, flyerId, flyerName}。"""
    if not js_truthy(t) or not isinstance(t, dict):
        raise RpcError("入力が空です。")
    ymd = cal.to_ymd(t.get("date"))
    if not YMD_RE.fullmatch(ymd):
        raise RpcError("日付を入れてください。")
    raw_name = t.get("name")
    name = (js_str(raw_name) if js_truthy(raw_name) else "").strip()
    if not name:
        raise RpcError("名前を入れてください。")
    db = ctx.db
    cal_map = cal.calendar_map(db)
    if cal.is_holiday(cal_map, ymd):
        raise RpcError(ymd + " は休日です。営業日を選んでください。")
    price = _price(t.get("price"))
    tid = t.get("id")
    own_id = js_str(tid) if js_truthy(tid) else ""
    dup = next((x for x in cal.read_tokus(db) if x["active"] and x["date"] == ymd and x["id"] != own_id), None)
    if dup:
        raise RpcError(ymd + " にはすでに特弁「" + dup["name"] + "」があります。1日に1つまでです。")
    text = ("特弁を編集：" if js_truthy(tid) else "特弁を追加：") + ymd + " " + js_str(raw_name) + " ¥" + js_str(price)
    toku_date = _ymd_date(ymd, "日付を入れてください。")

    def apply() -> None:
        target = _find_by_id(db, Tokuben, tid) if js_truthy(tid) else None
        if js_truthy(tid) and target is None:
            raise RpcError("この特弁は、ほかの人が削除したようです。画面を開き直してください。")
        if target is None:
            target = Tokuben(id=_new_id("T"), seq=store.next_seq(db, Tokuben))
            db.add(target)
        target.date = toku_date
        target.name = name
        target.price = Decimal(price)
        target.active = "ON"
        target.flyer_file_id = js_str(t.get("flyerId")) if js_truthy(t.get("flyerId")) else ""
        target.flyer_file_name = js_str(t.get("flyerName")) if js_truthy(t.get("flyerName")) else ""
        target.updated_at = timeutil.now_jst()
        target.updated_by = ctx.user.email

    return _with_lock_and_impact(ctx, impact, text, apply)


def api_admin_delete_toku(ctx, id=None, impact=None) -> dict:  # noqa: A002
    def apply() -> None:
        row = _find_by_id(ctx.db, Tokuben, id)
        if row is not None:
            ctx.db.delete(row)

    return _with_lock_and_impact(ctx, impact, "特弁を削除：" + js_str(id), apply)


# ----- 締切後の予約の修正 -----


def api_admin_get_reservation(ctx, worker_code=None, date=None) -> dict:
    """予約を 1 件（修正欄の「いまの予約」表示用）。"""
    db = ctx.db
    r = next((x for x in list_in_range(db, date, date) if x["workerCode"] == js_str(worker_code)), None)
    res = {"orderState": r["orderState"] if r else "", "location": r["location"] if r else "", "ordered": False}
    if r and r["orderState"]:
        res["ordered"] = is_already_ordered(r["orderState"], date, cal.calendar_map(db))
    return res


def api_admin_fix_reservation(ctx, fix=None) -> dict:
    """総務が締切後の予約を直す。fix = {workerCode, date, orderState, reason}。"""
    if not js_truthy(fix) or not isinstance(fix, dict) or not (js_str(fix.get("reason")) if js_truthy(fix.get("reason")) else "").strip():
        raise RpcError("理由を入れてください（履歴に残ります）。")
    db = ctx.db
    email = ctx.user.email
    store.report_lock(db, busy_message=store.LOCK_BUSY_ADMIN)
    vctx = cal.load_context(db)
    worker = cal.worker_by_code(vctx.workers, fix.get("workerCode"))
    if worker is None:
        raise RpcError("作業員が見つかりません。")
    v = validate_admin_fix({"workerCode": fix.get("workerCode"), "date": fix.get("date"),
                            "orderState": fix.get("orderState") if js_truthy(fix.get("orderState")) else ""}, vctx)
    if not v["valid"]:
        raise RpcError(v["message"])
    ymd = js_str(fix.get("date"))
    _ymd_date(ymd, "日付形式が不正です")
    cur = next((x for x in list_in_range(db, ymd, ymd) if x["workerCode"] == js_str(fix.get("workerCode"))), None)
    frm = cur["orderState"] if cur else ""
    to = fix.get("orderState") if js_truthy(fix.get("orderState")) else ""
    if frm == to:
        raise RpcError("いまの予約と同じです。")
    location = (cur["location"] if cur else "") or worker["location"]
    upsert_reservation(db, {"workerCode": worker["code"], "workerName": worker["name"], "date": ymd,
                            "orderState": to, "location": location}, vctx, email)
    log_operation(db, "admin_fix", {"workerCode": worker["code"], "date": ymd, "orderState": to, "location": location},
                  email)

    def lbl(k: str) -> str:
        return cal.menu_label(k) if k else "なし（取消）"

    admin_log(db, "締切後の修正：" + ymd + " " + worker["name"] + " " + lbl(frm) + " → " + lbl(to)
              + "（理由：" + js_str(fix["reason"]).strip() + "）", email)
    ordered = is_already_ordered(frm, ymd, vctx.cal_map) if frm else False
    return {"ok": True, "ordered": ordered, "fromLabel": lbl(frm) if frm else "", "data": admin_data(db, email)}

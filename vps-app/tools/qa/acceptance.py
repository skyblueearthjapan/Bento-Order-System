"""ステージングの受け入れテスト（api コンテナの中で動かす。staging でしか動かない）。

使い方（VPS。tools はイメージに入っていないので、標準入力で渡す）:
  cd /opt/bento
  sg docker -c "docker compose exec -T api env PYTHONPATH=/app python - --worker-code <作業員コード>" < tools/qa/acceptance.py

- --worker-code: 移行したデータ（workers）にいる人のコード。ディレクターが選んで渡す。この人の名前で予約を
  入れて取り消す（明日以降の、予約の無い平日だけを使う）。
- --email: テスト用のセッションのメール（既定は BOOTSTRAP_ADMINS の先頭。総務設定を開ける人であること）。
- DB にテスト用のセッションを 1 つ作り、そのクッキーで http://localhost:8000/api/rpc/... を呼ぶ。
- 通す流れ: api_bootstrap → api_applyPatch（弁当 → おかず → 取消、締切の失敗が permanent）
  → 総務: api_admin_bootstrap → 期間の追加 → 麺（丼）の予約 → 期間の削除で外れる予約の確認（needConfirm）
  → 取消を選んで削除 → api_admin_fixReservation（理由なしの失敗）。
- 最後に、作った予約・期間・操作ログ・総務の履歴・二重押し対策のキー・セッションを消す（移したデータは読むだけ）。
- 結果を表で出す。NG が 1 つでもあれば終了コード 1。
"""
from __future__ import annotations

import argparse
import json
import secrets
import sys
import time
import uuid
from datetime import datetime, timedelta
from typing import Any, Callable, Optional

MARK = "【受け入れテスト】"
BASE_URL = "http://localhost:8000"


# ===== 日付の選び方（DB なしで試せるように、判定は関数で受ける） =====

def add_days(ymd: str, n: int) -> str:
    return (datetime.strptime(ymd, "%Y-%m-%d") + timedelta(days=n)).strftime("%Y-%m-%d")


def pick_bento_date(today: str, is_weekday_biz: Callable[[str], bool], has_reservation: Callable[[str], bool],
                    window_days: int = 14, exclude: tuple = ()) -> Optional[str]:
    """弁当を入れる日: 明日から window_days 日先までの平日（休日・祝日・出勤土曜でない）で、予約の無い最初の日。"""
    for i in range(1, window_days + 1):
        d = add_days(today, i)
        if d not in exclude and is_weekday_biz(d) and not has_reservation(d):
            return d
    return None


def pick_early_date(today: str, now: datetime, is_weekday_biz: Callable[[str], bool],
                    has_reservation: Callable[[str], bool], early_deadline: Callable[[str], datetime],
                    is_offered: Callable[[str, str], bool], window_days: int = 14,
                    exclude: tuple = ()) -> Optional[tuple]:
    """麺（丼）を入れる日とメニュー: 締切（前の平日 8:00）前の平日で、予約が無く、そのメニューの受付期間が
    まだ無い日（テストで足す期間を消したとき、その予約が「外れる予約」になるように）。(日付, メニュー) を返す。"""
    for i in range(1, window_days + 1):
        d = add_days(today, i)
        if d in exclude or not is_weekday_biz(d) or has_reservation(d) or now >= early_deadline(d):
            continue
        for menu in ("men", "don"):
            if not is_offered(menu, d):
                return d, menu
    return None


def deadline_case(today: str, now: datetime) -> tuple:
    """必ず締切で失敗する (日付, 期待する文)。8:00 以降は今日（当日の締切）、それより前は昨日（過去日）。"""
    if now.hour >= 8:
        return today, "当日分の締切(AM8:00)を過ぎています"
    return add_days(today, -1), "過去の日付は変更できません"


# ===== 本体 =====

def parse_args(argv: Optional[list] = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="お弁当予約 VPS 版 受け入れテスト（staging だけ）")
    p.add_argument("--worker-code", required=True, help="移行したデータにいる作業員のコード")
    p.add_argument("--email", default="", help="テスト用セッションのメール（既定は BOOTSTRAP_ADMINS の先頭）")
    p.add_argument("--base-url", default=BASE_URL)
    return p.parse_args(argv)


def main(argv: Optional[list] = None) -> int:  # pragma: no cover - VPS の api コンテナで動かす
    import httpx
    from itsdangerous import URLSafeTimedSerializer
    from sqlalchemy import delete, select

    from app import auth, timeutil
    from app.config import get_settings
    from app.db import get_sessionmaker
    from app.domain import calendar as cal
    from app.models import AdminLog, IdempotencyKey, MenuPeriod, OperationLog, Reservation, UserSession

    args = parse_args(argv)
    S = get_settings()
    if S.app_env != "staging":
        print("staging でだけ動かします（APP_ENV=%s）" % S.app_env, file=sys.stderr)
        return 2
    email = (args.email or (S.bootstrap_admin_list[0] if S.bootstrap_admin_list else "")).strip().lower()
    code = str(args.worker_code).strip()
    if not email or not code:
        print("--email（または BOOTSTRAP_ADMINS）と --worker-code が要ります", file=sys.stderr)
        return 2

    db = get_sessionmaker()()
    started_utc = timeutil.now_utc()
    token = secrets.token_urlsafe(32)
    token_hash = auth._token_hash(token)
    db.add(UserSession(token_hash=token_hash, email=email, name=email.split("@")[0], created_at=started_utc,
                       expires_at=auth._session_expiry(started_utc, started_utc, S)))
    db.commit()
    cookie = auth.SESSION_COOKIE + "=" + URLSafeTimedSerializer(S.session_secret, salt="session").dumps(token)
    client = httpx.Client(base_url=args.base_url, timeout=120, headers={"Origin": S.public_origin, "Cookie": cookie})

    results: list = []
    keys: list = []
    touched_dates: list = []
    period_ids: list = []

    def check(name: str, cond: Any, detail: Any = "") -> bool:
        results.append((name, bool(cond), "" if cond else str(detail)[:300]))
        print(("OK  " if cond else "NG  ") + name + ("" if cond else "  [" + str(detail)[:300] + "]"))
        return bool(cond)

    def rpc(fn: str, *a: Any, write: bool = False, expect: int = 200) -> Any:
        headers = {"Content-Type": "application/json"}
        if write:
            k = str(uuid.uuid4())
            keys.append(k)
            headers["X-Idempotency-Key"] = k
        r = client.post("/api/rpc/" + fn, content=json.dumps(list(a)), headers=headers)
        body = r.json()
        if r.status_code != expect:
            raise AssertionError("%s: HTTP %s %s" % (fn, r.status_code, body))
        return body["result"] if r.status_code == 200 else body["error"]

    def reservation_of(d: str) -> Optional[dict]:
        rows = rpc("api_getReservationsInRange", d, d)
        return next((x for x in rows if x["workerCode"] == code), None)

    try:
        # ---- 予約画面 ----
        b = rpc("api_bootstrap")
        want = ["workers", "calendar", "reservations", "notice", "warning", "rules", "menus", "menuPeriods",
                "tokus", "isAdmin", "adminUrl", "currentUser", "today"]
        check("bootstrap: キーがそろう", all(x in b for x in want), sorted(b))
        check("bootstrap: currentUser.email がログインのメール", b["currentUser"]["email"] == email, b["currentUser"])
        check("bootstrap: 管理者で adminUrl が /?page=admin",
              b["isAdmin"] is True and b["adminUrl"] == S.public_origin + "/?page=admin", (b["isAdmin"], b["adminUrl"]))
        worker = next((w for w in b["workers"] if str(w.get("code")) == code), None)
        if not check("bootstrap: --worker-code の人が作業員にいる", worker is not None, code):
            raise SystemExit("作業員コード %s が見つかりません" % code)
        today = b["today"]
        check("bootstrap: today が日本時間の今日", today == timeutil.today_str(), today)

        ctx = cal.load_context(db)
        now = timeutil.now_jst()
        has_res = lambda d: db.get(Reservation, (code, datetime.strptime(d, "%Y-%m-%d").date())) is not None  # noqa: E731
        d1 = pick_bento_date(today, lambda d: cal.is_weekday_biz(ctx, d), has_res)
        if not check("日付: 弁当を入れる平日（予約なし）が 2 週間の中にある", d1, "なし"):
            raise SystemExit("試す日が見つかりません")
        touched_dates.append(d1)
        loc = worker.get("location") or ""

        def change(d: str, state: str) -> dict:
            return {"workerCode": code, "workerName": worker.get("name", ""), "date": d, "orderState": state,
                    "location": loc}

        r = rpc("api_applyPatch", [change(d1, "bento")])
        check("予約: 弁当を入れる（success）", len(r) == 1 and r[0]["success"] is True and r[0]["row"]["orderState"] == "bento", r)
        cur = reservation_of(d1)
        check("予約: 読み直すと弁当", cur is not None and cur["orderState"] == "bento", cur)
        r = rpc("api_applyPatch", [change(d1, "okazu")])
        check("予約: おかずのみに変える", r[0]["success"] is True and r[0]["row"]["orderState"] == "okazu", r)
        r = rpc("api_applyPatch", [change(d1, "")])
        check("予約: 取り消す（success）", r[0]["success"] is True, r)
        check("予約: 取り消すと行が消える（GAS と同じ）", reservation_of(d1) is None, reservation_of(d1))

        fd, msg = deadline_case(today, now)
        r = rpc("api_applyPatch", [change(fd, "")])
        check("締切: 失敗は permanent=true で、GAS と同じ文（%s）" % msg,
              r[0]["success"] is False and r[0]["permanent"] is True and r[0]["error"] == msg and "current" in r[0], r)
        check("API: 空の変更は空の配列", rpc("api_applyPatch", []) == [], "")

        # ---- 総務設定 ----
        a = rpc("api_admin_bootstrap")
        want = ["me", "today", "nowIso", "menus", "periods", "tokus", "workers", "calendar", "log"]
        check("admin_bootstrap: キーがそろう", all(x in a for x in want), sorted(a))
        ctx = cal.load_context(db)
        pick = pick_early_date(today, timeutil.now_jst(), lambda d: cal.is_weekday_biz(ctx, d), has_res,
                               lambda d: cal.early_deadline(ctx, d), lambda m, d: cal.is_offered(m, d, ctx),
                               exclude=(d1,))
        if not check("日付: 麺・丼の締切前で、受付期間の無い平日がある", pick, "なし"):
            raise SystemExit("麺・丼を試す日が見つかりません")
        d2, menu = pick
        touched_dates.append(d2)
        p = {"menu": menu, "name": MARK, "from": d2, "to": d2, "active": True, "flyerId": "", "flyerName": ""}
        s = rpc("api_admin_savePeriod", p, None, write=True)
        mine = [x for x in s.get("data", {}).get("periods", []) if x["name"] == MARK and x["from"] == d2]
        check("期間: 追加できる（ok・一覧に出る）", s.get("ok") is True and len(mine) == 1, s.get("ok"))
        if mine:
            period_ids.append(mine[0]["id"])
        r = rpc("api_applyPatch", [change(d2, menu)])
        check("期間: 受付中の日に %s を予約できる" % menu, r[0]["success"] is True and r[0]["row"]["orderState"] == menu, r)
        if period_ids:
            pid = period_ids[0]
            key = code + "_" + d2
            c1 = rpc("api_admin_deletePeriod", pid, None, write=True)
            affected = c1.get("affected") or []
            check("期間: 削除で外れる予約の確認（needConfirm・この予約が入る）",
                  c1.get("ok") is False and c1.get("needConfirm") is True and key in [x["key"] for x in affected], c1)
            check("期間: 確認だけのときは消えていない", reservation_of(d2) is not None, "")
            ks = [x["key"] for x in affected]
            how = "cancel" if ks == [key] else "keep"  # ほかの人の予約が入っていたら触らない
            c2 = rpc("api_admin_deletePeriod", pid, {"how": how, "keys": ks}, write=True)
            gone = all(x["id"] != pid for x in c2.get("data", {}).get("periods", []))
            check("期間: 扱い（%s）を選ぶと削除できる" % how, c2.get("ok") is True and gone, c2.get("ok"))
            if how == "cancel":
                check("期間: 取消を選ぶと予約が消える", reservation_of(d2) is None, reservation_of(d2))

        err = rpc("api_admin_fixReservation", {"workerCode": code, "date": d1, "orderState": "bento", "reason": " "},
                  write=True, expect=400)
        check("締切後の修正: 理由なしは GAS と同じ文で止まる", err == "理由を入れてください（履歴に残ります）。", err)
        check("締切後の修正: 止まったときは何も書かない", reservation_of(d1) is None, "")

        # ---- 入口 ----
        r = client.post("/api/rpc/setupTriggers", content="[]", headers={"Content-Type": "application/json"})
        check("公開していない関数は呼べない", r.status_code in (404, 501), r.status_code)
        r = httpx.post(args.base_url + "/api/rpc/api_bootstrap", content="[]",
                       headers={"Content-Type": "application/json", "Origin": "https://evil.example", "Cookie": cookie})
        check("別サイトからの呼び出しは拒否", r.status_code == 403, r.status_code)
        r = httpx.post(args.base_url + "/api/rpc/api_bootstrap", content="[]",
                       headers={"Content-Type": "application/json", "Origin": S.public_origin})
        check("ログインなしは 401", r.status_code == 401, r.status_code)
    except SystemExit as stop:
        check("途中で止めました", False, stop)
    except Exception as error:  # noqa: BLE001 - 表に残して片付けへ進む
        check("例外", False, "%s: %s" % (type(error).__name__, error))
    finally:
        # ---- 片付け（作ったものだけ） ----
        db.rollback()
        for d in touched_dates:
            db.execute(delete(Reservation).where(Reservation.worker_code == code,
                                                 Reservation.date == datetime.strptime(d, "%Y-%m-%d").date()))
        db.execute(delete(MenuPeriod).where(MenuPeriod.name == MARK))
        db.execute(delete(OperationLog).where(OperationLog.user_email == email, OperationLog.worker_code == code,
                                              OperationLog.at >= started_utc))
        for pid in period_ids + [MARK]:
            db.execute(delete(AdminLog).where(AdminLog.user_email == email, AdminLog.at >= started_utc,
                                              AdminLog.text.contains(pid)))
        if keys:
            db.execute(delete(IdempotencyKey).where(IdempotencyKey.user_email == email, IdempotencyKey.key.in_(keys)))
        db.execute(delete(UserSession).where(UserSession.token_hash == token_hash))
        db.commit()
        left_res = [d for d in touched_dates if has_res_after(db, Reservation, code, d)]
        left_period = db.execute(select(MenuPeriod).where(MenuPeriod.name == MARK)).first()
        left_session = db.execute(select(UserSession).where(UserSession.token_hash == token_hash)).first()
        check("片付け: テストの予約・期間・セッションが残っていない",
              not left_res and left_period is None and left_session is None, (left_res, left_period, left_session))
        db.close()
        client.close()

    print()
    print("| # | 項目 | 結果 | 詳しく |")
    print("|---|---|---|---|")
    for i, (name, ok, detail) in enumerate(results, 1):
        print("| %d | %s | %s | %s |" % (i, name, "OK" if ok else "NG", detail.replace("|", "／")))
    ng = [n for n, ok, _ in results if not ok]
    print()
    print("RESULT %d/%d OK%s" % (len(results) - len(ng), len(results), ("  NG: " + " / ".join(ng)) if ng else ""))
    return 1 if ng else 0


def has_res_after(db: Any, model: Any, code: str, d: str) -> bool:  # pragma: no cover - VPS で動かす
    return db.get(model, (code, datetime.strptime(d, "%Y-%m-%d").date())) is not None


if __name__ == "__main__":  # pragma: no cover
    t0 = time.perf_counter()
    rc = main()
    print("elapsed_s", round(time.perf_counter() - t0, 1))
    sys.exit(rc)

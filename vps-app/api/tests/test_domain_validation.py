"""domain/validation.py（Validation.gs の移植）: 予約の決まりの表（実装仕様 6 章）とエラー文の一致。

時刻は conftest.freeze_jst（timeutil を差し替える）で固定する。2026-12-03 は木曜、12-04 は金曜。
"""
import pytest

from app.domain import calendar as cal
from app.domain.validation import validate_admin_fix, validate_change

from conftest import freeze_jst

OK = {"valid": True, "message": "", "permanent": False}

ERR_PAST = "過去の日付は変更できません"
ERR_WINDOW = "予約できるのは2週間先までです"
ERR_HOLIDAY = "休日は注文できません"
ERR_TODAY = "当日分の締切(AM8:00)を過ぎています"
ERR_SAT = "出勤土曜分の締切(前日金曜15:00)を過ぎています"
ERR_MEN_ORDERED = "麺は西原屋さんへ注文済みのため変更できません（締切: 前の平日の朝8:00）"
ERR_MEN_DEADLINE = "麺の締切（前の平日の朝8:00）を過ぎています"
ERR_MEN_NOT_OFFERED = "麺はこの日は受付していません"
ERR_TOKU_NOT_OFFERED = "特弁はこの日は受付していません"


def ng(message):
    return {"valid": False, "message": message, "permanent": True}


def make_ctx(existing=None, cal_rows=(), periods=None, tokus=(), workers=()):
    if periods is None:
        periods = [{"id": "P1", "menu": "men", "name": "", "from": "2026-11-01", "to": "2026-12-31", "active": True,
                    "flyerId": "", "flyerName": ""}]
    return cal.Ctx(
        cal_map={d: {"date": d, "type": t, "weekday": "", "note": ""} for d, t in cal_rows},
        periods=list(periods), tokus=list(tokus), workers=list(workers),
        existing=dict(existing or {}),
    )


def ch(date, order="bento", code="1001", location="新工場", name="山田"):
    return {"workerCode": code, "workerName": name, "date": date, "orderState": order, "location": location}


def booked(date, order, code="1001", location="新工場"):
    return {f"{code}_{date}": {"workerCode": code, "date": date, "orderState": order, "location": location}}


# ===== 形の確認 =====


@pytest.mark.parametrize("change, message", [
    (None, "変更データが空です"),
    ({}, "作業員コードが必要です"),
    ({"workerCode": "", "date": "2026-12-04"}, "作業員コードが必要です"),
    ({"workerCode": "1001"}, "日付形式が不正です (YYYY-MM-DD)"),
    ({"workerCode": "1001", "date": "2026/12/04"}, "日付形式が不正です (YYYY-MM-DD)"),
    ({"workerCode": "1001", "date": "2026-12-04\n"}, "日付形式が不正です (YYYY-MM-DD)"),
    ({"workerCode": "1001", "date": "2026-12-04", "orderState": "maku"}, "注文状態が不正です: maku"),
    ({"workerCode": "1001", "date": "2026-12-04", "orderState": "bento", "location": "東京"}, "配達拠点が不正です: 東京"),
])
def test_shape_errors(monkeypatch, change, message):
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")
    assert validate_change(change, make_ctx()) == ng(message)


# ===== 日付の範囲 =====


def test_today_until_7_59_59_and_closed_at_8_00(monkeypatch):
    ctx = make_ctx()
    freeze_jst(monkeypatch, "2026-12-03 07:59:59")
    assert validate_change(ch("2026-12-03"), ctx) == OK
    freeze_jst(monkeypatch, "2026-12-03 08:00:00")
    assert validate_change(ch("2026-12-03"), ctx) == ng(ERR_TODAY)
    assert validate_change(ch("2026-12-03", order=""), ctx) == ng(ERR_TODAY)  # 取消も不可
    assert validate_change(ch("2026-12-04"), ctx) == OK  # 翌日は通る


def test_past_and_window(monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")
    ctx = make_ctx()
    assert validate_change(ch("2026-12-02", order=""), ctx) == ng(ERR_PAST)
    assert validate_change(ch("2026-12-17"), ctx) == OK  # 今日+14
    assert validate_change(ch("2026-12-18"), ctx) == ng(ERR_WINDOW)  # 今日+15


def test_holiday_order_refused_but_cancel_allowed(monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")
    ctx = make_ctx(existing=booked("2026-12-07", "bento"), cal_rows=[("2026-12-07", "祝日")])
    assert validate_change(ch("2026-12-06"), ctx) == ng(ERR_HOLIDAY)  # 日曜
    assert validate_change(ch("2026-12-05"), ctx) == ng(ERR_HOLIDAY)  # 出勤土曜でない土曜
    assert validate_change(ch("2026-12-07"), ctx) == ng(ERR_HOLIDAY)  # 祝日
    assert validate_change(ch("2026-12-07", order=""), ctx) == OK  # 休日の取消は通す


def test_work_saturday_deadline_friday_15(monkeypatch):
    ctx = make_ctx(cal_rows=[("2026-12-05", "出勤土曜")])
    freeze_jst(monkeypatch, "2026-12-04 14:59:59")
    assert validate_change(ch("2026-12-05"), ctx) == OK
    freeze_jst(monkeypatch, "2026-12-04 15:00:00")
    assert validate_change(ch("2026-12-05"), ctx) == ng(ERR_SAT)
    freeze_jst(monkeypatch, "2026-12-05 07:00:00")  # 当日の朝も締切後
    assert validate_change(ch("2026-12-05"), ctx) == ng(ERR_SAT)


# ===== 麺・丼・特弁 =====


def test_men_deadline_is_prev_weekday_8am(monkeypatch):
    ctx = make_ctx()
    freeze_jst(monkeypatch, "2026-12-03 07:59:59")
    assert validate_change(ch("2026-12-04", "men"), ctx) == OK
    freeze_jst(monkeypatch, "2026-12-03 08:00:00")
    assert validate_change(ch("2026-12-04", "men"), ctx) == ng(ERR_MEN_DEADLINE)
    assert validate_change(ch("2026-12-04", "bento"), ctx) == OK  # 弁当は当日 8:00 まで


def test_men_after_national_holiday(monkeypatch):
    # 祝日（月）の翌日（火）の麺は、さらに前の平日（金）の 8:00 が締切
    ctx = make_ctx(cal_rows=[("2026-12-07", "祝日")])
    freeze_jst(monkeypatch, "2026-12-04 07:59:59")
    assert validate_change(ch("2026-12-08", "men"), ctx) == OK
    freeze_jst(monkeypatch, "2026-12-04 08:00:00")
    assert validate_change(ch("2026-12-08", "men"), ctx) == ng(ERR_MEN_DEADLINE)


def test_men_on_monday_after_work_saturday(monkeypatch):
    # 出勤土曜は平日に数えない: 月曜の麺は金曜 8:00 が締切（土曜 8:00 ではない）
    ctx = make_ctx(cal_rows=[("2026-12-05", "出勤土曜")])
    freeze_jst(monkeypatch, "2026-12-04 08:00:00")
    assert validate_change(ch("2026-12-07", "men"), ctx) == ng(ERR_MEN_DEADLINE)
    assert validate_change(ch("2026-12-05", "men"), ctx) == ng(ERR_MEN_DEADLINE)  # 出勤土曜の麺も金曜 8:00
    freeze_jst(monkeypatch, "2026-12-04 07:59:00")
    assert validate_change(ch("2026-12-07", "men"), ctx) == OK


def test_men_30_day_cutoff(monkeypatch):
    # 休日が続いて前の平日が見つからないときは 31 日前の 8:00（GAS と同じ打ち切り）
    rows = [(f"2026-12-{d:02d}", "休日") for d in range(1, 17)] + [(f"2026-11-{d:02d}", "休日") for d in range(1, 31)]
    ctx = make_ctx(cal_rows=rows)
    assert cal.prev_weekday_biz(ctx, "2026-12-17") == "2026-11-16"  # 11-16 は休日だが打ち切りでそのまま
    assert cal.early_deadline(ctx, "2026-12-17").strftime("%Y-%m-%d %H:%M") == "2026-11-16 08:00"
    freeze_jst(monkeypatch, "2026-12-03 07:00:00")
    assert validate_change(ch("2026-12-17", "men"), ctx) == ng(ERR_MEN_DEADLINE)


def test_men_not_offered_and_toku(monkeypatch):
    freeze_jst(monkeypatch, "2026-12-01 07:00:00")
    ctx = make_ctx(periods=[], tokus=[{"id": "T1", "date": "2026-12-10", "name": "うなぎ", "price": 1200, "active": True,
                                         "flyerId": "", "flyerName": ""}])
    assert validate_change(ch("2026-12-04", "men"), ctx) == ng(ERR_MEN_NOT_OFFERED)
    assert validate_change(ch("2026-12-09", "toku"), ctx) == ng(ERR_TOKU_NOT_OFFERED)
    assert validate_change(ch("2026-12-10", "toku"), ctx) == OK


def test_men_already_ordered_cannot_change_or_cancel(monkeypatch):
    ctx = make_ctx(existing=booked("2026-12-04", "men"))
    freeze_jst(monkeypatch, "2026-12-03 08:00:00")
    assert validate_change(ch("2026-12-04", "bento"), ctx) == ng(ERR_MEN_ORDERED)
    assert validate_change(ch("2026-12-04", ""), ctx) == ng(ERR_MEN_ORDERED)
    assert validate_change(ch("2026-12-04", "men"), ctx) == OK  # 同じメニュー・同じ拠点
    assert validate_change(ch("2026-12-04", "men", location="本社工場"), ctx) == ng(ERR_MEN_ORDERED)  # 拠点変更
    freeze_jst(monkeypatch, "2026-12-03 07:59:59")
    assert validate_change(ch("2026-12-04", "men", location="本社工場"), ctx) == OK


def test_location_change_compares_master_when_saved_location_empty(monkeypatch):
    # 保存済みの拠点が空なら作業員マスタ（同じコードの最初の行）の拠点と比べる
    workers = [{"code": "1001", "name": "山田", "dept": "", "location": "本社工場", "staffType": ""},
               {"code": "1001", "name": "山田", "dept": "", "location": "新工場", "staffType": ""}]
    ctx = make_ctx(existing=booked("2026-12-04", "men", location=""), workers=workers)
    freeze_jst(monkeypatch, "2026-12-03 09:00:00")
    assert validate_change(ch("2026-12-04", "men", location="本社工場"), ctx) == OK
    assert validate_change(ch("2026-12-04", "men", location="新工場"), ctx) == ng(ERR_MEN_ORDERED)


def test_kept_men_after_period_change_passes(monkeypatch):
    # 期間変更で残した予約（受付の外）でも、同じメニューのままなら通す
    ctx = make_ctx(existing=booked("2026-12-10", "men"), periods=[])
    freeze_jst(monkeypatch, "2026-12-03 09:00:00")
    assert validate_change(ch("2026-12-10", "men"), ctx) == OK


def test_reads_existing_from_db_when_not_given(db, monkeypatch):
    from datetime import date

    from app.models import Reservation

    db.add(Reservation(worker_code="1001", date=date(2026, 12, 4), order_state="men", location="新工場", seq=1))
    db.commit()
    ctx = make_ctx()
    ctx.existing = None
    freeze_jst(monkeypatch, "2026-12-03 08:00:00")
    assert validate_change(ch("2026-12-04", "bento"), ctx, db) == ng(ERR_MEN_ORDERED)
    assert validate_change(ch("2026-12-04", "bento", code="1002"), ctx, db) == OK


# ===== 総務の修正 =====


def test_validate_admin_fix(monkeypatch):
    freeze_jst(monkeypatch, "2026-12-10 12:00:00")  # 締切は見ない
    ctx = make_ctx(periods=[])
    assert validate_admin_fix({"workerCode": "", "date": "2026-12-04"}, ctx) == ng("名前を選んでください")
    assert validate_admin_fix(None, ctx) == ng("名前を選んでください")
    assert validate_admin_fix({"workerCode": "1", "date": "x"}, ctx) == ng("日付形式が不正です")
    assert validate_admin_fix({"workerCode": "1", "date": "2026-12-04", "orderState": "zz"}, ctx) == ng("注文状態が不正です: zz")
    assert validate_admin_fix({"workerCode": "1", "date": "2026-12-06", "orderState": "bento"}, ctx) == ng(ERR_HOLIDAY)
    assert validate_admin_fix({"workerCode": "1", "date": "2026-12-06", "orderState": ""}, ctx) == OK
    assert validate_admin_fix({"workerCode": "1", "date": "2026-12-04", "orderState": "men"}, ctx) == ng(ERR_MEN_NOT_OFFERED)
    assert validate_admin_fix({"workerCode": "1", "date": "2026-12-01", "orderState": "bento"}, ctx) == OK  # 過去日も可

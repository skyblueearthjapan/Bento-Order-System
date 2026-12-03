"""domain/calendar.py（MenuService.gs の移植）: 休日・前の平日・締切・受付・画面へ渡す形。

期待値は GAS 版 src/MenuService.gs の動きから作る。2026-12-03 は木曜、12-05 は土曜、12-06 は日曜。
"""
from datetime import date, datetime
from decimal import Decimal

from app import timeutil
from app.domain import calendar as cal
from app.models import AdminUser, CalendarDay, MenuPeriod, Tokuben, Worker


def _ctx(cal_rows=(), periods=(), tokus=(), workers=()):
    return cal.Ctx(
        cal_map={d: {"date": d, "type": t, "weekday": "", "note": ""} for d, t in cal_rows},
        periods=list(periods), tokus=list(tokus), workers=list(workers),
    )


def test_is_holiday_weekend_master_and_work_saturday():
    ctx = _ctx([("2026-12-07", "祝日"), ("2026-12-08", "休日"), ("2026-12-12", "出勤土曜")])
    assert cal.is_holiday(ctx, "2026-12-06")  # 日曜
    assert cal.is_holiday(ctx, "2026-12-05")  # 出勤土曜でない土曜
    assert not cal.is_holiday(ctx, "2026-12-12")  # 出勤土曜
    assert cal.is_holiday(ctx, "2026-12-07") and cal.is_holiday(ctx, "2026-12-08")
    assert not cal.is_holiday(ctx, "2026-12-03")
    assert cal.is_work_saturday(ctx, "2026-12-12") and not cal.is_work_saturday(ctx, "2026-12-05")
    # 暦に無い日は GAS の NaN と同じく休日にしない
    assert not cal.is_holiday(ctx, "2026-02-30")
    # 地図だけを渡しても同じ（担当 M が ctx.cal_map で呼ぶ形）
    assert cal.is_holiday(ctx.cal_map, "2026-12-07")


def test_prev_weekday_biz_skips_holidays_and_work_saturdays():
    ctx = _ctx([("2026-12-05", "出勤土曜"), ("2026-12-07", "祝日")])
    assert cal.prev_weekday_biz(ctx, "2026-12-04") == "2026-12-03"  # 金 → 木
    assert cal.prev_weekday_biz(ctx, "2026-12-05") == "2026-12-04"  # 出勤土曜 → 金
    assert cal.prev_weekday_biz(ctx, "2026-12-07") == "2026-12-04"  # 月（出勤土曜は数えない）
    assert cal.prev_weekday_biz(ctx, "2026-12-08") == "2026-12-04"  # 祝日の翌日 → さらに前の平日


def test_prev_weekday_biz_gives_up_after_30_days_like_gas():
    # 45 日続けて休日 → 30 回さかのぼって見つからなければ 31 日前を返す
    rows = [(date.fromordinal(date(2026, 12, 20).toordinal() - i).isoformat(), "休日") for i in range(1, 46)]
    ctx = _ctx(rows)
    assert cal.prev_weekday_biz(ctx, "2026-12-20") == "2026-11-19"
    assert cal.early_deadline(ctx, "2026-12-20") == datetime(2026, 11, 19, 8, 0, tzinfo=timeutil.JST)


def test_early_deadline_is_8am_jst_of_prev_weekday():
    ctx = _ctx([("2026-12-05", "出勤土曜")])
    dl = cal.early_deadline(ctx, "2026-12-07")
    assert dl == datetime(2026, 12, 4, 8, 0, tzinfo=timeutil.JST)
    assert dl.utcoffset().total_seconds() == 9 * 3600


def test_days_due_on():
    ctx = _ctx([("2026-12-05", "出勤土曜"), ("2026-12-08", "祝日")])
    # 金曜の朝: 出勤土曜・月曜（12-07）。火曜 12-08 は祝日なので飛ばし、水曜 12-09 の前の平日は 12-07
    assert cal.days_due_on(ctx, "2026-12-04") == ["2026-12-05", "2026-12-07"]
    assert cal.days_due_on(ctx, "2026-12-07") == ["2026-12-09"]
    assert cal.days_due_on(ctx, "2026-12-03") == ["2026-12-04"]
    assert cal.days_due_on(ctx, "2026-12-05") == []  # 出勤土曜は平日でない
    assert cal.days_due_on(ctx, "2026-12-06") == []


def test_load_context_reads_tables_like_gas(db):
    db.add_all([
        Worker(seq=1, code="1001", name="山田", dept="製造", location="新工場", staff_type="工場"),
        Worker(seq=2, code="1001", name="山田", dept="総務", location="本社工場", staff_type="事務所"),
        Worker(seq=3, code="", name="空"),
        CalendarDay(date=date(2026, 12, 5), type=" 出勤土曜 "),
        MenuPeriod(id="P2", menu="don", name="丼まつり", start_date=date(2026, 12, 1), end_date=date(2026, 12, 20),
                   active="on", seq=2),
        MenuPeriod(id="P1", menu="men", name="", start_date=date(2026, 11, 1), end_date=date(2026, 11, 30),
                   active="OFF", flyer_file_id="f1", seq=1),
        MenuPeriod(id="P3", menu="bento", start_date=date(2026, 12, 1), end_date=date(2026, 12, 2), active="ON", seq=3),
        MenuPeriod(id="P4", menu="men", start_date=None, end_date=date(2026, 12, 2), active="ON", seq=4),
        Tokuben(id="T1", date=date(2026, 12, 10), name="うなぎ", price=Decimal("1200.0000"), active="ON", seq=1),
        Tokuben(id="T2", date=None, name="日付なし", active="ON", seq=2),
        Tokuben(id="T3", date=date(2026, 11, 10), name="古い", price=None, active="ON", seq=3),
    ])
    db.commit()
    ctx = cal.load_context(db)
    assert [p["id"] for p in ctx.periods] == ["P1", "P2"]  # seq の順、men/don で日付のある行だけ
    assert ctx.periods[0] == {"id": "P1", "menu": "men", "name": "", "from": "2026-11-01", "to": "2026-11-30",
                              "active": False, "flyerId": "f1", "flyerName": ""}
    assert [t["id"] for t in ctx.tokus] == ["T1", "T3"]
    assert ctx.tokus[0]["price"] == 1200 and ctx.tokus[1]["price"] == 0
    assert cal.is_work_saturday(ctx, "2026-12-05")
    # 同じコードの作業員: getWorkerByCode は最初の行、getWorkersMap は最後の行
    assert len(ctx.workers) == 2
    assert cal.worker_by_code(ctx.workers, 1001)["dept"] == "製造"
    assert cal.workers_map(ctx.workers)["1001"]["dept"] == "総務"

    assert cal.public_periods(ctx, "2026-12-01") == [
        {"id": "P2", "menu": "don", "name": "丼まつり", "from": "2026-12-01", "to": "2026-12-20", "flyerId": ""}]
    assert cal.public_tokus(ctx, "2026-12-01") == [
        {"id": "T1", "date": "2026-12-10", "name": "うなぎ", "price": 1200, "flyerId": ""}]
    assert cal.is_offered("don", "2026-12-20", ctx) and not cal.is_offered("don", "2026-12-21", ctx)
    assert not cal.is_offered("men", "2026-11-15", ctx)  # 停止中
    assert cal.is_offered("toku", "2026-12-10", ctx) and not cal.is_offered("toku", "2026-12-11", ctx)
    assert cal.is_offered("bento", "2026-12-11", ctx) and not cal.is_offered("xxx", "2026-12-11", ctx)
    assert cal.toku_on("2026-12-10", ctx)["name"] == "うなぎ"
    assert cal.any_early_offered("2026-12-05", ctx) and cal.has_upcoming("2026-12-20", ctx)
    assert not cal.has_upcoming("2026-12-21", ctx)


def test_to_ymd():
    assert cal.to_ymd("2026/1/5") == "2026-01-05"
    assert cal.to_ymd(" 2026-12-03 ") == "2026-12-03"
    assert cal.to_ymd("abc") == "abc"
    assert cal.to_ymd(None) == "" and cal.to_ymd(date(2026, 1, 2)) == "2026-01-02"


def test_ensure_admin_users_only_when_empty(db):
    cal.ensure_admin_users(db)
    db.commit()
    rows = db.query(AdminUser).order_by(AdminUser.seq).all()
    assert [(r.email, r.name, r.active) for r in rows] == [
        ("imaizumi@lineworks-local.info", "今泉", "ON"), ("admin-01@lineworks-local.info", "管理者", "ON")]
    cal.ensure_admin_users(db)
    db.commit()
    assert db.query(AdminUser).count() == 2


def test_ensure_admin_users_not_again_after_seeded(db):
    # 入れたら kv に印を立てる。印があれば表が空になっても入れ直さない
    from app.constants import KV_ADMIN_USERS_SEEDED
    from app.domain import store

    cal.ensure_admin_users(db)
    db.commit()
    assert store.kv_get(db, KV_ADMIN_USERS_SEEDED)
    db.query(AdminUser).delete()
    db.commit()
    cal.ensure_admin_users(db)
    db.commit()
    assert db.query(AdminUser).count() == 0


def test_ensure_admin_users_skips_when_migrated_mark(db):
    from app.constants import KV_ADMIN_USERS_SEEDED
    from app.domain import store

    store.kv_set(db, KV_ADMIN_USERS_SEEDED, "migrated")
    db.commit()
    cal.ensure_admin_users(db)
    db.commit()
    assert db.query(AdminUser).count() == 0

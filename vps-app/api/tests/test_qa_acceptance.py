"""受け入れテストの道具（tools/qa/acceptance.py）が import で壊れないことと、日付の選び方。

道具はイメージに入らない（docker build --target test の中では飛ばす）。
"""
from __future__ import annotations

import importlib.util
from datetime import datetime, timedelta
from pathlib import Path

import pytest

from app.timeutil import JST

PATH = Path(__file__).resolve().parents[2] / "tools" / "qa" / "acceptance.py"
pytestmark = pytest.mark.skipif(not PATH.exists(), reason="tools/qa はイメージに入っていない")


@pytest.fixture(scope="module")
def acc():
    spec = importlib.util.spec_from_file_location("bento_acceptance", PATH)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def weekday(d: str) -> bool:
    return datetime.strptime(d, "%Y-%m-%d").weekday() < 5


def test_worker_code_is_required(acc):
    with pytest.raises(SystemExit):
        acc.parse_args([])
    assert acc.parse_args(["--worker-code", "1001"]).worker_code == "1001"


def test_pick_bento_date_skips_weekend_and_reserved(acc):
    # 2026-12-04 は金曜。土日を飛ばし、予約のある 12-07 も飛ばして 12-08
    assert acc.pick_bento_date("2026-12-03", weekday, lambda d: d in ("2026-12-04", "2026-12-07")) == "2026-12-08"
    assert acc.pick_bento_date("2026-12-03", lambda d: False, lambda d: False) is None


def test_pick_early_date_needs_deadline_ahead_and_no_period(acc):
    now = datetime(2026, 12, 3, 9, 0, tzinfo=JST)

    def deadline(d: str) -> datetime:  # 前の日の 8:00 とみなす
        x = datetime.strptime(d, "%Y-%m-%d")
        return datetime(x.year, x.month, x.day, 8, 0, tzinfo=JST) - timedelta(days=1)

    # 12-04 は締切（12-03 8:00）を過ぎている。12-07 は麺の期間あり → 丼
    got = acc.pick_early_date("2026-12-03", now, weekday, lambda d: False, deadline,
                              lambda m, d: d == "2026-12-07" and m == "men")
    assert got == ("2026-12-07", "don")
    got = acc.pick_early_date("2026-12-03", now, weekday, lambda d: False, deadline, lambda m, d: False,
                              exclude=("2026-12-07",))
    assert got == ("2026-12-08", "men")


def test_names_used_in_main_exist():
    """main() の中で使う土台の名前が今のコードにある（VPS で初めて動かしたときに import で止まらない）。"""
    from app import auth, timeutil
    from app.domain import calendar as cal
    from app.models import AdminLog, IdempotencyKey, MenuPeriod, OperationLog, Reservation, UserSession  # noqa: F401

    for name in ("_token_hash", "_session_expiry", "SESSION_COOKIE"):
        assert hasattr(auth, name)
    for name in ("load_context", "is_weekday_biz", "early_deadline", "is_offered"):
        assert hasattr(cal, name)
    assert hasattr(timeutil, "now_utc") and hasattr(timeutil, "today_str")
    assert hasattr(AdminLog, "text") and hasattr(OperationLog, "worker_code") and hasattr(MenuPeriod, "name")


def test_deadline_case(acc):
    assert acc.deadline_case("2026-12-03", datetime(2026, 12, 3, 8, 0, tzinfo=JST)) == \
        ("2026-12-03", "当日分の締切(AM8:00)を過ぎています")
    assert acc.deadline_case("2026-12-03", datetime(2026, 12, 3, 7, 59, tzinfo=JST)) == \
        ("2026-12-02", "過去の日付は変更できません")

"""時刻（担当 F）。すべて Asia/Tokyo で明示する（実装仕様 5 章）。

- DB には時差付き（UTC）の時刻を入れる（db.UTCDateTime）。画面・メール・書き出しへは JST の文字にする（serialize.py）。
- 業務の日付の比較は GAS と同じく JST の 'yyyy-MM-dd' 文字列の辞書順。今日は today_str()。
"""
from __future__ import annotations

from datetime import date, datetime, timedelta, timezone
from zoneinfo import ZoneInfo

JST = ZoneInfo("Asia/Tokyo")
UTC = timezone.utc


def now_utc() -> datetime:
    return datetime.now(UTC)


def now_jst() -> datetime:
    """今の日本時間（時差付き）。GAS の new Date() を Asia/Tokyo で見たもの。"""
    return datetime.now(JST)


def today_jst() -> date:
    return now_jst().date()


def today_str() -> str:
    """今日（日本時間）の 'yyyy-MM-dd'。GAS の formatDateYmd(new Date())。"""
    return now_jst().strftime("%Y-%m-%d")


def to_jst(value: datetime) -> datetime:
    """時差付きの日時を日本時間に。時差のない値は UTC とみなす。"""
    if value.tzinfo is None:
        value = value.replace(tzinfo=UTC)
    return value.astimezone(JST)


def parse_jst_until(value: str | None) -> datetime | None:
    """「この日時まで」の設定（日本時間）を datetime にする。空なら None、形が違えば ValueError。

    yyyy-MM-dd HH:mm[:ss]（T 区切りも可）はその時刻まで。yyyy-MM-dd だけならその日の終わりまで（翌日 0 時の手前）。
    """
    text = (value or "").strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M"):
        try:
            return datetime.strptime(text, fmt).replace(tzinfo=JST)
        except ValueError:
            pass
    try:
        day = datetime.strptime(text, "%Y-%m-%d").replace(tzinfo=JST)
    except ValueError:
        raise ValueError(f"日本時間の日時（yyyy-MM-dd HH:mm）の形ではありません: {text}") from None
    return day + timedelta(days=1)

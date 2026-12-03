"""DB の値 → GAS 版と同じ JSON の値（と、その逆）の共通変換（担当 F）。

GAS 版の約束:
- キーは camelCase（SheetService.gs が返す形と同じ名前）
- 空は ''（null を返さない。GAS の String(r[i] || '')）
- 日付は JST の 'yyyy-MM-dd'、日時は JST の 'yyyy-MM-dd HH:mm:ss'（Config.gs formatDateYmd・formatDateTime）
- 有効フラグの判定は trim＋大文字で 'ON'（MenuService._flag）

*_row() は GAS の SheetService が返す 1 行の形（業務の加工前）。加工は domain 側で行う。
"""
from __future__ import annotations

import re
from datetime import date, datetime, time, timezone
from decimal import Decimal
from typing import Any

from app.timeutil import JST

DATETIME_FORMAT = "%Y-%m-%d %H:%M:%S"
DATE_FORMAT = "%Y-%m-%d"


# ===== 値ひとつずつ =====


def _as_jst(value: datetime) -> datetime:
    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)
    return value.astimezone(JST)


def fmt_datetime(value: datetime | None) -> str:
    """日時 → 日本時間の 'yyyy-MM-dd HH:mm:ss'。時差のない値は UTC とみなす。空は ''。"""
    if value is None:
        return ""
    return _as_jst(value).strftime(DATETIME_FORMAT)


def fmt_date(value: date | datetime | None) -> str:
    """日付 → 'yyyy-MM-dd'。datetime が来たら日本時間の日付にする。空は ''。"""
    if value is None:
        return ""
    if isinstance(value, datetime):
        return _as_jst(value).strftime(DATE_FORMAT)
    return value.strftime(DATE_FORMAT)


def fmt_number(value: Decimal | int | float | None) -> int | float | str:
    """数 → JSON の数（整数なら int）。空（None）は ''（シートの空セルと同じ）。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        raise TypeError("真偽値は数として扱えません")
    if isinstance(value, Decimal):
        if value == value.to_integral_value():
            return int(value)
        return float(value)
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def js_number(value: Decimal | int | float | None) -> int | float:
    """GAS の Number(v) || 0（空・数でないものは 0）。特弁の価格など。"""
    if value is None or value == "":
        return 0
    n = fmt_number(value)
    return n if isinstance(n, (int, float)) and n == n else 0


def fmt_text(value: Any) -> str:
    return "" if value is None else str(value)


def flag_on(value: Any) -> bool:
    """MenuService._flag / SheetService の String(v || '').trim().toUpperCase() === 'ON'。"""
    return fmt_text(value).strip().upper() == "ON"


_YMD_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")
_DT_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$")


def parse_ymd(value: str | date | None) -> date | None:
    """'yyyy-MM-dd' → date。空は None。形が違う・暦に無い日は ValueError。"""
    if value is None:
        return None
    if isinstance(value, datetime):
        return _as_jst(value).date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    m = _YMD_RE.match(text)
    if not m:
        raise ValueError(f"日付の形が違います: {text!r}")
    return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))


def parse_datetime_jst(value: str | datetime | date | None) -> datetime | None:
    """'yyyy-MM-dd HH:mm:ss'（日本時間）→ 時差付き datetime（UTC）。

    時刻が欠けた値（'yyyy-MM-dd'）は日本時間の 0 時として読む。空は None。形が違えば ValueError。
    """
    if value is None:
        return None
    if isinstance(value, datetime):
        if value.tzinfo is None:
            value = value.replace(tzinfo=JST)
        return value.astimezone(timezone.utc)
    if isinstance(value, date):
        return datetime.combine(value, time(0, 0), tzinfo=JST).astimezone(timezone.utc)
    text = str(value).strip()
    if not text:
        return None
    m = _DT_RE.match(text)
    if not m:
        raise ValueError(f"日時の形が違います: {text!r}")
    y, mo, d, hh, mm, ss = m.groups()
    local = datetime(int(y), int(mo), int(d), int(hh or 0), int(mm or 0), int(ss or 0), tzinfo=JST)
    return local.astimezone(timezone.utc)


def json_default(value: Any) -> Any:
    """json.dumps の default（rpc の応答で使う）。日時は JST の文字、日付は 'yyyy-MM-dd'、Decimal は数。"""
    if isinstance(value, datetime):
        return fmt_datetime(value)
    if isinstance(value, date):
        return fmt_date(value)
    if isinstance(value, Decimal):
        return fmt_number(value)
    raise TypeError(f"JSON にできない値です: {type(value).__name__}")


# ===== 表の 1 行 → GAS 版の行オブジェクト =====


def reservation_row(r) -> dict[str, Any]:
    """models.Reservation → SheetService.getReservationsInRange の 1 件（9 キー）。"""
    return {
        "workerCode": fmt_text(r.worker_code),
        "workerName": fmt_text(r.worker_name),
        "dept": fmt_text(r.dept),
        "staffType": fmt_text(r.staff_type),
        "date": fmt_date(r.date),
        "orderState": fmt_text(r.order_state),
        "location": fmt_text(r.location),
        "updatedAt": fmt_datetime(r.updated_at),
        "updatedBy": fmt_text(r.updated_by),
    }


def worker_row(w) -> dict[str, Any]:
    """models.Worker → SheetService.getWorkers の 1 件（code・name・dept・location・staffType）。"""
    return {
        "code": fmt_text(w.code).strip(),
        "name": fmt_text(w.name).strip(),
        "dept": fmt_text(w.dept).strip(),
        "location": fmt_text(w.location).strip(),
        "staffType": fmt_text(w.staff_type).strip(),
    }


def calendar_row(c) -> dict[str, Any]:
    """models.CalendarDay → SheetService.getCalendar の 1 件（date・type・weekday・note）。"""
    return {
        "date": fmt_date(c.date),
        "type": fmt_text(c.type).strip(),
        "weekday": fmt_text(c.weekday).strip(),
        "note": fmt_text(c.note).strip(),
    }

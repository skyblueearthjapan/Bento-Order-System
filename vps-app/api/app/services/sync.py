"""マスタ同期（src/MasterSync.gs の syncAll の移植。担当 D）。worker が毎日 8:00 に呼ぶ。

外部マスタ（config の MASTER_SOURCE_SPREADSHEET_ID。読むだけ。どの環境からも書かない）の
作業員マスタ（gid 684189184 の A〜F）と社内カレンダーマスタ（gid 757513238 の A〜D）を読み、
DB の workers・calendar を全置換する。gid からタブの名前を引く（GAS の _getSourceSheetByGid と同じ）。

GAS と同じにすること:
- 2 行目から読む。A 列が空（JS の偽: ''・0・false）の行を落とす。
- 値は String(v || '').trim()。作業員コードは String(r[0]).trim()（数値のセル 1001 → '1001'）。
- workers は行の順に seq を振って全置換する（同じコードの行も残す。最初・最後の行の引き分けは読む側が GAS と同じにする）。
- カレンダーの日付は、日付のセルなら日本時間の yyyy-MM-dd（formatDateYmd）、文字ならそのまま trim。
  GAS は文字の日付を「その文字のまま」比べるので、'yyyy-MM-dd' の形でない文字の日は効かない。DB は date の列なので、
  その形でない行は入れずに警告に出す（GAS で効かない日は VPS でも効かない）。
  同じ日付が 2 行あれば後の行を残す（MenuService.getCalendarMap と同じ。警告に出す）。

VPS で足した守り（GAS には無い）: 元のタブが無い・空・有効な行が 0・読めないときは、その表を上書きしない。
1 つの表の失敗で、もう 1 つの表を止めない。上書きしなかった表があれば success は false（sync_runs に失敗として残る）。
commit は呼ぶ側（worker）がする。
"""

from __future__ import annotations

import logging
import re
from datetime import date
from typing import Any, Optional

from sqlalchemy import delete

from app.config import MASTER_CALENDAR_GID, MASTER_WORKER_GID
from app.models import CalendarDay, Worker
from app.services import sheet_codec as codec
from app.services.sheets import SheetsApi, quote_sheet, sheet_timezone

log = logging.getLogger(__name__)

_YMD_STRICT = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def _falsy(value: Any) -> bool:
    """JS の偽（''・0・false・null）。"""
    return value is None or value == "" or value is False or (codec.is_number(value) and value == 0)


def gas_text(value: Any) -> str:
    """String(v || '').trim()。"""
    return "" if _falsy(value) else codec.js_string(value).strip()


def title_by_gid(props: dict, gid: int) -> Optional[str]:
    for s in props.get("sheets", []):
        p = s.get("properties") or {}
        if int(p.get("sheetId", -1)) == int(gid):
            return p.get("title")
    return None


def parse_workers(values: list) -> list:
    """元のタブの 2 行目からの値（A〜F）→ workers の dict（seq は行の順）。"""
    rows = []
    for raw in values:
        r = (list(raw) + [""] * 6)[:6]
        if _falsy(r[0]):
            continue
        code = codec.js_string(r[0]).strip()
        if not code:  # 空白だけのコードは GAS の読み（getWorkers の filter）で落ちる
            continue
        rows.append({"seq": len(rows) + 1, "code": code, "name": gas_text(r[1]), "dept": gas_text(r[2]),
                     "task": gas_text(r[3]), "location": gas_text(r[4]), "staff_type": gas_text(r[5])})
    return rows


def parse_calendar(values: list, formatted: Optional[list], sheet_tz, warnings: list) -> list:
    """元のタブの 2 行目からの値（A〜D）→ calendar の dict（日付の順。同じ日付は後の行）。"""
    by_date: dict[date, dict] = {}
    for i, raw in enumerate(values):
        r = (list(raw) + [""] * 4)[:4]
        if _falsy(r[0]):
            continue
        frow = formatted[i] if formatted is not None and i < len(formatted) else []
        shown = frow[0] if frow else None
        if codec.is_number(r[0]) and (formatted is None or codec.looks_like_date_display(shown)):
            day = codec.serial_to_datetime(r[0], sheet_tz).date()
        else:
            text = codec.js_string(r[0]).strip()
            if not _YMD_STRICT.match(text) or codec.parse_ymd_text(text) is None:
                warnings.append(f"カレンダー {i + 2}行目: 日付の形でない値 {text!r} は入れません（GAS でも効かない行）")
                continue
            day = codec.parse_ymd_text(text)
        if day in by_date:
            warnings.append(f"カレンダー {i + 2}行目: 日付 {day:%Y-%m-%d} が重なっています（後の行を残します）")
        by_date[day] = {"date": day, "type": gas_text(r[1]), "weekday": gas_text(r[2]), "note": gas_text(r[3])}
    return [by_date[d] for d in sorted(by_date)]


def _replace(db, model, rows: list) -> None:
    with db.begin_nested():
        db.execute(delete(model))
        db.execute(model.__table__.insert(), rows)


def sync_all(db, api: Optional[SheetsApi] = None, app_settings: Any = None) -> dict:
    """戻り値: {success, workers: {count[, error]}, calendar: {count[, error]}, count, warnings}。"""
    from app.config import get_settings

    settings = app_settings or get_settings()
    source_id = settings.master_source_spreadsheet_id
    result: dict = {"success": False, "workers": {"count": 0}, "calendar": {"count": 0}, "count": 0, "warnings": []}
    try:
        if api is None:
            api = SheetsApi.for_db(db, settings)
        props = api.get_sheet_props(source_id)
        tz = sheet_timezone(props)
    except Exception as error:  # noqa: BLE001 - 読めないときは何も上書きしない
        message = f"外部マスタを読めません: {type(error).__name__}: {error}"
        result["workers"]["error"] = result["calendar"]["error"] = message
        log.warning("sync_all: %s", message)
        return result

    plan = (("workers", MASTER_WORKER_GID, "F", Worker), ("calendar", MASTER_CALENDAR_GID, "D", CalendarDay))
    ok = 0
    for name, gid, last_col, model in plan:
        try:
            title = title_by_gid(props, gid)
            if title is None:
                result[name]["error"] = f"source sheet not found (gid={gid})"
                continue
            a1 = f"{quote_sheet(title)}!A2:{last_col}"
            values = api.read_values(source_id, a1, "UNFORMATTED_VALUE")
            if name == "workers":
                rows = parse_workers(values)
            else:
                formatted = api.read_values(source_id, a1, "FORMATTED_VALUE")
                rows = parse_calendar(values, formatted, tz, result["warnings"])
            if not rows:
                result[name]["error"] = "no data（今のデータを残します）"
                continue
            _replace(db, model, rows)
            result[name]["count"] = len(rows)
            ok += 1
        except Exception as error:  # noqa: BLE001 - 1 表の失敗で残りを止めない
            result[name]["error"] = f"{type(error).__name__}: {error}"
            log.warning("sync_all %s: %s", name, result[name]["error"])
    result["success"] = ok == len(plan)
    result["count"] = result["workers"]["count"] + result["calendar"]["count"]
    log.info("syncAll completed: workers=%s, calendar=%s", result["workers"], result["calendar"])
    return result

"""総務がシートで直す 3 タブ（notices・admin_users・mail_recipients）をシートから DB へ読み込む（担当 I）。

GAS 版ではこの 3 タブを直す画面が無く、総務がスプレッドシートを直接直している。VPS でも使い勝手を変えないため、
この 3 タブは**シートが正**とする。worker が 5 分ごとに読み込み（settingsIntake）、書き出し（export_all）では書かない。

- 読む先は書き出し先と同じシート（safety.export_spreadsheet_id()。staging はステージング用、本番は本番のシート）。
  読むだけで、シートには書かない。
- 見出しが決まり（sheet_codec）と同じときだけ、その表を全置換する（seq でシートの行の順を保つ）。
- タブが無い・読めない・見出しが違う・値が読めないときは、その表に触れずに理由を残す（success は false）。
  1 つの表の失敗で、ほかの表を止めない。
- admin_users は読んだ結果が 0 行なら置き換えない（総務が締め出されないように。BOOTSTRAP_ADMINS は別に常に管理者）。
  notices・mail_recipients は 0 行でも置き換える（notices は 0 行が正常）。
- 中身が変わらなければ書かない。commit は呼ぶ側（worker）がする。結果は worker が sync_runs
  （kind='schedule:settingsIntake'）に残す。
"""

from __future__ import annotations

import logging
from typing import Any, Optional

from sqlalchemy import delete, select

from app import safety
from app.db import Base
from app.services import sheet_codec as codec
from app.services.sheets import SHEET_OWNED_TABLES, SheetsApi, quote_sheet, sheet_timezone, sheet_titles

log = logging.getLogger(__name__)

# 0 行なら置き換えない表
KEEP_WHEN_EMPTY = ("admin_users",)


def _db_rows(db, table) -> list:
    spec = codec.TABLES[table.name]
    return [dict(r._mapping) for r in db.execute(select(table).order_by(table.c[spec.order_key]))]


def intake_settings(db, api: Optional[SheetsApi] = None, app_settings: Any = None) -> dict:
    """戻り値: {success, count, changed, <表名>: {count, changed[, error]}, warnings}。"""
    from app import models  # noqa: F401 - 表を読み込む

    result: dict = {"success": False, "count": 0, "changed": 0, "warnings": []}
    for table in SHEET_OWNED_TABLES:
        result[table] = {"count": 0, "changed": False}
    try:
        source = safety.export_spreadsheet_id(app_settings)
        if api is None:
            api = SheetsApi.for_db(db, app_settings)
        props = api.get_sheet_props(source)
        tz = sheet_timezone(props)
        titles = sheet_titles(props)
    except Exception as error:  # noqa: BLE001 - 読めないときは何も置き換えない
        message = f"シートを読めません: {type(error).__name__}: {error}"
        for table in SHEET_OWNED_TABLES:
            result[table]["error"] = message
        log.warning("intake_settings: %s", message)
        return result

    ok = 0
    for name in SHEET_OWNED_TABLES:
        spec = codec.TABLES[name]
        try:
            if spec.sheet not in titles:
                result[name]["error"] = f"タブ「{spec.sheet}」がありません（今のデータを残します）"
                continue
            a1 = f"{quote_sheet(spec.sheet)}!A1:{spec.last_col}"
            values = api.read_values(source, a1, "UNFORMATTED_VALUE")
            formatted = api.read_values(source, a1, "FORMATTED_VALUE")
            read = codec.decode_table(name, values, formatted, tz)  # 見出しが違えば CodecError
            result["warnings"] += read.warnings
            rows = read.rows
            if not rows and name in KEEP_WHEN_EMPTY:
                result[name]["error"] = "0 行です（総務が締め出されないよう、今のデータを残します）"
                continue
            target = Base.metadata.tables[name]
            result[name]["count"] = len(rows)
            if _db_rows(db, target) != rows:
                with db.begin_nested():
                    db.execute(delete(target))
                    if rows:
                        db.execute(target.insert(), rows)
                result[name]["changed"] = True
                result["changed"] += 1
            ok += 1
        except Exception as error:  # noqa: BLE001 - 1 表の失敗で残りを止めない
            result[name]["error"] = f"{type(error).__name__}: {error}"
            log.warning("intake_settings %s: %s", name, result[name]["error"])
    result["success"] = ok == len(SHEET_OWNED_TABLES)
    result["count"] = sum(result[t]["count"] for t in SHEET_OWNED_TABLES)
    log.info("settingsIntake: %s", {t: result[t] for t in SHEET_OWNED_TABLES})
    return result

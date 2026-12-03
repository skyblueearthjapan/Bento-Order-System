"""Google Sheets API v4 の読み書き（DELEGATE_EMAIL の委任トークン）。

この上半分（API 部分）は担当 F の土台。書き出し（export_all(db) -> dict）は担当 D がこのファイルの下に足す。

- 書く操作は、直前に必ず safety.assert_writable_spreadsheet を通す。
  データの書き出し先（staging は STAGING_SPREADSHEET_ID、production は本番データのシート）は ID で許す。
  それ以外（月度ファイル・一時ファイル）は、Drive の parents をたどって出力フォルダの中にあることを確かめてから書く。
  外部マスタへはどの環境からも書かない。
- 読む操作は照合しない（外部マスタ・本番シートを読むのは許す）。
- 429・5xx は指数的に待って 4 回まで送り直す。

使い方:
    api = SheetsApi.for_db(db)
    rows = api.read_values(sid, "'reservations'!A1:I", render="UNFORMATTED_VALUE")
    props = api.get_sheet_props(sid)          # {"properties": {...}, "sheets": [{"properties": {...}}, ...]}
    api.values_batch_update(sid, [{"range": "'シート1'!A1:B1", "values": [["a", "b"]]}])
    api.batch_update(sid, [{"addSheet": {"properties": {"title": "x"}}}])
"""

from __future__ import annotations

import logging
import time
import urllib.parse
from typing import Any, Callable, Optional

from app import safety

log = logging.getLogger(__name__)

API_BASE = "https://sheets.googleapis.com/v4/spreadsheets"
RETRY_STATUS = (429, 500, 502, 503, 504)


class SheetsError(RuntimeError):
    pass


class SheetsApi:
    """credentials_provider は委任の Credentials を返す関数。

    ancestors_provider(file_id) -> list[str] はファイルの祖先（近い順）。既定は同じ委任で Drive の parents をたどる。
    session_factory・sleep・ancestors_provider はテスト用。
    """

    def __init__(self, credentials_provider: Callable[[], Any], timeout: float = 60.0, retries: int = 4,
                 session_factory: Callable[[Any], Any] | None = None, app_settings: Any = None,
                 sleep: Callable[[float], None] = time.sleep,
                 ancestors_provider: Callable[[str], list[str]] | None = None):
        self._credentials_provider = credentials_provider
        self._timeout = timeout
        self._retries = retries
        self._session_factory = session_factory
        self._sleep = sleep
        self._ancestors_provider = ancestors_provider
        self._checked: set[str] = set()
        self.app_settings = app_settings

    @classmethod
    def for_db(cls, db, app_settings: Any = None) -> "SheetsApi":
        from app.google_delegate import get_delegate_credentials

        creds = get_delegate_credentials(db, app_settings)
        return cls(lambda: creds, app_settings=app_settings)

    def _session(self):
        creds = self._credentials_provider()
        if self._session_factory is not None:
            return self._session_factory(creds)
        from google.auth.transport.requests import AuthorizedSession

        return AuthorizedSession(creds)

    def _call(self, method: str, url: str, *, params: Optional[dict] = None, body: Optional[dict] = None) -> dict:
        session = self._session()
        for attempt in range(self._retries + 1):
            resp = session.request(method, url, params=params, json=body, timeout=self._timeout)
            if resp.status_code in RETRY_STATUS and attempt < self._retries:
                self._sleep(min(2 ** attempt, 30))
                continue
            if resp.status_code >= 400:
                raise SheetsError(f"Sheets API {method} が失敗しました（{resp.status_code}）: {resp.text[:500]}")
            return resp.json() if resp.content else {}
        raise SheetsError("Sheets API の再試行が尽きました。")  # pragma: no cover

    def _ancestors(self, file_id: str) -> list[str]:
        if self._ancestors_provider is not None:
            return self._ancestors_provider(file_id)
        from app.services.drive import DriveClient

        drive = DriveClient(self._credentials_provider, session_factory=self._session_factory,
                            app_settings=self.app_settings)
        return drive.ancestors(file_id)

    def _writable(self, spreadsheet_id: str) -> None:
        """書く前の照合。ID で許すシート以外は、Drive の祖先をたどって出力フォルダの中か確かめる（1 回確かめたら覚える）。"""
        if spreadsheet_id in self._checked:
            return
        fixed = safety.fixed_writable_spreadsheet_ids(self.app_settings)
        if spreadsheet_id in fixed or spreadsheet_id in safety.NEVER_WRITABLE_SPREADSHEET_IDS:
            safety.assert_writable_spreadsheet(spreadsheet_id, settings=self.app_settings)
        else:
            safety.assert_writable_spreadsheet(spreadsheet_id, ancestor_ids=self._ancestors(spreadsheet_id),
                                               settings=self.app_settings)
        self._checked.add(spreadsheet_id)

    # ----- 読む -----

    def get_sheet_props(self, spreadsheet_id: str) -> dict:
        """スプレッドシートとタブの情報（題名・タイムゾーン・sheetId・行数と列数・固定行）。"""
        fields = "properties(title,timeZone,locale),sheets(properties(sheetId,title,index,gridProperties))"
        return self._call("GET", f"{API_BASE}/{spreadsheet_id}", params={"fields": fields})

    def read_values(self, spreadsheet_id: str, a1: str, render: str = "UNFORMATTED_VALUE") -> list:
        """値（行の 2 次元配列）。render は UNFORMATTED_VALUE（日時はシリアル値）か FORMATTED_VALUE。"""
        params = {"valueRenderOption": render, "dateTimeRenderOption": "SERIAL_NUMBER", "majorDimension": "ROWS"}
        url = f"{API_BASE}/{spreadsheet_id}/values/{urllib.parse.quote(a1, safe='')}"
        return self._call("GET", url, params=params).get("values", [])

    # ----- 書く（安全装置を通す） -----

    def values_batch_update(self, spreadsheet_id: str, data: list, input_option: str = "RAW") -> dict:
        """data は [{"range": "'タブ'!A1:C2", "values": [[...], ...]}, ...]。"""
        self._writable(spreadsheet_id)
        return self._call("POST", f"{API_BASE}/{spreadsheet_id}/values:batchUpdate",
                          body={"valueInputOption": input_option, "data": data})

    def batch_update(self, spreadsheet_id: str, requests: list) -> dict:
        """spreadsheets.batchUpdate（タブの追加・書式・色・固定・列幅・行の削除など）。"""
        self._writable(spreadsheet_id)
        return self._call("POST", f"{API_BASE}/{spreadsheet_id}:batchUpdate", body={"requests": requests})

    def batch_clear(self, spreadsheet_id: str, ranges: list) -> dict:
        self._writable(spreadsheet_id)
        return self._call("POST", f"{API_BASE}/{spreadsheet_id}/values:batchClear", body={"ranges": ranges})


# ===== 小道具 =====

def quote_sheet(title: str) -> str:
    return "'" + title.replace("'", "''") + "'"


def column_letter(index: int) -> str:
    """0 始まりの列番号 → A, B, ..., Z, AA。"""
    letters = ""
    n = index + 1
    while n:
        n, rest = divmod(n - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def sheet_titles(props: dict) -> list:
    return [s["properties"]["title"] for s in props.get("sheets", [])]


def sheet_id_by_title(props: dict, title: str) -> int | None:
    for s in props.get("sheets", []):
        if s["properties"]["title"] == title:
            return int(s["properties"]["sheetId"])
    return None


# ===== 書き出し（担当 D がここから下に export_all(db) -> dict を足す） =====

from datetime import tzinfo as _tzinfo  # noqa: E402

from app.services import sheet_codec as codec  # noqa: E402


class ExportStopped(SheetsError):
    """書き出しの歯止めにかかった（どのタブにも書いていない）。"""


def sheet_timezone(props: dict) -> _tzinfo:
    """スプレッドシートの時間帯（シリアル値の壁時計）。既定は日本時間。"""
    name = (props.get("properties") or {}).get("timeZone") or "Asia/Tokyo"
    if name in ("Asia/Tokyo", "Japan"):
        return codec.JST
    from zoneinfo import ZoneInfo

    return ZoneInfo(name)


def _require_tabs(props: dict, tables) -> None:
    titles = sheet_titles(props)
    missing = [codec.TABLES[t].sheet for t in tables if codec.TABLES[t].sheet not in titles]
    if missing:
        raise SheetsError(f"タブがありません: {', '.join(missing)}（別のシートを指していないか確かめてください）。")


# ----- 読む（移行ツール用。何も書かない） -----

def read_tables(api: SheetsApi, spreadsheet_id: str, tables=None) -> dict:
    """11 タブを UNFORMATTED と FORMATTED で読み、表名 → sheet_codec.TableRead を返す。

    戻り値の "_timeZone" はシートの時間帯の名前。タブが無い・見出しが決まりと違えば止める。
    """
    props = api.get_sheet_props(spreadsheet_id)
    names = list(tables or codec.TABLE_ORDER)
    _require_tabs(props, names)
    tz = sheet_timezone(props)
    result: dict = {"_timeZone": (props.get("properties") or {}).get("timeZone") or ""}
    for table in names:
        a1 = quote_sheet(codec.TABLES[table].sheet)
        values = api.read_values(spreadsheet_id, a1, "UNFORMATTED_VALUE")
        formatted = api.read_values(spreadsheet_id, a1, "FORMATTED_VALUE")
        result[table] = codec.decode_table(table, values, formatted, tz)
    return result


# ----- 書き出し（DB → 今のシートの今のタブ。worker が毎晩 2:00、EXPORT_HOURLY_UNTIL までは毎時 30 分） -----

# DB が 0 行なら止めるタブ
MUST_HAVE_ROWS = ("reservations", "workers")
# 「シートより DB の行が少なければ止める」タブ（アプリに行を消す道が無い。減ったら DB の欠けか、シートを手で足した印）
STRICT_NO_SHRINK = ("admin_users", "admin_log", "operation_log", "notices", "mail_recipients")
# 「シートの行数の半分未満なら止める」タブ（予約の取消・期間と特弁の削除・マスタの同期で行が減るのが正常）。
# reservations 以外は小さい表なので、減った行が 3 行以上のときだけ止める（1 つしかない期間を消して止まらないように）
HALF_SHRINK = ("reservations", "workers", "calendar", "menu_periods", "tokuben")


def read_db_tables(db) -> dict:
    """DB の 11 表を、シートに書く行の順（seq の順。calendar は日付の順）の dict のリストで読む。"""
    from sqlalchemy import select

    from app import models  # noqa: F401 - すべての表を読み込む
    from app.db import Base

    result = {}
    for table in codec.TABLE_ORDER:
        target = Base.metadata.tables[table]
        spec = codec.TABLES[table]
        order = [target.c[spec.order_key]] if spec.order_key else []
        order += [c for c in target.primary_key.columns if c.name != spec.order_key]
        result[table] = [dict(r._mapping) for r in db.execute(select(target).order_by(*order))]
    return result


def _sheet_row_count(values: list, width: int) -> int:
    """見出しを除き、決まりの列のどれかに値がある行の数。"""
    return sum(1 for row in values[1:] if not codec.row_is_empty((list(row) + [""] * width)[:width]))


def shrink_problem(table: str, db_count: int, sheet_count: int) -> Optional[str]:
    """書き出しの歯止め。止める理由の文か None。"""
    sheet = codec.TABLES[table].sheet
    if table in MUST_HAVE_ROWS and db_count == 0:
        return f"DB の {table} が 0 行です（シート「{sheet}」は {sheet_count} 行）"
    if table in STRICT_NO_SHRINK and db_count < sheet_count:
        return f"DB の {table}（{db_count} 行）がシート「{sheet}」の今の行数（{sheet_count} 行）より少ないです"
    if table in HALF_SHRINK and db_count * 2 < sheet_count:
        if table == "reservations" or sheet_count - db_count >= 3:
            return f"DB の {table}（{db_count} 行）がシート「{sheet}」の今の行数（{sheet_count} 行）の半分未満です"
    return None


def export_tables(api: SheetsApi, spreadsheet_id: str, tables: dict) -> dict:
    """表名 → 並べた dict のリストで、スプレッドシートの 11 タブを差し替える。戻り値はタブ名 → 行数。

    - 全タブの見出し（1 行目の左から）と今の行数を先に読み、1 つでも決まりと違う・歯止めにかかれば、
      どのタブにも書かない（ExportStopped）。見出しが空のタブには見出しを書く。タブが無ければ止める（作らない）。
    - 先にデータを書き（RAW。1 回の values:batchUpdate）、その後で余りの行（前回より減った分）を消す。
      途中で失敗しても行が減りすぎない。決まりの列より右の列と、ほかのタブには触れない。
    - 書く操作はすべて SheetsApi の中で safety.assert_writable_spreadsheet を通る（書く直前の照合）。
    """
    for table in MUST_HAVE_ROWS:
        if not tables.get(table):
            raise ExportStopped(f"DB の {table} が 0 行のため、シートを空にしないよう書き出しを止めました。")
    props = api.get_sheet_props(spreadsheet_id)
    names = [t for t in codec.TABLE_ORDER if t in tables]
    _require_tabs(props, names)

    plans, problems = [], []
    for table in names:
        spec = codec.TABLES[table]
        current = api.read_values(spreadsheet_id, f"{quote_sheet(spec.sheet)}!A1:{spec.last_col}",
                                  "FORMATTED_VALUE")
        header = current[0] if current else []
        if any(codec.js_string(h).strip() for h in header):
            problem = codec.header_problem(spec, header)
            if problem:
                problems.append(problem)
                continue
        problem = shrink_problem(table, len(tables[table]), _sheet_row_count(current, len(spec.columns)))
        if problem:
            problems.append(problem)
            continue
        plans.append((spec, [codec.db_to_sheet_row(table, r) for r in tables[table]]))
    if problems:
        raise ExportStopped("書き出しを止めました（どのタブにも書いていません）: " + " ／ ".join(problems))

    data = []
    for spec, values in plans:
        sheet = quote_sheet(spec.sheet)
        data.append({"range": f"{sheet}!A1:{spec.last_col}1", "values": [list(spec.headers)]})
        if values:
            data.append({"range": f"{sheet}!A2:{spec.last_col}{len(values) + 1}", "values": values})
    api.values_batch_update(spreadsheet_id, data, input_option="RAW")
    # 余りの行を消す。消す範囲の始まりがタブの行数（グリッド）を超えると API が 400 を返すので、
    # その場合は消す行が無いとみなして飛ばす（書いた後の行数が増えた分は values の書き込みでグリッドが広がる）
    grid_rows = {s["properties"]["title"]: (s["properties"].get("gridProperties") or {}).get("rowCount")
                 for s in props.get("sheets", [])}
    clears = []
    for spec, values in plans:
        start = len(values) + 2
        rows = grid_rows.get(spec.sheet)
        if rows is None or start <= rows:
            clears.append(f"{quote_sheet(spec.sheet)}!A{start}:{spec.last_col}")
    if clears:
        api.batch_clear(spreadsheet_id, clears)
    return {spec.sheet: len(values) for spec, values in plans}


# シートが正の表（総務がシートを直す。services/settings_intake が 5 分ごとに DB へ読み込む）。書き出しでは書かない
SHEET_OWNED_TABLES = ("notices", "admin_users", "mail_recipients")


def export_all(db, api: Optional[SheetsApi] = None, app_settings: Any = None) -> dict:
    """DB の 11 表のうち SHEET_OWNED_TABLES を除く 8 表を書き出し先（safety.export_spreadsheet_id()。
    staging はステージング用、本番は本番のシート）へ書く。SHEET_OWNED_TABLES のタブには触れない。

    全タブの差し替えなので、何度動いても同じ結果になる。結果は worker が sync_runs（kind='schedule:exportAll'）に
    残す（rowCount が row_count、counts が message）。歯止めにかかれば ExportStopped（sync_runs に失敗として残る）。
    戻り値: {"spreadsheetId", "counts": {タブ名: 行数}, "rowCount": 合計}。
    """
    target = safety.export_spreadsheet_id(app_settings)
    if api is None:
        api = SheetsApi.for_db(db, app_settings)
    tables = {t: rows for t, rows in read_db_tables(db).items() if t not in SHEET_OWNED_TABLES}
    counts = export_tables(api, target, tables)
    return {"spreadsheetId": target, "counts": counts, "rowCount": sum(counts.values())}

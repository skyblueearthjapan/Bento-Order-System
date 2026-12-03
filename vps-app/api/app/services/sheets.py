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

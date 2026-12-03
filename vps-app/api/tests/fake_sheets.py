"""テスト用の偽の Google Sheets（外へはつながない）。担当 D のテスト（移行・書き出し・マスタ同期）で使う。

参照実装（主）の tests/fake_sheets.py を写して、お弁当の 11 タブと外部マスタの gid に合わせたもの。
SheetsApi に session_factory として渡すと、本物の SheetsApi（安全装置の照合を含む）がこの偽物と話す。
    fake = FakeSheets({"sid": {"reservations": [[...], ...]}})
    api = fake.api(settings)
タブの値は UNFORMATTED（日時はシリアル値）。serial() で作った値は FORMATTED_VALUE で日付の表示（yyyy/MM/dd）になる。
"""
from __future__ import annotations

import re
import urllib.parse
from datetime import datetime

from app.services.sheets import API_BASE, SheetsApi

_EPOCH = datetime(1899, 12, 30)


class DateSerial(float):
    """日付・日時のセルのシリアル値（FORMATTED_VALUE では表示の文字になる）。"""

    display: str = ""


def serial(text: str) -> DateSerial:
    """'yyyy-MM-dd[ HH:mm:ss]'（シートの時間帯の壁時計）→ シリアル値。"""
    fmt = "%Y-%m-%d %H:%M:%S" if " " in text else "%Y-%m-%d"
    moment = datetime.strptime(text, fmt)
    value = DateSerial((moment - _EPOCH).total_seconds() / 86400)
    value.display = moment.strftime("%Y/%m/%d %H:%M:%S" if " " in text else "%Y/%m/%d")
    return value


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _parse_a1(a1: str):
    m = re.match(r"^'((?:[^']|'')*)'(?:!([A-Z]+)(\d*)(?::([A-Z]+)(\d*))?)?$", a1)
    assert m, a1
    title = m.group(1).replace("''", "'")
    if not m.group(2):
        return title, 0, 0, None, None
    c1, r1, c2, r2 = m.group(2), m.group(3), m.group(4) or m.group(2), m.group(5)
    return title, int(r1 or 1) - 1, _col_index(c1), (int(r2) - 1 if r2 else None), _col_index(c2)


def _fmt(value):
    if isinstance(value, DateSerial):
        return value.display
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return "" if value is None else str(value)


class Resp:
    def __init__(self, status=200, payload=None):
        self.status_code = status
        self._payload = payload if payload is not None else {}
        self.text = str(self._payload)
        self.content = b"x"

    def json(self):
        return self._payload


class FakeSheets:
    """books: sid → {タブ名: 2 次元配列}。sheet_ids: sid → {タブ名: gid}（無ければ並びの番号）。"""

    def __init__(self, books: dict, sheet_ids: dict | None = None, time_zone: str = "Asia/Tokyo"):
        self.books = {sid: {t: [list(r) for r in rows] for t, rows in tabs.items()} for sid, tabs in books.items()}
        self.sheet_ids = sheet_ids or {}
        self.time_zone = time_zone
        self.calls: list = []
        self.fail_get: set = set()  # このタブ名を読むと 500

    def api(self, settings) -> SheetsApi:
        # ID で許すシート以外は出力フォルダの中にない（祖先なし）ものとして照合させる
        return SheetsApi(lambda: None, session_factory=lambda creds: self, app_settings=settings,
                         sleep=lambda s: None, retries=0, ancestors_provider=lambda file_id: [])

    def writes(self) -> list:
        return [c for c in self.calls if c[0] in ("POST", "PUT")]

    # ----- requests.Session の request と同じ形 -----

    def request(self, method, url, params=None, json=None, timeout=None):
        self.calls.append((method, url, params, json))
        assert url.startswith(API_BASE + "/")
        rest = url[len(API_BASE) + 1:]
        sid, _, tail = rest.partition("/")
        if ":" in sid and not tail:
            sid, _, tail = sid.partition(":")
            tail = ":" + tail
        if sid not in self.books:
            return Resp(404, {"error": "not found"})
        book = self.books[sid]
        if method == "GET" and not tail:
            ids = self.sheet_ids.get(sid, {})
            return Resp(200, {"properties": {"title": "fake", "timeZone": self.time_zone},
                              "sheets": [{"properties": {"sheetId": ids.get(t, i), "title": t,
                                                         "gridProperties": {"rowCount": max(len(book[t]), 1)}}}
                                         for i, t in enumerate(book)]})
        if method == "GET" and tail.startswith("values/"):
            a1 = urllib.parse.unquote(tail[len("values/"):])
            title, r0, c0, r1, c1 = _parse_a1(a1)
            if title in self.fail_get:
                return Resp(500, {"error": "backend"})
            if title not in book:
                return Resp(400, {"error": "Unable to parse range"})
            formatted = params.get("valueRenderOption") == "FORMATTED_VALUE"
            out = []
            for row in book[title][r0:(r1 + 1 if r1 is not None else None)]:
                cells = row[c0:(c1 + 1 if c1 is not None else None)]
                cells = [_fmt(v) for v in cells] if formatted else list(cells)
                while cells and cells[-1] in ("", None):
                    cells = cells[:-1]
                out.append(cells)
            while out and not out[-1]:
                out.pop()
            return Resp(200, {"values": out} if out else {})
        if method == "POST" and tail == "values:batchUpdate":
            assert json["valueInputOption"] == "RAW"
            for entry in json["data"]:
                self._write(book, entry["range"], entry["values"])
            return Resp(200, {})
        if method == "POST" and tail == "values:batchClear":
            for a1 in json["ranges"]:
                title, r0, _, _, _ = _parse_a1(a1)
                if r0 + 1 > max(len(book[title]), 1):  # 本物と同じく、グリッドの外の範囲は 400
                    return Resp(400, {"error": {"message": f"Range ({a1}) exceeds grid limits"}})
                self._clear(book, a1)
            return Resp(200, {})
        raise AssertionError(f"unexpected call {method} {url}")

    def _write(self, book, a1, values):
        title, r0, c0, _, _ = _parse_a1(a1)
        grid = book[title]
        for i, row in enumerate(values):
            while len(grid) <= r0 + i:
                grid.append([])
            target = grid[r0 + i]
            while len(target) < c0 + len(row):
                target.append("")
            target[c0:c0 + len(row)] = row

    def _clear(self, book, a1):
        title, r0, c0, r1, c1 = _parse_a1(a1)
        grid = book[title]
        for r in range(r0, len(grid) if r1 is None else min(r1 + 1, len(grid))):
            row = grid[r]
            for c in range(c0, min((c1 if c1 is not None else len(row) - 1) + 1, len(row))):
                row[c] = ""


# ===== 本番データのシートに似せた 11 タブ（値は架空） =====

def production_like_book() -> dict:
    """日付は Date のセル（シリアル値）と文字が混じる。作業員コードは数値のセルと文字が混じる。

    - reservations 6 行: (1001, 2026-12-07) が 2 行（後の行が新しい）、コードが空の行 1、'2026/12/9' の文字の日付
    - workers_cache 3 行（同じコード 1001 が 2 行）、calendar_cache 3 行（2026-12-23 が 2 行）
    - menu_periods 2 行（ID が空の行 1）、tokuben 1 行、admin_users 2 行、ログ各 1 行、notices 2 行、mail_recipients 1 行
    """
    from app.services.sheet_codec import TABLES

    def head(table):
        return list(TABLES[table].headers)

    book = {
        "Sheet1": [],
        "reservations": [
            head("reservations"),
            [1001, "山田 太郎", "製造部", "工場", "2026-12-07", "bento", "新工場", serial("2026-12-03 07:00:00"),
             "yamada@lineworks-local.info"],
            ["1002", "鈴木", "総務部", "事務所", serial("2026-12-08"), "okazu", "本社工場", "2026-12-03 07:10:00",
             "suzuki@lineworks-local.info"],
            [1001, "山田 太郎", "製造部", "工場", serial("2026-12-07"), "men", "新工場", "2026-12-03 08:00:00",
             "yamada@lineworks-local.info"],
            ["", "名無し", "", "", "2026-12-07", "bento", "", "", ""],
            [" 0042 ", "佐藤", "設計部", "事務所", "2026/12/9", "bento", "本社工場", "", ""],
            ["1002", "鈴木", "総務部", "事務所", "2026-12-10", "toku", "本社工場", serial("2026-12-02 12:00:00"),
             "suzuki@lineworks-local.info"],
        ],
        "workers_cache": [
            head("workers"),
            [1001, "山田 太郎", "製造部", "溶接", "新工場", "工場"],
            ["1002", "鈴木", "総務部", "", "本社工場", "事務所"],
            [1001.0, "山田 太郎（2）", "製造部", "", "本社工場", "工場"],
        ],
        "calendar_cache": [
            head("calendar"),
            [serial("2026-12-12"), "出勤土曜", "土", ""],
            ["2026-12-23", "祝日", "水", "古い行"],
            ["2026-12-23", "休日", "水", "新しい行"],
        ],
        "menu_periods": [
            head("menu_periods"),
            ["P20261101100000123", "men", "冬の麺", "2026-12-01", serial("2026-12-31"), "ON", "flyer-1", "麺.pdf",
             serial("2026-11-30 10:00:00"), "admin-01@lineworks-local.info", "右の列のメモ"],
            ["", "don", "ID なし", "2026-12-01", "2026-12-31", "ON", "", "", "", ""],
        ],
        "tokuben": [
            head("tokuben"),
            ["T20261101100000456", "2026-12-10", "カツ弁当", 600, "on", "", "", "2026-11-30 10:00:00",
             "admin-01@lineworks-local.info"],
        ],
        "admin_users": [
            head("admin_users"),
            ["imaizumi@lineworks-local.info", "今泉", "ON"],
            ["Admin-01@lineworks-local.info", "管理者", " on "],
        ],
        "admin_log": [
            head("admin_log"),
            [serial("2026-11-30 10:00:00"), "admin-01@lineworks-local.info", "期間を追加：麺「冬の麺」 "],
        ],
        "operation_log": [
            head("operation_log"),
            [serial("2026-12-03 07:00:00"), "yamada@lineworks-local.info", "upsert", 1001, serial("2026-12-07"),
             "bento", "新工場"],
        ],
        "notices": [
            head("notices"),
            ["notice", "価格改定のお知らせ", "", "ON"],
            ["warning", "幕ノ内等はご注文いただけません", serial("2026-12-31"), "ON"],
        ],
        "mail_recipients": [
            head("mail_recipients"),
            ["総務", "soumu@lineworks.co.jp", "ON"],
        ],
        "app_config": [head("app_config")],
    }
    return {t: [list(r) for r in rows] for t, rows in book.items()}

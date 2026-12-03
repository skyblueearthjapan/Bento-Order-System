"""テスト用の偽の Google Drive と Sheets（外へはつながない）。担当 M のテスト（月度ファイル・金曜の一時ファイル・チラシ）で使う。

本物の DriveClient・SheetsApi（安全装置の照合を含む）に session_factory として渡すと、この偽物と HTTP の形で話す。
    g = FakeGoogle(folders={"staging-folder-id": None, "outside": None})
    drive, sheets = g.drive(settings), g.sheets(settings)
スプレッドシートは requests を順に当てて、セルの値・背景色・太字・固定・列幅の自動調整を覚える（GAS 版の偽物と同じ dump の形）。
"""
from __future__ import annotations

import json
import re
import urllib.parse
from dataclasses import dataclass, field

from app.services.drive import DRIVE_API, FOLDER_MIME, SPREADSHEET_MIME, UPLOAD_API, DriveClient
from app.services.sheets import API_BASE, SheetsApi


class FakeResponse:
    def __init__(self, status: int = 200, body=None, content: bytes | None = None):
        self.status_code = status
        self._body = body
        self.content = content if content is not None else (json.dumps(body).encode() if body is not None else b"")
        self.text = self.content.decode("utf-8", "replace") if isinstance(self.content, bytes) else str(self.content)

    def json(self):
        return self._body if self._body is not None else {}


def _hex(color: dict) -> str:
    return "#" + "".join(f"{round(color.get(k, 0) * 255):02x}" for k in ("red", "green", "blue"))


@dataclass
class FakeSheet:
    sheet_id: int
    title: str
    rows: int = 1000
    cols: int = 26
    frozen_rows: int = 0
    frozen_cols: int = 0
    values: dict = field(default_factory=dict)
    bg: dict = field(default_factory=dict)
    bold: set = field(default_factory=set)
    auto: set = field(default_factory=set)

    def check(self, r0: int, c0: int, r1: int, c1: int) -> None:
        """0 始まり・終わりは含まない。グリッドの外なら Sheets API と同じく 400。"""
        if r1 > self.rows or c1 > self.cols:
            raise ValueError(f"Range exceeds grid limits of {self.title}: rows {r1}>{self.rows} or cols {c1}>{self.cols}")

    def dump(self) -> dict:
        def key(k):
            return f"{k[0]},{k[1]}"

        return {"name": self.title, "frozenRows": self.frozen_rows, "frozenColumns": self.frozen_cols,
                "autoResizedColumns": sorted(self.auto),
                "values": {key(k): self.values[k] for k in sorted(self.values)},
                "backgrounds": {key(k): self.bg[k] for k in sorted(self.bg)},
                "bold": [key(k) for k in sorted(self.bold)]}


class FakeBook:
    def __init__(self, title: str, default_title: str = "シート1"):
        self.title = title
        self.sheets: list[FakeSheet] = [FakeSheet(0, default_title)]
        self.next_id = 1000

    def by_id(self, sid: int) -> FakeSheet:
        return next(s for s in self.sheets if s.sheet_id == sid)

    def by_title(self, title: str) -> FakeSheet:
        return next(s for s in self.sheets if s.title == title)

    def props(self) -> dict:
        return {"properties": {"title": self.title, "timeZone": "Asia/Tokyo"},
                "sheets": [{"properties": {"sheetId": s.sheet_id, "title": s.title, "index": i,
                                           "gridProperties": {"rowCount": s.rows, "columnCount": s.cols,
                                                              "frozenRowCount": s.frozen_rows,
                                                              "frozenColumnCount": s.frozen_cols}}}
                           for i, s in enumerate(self.sheets)]}

    def dump(self) -> dict:
        return {"name": self.title, "sheets": [s.dump() for s in self.sheets]}

    # ----- values:batchUpdate -----
    def write_values(self, a1: str, values: list) -> None:
        m = re.fullmatch(r"'((?:[^']|'')*)'!([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?", a1)
        assert m, a1
        sheet = self.by_title(m.group(1).replace("''", "'"))
        c0 = _col(m.group(2))
        r0 = int(m.group(3)) - 1
        sheet.check(r0, c0, r0 + len(values), c0 + max((len(r) for r in values), default=0))
        for i, row in enumerate(values):
            for j, v in enumerate(row):
                k = (r0 + i + 1, c0 + j + 1)
                if v == "" or v is None:
                    sheet.values.pop(k, None)
                else:
                    sheet.values[k] = v

    # ----- batchUpdate -----
    def apply(self, req: dict) -> None:
        (name, body), = req.items()
        if name == "addSheet":
            p = body["properties"]
            grid = p.get("gridProperties") or {}
            self.sheets.append(FakeSheet(self.next_id, p["title"], grid.get("rowCount", 1000), grid.get("columnCount", 26)))
            self.next_id += 1
        elif name == "deleteSheet":
            self.sheets = [s for s in self.sheets if s.sheet_id != body["sheetId"]]
        elif name == "appendDimension":
            s = self.by_id(body["sheetId"])
            if body["dimension"] == "ROWS":
                s.rows += body["length"]
            else:
                s.cols += body["length"]
        elif name == "updateSheetProperties":
            p = body["properties"]
            s = self.by_id(p["sheetId"])
            grid = p.get("gridProperties") or {}
            if "frozenRowCount" in grid:
                s.frozen_rows = grid["frozenRowCount"]
            if "frozenColumnCount" in grid:
                s.frozen_cols = grid["frozenColumnCount"]
        elif name == "autoResizeDimensions":
            d = body["dimensions"]
            s = self.by_id(d["sheetId"])
            assert d["dimension"] == "COLUMNS"
            s.auto.update(range(d["startIndex"] + 1, d["endIndex"] + 1))
        elif name in ("repeatCell", "updateCells"):
            rng = body["range"]
            s = self.by_id(rng["sheetId"])
            r0, r1 = rng.get("startRowIndex", 0), rng.get("endRowIndex", s.rows)
            c0, c1 = rng.get("startColumnIndex", 0), rng.get("endColumnIndex", s.cols)
            s.check(r0, c0, r1, c1)
            fields = body["fields"]
            for r in range(r0, r1):
                for c in range(c0, c1):
                    k = (r + 1, c + 1)
                    if name == "repeatCell":
                        cell = body["cell"]
                    elif "rows" in body:
                        cell = body["rows"][r - r0]["values"][c - c0]
                    else:
                        cell = {}
                    fmt = cell.get("userEnteredFormat") or {}
                    for f in fields.split(","):
                        if f == "userEnteredValue":
                            s.values.pop(k, None)
                        elif f == "userEnteredFormat":
                            s.bg.pop(k, None)
                            s.bold.discard(k)
                        elif f == "userEnteredFormat.backgroundColor":
                            if fmt.get("backgroundColor"):
                                s.bg[k] = _hex(fmt["backgroundColor"])
                            else:
                                s.bg.pop(k, None)
                        elif f == "userEnteredFormat.textFormat.bold":
                            if (fmt.get("textFormat") or {}).get("bold"):
                                s.bold.add(k)
                            else:
                                s.bold.discard(k)
                        else:
                            raise AssertionError("unexpected field " + f)
        else:
            raise AssertionError("unexpected request " + name)


def _col(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


class FakeGoogle:
    """Drive のファイル（フォルダ・スプレッドシート・アップロード）と、スプレッドシートの中身。"""

    def __init__(self, folders: dict | None = None):
        # folders: {フォルダ ID: 親の ID（None は親なし）}
        self.files: dict[str, dict] = {}
        self.books: dict[str, FakeBook] = {}
        self.calls: list[tuple] = []
        self.exports: list[str] = []
        self.share_fails = False
        self.fail_create = False
        self.next = 1
        for fid, parent in (folders or {}).items():
            self.files[fid] = {"id": fid, "name": fid, "mimeType": FOLDER_MIME, "parents": [parent] if parent else [],
                               "trashed": False, "permissions": []}

    # ----- 組み立て -----
    def drive(self, settings=None) -> DriveClient:
        return DriveClient(lambda: None, session_factory=lambda creds: self, app_settings=settings)

    def sheets(self, settings=None) -> SheetsApi:
        return SheetsApi(lambda: None, session_factory=lambda creds: self, app_settings=settings, sleep=lambda s: None)

    def add_file(self, name: str, parent: str, mime: str = SPREADSHEET_MIME, file_id: str | None = None) -> str:
        fid = file_id or f"file{self.next}"
        self.next += 1
        self.files[fid] = {"id": fid, "name": name, "mimeType": mime, "parents": [parent] if parent else [],
                           "trashed": False, "permissions": [], "data": b""}
        if mime == SPREADSHEET_MIME:
            self.books[fid] = FakeBook(name)
        return fid

    def find(self, name: str) -> list[dict]:
        return [f for f in self.files.values() if f["name"] == name]

    def book_by_name(self, name: str) -> FakeBook:
        hits = [f for f in self.find(name) if f["mimeType"] == SPREADSHEET_MIME]
        assert len(hits) == 1, (name, hits)
        return self.books[hits[0]["id"]]

    # ----- HTTP -----
    def get(self, url, params=None, timeout=None, **kw):
        return self.request("GET", url, params=params)

    def post(self, url, params=None, json=None, data=None, headers=None, timeout=None, **kw):
        return self.request("POST", url, params=params, json=json, data=data)

    def patch(self, url, params=None, json=None, timeout=None, **kw):
        return self.request("PATCH", url, params=params, json=json)

    def request(self, method, url, params=None, json=None, data=None, timeout=None, **kw):
        self.calls.append((method, url, params, json))
        try:
            if url.startswith(API_BASE):
                return self._sheets(method, url[len(API_BASE) + 1:], json)
            if method == "POST" and url == f"{DRIVE_API}/files":
                return self._create(json)
            if url.startswith(UPLOAD_API):
                return self._upload(data)
            if url.startswith(DRIVE_API):
                return self._drive(method, url[len(DRIVE_API):], params or {}, json)
        except ValueError as error:
            return FakeResponse(400, {"error": str(error)})
        raise AssertionError("unexpected url " + url)

    def _drive(self, method, path, params, body):
        if method == "GET" and path == "/files":
            return FakeResponse(200, {"files": self._search(params["q"])})
        m = re.fullmatch(r"/files/([^/]+)(/export|/permissions)?", path)
        if not m:
            raise AssertionError(path)
        fid, sub = urllib.parse.unquote(m.group(1)), m.group(2)
        f = self.files.get(fid)
        if method == "GET" and sub == "/export":
            if f is None:
                return FakeResponse(404, {"error": "not found"})
            self.exports.append(fid)
            return FakeResponse(200, content=b"XLSX:" + fid.encode())
        if method == "POST" and sub == "/permissions":
            if self.share_fails:
                return FakeResponse(403, {"error": "forbidden"})
            f["permissions"].append(body)
            return FakeResponse(200, {"id": "perm"})
        if method == "PATCH":
            if f is None:
                return FakeResponse(404, {"error": "not found"})
            f.update(body)
            return FakeResponse(200, {"id": fid})
        if method == "GET":
            if f is None:
                return FakeResponse(404, {"error": "not found"})
            if params.get("alt") == "media":
                return FakeResponse(200, content=f.get("data", b""))
            return FakeResponse(200, {k: f[k] for k in ("id", "name", "mimeType", "parents", "trashed")})
        raise AssertionError((method, path))

    def _search(self, q: str) -> list[dict]:
        m = re.fullmatch(r"'(.+?)' in parents and name = '(.*)' and trashed = false(?: and mimeType = '(.+)')?", q)
        assert m, q
        parent, name, mime = m.group(1), m.group(2).replace("\\'", "'").replace("\\\\", "\\"), m.group(3)
        return [{"id": f["id"], "name": f["name"], "mimeType": f["mimeType"]} for f in self.files.values()
                if parent in f["parents"] and f["name"] == name and not f["trashed"] and (not mime or f["mimeType"] == mime)]

    def _create(self, body):
        if self.fail_create:
            return FakeResponse(500, {"error": "create failed"})
        fid = self.add_file(body["name"], body["parents"][0], body["mimeType"])
        return FakeResponse(200, {"id": fid, "name": body["name"]})

    def _upload(self, data: bytes):
        head, _, rest = data.partition(b"\r\n\r\n")
        meta_raw, _, rest = rest.partition(b"\r\n--")
        meta = json.loads(meta_raw.decode("utf-8"))
        _, _, payload = rest.partition(b"\r\n\r\n")
        payload = payload.rsplit(b"\r\n--", 1)[0]
        fid = self.add_file(meta["name"], meta["parents"][0], meta["mimeType"])
        self.files[fid]["data"] = payload
        return FakeResponse(200, {"id": fid, "name": meta["name"]})

    def _sheets(self, method, path, body):
        if method == "GET":
            return FakeResponse(200, self.books[path].props())
        if path.endswith("/values:batchUpdate"):
            sid = path[: -len("/values:batchUpdate")]
            assert body["valueInputOption"] == "USER_ENTERED"
            for d in body["data"]:
                self.books[sid].write_values(d["range"], d["values"])
            return FakeResponse(200, {})
        if path.endswith(":batchUpdate"):
            sid = path[: -len(":batchUpdate")]
            for req in body["requests"]:
                self.books[sid].apply(req)
            return FakeResponse(200, {"replies": []})
        raise AssertionError(path)


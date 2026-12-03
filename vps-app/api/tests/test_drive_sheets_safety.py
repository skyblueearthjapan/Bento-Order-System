"""Drive・Sheets の書き込みが安全装置を通ること（偽の HTTP で確かめる。Google へはつながない）。"""
import json

import pytest

from app.config import MASTER_SOURCE_SPREADSHEET_ID_FIXED, PROD_SPREADSHEET_ID_FIXED
from app.safety import UnsafeWriteError
from app.services.drive import DriveClient
from app.services.sheets import SheetsApi, column_letter, quote_sheet, sheet_id_by_title

from conftest import make_settings


class Resp:
    def __init__(self, status=200, body=None, content=b""):
        self.status_code = status
        self._body = body or {}
        self.content = content or json.dumps(self._body).encode()
        self.text = self.content.decode(errors="replace")

    def json(self):
        return self._body


class FakeHttp:
    """parents の表（file_id → 親）で files.get に答え、書き込みは calls に貯める。"""

    def __init__(self, parents):
        self.parents = parents
        self.calls = []

    def get(self, url, params=None, timeout=None):
        fid = url.rsplit("/", 1)[-1]
        if fid == "files":
            return Resp(body={"files": []})
        if fid not in self.parents:
            return Resp(404)
        return Resp(body={"id": fid, "parents": self.parents[fid]})

    def post(self, url, **kw):
        self.calls.append(("POST", url))
        return Resp(body={"id": "new-id", "name": "n"})

    def patch(self, url, **kw):
        self.calls.append(("PATCH", url))
        return Resp(body={"id": "x"})

    def request(self, method, url, **kw):
        self.calls.append((method, url))
        return Resp(body={})


TREE = {"staging-folder-id": ["root"], "flyers": ["staging-folder-id"], "flyer.pdf": ["flyers"],
        "prod-folder-id": ["root"], "prod-file": ["prod-folder-id"], "monthly": ["staging-folder-id"],
        "elsewhere": ["root"], "root": []}


def drive(http):
    return DriveClient(lambda: None, session_factory=lambda c: http, app_settings=make_settings())


def sheets(http):
    return SheetsApi(lambda: None, session_factory=lambda c: http, app_settings=make_settings(), sleep=lambda s: None)


def test_drive_writes_inside_staging_folder():
    http = FakeHttp(TREE)
    d = drive(http)
    assert d.upload("flyers", "a.pdf", "application/pdf", b"%PDF").id == "new-id"
    assert d.create_spreadsheet_in("staging-folder-id", "月度").id == "new-id"
    assert d.trash("flyer.pdf") is True
    assert d.share_domain_reader("flyer.pdf", "lineworks-local.info") is True
    assert len(http.calls) == 4


@pytest.mark.parametrize("call", [
    lambda d: d.upload("prod-folder-id", "a.pdf", "application/pdf", b""),
    lambda d: d.upload("elsewhere", "a.pdf", "application/pdf", b""),
    lambda d: d.create_folder("prod-folder-id", "x"),
    lambda d: d.create_spreadsheet_in("elsewhere", "x"),
    lambda d: d.trash("prod-file"),
    lambda d: d.share_domain_reader("prod-file", "lineworks-local.info"),
])
def test_drive_refuses_outside_staging_folder(call):
    http = FakeHttp(TREE)
    with pytest.raises(UnsafeWriteError):
        call(drive(http))
    assert http.calls == []


def test_trash_missing_file_is_false():
    http = FakeHttp(TREE)
    assert drive(http).trash("gone") is False and drive(http).trash("") is False
    assert http.calls == []


def test_sheets_writes_staging_sheet_and_files_in_folder():
    http = FakeHttp(TREE)
    s = sheets(http)
    s.values_batch_update("staging-sheet-id", [])
    s.batch_update("monthly", [])
    s.batch_clear("monthly", ["A1"])
    assert len(http.calls) == 3


@pytest.mark.parametrize("sid", [PROD_SPREADSHEET_ID_FIXED, MASTER_SOURCE_SPREADSHEET_ID_FIXED, "prod-file",
                                 "elsewhere"])
def test_sheets_refuses_other_targets(sid):
    http = FakeHttp(TREE)
    with pytest.raises(UnsafeWriteError):
        sheets(http).batch_update(sid, [])
    assert http.calls == []


def test_sheets_reads_any_sheet():
    http = FakeHttp(TREE)
    s = sheets(http)
    s.read_values(MASTER_SOURCE_SPREADSHEET_ID_FIXED, "'作業者'!A1:F")
    s.get_sheet_props(PROD_SPREADSHEET_ID_FIXED)
    assert [m for m, _ in http.calls] == ["GET", "GET"]


def test_sheets_retries_429():
    class Busy(FakeHttp):
        n = 0

        def request(self, method, url, **kw):
            Busy.n += 1
            return Resp(429) if Busy.n < 3 else Resp(body={"values": [[1]]})

    assert sheets(Busy(TREE)).read_values("x", "A1") == [[1]]


def test_helpers():
    assert quote_sheet("お弁当's") == "'お弁当''s'"
    assert [column_letter(i) for i in (0, 25, 26, 27, 701, 702)] == ["A", "Z", "AA", "AB", "ZZ", "AAA"]
    props = {"sheets": [{"properties": {"title": "a", "sheetId": 7}}]}
    assert sheet_id_by_title(props, "a") == 7 and sheet_id_by_title(props, "b") is None

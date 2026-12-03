"""Google Drive の操作（DELEGATE_EMAIL の委任トークンで Drive API v3）。担当 F の土台。

書き込み（ファイル・フォルダの作成、アップロード、共有、ゴミ箱）は、直前に必ず safety.assert_writable_drive_folder を通す
（staging は STAGING_OUTPUT_FOLDER_ID の系統、production は PROD_OUTPUT_FOLDER_ID の系統だけ）。
祖先は Drive の parents をたどって求める（呼び出し側が ancestor_ids で渡してもよい）。読む操作は照合しない。

使い方（担当 M）:
    drive = DriveClient.for_db(db)
    root = safety.output_root_folder_id()
    f = drive.find_file_by_name(root, "お弁当予約_総務管理_2026年12月度", SPREADSHEET_MIME)
    if f is None:
        f = drive.create_spreadsheet_in(root, "お弁当予約_総務管理_2026年12月度")
    xlsx = drive.export(f.id, XLSX_MIME)
    folder = drive.find_or_create_folder(root, "お弁当チラシ")
    saved = drive.upload(folder, "20261203_101500_chirashi.pdf", "application/pdf", data)
    shared = drive.share_domain_reader(saved.id, "lineworks-local.info")
    drive.trash(temp.id)
"""

from __future__ import annotations

import json
import logging
import secrets
from dataclasses import dataclass
from typing import Any, Callable, Iterable

from app import safety

log = logging.getLogger(__name__)

DRIVE_API = "https://www.googleapis.com/drive/v3"
UPLOAD_API = "https://www.googleapis.com/upload/drive/v3/files"
FOLDER_MIME = "application/vnd.google-apps.folder"
SPREADSHEET_MIME = "application/vnd.google-apps.spreadsheet"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PDF_MIME = "application/pdf"
MAX_ANCESTOR_DEPTH = 8


class DriveError(RuntimeError):
    pass


@dataclass
class DriveFile:
    id: str
    name: str = ""
    url: str = ""
    mime_type: str = ""


def _q_literal(value: str) -> str:
    """Drive の検索式の文字列（' と \\ を逃がす）。"""
    return "'" + value.replace("\\", "\\\\").replace("'", "\\'") + "'"


def file_url(file_id: str) -> str:
    return f"https://drive.google.com/file/d/{file_id}/view?usp=drivesdk"


def spreadsheet_url(file_id: str) -> str:
    return f"https://docs.google.com/spreadsheets/d/{file_id}/edit"


class DriveClient:
    """credentials_provider は委任の Credentials を返す関数。session_factory はテスト用（偽の HTTP）。"""

    def __init__(self, credentials_provider: Callable[[], Any], timeout: float = 60.0,
                 session_factory: Callable[[Any], Any] | None = None, app_settings: Any = None):
        self._credentials_provider = credentials_provider
        self._timeout = timeout
        self._session_factory = session_factory
        self.app_settings = app_settings

    @classmethod
    def for_db(cls, db, app_settings: Any = None) -> "DriveClient":
        from app.google_delegate import get_delegate_credentials

        creds = get_delegate_credentials(db, app_settings)
        return cls(lambda: creds, app_settings=app_settings)

    def _session(self):
        creds = self._credentials_provider()
        if self._session_factory is not None:
            return self._session_factory(creds)
        from google.auth.transport.requests import AuthorizedSession

        return AuthorizedSession(creds)

    @staticmethod
    def _check(resp, what: str):
        if resp.status_code >= 400:
            raise DriveError(f"Drive API の{what}に失敗しました: HTTP {resp.status_code} {resp.text[:300]}")
        return resp

    # ----- 読む -----

    def get_metadata(self, file_id: str, fields: str = "id,name,mimeType,parents,trashed,webViewLink") -> dict | None:
        """ファイルの情報。無ければ None。"""
        resp = self._session().get(f"{DRIVE_API}/files/{file_id}",
                                   params={"fields": fields, "supportsAllDrives": "true"}, timeout=self._timeout)
        if resp.status_code == 404:
            return None
        return self._check(resp, "ファイル情報の取得").json()

    def parents(self, file_id: str) -> list[str]:
        meta = self.get_metadata(file_id, "parents")
        return list((meta or {}).get("parents", []))

    def ancestors(self, file_id: str, max_depth: int = MAX_ANCESTOR_DEPTH) -> list[str]:
        """親・祖父母…の ID（近い順・重複なし）。安全装置の照合に使う。"""
        result: list[str] = []
        frontier = [file_id]
        for _ in range(max_depth):
            nxt: list[str] = []
            for fid in frontier:
                for p in self.parents(fid):
                    if p not in result:
                        result.append(p)
                        nxt.append(p)
            if not nxt:
                break
            frontier = nxt
        return result

    def find_files(self, folder_id: str, name: str, mime_type: str | None = None) -> list[DriveFile]:
        """フォルダ直下の同じ名前のファイル（ゴミ箱のものは除く）。"""
        q = f"{_q_literal(folder_id)} in parents and name = {_q_literal(name)} and trashed = false"
        if mime_type:
            q += f" and mimeType = {_q_literal(mime_type)}"
        resp = self._check(self._session().get(
            f"{DRIVE_API}/files", params={"q": q, "fields": "files(id,name,mimeType,webViewLink)", "pageSize": 100,
                                          "supportsAllDrives": "true", "includeItemsFromAllDrives": "true"},
            timeout=self._timeout), "ファイルの検索")
        return [DriveFile(id=f["id"], name=f.get("name", ""), url=f.get("webViewLink") or file_url(f["id"]),
                          mime_type=f.get("mimeType", "")) for f in resp.json().get("files", [])]

    def find_file_by_name(self, folder_id: str, name: str, mime_type: str | None = None) -> DriveFile | None:
        """フォルダ直下の name のファイル（最初の 1 つ。GAS の getFilesByName().next()）。無ければ None。"""
        found = self.find_files(folder_id, name, mime_type)
        return found[0] if found else None

    def find_folder(self, parent_id: str, name: str) -> str | None:
        found = self.find_files(parent_id, name, FOLDER_MIME)
        return found[0].id if found else None

    def download(self, file_id: str) -> bytes:
        resp = self._check(self._session().get(f"{DRIVE_API}/files/{file_id}",
                                               params={"alt": "media", "supportsAllDrives": "true"},
                                               timeout=self._timeout), "ファイルの読み出し")
        return resp.content

    def export(self, file_id: str, mime: str) -> bytes:
        """Google のファイルを別の形式で書き出す（スプレッドシート → xlsx など。読むだけ）。"""
        resp = self._check(self._session().get(f"{DRIVE_API}/files/{file_id}/export",
                                               params={"mimeType": mime}, timeout=self._timeout), "書き出し")
        return resp.content

    # ----- 書く（安全装置を通す） -----

    def _assert_folder(self, folder_id: str, ancestor_ids: Iterable[str] | None) -> None:
        chain = list(ancestor_ids) if ancestor_ids is not None else self.ancestors(folder_id)
        safety.assert_writable_drive_folder(folder_id, ancestor_ids=chain, settings=self.app_settings)

    def _assert_file(self, file_id: str) -> list[str]:
        """ファイルが書いてよいフォルダの中にあるか（親を 1 つずつ照合）。親が無ければ []。"""
        parents = self.parents(file_id)
        for p in parents:
            self._assert_folder(p, None)
        return parents

    def create_folder(self, parent_id: str, name: str, ancestor_ids: Iterable[str] | None = None) -> str:
        self._assert_folder(parent_id, ancestor_ids)
        resp = self._check(self._session().post(
            f"{DRIVE_API}/files", params={"supportsAllDrives": "true", "fields": "id"},
            json={"name": name, "mimeType": FOLDER_MIME, "parents": [parent_id]}, timeout=self._timeout),
            "フォルダの作成")
        return resp.json()["id"]

    def find_or_create_folder(self, parent_id: str, name: str, ancestor_ids: Iterable[str] | None = None) -> str:
        """parent_id の中の name のフォルダ（無ければ作る）。ancestor_ids は parent_id の祖先。"""
        found = self.find_folder(parent_id, name)
        if found:
            return found
        return self.create_folder(parent_id, name, ancestor_ids)

    def create_spreadsheet_in(self, folder_id: str, name: str,
                              ancestor_ids: Iterable[str] | None = None) -> DriveFile:
        """folder_id の中に空のスプレッドシートを作る（GAS の SpreadsheetApp.create → moveTo の代わり）。"""
        self._assert_folder(folder_id, ancestor_ids)
        resp = self._check(self._session().post(
            f"{DRIVE_API}/files", params={"supportsAllDrives": "true", "fields": "id,name,webViewLink"},
            json={"name": name, "mimeType": SPREADSHEET_MIME, "parents": [folder_id]}, timeout=self._timeout),
            "スプレッドシートの作成")
        j = resp.json()
        return DriveFile(id=j["id"], name=j.get("name", name), url=j.get("webViewLink") or spreadsheet_url(j["id"]),
                         mime_type=SPREADSHEET_MIME)

    def upload(self, folder_id: str, name: str, mime: str, data: bytes,
               ancestor_ids: Iterable[str] | None = None) -> DriveFile:
        """folder_id へアップロードする（PDF・画像など。変換しない）。ancestor_ids は folder_id の祖先。"""
        self._assert_folder(folder_id, ancestor_ids)
        boundary = "bento-" + secrets.token_hex(12)
        meta = json.dumps({"name": name, "parents": [folder_id], "mimeType": mime}, ensure_ascii=False)
        body = (f"--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n{meta}\r\n"
                f"--{boundary}\r\nContent-Type: {mime}\r\n\r\n").encode("utf-8") + data + f"\r\n--{boundary}--".encode()
        resp = self._check(self._session().post(
            UPLOAD_API, params={"uploadType": "multipart", "supportsAllDrives": "true", "fields": "id,name,webViewLink"},
            data=body, headers={"Content-Type": f"multipart/related; boundary={boundary}"}, timeout=self._timeout),
            "ファイルの保存")
        j = resp.json()
        return DriveFile(id=j["id"], name=j.get("name", name), url=j.get("webViewLink") or file_url(j["id"]),
                         mime_type=mime)

    def share_domain_reader(self, file_id: str, domain: str) -> bool:
        """社内（domain）の人が見られるように共有する（GAS の setSharing(DOMAIN, VIEW)）。失敗は False（GAS と同じく続ける）。

        書いてよいフォルダの外のファイルは UnsafeWriteError（握りつぶさない）。
        """
        if not self._assert_file(file_id):
            return False
        try:
            resp = self._session().post(
                f"{DRIVE_API}/files/{file_id}/permissions",
                params={"supportsAllDrives": "true", "sendNotificationEmail": "false"},
                json={"type": "domain", "role": "reader", "domain": domain, "allowFileDiscovery": False},
                timeout=self._timeout)
        except Exception:  # noqa: BLE001 - 通信の失敗も「共有できなかった」として返す
            log.exception("share_domain_reader %s failed", file_id)
            return False
        if resp.status_code >= 400:
            log.warning("share_domain_reader %s: HTTP %s %s", file_id, resp.status_code, resp.text[:300])
            return False
        return True

    def trash(self, file_id: str) -> bool:
        """ゴミ箱へ移す。書いてよいフォルダの中のファイルだけ（外なら UnsafeWriteError）。無いときは False。"""
        if not file_id:
            return False
        if not self._assert_file(file_id):
            return False  # 無い・消えている（GAS と同じく無視）
        resp = self._session().patch(f"{DRIVE_API}/files/{file_id}", params={"supportsAllDrives": "true"},
                                     json={"trashed": True}, timeout=self._timeout)
        if resp.status_code == 404:
            return False
        self._check(resp, "ゴミ箱への移動")
        return True

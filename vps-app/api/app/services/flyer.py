"""チラシ（PDF・画像）の保存（GAS 版 MenuService.saveFlyer・_flyerFolder と AdminApi.api_admin_uploadFlyer の記録）。担当 M。

    from app.services.flyer import upload_flyer
    res = upload_flyer(db, {"name": "a.pdf", "mimeType": "application/pdf", "base64": "..."}, actor="x@...")
    # → {"fileId": ..., "fileName": "a.pdf", "shared": True}

- 権限の確認（assertAdmin）は呼ぶ側（担当 W の api_admin_uploadFlyer）。ここは保存と admin_log の記録。
- 保存先: kv の flyer_folder_id → 無い・消えた・出力フォルダの外なら、出力フォルダの中の「お弁当チラシ」を探すか作って kv に入れる。
- ファイル名は 'yyyyMMdd_HHmmss_元の名前'（日本時間）。社内（ALLOWED_DOMAIN）に閲覧で共有。共有の失敗は shared=False で続ける。
- エラー文は GAS と 1 字も変えない（RpcError）。
"""
from __future__ import annotations

import base64
import binascii
import logging
import re
from typing import Any

from sqlalchemy.orm import Session

from app import safety, timeutil
from app.config import get_settings
from app.constants import FLYER_FOLDER_NAME, FLYER_MAX_BYTES, KV_FLYER_FOLDER_ID
from app.domain.store import kv_get, kv_set
from app.models import AdminLog
from app.rpc import RpcError
from app.services.drive import FOLDER_MIME, DriveClient

log = logging.getLogger(__name__)

ERR_EMPTY = "ファイルが空です。"
ERR_TYPE = "PDF か画像のファイルを選んでください。"
ERR_TOO_LARGE = "ファイルが大きすぎます（10MBまで）。"
# GAS は /^application\/pdf$|^image\// で受けていた。VPS では SVG（中に script を持てる）などを拒むため、
# PDF と普通の画像の形式だけにする（文は ERR_TYPE のまま）
_MIME_OK = re.compile(r"^(?:application/pdf|image/(?:png|jpeg|gif|webp|heic|heif))$")


def make_drive(db: Session) -> DriveClient:
    """Drive の口（テストでは偽物に差し替える）。"""
    return DriveClient.for_db(db)


def flyer_folder(db: Session, drive: DriveClient) -> str:
    """MenuService._flyerFolder: チラシの保存先フォルダの ID。"""
    root = safety.output_root_folder_id()
    fid = kv_get(db, KV_FLYER_FOLDER_ID)
    if fid:
        meta = drive.get_metadata(fid, "id,mimeType,trashed")
        # 消された（無い・ゴミ箱）・出力フォルダの外（環境が違う）なら作り直す
        if meta and meta.get("mimeType") == FOLDER_MIME and not meta.get("trashed") and root in [fid] + drive.ancestors(fid):
            return fid
    fid = drive.find_or_create_folder(root, FLYER_FOLDER_NAME)
    kv_set(db, KV_FLYER_FOLDER_ID, fid)
    return fid


def _decode(text: Any) -> bytes:
    """Utilities.base64Decode（空白は無視。壊れた値は空として扱う）。"""
    try:
        return base64.b64decode(re.sub(r"\s+", "", str(text)), validate=False)
    except (binascii.Error, ValueError):
        return b""


def save_flyer(db: Session, f: Any) -> dict:
    """MenuService.saveFlyer。"""
    if not isinstance(f, dict) or not f.get("base64"):
        raise RpcError(ERR_EMPTY)
    mime = str(f.get("mimeType") or "")
    if not _MIME_OK.search(mime):
        raise RpcError(ERR_TYPE)
    data = _decode(f["base64"])
    if len(data) > FLYER_MAX_BYTES:
        raise RpcError(ERR_TOO_LARGE)
    stamp = timeutil.now_jst().strftime("%Y%m%d_%H%M%S")
    name = stamp + "_" + str(f.get("name") or "flyer")
    drive = make_drive(db)
    folder = flyer_folder(db, drive)
    saved = drive.upload(folder, name, mime, data)
    shared = drive.share_domain_reader(saved.id, get_settings().allowed_domain)
    if not shared:
        log.warning("flyer setSharing failed: %s", saved.id)
    return {"fileId": saved.id, "fileName": str(f.get("name") or ""), "shared": shared}


def upload_flyer(db: Session, f: Any, actor: str) -> dict:
    """api_admin_uploadFlyer の中身（保存＋admin_log）。commit は呼ぶ側。"""
    res = save_flyer(db, f)
    text = "チラシを保存：" + res["fileName"] + ("" if res["shared"] else "（社内共有の設定に失敗。ドライブで共有設定をご確認ください）")
    try:
        db.add(AdminLog(at=timeutil.now_utc(), user_email=actor or "", text=text))
        db.flush()
    except Exception:  # noqa: BLE001 - GAS: admin log error は握りつぶす
        log.exception("admin log error")
    return res

"""チラシの保存（MenuService.saveFlyer・_flyerFolder・api_admin_uploadFlyer の記録）。"""
from __future__ import annotations

import base64

import pytest
from sqlalchemy import select

from app import safety
from app.domain.store import kv_get, kv_set
from app.models import AdminLog
from app.rpc import RpcError
from app.services import flyer
from conftest import freeze_jst
from fake_google import FakeGoogle

ROOT = "staging-folder-id"
PDF = {"name": "冬の麺フェア.pdf", "mimeType": "application/pdf", "base64": base64.b64encode(b"%PDF-1.4 test").decode()}


@pytest.fixture
def google(monkeypatch, settings):
    g = FakeGoogle(folders={ROOT: None, "prod-folder-id": None})
    monkeypatch.setattr(flyer, "make_drive", lambda db: g.drive(settings))
    return g


def test_upload_saves_in_flyer_folder_and_shares(db, monkeypatch, google):
    freeze_jst(monkeypatch, "2026-12-03 10:15:00")
    res = flyer.upload_flyer(db, PDF, "soumu@lineworks-local.info")
    f = google.files[res["fileId"]]
    folder = google.files[f["parents"][0]]
    assert res == {"fileId": res["fileId"], "fileName": "冬の麺フェア.pdf", "shared": True}
    assert f["name"] == "20261203_101500_冬の麺フェア.pdf" and f["mimeType"] == "application/pdf"
    assert f["data"] == b"%PDF-1.4 test"
    assert folder["name"] == "お弁当チラシ" and folder["parents"] == [ROOT]
    assert kv_get(db, "flyer_folder_id") == folder["id"]
    assert f["permissions"] == [{"type": "domain", "role": "reader", "domain": "lineworks-local.info",
                                 "allowFileDiscovery": False}]
    logs = db.scalars(select(AdminLog)).all()
    assert [(a.user_email, a.text) for a in logs] == [("soumu@lineworks-local.info", "チラシを保存：冬の麺フェア.pdf")]
    # 2 回目は kv のフォルダを使う（フォルダは 1 つのまま）
    res2 = flyer.upload_flyer(db, dict(PDF, name="b.png", mimeType="image/png"), "soumu@lineworks-local.info")
    assert google.files[res2["fileId"]]["parents"] == [folder["id"]]
    assert len(google.find("お弁当チラシ")) == 1


def test_existing_folder_is_found_by_name(db, google):
    fid = google.add_file("お弁当チラシ", ROOT, mime="application/vnd.google-apps.folder", file_id="old-folder")
    res = flyer.upload_flyer(db, PDF, "a@lineworks-local.info")
    assert google.files[res["fileId"]]["parents"] == [fid] and kv_get(db, "flyer_folder_id") == fid


@pytest.mark.parametrize("state", ["missing", "trashed", "outside"])
def test_bad_kv_folder_is_recreated_inside_output_folder(db, google, state):
    if state == "trashed":
        google.add_file("お弁当チラシ", ROOT, mime="application/vnd.google-apps.folder", file_id="gone")
        google.files["gone"]["trashed"] = True
    if state == "outside":  # 本番の kv を staging に移した、など
        google.add_file("お弁当チラシ", "prod-folder-id", mime="application/vnd.google-apps.folder", file_id="gone")
    kv_set(db, "flyer_folder_id", "gone")
    res = flyer.upload_flyer(db, PDF, "a@lineworks-local.info")
    parent = google.files[res["fileId"]]["parents"][0]
    assert parent != "gone" and google.files[parent]["parents"] == [ROOT]
    assert kv_get(db, "flyer_folder_id") == parent


def test_share_failure_is_reported_in_log(db, google):
    google.share_fails = True
    res = flyer.upload_flyer(db, PDF, "a@lineworks-local.info")
    assert res["shared"] is False
    assert db.scalars(select(AdminLog.text)).all() == [
        "チラシを保存：冬の麺フェア.pdf（社内共有の設定に失敗。ドライブで共有設定をご確認ください）"]


@pytest.mark.parametrize("f, message", [
    (None, "ファイルが空です。"),
    ({}, "ファイルが空です。"),
    ({"name": "a.pdf", "mimeType": "application/pdf", "base64": ""}, "ファイルが空です。"),
    ({"name": "a.txt", "mimeType": "text/plain", "base64": "QQ=="}, "PDF か画像のファイルを選んでください。"),
    ({"name": "a.pdf", "mimeType": "", "base64": "QQ=="}, "PDF か画像のファイルを選んでください。"),
    ({"name": "a.pdf", "mimeType": "application/pdfx", "base64": "QQ=="}, "PDF か画像のファイルを選んでください。"),
    # SVG（中に script を持てる）など、PDF と普通の画像の形式のほかは拒む
    ({"name": "a.svg", "mimeType": "image/svg+xml", "base64": "QQ=="}, "PDF か画像のファイルを選んでください。"),
    ({"name": "a.png", "mimeType": "image/pngx", "base64": "QQ=="}, "PDF か画像のファイルを選んでください。"),
    ({"name": "a.bmp", "mimeType": "image/bmp", "base64": "QQ=="}, "PDF か画像のファイルを選んでください。"),
    ({"name": "a.pdf", "mimeType": "application/pdf",
      "base64": base64.b64encode(b"x" * (10 * 1024 * 1024 + 1)).decode()}, "ファイルが大きすぎます（10MBまで）。"),
])
def test_validation_messages(db, google, f, message):
    with pytest.raises(RpcError) as exc:
        flyer.upload_flyer(db, f, "a@lineworks-local.info")
    assert exc.value.message == message
    assert google.calls == [] and db.scalars(select(AdminLog)).all() == []


@pytest.mark.parametrize("mime", ["application/pdf", "image/png", "image/jpeg", "image/gif", "image/webp",
                                  "image/heic", "image/heif"])
def test_accepted_mime_types(db, google, mime):
    res = flyer.upload_flyer(db, dict(PDF, mimeType=mime), "a@lineworks-local.info")
    assert google.files[res["fileId"]]["mimeType"] == mime


def test_exactly_10mb_and_default_name(db, monkeypatch, google):
    freeze_jst(monkeypatch, "2026-12-03 10:15:00")
    data = base64.b64encode(b"x" * (10 * 1024 * 1024)).decode()
    res = flyer.upload_flyer(db, {"mimeType": "image/jpeg", "base64": data}, "a@lineworks-local.info")
    assert google.files[res["fileId"]]["name"] == "20261203_101500_flyer" and res["fileName"] == ""


def test_upload_never_goes_outside_output_folder(db, google, monkeypatch, settings):
    """出力フォルダの外のフォルダへは保存しない（Drive の書き込みの直前に安全装置）。"""
    with pytest.raises(safety.UnsafeWriteError):
        google.drive(settings).upload("prod-folder-id", "x.pdf", "application/pdf", b"x")

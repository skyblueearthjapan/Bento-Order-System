"""設定（fail-closed）と安全装置（実装仕様 4 章）。"""
from pathlib import Path

import pytest
from pydantic import ValidationError

from app import safety
from app.config import MASTER_SOURCE_SPREADSHEET_ID_FIXED, PROD_SPREADSHEET_ID_FIXED
from app.safety import UnsafeWriteError

from conftest import make_settings, prod_settings


def test_valid_staging_settings_load():
    s = make_settings()
    assert s.is_staging
    assert s.bootstrap_admin_list == ["owner@lineworks-local.info"]
    assert s.oauth_redirect_uri == "https://bento.lineworks-local.net/auth/callback"
    assert s.app_url == "https://bento.lineworks-local.net/"
    assert s.admin_url == "https://bento.lineworks-local.net/?page=admin"
    assert s.session_max_age_days == 90 and s.session_idle_hours == 2160
    assert s.frame_ancestors == "'self'"
    safety.verify_startup(s)


def test_valid_production_settings_load():
    s = prod_settings()
    assert not s.is_staging
    safety.verify_startup(s)


def test_session_defaults_are_90_days():
    from app.config import Settings

    assert Settings.model_fields["session_max_age_days"].default == 90
    assert Settings.model_fields["session_idle_hours"].default == 2160
    assert Settings.model_fields["frame_ancestors"].default == "'self'"


@pytest.mark.parametrize(
    "overrides",
    [
        {"app_env": "dev"},
        {"database_url": ""},
        {"public_origin": ""},
        {"public_origin": "http://bento.lineworks-local.net"},
        {"google_oauth_client_id": ""},
        {"session_secret": "short"},
        {"session_max_age_days": 91},
        {"fernet_key": "not-a-fernet-key"},
        {"bootstrap_admins": ""},
        {"bootstrap_admins": " , "},
        {"delegate_email": "someone@gmail.com"},
        {"allowed_domain": ""},
        {"mail_redirect_to": ""},
        {"mail_redirect_to": "not-an-email"},
        {"mail_allowed_domains": ""},
        {"mail_allowed_domains": " , "},
        {"prod_spreadsheet_id": "something-else"},
        {"prod_spreadsheet_id": ""},
        {"master_source_spreadsheet_id": "something-else"},
        {"master_source_spreadsheet_id": ""},
        {"prod_output_folder_id": ""},
        {"prod_output_folder_id": MASTER_SOURCE_SPREADSHEET_ID_FIXED},
        {"staging_spreadsheet_id": ""},
        {"staging_output_folder_id": ""},
        {"staging_spreadsheet_id": PROD_SPREADSHEET_ID_FIXED},
        {"staging_spreadsheet_id": MASTER_SOURCE_SPREADSHEET_ID_FIXED},
        {"staging_output_folder_id": "prod-folder-id"},
        {"portal_url": ""},
        {"portal_url": "javascript:alert(1)"},
        {"frame_ancestors": ""},
        {"frame_ancestors": "self"},  # compose が単引用符を外したとき
        {"frame_ancestors": "*"},
        {"frame_ancestors": "'none' 'self'"},
        {"frame_ancestors": "http://portal.lineworks-local.net"},
        {"export_hourly_until": "next week"},
    ],
)
def test_missing_or_dangerous_settings_fail_closed(overrides):
    with pytest.raises(ValidationError):
        make_settings(**overrides)


def test_frame_ancestors_accepts_portal_origin():
    s = make_settings(frame_ancestors="  'self'   https://portal.lineworks-local.net ")
    assert s.frame_ancestors == "'self' https://portal.lineworks-local.net"


@pytest.mark.parametrize("overrides", [{"prod_output_folder_id": ""}, {"mail_allowed_domains": ""}])
def test_production_needs_prod_targets(overrides):
    with pytest.raises(ValidationError):
        prod_settings(**overrides)


def test_ids_are_only_in_config():
    """業務用の ID は config.py の 1 か所だけ（ほかのモジュールに直書きしない）。"""
    app_dir = Path(__file__).resolve().parents[1] / "app"
    for path in app_dir.rglob("*.py"):
        if path.name == "config.py":
            continue
        text = path.read_text(encoding="utf-8")
        for value in (PROD_SPREADSHEET_ID_FIXED, MASTER_SOURCE_SPREADSHEET_ID_FIXED, "1vA0ByiqXNiqufXx_fwSKdoEFB5yJox8B"):
            assert value not in text, f"{path.name} に ID が直書きされています"


def test_mail_allowed_domains():
    s = make_settings()
    assert s.mail_allowed_domain_list == ["lineworks.co.jp", "lineworks-local.info"]
    assert s.mail_address_allowed("Nishihara@LINEWORKS.co.jp")
    assert s.mail_address_allowed("soumu@lineworks-local.info")
    for bad in ("x@gmail.com", "x@lineworks.co.jp.evil.com", "a@lineworks.co.jp,b@gmail.com", "", "nobody",
                "<a@lineworks.co.jp>"):
        assert not s.mail_address_allowed(bad), bad


# ===== スプレッドシート =====


def test_staging_writes_only_staging_sheet_and_files_in_staging_folder():
    s = make_settings()
    assert safety.assert_writable_spreadsheet("staging-sheet-id", settings=s) == "staging-sheet-id"
    # 出力フォルダの中のファイル（月度ファイル・一時ファイル）は祖先で確かめる
    assert safety.assert_writable_spreadsheet("monthly", ["staging-folder-id", "root"], settings=s) == "monthly"
    assert safety.assert_writable_spreadsheet("tmp", ["sub", "staging-folder-id"], settings=s) == "tmp"
    for sid, anc in ((PROD_SPREADSHEET_ID_FIXED, ["staging-folder-id"]), ("monthly", ["prod-folder-id"]),
                     ("monthly", []), ("monthly", None), ("monthly", ["somewhere"]), ("", ["staging-folder-id"]),
                     ("monthly", ["staging-folder-id", "prod-folder-id"])):
        with pytest.raises(UnsafeWriteError):
            safety.assert_writable_spreadsheet(sid, anc, settings=s)


def test_production_writes_only_prod_sheet_and_files_in_prod_folder():
    p = prod_settings(staging_spreadsheet_id="staging-sheet-id", staging_output_folder_id="staging-folder-id")
    assert safety.assert_writable_spreadsheet(PROD_SPREADSHEET_ID_FIXED, settings=p) == PROD_SPREADSHEET_ID_FIXED
    assert safety.assert_writable_spreadsheet("monthly", ["prod-folder-id"], settings=p) == "monthly"
    for sid, anc in (("staging-sheet-id", ["prod-folder-id"]), ("monthly", ["staging-folder-id"]),
                     ("monthly", []), ("monthly", ["staging-folder-id", "prod-folder-id"])):
        with pytest.raises(UnsafeWriteError):
            safety.assert_writable_spreadsheet(sid, anc, settings=p)


@pytest.mark.parametrize("env", ["staging", "production"])
def test_master_source_is_never_writable(env):
    s = make_settings() if env == "staging" else prod_settings()
    assert safety.NEVER_WRITABLE_SPREADSHEET_IDS == {MASTER_SOURCE_SPREADSHEET_ID_FIXED}
    folder = "staging-folder-id" if env == "staging" else "prod-folder-id"
    with pytest.raises(UnsafeWriteError):
        safety.assert_writable_spreadsheet(MASTER_SOURCE_SPREADSHEET_ID_FIXED, [folder], settings=s)


def test_targets_follow_env():
    s = make_settings()
    assert safety.export_spreadsheet_id(s) == "staging-sheet-id"
    assert safety.output_root_folder_id(s) == "staging-folder-id"
    p = prod_settings()
    assert safety.export_spreadsheet_id(p) == PROD_SPREADSHEET_ID_FIXED
    assert safety.output_root_folder_id(p) == "prod-folder-id"


# ===== Drive =====


def test_staging_drive_only_inside_staging_folder():
    s = make_settings()
    assert safety.assert_writable_drive_folder("staging-folder-id", settings=s) == "staging-folder-id"
    assert safety.assert_writable_drive_folder("flyers", ancestor_ids=["staging-folder-id"], settings=s) == "flyers"
    for fid, anc in (("prod-folder-id", []), ("sub", ["prod-folder-id"]), ("unknown", []),
                     ("sub", ["staging-folder-id", "prod-folder-id"]), ("", ["staging-folder-id"])):
        with pytest.raises(UnsafeWriteError):
            safety.assert_writable_drive_folder(fid, ancestor_ids=anc, settings=s)


def test_production_drive_only_inside_prod_folder():
    p = prod_settings(staging_output_folder_id="staging-folder-id")
    assert safety.assert_writable_drive_folder("sub", ancestor_ids=["prod-folder-id"], settings=p) == "sub"
    for fid, anc in (("unknown", []), ("sub", ["staging-folder-id", "prod-folder-id"])):
        with pytest.raises(UnsafeWriteError):
            safety.assert_writable_drive_folder(fid, ancestor_ids=anc, settings=p)


def test_forced_mail_redirect():
    assert safety.forced_mail_redirect(make_settings()) == "redirect@lineworks-local.info"
    assert safety.forced_mail_redirect(prod_settings(mail_redirect_to="x@lineworks-local.info")) == ""


def test_create_app_checks_safety_at_startup(monkeypatch):
    from app import main

    monkeypatch.setattr(main, "get_settings", lambda: make_settings())
    calls = []
    monkeypatch.setattr(main.safety, "verify_startup", lambda s: calls.append(s.app_env))
    main.create_app(load_handlers=False)
    assert calls == ["staging"]

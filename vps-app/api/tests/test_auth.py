import time
from urllib.parse import parse_qs, urlparse

import jwt
import pytest
from cryptography.hazmat.primitives.asymmetric import rsa

from app import auth, rpc
from app.models import AdminUser, UserSession

CLIENT_ID = "test-client-id.apps.googleusercontent.com"
KEY = rsa.generate_private_key(public_exponent=65537, key_size=2048)
OTHER_KEY = rsa.generate_private_key(public_exponent=65537, key_size=2048)


def make_id_token(nonce, key=KEY, **overrides):
    now = int(time.time())
    claims = {
        "iss": "https://accounts.google.com",
        "aud": CLIENT_ID,
        "azp": CLIENT_ID,
        "sub": "1234567890",
        "iat": now,
        "exp": now + 600,
        "nonce": nonce,
        "email": "Tanaka@lineworks-local.info",
        "email_verified": True,
        "hd": "lineworks-local.info",
    }
    claims.update(overrides)
    claims = {k: v for k, v in claims.items() if v is not None}
    return jwt.encode(claims, key, algorithm="RS256", headers={"kid": "k1"})


@pytest.fixture(autouse=True)
def fake_google(monkeypatch):
    monkeypatch.setattr(auth, "resolve_signing_key", lambda token: KEY.public_key())
    holder = {"claims": {}, "key": KEY, "calls": []}

    def _exchange(code, redirect_uri, verifier, settings):
        holder["calls"].append((code, redirect_uri, verifier))
        claims = {"nonce": holder["nonce"], **holder["claims"]}
        return {"id_token": make_id_token(claims.pop("nonce"), key=holder["key"], **claims)}

    monkeypatch.setattr(auth, "exchange_code", _exchange)
    return holder


def start_login(client, next_path=None):
    resp = client.get("/auth/login", params={"next": next_path} if next_path else None)
    assert resp.status_code == 302
    q = parse_qs(urlparse(resp.headers["location"]).query)
    return resp, {k: v[0] for k, v in q.items()}


def finish_login(client, fake_google, params, state=None):
    fake_google["nonce"] = params["nonce"]
    return client.get("/auth/callback", params={"code": "abc", "state": state or params["state"]})


def test_login_redirect_has_state_nonce_pkce_and_hd(client):
    resp, q = start_login(client)
    assert resp.headers["location"].startswith(auth.GOOGLE_AUTH_URL)
    assert q["client_id"] == CLIENT_ID
    assert q["redirect_uri"] == "https://bento.lineworks-local.net/auth/callback"
    assert q["hd"] == "lineworks-local.info"
    assert q["code_challenge_method"] == "S256"
    assert len(q["state"]) > 30 and len(q["nonce"]) > 30
    cookie = resp.headers["set-cookie"]
    assert auth.LOGIN_FLOW_COOKIE in cookie and "HttpOnly" in cookie and "Secure" in cookie
    assert "samesite=lax" in cookie.lower()


def test_successful_login_returns_to_request_detail(client, db, fake_google):
    _, q = start_login(client, "/?page=admin&embed=1")
    resp = finish_login(client, fake_google, q)
    assert resp.status_code == 302
    assert resp.headers["location"] == "/?page=admin&embed=1"
    set_cookie = ";".join(resp.headers.get_list("set-cookie"))
    assert auth.SESSION_COOKIE in set_cookie
    row = db.query(UserSession).one()
    assert row.email == "tanaka@lineworks-local.info" and row.name == "tanaka"
    # PKCE の verifier がトークン交換に渡っている
    assert fake_google["calls"][0][2]


def test_state_mismatch_is_rejected(client, fake_google, db):
    _, q = start_login(client)
    resp = finish_login(client, fake_google, q, state="wrong-state")
    assert resp.status_code == 403
    assert db.query(UserSession).count() == 0


def test_callback_without_flow_cookie_is_rejected(client, fake_google, db):
    fake_google["nonce"] = "n"
    resp = client.get("/auth/callback", params={"code": "abc", "state": "s"})
    assert resp.status_code == 403
    assert db.query(UserSession).count() == 0


@pytest.mark.parametrize(
    "claims",
    [
        {"nonce": "other-nonce"},
        {"aud": "someone-else"},
        {"azp": "someone-else"},
        {"iss": "https://evil.example.com"},
        {"exp": int(time.time()) - 3600, "iat": int(time.time()) - 7200},
        {"email_verified": False},
        {"email_verified": None},
        {"hd": "gmail.com"},
        {"hd": None},
        {"email": "tanaka@gmail.com"},
        {"sub": None},
    ],
)
def test_bad_id_token_claims_are_rejected(client, fake_google, db, claims):
    fake_google["claims"] = claims
    _, q = start_login(client)
    resp = finish_login(client, fake_google, q)
    assert resp.status_code == 403
    assert db.query(UserSession).count() == 0


def test_bad_signature_is_rejected(client, fake_google, db):
    fake_google["key"] = OTHER_KEY
    _, q = start_login(client)
    assert finish_login(client, fake_google, q).status_code == 403
    assert db.query(UserSession).count() == 0


def test_google_error_param_is_rejected(client, db):
    _, q = start_login(client)
    resp = client.get("/auth/callback", params={"error": "access_denied", "state": q["state"]})
    assert resp.status_code == 403


@pytest.mark.parametrize(
    "value,expected",
    [
        ("/?page=admin", "/?page=admin"),
        ("//evil.example.com/", "/"),
        ("https://evil.example.com/", "/"),
        ("/\\evil.example.com", "/"),
        ("/auth/login", "/"),
        ("", "/"),
        (None, "/"),
        ("/a\nb", "/"),
    ],
)
def test_safe_next(value, expected):
    assert auth.safe_next(value) == expected


def test_rpc_requires_login_and_logout_revokes(client, db, login_as):
    resp = client.post("/api/rpc/api_bootstrap", json=[])
    assert resp.status_code == 401
    assert resp.json() == {
        "ok": False,
        "error": "ログインの有効期限が切れました。もう一度ログインしてください。",
        "login": "/auth/login",
    }
    login_as("Someone@lineworks-local.info")
    assert client.post("/api/rpc/api_bootstrap", json=[]).status_code == 501  # ログイン済み・未実装
    saved = dict(client.cookies)
    assert client.post("/auth/logout").status_code == 200
    assert db.query(UserSession).count() == 0
    for k, v in saved.items():  # 古いクッキーを持ち続けても使えない
        client.cookies.set(k, v)
    assert client.post("/api/rpc/api_bootstrap", json=[]).status_code == 401


def test_logout_is_post_only(client, db, login_as):
    login_as("someone@lineworks-local.info")
    assert client.get("/auth/logout").status_code == 405
    assert db.query(UserSession).count() == 1


def test_logout_checks_origin_like_rpc(client, db, login_as):
    # ほかのサイトからの POST（Origin が違う・Sec-Fetch-Site が cross-site）ではログアウトしない
    login_as("someone@lineworks-local.info")
    resp = client.post("/auth/logout", headers={"Origin": "https://evil.example.com"})
    assert resp.status_code == 403 and "この画面からは操作できません。" in resp.text
    assert client.post("/auth/logout", headers={"Sec-Fetch-Site": "cross-site"}).status_code == 403
    assert db.query(UserSession).count() == 1
    assert client.post("/auth/logout", headers={"Origin": "https://bento.lineworks-local.net"}).status_code == 200
    assert db.query(UserSession).count() == 0


def test_idle_session_expires_and_use_extends_it(client, db, login_as, settings, monkeypatch):
    """スライド式（2026-12-03 オーナーの依頼）: 90 日以内に使えば、持ち時間が使った時から 90 日に戻る。
    使わずに 90 日を過ぎたら切れる。"""
    from datetime import timedelta

    from app.timeutil import now_utc

    rpc.register("api_bootstrap", lambda ctx: "ok")
    login_as("someone@lineworks-local.info")
    row = db.query(UserSession).one()
    # ログイン直後の期限は 2160 時間（90 日）後
    assert abs((row.expires_at - row.created_at) - timedelta(hours=settings.session_idle_hours)) < timedelta(seconds=5)
    assert settings.session_idle_hours == 2160 and settings.session_max_age_days == 90
    created = row.created_at

    # 89 日後に使うと、そこから 90 日に延びる
    later = created + timedelta(days=89)
    monkeypatch.setattr(auth, "now_utc", lambda: later)
    assert client.post("/api/rpc/api_bootstrap", json=[]).status_code == 200
    db.expire_all()
    assert db.query(UserSession).one().expires_at >= later + timedelta(days=90) - timedelta(seconds=1)

    # 最初のログインから 178 日でも、間に使っていればまだ使える
    monkeypatch.setattr(auth, "now_utc", lambda: created + timedelta(days=178))
    assert client.post("/api/rpc/api_bootstrap", json=[]).status_code == 200

    # 最後に使ってから 90 日を過ぎたら切れる
    db.expire_all()
    last = db.query(UserSession).one().expires_at
    monkeypatch.setattr(auth, "now_utc", lambda: last + timedelta(minutes=1))
    assert client.post("/api/rpc/api_bootstrap", json=[]).status_code == 401


def _session_set_cookies(resp):
    return [h for h in resp.headers.get_list("set-cookie") if h.startswith(auth.SESSION_COOKIE + "=")]


def test_session_cookie_is_reissued_after_one_day(client, db, login_as, monkeypatch):
    from datetime import timedelta

    from app.timeutil import now_utc

    rpc.register("api_bootstrap", lambda ctx: "ok")
    login_as("someone@lineworks-local.info")
    t0 = now_utc()

    # 1 日未満: クッキーを出し直さない
    monkeypatch.setattr(auth, "now_utc", lambda: t0 + timedelta(hours=23))
    resp = client.post("/api/rpc/api_bootstrap", json=[])
    assert resp.status_code == 200 and _session_set_cookies(resp) == []

    # 1 日以上: 同じ属性で、持ち時間 90 日のクッキーを出し直す（RPC の JSON でも画面の HTML でも）
    monkeypatch.setattr(auth, "now_utc", lambda: t0 + timedelta(days=2))
    for resp in (client.post("/api/rpc/api_bootstrap", json=[]), client.get("/")):
        cookies = _session_set_cookies(resp)
        assert len(cookies) == 1, cookies
        c = cookies[0].lower()
        assert "max-age=7776000" in c and "secure" in c and "httponly" in c and "samesite=lax" in c and "path=/" in c
        assert "domain=" not in c  # __Host- の条件
    # 中身（DB のセッション）は同じ 1 行のまま
    assert db.query(UserSession).count() == 1


def test_expired_session_still_goes_to_login(client, db, login_as, monkeypatch):
    from datetime import timedelta

    rpc.register("api_bootstrap", lambda ctx: "ok")
    login_as("someone@lineworks-local.info")
    row = db.query(UserSession).one()
    monkeypatch.setattr(auth, "now_utc", lambda: row.expires_at + timedelta(minutes=1))
    resp = client.post("/api/rpc/api_bootstrap", json=[])
    assert resp.status_code == 401 and _session_set_cookies(resp) == []
    page = client.get("/")
    assert page.status_code in (302, 303, 307) and "/auth/login" in page.headers["location"]


def test_logout_is_not_overridden_by_renewal(client, db, login_as, monkeypatch):
    from datetime import timedelta

    from app.timeutil import now_utc

    login_as("someone@lineworks-local.info")
    t0 = now_utc()
    monkeypatch.setattr(auth, "now_utc", lambda: t0 + timedelta(days=2))
    resp = client.post("/auth/logout", headers={"Origin": "https://bento.lineworks-local.net"})
    assert resp.status_code == 200
    cookies = _session_set_cookies(resp)
    assert all("max-age=0" in c.lower() or "expires=" in c.lower() for c in cookies)
    assert db.query(UserSession).count() == 0


def test_idle_session_expires_with_shorter_idle_setting(client, db, settings, monkeypatch):
    from datetime import timedelta

    from conftest import login, make_settings

    short = make_settings(session_idle_hours=12)
    client.app.dependency_overrides[auth.get_settings] = lambda: short
    rpc.register("api_bootstrap", lambda ctx: "ok")
    login(client, db, "someone@lineworks-local.info", short)
    created = db.query(UserSession).one().created_at
    monkeypatch.setattr(auth, "now_utc", lambda: created + timedelta(hours=11))
    assert client.post("/api/rpc/api_bootstrap", json=[]).status_code == 200
    monkeypatch.setattr(auth, "now_utc", lambda: created + timedelta(hours=11 + 13))
    assert client.post("/api/rpc/api_bootstrap", json=[]).status_code == 401


def test_session_never_outlives_max_age(settings):
    from datetime import datetime, timedelta, timezone

    created = datetime(2026, 11, 1, tzinfo=timezone.utc)
    near_end = created + timedelta(days=settings.session_max_age_days) - timedelta(hours=1)
    assert auth._session_expiry(created, near_end, settings) == created + timedelta(days=settings.session_max_age_days)


def test_revoke_sessions_removes_all_sessions_of_one_email(db, settings):
    from fastapi.responses import Response

    for email in ("a@lineworks-local.info", "a@lineworks-local.info", "b@lineworks-local.info"):
        auth.create_session(db, Response(), email, settings)
    assert auth.revoke_sessions(db, " A@lineworks-local.info ") == 2
    db.commit()
    assert [s.email for s in db.query(UserSession).all()] == ["b@lineworks-local.info"]
    assert auth.revoke_sessions(db, "") == 0


def test_tampered_session_cookie_is_rejected(client, login_as):
    login_as("someone@lineworks-local.info")
    value = client.cookies.get(auth.SESSION_COOKIE)
    client.cookies.set(auth.SESSION_COOKIE, value[:-2] + ("AA" if not value.endswith("AA") else "BB"))
    assert client.post("/api/rpc/api_bootstrap", json=[]).status_code == 401


def test_admin_is_admin_users_on_plus_bootstrap_admins(db, settings):
    assert auth.is_bootstrap_admin("owner@lineworks-local.info", settings)
    assert auth.is_bootstrap_admin(" OWNER@lineworks-local.info ", settings)
    assert not auth.is_bootstrap_admin("", settings)
    assert auth.is_admin(db, "owner@lineworks-local.info", settings)  # 一覧が空でもオーナーは管理者
    assert not auth.is_admin(db, "boss@lineworks-local.info", settings)  # 一覧が空でも全員を管理者にしない
    for email, active in (("Boss@LineWorks-Local.info ", " on "), ("off@lineworks-local.info", "OFF"),
                          ("blank@lineworks-local.info", ""), ("", "ON")):
        db.add(AdminUser(email=email, name="", active=active))
    db.commit()
    assert auth.admin_emails(db) == ["boss@lineworks-local.info"]
    assert auth.is_admin(db, "BOSS@lineworks-local.info", settings)
    assert not auth.is_admin(db, "off@lineworks-local.info", settings)
    assert not auth.is_admin(db, "blank@lineworks-local.info", settings)
    assert not auth.is_admin(db, "", settings)


def test_cookie_names_are_bento():
    assert auth.SESSION_COOKIE == "__Host-bento_session"
    assert auth.LOGIN_FLOW_COOKIE == "__Host-bento_login"


def test_user_name_is_local_part():
    u = auth.user_from_email(" Tanaka.Taro@lineworks-local.info ")
    assert u.email == "tanaka.taro@lineworks-local.info" and u.name == "tanaka.taro"

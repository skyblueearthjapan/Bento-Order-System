"""テストの土台。SQLite（メモリー）に models の表を作り、FastAPI を https://testserver で動かす。

使い方（担当 W・M・D）:
- `db` フィクスチャ: 空の表がそろった Session。`session_factory` も使える（worker・jobs のテスト）。
- `client` フィクスチャ: TestClient（業務関数は登録しない。rpc.register で差し込む）。
- `login_as(email)`: そのメールでログインした状態のクッキーを client に付ける。
- `make_admin(email)`: admin_users に有効（ON）な行を足す。
- `settings` フィクスチャ: テスト用の Settings（APP_ENV=staging）。`make_settings(**上書き)` で別の値。`prod_settings()` は production。
- `fake_transport` フィクスチャ: メールを送らずに記録する偽物（services.mail に差し込み済み）。
- `freeze_jst(monkeypatch, "2026-12-03 07:59:59")`: timeutil.now_jst / now_utc をその日本時間に固定する。
PostgreSQL だけの機能（advisory lock・行ロック）は SQLite では何もしないので、同じコードがそのまま動く。
TEST_DATABASE_URL を渡すと PostgreSQL で動く（DB 名に test を含まないものは拒む）。
"""
from __future__ import annotations

import os

from cryptography.fernet import Fernet

PROD_SHEET = "1L5JhsWYcmGMs3-tTw1Y-TC_yn1CNybw4SKgg_HaB2ow"
MASTER_SOURCE = "1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ"
ORIGIN = "https://bento.lineworks-local.net"
PORTAL = "https://portal.example.lineworks-local.info/exec"

# app を import する前に環境変数をそろえる（config は起動時に必須値を確かめる）
TEST_ENV = {
    "APP_ENV": "staging",
    "DATABASE_URL": "sqlite+pysqlite:///:memory:",
    "PUBLIC_ORIGIN": ORIGIN,
    "GOOGLE_OAUTH_CLIENT_ID": "test-client-id.apps.googleusercontent.com",
    "GOOGLE_OAUTH_CLIENT_SECRET": "test-client-secret",
    "SESSION_SECRET": "test-session-secret-0123456789abcdef0123456789",
    "SESSION_MAX_AGE_DAYS": "90",
    "SESSION_IDLE_HOURS": "2160",
    "ALLOWED_DOMAIN": "lineworks-local.info",
    "BOOTSTRAP_ADMINS": "owner@lineworks-local.info",
    "FERNET_KEY": Fernet.generate_key().decode(),
    "DELEGATE_EMAIL": "owner@lineworks-local.info",
    "MAIL_REDIRECT_TO": "redirect@lineworks-local.info",
    "MAIL_ALLOWED_DOMAINS": "lineworks.co.jp,lineworks-local.info",
    "PROD_SPREADSHEET_ID": PROD_SHEET,
    "PROD_OUTPUT_FOLDER_ID": "prod-folder-id",
    "STAGING_SPREADSHEET_ID": "staging-sheet-id",
    "STAGING_OUTPUT_FOLDER_ID": "staging-folder-id",
    "MASTER_SOURCE_SPREADSHEET_ID": MASTER_SOURCE,
    "PORTAL_URL": PORTAL,
    "FRAME_ANCESTORS": "'self'",
    "EXPORT_HOURLY_UNTIL": "",
}
for _k, _v in TEST_ENV.items():
    os.environ[_k] = _v

from datetime import datetime  # noqa: E402

import pytest  # noqa: E402
from fastapi.testclient import TestClient  # noqa: E402
from sqlalchemy.orm import Session, sessionmaker  # noqa: E402

from app import jobs as _jobs  # noqa: E402
from app import models as _models  # noqa: E402,F401 - すべての表を読み込む
from app import rpc, timeutil  # noqa: E402
from app.auth import create_session  # noqa: E402
from app.config import Settings, get_settings  # noqa: E402
from app.db import Base, get_db, make_engine  # noqa: E402
from app.main import create_app  # noqa: E402
from app.services import mail as _mail  # noqa: E402


def make_settings(**overrides) -> Settings:
    values = {k.lower(): v for k, v in TEST_ENV.items()}
    values.update(overrides)
    return Settings(_env_file=None, **values)  # type: ignore[call-arg]


def prod_settings(**overrides) -> Settings:
    values = dict(app_env="production", staging_spreadsheet_id="", staging_output_folder_id="", mail_redirect_to="")
    values.update(overrides)
    return make_settings(**values)


@pytest.fixture
def settings() -> Settings:
    return make_settings()


def freeze_jst(monkeypatch, text: str) -> datetime:
    """timeutil.now_jst / now_utc を日本時間 'yyyy-MM-dd HH:mm:ss' に固定する（today_str も従う）。"""
    moment = datetime.strptime(text, "%Y-%m-%d %H:%M:%S").replace(tzinfo=timeutil.JST)
    monkeypatch.setattr(timeutil, "now_jst", lambda: moment)
    monkeypatch.setattr(timeutil, "now_utc", lambda: moment.astimezone(timeutil.UTC))
    return moment


def _test_database_url() -> str:
    """既定は SQLite（メモリー）。TEST_DATABASE_URL で PostgreSQL の結合テストにする。

    表を作って消すので、DB 名に test を含まない URL は拒む（本番の DB を消さないため）。
    """
    url = os.environ.get("TEST_DATABASE_URL", "").strip()
    if not url:
        return "sqlite+pysqlite:///:memory:"
    dbname = url.rsplit("/", 1)[-1].split("?", 1)[0]
    if "test" not in dbname.lower():
        raise RuntimeError("TEST_DATABASE_URL の DB 名には test を含めてください（表を消すため）")
    return url


@pytest.fixture
def engine():
    eng = make_engine(_test_database_url())
    Base.metadata.drop_all(eng)
    Base.metadata.create_all(eng)
    yield eng
    Base.metadata.drop_all(eng)
    eng.dispose()


@pytest.fixture
def session_factory(engine):
    return sessionmaker(bind=engine, expire_on_commit=False)


@pytest.fixture
def db(session_factory) -> Session:
    s = session_factory()
    yield s
    s.close()


@pytest.fixture(autouse=True)
def _reset_registries():
    """登録（RPC・仕事の種類・メールの道）をテストごとに空へ戻す。"""
    rpc.reset_registry()
    _jobs.unregister_all()
    _mail.set_transport_factory(None)
    yield
    rpc.reset_registry()
    _jobs.unregister_all()
    _mail.set_transport_factory(None)


@pytest.fixture
def app(session_factory, settings):
    application = create_app(load_handlers=False)

    def _db():
        s = session_factory()
        try:
            yield s
        finally:
            s.close()

    application.dependency_overrides[get_db] = _db
    application.dependency_overrides[get_settings] = lambda: settings
    return application


@pytest.fixture
def client(app) -> TestClient:
    # ブラウザが同じサイトの fetch に付ける Sec-Fetch-Site（RPC の入口で確かめる）を既定で付ける
    return TestClient(app, base_url="https://testserver", follow_redirects=False,
                      headers={"Sec-Fetch-Site": "same-origin"})


def login(client: TestClient, db: Session, email: str, settings: Settings | None = None) -> None:
    """email でログインしたセッションを作り、クッキーを client に付ける。"""
    from fastapi.responses import Response

    response = Response()
    create_session(db, response, email, settings or make_settings())
    for header in response.headers.getlist("set-cookie"):
        name, _, rest = header.partition("=")
        client.cookies.set(name, rest.split(";", 1)[0])


@pytest.fixture
def login_as(client, db, settings):
    """login_as('someone@lineworks-local.info') でその人としてログインする。"""
    return lambda email: login(client, db, email, settings)


@pytest.fixture
def make_admin(db):
    """make_admin('soumu@lineworks-local.info', active='ON') で admin_users に行を足す。"""

    def _add(email: str, active: str = "ON", name: str = "") -> None:
        db.add(_models.AdminUser(email=email, name=name, active=active))
        db.commit()

    return _add


class FakeTransport:
    """送ったメール（EmailMessage）を sent に貯める。fail=例外 で失敗させる。found で送信済み確認の答え。"""

    def __init__(self):
        self.sent = []
        self.fail: Exception | None = None
        self.found = ""
        self.find_calls = []

    def send(self, msg):
        if self.fail is not None:
            raise self.fail
        self.sent.append(msg)
        return f"gmail-{len(self.sent)}"

    def find_sent(self, message_id):
        self.find_calls.append(message_id)
        return self.found


@pytest.fixture
def fake_transport():
    t = FakeTransport()
    _mail.set_transport_factory(lambda db, s: t)
    return t

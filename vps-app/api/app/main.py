"""FastAPI の入口。画面 `/`（pages.py）、/api/rpc/{fn}、/auth/*（/auth/google-delegate/* を含む）、/healthz。

起動時に設定を読み（欠けていれば起動しない）、安全装置を確かめ、業務関数（app.domain.register。担当 W）を登録する。
CSP などの応答ヘッダーは web（nginx）が付ける（api は付けない。web/nginx.conf）。
起動: `uvicorn --factory app.main:create_app`
"""
from __future__ import annotations

import logging

from fastapi import Depends, FastAPI, Request
from fastapi.responses import Response
from sqlalchemy import text
from sqlalchemy.orm import Session

from app import agent_api, auth, google_delegate, internal, pages, rpc, safety
from app.config import get_settings
from app.db import get_db

log = logging.getLogger(__name__)


class DropQueryString(logging.Filter):
    """uvicorn のアクセスログから URL のクエリを外す（窓口の ?workerCode= や日付、/auth/callback の ?code= を残さない）。

    uvicorn.access の記録の args は (client_addr, method, full_path, http_version, status_code)。
    """

    def filter(self, record: logging.LogRecord) -> bool:
        args = record.args
        if isinstance(args, tuple) and len(args) >= 3 and isinstance(args[2], str) and "?" in args[2]:
            record.args = args[:2] + (args[2].split("?", 1)[0],) + args[3:]
        return True


def install_access_log_filter() -> None:
    access = logging.getLogger("uvicorn.access")
    if not any(isinstance(f, DropQueryString) for f in access.filters):
        access.addFilter(DropQueryString())


def create_app(load_handlers: bool = True) -> FastAPI:
    settings = get_settings()  # fail-closed: 必須の値が欠けていればここで止まる
    safety.verify_startup(settings)  # 書き込み先が許可リストを通らなければ止まる
    logging.basicConfig(level=logging.INFO)
    install_access_log_filter()
    log.info("starting bento api (APP_ENV=%s)", settings.app_env)

    app = FastAPI(title="bento", docs_url=None, redoc_url=None, openapi_url=None)

    @app.middleware("http")
    async def _renew_session_cookie(request: Request, call_next):
        response = await call_next(request)
        auth.apply_session_renewal(request, response, settings)
        return response

    @app.exception_handler(auth.AuthRequired)
    async def _auth_required(request: Request, exc: auth.AuthRequired) -> Response:
        return rpc.json_response({"ok": False, "error": auth.ERR_LOGIN_REQUIRED, "login": auth.LOGIN_URL}, 401)

    @app.get("/healthz")
    def healthz(db: Session = Depends(get_db)) -> Response:
        # env は切り替えの確認（staging / production）に使う。秘密は出さない。
        try:
            db.execute(text("SELECT 1"))
        except Exception:  # noqa: BLE001
            log.exception("healthz: db check failed")
            return rpc.json_response({"ok": False}, 503)
        return rpc.json_response({"ok": True, "env": settings.app_env})

    app.include_router(auth.router)
    app.include_router(google_delegate.router)
    app.include_router(rpc.router)
    app.include_router(internal.router)
    app.include_router(agent_api.router)
    app.include_router(pages.router)

    if load_handlers:
        log.info("rpc handlers: %s", rpc.load_domain_handlers())
    return app

"""画面の入口 `GET /`（GAS の doGet の代わり。`src/Code.gs:8-46` と同じ振り分け。実装仕様 2-1）。

- 全ページでログインが要る（今の `access: DOMAIN` と同じ）。
  - 未ログイン: 普通は `/auth/login?next=<今のパスとクエリ>` へ 302。
  - `Sec-Fetch-Dest: iframe`（埋め込みの中）のときは login_top.html.j2 を 200 で返す。「ログイン」ボタンは
    `target="_top"` で画面全体を `/auth/login?next=…` へ移す（iframe の中では Google のログイン画面を出せないため。計画書 4-2）。
- `?page=admin`: 管理者なら admin、違えば denied（GAS の doGet と同じ）。`embed=1` で embedded=true。
- それ以外: index。
- テンプレートは担当 U（templates/*.j2）。差し込む値は GAS と同じ名前（自動エスケープ）と、
  JS へ渡す値の JSON の塊 `{{ init_json|safe }}`（`<`・`>`・`&` を \\u 形式にしてあるので `</script>` を閉じられない）。
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any
from urllib.parse import quote

import jinja2
from fastapi import APIRouter, Depends, Request
from fastapi.responses import HTMLResponse, RedirectResponse, Response
from sqlalchemy.orm import Session

from app import auth, timeutil
from app.config import Settings, get_settings
from app.constants import APP_TITLE
from app.db import get_db

router = APIRouter()

TEMPLATES_DIR = Path(__file__).resolve().parent / "templates"
_env = jinja2.Environment(
    loader=jinja2.FileSystemLoader(str(TEMPLATES_DIR)),
    autoescape=True,
    keep_trailing_newline=True,
)
_NO_STORE = {"Cache-Control": "no-store"}


def json_for_script(data: Any) -> str:
    """`<script type="application/json">` に入れてよい JSON（< > & を \\u003c \\u003e \\u0026 に）。"""
    text = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    return text.replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")


def _first(request: Request, name: str) -> str | None:
    """GAS の e.parameter と同じく、同じ名前が複数あれば最初の値。"""
    values = request.query_params.getlist(name)
    return values[0] if values else None


def render(template: str, status_code: int = 200, **context: Any) -> HTMLResponse:
    html = _env.get_template(template).render(**context)
    return HTMLResponse(html, status_code=status_code, headers=_NO_STORE)


def login_url_for(request: Request) -> str:
    """今のパスとクエリへ戻るログインの URL。"""
    here = request.url.path + (("?" + request.url.query) if request.url.query else "")
    return auth.LOGIN_URL + "?next=" + quote(auth.safe_next(here), safe="")


@router.get("/", include_in_schema=False)
def page_entry(
    request: Request,
    user: Any = Depends(auth.get_optional_user),
    db: Session = Depends(get_db),
    settings: Settings = Depends(get_settings),
) -> Response:
    if user is None:
        login_url = login_url_for(request)
        if request.headers.get("sec-fetch-dest", "").lower() == "iframe":
            return render("login_top.html.j2", appTitle=APP_TITLE, loginUrl=login_url)
        return RedirectResponse(login_url, status_code=302, headers=_NO_STORE)

    email = user.email
    today = timeutil.today_str()
    init_json = json_for_script({"INIT_TODAY": today, "INIT_CURRENT_USER_EMAIL": email})

    if _first(request, "page") == "admin":
        embedded = _first(request, "embed") == "1"
        common = {"appTitle": APP_TITLE, "currentUserEmail": email, "appUrl": settings.app_url, "embedded": embedded}
        if auth.is_admin(db, email, settings):
            return render("admin.html.j2", init_json=init_json, **common)
        return render("denied.html.j2", **common)

    return render("index.html.j2", appTitle=APP_TITLE, portalUrl=settings.portal_url, init_json=init_json)

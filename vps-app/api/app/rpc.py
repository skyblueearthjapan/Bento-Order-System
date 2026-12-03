"""画面から呼ぶ関数（RPC）の登録と呼び出し。`POST /api/rpc/{fn}`、本文は引数の JSON 配列（実装仕様 2-2）。

応答:
- 成功      200 {"ok": true, "result": ...}
- 業務エラー 400 {"ok": false, "error": "GAS 版と同じ日本語の文"}（RpcError を raise する）
- 未ログイン 401 {"ok": false, "error": ..., "login": "/auth/login"}（main.py）
- 知らない関数 404、まだ作っていない関数 501、冪等キーが処理中 409、想定外のエラー 500

公開する関数は閉じたリスト（12 個。GAS 版と同じ名前）。登録（担当 W）は app/domain/register.py の HANDLERS。
関数の形は `def save_period(ctx: RpcContext, p, impact=None)` のように GAS 版と同じ並びの位置引数。
戻り値は JSON にできる値（日時・日付・Decimal は serialize.json_default で文字・数になる）。

権限: `api_admin_*` は呼ぶ前に管理者か確かめる（GAS の MenuService.assertAdmin と同じ文の 400）。
業務関数の中で ctx.is_admin を使ってもよい（api_bootstrap の isAdmin）。

トランザクション: commit と rollback は rpc.py が行う（業務関数は commit しない）。
1 件ずつの失敗を巻き戻すときは ctx.db.begin_nested()（savepoint）を使う。
"""
from __future__ import annotations

import inspect
import json
import logging
import re
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import Any

from fastapi import APIRouter, Depends, Request
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import Response
from sqlalchemy import delete
from sqlalchemy.exc import IntegrityError
from sqlalchemy.orm import Session

from app.auth import CurrentUser, is_admin, require_user
from app.config import Settings, get_settings
from app.constants import ERR_NOT_ADMIN
from app.db import get_db
from app.models import IdempotencyKey
from app.serialize import json_default
from app.timeutil import now_utc

log = logging.getLogger(__name__)

# 画面から呼ぶ関数（閉じたリスト・12 個。GAS 版と同じ名前。計画書 3-1）
READ_ONLY_FUNCTIONS: frozenset[str] = frozenset(
    {"api_bootstrap", "api_getReservationsInRange", "api_admin_bootstrap", "api_admin_getReservation"}
)
WRITE_FUNCTIONS: frozenset[str] = frozenset(
    {
        "api_applyPatch",
        "api_admin_uploadFlyer",
        "api_admin_savePeriod",
        "api_admin_setPeriodActive",
        "api_admin_deletePeriod",
        "api_admin_saveToku",
        "api_admin_deleteToku",
        "api_admin_fixReservation",
    }
)
RPC_FUNCTIONS: tuple[str, ...] = (
    "api_bootstrap",
    "api_applyPatch",
    "api_getReservationsInRange",
    "api_admin_bootstrap",
    "api_admin_uploadFlyer",
    "api_admin_savePeriod",
    "api_admin_setPeriodActive",
    "api_admin_deletePeriod",
    "api_admin_saveToku",
    "api_admin_deleteToku",
    "api_admin_getReservation",
    "api_admin_fixReservation",
)
ADMIN_PREFIX = "api_admin_"

IDEMPOTENCY_HEADER = "X-Idempotency-Key"
_IDEMPOTENCY_KEY_RE = re.compile(r"^[A-Za-z0-9._:-]{8,128}$")

ERR_SHAPE = "呼び出しの形が正しくありません。"
ERR_FORBIDDEN_ORIGIN = "この画面からは操作できません。"
ERR_ARGS = "引数の数が正しくありません。"
ERR_INTERNAL = "サーバーでエラーが起きました。時間をおいてもう一度お試しください。"
ERR_IN_PROGRESS = "同じ操作を処理しています。少し待ってから画面を読み込み直してください。"
ERR_KEY_REUSED = "同じ操作キーが別の操作に使われています。画面を読み込み直してください。"
ERR_UNKNOWN_FN = "その操作はありません。"


class RpcError(Exception):
    """業務エラー。message は画面にそのまま出る（GAS 版の throw new Error('...') と同じ文にする）。"""

    def __init__(self, message: str):
        super().__init__(message)
        self.message = message


class RpcNotImplemented(Exception):
    pass


@dataclass
class RpcContext:
    """業務関数に渡す。

    - db: この呼び出しのセッション（commit しない）
    - user: CurrentUser(email, name)。email は Google ログインのメール（小文字・空にならない）
    - settings: app.config.Settings
    - fn: 呼ばれた関数名
    - is_admin: 管理者か（admin_users の有効な人 ∪ BOOTSTRAP_ADMINS。最初に読んだときに 1 回だけ調べる）
    """

    db: Session
    user: CurrentUser
    settings: Settings
    request: Request | None = None
    fn: str = ""
    _is_admin: bool | None = field(default=None, repr=False)

    @property
    def is_admin(self) -> bool:
        if self._is_admin is None:
            self._is_admin = is_admin(self.db, self.user.email, self.settings)
        return self._is_admin


Handler = Callable[..., Any]


def _not_implemented(ctx: RpcContext, *args: Any) -> Any:
    raise RpcNotImplemented()


_registry: dict[str, Handler] = {}


def reset_registry() -> None:
    """すべてを「まだ作っていない（501）」に戻す。"""
    _registry.clear()
    _registry.update({name: _not_implemented for name in RPC_FUNCTIONS})


reset_registry()


def register(name: str, handler: Handler | None = None):
    """関数を登録する。12 関数以外の名前は ValueError。デコレーターとしても使える。"""
    if name not in RPC_FUNCTIONS:
        raise ValueError(f"公開できない関数名です: {name}")

    def _do(h: Handler) -> Handler:
        _registry[name] = h
        return h

    return _do(handler) if handler is not None else _do


def get_handler(name: str) -> Handler | None:
    return _registry.get(name)


def is_implemented(name: str) -> bool:
    return _registry.get(name, _not_implemented) is not _not_implemented


def load_domain_handlers() -> list[str]:
    """app.domain.register.register_all(register) を呼ぶ。登録できた関数名を返す（無い関数は 501 のまま）。"""
    from app.domain import register as domain_register

    return domain_register.register_all(register)


# ===== JSON =====


def _dumps(body: dict[str, Any]) -> str:
    return json.dumps(body, ensure_ascii=False, default=json_default, separators=(",", ":"))


def json_response(body: dict[str, Any] | str, status_code: int = 200) -> Response:
    content = body if isinstance(body, str) else _dumps(body)
    return Response(
        content=content,
        status_code=status_code,
        media_type="application/json; charset=utf-8",
        headers={"Cache-Control": "no-store"},
    )


def error_response(message: str, status_code: int) -> Response:
    return json_response({"ok": False, "error": message}, status_code)


# ===== 呼び出し =====


def _call(ctx: RpcContext, handler: Handler, args: list[Any]) -> Any:
    try:
        bound = inspect.signature(handler).bind(ctx, *args)
    except TypeError as exc:
        raise RpcError(ERR_ARGS) from exc
    return handler(*bound.args, **bound.kwargs)


def _replay(db: Session, user_email: str, key: str, fn: str) -> Response | None:
    row = db.get(IdempotencyKey, (user_email, key))
    if row is None:
        return None
    if row.fn != fn:
        return error_response(ERR_KEY_REUSED, 400)
    if not row.completed:
        return error_response(ERR_IN_PROGRESS, 409)
    return json_response(row.response_json)


def purge_idempotency_keys(db: Session, now: datetime | None = None, older_than_hours: int = 24) -> int:
    """古い二重押し対策のキーを消す（worker の purge）。消した件数を返す。commit は呼び出し側。"""
    cutoff = (now or now_utc()) - timedelta(hours=older_than_hours)
    result = db.execute(delete(IdempotencyKey).where(IdempotencyKey.created_at < cutoff))
    return int(result.rowcount or 0)


def dispatch(fn: str, args: list[Any], *, db: Session, user: CurrentUser, settings: Settings,
             request: Request | None = None, idempotency_key: str | None = None) -> Response:
    handler = _registry.get(fn)
    if handler is None:
        return error_response(ERR_UNKNOWN_FN, 404)
    ctx = RpcContext(db=db, user=user, settings=settings, request=request, fn=fn)
    use_key = bool(idempotency_key) and fn not in READ_ONLY_FUNCTIONS

    try:
        # MenuService.assertAdmin（api_admin_* の最初の行）と同じ: 管理者でなければ同じ文で断る
        if fn.startswith(ADMIN_PREFIX) and not ctx.is_admin:
            db.rollback()
            return error_response(ERR_NOT_ADMIN, 400)

        key_row: IdempotencyKey | None = None
        if use_key:
            replay = _replay(db, user.email, idempotency_key, fn)  # type: ignore[arg-type]
            if replay is not None:
                db.rollback()
                return replay
            key_row = IdempotencyKey(user_email=user.email, key=idempotency_key, fn=fn, created_at=now_utc())
            db.add(key_row)
            try:
                # PostgreSQL では、同じキーを処理中の別の呼び出しがあれば、その確定まで待ってから重複になる
                db.flush()
            except IntegrityError:
                db.rollback()
                replay = _replay(db, user.email, idempotency_key, fn)  # type: ignore[arg-type]
                db.rollback()
                return replay or error_response(ERR_IN_PROGRESS, 409)

        result = _call(ctx, handler, args)
        body = _dumps({"ok": True, "result": result})
        if key_row is not None:
            key_row.response_json = body
            key_row.completed = True
        db.commit()
        return json_response(body)
    except RpcError as exc:
        db.rollback()
        return error_response(exc.message, 400)
    except RpcNotImplemented:
        db.rollback()
        return error_response(f"この機能はまだ用意されていません。（{fn}）", 501)
    except Exception:
        log.exception("rpc %s failed", fn)
        db.rollback()
        return error_response(ERR_INTERNAL, 500)


router = APIRouter()


@router.post("/api/rpc/{fn}")
async def call_rpc(
    fn: str,
    request: Request,
    db: Session = Depends(get_db),
    settings: Settings = Depends(get_settings),
    user: CurrentUser = Depends(require_user),
) -> Response:
    # 入口の確認: 同じサイトの画面からの JSON の呼び出しだけを受ける（ほかのサイトからの書き込みを止める）。
    # Origin があれば PUBLIC_ORIGIN と照合し、無ければブラウザの Sec-Fetch-Site: same-origin を求める。
    origin = request.headers.get("origin")
    if origin is not None:
        if origin.rstrip("/") != settings.public_origin:
            return error_response(ERR_FORBIDDEN_ORIGIN, 403)
    elif request.headers.get("sec-fetch-site") != "same-origin":
        return error_response(ERR_FORBIDDEN_ORIGIN, 403)
    content_type = request.headers.get("content-type", "").split(";", 1)[0].strip().lower()
    if content_type != "application/json":
        return error_response(ERR_SHAPE, 415)
    if fn not in _registry:
        return error_response(ERR_UNKNOWN_FN, 404)

    raw = await request.body()
    if raw.strip():
        try:
            args = json.loads(raw)
        except ValueError:
            return error_response(ERR_SHAPE, 400)
    else:
        args = []
    if not isinstance(args, list):
        return error_response(ERR_SHAPE, 400)

    key = request.headers.get(IDEMPOTENCY_HEADER)
    if key is not None and not _IDEMPOTENCY_KEY_RE.match(key):
        return error_response(ERR_SHAPE, 400)

    return await run_in_threadpool(
        dispatch, fn, args, db=db, user=user, settings=settings, request=request, idempotency_key=key
    )

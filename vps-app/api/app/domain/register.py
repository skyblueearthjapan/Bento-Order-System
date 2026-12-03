"""rpc への登録（rpc.load_domain_handlers が register_all(register) を呼ぶ）。担当 F の土台。

関数名 → (モジュール, 関数名)。担当 W はこの表の名前で関数を作る（表を書き換えなくても差し込まれる）。
モジュールや関数がまだ無ければ登録しない（その関数は 501 のまま）。モジュールの中の import エラーは隠さない。
関数の形は `def apply_patch(ctx, changes)` のように、第 1 引数が rpc.RpcContext、その後は GAS と同じ並び。
"""
from __future__ import annotations

import importlib
import logging

log = logging.getLogger(__name__)

HANDLERS: dict[str, tuple[str, str]] = {
    # 予約の画面（Code.gs）
    "api_bootstrap": ("app.domain.reservations", "api_bootstrap"),
    "api_applyPatch": ("app.domain.reservations", "api_apply_patch"),
    "api_getReservationsInRange": ("app.domain.reservations", "api_get_reservations_in_range"),
    # 総務設定（AdminApi.gs）
    "api_admin_bootstrap": ("app.domain.admin", "api_admin_bootstrap"),
    "api_admin_uploadFlyer": ("app.domain.admin", "api_admin_upload_flyer"),
    "api_admin_savePeriod": ("app.domain.admin", "api_admin_save_period"),
    "api_admin_setPeriodActive": ("app.domain.admin", "api_admin_set_period_active"),
    "api_admin_deletePeriod": ("app.domain.admin", "api_admin_delete_period"),
    "api_admin_saveToku": ("app.domain.admin", "api_admin_save_toku"),
    "api_admin_deleteToku": ("app.domain.admin", "api_admin_delete_toku"),
    "api_admin_getReservation": ("app.domain.admin", "api_admin_get_reservation"),
    "api_admin_fixReservation": ("app.domain.admin", "api_admin_fix_reservation"),
}


def _import(module: str):
    try:
        return importlib.import_module(module)
    except ModuleNotFoundError as exc:
        if exc.name == module:  # モジュールそのものがまだ無い
            return None
        raise


def register_all(register) -> list[str]:
    """登録できた関数名を返す。"""
    done: list[str] = []
    for name, (module_name, attr) in HANDLERS.items():
        module = _import(module_name)
        handler = getattr(module, attr, None) if module is not None else None
        if handler is None:
            log.warning("rpc %s is not implemented yet (%s.%s)", name, module_name, attr)
            continue
        register(name, handler)
        done.append(name)
    return done

"""安全装置（実装仕様 4 章）。書き込み先を許可リストで決め、環境に合わない先へは書かせない。

- staging: スプレッドシートは STAGING_SPREADSHEET_ID と、STAGING_OUTPUT_FOLDER_ID の中に作ったファイルだけ。
  Drive（月度ファイル・チラシ・一時ファイルの作成・共有・ゴミ箱）は STAGING_OUTPUT_FOLDER_ID の系統だけ。
  メールは MAIL_REDIRECT_TO へ寄せる。
- production: スプレッドシートは PROD_SPREADSHEET_ID と、PROD_OUTPUT_FOLDER_ID の中のファイル（月度ファイル・一時ファイル）だけ。
  Drive は PROD_OUTPUT_FOLDER_ID の系統だけ。
- どの環境でも、外部マスタ（NEVER_WRITABLE_SPREADSHEET_IDS）へは書かない。staging から本番のシートへは書かない。

呼ぶ場所: 起動時（verify_startup。api と worker）と、書き込みの直前（services/drive.py・services/sheets.py）。
月度ファイルなど出力フォルダの中のスプレッドシートは、Drive の parents をたどった祖先を ancestor_ids に渡して確かめる
（services/sheets.SheetsApi が書く前に自分でたどる）。
"""
from __future__ import annotations

import logging
from collections.abc import Iterable

from app.config import MASTER_SOURCE_SPREADSHEET_ID_FIXED, Settings, get_settings

log = logging.getLogger(__name__)


class UnsafeWriteError(RuntimeError):
    """許可していない書き込み先。処理を止める（握りつぶさない）。"""


def _settings(settings: Settings | None) -> Settings:
    return settings or get_settings()


# どの環境からも書き込まないスプレッドシート（読むだけ）
NEVER_WRITABLE_SPREADSHEET_IDS = frozenset({MASTER_SOURCE_SPREADSHEET_ID_FIXED})


def fixed_writable_spreadsheet_ids(settings: Settings | None = None) -> frozenset[str]:
    """ID で許すスプレッドシート（データの書き出し先）。出力フォルダの中のファイルは別に親で確かめる。"""
    s = _settings(settings)
    return frozenset({s.staging_spreadsheet_id}) if s.is_staging else frozenset({s.prod_spreadsheet_id})


def assert_writable_spreadsheet(spreadsheet_id: str, ancestor_ids: Iterable[str] | None = None,
                                settings: Settings | None = None) -> str:
    """書き込んでよいスプレッドシートか（許可リスト）。ほかは UnsafeWriteError。

    - データの書き出し先（staging は STAGING_SPREADSHEET_ID、production は PROD_SPREADSHEET_ID）は ID で許す。
    - それ以外は、出力フォルダの中のファイル（月度ファイル・一時ファイル）だけ。ancestor_ids に Drive の parents を
      たどった祖先（近い順）を渡す。渡さなければ拒む。
    """
    s = _settings(settings)
    sid = (spreadsheet_id or "").strip()
    if not sid:
        raise UnsafeWriteError("書き込み先のスプレッドシート ID が空です")
    if sid in NEVER_WRITABLE_SPREADSHEET_IDS:
        raise UnsafeWriteError("読むだけのスプレッドシート（外部マスタ）へは書き込めません")
    if sid in fixed_writable_spreadsheet_ids(s):
        return sid
    if s.is_staging and sid == s.prod_spreadsheet_id:
        raise UnsafeWriteError("ステージングから本番のスプレッドシートへは書き込めません")
    if not s.is_staging and s.staging_spreadsheet_id and sid == s.staging_spreadsheet_id:
        raise UnsafeWriteError("本番からステージング用のスプレッドシートへは書き込めません")
    chain = [a.strip() for a in (ancestor_ids or ()) if a and a.strip()]
    if not chain:
        raise UnsafeWriteError("書き込みを許可していないスプレッドシートです（出力フォルダの中のファイルではありません）")
    assert_writable_drive_folder(chain[0], ancestor_ids=chain[1:], settings=s)
    return sid


def assert_writable_drive_folder(
    folder_id: str, ancestor_ids: Iterable[str] = (), settings: Settings | None = None
) -> str:
    """書き込んでよい Drive のフォルダか（ファイルの作成・共有・ゴミ箱の直前に呼ぶ）。

    サブフォルダ（お弁当チラシ など）は ID が別になるため、たどれる限りの祖先の ID も ancestor_ids に渡す。
    staging: 自分か祖先が本番の出力フォルダなら拒む。staging の出力フォルダの系統でなければ拒む。
    production: 自分か祖先が本番の出力フォルダでなければ拒む（staging の出力フォルダの系統も拒む）。
    """
    s = _settings(settings)
    fid = (folder_id or "").strip()
    if not fid:
        raise UnsafeWriteError("書き込み先のフォルダ ID が空です")
    chain = [fid] + [a.strip() for a in ancestor_ids if a and a.strip()]
    prod = s.prod_output_folder_id
    staging = s.staging_output_folder_id
    if not s.is_staging:
        if staging and staging in chain:
            raise UnsafeWriteError("本番からステージング用の出力フォルダへは書き込めません")
        if prod not in chain:
            raise UnsafeWriteError("本番では本番の出力フォルダ（PROD_OUTPUT_FOLDER_ID）の中にだけ書き込めます")
        return fid
    if prod in chain:
        raise UnsafeWriteError("ステージングから本番の出力フォルダへは書き込めません")
    if staging not in chain:
        raise UnsafeWriteError("ステージングではステージング用の出力フォルダの中にだけ書き込めます")
    return fid


def export_spreadsheet_id(settings: Settings | None = None) -> str:
    """データの書き出し先。production は PROD_SPREADSHEET_ID、staging は STAGING_SPREADSHEET_ID。"""
    s = _settings(settings)
    target = s.staging_spreadsheet_id if s.is_staging else s.prod_spreadsheet_id
    return assert_writable_spreadsheet(target, settings=s)


def output_root_folder_id(settings: Settings | None = None) -> str:
    """月度ファイル・チラシ・一時ファイルの置き場（GAS の ADMIN_OUTPUT_FOLDER_ID）。staging は STAGING_OUTPUT_FOLDER_ID。"""
    s = _settings(settings)
    target = s.staging_output_folder_id if s.is_staging else s.prod_output_folder_id
    return assert_writable_drive_folder(target, settings=s)


def forced_mail_redirect(settings: Settings | None = None) -> str:
    """staging では全メールの送り先（MAIL_REDIRECT_TO）。production は ''。"""
    s = _settings(settings)
    return s.mail_redirect_to if s.is_staging else ""


def verify_startup(settings: Settings | None = None) -> None:
    """起動時の確認（api と worker）。書き込み先が許可リストを通らなければ UnsafeWriteError で起動しない。"""
    s = _settings(settings)
    export_spreadsheet_id(s)
    output_root_folder_id(s)
    if s.is_staging and not forced_mail_redirect(s):
        raise UnsafeWriteError("ステージングでは MAIL_REDIRECT_TO が必須です")

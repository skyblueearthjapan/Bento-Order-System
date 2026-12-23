"""環境変数の読み込み。必須の値が欠けている・危ない組み合わせのときは起動しない（fail-closed）。

業務用の ID（スプレッドシート・フォルダ）を読むのはこのファイルだけ（実装仕様 4 章）。
本番データのシートと外部マスタの ID はコードにも定数として持ち、.env の値と違えば起動しない。
"""
from __future__ import annotations

import re
from functools import lru_cache
from typing import Literal

from cryptography.fernet import Fernet
from pydantic import Field, field_validator, model_validator
from pydantic_settings import BaseSettings, SettingsConfigDict

from app.timeutil import parse_jst_until

# 本番データのスプレッドシート（GAS 版の Config.gs の SOURCE_SPREADSHEET_ID）。
PROD_SPREADSHEET_ID_FIXED = "1L5JhsWYcmGMs3-tTw1Y-TC_yn1CNybw4SKgg_HaB2ow"
# 外部マスタ（作業員マスタ・社内カレンダーマスタ。Config.gs の EXTERNAL_MASTER_SPREADSHEET_ID）。読むだけ。どの環境からも書かない。
MASTER_SOURCE_SPREADSHEET_ID_FIXED = "1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ"
# 外部マスタのタブ（Config.gs の MASTER_WORKER_GID・MASTER_CALENDAR_GID）。担当 D の同期が使う。
MASTER_WORKER_GID = 684189184
MASTER_CALENDAR_GID = 757513238

_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+$")
# frame-ancestors に書いてよい値: 'self' / 'none' / https://ホスト（ポート可・パスなし）
_FRAME_SOURCE_RE = re.compile(r"^(?:'self'|'none'|https://[A-Za-z0-9.-]+(?::\d+)?)$")


def split_emails(value: str | None) -> list[str]:
    """カンマ・改行・セミコロン区切りのメール。小文字にして空を除く。"""
    return [e.strip().lower() for e in re.split(r"[,\n;]", value or "") if e.strip()]


class Settings(BaseSettings):
    model_config = SettingsConfigDict(env_file=None, extra="ignore", case_sensitive=False)

    app_env: Literal["staging", "production"]
    database_url: str = Field(min_length=1)
    public_origin: str = Field(min_length=1)

    google_oauth_client_id: str = Field(min_length=1)
    google_oauth_client_secret: str = Field(min_length=1)
    session_secret: str = Field(min_length=32)
    session_max_age_days: int = Field(default=90, ge=1, le=90)
    session_idle_hours: int = Field(default=2160, ge=1, le=24 * 90)  # 使っていない時間の期限
    allowed_domain: str = Field(min_length=1)
    # 総務設定を開ける人の追加（admin_users の有効な人に足す）と、委任（/auth/google-delegate/start）を始めてよい人
    bootstrap_admins: str = Field(min_length=1)

    # 委任（Gmail・Drive・Sheets を DELEGATE_EMAIL の権限で使う）
    fernet_key: str = Field(min_length=1)
    delegate_email: str = Field(min_length=1)

    # 安全装置（実装仕様 4 章）
    mail_redirect_to: str = ""
    mail_allowed_domains: str = Field(min_length=1)
    # 日次・金曜メールの差出人の表示名（GAS の MailApp は持ち主の表示名付き）。空ならアドレスだけ
    mail_from_name: str = ""
    prod_spreadsheet_id: str = Field(min_length=1)
    prod_output_folder_id: str = Field(min_length=1)
    staging_spreadsheet_id: str = ""
    staging_output_folder_id: str = ""
    master_source_spreadsheet_id: str = Field(min_length=1)

    # 画面
    portal_url: str = Field(min_length=1)
    frame_ancestors: str = "'self'"

    # スプレッドシートの書き出し: この日時（日本時間 yyyy-MM-dd HH:mm）までは毎時、その後（空なら最初から）は毎晩だけ
    export_hourly_until: str = ""

    # スタッフ状況ダッシュボードの読み取り入口（/api/internal/today）の合言葉。空なら入口は 404
    dashboard_read_token: str = ""
    # 社内ポータル「おてつだい窓口」の入口（/api/agent/*）の合言葉。空なら入口は 404
    agent_api_token: str = ""

    @field_validator("public_origin")
    @classmethod
    def _origin(cls, v: str) -> str:
        v = v.strip().rstrip("/")
        if not v.startswith("https://"):
            raise ValueError("PUBLIC_ORIGIN は https:// で始めてください")
        return v

    @field_validator("portal_url")
    @classmethod
    def _portal(cls, v: str) -> str:
        v = v.strip()
        if not v.startswith("https://"):
            raise ValueError("PORTAL_URL は https:// で始めてください")
        return v

    @field_validator("frame_ancestors")
    @classmethod
    def _frame_ancestors(cls, v: str) -> str:
        tokens = v.split()
        if not tokens:
            raise ValueError("FRAME_ANCESTORS が空です（既定は 'self'。.env では二重引用符で囲む）")
        for token in tokens:
            if not _FRAME_SOURCE_RE.match(token):
                raise ValueError(f"FRAME_ANCESTORS に使えない値です: {token}（'self' は単引用符ごと書く）")
        if "'none'" in tokens and len(tokens) > 1:
            raise ValueError("FRAME_ANCESTORS の 'none' はほかの値と一緒に書けません")
        return " ".join(tokens)

    @field_validator("allowed_domain", "delegate_email", "mail_redirect_to")
    @classmethod
    def _lower(cls, v: str) -> str:
        return v.strip().lower()

    @field_validator(
        "prod_spreadsheet_id", "prod_output_folder_id", "staging_spreadsheet_id", "staging_output_folder_id",
        "master_source_spreadsheet_id",
    )
    @classmethod
    def _strip(cls, v: str) -> str:
        return v.strip()

    @field_validator("export_hourly_until")
    @classmethod
    def _until(cls, v: str) -> str:
        parse_jst_until(v)  # 形が違えば起動しない
        return v.strip()

    @field_validator("fernet_key")
    @classmethod
    def _fernet(cls, v: str) -> str:
        try:
            Fernet(v.encode())
        except Exception as exc:  # noqa: BLE001 - 形式違いはすべて起動失敗にする
            raise ValueError("FERNET_KEY が Fernet の鍵の形式ではありません") from exc
        return v

    @model_validator(mode="after")
    def _safety(self) -> "Settings":
        if self.prod_spreadsheet_id != PROD_SPREADSHEET_ID_FIXED:
            raise ValueError("PROD_SPREADSHEET_ID が本番データのスプレッドシートの ID と違います")
        if self.master_source_spreadsheet_id != MASTER_SOURCE_SPREADSHEET_ID_FIXED:
            raise ValueError("MASTER_SOURCE_SPREADSHEET_ID が外部マスタの ID と違います")
        if not self.bootstrap_admin_list:
            raise ValueError("BOOTSTRAP_ADMINS が空です")
        if not self.delegate_email.endswith("@" + self.allowed_domain):
            raise ValueError("DELEGATE_EMAIL は社内ドメインのアドレスにしてください")
        if not self.mail_allowed_domain_list:
            raise ValueError("MAIL_ALLOWED_DOMAINS が空です")
        if self.prod_output_folder_id in (self.prod_spreadsheet_id, self.master_source_spreadsheet_id):
            raise ValueError("PROD_OUTPUT_FOLDER_ID がスプレッドシートの ID を指しています")
        if self.app_env == "staging":
            missing = [
                name
                for name in ("mail_redirect_to", "staging_spreadsheet_id", "staging_output_folder_id")
                if not getattr(self, name)
            ]
            if missing:
                raise ValueError("ステージングに必要な値がありません: " + ", ".join(n.upper() for n in missing))
            if not _EMAIL_RE.match(self.mail_redirect_to):
                raise ValueError("MAIL_REDIRECT_TO がメールアドレスの形ではありません")
            if self.staging_spreadsheet_id in (self.prod_spreadsheet_id, self.master_source_spreadsheet_id):
                raise ValueError("STAGING_SPREADSHEET_ID が本番（または外部マスタ）のスプレッドシートを指しています")
            if self.staging_output_folder_id == self.prod_output_folder_id:
                raise ValueError("STAGING_OUTPUT_FOLDER_ID が本番の出力フォルダを指しています")
        return self

    @property
    def bootstrap_admin_list(self) -> list[str]:
        return split_emails(self.bootstrap_admins)

    @property
    def mail_allowed_domain_list(self) -> list[str]:
        return [d.strip().lower().lstrip("@") for d in self.mail_allowed_domains.split(",") if d.strip()]

    def mail_address_allowed(self, addr: str) -> bool:
        """1 つのアドレスの形で、そのドメインが MAIL_ALLOWED_DOMAINS にあるとき True。"""
        text = (addr or "").strip().lower()
        if not _EMAIL_RE.match(text) or any(c in text for c in ",;<>"):
            return False
        return text.rsplit("@", 1)[1] in self.mail_allowed_domain_list

    @property
    def is_staging(self) -> bool:
        return self.app_env == "staging"

    @property
    def app_url(self) -> str:
        """自分の公開 URL（GAS の ScriptApp.getService().getUrl() の代わり）。"""
        return self.public_origin + "/"

    @property
    def admin_url(self) -> str:
        return self.public_origin + "/?page=admin"

    @property
    def oauth_redirect_uri(self) -> str:
        return self.public_origin + "/auth/callback"

    @property
    def delegate_redirect_uri(self) -> str:
        return self.public_origin + "/auth/google-delegate/callback"


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    return Settings()  # type: ignore[call-arg]

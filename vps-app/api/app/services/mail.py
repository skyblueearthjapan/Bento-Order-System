"""メールの唯一の送信口（Gmail API・DELEGATE_EMAIL の委任トークン）。担当 F の土台。

    from app.services.mail import MailDraft, send_mail
    result = send_mail(db, MailDraft(to=[addr], subject=s, body=b, attachments=[(name, data, mime)]),
                       kind="dailyReportJob", slot="2026-12-03", commit=db.commit)
    if result.sent: ...

決まり:
- 送信は必ず send_mail() を通す（直接 Gmail API を呼ぶと staging の転送・宛先の歯止め・二重送信の防止を素通りする）。
- 1 通ずつ mail_log に記録する。To が空のときは送らず（記録もせず）skipped（GAS の宛先なしと同じく何もしない）。
- 二重送信の防止: slot（日次メールはその日 'yyyy-MM-dd'、金曜メールはその土曜）を渡すと、同じ kind・slot・本来の To で
  送れた記録があれば送らずに already_sent を返す（手で動かし直したときに同じ枠で 2 通にしない。計画書 4-3 の 4）。
- MAIL_ALLOWED_DOMAINS: 本来の To・Cc（staging の転送の前）が許可ドメインでないと送らずに MailConfigError。
- staging は必ず MAIL_REDIRECT_TO へ寄せる（件名の頭に【テスト転送】、本来の To/Cc を本文の頭、Cc は落とす、添付は残す）。
- 送る前に Message-ID（と同じ値の X-Bento-Mail-Id）を決めて記録し、送り直しのときは送信済みかを確かめる（罠 22）。
- 件名・差出人名は RFC 2047、添付の日本語ファイル名は RFC 2231（filename*=utf-8''...）。添付は複数・形式は自由。
- commit を渡すと、送る直前（Message-ID の記録）と送った後に呼ぶ（worker では db.commit）。渡さなければ flush だけ。
- 差出人は DELEGATE_EMAIL。差出人名は MailDraft.from_name（既定は空＝アドレスだけ。GAS の MailApp は持ち主の名前）。
"""

from __future__ import annotations

import base64
import logging
from dataclasses import dataclass, field
from datetime import datetime
from email.headerregistry import Address
from email.message import EmailMessage
from email.policy import SMTP
from email.utils import make_msgid
from typing import Any, Callable, Protocol

from sqlalchemy import select
from sqlalchemy.orm import Session

from app import safety
from app.models import MailLog
from app.timeutil import now_utc

log = logging.getLogger(__name__)

# 1 行 998 字まで折り返さない（添付の日本語ファイル名を filename*0*= の分割にせず、filename*= の 1 つで書くため）。
MIME_POLICY = SMTP.clone(max_line_length=998)

GMAIL_SEND_URL = "https://gmail.googleapis.com/gmail/v1/users/me/messages/send"
GMAIL_MESSAGES_URL = "https://gmail.googleapis.com/gmail/v1/users/me/messages"
# Gmail が Message-ID を付け替えても探せるよう、同じ値をこのヘッダーにも入れる
MAIL_ID_HEADER = "X-Bento-Mail-Id"
FIND_SENT_LIMIT = 100  # 送信済みを探すときに見る、新しい方からの件数


class MailConfigError(RuntimeError):
    """送ってはいけない設定・宛先（staging なのに転送先が無い、許可していないドメインなど）。"""


@dataclass
class MailDraft:
    """1 通分の中身（宛先の組み立ては担当 M）。attachments は (ファイル名, バイト列, MIME タイプ)。"""

    to: list[str]
    subject: str = ""
    body: str = ""
    attachments: list[tuple[str, bytes, str]] = field(default_factory=list)
    cc: list[str] = field(default_factory=list)
    from_name: str = ""


@dataclass
class MailResult:
    """status: 'sent'（今送った）/ 'already_sent'（前に送れていた）/ 'skipped'（宛先なし）。"""

    status: str
    mail_log_id: int | None = None
    gmail_message_id: str = ""
    message_id: str = ""
    redirected_to: str = ""
    reason: str = ""

    @property
    def sent(self) -> bool:
        return self.status in ("sent", "already_sent")


# ---------------------------------------------------------------------------
# MIME の組み立て
# ---------------------------------------------------------------------------

def new_message_id(from_addr: str) -> str:
    """送る前に決める Message-ID（<...@差出人のドメイン>）。"""
    domain = (from_addr.rsplit("@", 1)[-1] if "@" in from_addr else "") or "localhost"
    return make_msgid(domain=domain)


def apply_redirect(draft: MailDraft, redirect_to: str) -> MailDraft:
    """staging の転送の形に直す。redirect_to が空ならそのまま。"""
    if not redirect_to:
        return draft
    header = "\n".join([
        "━━━━━━━━━━━━━━━━━━━━━━",
        "【テスト転送】このメールは本来の宛先には送信されていません（ステージング環境）。",
        "本来の To : " + (", ".join(draft.to) or "（なし）"),
        "本来の Cc : " + (", ".join(draft.cc) or "（なし）"),
        "━━━━━━━━━━━━━━━━━━━━━━",
        "",
    ])
    return MailDraft(to=[redirect_to], cc=[], subject="【テスト転送】" + draft.subject, body=header + draft.body,
                     from_name=draft.from_name, attachments=list(draft.attachments))


def build_mime(draft: MailDraft, from_addr: str, message_id: str = "") -> EmailMessage:
    """1 通の MIME（プレーンテキスト・UTF-8）。日本語の件名と差出人名は RFC 2047、添付名は RFC 2231。"""
    msg = EmailMessage(policy=MIME_POLICY)
    if message_id:
        msg["Message-ID"] = message_id
        msg[MAIL_ID_HEADER] = message_id
    msg["From"] = Address(display_name=draft.from_name, addr_spec=from_addr)
    msg["To"] = ", ".join(draft.to)
    if draft.cc:
        msg["Cc"] = ", ".join(draft.cc)
    msg["Subject"] = draft.subject
    msg.set_content(draft.body, charset="utf-8", cte="base64")
    for name, data, mime_type in draft.attachments:
        maintype, _, subtype = (mime_type or "application/octet-stream").partition("/")
        msg.add_attachment(data, maintype=maintype, subtype=subtype or "octet-stream", filename=name)
        # 古いメールソフト向けに Content-Type にも name=（日本語は RFC 2047 の encoded-word）を付ける。
        # set_param だと policy が name*=（RFC 2231）に書き直すので、組み立てた値をそのまま入れる（998 字までは折り返さない）。
        part = msg.get_payload()[-1]
        content_type = part.get_content_type()
        del part["Content-Type"]
        part.set_raw("Content-Type", f'{content_type}; name="{_rfc2047_param(name)}"')
    return msg


def _rfc2047_param(name: str) -> str:
    """ASCII だけ（" と \\ を除く）ならそのまま。それ以外は =?utf-8?b?...?=（1 つの encoded-word）。"""
    if name.isascii() and '"' not in name and "\\" not in name and "\r" not in name and "\n" not in name:
        return name
    return "=?utf-8?b?" + base64.b64encode(name.encode("utf-8")).decode("ascii") + "?="


def to_gmail_raw(msg: EmailMessage) -> str:
    return base64.urlsafe_b64encode(msg.as_bytes()).decode("ascii")


# ---------------------------------------------------------------------------
# 送信の道（テストでは偽物を渡す）
# ---------------------------------------------------------------------------

class MailTransport(Protocol):
    def send(self, msg: EmailMessage) -> str:
        """送って Gmail のメッセージ ID を返す。失敗は例外。"""

    def find_sent(self, message_id: str) -> str:
        """送る前に決めた Message-ID の送信済みメールを探し、Gmail のメッセージ ID を返す（無ければ ''）。
        確かめられないときは例外（送り直さない）。"""


class GmailApiTransport:
    """Gmail API（users.messages.send）。credentials_provider は委任の Credentials を返す関数。"""

    def __init__(self, credentials_provider: Callable[[], Any], timeout: float = 30.0,
                 session_factory: Callable[[Any], Any] | None = None):
        self._credentials_provider = credentials_provider
        self._timeout = timeout
        self._session_factory = session_factory

    def _session(self):
        creds = self._credentials_provider()
        if self._session_factory is not None:
            return self._session_factory(creds)
        from google.auth.transport.requests import AuthorizedSession

        return AuthorizedSession(creds)

    def send(self, msg: EmailMessage) -> str:
        resp = self._session().post(GMAIL_SEND_URL, json={"raw": to_gmail_raw(msg)}, timeout=self._timeout)
        if resp.status_code >= 400:
            raise RuntimeError(f"Gmail API の送信に失敗しました: HTTP {resp.status_code} {resp.text[:300]}")
        return str(resp.json().get("id", ""))

    def find_sent(self, message_id: str) -> str:
        """送信済み（SENT）の新しい方から FIND_SENT_LIMIT 件のヘッダーを見て探す（gmail.metadata の権限）。"""
        target = (message_id or "").strip()
        if not target:
            return ""
        session = self._session()
        resp = session.get(GMAIL_MESSAGES_URL, params={"labelIds": "SENT", "maxResults": FIND_SENT_LIMIT},
                           timeout=self._timeout)
        if resp.status_code >= 400:
            raise RuntimeError(f"Gmail API で送信済みを確かめられませんでした: HTTP {resp.status_code} {resp.text[:300]}")
        for item in resp.json().get("messages", []) or []:
            gid = str(item.get("id", ""))
            r = session.get(f"{GMAIL_MESSAGES_URL}/{gid}", timeout=self._timeout,
                            params={"format": "metadata", "metadataHeaders": ["Message-ID", MAIL_ID_HEADER]})
            if r.status_code >= 400:
                raise RuntimeError(f"Gmail API で送信済みを確かめられませんでした: HTTP {r.status_code} {r.text[:300]}")
            headers = (r.json().get("payload") or {}).get("headers") or []
            if any(str(h.get("value", "")).strip() == target for h in headers
                   if str(h.get("name", "")).lower() in ("message-id", MAIL_ID_HEADER.lower())):
                return gid
        return ""


_transport_factory: Callable[[Session, Any], MailTransport] | None = None


def set_transport_factory(factory: Callable[[Session, Any], MailTransport] | None) -> None:
    """送信の道を差し替える（テスト用）。None で既定（Gmail API）に戻す。"""
    global _transport_factory
    _transport_factory = factory


def default_transport(db: Session, app_settings: Any) -> MailTransport:
    if _transport_factory is not None:
        return _transport_factory(db, app_settings)
    from app.google_delegate import get_delegate_credentials

    creds = get_delegate_credentials(db, app_settings)
    return GmailApiTransport(lambda: creds)


# ---------------------------------------------------------------------------
# 送信口
# ---------------------------------------------------------------------------

def _flush(db: Session, commit: Callable[[], None] | None) -> None:
    db.flush()
    if commit is not None:
        commit()


def send_mail(db: Session, draft: MailDraft | None, *, kind: str, slot: str = "", job_id: int | None = None,
              transport: MailTransport | None = None, app_settings: Any = None, now: datetime | None = None,
              commit: Callable[[], None] | None = None) -> MailResult:
    """1 通送る（mail_log に記録）。失敗は例外（記録に last_error を残してから上げる）。"""
    from app.config import get_settings

    s = app_settings or get_settings()
    to = [t.strip() for t in (draft.to if draft is not None else []) if t and t.strip()]
    if draft is None or not to:
        return MailResult(status="skipped", reason="no_recipient")
    cc = [c.strip() for c in draft.cc if c and c.strip()]
    # 宛先のドメインの歯止め。staging の転送で差し替える前の宛先で見る
    for addr in to + cc:
        if not s.mail_address_allowed(addr):
            raise MailConfigError(f"許可していない宛先です: {addr}")
    at = now or now_utc()
    to_text = ", ".join(to)

    row: MailLog | None = None
    if job_id is not None or slot:
        stmt = select(MailLog).where(MailLog.kind == kind, MailLog.to_addrs == to_text)
        stmt = stmt.where(MailLog.job_id == job_id) if job_id is not None else stmt.where(MailLog.slot == slot)
        rows = list(db.scalars(stmt.order_by(MailLog.id)))
        done = next((r for r in rows if r.sent), None)
        if done is not None:
            return MailResult(status="already_sent", mail_log_id=done.id, gmail_message_id=done.gmail_message_id,
                              message_id=done.message_id_header, redirected_to=done.redirected_to)
        row = rows[-1] if rows else None
    if row is None:
        row = MailLog(job_id=job_id, kind=kind, slot=slot or "", to_addrs=to_text, cc_addrs=", ".join(cc),
                      subject=draft.subject, body_text=draft.body,
                      attachment_names=", ".join(a[0] for a in draft.attachments), redirected_to="", sent=False,
                      gmail_message_id="", message_id_header="", attempts=0, last_error="",
                      created_at=at, updated_at=at)
        db.add(row)

    redirect_to = safety.forced_mail_redirect(s)
    if s.is_staging and not redirect_to:
        raise MailConfigError("staging では MAIL_REDIRECT_TO が必須です（本来の宛先へ送らないため）。")
    transport = transport or default_transport(db, s)

    if row.message_id_header and row.attempts > 0:
        # 前に送ろうとした（時間切れなど）。届いていれば送り直さない。確かめられなければ例外で次の回へ。
        found = transport.find_sent(row.message_id_header)
        if found:
            row.sent, row.sent_at, row.gmail_message_id, row.last_error = True, at, found, ""
            row.redirected_to, row.updated_at = redirect_to, at
            _flush(db, commit)
            return MailResult(status="already_sent", mail_log_id=row.id, gmail_message_id=found,
                              message_id=row.message_id_header, redirected_to=redirect_to)

    # 送る前に Message-ID と回数を記録する（ここで失敗したら送らない）
    row.message_id_header = row.message_id_header or new_message_id(s.delegate_email)
    row.attempts = (row.attempts or 0) + 1
    row.updated_at = at
    _flush(db, commit)

    actual = apply_redirect(MailDraft(to=to, subject=draft.subject, body=draft.body,
                                      attachments=list(draft.attachments), cc=cc, from_name=draft.from_name),
                            redirect_to)
    if redirect_to:
        log.info("send_mail: redirected to %s (original to=%s, cc=%s)", redirect_to, to, cc)
    try:
        gmail_id = transport.send(build_mime(actual, s.delegate_email, message_id=row.message_id_header))
    except Exception as error:
        row.last_error, row.updated_at = f"{type(error).__name__}: {error}"[:1000], now_utc()
        try:
            _flush(db, commit)
        except Exception:  # noqa: BLE001 - 記録できなくても、次の回は Message-ID で確かめる
            log.exception("mail_log %s: could not record the error", row.id)
        raise
    row.sent, row.sent_at, row.gmail_message_id, row.last_error = True, now_utc(), gmail_id, ""
    row.redirected_to, row.updated_at = redirect_to, now_utc()
    _flush(db, commit)
    return MailResult(status="sent", mail_log_id=row.id, gmail_message_id=gmail_id,
                      message_id=row.message_id_header, redirected_to=redirect_to)


__all__ = [
    "MAIL_ID_HEADER",
    "GmailApiTransport",
    "MailConfigError",
    "MailDraft",
    "MailResult",
    "MailTransport",
    "apply_redirect",
    "build_mime",
    "new_message_id",
    "send_mail",
    "set_transport_factory",
    "to_gmail_raw",
]

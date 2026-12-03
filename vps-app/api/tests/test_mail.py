"""メールの送信口（services/mail.py）: staging の転送・許可ドメイン・枠ごとの二重送信の防止・送り直し・MIME。"""
import pytest

from app.models import MailLog
from app.services import mail
from app.services.mail import MailConfigError, MailDraft, send_mail

from conftest import make_settings, prod_settings


def draft(**kw):
    values = dict(to=["nishihara@lineworks.co.jp"], subject="お弁当予約（2026-12-03）", body="本文",
                  attachments=[("お弁当_2026-12-03.xlsx", b"x", "application/octet-stream")])
    values.update(kw)
    return MailDraft(**values)


def test_staging_redirects_and_records(db, fake_transport):
    result = send_mail(db, draft(cc=["soumu@lineworks-local.info"]), kind="dailyReportJob", slot="2026-12-03")
    assert result.status == "sent" and result.sent and result.redirected_to == "redirect@lineworks-local.info"
    msg = fake_transport.sent[0]
    assert msg["To"] == "redirect@lineworks-local.info" and msg["Cc"] is None
    assert "【テスト転送】" in str(msg["Subject"])
    assert msg[mail.MAIL_ID_HEADER] == msg["Message-ID"]
    names = [p.get_filename() for p in msg.iter_attachments()]
    assert names == ["お弁当_2026-12-03.xlsx"]
    row = db.query(MailLog).one()
    assert row.sent and row.kind == "dailyReportJob" and row.slot == "2026-12-03"
    assert row.to_addrs == "nishihara@lineworks.co.jp" and row.cc_addrs == "soumu@lineworks-local.info"


def test_production_sends_to_real_recipients(db, fake_transport):
    send_mail(db, draft(cc=["soumu@lineworks-local.info"]), kind="k", app_settings=prod_settings())
    msg = fake_transport.sent[0]
    assert msg["To"] == "nishihara@lineworks.co.jp" and msg["Cc"] == "soumu@lineworks-local.info"
    assert "【テスト転送】" not in str(msg["Subject"])


@pytest.mark.parametrize("kw", [{"to": ["x@gmail.com"]}, {"cc": ["y@example.com"]},
                                {"to": ["a@lineworks.co.jp.evil.com"]}])
def test_disallowed_domain_is_refused_before_sending(db, fake_transport, kw):
    with pytest.raises(MailConfigError):
        send_mail(db, draft(**kw), kind="k", app_settings=prod_settings())
    assert fake_transport.sent == [] and db.query(MailLog).count() == 0


def test_no_recipient_is_skipped(db, fake_transport):
    assert send_mail(db, draft(to=[" ", ""]), kind="k").status == "skipped"
    assert send_mail(db, None, kind="k").status == "skipped"
    assert fake_transport.sent == []


def test_same_slot_is_sent_once(db, fake_transport):
    assert send_mail(db, draft(), kind="dailyReportJob", slot="2026-12-03").status == "sent"
    again = send_mail(db, draft(), kind="dailyReportJob", slot="2026-12-03")
    assert again.status == "already_sent" and again.sent
    assert send_mail(db, draft(), kind="dailyReportJob", slot="2026-12-04").status == "sent"
    assert send_mail(db, draft(to=["other@lineworks.co.jp"]), kind="dailyReportJob", slot="2026-12-03").status == "sent"
    assert len(fake_transport.sent) == 3


def test_without_slot_every_call_sends(db, fake_transport):
    send_mail(db, draft(), kind="k")
    send_mail(db, draft(), kind="k")
    assert len(fake_transport.sent) == 2


def test_failure_is_recorded_and_retry_checks_sent_box(db, fake_transport):
    fake_transport.fail = TimeoutError("timeout")
    with pytest.raises(TimeoutError):
        send_mail(db, draft(), kind="k", slot="s")
    row = db.query(MailLog).one()
    assert not row.sent and row.attempts == 1 and "timeout" in row.last_error and row.message_id_header
    # 実は届いていた → 送り直さない
    fake_transport.fail = None
    fake_transport.found = "gmail-found"
    result = send_mail(db, draft(), kind="k", slot="s")
    assert result.status == "already_sent" and result.gmail_message_id == "gmail-found"
    assert fake_transport.sent == [] and fake_transport.find_calls == [row.message_id_header]


def test_retry_resends_with_same_message_id_when_not_found(db, fake_transport):
    fake_transport.fail = TimeoutError("timeout")
    with pytest.raises(TimeoutError):
        send_mail(db, draft(), kind="k", slot="s")
    first_id = db.query(MailLog).one().message_id_header
    fake_transport.fail = None
    assert send_mail(db, draft(), kind="k", slot="s").status == "sent"
    assert fake_transport.sent[0]["Message-ID"] == first_id
    assert db.query(MailLog).one().attempts == 2


def test_commit_is_called_before_and_after_sending(db, fake_transport):
    calls = []
    send_mail(db, draft(), kind="k", commit=lambda: calls.append(len(fake_transport.sent)))
    assert calls == [0, 1]


def test_staging_without_redirect_cannot_be_configured():
    with pytest.raises(Exception):
        make_settings(mail_redirect_to="")

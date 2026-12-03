"""画面の入口 GET /（実装仕様 2-1・計画書 4-2）: ログインの振り分け・埋め込みのときの login_top・page の選び分け・init-data。"""
import json
import re
from urllib.parse import parse_qs, urlparse

import pytest

from app import pages

from conftest import PORTAL, freeze_jst

ME = "tanaka@lineworks-local.info"


def init_data(html: str) -> dict:
    m = re.search(r'<script type="application/json" id="init-data">(.*?)</script>', html, flags=re.S)
    assert m, "init-data がありません"
    return json.loads(m.group(1))


@pytest.mark.parametrize("path", ["/", "/?page=admin", "/?page=admin&embed=1"])
def test_not_logged_in_redirects_to_login_with_next(client, path):
    resp = client.get(path)
    assert resp.status_code == 302
    loc = urlparse(resp.headers["location"])
    assert loc.path == "/auth/login"
    assert parse_qs(loc.query)["next"] == [path]
    assert resp.headers["cache-control"] == "no-store"


def test_not_logged_in_inside_iframe_shows_login_top(client):
    resp = client.get("/?page=admin&embed=1", headers={"Sec-Fetch-Dest": "iframe"})
    assert resp.status_code == 200
    html = resp.text
    assert 'target="_top"' in html and "ログイン" in html
    href = re.search(r'href="([^"]+)" target="_top"', html).group(1).replace("&amp;", "&")
    loc = urlparse(href)
    assert loc.path == "/auth/login" and parse_qs(loc.query)["next"] == ["/?page=admin&embed=1"]
    assert "<script>" not in html


def test_login_next_never_leaves_the_site(client):
    resp = client.get("/", headers={"Sec-Fetch-Dest": "document"})
    assert parse_qs(urlparse(resp.headers["location"]).query)["next"] == ["/"]


def test_index_for_logged_in_user(client, login_as, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-03 07:59:59")
    login_as(ME)
    resp = client.get("/")
    assert resp.status_code == 200 and resp.headers["cache-control"] == "no-store"
    html = resp.text
    assert "<title>お弁当予約</title>" in html
    assert f'href="{PORTAL}"' in html
    assert init_data(html) == {"INIT_TODAY": "2026-12-03", "INIT_CURRENT_USER_EMAIL": ME}


def test_index_also_inside_iframe_when_logged_in(client, login_as):
    login_as(ME)
    assert client.get("/", headers={"Sec-Fetch-Dest": "iframe"}).status_code == 200


def test_admin_page_for_admin(client, login_as, make_admin, monkeypatch):
    freeze_jst(monkeypatch, "2026-12-04 15:00:00")
    make_admin("Soumu@lineworks-local.info", active="ON")
    login_as("soumu@lineworks-local.info")
    html = client.get("/?page=admin").text
    assert "<title>お弁当予約 総務設定</title>" in html
    assert "ログイン中: soumu@lineworks-local.info" in html
    assert 'href="https://bento.lineworks-local.net/"' in html  # 予約画面へ戻る（埋め込みでないとき）
    assert init_data(html) == {"INIT_TODAY": "2026-12-04", "INIT_CURRENT_USER_EMAIL": "soumu@lineworks-local.info"}
    embedded = client.get("/?page=admin&embed=1").text
    assert "予約画面へ戻る" not in embedded  # 重ね窓の中では予約画面の側に出す（GAS と同じ）


def test_denied_page_for_non_admin(client, login_as):
    login_as(ME)
    resp = client.get("/?page=admin")
    assert resp.status_code == 200
    html = resp.text
    assert "<title>お弁当予約 総務設定</title>" in html
    assert ME in html and "予約画面へ戻る" in html
    assert 'id="init-data"' not in html
    assert "予約画面へ戻る" not in client.get("/?page=admin&embed=1").text


def test_owner_is_admin_by_bootstrap_admins(client, login_as):
    login_as("owner@lineworks-local.info")
    assert 'id="init-data"' in client.get("/?page=admin").text


def test_other_page_values_show_index(client, login_as):
    login_as(ME)
    for path in ("/?page=ADMIN", "/?page=foo", "/?page=", "/?embed=1"):
        assert "<title>お弁当予約</title>" in client.get(path).text, path
    # GAS の e.parameter と同じく、同じ名前が複数あれば最初の値
    assert "<title>お弁当予約</title>" in client.get("/?page=x&page=admin").text


def test_json_for_script_cannot_close_the_script_tag():
    text = pages.json_for_script({"a": "</script><script>alert(1)</script>&"})
    assert "<" not in text and ">" not in text and "&" not in text
    assert json.loads(text) == {"a": "</script><script>alert(1)</script>&"}


def test_email_is_escaped_in_html(client, db, settings):
    from conftest import login

    login(client, db, "a<b>@lineworks-local.info", settings)
    html = client.get("/?page=admin").text
    assert "a<b>@" not in html and "a&lt;b&gt;@" in html

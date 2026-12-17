"""画面（api/app/templates の *.j2 と web/static）の確認。ファイルを読むだけ（標準ライブラリと pytest だけで動く）。

nginx・compose などの設定の確認（CSP）は test_web_config.py（担当 F）にある。
"""
from __future__ import annotations

import re
from pathlib import Path
from urllib.parse import urlparse

import pytest

VPS_DIR = Path(__file__).resolve().parents[2]
REPO_DIR = VPS_DIR.parent
STATIC = VPS_DIR / "web" / "static"
DEV = VPS_DIR / "web" / "dev"
TEMPLATES = VPS_DIR / "api" / "app" / "templates"
GAS_SRC = REPO_DIR / "src"

pytestmark = pytest.mark.skipif(not (STATIC / "ui.js").exists(), reason="リポジトリの外（イメージの中）では確かめない")

STATIC_FILES = ["style.css", "admin.css", "ui.js", "admin.js", "icons.js", "gasbridge.js"]
TEMPLATE_FILES = ["index.html.j2", "admin.html.j2", "denied.html.j2", "login_top.html.j2"]

# 画面から呼ぶ RPC（仕様書 2-2 の閉じたリスト・12 個）。
READ_FNS = {"api_bootstrap", "api_getReservationsInRange", "api_admin_bootstrap", "api_admin_getReservation"}
WRITE_FNS = {
    "api_applyPatch", "api_admin_uploadFlyer", "api_admin_savePeriod", "api_admin_setPeriodActive",
    "api_admin_deletePeriod", "api_admin_saveToku", "api_admin_deleteToku", "api_admin_fixReservation",
}
ADMIN_WRITE_FNS = WRITE_FNS - {"api_applyPatch"}
ALLOWED_HOSTS = {"fonts.googleapis.com", "fonts.gstatic.com", "drive.google.com"}


def read(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def gas_body(name: str, tag: str) -> str:
    """GAS 版の *.html から <tag> ... </tag> の中身を取り出す（行末は LF にそろえる）。"""
    s = read(GAS_SRC / name).replace("\r\n", "\n")
    lines = s.rstrip("\n").split("\n")
    assert lines[0].strip() == f"<{tag}>" and lines[-1].strip() == f"</{tag}>"
    return "\n".join(lines[1:-1]) + "\n"


@pytest.fixture(scope="module")
def templates() -> dict[str, str]:
    return {n: read(TEMPLATES / n) for n in TEMPLATE_FILES}


@pytest.fixture(scope="module")
def statics() -> dict[str, str]:
    return {n: read(STATIC / n) for n in STATIC_FILES}


def test_all_files_exist():
    for n in STATIC_FILES:
        assert (STATIC / n).is_file(), n
    for n in TEMPLATE_FILES:
        assert (TEMPLATES / n).is_file(), n
    assert (DEV / "mock-server.js").is_file()


def test_templates_link_only_existing_static_files(templates):
    for name, html in templates.items():
        for ref in re.findall(r"""(?:src|href)="(/static/[^"]+)\"""", html):
            assert (STATIC / ref[len("/static/"):]).is_file(), (name, ref)


def test_no_inline_script(templates):
    for name, html in templates.items():
        for attrs, body in re.findall(r"<script\b([^>]*)>(.*?)</script>", html, flags=re.S | re.I):
            if 'type="application/json"' in attrs:
                assert attrs.strip() == 'type="application/json" id="init-data"', name
                assert body == "{{ init_json|safe }}", name
                continue
            assert body.strip() == "", (name, attrs)  # 中身のある script は無い
            assert re.fullmatch(r' src="/static/[\w.]+\.js"', attrs), (name, attrs)
        assert "<?" not in html, name  # GAS のテンプレートの書き方が残っていない


def test_no_inline_event_handlers(templates, statics):
    for name, html in templates.items():
        assert not re.search(r"\son[a-z]+\s*=", html, flags=re.I), name
        assert "javascript:" not in html, name
    for name in ("ui.js", "admin.js", "gasbridge.js", "icons.js"):
        js = statics[name]
        # JS が組み立てる HTML の文字列にも onclick などを書かない
        assert not re.search(r"""\son[a-z]+\s*=\s*\\?["']""", js, flags=re.I), name
        assert "javascript:" not in js, name
        assert not re.search(r"\beval\(|new Function\(", js), name
        assert not re.search(r"setTimeout\(\s*['\"]", js), name


def test_index_and_admin_have_init_data(templates):
    for name in ("index.html.j2", "admin.html.j2"):
        html = templates[name]
        assert html.count('<script type="application/json" id="init-data">{{ init_json|safe }}</script>') == 1, name
        # init-data は、それを読む ui.js・admin.js より前
        assert html.index('id="init-data"') < html.index('<script src="/static/gasbridge.js">'), name
    idx = templates["index.html.j2"]
    order = [idx.index(f'<script src="/static/{n}"></script>') for n in ("icons.js", "gasbridge.js", "ui.js")]
    assert order == sorted(order)
    adm = templates["admin.html.j2"]
    order = [adm.index(f'<script src="/static/{n}"></script>') for n in ("icons.js", "gasbridge.js", "admin.js")]
    assert order == sorted(order)


def test_ui_reads_init_data(statics):
    js = statics["ui.js"]
    assert "JSON.parse(document.getElementById('init-data').textContent" in js
    assert "var INIT_TODAY = INIT_DATA.INIT_TODAY;" in js
    assert "var INIT_CURRENT_USER_EMAIL = INIT_DATA.INIT_CURRENT_USER_EMAIL;" in js


def test_template_variables_match_gas(templates):
    used = set()
    for html in templates.values():
        used |= set(re.findall(r"\{\{\s*\(?(\w+)", html))
        used |= set(re.findall(r"\{%\s*if not (\w+)", html))
    assert used <= {"appTitle", "portalUrl", "todayStr", "currentUserEmail", "appUrl", "embedded", "init_json", "loginUrl"}, used
    # 値は HTML として書き出す（|e）。そのまま出すのは init_json だけ
    for name, html in templates.items():
        for expr in re.findall(r"\{\{(.*?)\}\}", html):
            assert expr.strip().endswith("|e") or expr.strip() == "init_json|safe", (name, expr)


def test_one_viewport_and_titles(templates):
    for name, html in templates.items():
        head = html.split("</head>", 1)[0]
        assert head.count('name="viewport"') == 1, name
        assert '<meta name="viewport" content="width=device-width, initial-scale=1.0">' in head, name
        assert head.count("<title>") == 1, name
    assert "<title>{{ appTitle|e }}</title>" in templates["index.html.j2"]
    assert "<title>{{ appTitle|e }} 総務設定</title>" in templates["admin.html.j2"]
    assert "<title>{{ appTitle|e }} 総務設定</title>" in templates["denied.html.j2"]


def test_external_resources(templates, statics):
    for name, html in templates.items():
        loaded = re.findall(r"<(?:script|link|img|iframe|source)\b[^>]*?\s(?:src|href)=\"([^\"]+)\"", html, flags=re.I)
        hosts = {urlparse(u).hostname for u in loaded if urlparse(u).scheme}
        assert not hosts, (name, hosts)
    # CSS が外から読むのは Google Fonts だけ（@import はそのまま）
    imports = re.findall(r"@import url\('([^']+)'\)", statics["style.css"])
    assert imports and all(urlparse(u).hostname == "fonts.googleapis.com" for u in imports)
    for name in ("style.css", "admin.css"):
        for u in re.findall(r"url\(([^)]*)\)", statics[name]):
            u = u.strip("'\"")
            assert not u.startswith("http") or urlparse(u).hostname in ALLOWED_HOSTS, (name, u)
    # JS から外へ通信しない（connect-src 'self'）。iframe の Drive のプレビューは frame-src で許す
    for name in ("ui.js", "admin.js", "gasbridge.js"):
        js = statics[name]
        assert not re.search(r"fetch\(\s*['\"]https?:", js), name
        assert not re.search(r"google\.script\.run\s*\.", js) and "withSuccessHandler" not in js, name
        for u in re.findall(r"""['"](https?://[^'"/]+)""", js):
            assert urlparse(u).hostname in ALLOWED_HOSTS, (name, u)


def test_rpc_names_are_the_closed_list(statics):
    ui, admin, bridge = statics["ui.js"], statics["admin.js"], statics["gasbridge.js"]
    called = set(re.findall(r"GasPromise\.call\(\s*'(\w+)'", ui)) | set(re.findall(r"\bcall\(\s*'(\w+)'", admin))
    # saveWithImpact(fn, …) で呼ぶ関数（admin.js の中では文字列として出てくる）
    called |= set(re.findall(r"saveWithImpact\(\s*'(\w+)'", admin))
    assert called <= READ_FNS | WRITE_FNS, called - (READ_FNS | WRITE_FNS)
    # 画面から呼ばない api_getReservationsInRange を除いた 11 個を、どこかで呼んでいる
    assert called >= (READ_FNS | WRITE_FNS) - {"api_getReservationsInRange"}, (READ_FNS | WRITE_FNS) - called
    idem = set(re.findall(r"'(\w+)'", re.search(r"var IDEMPOTENT_FNS = \[(.*?)\];", bridge, flags=re.S).group(1)))
    assert idem == ADMIN_WRITE_FNS
    mock = read(DEV / "mock-server.js")
    for fn in READ_FNS | WRITE_FNS:
        assert re.search(rf"^  {fn}: ", mock, flags=re.M), fn


def test_rpc_wrapper_contract(statics):
    bridge = statics["gasbridge.js"]
    assert "fetch('/api/rpc/' + encodeURIComponent(name), {" in bridge
    assert "method: 'POST'" in bridge
    assert "headers = { 'Content-Type': 'application/json' }" in bridge
    assert "body = JSON.stringify(args || [])" in bridge
    assert "credentials: 'same-origin'" in bridge
    assert "headers['X-Idempotency-Key'] = opKeys[opSig];" in bridge
    # 冪等キーを捨てるのは 200・400 のときだけ
    assert "if (opSig && (res.status === 200 || res.status === 400)) { delete opKeys[opSig]; }" in bridge
    # 200 の {ok:true,result} だけ resolve。ほかはサーバーの文言を .message に持つ Error
    assert "if (res.status === 200 && data && data.ok) { return data.result; }" in bridge
    assert "throw new Error((data && data.error)" in bridge
    # 401 はログインへ（枠の中なら window.top、だめなら target=_top のボタン）
    assert "res.status === 401" in bridge
    assert "'/auth/login?next=' + encodeURIComponent(loc.pathname + loc.search)" in bridge
    assert "top.location.href = url;" in bridge and "a.target = '_top';" in bridge
    assert "window.gasRpc = gasRpc;" in bridge


def test_callers_only_swap_the_transport(statics):
    ui, admin = statics["ui.js"], statics["admin.js"]
    assert "return window.gasRpc(fnName, args);" in ui
    assert "return window.gasRpc(fn, args);" in admin
    # api_applyPatch は冪等キー無しで、今と同じ 1 引数（変更の配列）で送る
    assert "GasPromise.call('api_applyPatch', changes)" in ui
    # 保存の流れの定数はそのまま
    assert "var AUTO_SAVE_DELAY = 3000;" in ui and "var PERIODIC_SAVE_INTERVAL = 30000;" in ui
    assert "var STORAGE_PREFIX = 'bento_draft_v1_';" in ui


def _without(text: str, start: str, end: str) -> str:
    i = text.index(start)
    j = text.index(end, i) + len(end)
    return text[:i] + text[j:]


def test_static_copies_match_gas_except_the_swapped_code(statics):
    """GAS 版から変えたのは、呼び出しの包み・init-data の読み込みだけ（見た目と使い勝手を変えない）。"""
    assert statics["style.css"] == gas_body("style.html", "style")
    assert statics["icons.js"] == gas_body("icons.html", "script")
    gas_admin_html = read(GAS_SRC / "admin.html").replace("\r\n", "\n")
    admin_css = re.search(r"<style>\n(.*?)</style>", gas_admin_html, flags=re.S).group(1)
    assert statics["admin.css"] == admin_css

    gas_ui = gas_body("ui.js.html", "script")
    ui = statics["ui.js"]
    ui_rest = _without(_without(ui, "  // サーバーが組み立てたページの値", "INIT_DATA.INIT_CURRENT_USER_EMAIL;\n\n"),
                       "  // ===== GasPromise:", "  };\n")
    gas_ui_rest = _without(gas_ui, "  // ===== GasPromise:", "  };\n")
    assert ui_rest == gas_ui_rest

    gas_admin = gas_body("admin.js.html", "script")
    admin = statics["admin.js"]
    admin_rest = _without(admin, "  // ===== サーバー呼び出しの Promise 化", "  }\n")
    gas_admin_rest = _without(gas_admin, "  // ===== google.script.run の Promise 化", "  }\n")
    assert admin_rest == gas_admin_rest


def test_gas_frame_workarounds_removed_and_links_kept(templates):
    idx, adm, den = templates["index.html.j2"], templates["admin.html.j2"], templates["denied.html.j2"]
    # ポータルへのリンクは今と同じ（target="_top"）
    assert '<a href="{{ portalUrl|e }}" target="_top" class="portal-btn">社内ポータルへ移動</a>' in idx
    # 総務設定・権限なしの「予約画面へ戻る」は、埋め込みでないときだけ、同じタブの普通のリンク
    back = '{% if not embedded %}<a class="portal-btn" href="{{ appUrl|e }}">予約画面へ戻る</a>{% endif %}'
    assert back in adm and back in den
    for html in templates.values():
        assert "window.top.close" not in html and "backToApp" not in html
        assert 'target="_blank" rel="noopener" onclick' not in html
    # 予約画面の上に重ねる総務設定の枠はそのまま
    assert '<iframe id="adminFrame" title="総務設定"></iframe>' in idx
    assert '<button type="button" class="admin-ov-back" id="adminBack">予約画面へ戻る</button>' in idx


def test_templates_keep_gas_markup(templates):
    """テンプレートは GAS 版の HTML から、テンプレートの書き方・CSS・JS の読み込みだけを変えたもの。"""
    def norm_gas(name: str) -> list[str]:
        s = read(GAS_SRC / name).replace("\r\n", "\n")
        s = re.sub(r"<style>\n.*?</style>\n", "", s, flags=re.S)
        s = re.sub(r"<script>\n.*?</script>\n", "", s, flags=re.S)
        return [ln for ln in s.split("\n") if "<?" not in ln]

    def norm_j2(html: str) -> list[str]:
        html = re.sub(r"<script\b[^>]*>.*?</script>\n", "", html, flags=re.S)
        return [ln for ln in html.split("\n") if "{{" not in ln and "{%" not in ln and "<link " not in ln]

    for gas, j2 in (("index.html", "index.html.j2"), ("admin.html", "admin.html.j2"), ("denied.html", "denied.html.j2")):
        assert norm_j2(templates[j2]) == norm_gas(gas), j2


def test_login_top_page(templates):
    html = templates["login_top.html.j2"]
    assert '<a class="portal-btn" href="{{ loginUrl|e }}" target="_top">ログイン</a>' in html
    assert '<link rel="stylesheet" href="/static/style.css">' in html
    assert "<script" not in html


def test_mock_server_has_dev_endpoints():
    mock = read(DEV / "mock-server.js")
    for s in ("'/__calls'", "'/__fail'", "'/__reset'", "'/__logout'", "send(res, 401,", "'login_top.html.j2'",
              "'Content-Security-Policy': CSP", "x-idempotency-key"):
        assert s in mock, s


def test_header_brand_matches_other_apps():
    """見出しは会議室予約・車両予約と同じ「ロゴ ＋ LINE WORKS ｜ アプリ名」（2026-12-17 今泉オーナーの依頼）。"""
    brand = (STATIC / "brand.css").read_text(encoding="utf-8")
    assert 'background: #FFF url("/static/img/lineworks-logo.jpg") center / contain no-repeat;' in brand
    assert 'font: 900 20px/1.2 "Arial Black", Arial, sans-serif;' in brand
    assert 'font: 700 21px/1.3 "Yu Mincho", "Hiragino Mincho ProN", serif;' in brand
    assert "border-left: 1px solid #F1D398;" in brand and "--logo-size: 44px;" in brand
    assert (STATIC / "img" / "lineworks-logo.jpg").stat().st_size > 0
    for name in ("index.html.j2", "denied.html.j2", "login_top.html.j2"):
        page = (TEMPLATES / name).read_text(encoding="utf-8")
        assert '<link rel="stylesheet" href="/static/brand.css">' in page, name
        assert '<div class="brand"><span class="logo">LINE WORKS</span><span class="subtitle">{{ appTitle|e }}</span></div>' in page, name
        assert "🍱</span>{{ appTitle" not in page, name

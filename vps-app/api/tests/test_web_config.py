"""配備の設定の確認（nginx・compose・Dockerfile・バックアップ・Tunnel・手順書。ファイルを読むだけ。リポジトリの中で動かすときだけ）。

画面（templates・static）の確認は test_web_static.py（担当 U）。
"""
from __future__ import annotations

import re
from pathlib import Path

import pytest

VPS_DIR = Path(__file__).resolve().parents[2]
WEB = VPS_DIR / "web"

pytestmark = pytest.mark.skipif(not (WEB / "nginx.conf").exists(), reason="リポジトリの外（イメージの中）では確かめない")


def read(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def rendered_nginx(frame_ancestors: str = "'self'") -> str:
    """公式 nginx イメージの envsubst と同じく、${FRAME_ANCESTORS} だけを置き換えた設定。"""
    return read(WEB / "nginx.conf").replace("${FRAME_ANCESTORS}", frame_ancestors)


def csp(conf: str) -> dict[str, str]:
    value = re.search(r'Content-Security-Policy "([^"]+)"', conf).group(1)
    return {d.split()[0]: " ".join(d.split()[1:]) for d in (x.strip() for x in value.split(";")) if d}


def test_csp_matches_spec():
    policy = csp(rendered_nginx())
    assert policy["default-src"] == "'self'"
    assert policy["script-src"] == "'self'"  # インラインの script・onclick は禁止
    assert policy["style-src"] == "'self' 'unsafe-inline' https://fonts.googleapis.com"
    assert policy["font-src"] == "https://fonts.gstatic.com"
    assert policy["img-src"] == "'self' data: blob:"
    assert policy["frame-src"] == "'self' https://drive.google.com blob:"
    assert policy["connect-src"] == "'self'"
    assert policy["frame-ancestors"] == "'self'"
    assert policy["object-src"] == "'none'"


def test_frame_ancestors_comes_from_env_and_no_x_frame_options():
    conf = read(WEB / "nginx.conf")
    assert "frame-ancestors ${FRAME_ANCESTORS}" in conf
    # 置き換える変数は FRAME_ANCESTORS だけ（nginx の $変数 を envsubst に消させない）
    assert set(re.findall(r"\$\{([A-Z_]+)\}", conf)) == {"FRAME_ANCESTORS"}
    assert "X-Frame-Options" not in re.sub(r"#.*", "", conf)
    portal = csp(rendered_nginx("'self' https://portal.lineworks-local.net"))
    assert portal["frame-ancestors"] == "'self' https://portal.lineworks-local.net"


def test_nginx_headers_only_at_server_level_and_routes():
    conf = re.sub(r"#[^\n]*", "", rendered_nginx())
    for block in re.findall(r"location [^{]+\{([^}]*)\}", conf):
        assert "add_header" not in block  # location の add_header は server の分を消す
    assert "limit_req_zone $bento_client_ip zone=bento_api:10m rate=10r/s;" in conf
    assert "$http_cf_connecting_ip" in conf
    assert "$proxy_add_x_forwarded_for" not in conf
    locations = dict(re.findall(r"^\s*location ([^{\n]+?)\s*\{([^}]*)\}", conf, flags=re.M))
    assert set(locations) == {"/static/", "= /api/rpc/api_admin_uploadFlyer", "/api/internal/", "/api/agent/", "/api/", "/auth/", "= /healthz", "/"}
    for loc in ("= /api/rpc/api_admin_uploadFlyer", "/api/", "/auth/", "= /healthz", "/"):
        assert "proxy_pass http://bento_api;" in locations[loc], loc
        assert "proxy_set_header X-Forwarded-For $bento_client_ip;" in locations[loc], loc
    assert "proxy_pass" not in locations["/api/internal/"] and "return 404;" in locations["/api/internal/"]
    assert "proxy_pass" not in locations["/api/agent/"] and "return 404;" in locations["/api/agent/"]
    assert "proxy_pass" not in locations["/static/"] and "try_files $uri =404;" in locations["/static/"]
    # 本文の大きさ: 既定 2m、チラシの経路だけ 16m
    assert re.search(r"^    client_max_body_size 2m;", conf, flags=re.M)
    assert "client_max_body_size 16m;" in locations["= /api/rpc/api_admin_uploadFlyer"]
    assert conf.count("client_max_body_size 16m;") == 1


def test_nginx_rate_limits_auth_and_upload():
    conf = re.sub(r"#[^\n]*", "", rendered_nginx())
    assert "limit_req_zone $bento_client_ip zone=bento_auth:10m rate=2r/s;" in conf
    assert "limit_req_zone $bento_client_ip zone=bento_upload:10m rate=2r/s;" in conf
    assert "limit_req_status 429;" in conf
    locations = dict(re.findall(r"^\s*location ([^{\n]+?)\s*\{([^}]*)\}", conf, flags=re.M))
    assert "limit_req zone=bento_auth burst=10 nodelay;" in locations["/auth/"]
    assert "limit_req zone=bento_upload burst=3 nodelay;" in locations["= /api/rpc/api_admin_uploadFlyer"]
    assert "limit_req zone=bento_api burst=30 nodelay;" in locations["/api/"]


def test_compose_names_network_and_no_host_ports():
    compose = read(VPS_DIR / "docker-compose.yml")
    assert re.search(r"^name: bento$", compose, flags=re.M)
    names = re.findall(r"container_name: (\S+)", compose)
    assert names and all(n.startswith("bento-") for n in names)
    assert "name: bento-pgdata" in compose and "name: bento-net" in compose
    assert "subnet: ${BENTO_NET_SUBNET:-10.96.0.0/24}" in compose
    assert "ipv4_address: ${BENTO_WEB_IP:-10.96.0.10}" in compose
    assert "FORWARDED_ALLOW_IPS: ${BENTO_WEB_IP:-10.96.0.10}" in compose
    assert not re.search(r"^\s+ports:", compose, flags=re.M)  # ホストにポートを出さない
    image = re.search(r"cloudflare/cloudflared:(\S+)", compose).group(1)
    assert re.fullmatch(r"\d{4}\.\d+\.\d+", image)
    assert 'command: ["python", "-m", "app.worker"]' in compose
    # nginx.conf は雛形として置き、FRAME_ANCESTORS だけを差し込む
    assert "./web/nginx.conf:/etc/nginx/templates/default.conf.template:ro" in compose
    assert "./web/static:/usr/share/nginx/html/static:ro" in compose
    assert "NGINX_ENVSUBST_FILTER: ^FRAME_ANCESTORS$$" in compose
    web = compose.split("\n  web:\n", 1)[1].split("\n  cloudflared:\n", 1)[0]
    assert "FRAME_ANCESTORS: ${FRAME_ANCESTORS}" in web


def test_compose_passes_every_setting_key():
    """config.Settings の値はすべて compose から api・worker に渡す（渡し忘れると起動しない・効かない）。"""
    from app.config import Settings

    compose = read(VPS_DIR / "docker-compose.yml")
    env_example = read(VPS_DIR / ".env.example")
    for field in Settings.model_fields:
        key = field.upper()
        assert f"  {key}: " in compose, key
        if key != "DATABASE_URL":
            assert re.search(rf"^{key}=", env_example, flags=re.M), key


def test_env_example_values():
    env = dict(line.split("=", 1) for line in read(VPS_DIR / ".env.example").splitlines()
               if line and not line.startswith("#"))
    assert env["PUBLIC_ORIGIN"] == "https://bento.lineworks-local.net"
    assert env["POSTGRES_USER"] == env["POSTGRES_DB"] == "bento"
    assert env["FRAME_ANCESTORS"] == "\"'self'\""  # 二重引用符で囲む（compose が単引用符を外さないように）
    assert env["MAIL_ALLOWED_DOMAINS"] == "lineworks.co.jp,lineworks-local.info"
    assert env["SESSION_MAX_AGE_DAYS"] == "90" and env["SESSION_IDLE_HOURS"] == "2160"
    assert env["BENTO_NET_SUBNET"] == "10.96.0.0/24" and env["BENTO_WEB_IP"] == "10.96.0.10"
    from app.config import MASTER_SOURCE_SPREADSHEET_ID_FIXED, PROD_SPREADSHEET_ID_FIXED

    assert env["PROD_SPREADSHEET_ID"] == PROD_SPREADSHEET_ID_FIXED
    assert env["MASTER_SOURCE_SPREADSHEET_ID"] == MASTER_SOURCE_SPREADSHEET_ID_FIXED


def test_dockerfile_pins_base_and_runtime_stage_without_chromium():
    dockerfile = read(VPS_DIR / "api" / "Dockerfile")
    assert "FROM python:3.12-slim-bookworm AS base" in dockerfile
    code = re.sub(r"#.*", "", dockerfile)
    assert "playwright" not in code and "chromium" not in code.lower() and "fonts-" not in code
    assert "--forwarded-allow-ips='*'" not in dockerfile
    stages = re.split(r"^FROM ", dockerfile, flags=re.M)
    assert stages[-1].startswith("base AS runtime")
    base = next(s for s in stages if s.startswith("python:"))
    assert "tests" not in re.sub(r"#.*", "", base) and "requirements-dev" not in base
    reqs = re.sub(r"#.*", "", read(VPS_DIR / "api" / "requirements.txt"))
    assert "playwright" not in reqs and "PyICU" not in reqs


def test_backup_runner_uses_umask_077_and_bento_prefix():
    script = read(VPS_DIR / "backup" / "backup_entrypoint.sh")
    runner = script.split('cat > "$RUNNER" <<EOF', 1)[1].split("\nEOF", 1)[0]
    assert "\numask 077\n" in runner
    assert "/backups/bento_" in runner and "'bento_*.dump'" in runner


def test_tunnel_script_targets_bento_and_stops_on_existing_tunnel():
    script = read(VPS_DIR / "cloudflare" / "setup_tunnel.py")
    assert 'ZONE = "lineworks-local.net"' in script
    assert 'HOSTNAME = "bento.lineworks-local.net"' in script
    assert 'TUNNEL_NAME = "bento-vps"' in script
    assert 'SERVICE_URL = "http://web:80"' in script
    assert "if tunnels:\n        sys.exit(" in script  # 同じ名前の Tunnel があれば止まる
    assert "if recs:\n        sys.exit(" in script  # 同じホスト名の DNS があれば止まる


def test_runbook_uses_git_archive_and_bento_values():
    runbook = read(VPS_DIR / "docs" / "RUNBOOK.md")
    assert "git archive" in runbook and "/opt/bento" in runbook
    assert "git pull" not in runbook and "/opt/bento/vps-app" not in runbook
    assert "bento.lineworks-local.net" in runbook and "bento-vps" in runbook


def test_runbook_revoke_sessions_sql_works_like_revoke_sessions(db, settings):
    """手順書の「退職・異動の人のログインを消す」の SQL が、その人のログインだけを全部消す（大文字・空白も同じ扱い）。"""
    from datetime import timedelta

    from sqlalchemy import text

    from app.models import UserSession
    from app.timeutil import now_utc

    runbook = read(VPS_DIR / "docs" / "RUNBOOK.md")
    section = runbook.split("## 退職・異動の人のログインを消す", 1)[1].split("\n## ", 1)[0]
    sql = re.search(r'-c \\"(DELETE FROM sessions [^"\\]+)\\""', section).group(1)
    assert "docker compose exec -T db psql -U bento -d bento" in section
    now = now_utc()
    for i, email in enumerate(["taro.yamada@lineworks-local.info", "taro.yamada@lineworks-local.info", "x@lineworks-local.info"]):
        db.add(UserSession(token_hash=f"h{i}", email=email, created_at=now, expires_at=now + timedelta(days=90)))
    db.commit()
    db.execute(text(sql.replace("taro.yamada@", " Taro.Yamada@")))
    db.commit()
    assert [s.email for s in db.query(UserSession).all()] == ["x@lineworks-local.info"]


def test_gitattributes_keeps_lf_for_vps_files():
    attrs = read(VPS_DIR / ".gitattributes")
    for pattern in ("*.sh text eol=lf", "*.conf text eol=lf", "*.py text eol=lf", "Dockerfile text eol=lf"):
        assert pattern in attrs


def test_no_other_app_names_left():
    """仕様書 1 章の grep と同じ（ほかのアプリの名前・ID・サブネットを写し残さない）。"""
    # 語をそのまま書くと、このファイル自体が 1 章の grep に当たるので、2 つに分けて組み立てる
    words = ["pa" + "rts", "Pa" + "rts", "PA" + "RTS", "kou" + "ban", "1QpP" + "gRSH", "kyu" + "ka", r"lea" + r"ve\.",
             r"10\.9" + "2\\.", r"10\.9" + "4\\.", "工" + "番", "部" + "品", "休" + "暇"]
    pattern = re.compile("|".join(words))
    skip = {".venv", "node_modules", "__pycache__", ".pytest_cache"}
    hits = []
    for path in VPS_DIR.rglob("*"):
        if not path.is_file() or skip & set(path.relative_to(VPS_DIR).as_posix().split("/")):
            continue
        try:
            text = path.read_text(encoding="utf-8")
        except (UnicodeDecodeError, OSError):
            continue
        for n, line in enumerate(text.splitlines(), 1):
            if pattern.search(line):
                hits.append(f"{path.relative_to(VPS_DIR)}:{n}: {line.strip()[:80]}")
    assert hits == []


def test_internal_api_is_not_served_through_nginx_and_api_joins_office_dash():
    conf = re.sub(r"#[^\n]*", "", rendered_nginx())
    assert re.search(r"location /api/internal/ \{\s*return 404;\s*\}", conf)
    assert re.search(r"location /api/agent/ \{\s*return 404;\s*\}", conf)
    assert "AGENT_API_TOKEN: ${AGENT_API_TOKEN:-}" in read(VPS_DIR / "docker-compose.yml")
    assert conf.index("location /api/internal/") < conf.index("location /api/ {")
    compose = read(VPS_DIR / "docker-compose.yml")
    assert "DASHBOARD_READ_TOKEN: ${DASHBOARD_READ_TOKEN:-}" in compose
    api_block = compose.split("\n  api:\n", 1)[1].split("\n  worker:\n", 1)[0]
    assert "office-dash: {}" in api_block
    rest = compose.split("\n  worker:\n", 1)[1].split("\nvolumes:\n", 1)[0]
    assert "office-dash" not in rest  # api のほかはつながない
    assert re.search(r"office-dash:\n    external: true", compose)

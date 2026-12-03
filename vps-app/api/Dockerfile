# api と worker で共用するイメージ。
# bookworm に固定（土台のイメージは Debian の版名まで固定する。罠 1）。
# PDF を作らないので Chromium（Playwright）とフォントは入れない。
# 漢字の並べ替え（localeCompare）はサーバーに無い（画面の JS だけ）ので PyICU も入れない。
#
# ステージ:
# - runtime（既定。最後のステージ）: 本番のイメージ。tests と pytest は入れない。
# - test: base に pytest と tests を足したもの。VPS の結合テストで使う
#   （docker compose build で作るのは runtime だけ。test は `docker build --target test` で別に作る）。
FROM python:3.12-slim-bookworm AS base

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    TZ=Asia/Tokyo

RUN apt-get update \
 && apt-get install -y --no-install-recommends curl tzdata \
 && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt ./
RUN pip install -r requirements.txt

COPY alembic.ini ./
COPY alembic ./alembic
COPY app ./app

RUN useradd --create-home --uid 10001 app \
 && chown -R app:app /app

EXPOSE 8000
HEALTHCHECK --interval=15s --timeout=5s --retries=5 CMD curl -fs http://localhost:8000/healthz || exit 1

# 既定は api（DB の構成を最新にしてから起動）。worker は compose で command を差し替える。
# X-Forwarded-* を信じるのは FORWARDED_ALLOW_IPS（compose で web コンテナの固定 IP）からだけ。
CMD ["sh", "-c", "alembic upgrade head && exec uvicorn --factory app.main:create_app --host 0.0.0.0 --port 8000 --proxy-headers --forwarded-allow-ips=\"${FORWARDED_ALLOW_IPS:-127.0.0.1}\""]


# ---- テスト用（本番には使わない） ----
FROM base AS test
COPY requirements-dev.txt ./
RUN pip install -r requirements-dev.txt
COPY tests ./tests
COPY pytest.ini ./
RUN chown -R app:app /app
USER app
CMD ["python", "-m", "pytest", "-q"]


# ---- 本番（既定） ----
FROM base AS runtime
USER app

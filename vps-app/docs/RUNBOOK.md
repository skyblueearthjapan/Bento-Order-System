# お弁当予約 VPS 版 運用手順

デプロイ・戻し・秘密の置き場の手順です。値の正は `docs/vps-migration-plan.md` の 4-0 章（リポジトリの直下の docs）です。作業の前に必ず読み合わせます。

## 最初に確かめること（毎回）

- `ssh lineworks-vps-user "hostname"` が `srv1508169` を返すこと。違えばすぐ中止します。
- `srv1300618` には絶対に触れません（別会社の本番が同居しています）。
- 置き場は `/opt/bento`。リポジトリの `vps-app/` の**中身**をここに直置きします（git のフォルダではありません。`.env` も直下）。ほかの `/opt/*` とコンテナには触れません。
- docker は `sg docker -c '...'` で動かします（lineworks ユーザーは sudo 不可）。
- コンテナ・ボリューム・ネットワークは `bento-` で始まるものだけを扱います。サブネットは `10.96.0.0/24`、web は `10.96.0.10` です。

## 秘密の置き場

| もの | 置き場 | 備考 |
|---|---|---|
| `.env`（DB のパスワード、OAuth のクライアント secret、SESSION_SECRET、FERNET_KEY、TUNNEL_TOKEN） | VPS の `/opt/bento/.env`（`chmod 600`） | git に入れない。チャットに貼らない。見本は `.env.example`。確かめるときは `grep -E '^(APP_ENV\|APP_IMAGE_TAG)=' .env` のように秘密でない値だけを出す |
| 手元の控え | `C:\Users\imaizumi.LINEWORKS-NET\.secrets\bento\` | git の外 |
| 委任トークン（DELEGATE_EMAIL の Gmail・ドライブ・スプレッドシート） | DB の `google_credentials` 表（FERNET_KEY で暗号化） | FERNET_KEY を変えたら、オーナーが `/auth/google-delegate/start` から許可し直す |

`.env` の `FRAME_ANCESTORS` は `FRAME_ANCESTORS="'self'"` のように二重引用符で囲みます（囲まないと compose が単引用符を外し、api が起動しません）。

## 初回の準備（ディレクターが行う。実行前にオーナーへ値を見せて一声かける）

1. `/opt/bento` を作り、lineworks ユーザーに渡す（root の作業）。
2. 手元の `.env`（`.env.example` から作る）を送る: `ssh lineworks-vps-user 'umask 077; cat > /opt/bento/.env && chmod 600 /opt/bento/.env' < vps.env`
3. Cloudflare Tunnel `bento-vps` を作る: 手元で `python vps-app/cloudflare/setup_tunnel.py --dry-run` → 問題なければ `--out <秘密の置き場>/tunnel.env`。`bento.lineworks-local.net` → `http://web:80`。同じ名前の Tunnel・同じホスト名の DNS が既にあれば止まります。トークンを `.env` の `TUNNEL_TOKEN` へ。
4. Google Cloud の OAuth クライアント（`Bento Order System (VPS)`）に、リダイレクト URI を 2 つ登録する。
   - `https://bento.lineworks-local.net/auth/callback`
   - `https://bento.lineworks-local.net/auth/google-delegate/callback`
5. 下の「デプロイ」で起動する。
6. オーナーに、ログインしてから `https://bento.lineworks-local.net/auth/google-delegate/start` を開いて Gmail・ドライブ・スプレッドシートを許可してもらう（未ログインで開くと 1 回目はログインだけで終わるので、もう一度同じアドレスを開く）。

## デプロイ（git archive 方式）

手元のリポジトリで、**コミット済みの** `vps-app/` を送ります（未コミットの変更は送られません。手元で消したファイルは VPS に残るので、要らなくなったものは VPS でも消します）。

```sh
cd /d/projects/bento-yoyaku-app
git archive --format=tar HEAD vps-app | ssh lineworks-vps-user 'test "$(hostname)" = srv1508169 || exit 9; rm -rf /tmp/bento-sync && mkdir -p /tmp/bento-sync && tar -x -C /tmp/bento-sync && cp -a /tmp/bento-sync/vps-app/. /opt/bento/ && rm -rf /tmp/bento-sync && echo synced'
```

イメージにタグを付けて出し、タグは `.env` の `APP_IMAGE_TAG` に書きます（コマンド行だけで渡すと、後の `docker compose up -d` で古いタグに戻ります）。

```sh
TAG=$(git rev-parse --short HEAD)    # 手元で求める（VPS は git のフォルダではない）
ssh lineworks-vps-user 'grep -E "^APP_IMAGE_TAG=" /opt/bento/.env; sg docker -c "docker image ls bento-app"'   # 今のタグを控える
ssh lineworks-vps-user "test \"\$(hostname)\" = srv1508169 || exit 9; cd /opt/bento && sed -i 's/^APP_IMAGE_TAG=.*/APP_IMAGE_TAG=$TAG/' .env && sg docker -c 'docker compose build api' && sg docker -c 'docker compose up -d' && sg docker -c 'docker compose ps'"
```

- build と起動は時間がかかることがあります。`timeout 590 ssh ...` を裏で流します。
- api は起動のたびに `alembic upgrade head` を流してから立ち上がります。DB の構成の変更とアプリの版は一緒に出します。
- 設定の値が欠けている・危ない組み合わせのときは、api と worker は起動しません（ログに名前が出ます）。
- 画面の静的ファイル（`web/static/`）は nginx が配ります。差し替えは同期だけで効きます（`expires -1`）。
- 確かめ: `sg docker -c "docker compose exec -T web wget -qO- http://127.0.0.1/healthz"` が `{"ok":true,"env":"staging"}`。外から `curl -s https://bento.lineworks-local.net/healthz` が 200。
- 入口の確かめ（curl）: `/` 302（ログインへ）、ログインなしの RPC 401、`/auth/login` 302（`hd`・PKCE・state・nonce 付き）、CSP（`frame-ancestors` が `.env` の値）などのヘッダ、JSON でない本文 415、別サイトの Origin 403、知らない関数 404。
- 初めて出すとき・`BENTO_NET_SUBNET` を変えたときは `docker compose down` → `up -d` でネットワークを作り直します。

## worker と定期処理

| 名前 | いつ（日本時間） | 中身 |
|---|---|---|
| `syncAll` | 毎日 8:00〜8:59 | 外部マスタ → 作業員・カレンダー（元が空・読めないときは上書きしない） |
| `dailyReportJob` | 毎日 8:05〜8:29 | 当日の予約の集計メール（土日祝も送る） |
| `saturdayDeadlineMailJob` | 金曜 15:02〜15:59 | 土曜の締切メール |
| `updateAdminSheetsForToday` | 0・4・8・12・16・20 時の 10 分から 1 時間 | 月度の管理ファイルの更新 |
| `exportAll` | 毎晩 2 時台（`EXPORT_HOURLY_UNTIL` までは毎時 30 分） | DB → 今のスプレッドシートの今のタブ |
| `purge` | 毎日 3:30 | 24 時間より古い二重押し対策のキー、90 日より古い済みの仕事を消す |

- 予定の枠は `sync_runs`（`kind='schedule:<名前>'`）で判定します。同じ枠では 1 回だけです。worker を再起動しても同じ枠では動き直しません。枠の中で worker が起動すれば、その枠の分を動かします（メールは 8:30 までに起動すれば送る）。
- メールは `mail_log` に枠（日次メールはその日、金曜メールはその土曜）と宛先を記録し、同じ枠・同じ宛先で送れていれば送りません。
- **書き出しは、worker を起動した直後の枠では動かしません**（記録 `skipped: worker started in this slot` だけ残します）。切り替えで worker を起動した瞬間に本番シートへ書かないためです。確かめたいときは手で動かします:
  `sg docker -c "docker compose exec -T worker python -m app.worker run exportAll"`
- 結果: `sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT kind, started_at, ok, row_count, left(message, 80) FROM sync_runs ORDER BY id DESC LIMIT 10\""`

### 失敗した後処理（画面には出さない）

後回しの仕事は 5 分・30 分・2 時間後に送り直し、4 回で尽きると `failed` になります。

```sh
# 一覧
sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT id, kind, attempts, left(last_error, 100) FROM jobs WHERE state='failed' ORDER BY id\""
# やり直し（送れたメールは送り直さない。mail_log の sent=true は飛ばす）
sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"UPDATE jobs SET state='pending', attempts=0, run_after=now(), finished_at=NULL WHERE id=<id> AND state='failed'\""
# メールの記録
sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT id, kind, slot, sent, attempts, left(last_error, 80) FROM mail_log ORDER BY id DESC LIMIT 20\""
```

## 退職・異動の人のログインを消す

ログインの持ち時間は 90 日です（オーナーの決定 2026-12-03。短くしない）。Google のアカウントを止めても、ブラウザに残ったログインは 90 日まで使えます。退職・異動の連絡を受けたら、その人のログイン（`sessions` の行）を消します。`app.auth.revoke_sessions` と同じく、メールを小文字にして全部消します。

```sh
cd /opt/bento
# 消す（出力の DELETE の後の数が消したログインの数。0 でも問題ありません）
sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"DELETE FROM sessions WHERE email = lower(trim('taro.yamada@lineworks-local.info'))\""
# 確かめ（0 になる）
sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT count(*) FROM sessions WHERE email = lower(trim('taro.yamada@lineworks-local.info'))\""
```

- 消すと、その人の画面は次の操作でログインの画面へ移ります。Google のアカウントが使えなければ入れません。
- 総務設定を開ける人だった場合は、シートの `admin_users` タブの行も消すか有効フラグを外します（シートが正。5 分以内に DB へ入ります）。`.env` の `BOOTSTRAP_ADMINS` に入っていれば、そこからも外して `sg docker -c "docker compose up -d api worker"` で入れ直します。

## 結合テスト（PostgreSQL）

```sh
sg docker -c "docker compose exec -T db psql -U bento -c 'CREATE DATABASE bento_test'"   # 初回だけ
sg docker -c "docker build --target test -t bento-app:test /opt/bento/api"               # 本番のイメージには tests と pytest が入っていない
PW=$(sed -n "s/^POSTGRES_PASSWORD=//p" /opt/bento/.env)
sg docker -c "docker run --rm --network bento-net -v /opt/bento/tools:/tools:ro -e TEST_DATABASE_URL=postgresql+psycopg://bento:${PW}@db:5432/bento_test \
  bento-app:test sh -c 'cd /app && python -m pytest -q -p no:cacheprovider'"
```

`/opt/bento/tools` を `/tools` に読み取り専用で入れるのは、移行ツールのテストが使うためです。`pytest` を直接呼ぶと `app` が見つからずに止まります（`python -m pytest` で呼ぶ）。DB 名に `test` を含まない URL は、テストが拒みます（表を消すため）。nginx・compose の設定のテストは、イメージの中ではファイルが無いので飛ばされます（手元で回す）。結果の最後の行（passed/failed の数）まで読みます。

## 受け入れテスト（staging だけ）

`tools/qa/acceptance.py` は、api コンテナの中で DB にテスト用のセッションを 1 つ作り、`http://localhost:8000/api/rpc/...` を呼んで予約と総務設定の流れを通します。`APP_ENV=staging` でなければ何もせずに止まります（本番で動かさない）。

```sh
cd /opt/bento
test "$(hostname)" = srv1508169 || exit 9
# 作業員コードは、移行したデータ（workers）にいる人をディレクターが選んで渡す
sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT code, name, location FROM workers ORDER BY seq LIMIT 5\""
sg docker -c "docker compose exec -T api env PYTHONPATH=/app python - --worker-code <作業員コード>" < tools/qa/acceptance.py
```

- 通す流れ: `api_bootstrap` → `api_applyPatch`（明日以降の予約の無い平日に 弁当 → おかずのみ → 取消。締切の失敗が `permanent:true`）→ `api_admin_bootstrap` → 麺（丼）の期間を追加 → その日に予約 → 期間の削除で外れる予約の確認（`needConfirm`）→ 取消を選んで削除 → `api_admin_fixReservation`（理由なしで止まる）→ 入口（公開していない関数・別サイト・ログインなし）。
- テスト用のセッションのメールは `BOOTSTRAP_ADMINS` の先頭（`--email` で変えられる。総務設定を開ける人であること）。
- 最後に、作った予約・期間（名前【受け入れテスト】）・操作ログ・総務の履歴・二重押し対策のキー・セッションを消します。移したデータは読むだけです。
- 結果は表（`| # | 項目 | 結果 | 詳しく |`）と最後の `RESULT n/m OK` で出ます。NG が 1 つでもあれば終了コード 1。最後の行まで読みます。
- メールは送りません（予約の保存と総務設定はメールを出さない）。書き出しは worker の次の枠でステージング用のシートに載ります（片付けた後の状態）。
- GAS の移転モードの予行の間（`docs/cutover-runbook.md` の A 章）にも 1 回流します。

## ロールバック

### アプリの版を戻す

```sh
cd /opt/bento
sg docker -c "docker image ls bento-app"          # 前のタグを探す
sed -i 's/^APP_IMAGE_TAG=.*/APP_IMAGE_TAG=<前のタグ>/' .env
sg docker -c "docker compose up -d api worker"
```

DB の構成を変えた版を戻すときは、先に `alembic downgrade <前の revision>` が要ります。戻せない変更（列の削除など）は出す前にダンプを取ります。

### DB を戻す（バックアップから）

```sh
cd /opt/bento
ls -l backups/                                       # 0 バイトや極端に小さいものは使わない
sg docker -c "docker compose stop api worker"
sg docker -c "docker compose exec -T db pg_restore -U bento -d bento --clean --if-exists" < backups/bento_YYYYMMDD_HHMM.dump
sg docker -c "docker compose start api worker"
```

### GAS 版へ戻す

毎時の書き出し（`.env` の `EXPORT_HOURLY_UNTIL` に戻せる期間の終わりの日時を入れておく）で、今のスプレッドシートは最大 1 時間前の状態です。書き出しの結果は `sync_runs` 表に `kind='schedule:exportAll'` で残ります。VPS を止め、GAS 版の移転モードを外し、時刻のトリガー 4 つ（`syncAll`・`dailyReportJob`・`saturdayDeadlineMailJob`・`updateAdminSheetsForToday`）を戻します。詳しい手順は `docs/cutover-runbook.md`（リポジトリの直下の docs）の「戻す手順」にあります。

## バックアップ

- `backup` コンテナが毎日 3:00 に `backups/bento_YYYYMMDD_HHMM.dump` を作り、14 日より古いものを消します。起動直後にも 1 回取ります。
- 1KB 未満のダンプは失敗として消し、ログに `[backup] FAILED` を出します。`sg docker -c "docker compose logs backup"` で確かめます。
- 切り替えの控えなど手で取ったダンプは `backups/` ではなく `cutover/` に置きます（`backups/` は 14 日で消えます）。

## 安全装置（`app/safety.py`）

- staging: メールはすべて `MAIL_REDIRECT_TO` へ寄せます（件名の頭に【テスト転送】）。宛先は環境を問わず `MAIL_ALLOWED_DOMAINS` のドメインだけです。
- 日次・金曜メールの差出人の表示名は `.env` の `MAIL_FROM_NAME` です（GAS は持ち主の表示名付きで送っていました。切り替えの前に GAS のメールの差出人の名前を見て同じ文字を入れます）。空ならアドレスだけになります。
- staging: スプレッドシートは `STAGING_SPREADSHEET_ID` と `STAGING_OUTPUT_FOLDER_ID` の中のファイルにだけ、Drive は `STAGING_OUTPUT_FOLDER_ID` の中にだけ書きます。
- production: スプレッドシートは `PROD_SPREADSHEET_ID` と `PROD_OUTPUT_FOLDER_ID` の中のファイルにだけ、Drive は `PROD_OUTPUT_FOLDER_ID` の中にだけ書きます。
- 外部マスタ（`MASTER_SOURCE_SPREADSHEET_ID`）にはどの環境からも書きません。本番データのシートと外部マスタの ID はコードの定数とも照合し、違えば起動しません。
- 起動時と書き込みの直前の両方で確かめます。
- `APP_ENV=production` への切り替えは、切り替えの日にオーナーの許可を得てからディレクターが行います。切り替えの TRUNCATE には `jobs, mail_log, idempotency_keys, sync_runs, sessions` を必ず入れます（staging の仕事を本物の宛先へ送らないため）。

## 確かめること

- VPS の外への写しの置き場、外からの死活監視
- この手順書を VPS で読むだけのリハーサルを 1 回行う

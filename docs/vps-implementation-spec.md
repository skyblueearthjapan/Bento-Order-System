# お弁当予約アプリ VPS 版 実装仕様（エージェント共通の取り決め）

作成: 2026-12-03。読む順: この文書 → `docs/vps-migration-plan.md`（3・4・9 章）→ 自分の担当の GAS コード（`src/`）。
**方針: 今の GAS 版の機能と使い勝手をまったく残す。変えるのは計画書 4-3「変えるもの」だけ。** 迷ったら GAS 版のコードの動きに合わせ、報告に書く。

参照実装（読むだけ。**書き換えない**）:
- 主: `D:\projects\kouban-buhin-shinsei\vps-app\`（工番購入部品申請。承認なし・xlsx・マスタ同期・定期処理。土台はここから写す）
- 従: `D:\projects\kyuka-todoke-app\repo\vps-app\`（休暇届。最新の直し: worker の `__main__` の罠 73、`sync_runs` で予定の枠を決める作り、書き出しの歯止め）
- 解説と罠: `C:\Users\imaizumi.LINEWORKS-NET\.claude\skills\gas-to-vps-migration\references\02-architecture.md`、`07-pitfalls.md`

---

## 1. 置き場所とフォルダ

- コードは本リポジトリの `vps-app/`。GAS 版（`src/`）は**変更しない**（切り替え用の `Cutover.gs` はディレクターが足す）。
- 担当エージェントは VPS・Cloudflare・Google に**触れない**（ssh・デプロイ・外部 API の呼び出しをしない）。手元のテストだけ。
- アプリ名 `bento`。コンテナ・ボリューム・ネットワークは `bento-` で始める。サブネット `10.96.0.0/24`、web は `10.96.0.10`。環境変数の接頭辞 `BENTO_`。クッキー `__Host-bento_session`。メールの独自ヘッダー `X-Bento-Mail-Id`。ダンプ名 `bento_*.dump`。
- 公開 URL `https://bento.lineworks-local.net`、Tunnel 名 `bento-vps`、VPS の置き場 `/opt/bento`（`vps-app/` の中身を直置き。git のフォルダではない）。

```
vps-app/
  docker-compose.yml  .env.example
  api/  Dockerfile  requirements*.txt  alembic/  tests/
    app/
      main.py config.py db.py models.py rpc.py auth.py google_delegate.py safety.py
      serialize.py timeutil.py constants.py pages.py
      domain/    register.py store.py calendar.py validation.py reservations.py admin.py
      services/  mail.py mailbody.py report.py drive.py sheets.py sheet_codec.py sync.py flyer.py
      jobs.py worker.py
      templates/index.html.j2 admin.html.j2 denied.html.j2 login_top.html.j2
  web/  nginx.conf  static/(style.css ui.js admin.js icons.js gasbridge.js …)  dev/mock-server.js
  backup/backup_entrypoint.sh
  cloudflare/setup_tunnel.py
  tools/migrate_from_sheets.py  tools/qa/acceptance.py
  docs/RUNBOOK.md
```

**完了条件（全担当）**: 次の grep が、意図して残したもの（8 章に理由を書く）を除いて 0 件。

```sh
grep -rnE "parts|Parts|PARTS|kouban|1QpPgRSH|kyuka|leave\.|10\.92\.|10\.94\.|工番|部品|休暇" vps-app/ --exclude-dir=.venv --exclude-dir=node_modules --exclude-dir=__pycache__
```

## 2. 画面とサーバーの取り決め

### 2-1. ページ

- `GET /`（`?page=admin`・`embed=1` を含む）は **api が Jinja2 で組み立てる**（nginx は `/` を api へ中継し、`/static/` だけ自分で出す）。
  - 未ログイン: 普通は `/auth/login?next=<今の URL>` へ 302。`Sec-Fetch-Dest: iframe` のときは `login_top.html.j2`（「ログイン」ボタン `target="_top"` で `/auth/login?next=…`）を 200 で返す（計画書 4-2）。
  - `page=admin`: 管理者なら admin、違えば denied（GAS の `doGet` と同じ）。`embed=1` で `embedded=true`。
  - それ以外: index。
- テンプレート変数は GAS と同じ名前（`appTitle`・`portalUrl`・`todayStr`・`currentUserEmail`・`appUrl`・`embedded`）。JS へ渡す値は `<script type="application/json" id="init-data">` に JSON で入れ、外部 JS が読む（インラインで実行する script は使わない）。`appUrl` は `PUBLIC_ORIGIN + '/'`、`adminUrl` は `PUBLIC_ORIGIN + '/?page=admin'`。`portalUrl` は `.env` の `PORTAL_URL`。
- 応答ヘッダー（nginx の server レベル）: CSP `default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline' https://fonts.googleapis.com; font-src https://fonts.gstatic.com; img-src 'self' data: blob:; frame-src 'self' https://drive.google.com; connect-src 'self'; frame-ancestors <FRAME_ANCESTORS>`。`FRAME_ANCESTORS` の既定は `'self'`（総務設定の重ね窓が同じ origin の iframe のため）。X-Frame-Options は付けない。
  - nginx に変数を入れるのが難しければ、CSP は api が付けてよい（静的ファイルは nginx 固定の CSP）。担当 F が決めて書く。

### 2-2. RPC

- `POST /api/rpc/{fn}`、本文は引数の JSON 配列。関数名・引数の並び・戻り値の形・エラー文は GAS と同じ。
- 応答: 200 `{"ok":true,"result":...}`／業務エラー 400 `{"ok":false,"error":"GAS と同じ文"}`／401 `{"ok":false,"error":...,"login":"/auth/login"}`／未登録 501／冪等キーが処理中 409。
- 画面側: `GasPromise.call` と admin の `call` の中身だけを fetch に替える。失敗は `Error(message)` で reject（今と同じく `err.message` を表示に使う）。401 なら `location.href = '/auth/login?next=' + 今の URL`（埋め込みの中なら `window.top`）。
- 公開する関数（閉じたリスト・12 個）:
  - 読むだけ: `api_bootstrap, api_getReservationsInRange, api_admin_bootstrap, api_admin_getReservation`
  - 書く: `api_applyPatch, api_admin_uploadFlyer, api_admin_savePeriod, api_admin_setPeriodActive, api_admin_deletePeriod, api_admin_saveToku, api_admin_deleteToku, api_admin_fixReservation`
- 冪等キー（`X-Idempotency-Key`）は `api_admin_*` の書き込みに付ける。`api_applyPatch` は同じ値の再送が無害なので付けなくてよい（画面の保存の流れを変えない）。
- `api_admin_uploadFlyer` は base64 で最大 10MB（本文は約 14MB）。nginx の `client_max_body_size` はこの経路だけ 16m、ほかは 2m。
- `currentUser.email` は Google ログインのメール（小文字）。`api_bootstrap` の戻り値は `Code.gs:56-111` と同じキー。

### 2-3. VPS で増えたエラー文の一覧

GAS の業務エラーの文（3-2 の決まり・`AdminApi.gs` の文）は 1 字も変えない。次の文は GAS に無く、VPS で足したもの（計画書 4-3「変えるもの」8〜）。

| 場面 | 文 | どこで |
|---|---|---|
| ログインが切れた（401） | 応答 `ログインの有効期限が切れました。もう一度ログインしてください。`、画面 `ログインの有効期限が切れました。ログイン画面へ移ります。`（埋め込みの中は `…「ログイン」を押して、ログインし直してください。`） | `auth.py`・`gasbridge.js` |
| 冪等キーの処理中（409） | `同じ操作を処理しています。少し待ってから画面を読み込み直してください。` | `rpc.py` |
| 冪等キーの使い回し（400） | `同じ操作キーが別の操作に使われています。画面を読み込み直してください。` | `rpc.py` |
| ほかのサイトから（403。RPC とログアウト） | `この画面からは操作できません。` | `rpc.py`・`auth.py` |
| 呼び出しの形・引数（400・415）、無い関数（404） | `呼び出しの形が正しくありません。`・`引数の数が正しくありません。`・`その操作はありません。` | `rpc.py` |
| サーバーの思わぬ失敗（500。ERR_INTERNAL） | `サーバーでエラーが起きました。時間をおいてもう一度お試しください。` | `rpc.py` |
| 本文が JSON でない応答（nginx の 429 など） | `サーバーでエラーが発生しました（<状態の番号>）` | `gasbridge.js` |
| 通信エラー | `通信できませんでした。ネットワークの状態を確かめて、もう一度お試しください。` | `gasbridge.js` |
| 予約の保存が 200 件を超える（400） | `一度に保存できるのは200件までです。` | `api_applyPatch` |
| 作業員マスタに無く、DB に予約も無いコードの新しい予約（1 件の失敗、permanent） | `作業員が見つかりません。`（`api_admin_fixReservation` と同じ文） | `api_applyPatch` |
| 1 件ずつの保存で業務エラー以外の例外（1 件の失敗、permanent でない。中身はログだけ） | `保存できませんでした。時間をおいてもう一度お試しください。` | `api_applyPatch` |

lock 待ちの時間切れは GAS と同じ秒数・同じ文（`store.report_lock` の `SET LOCAL lock_timeout`）: 予約の保存 15 秒 `他のユーザーが更新中です。数秒後に再試行してください。`（`Code.gs:122`）、総務の期間・特弁・修正 15 秒 `他の人が更新中です。数秒後にもう一度お試しください。`（`AdminApi.gs:167,219`）、初期の管理者の登録 5 秒 `他のユーザーがデータを更新中です。数秒後に再試行してください。`（`Code.gs:59`）、日次メールの集計 30 秒（`MailService.gs:456`。GAS の `waitLock` の文をログにだけ出す）。

メール: `mail_recipients` に同じ宛先が 2 行あっても 1 通（宛先ごとの送信済みの記録で 2 通目を送らない。GAS は 2 通）。

## 3. DB（PostgreSQL 16）

シートと 1 対 1 の表（DB は snake_case、JSON は今の camelCase）。

| 表 | 元のタブ | 備考 |
|---|---|---|
| `reservations` | reservations（9 列） | 主キー (worker_code, date)。取消は行の削除（GAS と同じ）。`seq`（行の順番。書き出しで使う。新しい行は末尾） |
| `workers` | workers_cache（6 列） | `seq` が主キー。code は一意にしない（同じコードが複数行。最初の行／最後の行の引き分けを GAS と同じに） |
| `calendar` | calendar_cache（4 列） | date が主キー |
| `menu_periods` | menu_periods（10 列） | id が主キー。`seq` |
| `tokuben` | tokuben（9 列） | id が主キー。`seq` |
| `admin_users` | admin_users（3 列） | `seq`。メールは保存時の値のまま（判定のときに小文字にする）。**シートが正**（5 分ごとに読み込み、書き出さない。5-2 の `settingsIntake`） |
| `admin_log` | admin_log（3 列） | `seq` |
| `operation_log` | operation_log（7 列） | `seq` |
| `notices` | notices（4 列） | `seq`（後の行が勝つ）。**シートが正**（5 分ごとに読み込み、書き出さない） |
| `mail_recipients` | mail_recipients（3 列） | `seq`。**シートが正**（5 分ごとに読み込み、書き出さない） |
| `app_config` | app_config（2 列） | 使われていないが書き出しのために持つ |
| `kv` | スクリプトのプロパティ | `flyer_folder_id`、`sat_snapshot_<日付>`（JSON 文字列） |
| 土台 | — | `sessions, google_credentials, idempotency_keys, jobs, mail_log, sync_runs` |

- 日付は `date`、日時は timestamptz（JSON・メール・書き出しは JST の `yyyy-MM-dd HH:mm:ss`）。有効フラグは**シートの文字のまま** text で持つ（`ON`・`on`・空など。判定は GAS と同じく trim＋大文字で比べる）。
- 文字の列は `NOT NULL DEFAULT ''`。alembic は `0001_initial_schema` 1 本。`test_migrations.py` を通す。

## 4. 環境と安全装置（最重要）

`.env` の業務用の ID（読むのは `config.py` の 1 か所だけ）:

| キー | 意味 |
|---|---|
| `PROD_SPREADSHEET_ID` | 本番データのシート。コードの定数 `1L5JhsWYcmGMs3-tTw1Y-TC_yn1CNybw4SKgg_HaB2ow` と違えば起動しない |
| `PROD_OUTPUT_FOLDER_ID` | 本番の出力フォルダ（月度ファイル・チラシ）。staging でも production でも必須 |
| `STAGING_SPREADSHEET_ID` / `STAGING_OUTPUT_FOLDER_ID` | staging では必須。本番と同じなら起動しない |
| `MASTER_SOURCE_SPREADSHEET_ID` | 外部マスタ（読むだけ）。定数 `1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ` と違えば起動しない |
| `PORTAL_URL` | ポータルへのリンク（今の `Config.gs:144` の値） |
| `FRAME_ANCESTORS` | 既定 `'self'` |
| `SESSION_MAX_AGE_DAYS` / `SESSION_IDLE_HOURS` | 90 日 / 2160 時間（ログインし直しを減らす） |
| `MAIL_REDIRECT_TO` | staging では必須。全メールをここへ |
| `MAIL_ALLOWED_DOMAINS` | `lineworks.co.jp,lineworks-local.info`（宛先の歯止め。送信口で照合） |
| `MAIL_FROM_NAME` | 日次・金曜メールの差出人の表示名（GAS の MailApp は持ち主の表示名付き）。空ならアドレスだけ |
| `EXPORT_HOURLY_UNTIL` | JST `yyyy-MM-dd HH:mm`。この時刻までは毎時書き出し |

`safety.py`（許可リスト型。起動時と**書き込みの直前**の両方）:
- `NEVER_WRITABLE_SPREADSHEET_IDS`: 外部マスタ。どの環境からも書かない。
- `assert_writable_spreadsheet(id)`: staging は `STAGING_SPREADSHEET_ID` と staging の出力フォルダの中に作ったファイル、production は本番データのシートと本番の出力フォルダの中のファイル（月度ファイル・一時ファイル）。月度ファイルは「出力フォルダの中にあること」を Drive の parents で確かめてから書く。
- `assert_writable_drive_folder(folder_id, ancestor_ids)`: staging は staging の出力フォルダの系統だけ、production は本番の出力フォルダの系統だけ。
- `export_spreadsheet_id()` / `output_root_folder_id()`: staging では `STAGING_*`、production では `PROD_*`。
- `forced_mail_redirect()`: staging は `MAIL_REDIRECT_TO`（件名に【テスト転送】、本来の宛先を本文の頭に）。production は `''`。

ログイン: Google OIDC（`lineworks-local.info` だけ）。管理者 = `admin_users` で有効な人 ∪ `BOOTSTRAP_ADMINS`。一覧が空でも全員を管理者にしない。委任のスコープ: `openid email gmail.send gmail.metadata drive spreadsheets`。

## 5. 業務ロジックの移植の決まり

- `Validation.gs`・`MenuService.gs`・`SheetService.gs`・`Code.gs`・`AdminApi.gs` の動きを 1 つずつ移す。**エラー文は 1 字も変えない。**
- 時刻はすべて Asia/Tokyo で明示する（`timeutil.now_jst()`）。比較は GAS と同じく JST の `yyyy-MM-dd` 文字列の辞書順。
- `api_applyPatch`: GAS の DocumentLock の代わりに、全体の advisory lock（`pg_advisory_xact_lock(<固定の数>)`）を 1 回の呼び出しの間だけ持つ。朝メールの集計も同じ lock の中で読む（集計の直前に入った保存を取りこぼさない）。1 件ずつの結果（`success, workerCode, date, row, error, permanent, current`）は GAS と同じ。1 件の失敗で他の件を巻き戻さない（savepoint）。
- 総務の「外れる予約」の確認は、savepoint で反映 → 数える → 確認が要れば rollback して `needConfirm` を返す。
- 予約の新しい行は `seq` を末尾に。名前が空なら更新時に名前を変えない。部署・スタッフ種類は保存のたびに workers から引き直す（GAS と同じ引き方）。
- operation_log・admin_log は GAS と同じ文で同じ場面に書く。
- 変えるもの: 計画書 4-3「変えるもの」だけ。

### 5-2. 定期処理（worker）

| 名前 | 時刻（JST） | 中身 |
|---|---|---|
| `syncAll` | 毎日 8:00 | 外部マスタを読み workers・calendar を全置換。元が空・読めないときは上書きしない |
| `settingsIntake` | 5 分ごと（0 分から） | 書き出し先のシートから notices・admin_users・mail_recipients を読み、見出しが決まりと同じ表だけ全置換（`services/settings_intake.py`）。タブが無い・読めない・見出しや値が違う表には触れない。admin_users は 0 行なら置き換えない（notices・mail_recipients は 0 行でも置き換える）。変化が無ければ書かない。予定表で `dailyReportJob` より前に置くので、8:05 は同じ回の中で読み込み → 日次メールの順に動く |
| `dailyReportJob` | 毎日 8:05（8:00 の `syncAll` が長引くなどで逃したら、その日の 24:00 までに 1 回） | 月度ファイルの作り直し → 日次メール。失敗したら GAS と同じくメールを出さない（管理者へ失敗の通知は送る）。送れなかった宛先が 1 つでもあれば `sync_runs` に失敗として残す（金曜メールも同じ） |
| `saturdayDeadlineMailJob` | 金曜 15:02 | 翌日が出勤土曜なら最終確定メール |
| `updateAdminSheetsForToday` | 0・4・8・12・16・20 時の 10 分 | 月度ファイルの作り直し（8:10 の回は 8:05 の後なので省いてよい） |
| `exportAll` | 毎日 2:00（`EXPORT_HOURLY_UNTIL` までは毎時 30 分） | DB → 今のシートの今のタブ（シートが正の 3 タブは書かない）。歯止め: 予約か workers が 0 行、またはシートより少ないときは書かずに止める |

- 予定の枠は `sync_runs` で決める（再起動しても同じ枠で 2 回動かない。起動直後の枠の書き出しは見送る）。メール 2 種は「その日（金曜メールはその土曜）の分を送った」記録を持ち、二重に送らない。
- `python -m app.worker` の起動は罠 73 を避ける形（休暇届と同じ）。起動ログに予定の一覧を出す。手で動かす口 `python -m app.worker run <名前>`。

## 6. テスト

- `vps-app/api/tests` に pytest。SQLite（メモリー）で動くこと。PostgreSQL の結合テストは VPS でディレクターが回す。
- 手元: `vps-app/api/.venv`（F が作る。`python -m venv .venv` → `.venv/Scripts/python -m pip install -r requirements.txt -r requirements-dev.txt`。playwright は使わない）。`cd vps-app/api && .venv/Scripts/python -m pytest -q`。**最後の行（passed/failed の数）まで読み、1 件でも落ちていたら報告に書く。**
- 必須: 設定と安全装置、RPC の契約、ログイン（埋め込みのときのページを含む）、委任、jobs、定期処理の枠と二重送信の防止、書き出しの歯止め、Drive の安全、メール 2 種（件名・本文を GAS の組み立てと 1 文字ずつ比べる。出勤土曜・麺丼のご注文分・受付予定・空の日を含む）、月度ファイルの配置（セルの値・色・固定）、予約の決まり（今日、今日+14、今日+15、7:59:59、8:00:00、金曜 14:59 と 15:00、祝日の翌日、休日の取消、出勤土曜の前の平日、30 日の打ち切り）、総務の外れる予約の確認、値の変換（sheet_codec）、移行ツール、alembic、配備の設定（CSP・インラインの script が無い）。

## 7. 作業の分担

| 担当 | 範囲（書いてよいファイル） | 先に要るもの |
|---|---|---|
| F（土台） | compose・Dockerfile・`.env.example`・nginx・backup・cloudflare・`config.py`・`safety.py`・`db.py`・`models.py`（全表）・`alembic/`・`rpc.py`・`auth.py`・`google_delegate.py`・`main.py`・`pages.py`（ページの組み立てとログインの振り分け。テンプレートの中身は U）・`timeutil.py`・`constants.py`・`serialize.py`・`domain/register.py`・`domain/store.py`・`jobs.py` と `worker.py` の仕組み・`services/mail.py`（送信口）・`services/drive.py`・`services/sheets.py` の API 部分・`tests/conftest.py` と土台のテスト・`docs/RUNBOOK.md` | なし |
| U（画面） | `api/app/templates/*.j2`・`web/static/*`・`web/dev/mock-server.js`、画面のテスト | F の RPC の形（この文書の 2 章を信じて先に進める） |
| W（業務） | `domain/calendar.py`・`validation.py`・`reservations.py`・`admin.py`、`tests/test_domain_*.py` | F |
| M（メール・帳票・チラシ） | `services/mailbody.py`・`report.py`・`flyer.py`、`jobs.py` の kind ごとの実行部分、worker の予定の中身、対応するテスト | F |
| D（データ） | `tools/migrate_from_sheets.py`・`services/sheet_codec.py`・`services/sheets.py` の書き出し・`services/sync.py`、対応するテスト | F |

担当をまたぐ関数（**名前と引数をここで固定する。呼ぶ側は相手の完成を待たず、この形を信じて書く**）:

| 関数 | 持ち主 | 呼ぶ側 |
|---|---|---|
| `timeutil.now_jst() -> datetime`、`timeutil.today_str() -> str` | F | 全員 |
| `domain.calendar.load_context(db) -> Ctx`（workers・calendar・menu_periods・tokuben を 1 回読む） | W | M |
| `domain.calendar.is_holiday(ctx, ymd) -> bool`、`prev_weekday_biz(ctx, ymd) -> str`、`early_deadline(ctx, ymd) -> datetime`、`is_work_saturday(ctx, ymd) -> bool`、`days_due_on(ctx, ymd) -> list[str]`、`public_periods(ctx, from_ymd)`、`public_tokus(ctx, from_ymd)` | W | M |
| `domain.reservations.list_in_range(db, from_ymd, to_ymd) -> list[dict]`（GAS の `getReservationsInRange` と同じ形） | W | M |
| `domain.reservations.workers_in_order(db) -> list[dict]`、`unique_workers_by_code(workers) -> list[dict]` | W | M |
| `domain.store.report_lock(db)`（予約の保存と同じ advisory lock を取る） | F | W・M |
| `services.report.update_admin_sheets_for_today(db) -> dict`（月度ファイルの ID を返す） | M | worker |
| `services.report.export_xlsx(db, spreadsheet_id) -> bytes` | M | M |
| `services.mailbody.build_daily_mail(...)`・`build_saturday_mail(...)` | M | M |
| `services.mail.send_mail(db, draft: MailDraft, *, kind, slot) -> MailResult` | F | M |
| `services.drive`（`create_spreadsheet_in(folder_id, name)`・`find_file_by_name(folder_id, name)`・`upload(folder_id, name, mime, bytes)`・`share_domain_reader(file_id, domain)`・`trash(file_id)`・`export(file_id, mime) -> bytes`） | F | M・D |
| `services.sheets`（`read_values(ssid, range, render)`・`batch_update(ssid, requests)`・`values_batch_update(ssid, data)`・`get_sheet_props(ssid)`） | F | M・D |
| `services.flyer.upload_flyer(db, f: dict, actor) -> dict`（`{fileId,fileName,shared}`） | M | W |
| `services.sync.sync_all(db) -> dict` | D | worker |
| `services.sheets.export_all(db) -> dict` | D | worker |
| `google_delegate.get_delegate_credentials(db)`・`get_access_token(db)` | F | M・D・tools |

`MailDraft` は F が `services/mail.py` に定義する（`to: list[str], subject: str, body: str, attachments: list[tuple[str, bytes, str]]`）。日次メールは宛先ごとに 1 通（GAS と同じ）。

担当はそれぞれ git worktree で作業し、**ほかの担当の範囲のファイルを書き換えない。** 必要なら形を決めて報告する。コミットは自分の worktree のブランチに行い、push はしない。コミットメッセージは日本語の要約行＋本文。

## 8. 意図して残す固有の文字列

（各担当が、残した理由と一緒にここへ追記する。）

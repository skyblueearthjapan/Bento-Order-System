# 本番切り替え手順書（お弁当予約 GAS → https://bento.lineworks-local.net）

作成: 2026-12-03（担当 C）。型は共通スキル `gas-to-vps-migration` の `references/06-cutover-and-rollback.md`。下敷きは工番購入部品申請と休暇届の `docs/cutover-runbook.md`。
値の正は `docs/vps-migration-plan.md` の 4-0 章です。**この順番で行い、各段の「確かめ」が通らなければ先へ進みません。**

切り替えの日時: 〇〇月〇〇日（〇）〇〇:〇〇〜（オーナーが決める。下の「時間帯」を守る）

## 値

| 項目 | 値 |
|---|---|
| VPS | `srv1508169`（`ssh lineworks-vps-user`）。毎回 `hostname` を確かめる。`srv1300618` には触れない |
| VPS の置き場 | `/opt/bento`（`vps-app/` の中身を直置き。git のフォルダではない。`.env` も直下、権限 600） |
| コンテナ | `bento-db`・`bento-api`・`bento-worker`・`bento-web`・`bento-cloudflared`・`bento-backup`（compose のサービス名は `db`・`api`・`worker`・`web`・`cloudflared`・`backup`） |
| DB | PostgreSQL 16、DB 名 `bento`、ユーザー `bento` |
| 新しい URL | `https://bento.lineworks-local.net/`（ステージングと同じホスト名。切り替えで `APP_ENV` を変える） |
| GAS scriptId | `1GfiXEhnA2sW7Exok8z5Pur-S--2Zl6lCdD02uhT98yFFgLY-rjD6sox0` |
| 本番の画面のデプロイ | `AKfycbxkGJPl9b-tdiMxftFO3zyvLsfGZxW_rSar-WMvpCTQ7KXEMok8RNhH1qjdUxdY8__UOA`（1 つだけ。ほかは @HEAD）。**切り替え前の版 @25＝戻す版** |
| 移転モード入りの版 | @〇〇（B-3 で作る） |
| GAS のコード | `src/Cutover.gs` と、入口 18 か所の 1 行（`doGet`・`api_*` 12 個・`getSourceSpreadsheet`・時刻の関数 4 つ）。ブランチ 〇〇（ディレクターが `main` に取り込んでいれば `main`） |
| GAS のトリガー（4 つ） | `syncAll`（毎日 8 時台）、`dailyReportJob`（毎日 8:00〜8:30）、`saturdayDeadlineMailJob`（金曜 15 時台）、`updateAdminSheetsForToday`（4 時間ごと） |
| 本番シート | `1L5JhsWYcmGMs3-tTw1Y-TC_yn1CNybw4SKgg_HaB2ow`（タブ: reservations・workers_cache・calendar_cache・menu_periods・tokuben・admin_users・admin_log・operation_log・notices・mail_recipients・app_config） |
| 本番の出力フォルダ | `1vA0ByiqXNiqufXx_fwSKdoEFB5yJox8B`（月度の管理ファイル・「お弁当チラシ」） |
| 読むだけの外部マスタ | `1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ`（**絶対に書かない**） |
| ステージング（安全装置の確かめに使う） | シート 〇〇、出力フォルダ 〇〇（VPS の `.env` の `STAGING_*` の値） |
| 業務の表（空にする） | `reservations, workers, calendar, menu_periods, tokuben, admin_users, admin_log, operation_log, notices, mail_recipients, app_config, kv` |
| 土台の表（空にする） | `jobs, mail_log, idempotency_keys, sync_runs, sessions` |
| 残す表 | `google_credentials`（委任）、`alembic_version` |
| 社内ポータル | VPS 版 `https://portal.lineworks-local.net`（お弁当より先に本番）。お弁当はタブの iframe。行き先はポータルのスプレッドシートのシート `EMBED_TABS` の url。**書き換えるのはポータル移行の担当「上田さん」**（こちらは触らない） |
| お弁当の `PORTAL_URL` | 今のまま（`Config.gs:144` と同じ値。変えない） |
| 本番の `FRAME_ANCESTORS` | `"'self' https://portal.lineworks-local.net"`（二重引用符で囲む） |
| 手元の秘密の置き場 | `C:\Users\imaizumi.LINEWORKS-NET\.secrets\bento\` |
| 切り替えの控えの置き場（VPS） | `/opt/bento/cutover/`（`backups/` は 14 日で消えるので使わない。罠 25） |
| 戻せる期間 | 切り替えから 5 営業日（その間は毎時、本番シートへ書き出す） |

### 時間帯

- 平日の日中（9:00〜14:30 を目安）。**朝 8:00〜8:30（締切と朝メール）、8 時台（マスタ同期）、金曜は避けます**（計画書 9-1 #4）。金曜を避けるので、出勤土曜の控え（`sat_snapshot_*`）は移しません（計画書 5 章）。
- GAS の画面の下書き（ブラウザの保存）は URL が変わると読めません。消えるのは「まだ送っていない変更」だけなので、利用の少ない時刻を選びます。
- 移転ページが利用者に出るのは、B-4 から B-16（ポータルの差し替え）までです。この間を短くします（目安 30 分）。

### コマンドの書き方

VPS のコマンドは、手元（Git Bash）から次の形で流します。毎回、先頭で `hostname` を確かめ、違えば何もしません。docker は `sg docker -c "…"` で動かします。

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST: $(hostname)"; exit 9; }
cd /opt/bento
# ここに手順のコマンド
EOF
```

- here-doc の中の `docker compose exec -T`・`run -T` で、入力を渡さない行には **`< /dev/null` を付けます**（罠 77）。
- DB へは次の関数で SQL を流します（上の形の中で定義してから使う）。

  ```sh
  psql_q() { sg docker -c "docker compose exec -T db psql -U bento -d bento -v ON_ERROR_STOP=1 -X -P footer=off"; }
  ```

- 道具（`tools/`）はイメージに入っていないので、`-e PYTHONPATH=/app -v /opt/bento/tools:/app/tools:ro` を付けて動かします（罠 5）。時間のかかるものは `timeout 590 ssh …` で包みます（罠 2）。
- **GAS の関数はオーナーに実行してもらいます**（エディタの関数の選択欄は JEV ハンズで読めない。罠 82）。運用関数は持ち主（`imaizumi@lineworks-local.info`）がエディタから実行したときだけ動きます（罠 48・81・92）。頼み方は下の「オーナーに頼む操作」。
- clasp は手元で `CLASP="npx -y @google/clasp@3.4.1"` として使います。最初に `$CLASP show-authorized-user` で `imaizumi@lineworks-local.info` を確かめます（切れていればオーナーに `! npx clasp login` を頼む。罠 28）。

### オーナーに頼む操作（GAS エディタで関数を実行）

毎回この手順で頼みます。関数名だけを変えます。

1. `https://script.google.com/u/1/home/projects/1GfiXEhnA2sW7Exok8z5Pur-S--2Zl6lCdD02uhT98yFFgLY-rjD6sox0/edit` を開く。
2. 右上のアカウントが `imaizumi@lineworks-local.info` であることを確かめる。
3. 左のファイル一覧で `Cutover.gs` を開く。
4. 上の関数の選択欄で、頼まれた関数（例 `showMigrationStatus`）を選ぶ。選択欄が開いたことを目で確かめる（開かないままキーを打つと、文字がコードに入る。罠 63）。
5. 「実行」を押す。権限の確認が出たら、自分のアカウントで許可する。
6. 下の「実行ログ」の文を、そのまま知らせる。
7. 上に「保存されていない変更」の印が出ていたら、保存せずに知らせる（ctrl+s を押さない）。

---

## A. 前もって済ませること（前日まで）

| # | 中身 | 確かめ |
|---|---|---|
| A-1 | ステージングの受け入れテスト（`vps-app/tools/qa/acceptance.py`。動かし方は `vps-app/docs/RUNBOOK.md`）が全項目 OK。手元の pytest と、VPS の PostgreSQL の結合テストが全件通る。レビューの指摘が片付いている。JEV ハンズでの画面の試験とメール・xlsx の実物の確認が済んでいる | `RESULT n/n OK`、pytest の最後の行に failed が無い |
| A-2 | 本番からの移行のリハーサルを 2 回以上（`--source sheets --dry-run`）。数字を控える | `verifyProblems: []`、件数（タブごと・予約の状態別）を控えた |
| A-3 | この手順書を VPS で**読むだけ**でなぞる（`ls`・`grep`・dry-run）。パス・コンテナ名・表の名前の違いを直す（罠 4） | 食い違い 0 |
| A-4 | 社内ポータルの VPS 版（`https://portal.lineworks-local.net`）が本番で動いていて、お弁当のタブが今は GAS の `/exec` を映していることを、上田さんに確かめる | 上田さんの返事 |
| A-5 | 切り替えの日時と新しい URL を、上田さんへ前もって知らせる（下のコマンド）。当日 B-16 で差し替えを頼むこと、戻すときは GAS の URL へ戻してもらうことも伝える | 上田さんの返事（当日の都合、今の `EMBED_TABS` のお弁当の url の値＝戻す値） |
| A-6 | GAS の今の状態を控える: `$CLASP list-deployments --json`（画面のデプロイが @25）、`clasp pull` を別フォルダに取って `main` の `src/` と差 0（罠 63）、マニフェストの `webapp`（`USER_DEPLOYING`・`DOMAIN`）と `userinfo.email` がある（罠 45・81）。`.github/workflows/` が無い（罠 62。2026-12-03 時点で無い） | 3 つとも期待どおり |
| A-7 | オーナーに当日の流れ（移転ページが出る時間、GAS エディタで 3 回関数を実行してもらうこと、画面の確認）を伝え、了承をもらう | 了承 |

A-5 の連絡（例。日時を入れて送る）:

```sh
python "D:\projects\pc-office\agent\office.py" tell 上田さん "お弁当予約の VPS への切り替えを 〇〇月〇〇日（〇）〇〇:〇〇 から行います。新しい URL は https://bento.lineworks-local.net/ です。当日、VPS の確認が済んだら（開始から 30 分ほど）こちらから声をかけますので、新しいポータルのシート EMBED_TABS のお弁当の url を https://bento.lineworks-local.net/ に差し替えてください。戻すことになったときは、今の GAS の url に戻していただきます。今の url の値を控えて教えてください。お弁当側の PORTAL_URL（ポータルへ戻るリンク）は変えません。"
```

---

## B. 当日

| # | 手順 | 確かめ | 戻す範囲 |
|---|---|---|---|
| B-0 | ホスト名と合図。時刻が「時間帯」の中であること | `srv1508169`、オーナーの了承 | — |
| B-1 | `.env` の `FRAME_ANCESTORS` にポータルを入れ、api と web を作り直す | CSP の `frame-ancestors` にポータル | 控えを戻して作り直す |
| B-2 | VPS の **api と worker を止め**、DB を控える（罠 75・76） | api・worker が exited、ダンプが 1KB 超 | `start api worker` |
| B-3 | GAS: push → 版 → 本番のデプロイに当てる（Apps Script API。罠 60・61） | versionNumber が新しい版、`/exec` が今までどおり、`showMigrationStatus` が「なし」と 4 つ | デプロイを @25 に |
| B-4 | オーナー: `enterMigrationModeForBento` | `/exec` が移転ページ | `exitMigrationMode` |
| B-5 | オーナー: `removeAllTriggersForMigration` | 4 つ消えて残り なし | `restoreTriggersAfterRollback` |
| B-6 | 1〜2 分待つ。実行中の GAS が無いこと | 「実行数」に実行中なし | — |
| B-7 | 本番シートの控え（コピー） | 11 タブの行数が元と同じ | — |
| B-8 | `.env` を production に | 値だけ grep、権限 600 | 控えを戻す |
| B-9 | 表を空にする（TRUNCATE） | 17 表が 0 件、委任 1 件 | ダンプから `pg_restore` |
| B-10 | 移行（dry-run → 本実行） | 終了コード 0、`verifyProblems: []` | B-9 から |
| B-11 | 照合 | 件数が控え・dry-run と一致 | B-9 から、か C へ |
| B-12 | **api だけ**起動し、安全装置を確かめる | `OK` だけ、`NG` 0 行 | api を止めて直す |
| B-13 | マスタ同期を手で 1 回（worker はまだ） | `ok`、作業員・カレンダーの件数 | — |
| B-14 | worker を起動し、書き出しと月度ファイルを手で 1 回 | export が ok、シートの行数が DB と同じ | worker を止め、控えから写し戻して C へ |
| B-15 | 画面の確認（オーナー） | 予約が GAS と同じに見える | C へ |
| B-16 | 上田さんへ差し替えを頼み、新しいポータルのお弁当タブを確かめる | タブに予約画面（未ログインなら「ログイン」ボタン） | 上田さんに GAS の URL へ戻してもらう |
| B-17 | 最終の確認 | 全コンテナ up、エラーなし | — |
| B-18 | 記録と報告 | — | — |

### B-0 ホスト名と合図

```sh
ssh lineworks-vps-user hostname    # srv1508169
date                               # 時間帯の中（8 時台・金曜でない）
```

オーナーに「切り替えを始めます。〇〇:〇〇 ごろから 30 分ほど、古い画面は移転の案内になります」と声をかけ、了承をもらいます。

### B-1 `.env` の `FRAME_ANCESTORS` にポータルを入れる

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
mkdir -p cutover && cp -p .env cutover/.env.before-frame
sed -i "s|^FRAME_ANCESTORS=.*|FRAME_ANCESTORS=\"'self' https://portal.lineworks-local.net\"|" .env
grep -E '^(APP_ENV|FRAME_ANCESTORS)=' .env
sg docker -c "docker compose up -d api web" < /dev/null
sleep 10
sg docker -c "docker compose ps" < /dev/null
EOF
curl -sI https://bento.lineworks-local.net/healthz | grep -i content-security-policy
```

確かめ: `.env` が `FRAME_ANCESTORS="'self' https://portal.lineworks-local.net"`（二重引用符つき）。api・web が up。CSP の `frame-ancestors 'self' https://portal.lineworks-local.net`。
戻す: `cp -p cutover/.env.before-frame .env` → `docker compose up -d api web`。

### B-2 VPS を止めて DB を控える

移転ページのボタンから、利用者がステージングのデータへ書かないように、移転モードの**前に**止めます（罠 75）。この間、新しい URL は 502 になります。

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
sg docker -c "docker compose stop worker api" < /dev/null
F=cutover/bento_before_cutover_$(date +%Y%m%d_%H%M).dump
sg docker -c "docker compose exec -T db pg_dump -U bento -Fc bento" < /dev/null > "$F"
ls -l "$F"
sg docker -c "docker compose ps -a" < /dev/null
EOF
```

確かめ: `bento-api`・`bento-worker` が Exited、ダンプが 1KB を超える。
戻す: `sg docker -c "docker compose start api worker"`（ステージングのまま）。

### B-3 GAS: push・版・本番のデプロイ

GAS のコードを本番に入れるのは今日だけです（本番のトリガーは HEAD のコードで動くため。罠 61）。

1. 押す前の確かめ（手元）。

   ```sh
   cd /d/projects/bento-yoyaku-app
   git worktree add /d/projects/bento-yoyaku-app/.gas-push 〇〇（Cutover.gs のあるブランチ。取り込み済みなら main）
   cp .clasp.json /d/projects/bento-yoyaku-app/.gas-push/
   cd /d/projects/bento-yoyaku-app/.gas-push
   git log --oneline -1
   cat .clasp.json                    # scriptId が 1GfiXEhnA2sW7Exok8z5Pur-S--2Zl6lCdD02uhT98yFFgLY-rjD6sox0、rootDir が ./src
   ls src/Cutover.gs
   CLASP="npx -y @google/clasp@3.4.1"
   $CLASP show-authorized-user        # imaizumi@lineworks-local.info
   $CLASP list-deployments --json > /tmp/bento-deployments-before.json
   rm -rf /tmp/bento-pull && mkdir /tmp/bento-pull && (cd /tmp/bento-pull && echo '{"scriptId":"1GfiXEhnA2sW7Exok8z5Pur-S--2Zl6lCdD02uhT98yFFgLY-rjD6sox0"}' > .clasp.json && $CLASP pull)
   diff <(tr -d '\r' < /tmp/bento-pull/appsscript.json) <(tr -d '\r' < src/appsscript.json) && echo "MANIFEST SAME"
   ```

   確かめ: `MANIFEST SAME`（違えば押さずに止める）。`bento-deployments-before.json` で `AKfycbxkGJPl…` の versionNumber が 25。

2. push と版。版の作成とデプロイへの当てはめは、clasp ではなく Apps Script API で行います（clasp の `update-deployment` は「Redeployed」と出ても版が変わらないことがある。罠 60）。トークンは clasp の認証ファイルから作り、画面に出しません。

   ```sh
   $CLASP push --force
   MODE=version python - <<'PY'
   import json, os, urllib.parse, urllib.request
   SCRIPT_ID = "1GfiXEhnA2sW7Exok8z5Pur-S--2Zl6lCdD02uhT98yFFgLY-rjD6sox0"
   DEP = "AKfycbxkGJPl9b-tdiMxftFO3zyvLsfGZxW_rSar-WMvpCTQ7KXEMok8RNhH1qjdUxdY8__UOA"
   t = json.load(open(os.path.expanduser("~/.clasprc.json")))["tokens"]["default"]
   form = urllib.parse.urlencode({"client_id": t["client_id"], "client_secret": t["client_secret"],
                                  "refresh_token": t["refresh_token"], "grant_type": "refresh_token"}).encode()
   token = json.load(urllib.request.urlopen("https://oauth2.googleapis.com/token", form))["access_token"]
   H = {"Authorization": "Bearer " + token, "Content-Type": "application/json"}
   def call(method, path, body):
       req = urllib.request.Request("https://script.googleapis.com/v1/projects/%s%s" % (SCRIPT_ID, path),
                                    data=json.dumps(body).encode(), method=method, headers=H)
       return json.load(urllib.request.urlopen(req))
   if os.environ["MODE"] == "version":
       print("versionNumber =", call("POST", "/versions", {"description": "bento migration mode"})["versionNumber"])
   else:  # MODE=deploy VERSION=<番号>
       ver = int(os.environ["VERSION"])
       r = call("PUT", "/deployments/" + DEP, {"deploymentConfig": {"scriptId": SCRIPT_ID, "versionNumber": ver,
                "manifestFileName": "appsscript", "description": "bento v%d" % ver}})
       print(DEP[:14], "versionNumber =", r["deploymentConfig"]["versionNumber"])
   PY
   ```

   出てきた版の番号を 〇〇 として控え（「値」の表にも書く）、同じ python を `MODE=deploy VERSION=〇〇` で流します。

3. 確かめ: `$CLASP list-deployments --json` で `AKfycbxkGJPl…` の versionNumber が 〇〇。本番の `/exec` が**今までどおりの画面**で開く（オーナーのアカウントで見る。書き込みはしない）。オーナーに `showMigrationStatus` を頼み、ログが「移転モード: （なし。今までと同じ動き）」「トリガー: syncAll, dailyReportJob, saturdayDeadlineMailJob, updateAdminSheetsForToday」であること（持ち主の確かめがここで初めて通る。権限の許可が出たら許可してもらう）。

戻す: 同じ python を `MODE=deploy VERSION=25`。HEAD は移転モード入りのままでも、`MIGRATED_TO_URL` が無ければ今と同じ動きです（元の HEAD に戻すなら `main` の `src/` を `clasp push --force`）。

### B-4 GAS: 移転モード

オーナーに `enterMigrationModeForBento` を頼みます（`MIGRATED_TO_URL` に `https://bento.lineworks-local.net/` が入る）。

確かめ:
- ログ「移転モードにしました: https://bento.lineworks-local.net/」。
- 本番の `/exec` が「お弁当予約は新しい場所に移ります」の案内と「新しい場所で開く」のボタンになる。ボタンの行き先が `https://bento.lineworks-local.net/`（最上位の窓で開く。この時点では 502 でよい）。
- `/exec?page=admin` のボタンの行き先が `https://bento.lineworks-local.net/?page=admin`。
- 自動では移らない（新しいポータルのタブの中に出ても、ポータルごと移らない）。
- 開いたままの古い画面で保存すると「お弁当予約は新しい場所に移りました。画面を開き直してください。」が出る（試せれば）。

戻す: `exitMigrationMode`。

### B-5 GAS: トリガーを消す

オーナーに `removeAllTriggersForMigration` を頼みます。

確かめ: ログ「削除したトリガー: syncAll (…), dailyReportJob (…), saturdayDeadlineMailJob (…), updateAdminSheetsForToday (…)」「残っているトリガー: なし」。ほかの関数が残っていれば、名前を控えてオーナーと扱いを決める（このコードが作るトリガーは 4 つだけ）。
戻す: `restoreTriggersAfterRollback`（`exitMigrationMode` の後でだけ動く）。

### B-6 待つ

1〜2 分待ちます（入口を通り過ぎた直後の保存が書き終わるのを待つ。罠 30。このアプリに後回しの仕事は無い）。GAS の「実行数」の画面に実行中の行が無いこと、B-4 の後にトリガーの関数が動いていないことを見ます。**控え（B-7）はこの後に取ります**（GAS が最後に書いた後の状態を控えるため）。

### B-7 本番シートの控え（コピー）

api のイメージで、DB の委任トークンを使い、Drive API の `files.copy` で作ります（共有しない）。名前に環境を入れます（罠 95）。ID は明示するので、`.env` の環境（まだ staging）に左右されません。

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
sg docker -c "docker compose run --rm --no-deps -T api python -" <<'PY'
import json, urllib.parse, urllib.request
from app.google_delegate import get_access_token
from app.timeutil import now_jst
SRC = "1L5JhsWYcmGMs3-tTw1Y-TC_yn1CNybw4SKgg_HaB2ow"
TABS = ["reservations", "workers_cache", "calendar_cache", "menu_periods", "tokuben", "admin_users", "admin_log",
        "operation_log", "notices", "mail_recipients", "app_config"]
H = {"Authorization": "Bearer " + get_access_token(), "Content-Type": "application/json"}
name = "【切替前の控え】[production] お弁当予約 " + now_jst().strftime("%Y-%m-%d %H%M")
req = urllib.request.Request("https://www.googleapis.com/drive/v3/files/%s/copy?supportsAllDrives=true&fields=id,name" % SRC,
                             data=json.dumps({"name": name}).encode(), method="POST", headers=H)
copy = json.load(urllib.request.urlopen(req))
print("copy:", copy["id"], copy["name"])
def counts(ssid):
    q = "&".join("ranges=" + urllib.parse.quote("'%s'!A:A" % t) for t in TABS)
    r = json.load(urllib.request.urlopen(urllib.request.Request(
        "https://sheets.googleapis.com/v4/spreadsheets/%s/values:batchGet?%s" % (ssid, q), headers=H)))
    return [len(v.get("values", [])) for v in r["valueRanges"]]
a, b = counts(SRC), counts(copy["id"])
for t, x, y in zip(TABS, a, b):
    print("%-16s src=%6d copy=%6d %s" % (t, x, y, "OK" if x == y else "NG"))
PY
EOF
```

確かめ: 11 タブとも `OK`（数は見出しを含む行数）。控えの ID を控える（〇〇）。
戻す: — （控えはそのまま残す）。

### B-8 `.env` を本番の値に

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
cp -p .env cutover/.env.before-cutover
sed -i 's/^APP_ENV=.*/APP_ENV=production/' .env
sed -i 's/^EXPORT_HOURLY_UNTIL=.*/EXPORT_HOURLY_UNTIL=〇〇〇〇-〇〇-〇〇 18:00/' .env
grep -E '^(APP_ENV|APP_IMAGE_TAG|EXPORT_HOURLY_UNTIL|FRAME_ANCESTORS|PROD_SPREADSHEET_ID|PROD_OUTPUT_FOLDER_ID|MAIL_ALLOWED_DOMAINS|PORTAL_URL)=' .env
stat -c '%a %n' .env
sg docker -c "docker image ls bento-app" < /dev/null
EOF
```

確かめ: `APP_ENV=production`、`EXPORT_HOURLY_UNTIL` が 5 営業日後の 18:00（会社の休みが挟まるならずらす）、`FRAME_ANCESTORS` が B-1 の値、`PROD_*` が「値」の表と同じ、`PORTAL_URL` が今のまま、`APP_IMAGE_TAG` が最新の版のタグ（古いタグだと `up -d` で古いコードに戻る）、権限 600。
戻す: `cp -p cutover/.env.before-cutover .env`。

### B-9 表を空にする

移行の道具は業務の表しか空か見ません。ステージングで積んだ仕事（jobs・mail_log）、`sync_runs`（残すと定期処理が「実行済み」になる）、`sessions`（受け入れテストで作ったものが本番で生きる）も必ず空にします。`kv` にはステージングのチラシのフォルダ ID が入っているので空にします。

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
psql_q() { sg docker -c "docker compose exec -T db psql -U bento -d bento -v ON_ERROR_STOP=1 -X -P footer=off"; }
psql_q <<'SQL'
TRUNCATE reservations, workers, calendar, menu_periods, tokuben, admin_users, admin_log, operation_log, notices,
         mail_recipients, app_config, kv, jobs, mail_log, idempotency_keys, sync_runs, sessions RESTART IDENTITY;
SELECT (SELECT count(*) FROM reservations) res, (SELECT count(*) FROM workers) wk, (SELECT count(*) FROM kv) kv,
       (SELECT count(*) FROM jobs) jobs, (SELECT count(*) FROM mail_log) mail, (SELECT count(*) FROM sync_runs) runs,
       (SELECT count(*) FROM sessions) sess, (SELECT count(*) FROM google_credentials) cred;
SQL
EOF
```

確かめ: `cred` だけ 1、ほかは 0。
戻す: `sg docker -c "docker compose exec -T db pg_restore -U bento -d bento --clean --if-exists" < cutover/bento_before_cutover_….dump`。

### B-10 移行

```sh
timeout 590 ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
mkdir -p migration
sg docker -c "docker compose run --rm --no-deps -T -e PYTHONPATH=/app -v /opt/bento/tools:/app/tools:ro -v /opt/bento/migration:/out api python tools/migrate_from_sheets.py --source sheets --dry-run --report-out /out/cutover_dry.json" < /dev/null > /dev/null && echo "exit=0" || echo "exit=$?（0 でなければ止める）"
head -c 6000 migration/cutover_dry.json
EOF
```

dry-run の数を見て（A-2 のリハーサル以上、除外はテスト行・空の行だけ）、同じコマンドの `--dry-run --report-out /out/cutover_dry.json` を `--snapshot-out /out/cutover_snapshot.json --report-out /out/cutover_report.json` に替えて本実行します。

確かめ: 終了コード 0、`verifyProblems: []`、件数が dry-run と同じ。除外した行（`excludedRows`・予約の重なり）を控える。
戻す: B-9 からやり直す（失敗したときは DB に何も入らない）。

### B-11 照合

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
psql_q() { sg docker -c "docker compose exec -T db psql -U bento -d bento -v ON_ERROR_STOP=1 -X -P footer=off"; }
psql_q <<'SQL'
SELECT 'reservations' t, count(*) FROM reservations UNION ALL SELECT 'workers', count(*) FROM workers
UNION ALL SELECT 'calendar', count(*) FROM calendar UNION ALL SELECT 'menu_periods', count(*) FROM menu_periods
UNION ALL SELECT 'tokuben', count(*) FROM tokuben UNION ALL SELECT 'admin_users', count(*) FROM admin_users
UNION ALL SELECT 'admin_log', count(*) FROM admin_log UNION ALL SELECT 'operation_log', count(*) FROM operation_log
UNION ALL SELECT 'notices', count(*) FROM notices UNION ALL SELECT 'mail_recipients', count(*) FROM mail_recipients
UNION ALL SELECT 'app_config', count(*) FROM app_config;
SELECT order_state, count(*) FROM reservations GROUP BY 1 ORDER BY 1;
SELECT date, count(*) FROM reservations WHERE date >= current_date GROUP BY 1 ORDER BY 1;
SELECT max(seq), count(DISTINCT (worker_code, date)) FROM reservations;
SELECT email, active FROM admin_users ORDER BY seq;
SELECT count(*) FILTER (WHERE upper(trim(active)) = 'ON') FROM mail_recipients;
SQL
EOF
```

確かめ: 件数が dry-run の報告と同じ。B-7 の控えの行数（見出しを除く）から、除外した行を引いた数と同じ。今日以降の日付別の件数が、GAS の総務の月度ファイル（今日の分）と合う。管理者と宛先が本番の値。
戻す: B-9 からやり直すか、C へ。

### B-12 api だけ起動して安全装置を確かめる

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
sg docker -c "docker compose up -d api web" < /dev/null
sleep 15
sg docker -c "docker compose exec -T web wget -qO- http://127.0.0.1/healthz" < /dev/null; echo
sg docker -c "docker compose exec -T api env PYTHONPATH=/app python -" <<'PY'
from app import safety
from app.config import get_settings
S = get_settings()
print("env", S.app_env, "(production であること)")
print("export ->", safety.export_spreadsheet_id(), "(1L5JhsWY… であること)")
print("out root ->", safety.output_root_folder_id(), "(1vA0Byiq… であること)")
print("redirect -> [%s] (空であること)" % safety.forced_mail_redirect())
def refuse(label, fn):
    try:
        fn(); print("NG: allowed", label)
    except safety.UnsafeWriteError:
        print("OK: refused", label)
refuse("staging sheet", lambda: safety.assert_writable_spreadsheet("〇〇（STAGING_SPREADSHEET_ID）"))
refuse("master source", lambda: safety.assert_writable_spreadsheet(S.master_source_spreadsheet_id))
refuse("unrelated sheet", lambda: safety.assert_writable_spreadsheet("1DdhbJuz-zyS_2pKcM8y6Xf2pHofuzwNDgoW9eWcB0yg"))
refuse("staging folder", lambda: safety.assert_writable_drive_folder("〇〇（STAGING_OUTPUT_FOLDER_ID）", []))
refuse("unrelated folder", lambda: safety.assert_writable_drive_folder("0AE0qa0aePRZcUk9PVA", []))
for label, fn in (("prod sheet", lambda: safety.assert_writable_spreadsheet(S.prod_spreadsheet_id)),
                  ("prod folder", lambda: safety.assert_writable_drive_folder(S.prod_output_folder_id, []))):
    try:
        fn(); print("OK: allowed", label)
    except Exception as e:
        print("NG: refused", label, e)
PY
EOF
```

確かめ: healthz が `{"ok":true,"env":"production"}`。`OK` だけで `NG` が 0 行。worker はまだ止まったまま。
戻す: `docker compose stop api` してログを見る。直せなければ C へ。

### B-13 マスタ同期を手で 1 回（worker はまだ起動しない）

移行で入った作業員とカレンダーを、外部マスタの今の値にそろえます（GAS の 8 時台の同期と同じ）。

```sh
ssh lineworks-vps-user 'test "$(hostname)" = srv1508169 || exit 9; cd /opt/bento && sg docker -c "docker compose exec -T api python -m app.worker run syncAll" < /dev/null && sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT (SELECT count(*) FROM workers) wk, (SELECT count(*) FROM calendar) cal\"" < /dev/null'
```

確かめ: `ok`、作業員とカレンダーの件数が B-11 と同じかそれに近い（元が空・読めないときは上書きしない）。

### B-14 worker を起動し、書き出しと月度ファイルを確かめる

起動直後の枠では書き出しを見送るので（罠 24）、続けて手で 1 回流します。控え（B-7）の後なので、本番シートへ書いてかまいません。

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
sg docker -c "docker compose up -d" < /dev/null
sleep 20
sg docker -c "docker compose logs --tail 30 worker" < /dev/null
sg docker -c "docker compose exec -T worker python -m app.worker run exportAll" < /dev/null
sg docker -c "docker compose exec -T worker python -m app.worker run updateAdminSheetsForToday" < /dev/null
sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT kind, started_at, ok, row_count, left(message, 120) FROM sync_runs ORDER BY id DESC LIMIT 8\"" < /dev/null
sg docker -c "docker compose ps" < /dev/null
EOF
```

確かめ:
- worker の起動ログに予定の一覧が出る。全コンテナ up。
- `schedule:exportAll` が ok で、`counts` の数が B-11 の件数と同じ。本番シートの 11 タブの行数（B-7 のコマンドの `counts` を本番だけで流す）が、DB の件数＋見出しと同じ。workers_cache・calendar_cache 以外のタブで、控えと比べて消えた行が無い（除外した行を除く）。
- 月度の管理ファイル（`お弁当予約_総務管理_YYYY年MM月度`、出力フォルダの中）の更新日時が今になり、今日の分の人数が B-11 と合う。

戻す: worker を止め（`docker compose stop worker`）、B-7 の控えからタブを写し戻して C へ。

### B-15 画面の確認（オーナー）

オーナーのアカウントで次を見てもらいます。**予約は入れません**（入れるなら自分の分を入れて、すぐ取り消す）。

1. `https://bento.lineworks-local.net/` を開く（ログインし直しになる）。予約画面が出て、自分と何人かの予約が GAS で見ていたものと同じ。お知らせ・麺丼の期間・特弁が出る。
2. 「総務設定」を開く（`/?page=admin`）。期間・特弁・履歴が出る。
3. 古いリンク（GAS の `/exec`）→ 移転の案内 → ボタン → 新しい画面が開く。
4. GAS の「実行数」に、B-4 の後のトリガーの実行が無い。

確かめ: すべて期待どおり。違えば C へ。

### B-16 社内ポータルの差し替え（上田さん）

VPS の確認（B-14・B-15）が済んでから、上田さんへ頼みます。

```sh
python "D:\projects\pc-office\agent\office.py" tell 上田さん "お弁当予約の VPS 版の確認が済みました。新しいポータルのシート EMBED_TABS のお弁当の url を https://bento.lineworks-local.net/ に差し替えてください。済んだら知らせてください。こちらでお弁当タブの表示を確かめます。"
```

差し替えの知らせが来たら、新しいポータル `https://portal.lineworks-local.net` のお弁当タブを開いて確かめます。

確かめ:
- ログイン済みのブラウザ: タブの中に予約画面が出る（枠の中で開ける。CSP の `frame-ancestors` が B-1 の値）。
- ログインしていないブラウザ（別のプロファイルなど）: タブの中に「ログイン」ボタンが出て、押すと画面全体でログイン → 戻ってタブに予約画面が出る。
- 予約画面の「ポータルへ戻る」の行き先は今のまま（`PORTAL_URL` は変えない）。

戻す: 上田さんに、A-5 で控えた GAS の url に戻してもらう（下の C-5 のコマンド）。

### B-17 最終の確認

```sh
ssh lineworks-vps-user 'bash -s' <<'EOF'
set -eu
test "$(hostname)" = srv1508169 || { echo "WRONG HOST"; exit 9; }
cd /opt/bento
sg docker -c "docker compose ps" < /dev/null
sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT state, count(*) FROM jobs GROUP BY 1\"" < /dev/null
sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT count(*) FROM mail_log WHERE NOT sent\"" < /dev/null
sg docker -c "docker compose logs --since 1h api worker" < /dev/null | grep -iE "error|traceback" | tail -20 || true
ls -l backups/ | tail -3
EOF
curl -s -o /dev/null -w "%{http_code}\n" https://bento.lineworks-local.net/healthz
```

確かめ: 全コンテナ up、jobs に failed が無い、未送信メール 0、外からの healthz 200、エラーログ無し。`backups/` が空なら `sg docker -c "docker compose exec -T backup /usr/local/bin/run_backup.sh"` で手で 1 回取る（起動直後のダンプが小さすぎて捨てられただけ）。

### B-18 記録と報告

引継ぎメモ（`docs/handoff-〇〇.md`）とメモリを更新し、オーナーへ報告します。報告に入れること: 引き継いだ件数（タブごと・予約の状態別）とシートとの一致、除外した行と理由、控えの場所（シートのコピー ID、DB ダンプ、`.env.before-cutover`）、戻せる期限（`EXPORT_HOURLY_UNTIL`）、移転ページが出ていた時間、利用者から見た変化（ログインが 1 回出る、ポータルのタブ）、明日の朝 8:05 の日次メールを見ること。

---

## C. 元に戻す（戻すと決めるのはオーナー。戻せる期間は 5 営業日）

書き出しが「今のシートの今のタブへ、今の形で上書き」なので、GAS は移転モードを外すだけで最新の状態から動きます。**最後の書き出しを手で流してから worker を止めます。**

1. **C-1 VPS の api を止める**（新しい書き込みを止める。worker は最後の書き出しのため動かしたまま）。

   ```sh
   ssh lineworks-vps-user 'test "$(hostname)" = srv1508169 || exit 9; cd /opt/bento && sg docker -c "docker compose stop api" && sg docker -c "docker compose ps"'
   ```

2. **C-2 最後の書き出しを流し、worker を止めて消す**。`schedule:exportAll` の最新が ok で、本番シートの reservations の行数が DB と同じことを確かめます。jobs・mail_log に未済があれば控えます（日次メールが送れていない日があれば、戻した後に手で連絡）。止めないと、GAS が書いた行を次の書き出しが消します。

   ```sh
   ssh lineworks-vps-user 'test "$(hostname)" = srv1508169 || exit 9; cd /opt/bento && sg docker -c "docker compose exec -T worker python -m app.worker run exportAll" < /dev/null && sg docker -c "docker compose exec -T db psql -U bento -d bento -c \"SELECT kind, started_at, ok, row_count FROM sync_runs ORDER BY id DESC LIMIT 3\"" < /dev/null && sg docker -c "docker compose rm -sf worker" < /dev/null && sg docker -c "docker compose ps -a" < /dev/null'
   ```

3. **C-3 GAS: 移転モードを外して、トリガーを戻す**。オーナーに順に頼みます。
   1. `exitMigrationMode`（ログ「移転モードを外しました。」）
   2. `restoreTriggersAfterRollback`（今のコードの `setupTriggers` で 4 つを作り直す。ログ「トリガー（後）: syncAll, dailyReportJob, saturdayDeadlineMailJob, updateAdminSheetsForToday」）
   3. `showMigrationStatus`（「移転モード: （なし…）」と 4 つのトリガー）
4. **C-4 GAS: 本番のデプロイを @25 に戻す**。B-3 の python を `MODE=deploy VERSION=25` で流し、`$CLASP list-deployments --json` で versionNumber が 25 であることを確かめます。HEAD は移転モード入りのコードのままでも、`MIGRATED_TO_URL` が無ければ今と同じ動きです（元の HEAD に戻すなら `main` の `src/` を `clasp push --force`）。確かめ: 本番の `/exec` で予約画面が出て、VPS で最後に入った予約が見える。
5. **C-5 ポータルを GAS に戻す（上田さん）**。

   ```sh
   python "D:\projects\pc-office\agent\office.py" tell 上田さん "お弁当予約を GAS 版に戻しました。新しいポータルのシート EMBED_TABS のお弁当の url を、前に控えていただいた GAS の url（〇〇）に戻してください。済んだら知らせてください。"
   ```

   確かめ: 新しいポータルのお弁当タブに GAS の予約画面が出る。
6. **C-6 `.env`**: 必要なら `cp -p cutover/.env.before-cutover .env`。api と worker は、次に切り替えると決めるまで止めたままにします。もう一度切り替えるときは B-2 からやり直します。
7. **C-7 利用者への案内**: オーナーと相談します。

戻した後の違い: 書き出した日時の列は文字（`yyyy-MM-dd HH:mm:ss`）になります。GAS は読めます（リハーサルで確かめる）。VPS で作った月度ファイル・チラシは、本番の出力フォルダにそのまま残ります。

### 当日の途中で戻すとき（B の「戻す範囲」）

- B-1〜B-2: `.env` を `cutover/.env.before-frame` に戻し、`docker compose up -d`（ステージングのまま）。
- B-3〜B-6: 実行した GAS の関数を逆の順に戻す（`exitMigrationMode` → `restoreTriggersAfterRollback` → デプロイを @25）。VPS は `start api worker`（ステージングのまま）。
- B-7〜B-12: 表はダンプから `pg_restore`、`.env` は `cutover/.env.before-cutover` に戻し、`start api worker`。GAS は上と同じに戻す。シートはまだ VPS から書かれていません（移行は読むだけ）。
- B-13 以降: C の手順で戻す。B-14 でシートを書いた後なら、C-2 の最後の書き出しで最新になります。

---

## D. 見守り（戻せる期間の 5 営業日）

- `EXPORT_HOURLY_UNTIL` までは毎時 30 分、本番シートへ書き出します。期限の後は毎晩 2 時台だけです。会社の休みが挟まるなら期限をずらします。
- 毎日見るもの: `SELECT kind, ok, started_at, left(message, 80) FROM sync_runs ORDER BY id DESC LIMIT 15`（syncAll・dailyReportJob・updateAdminSheetsForToday・exportAll が ok）、`SELECT count(*) FROM mail_log WHERE NOT sent`、`SELECT state, count(*) FROM jobs GROUP BY 1`、`ls -l backups/`（1KB 未満が無い）、`docker compose logs --since 24h api worker | grep -iE "error|traceback"`。
- 本番で初めて動くものは、最初の 1 回を必ず確かめます: 翌朝 8:05 の日次メール（宛先・件名・本文・xlsx の添付。土日祝も送る）、金曜 15:02 の出勤土曜の最終確定メール（翌日が出勤土曜の週）、チラシの保存（本番の「お弁当チラシ」フォルダ）。
- 期限が過ぎたら: ステージング用のシートと出力フォルダの片付けをオーナーに確かめます。

## 確かめること

- 本番の `/exec` の URL の形（`https://script.google.com/a/macros/lineworks-local.info/s/AKfycbxkGJPl…/exec` か）は、A-5 で上田さんから受け取る今の `EMBED_TABS` の値を正にする。
- ステージングのシートと出力フォルダの ID（B-12 の 〇〇）は、当日の前に VPS の `.env` から写す。
- 書き出した後のシートを GAS が読めることは、A-2 のリハーサルの後に、ステージングで 1 回確かめる。
- VPS の外へのバックアップの置き場と、外からの死活監視（計画書 8 章。未決）。

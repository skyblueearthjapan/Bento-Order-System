# お弁当予約アプリ VPS 移行計画書

作成: 2026-12-03（ディレクター: Claude）。共通の手順はスキル `gas-to-vps-migration`（`C:\Users\imaizumi.LINEWORKS-NET\.claude\skills\gas-to-vps-migration\`）。
書き方: 「確認済み」はコードや実物で確かめた事実、「推測」は未確認。

## 1. 結論

- 今の GAS 版（`src/`）の機能・画面・メール・集計ファイルを**そのまま**、VPS（FastAPI＋PostgreSQL＋worker＋Cloudflare Tunnel）へ移す。変えるのは 4-3 の「変えるもの」だけ。
- 公開 URL は `https://bento.lineworks-local.net`。切り替えは準備が済みしだい平日の日中（9:00〜14:30。朝 8:00〜8:30 と金曜 15 時台を避ける）。
- 参照実装は工番購入部品申請（`D:\projects\kouban-buhin-shinsei\vps-app\`。承認なし・Excel を作る・マスタ同期・定期処理ありで、形が一番近い）。worker の起動の罠（罠 73）などは休暇届（`D:\projects\kyuka-todoke-app\repo\vps-app\`）の直した形を使う。

## 2. なぜ移すか

- 方針（今泉オーナー）: 社内の GAS 業務アプリを順に VPS へ移す（前例 4 件）。
- 実測（GAS の実行数画面の秒数）は未取得。予約の保存は 1 件ごとに予約シートの全行を読み直し、文書全体のロックを持って処理する作り（確認済み: `SheetService.gs:150`、`Code.gs:119`）なので、行が増えるほど遅くなる。

## 3. 今の機能の棚卸し（要点）

棚卸しの全文は 4 人の調査（業務・画面・メール帳票・データ経緯）による。ここには作る人が落としやすい点を書く。行番号は `src/` のもの。

### 3-1. 入口

| 種類 | 名前 | 備考 |
|---|---|---|
| 画面 | `doGet`（`Code.gs:8`） | `?page=admin`（管理者なら `admin`、違えば `denied`）、`embed=1`（重ね窓の中）。ほかは `index`。全画面 `ALLOWALL` |
| 画面から呼ぶ関数（12） | `api_bootstrap`、`api_applyPatch`、`api_getReservationsInRange`（画面からは未使用）、`api_admin_bootstrap`、`api_admin_uploadFlyer`、`api_admin_savePeriod`、`api_admin_setPeriodActive`、`api_admin_deletePeriod`、`api_admin_saveToku`、`api_admin_deleteToku`、`api_admin_getReservation`、`api_admin_fixReservation` | `api_admin_*` は `assertAdmin` を通る |
| 時刻のトリガー（4） | `syncAll`（毎日 8 時台）、`dailyReportJob`（毎日 8:00〜8:30）、`saturdayDeadlineMailJob`（金曜 15 時台）、`updateAdminSheetsForToday`（4 時間ごと） | `Triggers.gs:9-48` |
| 手で動かす関数 | `setupTriggers`、`firstTimeSetup`、`previewDailyMail`、`debugMailSetup`、`sendSample*` ほか | GAS では末尾 `_` でない関数は画面から呼べてしまう（権限の穴。VPS では公開しない） |

### 3-2. 予約の決まり（`Validation.validateChange` の順。エラー文は 1 字も変えない）

1〜5 形の確認 → 6 過去日（取消も不可）→ 7 今日＋14 日より先 → 8 休日の注文（取消は可）→ 9 早いメニューの拠点変更の判定 → 10 当日 8:00 以降（当日分はすべて不可）→ 11 出勤土曜は暦の前日 15:00 → 12〜14 麺・丼・特弁は「前の平日 8:00」（出勤土曜は平日に数えない。最大 30 日さかのぼる）。
失敗はすべて `permanent:true`、シート書き込みの例外だけ `false`。失敗時は `current`（サーバーに残る予約）を返す。比較は JST の `yyyy-MM-dd` 文字列の辞書順。

休日の判定: カレンダーの区分が「休日」「祝日」、日曜、区分が「出勤土曜」でない土曜。

### 3-3. 総務設定

- 権限は `admin_users`（メールを小文字、有効フラグを大文字にして `ON`）。
- 期間・特弁の保存は「いったん反映 → 外れる予約を数える → 確認が要れば元に戻して `needConfirm`」。確認後は `keep / bento / cancel`。VPS ではトランザクションの rollback で同じ動きを作る。
- チラシは PDF か画像、10MB まで。保存先は `ADMIN_OUTPUT_FOLDER_ID` の中の「お弁当チラシ」。社内（ドメイン）に閲覧で共有。画面は Drive の `/preview` を iframe で出す。
- お知らせ（notices）は画面から直す入口が無く、シートを直接直している。

### 3-4. メールと集計ファイル

- 宛先は `mail_recipients`（有効フラグ ON の行）。1 通ずつ To 1 件、本文はテキスト、差出人はスクリプトの持ち主（imaizumi@）。
- 日次メール（毎日 8:00〜8:30。**土日祝も送る**）: 月度の管理ファイル（`お弁当予約_総務管理_YYYY年MM月度`、16 日始まり）を作り直してから、xlsx にして添付（`お弁当注文一覧_yyyyMMdd.xlsx`）。集計は予約の保存と同じロックの中。翌日が出勤土曜なら暫定分と控え（`sat_snapshot_<日付>`）を付ける。
- 金曜 15 時台: 翌日が出勤土曜なら、控えと比べて「追加変更／変更なし」の最終確定メールを必ず送る。添付は一時スプレッドシート（作ってから xlsx にしてゴミ箱）。
- 4 時間ごと: 今の月度の管理ファイルを作り直す。
- 件名・本文・集計ファイルの配置は `MailService.gs`・`ReportService.gs` を行単位で写す。

### 3-5. データ（本番スプレッドシート `1L5JhsWY…`）

タブ: `reservations`（作業員コード＋日付で 1 行。**取消は行の削除**）、`workers_cache`（同じコードが複数行ある）、`calendar_cache`、`menu_periods`、`tokuben`、`admin_users`、`admin_log`、`operation_log`、`notices`、`mail_recipients`、`app_config`（未使用）。シートの外: スクリプトのプロパティ `flyer_folder_id`・`sat_snapshot_*`。
データの罠（推測。初日に Sheets API で実物を読む）: 日付の列に Date と文字列が混ざる、作業員コードが数値になっている、有効フラグの大文字小文字。

### 3-6. 外の読み手・書き手（段階 0 で調べた）

- ほかのリポジトリ（`D:\projects\*`）に、本番シートの ID と GAS の scriptId の参照は無い（確認済み）。
- VPS の Sebastian（`/root/.hermes`）は、お弁当の依頼を社内ポータルへ案内するだけ。シートに触れない（確認済み: `SOUL.md:144,369`）。
- 統合業務メールなど別の GAS が読むかは未確認（推測: 読まない）。→ 決定 #7 は「毎晩の書き出し」の型（02-architecture 18 節の行単位の型は要らない）。
- 社内ポータルからリンクされている（APP_MASTER の行は委任の後に確かめる）。

## 4. 移行先の構成

### 4-0. 確定値

| 値 | このアプリ |
|---|---|
| アプリ名（フォルダ・コンテナ・DB） | `bento` |
| 公開 URL | `https://bento.lineworks-local.net` |
| Tunnel 名 | `bento-vps` |
| VPS の置き場 | `/opt/bento`（2026-12-03 時点で未使用を確認） |
| docker のサブネット・web の IP | `10.96.0.0/24`・`10.96.0.10`（`10.95` は日報が使用中。2026-12-03 に確認） |
| OAuth クライアント名 | `Bento Order System (VPS)`（GCP `sebastian01`） |
| GAS scriptId | `1GfiXEhnA2sW7Exok8z5Pur-S--2Zl6lCdD02uhT98yFFgLY-rjD6sox0` |
| 本番 deploymentId・版 | `AKfycbxkGJPl9b-tdiMxftFO3zyvLsfGZxW_rSar-WMvpCTQ7KXEMok8RNhH1qjdUxdY8__UOA` @25（2026-12-03 確認。GAS の HEAD は main の `src/` と同じ）。デプロイは画面用の 1 つだけ（ほかは @HEAD） |
| OAuth クライアント | `253269323289-a9p0m8n…`（2026-12-03 作成。JSON は手元の秘密の置き場） |
| 本番スプレッドシート | `1L5JhsWYcmGMs3-tTw1Y-TC_yn1CNybw4SKgg_HaB2ow` |
| 同じ名前の古いシート | 未確認（委任の後に Drive を検索） |
| 本番の出力フォルダ（月度ファイル・チラシ） | `1vA0ByiqXNiqufXx_fwSKdoEFB5yJox8B` |
| 読むだけの外部マスタ | `1iu5HoaknlW1W1HheeYv0jqcRq-aY0SyEE2seQd2pHkQ`（作業員 gid 684189184、カレンダー gid 757513238） |
| 社内ポータル | `PORTAL_URL`（`Config.gs:144`、ポータルの `/exec`）。APP_MASTER の行は〇〇 |
| 手元の秘密の置き場 | `C:\Users\imaizumi.LINEWORKS-NET\.secrets\bento\` |

### 4-1. 作り

- 画面は今の HTML と JS をほぼそのまま使う。`google.script.run` の 2 か所の包み（`ui.js.html` の `GasPromise.call`、`admin.js.html` の `call`）を `POST /api/rpc/<関数名>` に置き換える。
- テンプレート変数（`appTitle`・`portalUrl`・`todayStr`・`currentUserEmail`・`appUrl`・`embedded`）は、api が `/` と `/?page=admin` の HTML を組み立てるときに入れる（CSP のためインラインの script は使わない）。
- 全ページ Google ログインが要る（今の `access: DOMAIN` と同じ）。ログインの持ち時間は 90 日。
- 予約の保存は行ロック（作業員コード＋日付）。朝メールの集計は予約の保存と同じ advisory lock の中で行う（GAS の DocumentLock の代わり）。
- 月度の管理ファイル・xlsx の添付は、今と同じ Drive のフォルダのスプレッドシートを Sheets API で作り直し、Drive API で xlsx に書き出す。
- 予約データの控えは、今のスプレッドシートの今のタブへ毎晩（戻せる期間は毎時）書き出す。

### 4-2. 埋め込み（決定 #3）

- 当面は社内ポータルのボタンから同じタブで開く（前の 4 件と同じ）。
- ポータルが VPS へ移ったときに埋め込みへ切り替えられるよう、次を入れておく: `frame-ancestors` は `.env` の `FRAME_ANCESTORS`（既定 `'self'`）。埋め込みの中で未ログインなら「ログイン」ボタン（`target="_top"`）の小さなページを出し、画面全体でログインしてもらう。

### 4-3. 変えるもの／変えないもの

変えるもの（決定とディレクター判断）:
1. ログインと実行の場所（GAS → VPS）。`api_admin_*` 以外の権限は今と同じ「社員を信頼する」作り（誰の名前でも予約できる）。
2. トリガー用・手で動かす関数は画面から呼べなくする（公開は 12 関数の閉じたリストだけ）。
3. 定期処理の時刻を幅のない時刻に固定する: マスタ同期 8:00、日次メール 8:05、出勤土曜の最終確定 金曜 15:02、管理ファイルの作り直し 0・4・8・12・16・20 時の 10 分。
4. 日次メール・金曜メールに送信済みの記録を付け、同じ枠で二重に送らない（手で動かし直したときの二重送信を防ぐ）。
5. 金曜メールの一時スプレッドシートは、持ち主のマイドライブ直下ではなく出力フォルダの中に作ってゴミ箱へ移す（安全装置のため）。
6. ポータルへのリンク・総務設定の「戻る」は、GAS の枠の回避策（`window.top.close()` など）が要らなくなる分だけ直す。見た目は変えない。
7. スマホの表示: GAS は viewport を二重に付けていた。HTML 側の 1 つだけにする（見た目の変化は実機で確かめる）。

変えないもの: 3-2 の決まりとエラー文、保存の流れ（3 秒の待ち合わせ・30 秒ごと・下書き）、画面の見た目と切り替えの順、メールの件名・本文・宛先・送る日（土日祝も送る）、集計ファイルの配置と色、チラシの置き場と共有、`workers_cache` の重複の扱い、総務の修正が締切を見ないこと。

## 5. データ移行

- 道具 `tools/migrate_from_sheets.py --source sheets`（本番 ID 以外は拒む）。dry-run → 本移行 → 照合（タブごとの件数、予約の状態別・日付別の件数）。
- 日付は JST の `yyyy-MM-dd` にそろえ、作業員コードは文字にそろえる（`1001.0` にしない）。予約の (コード, 日付) の重なりは更新日時の新しい行を残し、除いた行を記録する。
- スクリプトのプロパティ: `flyer_folder_id` はフォルダ名で探して DB の設定に入れる。`sat_snapshot_*` は金曜 8:00〜15:00 に切り替えなければ要らない（切り替えを金曜に行わない）。

## 6. 切り替え計画

並行稼働なし。GAS を移転モードにして（`doGet` は新しい URL への案内、公開関数とトリガーは止まる）→ トリガー削除 → シートの控え → 最終移行と照合 → VPS を production で起動 → 画面の確認 → ポータルの URL を差し替え。
戻すとき: VPS を止め、最新の書き出しが済んだシートのまま GAS の移転モードを外してトリガーを戻す。手順書は `docs/cutover-runbook.md`（段階 6 の前に書く）。

画面の下書き（ブラウザの保存）は URL が変わると読めなくなる。消えるのは「まだ送っていない変更」だけ。移転モードの直前に、保存しきれていない変更が無いよう、日中の利用の少ない時刻を選ぶ。

## 7. 段階

| 段階 | 中身 | 状態 |
|---|---|---|
| 0〜1 | 下調べ・棚卸し・決定 | 2026-12-03 済み（実測と本番シートの実物の確認は委任の後） |
| 2 | 仕様書 `docs/vps-implementation-spec.md` | 2026-12-03 |
| 3 | 作る（F・U → W・M・D → レビュー → 修正） | |
| 4 | 置く（OAuth クライアント、Tunnel、VPS、委任） | |
| 5 | 試す（本番の写しで受け入れ、JEV ハンズで画面を押す、メールと xlsx の実物） | |
| 6 | 切り替え | |
| 7 | 見守り（5 営業日） | |

## 8. リスク

- 朝 8:00 の締切の直後に朝メールを送るので、8:00 前後に VPS が止まると西原屋さんへの連絡が遅れる。worker の失敗は管理者へメールし、外からの死活監視は前例どおり未決（〇〇）。
- 管理ファイルと xlsx の見た目（色・固定行・列幅・日付の型）は、GAS が作った実物と並べて比べる。

## 9. 決定事項

### 9-1. オーナーの決定（2026-12-03）

| # | 項目 | 決定 |
|---|---|---|
| 1 | 共通の決め事 | 前の 4 件と同じ。メールは imaizumi@ 名義（Gmail API の委任）。月度ファイルとチラシは今と同じ Drive のフォルダ。予約データの控えは今のシートの今のタブへ毎晩書き出す。戻せる期間は 5 営業日で、その間は毎時書き出す。Cloudflare Access は置かない。VPS への配置・Cloudflare の登録・GitHub への push・本番データを読むことは AI に任せる |
| 2 | URL | `bento`（`https://bento.lineworks-local.net`） |
| 3 | ポータルからの開き方 | オーナーの問い「ポータルも VPS で作り直すなら別か」への答え: 同じ `lineworks-local.net` なら埋め込みのまま使える（初回だけ画面全体でログイン）。当面は同じタブで開き、どちらにも対応できる作りにする（4-2）。ポータルを VPS へ移すかは別の話として未決 |
| 3b | ポータルの移転（2026-12-03、ポータル移行の担当・上田さん経由、オーナー了承済み） | 社内ポータルを `https://portal.lineworks-local.net` へ移し、お弁当予約をタブの iframe で出す。本番の `.env` は `FRAME_ANCESTORS="'self' https://portal.lineworks-local.net"`。枠の中で未ログインなら `login_top`（`target="_top"`）。cookie は SameSite=Lax のまま |
| 4 | 切り替えの時間帯 | 準備が済みしだい平日の日中（朝 8:00〜8:30 と金曜 15 時台を避ける。金曜は避ける） |

### 9-2. ディレクター判断（オーナーの方針「機能と使い勝手を変えない」の範囲）

- 権限は今と同じ「社員を信頼する」作り。`api_admin_*` だけを `admin_users`＋オーナーで守る。管理者の一覧が空でも全員を管理者にしない。
- 4-3 の「変えるもの」2〜7。
- 土日祝の日次メールは今のまま送る。

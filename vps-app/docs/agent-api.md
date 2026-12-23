# お弁当予約 窓口向けの入口（/api/agent/*）

社内ポータル「おてつだい窓口」から、お弁当の注文・変更・取消と、その人の注文の確認を行うための入口です。
共通の型は `office-staff-dashboard/docs/ai-assistant/plan.md` の 2 章にそろえています。実装は `api/app/agent_api.py`、テストは `api/tests/test_agent_api.py` です。

## 道と認証

| 項目 | 中身 |
|---|---|
| 届け先 | `http://bento-api:8000/api/agent/…`（docker ネットワーク office-dash の中だけ） |
| 外から | `https://bento.lineworks-local.net/api/agent/…` は nginx が 404。nginx を通った要求（`X-Forwarded-For`・`CF-Connecting-IP`・`X-Real-IP` 付き）も api が 404 |
| 合言葉 | `Authorization: Bearer <AGENT_API_TOKEN>`。窓口専用の値（ダッシュボードの `DASHBOARD_READ_TOKEN` とは別）。未設定なら 404、違えば 401 |
| 押した人 | `X-Agent-User: <ポータルのログインのメール>`（URL の形で符号化してよい）。予約の「更新者」と操作ログに `窓口:<メール>` で残す |
| 二重押し | 書く要求（dryRun でないもの）は `X-Idempotency-Key`（128 字まで）が必須。同じキーの 2 回目は 1 回目の返事をそのまま返し、二度書かない |
| 本文 | POST は `Content-Type: application/json`（違えば 415）、16 KB まで（413）、オブジェクトだけ。知らない項目は 400。値は文字（dryRun だけ true/false） |
| 応答 | すべて `Cache-Control: no-store`。時刻は日本時間 |

## 返事の形

- 成功: `{"ok": true, "message": "…", "id": "<作業員コード>_<日付>", …}`
- 失敗: `{"ok": false, "error": "画面にそのまま出せる文", "field": "直す項目（分かるときだけ）"}`

| 状態 | 意味 |
|---|---|
| 400 | 入力の誤り・締切を過ぎた・休日・受付していないメニュー・取り消す注文が無い |
| 401 / 404 | 合言葉が違う／入口が無い（未設定・外から） |
| 409 | 確かめた後に、その日の注文が変わった（`expectOrderState` と違う。返事に `current` が付く）。または、同じ `X-Idempotency-Key` を処理中（返事に `"pending": true` が付く。少し待って同じキーで送り直すと、1 回目の結果が返る） |
| 413 / 415 | 本文が大きい／JSON でない |
| 503 | 混雑（画面の保存・日次メールの集計と重なり、15 秒待っても順番が来ない）、作業員マスタをまだ読めていない |

## 1. 選択肢 `GET /api/agent/options`

人・部署・メニュー・拠点と、今日から 14 日先までの日ごとの受付と締切を返します。窓口は値をここから取り、写しを持たないでください。

```json
{
  "ok": true, "app": "bento",
  "now": "2026-12-23T07:00:00+09:00", "today": "2026-12-23", "lastDate": "2027-01-06",
  "depts": ["製造部", "総務部"],
  "people": [{"workerCode": "1001", "name": "山田 太郎", "dept": "製造部", "location": "新工場", "staffType": "工場"}],
  "menus": [{"key": "bento", "label": "弁当", "price": 450, "kind": "always"}, "…okazu・men・don・toku"],
  "locations": ["新工場", "本社工場"],
  "days": [
    {"date": "2026-12-24", "label": "12/24(木)", "holiday": false, "workSaturday": false,
     "menus": [
       {"key": "bento", "label": "弁当（450円）", "deadline": "2026-12-24 08:00", "open": true},
       {"key": "okazu", "label": "おかずのみ（350円）", "deadline": "2026-12-24 08:00", "open": true},
       {"key": "men", "label": "麺（450円）", "deadline": "2026-12-23 08:00", "open": true}
     ]},
    {"date": "2026-12-25", "label": "12/25(金)", "holiday": true, "workSaturday": false, "menus": []}
  ],
  "rules": ["予約できるのは今日から14日先まで。…", "…"]
}
```

- `people` は作業員マスタ（毎朝 8:00 に写す。約 50 人）。人は部署 → 名前で選び、`workerCode` で送ってください。
- `days[].menus` は、その日に受け付けているメニューだけです。`open: false` は締切を過ぎています。休日は空です。
- メニューの値（`orderState`）: `bento` 弁当 450円、`okazu` おかずのみ 350円、`men` 麺 450円、`don` 丼 450円、`toku` 特弁（日ごとの名前と値段）。麺・丼は総務が決めた期間だけ、特弁は決めた日だけです。

## 2. その人の注文 `GET /api/agent/orders?workerCode=1001[&from=YYYY-MM-DD&to=YYYY-MM-DD]`

既定は今日から 14 日先まで。期間は 62 日までです。

```json
{
  "ok": true, "workerCode": "1001", "name": "山田 太郎", "from": "2026-12-23", "to": "2027-01-06",
  "orders": [
    {"date": "2026-12-28", "orderState": "okazu", "label": "おかずのみ（350円）", "location": "本社工場",
     "dateLabel": "12/28(月)", "deadline": "2026-12-28 08:00", "canChange": true}
  ]
}
```

- 注文の無い日は返しません。`canChange: false` は締切の後（変更・取消は総務の画面だけ）。
- 更新者のメールは返しません。

## 3. 注文・変更 `POST /api/agent/order`

| 項目 | 必須 | 中身 |
|---|---|---|
| `workerCode` | ○ | 作業員コード（options の people） |
| `date` | ○ | `YYYY-MM-DD` |
| `orderState` | ○ | `bento`・`okazu`・`men`・`don`・`toku` |
| `location` | | `新工場`・`本社工場`。省くと作業員マスタの拠点 |
| `expectOrderState` | | dryRun の返事の `expectOrderState` をそのまま。確かめた後に変わっていれば 409 で書かない（空文字は「注文なし」） |
| `dryRun` | | true なら検査だけ（書かない。`X-Idempotency-Key` は要らない） |

流れ: ① `dryRun: true` で送り、`message` と `warnings` を確認画面に出す → ② 人が「この内容で送る」を押したら、同じ内容に `expectOrderState` と `X-Idempotency-Key` を付けて送る。

dryRun の返事:

```json
{"ok": true, "dryRun": true,
 "message": "12/24(木) の 山田 太郎（1001） さんに「麺（450円）・新工場」を注文します。",
 "warnings": ["この日はすでに「おかずのみ（350円）」の注文があります。上書きします。",
              "麺は締切（12/23(水) 08:00）の後は、変更も取消もできません。"],
 "id": "1001_2026-12-24", "expectOrderState": "okazu",
 "current": {"date": "2026-12-24", "orderState": "okazu", "label": "おかずのみ（350円）", "location": "新工場"}}
```

送った返事:

```json
{"ok": true, "message": "12/24(木) の 山田 太郎（1001） さんに「弁当（450円）・新工場」を注文しました。",
 "id": "1001_2026-12-24",
 "order": {"date": "2026-12-24", "orderState": "bento", "label": "弁当（450円）", "location": "新工場"}}
```

同じ注文がもうあるときは書かずに `{"ok": true, "changed": false, "message": "…もう「弁当（450円）・新工場」で注文済みです。"}`。

## 4. 取消 `POST /api/agent/cancel`

| 項目 | 必須 | 中身 |
|---|---|---|
| `workerCode` | ○ | 作業員コード |
| `date` | ○ | `YYYY-MM-DD` |
| `expectOrderState` | | dryRun の返事の値。変わっていれば 409 |
| `dryRun` | | true なら検査だけ |

```json
{"ok": true, "dryRun": true, "message": "12/24(木) の 山田 太郎（1001） さんの注文「弁当（450円）」を取り消します。",
 "warnings": [], "id": "1001_2026-12-24", "expectOrderState": "bento", "current": {"…": "…"}}
```

取り消せるのは、その `workerCode` の、その日の注文だけです（予約は作業員コード＋日付で 1 件）。

## 断る条件（画面の保存と同じ検査 validate_change）

- 作業員マスタにいない作業員コードの注文（取消は、注文が残っていれば通す）
- 過去の日、今日から 14 日より先
- 休日・祝日（取消は通す）
- 当日分は朝 8:00 から。出勤土曜の分は前の金曜 15:00 から
- 麺・丼・特弁は、前の平日の朝 8:00 から追加も変更も取消もできない（西原屋さんへ注文済み）
- その日に受け付けていないメニュー
- 1 人 1 日 1 件。注文があれば上書き（dryRun の warnings で知らせる）

## 送った後に起きること

- 承認はありません。すぐ DB に入り、画面にも出ます。操作ログ（operation_log）に `窓口:<メール>` で 1 行残ります。
- 本人へのメールは出ません。当日分は朝 8:05 に、出勤土曜の分は金曜 15:02 に、総務へ集計メールが出ます。
- スプレッドシートへは毎晩 2:00 に書き出します。

## 置き方（本番への反映はオーナーの確認の後、上田さんの知らせで）

1. 窓口専用の合言葉を作り、VPS の `/opt/bento/.env` の `AGENT_API_TOKEN` に入れる（値はチャット・git・ログに出さない）。ポータルの側の置き場は上田さんと決める。
2. イメージを作り直し、api と web を入れ替える（web は nginx の設定を読み直すため restart）。
3. 外から `/api/agent/options` が 404、office-dash の中から 200 を確かめる。

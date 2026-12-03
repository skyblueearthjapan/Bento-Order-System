"""GAS 版 src/Config.gs の値（そのまま）。業務・メール・書き出しで共用する。

値を変えるときは Config.gs と突き合わせること。スプレッドシート・フォルダの ID は config.py の 1 か所だけ（ここに書かない）。
"""
from __future__ import annotations

APP_NAME = "bento"  # コンテナ・DB・クッキーの名前
APP_TITLE = "お弁当予約"  # Config.gs APP_TITLE（画面の題名）
ADMIN_PAGE_TITLE = APP_TITLE + " 総務設定"  # Code.gs doGet の setTitle
TIME_ZONE = "Asia/Tokyo"

# ===== シート名（Config.gs SHEET_*。書き出し・移行で使う） =====
SHEET_WORKERS = "workers_cache"
SHEET_CALENDAR = "calendar_cache"
SHEET_RESERVATIONS = "reservations"
SHEET_EMAIL_RECIPIENTS = "mail_recipients"
SHEET_NOTICES = "notices"
SHEET_OPERATION_LOG = "operation_log"
SHEET_CONFIG = "app_config"
SHEET_MENU_PERIODS = "menu_periods"
SHEET_TOKUBEN = "tokuben"
SHEET_ADMIN_USERS = "admin_users"
SHEET_ADMIN_LOG = "admin_log"

# ===== 見出し（Config.gs・SheetService.initSheets と同じ並び） =====
RESERVATION_HEADERS = ("作業員コード", "氏名", "部署", "スタッフ種類", "日付", "注文状態", "配達拠点", "更新日時", "更新者")
WORKER_HEADERS = ("作業員コード", "氏名", "部署", "担当業務", "拠点", "スタッフ種類")
CALENDAR_HEADERS = ("日付", "区分", "曜日", "備考")
MENU_PERIOD_HEADERS = ("ID", "メニュー", "期間の名前", "開始日", "終了日", "有効フラグ", "チラシファイルID", "チラシファイル名",
                       "更新日時", "更新者")
TOKUBEN_HEADERS = ("ID", "日付", "名前", "価格", "有効フラグ", "チラシファイルID", "チラシファイル名", "更新日時", "更新者")
ADMIN_USER_HEADERS = ("メールアドレス", "名前", "有効フラグ")
ADMIN_LOG_HEADERS = ("日時", "ユーザー", "内容")
OPERATION_LOG_HEADERS = ("日時", "ユーザー", "アクション", "作業員コード", "日付", "注文状態", "配達拠点")
NOTICE_HEADERS = ("種別", "内容", "有効期限", "有効フラグ")
MAIL_RECIPIENT_HEADERS = ("名前", "メールアドレス", "有効フラグ")
CONFIG_HEADERS = ("キー", "値")

# ===== カレンダー区分 =====
CALENDAR_TYPE_HOLIDAY = "休日"
CALENDAR_TYPE_WORK_SAT = "出勤土曜"
CALENDAR_TYPE_NATIONAL = "祝日"

# ===== 注文状態 =====
ORDER_NONE = ""
ORDER_BENTO = "bento"
ORDER_OKAZU = "okazu"
ORDER_MEN = "men"
ORDER_DON = "don"
ORDER_TOKU = "toku"

# ===== メニュー定義（Config.gs MENU_DEFS。api_bootstrap の menus にそのまま返す。並びも同じ） =====
MENU_DEFS: tuple[dict, ...] = (
    {"key": "bento", "label": "弁当", "sym": "○", "price": 450, "kind": "always"},
    {"key": "okazu", "label": "おかずのみ", "sym": "お", "price": 350, "kind": "always"},
    {"key": "men", "label": "麺", "sym": "麺", "price": 450, "kind": "period"},
    {"key": "don", "label": "丼", "sym": "丼", "price": 450, "kind": "period"},
    {"key": "toku", "label": "特弁", "sym": "特", "price": 0, "kind": "day"},
)
MENU_KEYS = tuple(m["key"] for m in MENU_DEFS)
EARLY_MENU_KEYS = ("men", "don", "toku")


def menu_defs() -> list[dict]:
    """MENU_DEFS の写し（呼び出し側が書き換えても元が変わらないように）。"""
    return [dict(m) for m in MENU_DEFS]


def get_menu_def(key: str) -> dict | None:
    for m in MENU_DEFS:
        if m["key"] == key:
            return dict(m)
    return None


# ===== 拠点・スタッフ種類 =====
LOCATION_SHIN = "新工場"
LOCATION_HONSHA = "本社工場"
STAFF_TYPE_OFFICE = "事務所"
STAFF_TYPE_FACTORY = "工場"

# ===== 業務ルール（Config.gs RULES） =====
DEADLINE_HOUR = 8
DEADLINE_MINUTE = 0
SATURDAY_DEADLINE_HOUR = 15
SATURDAY_DEADLINE_MINUTE = 0
EARLY_DEADLINE_HOUR = 8
RESERVATION_WINDOW_DAYS = 14
MONTH_START_DAY = 16

# ===== チラシ =====
FLYER_FOLDER_NAME = "お弁当チラシ"
FLYER_MAX_BYTES = 10 * 1024 * 1024

# ===== お知らせの初期値（Config.gs DEFAULT_NOTICE・DEFAULT_WARNING） =====
DEFAULT_NOTICE = "【価格改定のお知らせ】2025/10/16注文分より、お弁当の価格が変わりました\n（従来：¥400 → 新価格：¥450 ※麺・丼も同価格）"
DEFAULT_WARNING = "※ 幕ノ内等は、このアプリケーションからはご注文いただけません。\nご希望の場合は、前日の15時までに総務までご連絡ください。"

# ===== エラー文（GAS と 1 字も変えない） =====
ERR_NOT_ADMIN = "総務設定を使う権限がありません。"  # MenuService.assertAdmin

# ===== kv（GAS のスクリプトのプロパティの代わり） =====
KV_FLYER_FOLDER_ID = "flyer_folder_id"
KV_SAT_SNAPSHOT_PREFIX = "sat_snapshot_"  # + 'yyyy-MM-dd'
# admin_users に初期の 2 人を入れた（または移行で入れた）印。あれば表が空でも入れ直さない
KV_ADMIN_USERS_SEEDED = "admin_users_seeded"

# ===== 土台 =====
JOB_STATES = ("pending", "running", "done", "skipped", "failed")

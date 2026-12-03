"""シートの行と DB の行（dict）の相互変換（担当 D）。

GAS 版のシート（src/Config.gs の *_HEADERS・SheetService.initSheets の見出し）の 11 タブを、そのまま読み書きする決まり。
DB には依存しない。DB へのつなぎ目は「表名 → dict（snake_case のキー）のリスト」。

GAS は列の位置で読む（getRange(2, 1, n, 列数)）。だから見出しは「左から決まりの並びどおり」かを照合する
（位置の照合。文字だけ合って並びが違うシートは止める）。決まりより右の列は読まず、報告に出す。

読み込み（シート → DB。移行ツール）:
  Sheets API の UNFORMATTED_VALUE（dateTimeRenderOption=SERIAL_NUMBER）と FORMATTED_VALUE を一緒に読む。
  - 日付・日時のセル（シリアル値）は**シートの時間帯の壁時計**として読み、日本時間に直す（罠 85）。
    日付の列は日本時間の yyyy-MM-dd（DB は date）。
  - 作業員コードは文字にする（数値のセル 1001 → '1001'。'1001.0' にしない）。
  - 有効フラグはシートの文字のまま（'ON'・'on'・'' など。判定は GAS と同じく使う側で trim＋大文字）。
  - 文字の列は GAS が読むときと同じく前後の空白を除く（admin_log の内容・app_config は除かない）。
  手元の xlsx（openpyxl の datetime）の値も受ける。

書き出し（DB → シート。services/sheets.export_all）:
  valueInputOption=RAW。GAS が書いている形に合わせる: 日付の列は 'yyyy-MM-dd' の文字（GAS は '@' 書式を付けて
  文字で書いている）、日時は日本時間の 'yyyy-MM-dd HH:mm:ss' の文字、価格は数、空は ''。
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone, tzinfo
from decimal import Decimal, InvalidOperation
from typing import Any, Optional

from app.timeutil import JST


class CodecError(ValueError):
    """シートの値が決まりに合わない（移行・書き出しを止めるべき）とき。"""


# 型の決まり:
#   text      文字（前後の空白を除く）。数値のセルは JS の String(number)。日付に化けたセルは yyyy-MM-dd にして警告
#   raw       文字（空白を除かない）。有効フラグ・admin_log の内容・app_config
#   code      作業員コード（text と同じ。数値のセルは '1001'）
#   date      日付（DB は date。空は None）。シリアル値と 'yyyy-MM-dd'・'yyyy/M/d' の文字
#   datetime  日時（DB は timestamptz。空は None）。シリアル値と 'yyyy-MM-dd HH:mm:ss' の文字（日本時間）
#   number    数（DB は Decimal。空は None）
@dataclass(frozen=True)
class TableSpec:
    table: str            # DB の表名
    sheet: str            # シートのタブ名
    columns: tuple        # DB の列（シートの列の並び）
    headers: tuple        # 1 行目の見出し（同じ並び）
    kinds: dict           # DB の列 → 型（無ければ text）
    order_key: Optional[str] = "seq"  # 行の順番を持つ DB の列（None は別の並び）

    def kind(self, column: str) -> str:
        return self.kinds.get(column, "text")

    @property
    def last_col(self) -> str:
        return _column_letter(len(self.columns) - 1)


def _spec(table: str, sheet: str, pairs: list, kinds: dict, order_key: Optional[str] = "seq") -> TableSpec:
    return TableSpec(table, sheet, tuple(c for c, _ in pairs), tuple(h for _, h in pairs), kinds, order_key)


# 見出しは Config.gs（RESERVATION_HEADERS・WORKER_HEADERS・CALENDAR_HEADERS・MENU_PERIOD_HEADERS・TOKUBEN_HEADERS・
# ADMIN_USER_HEADERS・ADMIN_LOG_HEADERS）と SheetService.initSheets（mail_recipients・notices・operation_log・app_config）
TABLES: dict[str, TableSpec] = {
    "reservations": _spec("reservations", "reservations", [
        ("worker_code", "作業員コード"), ("worker_name", "氏名"), ("dept", "部署"), ("staff_type", "スタッフ種類"),
        ("date", "日付"), ("order_state", "注文状態"), ("location", "配達拠点"), ("updated_at", "更新日時"),
        ("updated_by", "更新者"),
    ], {"worker_code": "code", "date": "date", "updated_at": "datetime"}),
    "workers": _spec("workers", "workers_cache", [
        ("code", "作業員コード"), ("name", "氏名"), ("dept", "部署"), ("task", "担当業務"), ("location", "拠点"),
        ("staff_type", "スタッフ種類"),
    ], {"code": "code"}),
    "calendar": _spec("calendar", "calendar_cache", [
        ("date", "日付"), ("type", "区分"), ("weekday", "曜日"), ("note", "備考"),
    ], {"date": "date"}, order_key=None),
    "menu_periods": _spec("menu_periods", "menu_periods", [
        ("id", "ID"), ("menu", "メニュー"), ("name", "期間の名前"), ("start_date", "開始日"), ("end_date", "終了日"),
        ("active", "有効フラグ"), ("flyer_file_id", "チラシファイルID"), ("flyer_file_name", "チラシファイル名"),
        ("updated_at", "更新日時"), ("updated_by", "更新者"),
    ], {"start_date": "date", "end_date": "date", "active": "raw", "updated_at": "datetime"}),
    "tokuben": _spec("tokuben", "tokuben", [
        ("id", "ID"), ("date", "日付"), ("name", "名前"), ("price", "価格"), ("active", "有効フラグ"),
        ("flyer_file_id", "チラシファイルID"), ("flyer_file_name", "チラシファイル名"), ("updated_at", "更新日時"),
        ("updated_by", "更新者"),
    ], {"date": "date", "price": "number", "active": "raw", "updated_at": "datetime"}),
    "admin_users": _spec("admin_users", "admin_users", [
        ("email", "メールアドレス"), ("name", "名前"), ("active", "有効フラグ"),
    ], {"active": "raw"}),
    "admin_log": _spec("admin_log", "admin_log", [
        ("at", "日時"), ("user_email", "ユーザー"), ("text", "内容"),
    ], {"at": "datetime", "text": "raw"}),
    "operation_log": _spec("operation_log", "operation_log", [
        ("at", "日時"), ("user_email", "ユーザー"), ("action", "アクション"), ("worker_code", "作業員コード"),
        ("date", "日付"), ("order_state", "注文状態"), ("location", "配達拠点"),
    ], {"at": "datetime", "worker_code": "code", "date": "date"}),
    "notices": _spec("notices", "notices", [
        ("type", "種別"), ("content", "内容"), ("expires", "有効期限"), ("active", "有効フラグ"),
    ], {"expires": "date", "active": "raw"}),
    "mail_recipients": _spec("mail_recipients", "mail_recipients", [
        ("name", "名前"), ("email", "メールアドレス"), ("active", "有効フラグ"),
    ], {"active": "raw"}),
    "app_config": _spec("app_config", "app_config", [
        ("key", "キー"), ("value", "値"),
    ], {"key": "raw", "value": "raw"}),
}

# 移行・書き出しの順番（models.SHEET_TABLES と同じ）
TABLE_ORDER = (
    "reservations", "workers", "calendar", "menu_periods", "tokuben", "admin_users", "admin_log",
    "operation_log", "notices", "mail_recipients", "app_config",
)


def _column_letter(index: int) -> str:
    letters = ""
    n = index + 1
    while n:
        n, rest = divmod(n - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


# ===== 値の小道具 =====

def js_number_string(value: float | int) -> str:
    """JS の String(number) と同じ文字（1001.0 → '1001'、1.5 → '1.5'）。"""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, int):
        return str(value)
    if math.isnan(value):
        return "NaN"
    if math.isinf(value):
        return "Infinity" if value > 0 else "-Infinity"
    if value.is_integer() and abs(value) < 1e21:
        return str(int(value))
    return repr(value)


def js_string(value: Any) -> str:
    """JS の String(value)（None → ''、True → 'true'、1001.0 → '1001'）。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (int, float)):
        return js_number_string(value)
    if isinstance(value, Decimal):
        return decimal_string(value)
    return str(value)


def decimal_string(value: Optional[Decimal]) -> str:
    if value is None:
        return ""
    if value == value.to_integral_value():
        return str(int(value))
    return format(value.normalize(), "f")


def is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def row_is_empty(row: list) -> bool:
    return all(is_blank(v) for v in row)


def is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def serial_to_datetime(serial: float, sheet_tz: tzinfo) -> datetime:
    """シートのシリアル値（1899-12-30 起点の日数。シートの時間帯の壁時計）→ 日本時間。"""
    seconds = round(float(serial) * 86400)
    naive = datetime(1899, 12, 30) + timedelta(seconds=seconds)
    return naive.replace(tzinfo=sheet_tz).astimezone(JST)


_YMD = re.compile(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$")
_DT = re.compile(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$")
_DATE_DISPLAY = re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}|^\d{1,2}/\d{1,2}(/\d{2,4})?(\s|$)|^\d{4}年\d{1,2}月\d{1,2}日")


def looks_like_date_display(formatted: Any) -> bool:
    """FORMATTED_VALUE の文字が日付の表示か（日付のセルを見分ける）。"""
    return isinstance(formatted, str) and bool(_DATE_DISPLAY.match(formatted.strip()))


def parse_ymd_text(text: str) -> Optional[date]:
    """'yyyy-MM-dd'・'yyyy/M/d'（MenuService._toYmd と同じ形）→ date。読めなければ None。"""
    m = _YMD.match(text.strip())
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def parse_datetime_text(text: str) -> Optional[datetime]:
    """'yyyy-MM-dd HH:mm:ss'（GAS の formatDateTime。日本時間）→ 日本時間の datetime。時刻が無ければ 0 時。"""
    m = _DT.match(text.strip())
    if not m:
        return None
    y, mo, d, hh, mi, ss = m.groups()
    try:
        return datetime(int(y), int(mo), int(d), int(hh or 0), int(mi or 0), int(ss or 0), tzinfo=JST)
    except ValueError:
        return None


def format_date(value: Any) -> str:
    """DB の日付 → 'yyyy-MM-dd'。空は ''。"""
    if value is None or value == "":
        return ""
    if isinstance(value, datetime):
        return _as_jst(value).strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    raise CodecError(f"日付ではない値です: {value!r}")


def _as_jst(value: datetime) -> datetime:
    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)
    return value.astimezone(JST)


def format_datetime(value: Any) -> str:
    """DB の日時 → 日本時間の 'yyyy-MM-dd HH:mm:ss'（GAS の formatDateTime）。空は ''。時差の無い値は UTC。"""
    if value is None or value == "":
        return ""
    if isinstance(value, datetime):
        return _as_jst(value).strftime("%Y-%m-%d %H:%M:%S")
    raise CodecError(f"日時ではない値です: {value!r}")


def _to_decimal(value: Any, where: str) -> Optional[Decimal]:
    if is_blank(value):
        return None
    if isinstance(value, bool):
        raise CodecError(f"{where}: 数の欄に真偽値があります: {value!r}")
    if isinstance(value, (int, Decimal)):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(repr(value))
    try:
        number = Decimal(str(value).strip().replace(",", ""))
    except InvalidOperation as error:
        raise CodecError(f"{where}: 数として読めません: {value!r}") from error
    if not number.is_finite():
        raise CodecError(f"{where}: 数として読めません: {value!r}")
    return number


def number_cell(value: Any) -> Any:
    """DB の数 → シートに書く数（int か float）。空は ''。"""
    if value is None or value == "":
        return ""
    number = value if isinstance(value, Decimal) else Decimal(str(value))
    if number == number.to_integral_value():
        return int(number)
    return float(number)


# ===== 読み込み（シート → DB） =====

@dataclass
class DecodeContext:
    sheet_tz: tzinfo = JST
    warnings: list = field(default_factory=list)


def _cell_moment(value: Any, ctx: DecodeContext) -> Optional[datetime]:
    """日付・日時のセルの値（シリアル値・xlsx の datetime）→ 日本時間。文字なら None。"""
    if isinstance(value, datetime):  # xlsx（シートの時間帯の壁時計）
        return (value if value.tzinfo else value.replace(tzinfo=ctx.sheet_tz)).astimezone(JST)
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day, tzinfo=ctx.sheet_tz).astimezone(JST)
    if is_number(value):
        return serial_to_datetime(value, ctx.sheet_tz)
    return None


# 人が自由に書く・記録だけの列。日付・日時として読めない文字があっても移行・読み込みを止めず、警告を出して空にする
# （予約・期間・特弁などの業務の日付は今までどおり止める）。
LENIENT_COLUMNS = frozenset({
    ("notices", "expires"),
    ("operation_log", "at"), ("operation_log", "date"),
    ("admin_log", "at"),
})
# GAS の「期限切れ」と同じにするための過去の日付（下の _lenient_notice_expires）
NOTICE_EXPIRED_DATE = date(1900, 1, 1)


def _lenient_notice_expires(text: str, where: str, ctx: DecodeContext) -> Optional[date]:
    """お知らせの有効期限で日付として読めない文字。

    GAS（SheetService.getNotice, src/SheetService.gs:236）は文字のまま `expire && expire < today` で比べる。
    '当面' のように数字で始まらない文字は 'yyyy-MM-dd' より常に大きく「期限なし」と同じになる → None。
    '12月末' のように今日の文字より小さいものは GAS では「期限切れ」で出ない → 過去の日付（出さない）。
    """
    from app.timeutil import today_str

    if text < today_str():
        ctx.warnings.append(f"{where}: 日付として読めない文字 {text!r}（GAS では期限切れの扱い）を "
                            f"{NOTICE_EXPIRED_DATE:%Y-%m-%d} にしました")
        return NOTICE_EXPIRED_DATE
    ctx.warnings.append(f"{where}: 日付として読めない文字 {text!r}（GAS では期限なしの扱い）を空にしました")
    return None


def decode_value(spec: TableSpec, column: str, value: Any, formatted: Any, row_no: int,
                 ctx: DecodeContext) -> Any:
    kind = spec.kind(column)
    where = f"{spec.sheet} {row_no}行目 {spec.headers[spec.columns.index(column)]}"

    if kind == "date":
        if is_blank(value):
            return None
        moment = _cell_moment(value, ctx)
        if moment is not None:
            return moment.date()
        text = str(value).strip()
        parsed = parse_ymd_text(text)
        if parsed is None and (spec.table, column) == ("notices", "expires"):
            return _lenient_notice_expires(text, where, ctx)
        if parsed is None and (spec.table, column) in LENIENT_COLUMNS:
            ctx.warnings.append(f"{where}: 日付として読めない文字 {text!r} を空にしました")
            return None
        if parsed is None:
            raise CodecError(f"{where}: 日付として読めません: {value!r}")
        if parsed.strftime("%Y-%m-%d") != text:
            ctx.warnings.append(f"{where}: 日付の文字 {text!r} を {parsed:%Y-%m-%d} にそろえました")
        return parsed

    if kind == "datetime":
        if is_blank(value):
            return None
        moment = _cell_moment(value, ctx)
        if moment is not None:
            return moment
        parsed = parse_datetime_text(str(value))
        if parsed is None and (spec.table, column) in LENIENT_COLUMNS:
            ctx.warnings.append(f"{where}: 日時として読めない文字 {str(value).strip()!r} を空にしました")
            return None
        if parsed is None:
            raise CodecError(f"{where}: 日時として読めません: {value!r}")
        return parsed

    if kind == "number":
        return _to_decimal(value, where)

    # 文字の列
    if isinstance(value, (datetime, date)) or (is_number(value) and looks_like_date_display(formatted)):
        moment = _cell_moment(value, ctx)
        text = moment.strftime("%Y-%m-%d")
        ctx.warnings.append(f"{where}: 日付のセル（表示「{js_string(formatted)}」）を文字 {text} にしました")
        return text
    text = js_string(value)
    return text if kind == "raw" else text.strip()


def sheet_row_to_db(table: str, row: list, formatted_row: Optional[list] = None, row_no: int = 0,
                    ctx: Optional[DecodeContext] = None) -> dict:
    """シートの 1 行（決まりの列の並び）→ DB 用の dict（snake_case のキー）。"""
    spec = TABLES[table]
    ctx = ctx or DecodeContext()
    result = {}
    for index, column in enumerate(spec.columns):
        value = row[index] if index < len(row) else ""
        formatted = formatted_row[index] if formatted_row is not None and index < len(formatted_row) else None
        result[column] = decode_value(spec, column, value, formatted, row_no, ctx)
    return result


@dataclass
class TableRead:
    table: str
    rows: list                 # DB 用の dict（シートの行の順。seq は 1 始まりの順番）
    row_numbers: list          # 各行のシートの行番号（2 始まり）
    extra_headers: list        # 決まりより右の見出し（移さない）
    warnings: list = field(default_factory=list)
    skipped_empty_rows: int = 0


def header_problem(spec: TableSpec, header_row: list) -> Optional[str]:
    """1 行目の左から決まりの見出しの並びか。違えば理由の文、合えば None。"""
    got = [js_string(h).strip() for h in list(header_row)[:len(spec.headers)]]
    got += [""] * (len(spec.headers) - len(got))
    if got == list(spec.headers):
        return None
    return (f"{spec.sheet}: 見出しの並びが決まりと違います（決まり: {' | '.join(spec.headers)} ／ "
            f"シート: {' | '.join(got)}）")


def decode_table(table: str, values: list, formatted: Optional[list] = None,
                 sheet_tz: tzinfo = JST) -> TableRead:
    """1 行目が見出しの 2 次元配列（API・xlsx 共通）→ DB 用の dict のリスト。見出しが違えば止める。"""
    spec = TABLES[table]
    if not values:
        raise CodecError(f"{spec.sheet}: 見出しの行がありません。")
    problem = header_problem(spec, values[0])
    if problem:
        raise CodecError(problem)
    extra = [js_string(h).strip() for h in list(values[0])[len(spec.headers):] if js_string(h).strip()]
    ctx = DecodeContext(sheet_tz=sheet_tz)
    width = len(spec.columns)
    rows, numbers, skipped = [], [], 0
    for offset, raw in enumerate(values[1:]):
        row_no = offset + 2
        aligned = (list(raw) + [""] * width)[:width]
        if row_is_empty(aligned):
            skipped += 1
            continue
        fmt_aligned = None
        if formatted is not None:
            fraw = formatted[offset + 1] if offset + 1 < len(formatted) else []
            fmt_aligned = (list(fraw) + [""] * width)[:width]
        record = sheet_row_to_db(table, aligned, fmt_aligned, row_no, ctx)
        if spec.order_key:
            record[spec.order_key] = len(rows) + 1
        rows.append(record)
        numbers.append(row_no)
    return TableRead(table, rows, numbers, extra, ctx.warnings, skipped)


# ===== 書き出し（DB → シート、valueInputOption=RAW） =====

def encode_value(spec: TableSpec, column: str, value: Any) -> Any:
    kind = spec.kind(column)
    if kind == "date":
        return format_date(value)
    if kind == "datetime":
        return format_datetime(value)
    if kind == "number":
        return number_cell(value)
    return js_string(value)


def db_to_sheet_row(table: str, record: dict) -> list:
    """DB の dict（snake_case のキー）→ シートに RAW で書く 1 行（決まりの列の並び）。"""
    spec = TABLES[table]
    return [encode_value(spec, column, record.get(column)) for column in spec.columns]

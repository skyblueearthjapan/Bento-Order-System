"""値の変換 services.sheet_codec（担当 D）。"""
from datetime import date, datetime
from decimal import Decimal
from zoneinfo import ZoneInfo

import pytest

from app.services import sheet_codec as codec
from app.timeutil import JST

from fake_sheets import serial

GMT = ZoneInfo("GMT")


def head(table):
    return list(codec.TABLES[table].headers)


def test_headers_match_config_gs():
    assert head("reservations") == ["作業員コード", "氏名", "部署", "スタッフ種類", "日付", "注文状態", "配達拠点",
                                    "更新日時", "更新者"]
    assert head("workers") == ["作業員コード", "氏名", "部署", "担当業務", "拠点", "スタッフ種類"]
    assert head("calendar") == ["日付", "区分", "曜日", "備考"]
    assert head("menu_periods") == ["ID", "メニュー", "期間の名前", "開始日", "終了日", "有効フラグ", "チラシファイルID",
                                    "チラシファイル名", "更新日時", "更新者"]
    assert head("tokuben") == ["ID", "日付", "名前", "価格", "有効フラグ", "チラシファイルID", "チラシファイル名",
                               "更新日時", "更新者"]
    assert head("admin_users") == ["メールアドレス", "名前", "有効フラグ"]
    assert head("admin_log") == ["日時", "ユーザー", "内容"]
    assert head("operation_log") == ["日時", "ユーザー", "アクション", "作業員コード", "日付", "注文状態", "配達拠点"]
    assert head("notices") == ["種別", "内容", "有効期限", "有効フラグ"]
    assert head("mail_recipients") == ["名前", "メールアドレス", "有効フラグ"]
    assert head("app_config") == ["キー", "値"]
    assert {codec.TABLES[t].sheet for t in codec.TABLE_ORDER} >= {"workers_cache", "calendar_cache"}


def test_date_serial_and_text_mix_in_jst_sheet():
    values = [head("reservations"),
              [1001, "山田", "", "", serial("2026-12-07"), "bento", "", serial("2026-12-03 07:59:59"), ""],
              ["1002", "鈴木", "", "", "2026-12-08", "okazu", "", "2026-12-03 08:00:00", ""],
              [1001.0, "山田", "", "", "2026/1/5", "men", "", "", ""]]
    read = codec.decode_table("reservations", values)
    a, b, c = read.rows
    assert a["worker_code"] == "1001" and a["date"] == date(2026, 12, 7)
    assert a["updated_at"] == datetime(2026, 12, 3, 7, 59, 59, tzinfo=JST)
    assert b["worker_code"] == "1002" and b["date"] == date(2026, 12, 8)
    assert b["updated_at"] == datetime(2026, 12, 3, 8, 0, 0, tzinfo=JST)
    assert c["worker_code"] == "1001" and c["date"] == date(2026, 1, 5) and c["updated_at"] is None
    assert [r["seq"] for r in read.rows] == [1, 2, 3]
    assert any("2026/1/5" in w for w in read.warnings)


def test_gmt_sheet_date_written_as_jst_midnight_is_not_a_day_early():
    # GAS が JST 0 時の Date を書いたセルは、GMT のシートでは前日 15:00（シリアル値の端数 .625）になる（罠 85）
    cell = serial("2026-12-06 15:00:00")
    assert codec.serial_to_datetime(cell, GMT) == datetime(2026, 12, 7, 0, 0, tzinfo=JST)
    values = [head("calendar"), [cell, "休日", "月", ""]]
    read = codec.decode_table("calendar", values, sheet_tz=GMT)
    assert read.rows[0]["date"] == date(2026, 12, 7)
    # 同じ値を日本時間のシートとして読めば前日（シートの時間帯で読む必要がある）
    assert codec.decode_table("calendar", values).rows[0]["date"] == date(2026, 12, 6)


def test_numeric_code_and_text_columns():
    values = [head("workers"), [1001.0, " 山田 ", "製造部", 12, "新工場", "工場"], ["0042", "佐藤", "", "", "", ""]]
    rows = codec.decode_table("workers", values).rows
    assert rows[0]["code"] == "1001" and rows[0]["name"] == "山田" and rows[0]["task"] == "12"
    assert rows[1]["code"] == "0042"
    assert codec.js_string(1001.0) == "1001" and codec.js_string(1.5) == "1.5" and codec.js_string(True) == "true"


def test_flags_stay_as_text():
    values = [head("admin_users"), ["a@x", "A", "on"], ["b@x", "B", " ON "], ["c@x", "C", ""], ["d@x", "D", True]]
    assert [r["active"] for r in codec.decode_table("admin_users", values).rows] == ["on", " ON ", "", "true"]


def test_price_number_and_bad_values_stop():
    values = [head("tokuben"), ["T1", "2026-12-10", "カツ", 600, "ON", "", "", "", ""],
              ["T2", "2026-12-11", "エビ", "", "ON", "", "", "", ""]]
    rows = codec.decode_table("tokuben", values).rows
    assert rows[0]["price"] == Decimal(600) and rows[1]["price"] is None
    with pytest.raises(codec.CodecError, match="数として読めません"):
        codec.decode_table("tokuben", [head("tokuben"), ["T1", "2026-12-10", "カツ", "六百", "ON"]])
    with pytest.raises(codec.CodecError, match="日付として読めません"):
        codec.decode_table("calendar", [head("calendar"), ["12月7日", "休日", "", ""]])
    with pytest.raises(codec.CodecError, match="日時として読めません"):
        codec.decode_table("reservations", [head("reservations"),
                                            ["1001", "山田", "", "", "2026-12-07", "bento", "", "きのう", ""]])


def test_free_text_in_log_dates_becomes_empty_with_warning():
    # 記録だけの日付・日時の列は、読めない文字があっても止めずに空（None）にして警告に出す
    op = codec.decode_table("operation_log", [head("operation_log"),
                                              ["きのう", "a@x", "upsert", "1001", "不明", "bento", ""]])
    assert (op.rows[0]["at"], op.rows[0]["date"]) == (None, None)
    assert len(op.warnings) == 2 and all("空にしました" in w for w in op.warnings)
    log = codec.decode_table("admin_log", [head("admin_log"), ["きのう", "a", "b"]])
    assert log.rows[0]["at"] is None and log.warnings


def test_notice_expires_free_text_matches_gas_string_compare(monkeypatch):
    # GAS は期限を文字のまま `expire < today` で比べる（SheetService.gs:236）。同じ結果になる値にする
    monkeypatch.setattr("app.timeutil.today_str", lambda: "2026-12-03")
    rows = codec.decode_table("notices", [head("notices"),
                                          ["notice", "a", "当面", "ON"],         # '当' > '2' → 期限なし
                                          ["notice", "b", "12月末", "ON"],       # '1' < '2' → GAS では期限切れ
                                          ["warning", "c", "2026-12-31", "ON"]])
    assert [r["expires"] for r in rows.rows] == [None, codec.NOTICE_EXPIRED_DATE, date(2026, 12, 31)]
    assert "期限なし" in rows.warnings[0] and "期限切れ" in rows.warnings[1]


def test_date_cell_in_text_column_becomes_ymd_with_warning():
    cell = serial("2026-03-08")
    read = codec.decode_table("calendar", [head("calendar"), ["2026-12-07", "休日", "", cell]],
                              formatted=[head("calendar"), ["2026-12-07", "休日", "", cell.display]])
    assert read.rows[0]["note"] == "2026-03-08"
    assert any("日付のセル" in w for w in read.warnings)


def test_headers_checked_by_position_and_extra_columns_reported():
    bad = head("calendar")
    bad[1], bad[2] = bad[2], bad[1]
    with pytest.raises(codec.CodecError, match="見出しの並び"):
        codec.decode_table("calendar", [bad])
    read = codec.decode_table("calendar", [head("calendar") + ["メモ"], ["2026-12-07", "休日", "", "", "x"], ["", ""]])
    assert read.extra_headers == ["メモ"] and read.skipped_empty_rows == 1 and len(read.rows) == 1


def test_encode_matches_what_gas_writes():
    rec = {"worker_code": "1001", "worker_name": "山田", "dept": "製造部", "staff_type": "工場",
           "date": date(2026, 12, 7), "order_state": "bento", "location": "新工場",
           "updated_at": datetime(2026, 12, 2, 23, 0, tzinfo=ZoneInfo("UTC")), "updated_by": "a@x", "seq": 5}
    assert codec.db_to_sheet_row("reservations", rec) == [
        "1001", "山田", "製造部", "工場", "2026-12-07", "bento", "新工場", "2026-12-03 08:00:00", "a@x"]
    toku = {"id": "T1", "date": date(2026, 12, 10), "name": "カツ", "price": Decimal("600.0000"), "active": "on",
            "flyer_file_id": "", "flyer_file_name": "", "updated_at": None, "updated_by": ""}
    assert codec.db_to_sheet_row("tokuben", toku) == ["T1", "2026-12-10", "カツ", 600, "on", "", "", "", ""]
    notice = {"type": "notice", "content": "x", "expires": None, "active": "ON"}
    assert codec.db_to_sheet_row("notices", notice) == ["notice", "x", "", "ON"]


def test_round_trip_keeps_values():
    values = [head("menu_periods"),
              ["P1", "men", "冬", serial("2026-12-01"), "2026-12-31", "on", "f", "f.pdf",
               serial("2026-11-30 10:00:00"), "a@x"]]
    rec = codec.decode_table("menu_periods", values).rows[0]
    assert codec.db_to_sheet_row("menu_periods", rec) == [
        "P1", "men", "冬", "2026-12-01", "2026-12-31", "on", "f", "f.pdf", "2026-11-30 10:00:00", "a@x"]

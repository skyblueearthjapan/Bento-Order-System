"""本番スプレッドシート → DB の移行（スプレッドシートは読むだけ。担当 D）。

移す 11 タブ: reservations・workers_cache・calendar_cache・menu_periods・tokuben・admin_users・admin_log・
operation_log・notices・mail_recipients・app_config（DB の同じ名前の表。workers_cache → workers、calendar_cache → calendar）。
スクリプトのプロパティは移さない（flyer_folder_id はチラシの保存のときにフォルダ名で探す。sat_snapshot_* は
金曜 8:00〜15:00 に切り替えなければ要らない。計画書 5 章）。

使い方（VPS。tools はイメージに入っていないので付けて動かす。--source sheets は DB の委任トークンで読む）:
  cd /opt/bento
  docker compose run --rm --no-deps -e PYTHONPATH=/app -v /opt/bento/tools:/app/tools:ro api \
      python tools/migrate_from_sheets.py --source sheets --dry-run --report-out /tmp/report.json
  docker compose run --rm --no-deps -e PYTHONPATH=/app -v /opt/bento/tools:/app/tools:ro api \
      python tools/migrate_from_sheets.py --source sheets --snapshot-out /tmp/snapshot.json --report-out /tmp/report.json
  （報告を手元に残すなら -v /opt/bento/migration:/out を足して --report-out /out/report.json）
手元の試験（xlsx はファイル → ダウンロード → xlsx。本番 ID の照合は sheets のときだけ）:
  python tools/migrate_from_sheets.py --source xlsx --file data.xlsx --dry-run
  python tools/migrate_from_sheets.py --source xlsx --file data.xlsx --database-url sqlite:///t.db

安全の決まり:
  - --source sheets の読み込み元は本番データのシート（config.PROD_SPREADSHEET_ID_FIXED）だけ。外部マスタとほかの ID は止める。
  - 見出しは左から決まり（Config.gs）の並びと同じか照合する（GAS は列の位置で読む）。違えば止める。右の余分な列は報告。
  - 読めない日付・日時・数は止める。期間・特弁の ID の重なりは止める。
  - GAS が読まない行（予約のコードか日付が空、期間・特弁の ID が空）は除き、報告（excludedRows）に出す。
  - 予約の (作業員コード, 日付) の重なりは、更新日時が新しい行を残し（同じなら上の行）、除いた行を報告に出す。
  - カレンダーの同じ日付は後の行を残す（MenuService.getCalendarMap と同じ）。除いた行を報告に出す。
  - 移行先の 11 表のどれかに行があれば止める（消してから書く機能は作らない）。1 トランザクションで入れる。
  - reservations か workers が 0 行なら止める（--dry-run でも）。
  - 入れた後に DB から読み直し、件数（タブごと・予約の状態別・日付別）と行の中身を照合する。
終了コード: 0＝成功、2＝止めた（DB に何も入れていない）、1＝入れた後の照合が合わない。
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from collections import Counter
from decimal import Decimal
from pathlib import Path
from typing import Any, Optional

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "api"))

from app.config import MASTER_SOURCE_SPREADSHEET_ID_FIXED, PROD_SPREADSHEET_ID_FIXED  # noqa: E402
from app.services import sheet_codec as codec  # noqa: E402
from app.services.sheets import SheetsError  # noqa: E402

TABLES = codec.TABLE_ORDER
PRIMARY = ("reservations", "workers")


class MigrationStop(RuntimeError):
    """移行を止める理由（安全装置）。"""


# ===== 読み込み元 =====

def check_source_id(spreadsheet_id: str) -> None:
    if spreadsheet_id == MASTER_SOURCE_SPREADSHEET_ID_FIXED:
        raise MigrationStop("外部マスタは移行元にできません（作業員・カレンダーは worker の syncAll が同期します）。")
    if spreadsheet_id != PROD_SPREADSHEET_ID_FIXED:
        raise MigrationStop(f"移行元が本番データのシートの ID ではありません: {spreadsheet_id}")


def read_from_sheets(spreadsheet_id: str, api: Any) -> dict:
    """本番データのシートを読む（読むだけ）。api は SheetsApi。"""
    from app.services.sheets import read_tables

    check_source_id(spreadsheet_id)
    return read_tables(api, spreadsheet_id)


def read_from_xlsx(path: str) -> dict:
    """手元の試験用。xlsx の日時は日本時間の壁時計として読む。"""
    import openpyxl

    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    result: dict = {"_timeZone": "xlsx"}
    for table in TABLES:
        sheet = codec.TABLES[table].sheet
        if sheet not in book.sheetnames:
            raise MigrationStop(f"タブ「{sheet}」がありません: {path}")
        values = [[("" if v is None else v) for v in row] for row in book[sheet].iter_rows(values_only=True)]
        result[table] = codec.decode_table(table, values)
    return result


# ===== 確かめと集計 =====

def _excluded(table: str, row_no: int, reason: str, record: dict) -> dict:
    return {"sheet": codec.TABLES[table].sheet, "row": row_no, "reason": reason,
            "values": codec.db_to_sheet_row(table, record)}


def _dedupe_reservations(rows: list, numbers: list, excluded: list) -> list:
    """(作業員コード, 日付) の重なり: 更新日時が新しい行を残す（同じ・空なら上の行）。残す行はその行の位置のまま。"""
    best: dict = {}
    for i, r in enumerate(rows):
        key = (r["worker_code"], r["date"])
        if key not in best:
            best[key] = i
            continue
        cur = rows[best[key]]
        newer = r["updated_at"] is not None and (cur["updated_at"] is None or r["updated_at"] > cur["updated_at"])
        if newer:
            best[key] = i
    keep = set(best.values())
    for i, r in enumerate(rows):
        if i not in keep:
            winner = best[(r["worker_code"], r["date"])]
            excluded.append(_excluded("reservations", numbers[i],
                                      f"作業員コード＋日付が {numbers[winner]} 行目と重なる（更新日時が新しい方を残す）", r))
    return [r for i, r in enumerate(rows) if i in keep]


def prepare(reads: dict) -> dict:
    """読んだ表を確かめ、移す行と報告の材料を作る。止める理由があれば MigrationStop。"""
    empty = [codec.TABLES[t].sheet for t in PRIMARY if not reads[t].rows]
    if empty:
        raise MigrationStop(f"{'・'.join(empty)} が 0 行です（空のシートを移しません）。")
    tables: dict = {}
    excluded: list = []
    warnings = [w for t in TABLES for w in reads[t].warnings]
    tz = reads.get("_timeZone", "")
    if tz not in ("Asia/Tokyo", "Japan", "xlsx"):
        warnings.append(f"シートの時間帯が {tz!r} です。日付は JST に直して読みましたが、GAS が文字で書いた日時"
                        "（更新日時・ログの日時）はシートの時間帯で解釈されているため、時刻がずれている見込みがあります。")

    for table in TABLES:
        read = reads[table]
        rows, numbers = list(read.rows), list(read.row_numbers)
        if table == "reservations":
            keep = [i for i, r in enumerate(rows) if r["worker_code"] and r["date"] is not None]
            for i in set(range(len(rows))) - set(keep):
                excluded.append(_excluded(table, numbers[i], "作業員コードか日付が空（GAS も読まない行）", rows[i]))
            rows, numbers = [rows[i] for i in keep], [numbers[i] for i in keep]
            rows = _dedupe_reservations(rows, numbers, excluded)
        elif table in ("menu_periods", "tokuben"):
            keep = [i for i, r in enumerate(rows) if r["id"]]
            for i in set(range(len(rows))) - set(keep):
                excluded.append(_excluded(table, numbers[i], "ID が空（GAS も読まない行）", rows[i]))
            rows, numbers = [rows[i] for i in keep], [numbers[i] for i in keep]
            dup = sorted(k for k, n in Counter(r["id"] for r in rows).items() if n > 1)
            if dup:
                raise MigrationStop(f"{codec.TABLES[table].sheet}: 同じ ID が重なっています: {', '.join(dup[:20])}")
        elif table == "calendar":
            last = {r["date"]: i for i, r in enumerate(rows)}
            for i, r in enumerate(rows):
                if last[r["date"]] != i:
                    excluded.append(_excluded(table, numbers[i],
                                              f"日付が {numbers[last[r['date']]]} 行目と重なる（後の行を残す）", r))
            rows = sorted((rows[i] for i in sorted(set(last.values()))), key=lambda r: r["date"])
        spec = codec.TABLES[table]
        if spec.order_key:
            rows = [dict(r, **{spec.order_key: n}) for n, r in enumerate(rows, start=1)]
        tables[table] = rows

    empty = [codec.TABLES[t].sheet for t in PRIMARY if not tables[t]]
    if empty:
        raise MigrationStop(f"{'・'.join(empty)} が除いた後に 0 行です（空のシートを移しません）。")
    sheet_order = {codec.TABLES[t].sheet: i for i, t in enumerate(TABLES)}
    excluded.sort(key=lambda e: (sheet_order[e["sheet"]], e["row"]))
    return {"tables": tables, "excluded": excluded, "warnings": warnings}


def summarize(tables: dict) -> dict:
    """照合の項目（計画書 5 章）。シートから読んだ行と、DB から読み直した行の両方に同じ関数を使う。"""
    res = tables["reservations"]
    return {
        "counts": {t: len(tables[t]) for t in TABLES},
        "reservationsByState": dict(sorted(Counter(r["order_state"] for r in res).items())),
        "reservationsByDate": dict(sorted(Counter(codec.format_date(r["date"]) for r in res).items())),
        "reservationsByLocation": dict(sorted(Counter(r["location"] for r in res).items())),
    }


def _ordered_rows(table: str, rows: list) -> list:
    """行の中身の照合用（シートに書き出す形と並び）。"""
    spec = codec.TABLES[table]
    key = (lambda r: r[spec.order_key]) if spec.order_key else (lambda r: r["date"])
    return [codec.db_to_sheet_row(table, r) for r in sorted(rows, key=key)]


def snapshot(tables: dict) -> dict:
    """新しいアプリの画面と見比べるための控え。予約は GAS の getReservationsInRange と同じ形。"""
    return {
        "counts": {t: len(tables[t]) for t in TABLES},
        "reservations": [
            {"workerCode": r["worker_code"], "workerName": r["worker_name"], "dept": r["dept"],
             "staffType": r["staff_type"], "date": codec.format_date(r["date"]), "orderState": r["order_state"],
             "location": r["location"], "updatedAt": codec.format_datetime(r["updated_at"]),
             "updatedBy": r["updated_by"]}
            for r in tables["reservations"]
        ],
    }


# ===== DB への書き込み =====

def _metadata_tables() -> dict:
    from app import models  # noqa: F401 - すべての表を読み込む
    from app.db import Base

    return {t: Base.metadata.tables[t] for t in TABLES}


def insert_tables(engine: Any, tables: dict) -> None:
    """11 表を 1 つのトランザクションで入れる。どれかに行があれば止める。"""
    from sqlalchemy import func, select

    targets = _metadata_tables()
    with engine.begin() as conn:
        counts = {t: conn.execute(select(func.count()).select_from(targets[t])).scalar_one() for t in targets}
        not_empty = {t: n for t, n in counts.items() if n}
        if not_empty:
            raise MigrationStop("移行先の DB が空ではありません（消してから書く道具は作りません）: "
                                + ", ".join(f"{t}={n}" for t, n in not_empty.items()))
        for table in TABLES:
            if tables[table]:
                conn.execute(targets[table].insert(), tables[table])
        mark_admin_users_seeded(conn)
        advance_sequences(conn, targets)


def mark_admin_users_seeded(conn: Any) -> None:
    """admin_users を移したので、api が初期の 2 人を入れないよう kv に印を立てる（シートが 0 行でも入れ直さない）。"""
    from sqlalchemy import delete

    from app import models
    from app.constants import KV_ADMIN_USERS_SEEDED
    from app.timeutil import now_jst, now_utc

    kv = models.KeyValue.__table__
    conn.execute(delete(kv).where(kv.c.key == KV_ADMIN_USERS_SEEDED))
    conn.execute(kv.insert(), {"key": KV_ADMIN_USERS_SEEDED, "value": "migrated " + now_jst().strftime("%Y-%m-%d %H:%M:%S"),
                               "updated_at": now_utc()})


def advance_sequences(conn: Any, targets: dict) -> None:
    """番号を指定して入れた列（seq）の連番を、最大値の先へ進める（PostgreSQL だけ。罠 9）。"""
    from sqlalchemy import text

    if conn.dialect.name != "postgresql":
        return
    for table, target in targets.items():
        for column in target.columns:
            seq = conn.execute(text("SELECT pg_get_serial_sequence(:t, :c)"),
                               {"t": table, "c": column.name}).scalar()
            if seq:
                conn.execute(text(f"SELECT setval(CAST(:s AS regclass), "
                                  f"COALESCE((SELECT max({column.name}) FROM {table}), 0) + 1, false)"), {"s": seq})


def read_back(engine: Any) -> dict:
    from sqlalchemy.orm import Session

    from app.services.sheets import read_db_tables

    with Session(engine) as db:
        return read_db_tables(db)


def verify_in_db(engine: Any, tables: dict) -> list:
    """入れた後に DB から読み直し、照合の項目と行の中身（並びも）が合うか確かめる。合わない点の一覧を返す。"""
    db_tables = read_back(engine)
    problems = []
    expected, actual = summarize(tables), summarize(db_tables)
    for key in expected:
        if expected[key] != actual[key]:
            problems.append(f"{key}: シート {json.dumps(expected[key], ensure_ascii=False)} / "
                            f"DB {json.dumps(actual[key], ensure_ascii=False)}")
    for table in TABLES:
        want, got = _ordered_rows(table, tables[table]), _ordered_rows(table, db_tables[table])
        if want != got:
            diff = sum(1 for a, b in zip(want, got) if a != b) + abs(len(want) - len(got))
            problems.append(f"{table}: 行の中身が {diff} 行違います")
    return problems


# ===== 実行 =====

def _json_default(value: Any) -> Any:
    if isinstance(value, Decimal):
        return codec.decimal_string(value)
    return str(value)


def run(reads: dict, engine: Optional[Any], dry_run: bool, snapshot_out: Optional[str] = None,
        source: str = "") -> dict:
    prepared = prepare(reads)
    tables = prepared["tables"]
    report = {
        "dryRun": dry_run,
        "source": source,
        "sheetTimeZone": reads.get("_timeZone", ""),
        "summary": summarize(tables),
        "sheetRows": {codec.TABLES[t].sheet: len(reads[t].rows) for t in TABLES},
        "excludedRows": prepared["excluded"],
        "warnings": prepared["warnings"],
        "extraColumns": {codec.TABLES[t].sheet: reads[t].extra_headers for t in TABLES if reads[t].extra_headers},
        "skippedEmptyRows": {codec.TABLES[t].sheet: reads[t].skipped_empty_rows for t in TABLES
                             if reads[t].skipped_empty_rows},
    }
    if snapshot_out:
        Path(snapshot_out).write_text(json.dumps(snapshot(tables), ensure_ascii=False, indent=1,
                                                 default=_json_default), encoding="utf-8")
        report["snapshot"] = snapshot_out
    if not dry_run:
        if engine is None:
            raise MigrationStop("移行先の DB（--database-url か DATABASE_URL）が未設定です。")
        insert_tables(engine, tables)
        report["verifyProblems"] = verify_in_db(engine, tables)
    return report


def _sheets_api(engine: Any) -> Any:
    """DB に保存した委任トークンで SheetsApi を作る（土台の google_delegate）。"""
    from sqlalchemy.orm import Session

    from app.google_delegate import get_delegate_credentials
    from app.services.sheets import SheetsApi

    with Session(engine) as db:
        creds = get_delegate_credentials(db)
    return SheetsApi(lambda: creds)


def main(argv: Optional[list] = None) -> int:
    parser = argparse.ArgumentParser(description="本番スプレッドシート → DB の移行（読むだけ）")
    parser.add_argument("--source", choices=["sheets", "xlsx"], required=True)
    parser.add_argument("--spreadsheet-id", default=PROD_SPREADSHEET_ID_FIXED)
    parser.add_argument("--file", help="xlsx のパス（--source xlsx）")
    parser.add_argument("--database-url", default=os.environ.get("DATABASE_URL", ""))
    parser.add_argument("--dry-run", action="store_true", help="確かめと報告だけ。DB に書かない")
    parser.add_argument("--snapshot-out", help="予約の控え（JSON）の書き出し先")
    parser.add_argument("--report-out", help="報告（JSON）の書き出し先")
    args = parser.parse_args(argv)

    try:
        if args.source == "sheets":
            check_source_id(args.spreadsheet_id)  # トークンを取る前に止める
        engine = None
        if not args.dry_run or args.source == "sheets":
            if not args.database_url:
                raise MigrationStop("移行先の DB（--database-url か DATABASE_URL）が未設定です。"
                                    "（--source sheets は DB の委任トークンで読むので --dry-run でも要ります）")
            from app.db import make_engine

            engine = make_engine(args.database_url)
        if args.source == "sheets":
            reads = read_from_sheets(args.spreadsheet_id, _sheets_api(engine))
        else:
            if not args.file:
                raise MigrationStop("--file（xlsx のパス）を指定してください。")
            reads = read_from_xlsx(args.file)
        report = run(reads, None if args.dry_run else engine, args.dry_run, args.snapshot_out, args.source)
    except (MigrationStop, codec.CodecError, SheetsError) as error:
        print(f"止めました: {error}", file=sys.stderr)
        return 2
    except Exception as error:  # noqa: BLE001 - 委任が無い（DelegateNotAuthorized）など
        print(f"止めました: {type(error).__name__}: {error}", file=sys.stderr)
        return 2
    text = json.dumps(report, ensure_ascii=False, indent=1, default=_json_default)
    if args.report_out:
        Path(args.report_out).write_text(text, encoding="utf-8")
    print(text)
    return 1 if report.get("verifyProblems") else 0


if __name__ == "__main__":
    sys.exit(main())

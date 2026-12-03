"""月度の管理ファイル・日次メール・出勤土曜の最終確定メール（GAS 版 ReportService.gs・MailService.gs の写し）。担当 M。

worker の予定から呼ぶ関数（worker.SCHEDULES のフック。fn(db) -> dict）:
- update_admin_sheets_for_today(db) : 今日を含む月度（16 日始まり）の管理ファイルを作り直す（0・4・8・12・16・20 時の 10 分）
- daily_report_job(db)              : 月度ファイルの作り直し → 日次メール（毎日 8:05）。作り直しで失敗したらメールは出さない
- saturday_deadline_mail_job(db)    : 翌日が出勤土曜なら最終確定メール（金曜 15:02）

月度ファイル `お弁当予約_総務管理_YYYY年MM月度` は出力フォルダ（safety.output_root_folder_id()）の中を名前で探し、
無ければそこに作る。書き込みは SheetsApi が直前に「出力フォルダの中のファイルか」を Drive の parents で確かめる。
セルの値は USER_ENTERED で書く（GAS の setValues と同じく 'yyyy-MM-dd' の見出しが日付として入る）。
金曜の一時スプレッドシートは出力フォルダの中に作り、xlsx にしてからゴミ箱へ移す（計画書 4-3 の 5）。

二重送信の防止は services.mail.send_mail の slot（日次メールはその日、金曜メールはその土曜）で行う（計画書 4-3 の 4）。
"""
from __future__ import annotations

import importlib
import json
import logging
import re
from dataclasses import dataclass, field
from datetime import date, timedelta
from typing import Any

from sqlalchemy import select
from sqlalchemy.orm import Session

from app import safety, timeutil
from app.config import get_settings
from app.constants import (KV_SAT_SNAPSHOT_PREFIX, LOCATION_HONSHA, LOCATION_SHIN, MENU_DEFS, MONTH_START_DAY,
                           get_menu_def)
from app.domain.store import LOCK_BUSY_MAIL, kv_delete, kv_get, kv_set, report_lock
from app.models import MailLog, MailRecipient
from app.serialize import flag_on
from app.services import mailbody
from app.services.drive import SPREADSHEET_MIME, XLSX_MIME, DriveClient
from app.services.mail import MailDraft, send_mail
from app.services.sheets import SheetsApi, column_letter, quote_sheet

log = logging.getLogger(__name__)

GROUP_ORDER = ["新工場", "本社工場"]
CELL_BG = {"men": "#e4ebf8", "don": "#f8e0e0", "toku": "#ffe9a8"}
HEADER_BG = "#f0e8d8"
SUMMARY_BG = "#fff8ea"
TOTAL_BG = "#fff2e0"
ADMIN_FILE_PREFIX = "お弁当予約_総務管理_"
SAT_TEMP_PREFIX = "お弁当予約_土曜最終"
DEFAULT_SHEET_TITLES = ("シート1", "Sheet1")
KIND_DAILY = "dailyReportJob"
KIND_SATURDAY = "saturdayDeadlineMailJob"


def make_drive(db: Session) -> DriveClient:
    """Drive の口（テストでは偽物に差し替える）。"""
    return DriveClient.for_db(db)


def make_sheets(db: Session) -> SheetsApi:
    """Sheets の口（テストでは偽物に差し替える）。"""
    return SheetsApi.for_db(db)


def _rez():
    """担当 W の domain.reservations（テストでは偽物に差し替える）。"""
    return importlib.import_module("app.domain.reservations")


# ===== 月度（ReportService.getMonthKey・getMonthRange・_listDates） =====


def get_month_key(ymd: str) -> str:
    """'yyyy-MM-dd' → 'YYYY年MM月度'（16 日以降は翌月度）。"""
    d = date.fromisoformat(ymd)
    y, m = d.year, d.month
    if d.day >= MONTH_START_DAY:
        m += 1
        if m > 12:
            m, y = 1, y + 1
    return f"{y}年{m:02d}月度"


def get_month_range(month_key: str) -> tuple[str, str] | None:
    """'YYYY年MM月度' → (前月 16 日, 当月 15 日)。形が違えば None。"""
    m = re.fullmatch(r"(\d{4})年(\d{2})月度", month_key)
    if not m:
        return None
    y, mo = int(m.group(1)), int(m.group(2))
    fy, fm = (y - 1, 12) if mo - 1 < 1 else (y, mo - 1)
    return f"{fy:04d}-{fm:02d}-16", f"{y:04d}-{mo:02d}-15"


def list_dates(from_ymd: str, to_ymd: str) -> list[str]:
    out = []
    cur, end = date.fromisoformat(from_ymd), date.fromisoformat(to_ymd)
    while cur <= end:
        out.append(cur.isoformat())
        cur += timedelta(days=1)
    return out


def group_key(location: str) -> str | None:
    """_getGroupKey: 拠点 → 集計の拠点名（新工場・本社工場のほかは None）。"""
    if location == LOCATION_SHIN:
        return "新工場"
    if location == LOCATION_HONSHA:
        return "本社工場"
    return None


def _sym_of(state: str) -> str:
    d = get_menu_def(state)
    return d["sym"] if d else ""


# ===== メール用の集計（ReportService.generateReportSummary） =====


def generate_report_summary(db: Session, ymd: str, workers: list[dict] | None = None) -> dict:
    """その日の集計。予約の拠点を優先し、無ければマスタの拠点。マスタにいないコードは捨てる。重複コードは先の行。"""
    rez = _rez()
    if workers is None:
        workers = rez.unique_workers_by_code(rez.workers_in_order(db))
    workers_map: dict[str, dict] = {}
    for w in workers:
        workers_map[w["code"]] = w
    by_group = {g: mailbody.empty_group() for g in GROUP_ORDER}
    for r in rez.list_in_range(db, ymd, ymd):
        state = r.get("orderState") or ""
        if not state:
            continue
        d = get_menu_def(state)
        if not d:
            continue
        w = workers_map.get(r.get("workerCode"))
        if not w:
            continue
        g = group_key(r.get("location") or w.get("location") or "")
        if not g:
            continue
        b = by_group[g]
        b[d["key"]] += 1
        b["total"] += 1
        b["names"].append(w["name"] + "（" + d["label"] + "）")
        b["namesBy"][d["key"]].append(w["name"])
    grand: dict = {"total": 0}
    for m in MENU_DEFS:
        grand[m["key"]] = 0
    for g in GROUP_ORDER:
        for m in MENU_DEFS:
            grand[m["key"]] += by_group[g][m["key"]]
        grand["total"] += by_group[g]["total"]
    return {"date": ymd, "byGroup": by_group, "grandTotal": grand, "groupOrder": list(GROUP_ORDER)}


def due_summaries(db: Session, today: str, ctx: Any, workers: list[dict] | None = None) -> list[dict]:
    """MailService._dueSummaries: 本日 8:00 が締切の日の集計（麺・丼・特弁の受付か予約がある日だけ）。"""
    out = []
    for d in mailbody.cal().days_due_on(ctx, today):
        s = generate_report_summary(db, d, workers)
        if mailbody.early_keys(s, s["date"], ctx):
            out.append(s)
    return out


# ===== シートの下書き（GAS の Range の操作を順に覚え、Sheets API の requests にする） =====


@dataclass
class SheetDraft:
    """1 枚のシートの中身。行・列は GAS と同じ 1 始まり。"""

    title: str
    values: dict = field(default_factory=dict)  # (行, 列) → 値（'' は空）
    formats: list = field(default_factory=list)  # ("bold"|"bg"|"bgs", 行, 列, 行数, 列数, 値) を GAS の順に
    frozen_rows: int = 0
    frozen_columns: int = 0
    auto_resize: list = field(default_factory=list)  # 列（1 始まり）

    def set_values(self, row: int, col: int, rows: list[list]) -> None:
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                self.values[(row + i, col + j)] = v

    def bold(self, row: int, col: int, nr: int, nc: int) -> None:
        self.formats.append(("bold", row, col, nr, nc, True))

    def background(self, row: int, col: int, nr: int, nc: int, color: str | None) -> None:
        self.formats.append(("bg", row, col, nr, nc, color))

    def backgrounds(self, row: int, col: int, colors: list[list]) -> None:
        self.formats.append(("bgs", row, col, len(colors), len(colors[0]) if colors else 0, colors))

    @property
    def size(self) -> tuple[int, int]:
        cells = list(self.values) + [(f[1] + f[3] - 1, f[2] + f[4] - 1) for f in self.formats]
        return (max((r for r, _ in cells), default=1), max((c for _, c in cells), default=1))


def _header(sheet: SheetDraft, header: list) -> None:
    sheet.set_values(1, 1, [header])
    sheet.bold(1, 1, 1, len(header))
    sheet.background(1, 1, 1, len(header), HEADER_BG)
    sheet.frozen_rows = 1
    sheet.frozen_columns = 2


def _menus_for_range(dates: list[str], reservations: list[dict], ctx: Any) -> list[dict]:
    """_menusForRange: 弁当・おかずのみは常に。麺・丼・特弁は予約があるか受付日がある月度だけ。"""
    out = []
    for m in MENU_DEFS:
        if m["kind"] == "always":
            out.append(m)
        elif any(r.get("orderState") == m["key"] for r in reservations):
            out.append(m)
        elif any(mailbody.is_offered(m["key"], d, ctx) for d in dates):
            out.append(m)
    return out


def build_month_sheets(month_key: str, workers: list[dict], reservations: list[dict], ctx: Any) -> list[SheetDraft]:
    """ReportService.updateAdminSheetsForMonth の 3 枚（新工場・本社工場・全拠点合計）。workers は重複コードを除いたもの。"""
    rng = get_month_range(month_key)
    if not rng:
        return []
    workers_map: dict[str, dict] = {}
    for w in workers:
        workers_map[w["code"]] = w
    rez_map: dict[str, dict] = {}
    for r in reservations:
        rez_map[f"{r.get('workerCode')}_{r.get('date')}"] = r
    dates = list_dates(*rng)
    menus = _menus_for_range(dates, reservations, ctx)

    def resolve(code: str, d: str) -> str:
        rz = rez_map.get(f"{code}_{d}")
        if rz and rz.get("location"):
            return rz["location"]
        w = workers_map.get(code)
        return w.get("location", "") if w else ""

    sheets: list[SheetDraft] = []
    syms = {m["key"]: m["sym"] for m in MENU_DEFS}
    for group in GROUP_ORDER:
        sheet = SheetDraft(group)
        header = ["氏名", "部署"] + dates
        _header(sheet, header)
        group_workers = [w for w in workers if group_key(w.get("location", "")) == group]

        def cells_for(w: dict) -> tuple[list[str], bool]:
            has_any = False
            cells = []
            for d in dates:
                if group_key(resolve(w["code"], d)) != group:
                    cells.append("")
                    continue
                rz = rez_map.get(f"{w['code']}_{d}")
                sym = _sym_of(rz.get("orderState", "")) if rz else ""
                if sym:
                    has_any = True
                cells.append(sym)
            return cells, has_any

        rows = [[w["name"], w["dept"]] + cells_for(w)[0] for w in group_workers]
        in_group = {id(w) for w in group_workers}
        for w in workers:  # 日別の拠点変更で他の拠点から来た人（※ = 一時配属）
            if id(w) in in_group:
                continue
            cells, has_any = cells_for(w)
            if has_any:
                rows.append([w["name"] + "※", w["dept"]] + cells)
        display = [r for r in rows if any(r[2:])]
        if display:
            sheet.set_values(2, 1, display)
            bgs = []
            for r in display:
                line = []
                for i, v in enumerate(r):
                    if i < 2:
                        line.append(None)
                    elif v == syms["men"]:
                        line.append(CELL_BG["men"])
                    elif v == syms["don"]:
                        line.append(CELL_BG["don"])
                    elif v == syms["toku"]:
                        line.append(CELL_BG["toku"])
                    else:
                        line.append(None)
                bgs.append(line)
            sheet.backgrounds(2, 1, bgs)
        start = 2 + len(display) + 1
        all_syms = [m["sym"] for m in menus]
        summary_rows = [[m["label"], ""] + [sum(1 for r in display if r[i + 2] == m["sym"]) for i in range(len(dates))]
                        for m in menus]
        summary_rows.append(["合計", ""] + [sum(1 for r in display if r[i + 2] in all_syms) for i in range(len(dates))])
        sheet.set_values(start, 1, summary_rows)
        sheet.bold(start, 1, len(summary_rows), 1)
        sheet.background(start, 1, len(summary_rows), len(header), SUMMARY_BG)
        sheet.background(start + len(summary_rows) - 1, 1, 1, len(header), TOTAL_BG)
        sheet.auto_resize.append(1)
        sheets.append(sheet)

    # 全拠点合計（拠点 × メニューごとの日別個数）
    total = SheetDraft("全拠点合計")
    total_header = ["拠点", "メニュー"] + dates + ["月度合計"]
    _header(total, total_header)
    counts = {g: {m["key"]: [0] * len(dates) for m in menus} for g in GROUP_ORDER}
    for i, d in enumerate(dates):
        for w in workers:
            rz = rez_map.get(f"{w['code']}_{d}")
            if not rz or rz.get("orderState") not in counts[GROUP_ORDER[0]]:
                continue
            g = group_key(resolve(w["code"], d))
            if not g:
                continue
            counts[g][rz["orderState"]][i] += 1
    total_rows: list[list] = []
    subtotal_rows: list[int] = []

    def push_group(name: str, get_count) -> None:
        for mi, m in enumerate(menus):
            day = [get_count(m["key"], i) for i in range(len(dates))]
            total_rows.append([name if mi == 0 else "", m["label"]] + day + [sum(day)])
        day_total = [sum(get_count(m["key"], i) for m in menus) for i in range(len(dates))]
        total_rows.append(["", "計"] + day_total + [sum(day_total)])
        subtotal_rows.append(len(total_rows) - 1)

    for g in GROUP_ORDER:
        push_group(g, lambda key, i, g=g: counts[g][key][i])
    grand_start = len(total_rows)
    push_group("【全合計】", lambda key, i: sum(counts[g][key][i] for g in GROUP_ORDER))
    total.set_values(2, 1, total_rows)
    total.bold(2, 1, len(total_rows), 1)
    total.background(2 + grand_start, 1, len(total_rows) - grand_start, len(total_header), TOTAL_BG)
    for r in subtotal_rows:
        total.bold(2 + r, 1, 1, len(total_header))
        total.background(2 + r, 1, 1, len(total_header), SUMMARY_BG)
    total.auto_resize.extend([1, 2])
    sheets.append(total)
    return sheets


def _people_lists(summary: dict) -> dict:
    """_peopleListsFromSummary: {拠点: {メニュー: [氏名]}}。"""
    labels = {m["label"]: m["key"] for m in MENU_DEFS}
    result = {}
    for g in GROUP_ORDER:
        lists = {m["key"]: [] for m in MENU_DEFS}
        src = summary["byGroup"].get(g) or {}
        if src.get("namesBy"):
            for m in MENU_DEFS:
                lists[m["key"]] = list(src["namesBy"].get(m["key"]) or [])
        else:
            for nt in src.get("names") or []:
                name, typ = mailbody.parse_name_type(nt)
                if typ in labels:
                    lists[labels[typ]].append(name)
        result[g] = lists
    return result


def _menus_for_lists(lists_array: list[dict]) -> list[dict]:
    return [m for m in MENU_DEFS
            if m["kind"] == "always" or any(lst and lst.get(m["key"]) for lst in lists_array)]


def _summary_rows(sheet: SheetDraft, start: int, width: int, menus: list[dict], count, bg: str) -> None:
    """_writeSummaryRows_（1 日分）。"""
    rows = [[m["label"], "", count(m["key"])] for m in menus]
    rows.append(["合計", "", sum(count(m["key"]) for m in menus)])
    sheet.set_values(start, 1, rows)
    sheet.bold(start, 1, len(rows), 1)
    sheet.background(start, 1, len(rows), width, bg)


def build_one_day_sheets(summary: dict, ymd: str) -> list[SheetDraft]:
    """_buildOneDaySpreadsheetFromSummary の 3 枚（金曜メールの添付）。"""
    people = _people_lists(summary)
    sheets = []
    for g in GROUP_ORDER:
        lists = people[g]
        sheet = SheetDraft(g)
        header = ["氏名", "部署", ymd]
        _header(sheet, header)
        menus = _menus_for_lists([lists])
        rows = [[n, "", m["sym"]] for m in menus for n in lists.get(m["key"]) or []]
        if rows:
            sheet.set_values(2, 1, rows)
        _summary_rows(sheet, 2 + len(rows) + 1, len(header), menus, lambda k, lists=lists: len(lists.get(k) or []),
                      SUMMARY_BG)
        sheet.auto_resize.append(1)
        sheets.append(sheet)
    total = SheetDraft("全拠点合計")
    header = ["氏名", "拠点", ymd]
    _header(total, header)
    menus = _menus_for_lists([people[g] for g in GROUP_ORDER])
    rows = [[n, g, m["sym"]] for g in GROUP_ORDER for m in menus for n in people[g].get(m["key"]) or []]
    if rows:
        total.set_values(2, 1, rows)
    _summary_rows(total, 2 + len(rows) + 1, len(header), menus,
                  lambda k: sum(len(people[g].get(k) or []) for g in GROUP_ORDER), TOTAL_BG)
    total.auto_resize.append(1)
    sheets.append(total)
    return sheets


# ===== 下書き → Sheets API =====


def _color(hex_color: str) -> dict:
    h = hex_color.lstrip("#")
    return {"red": int(h[0:2], 16) / 255, "green": int(h[2:4], 16) / 255, "blue": int(h[4:6], 16) / 255}


def _grid_range(sheet_id: int, row: int, col: int, nr: int, nc: int) -> dict:
    return {"sheetId": sheet_id, "startRowIndex": row - 1, "endRowIndex": row - 1 + nr,
            "startColumnIndex": col - 1, "endColumnIndex": col - 1 + nc}


def write_sheets(api: SheetsApi, spreadsheet_id: str, drafts: list[SheetDraft]) -> None:
    """下書きのシートを作り直す（無ければ末尾に足し、あれば中身と書式を消してから書く）。既定のシート1は消す。"""
    props = api.get_sheet_props(spreadsheet_id)
    existing = {s["properties"]["title"]: s["properties"] for s in props.get("sheets", [])}
    structure: list[dict] = []
    for d in drafts:
        rows, cols = d.size
        if d.title in existing:
            p = existing[d.title]
            sid = int(p["sheetId"])
            grid = p.get("gridProperties") or {}
            if int(grid.get("rowCount", 0)) < rows:
                structure.append({"appendDimension": {"sheetId": sid, "dimension": "ROWS",
                                                      "length": rows - int(grid.get("rowCount", 0))}})
            if int(grid.get("columnCount", 0)) < cols:
                structure.append({"appendDimension": {"sheetId": sid, "dimension": "COLUMNS",
                                                      "length": cols - int(grid.get("columnCount", 0))}})
            # sheet.clear(): 値と書式を消す
            structure.append({"updateCells": {"range": {"sheetId": sid}, "fields": "userEnteredValue,userEnteredFormat"}})
        else:
            structure.append({"addSheet": {"properties": {
                "title": d.title, "gridProperties": {"rowCount": max(1000, rows), "columnCount": max(26, cols)}}}})
    if structure:
        api.batch_update(spreadsheet_id, structure)
        props = api.get_sheet_props(spreadsheet_id)
    ids = {s["properties"]["title"]: int(s["properties"]["sheetId"]) for s in props.get("sheets", [])}

    data = []
    for d in drafts:
        rows, cols = d.size
        grid = [["" for _ in range(cols)] for _ in range(rows)]
        for (r, c), v in d.values.items():
            grid[r - 1][c - 1] = v
        last_row = max(r for r, _ in d.values)
        last_col = max(c for _, c in d.values)
        data.append({"range": f"{quote_sheet(d.title)}!A1:{column_letter(last_col - 1)}{last_row}",
                     "values": [row[:last_col] for row in grid[:last_row]]})
    api.values_batch_update(spreadsheet_id, data, input_option="USER_ENTERED")

    requests: list[dict] = []
    for d in drafts:
        sid = ids[d.title]
        for kind, row, col, nr, nc, value in d.formats:
            rng = _grid_range(sid, row, col, nr, nc)
            if kind == "bold":
                requests.append({"repeatCell": {"range": rng, "cell": {"userEnteredFormat": {"textFormat": {"bold": True}}},
                                                "fields": "userEnteredFormat.textFormat.bold"}})
            elif kind == "bg":
                fmt = {"backgroundColor": _color(value)} if value else {}
                requests.append({"repeatCell": {"range": rng, "cell": {"userEnteredFormat": fmt},
                                                "fields": "userEnteredFormat.backgroundColor"}})
            else:
                requests.append({"updateCells": {
                    "range": rng, "fields": "userEnteredFormat.backgroundColor",
                    "rows": [{"values": [{"userEnteredFormat": {"backgroundColor": _color(c)}} if c else {} for c in line]}
                             for line in value]}})
        requests.append({"updateSheetProperties": {
            "properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": d.frozen_rows,
                                                              "frozenColumnCount": d.frozen_columns}},
            "fields": "gridProperties.frozenRowCount,gridProperties.frozenColumnCount"}})
        for c in sorted(set(d.auto_resize)):
            requests.append({"autoResizeDimensions": {"dimensions": {"sheetId": sid, "dimension": "COLUMNS",
                                                                     "startIndex": c - 1, "endIndex": c}}})
    # 最初の「シート1」があれば消す（ほかにシートがあるときだけ）
    remaining = len(ids)
    for title in DEFAULT_SHEET_TITLES:
        if title in ids and title not in {d.title for d in drafts} and remaining > 1:
            requests.append({"deleteSheet": {"sheetId": ids[title]}})
            remaining -= 1
    api.batch_update(spreadsheet_id, requests)


# ===== 月度ファイル =====


def find_or_create_admin_spreadsheet(drive: DriveClient, month_key: str) -> tuple[Any, bool]:
    """getOrCreateAdminSpreadsheet: 出力フォルダの中の月度ファイル（無ければ作る）。(DriveFile, 作ったか)。"""
    root = safety.output_root_folder_id()
    name = ADMIN_FILE_PREFIX + month_key
    found = drive.find_file_by_name(root, name, SPREADSHEET_MIME)
    if found is not None:
        return found, False
    return drive.create_spreadsheet_in(root, name), True


def update_admin_sheets_for_month(db: Session, month_key: str) -> dict:
    """ReportService.updateAdminSheetsForMonth。戻り値は月度ファイルの ID など。"""
    rng = get_month_range(month_key)
    if not rng:
        return {"success": False, "error": "月度の形が違います: " + month_key}
    drive, api = make_drive(db), make_sheets(db)
    f, created = find_or_create_admin_spreadsheet(drive, month_key)
    rez = _rez()
    workers = rez.unique_workers_by_code(rez.workers_in_order(db))
    reservations = rez.list_in_range(db, rng[0], rng[1])
    ctx = mailbody.cal().load_context(db)
    write_sheets(api, f.id, build_month_sheets(month_key, workers, reservations, ctx))
    return {"spreadsheetId": f.id, "name": f.name, "monthKey": month_key, "created": created, "url": f.url}


def update_admin_sheets_for_today(db: Session) -> dict:
    """本日を含む月度の管理ファイルを作り直す（worker の予定・日次メールの前）。"""
    return update_admin_sheets_for_month(db, get_month_key(timeutil.today_str()))


def export_xlsx(db: Session, spreadsheet_id: str) -> bytes:
    """スプレッドシートを xlsx に書き出す（Drive の export。読むだけ）。"""
    return make_drive(db).export(spreadsheet_id, XLSX_MIME)


# ===== メール =====


def mail_recipients(db: Session) -> list[str]:
    """SheetService.getMailRecipients: 有効フラグが ON（trim＋大文字）の行のメール（trim）。"""
    rows = db.scalars(select(MailRecipient).order_by(MailRecipient.seq)).all()
    return [r.email.strip() for r in rows if r.email and flag_on(r.active)]


def _send_all(db: Session, recipients: list[str], subject: str, body: str, attachments: list, kind: str,
              slot: str) -> dict:
    """宛先ごとに 1 通（GAS と同じく 1 人の失敗で止めない）。"""
    result = {"sent": 0, "alreadySent": 0, "failed": 0}
    from_name = get_settings().mail_from_name  # GAS の MailApp は持ち主の表示名付き。空ならアドレスだけ
    for to in recipients:
        try:
            r = send_mail(db, MailDraft(to=[to], subject=subject, body=body, attachments=list(attachments),
                                        from_name=from_name),
                          kind=kind, slot=slot, commit=db.commit)
        except Exception:  # noqa: BLE001 - GAS: Logger.log('Mail send failed to ...') で続ける
            db.rollback()
            log.exception("%s: send failed to %s", kind, to)
            result["failed"] += 1
            continue
        if r.status == "sent":
            result["sent"] += 1
        elif r.status == "already_sent":
            result["alreadySent"] += 1
    return result


def _xlsx_name(now) -> str:
    return "お弁当注文一覧_" + timeutil.to_jst(now).strftime("%Y%m%d") + ".xlsx"


def _already_sent(db: Session, kind: str, slot: str) -> bool:
    return db.scalars(select(MailLog.id).where(MailLog.kind == kind, MailLog.slot == slot, MailLog.sent.is_(True))
                      .limit(1)).first() is not None


def send_daily_report(db: Session, spreadsheet_id: str | None = None) -> dict:
    """MailService.sendDailyReport。集計は予約の保存と同じ lock の中で読む。"""
    now = timeutil.now_jst()
    today = now.strftime("%Y-%m-%d")
    recipients = mail_recipients(db)
    if not recipients:
        log.info("sendDailyReport: no recipients")
        return {"success": True, "sent": 0, "reason": "no recipients"}
    cal = mailbody.cal()
    # このトランザクションの終わり（下の commit）まで。GAS と同じく 30 秒まで待つ
    report_lock(db, timeout_seconds=30, busy_message=LOCK_BUSY_MAIL)
    ctx = cal.load_context(db)
    next_day = mailbody.add_days(today, 1)
    sat_date = next_day if cal.is_work_saturday(ctx, next_day) else None
    rez = _rez()
    workers = rez.unique_workers_by_code(rez.workers_in_order(db))
    summary = generate_report_summary(db, today, workers)
    sat_summary = None
    if sat_date:
        sat_summary = generate_report_summary(db, sat_date, workers)
        key = KV_SAT_SNAPSHOT_PREFIX + sat_date
        # 送り直し（同じ日の 2 回目）では、朝に送った内容の控えを残す（金曜メールの差分の基準を変えない）
        if not (kv_get(db, key) is not None and _already_sent(db, KIND_DAILY, today)):
            kv_set(db, key, mailbody.snapshot_json(sat_summary))
            log.info("Saturday snapshot saved for %s", sat_date)
    due = due_summaries(db, today, ctx, workers)
    db.commit()  # lock を外す（GAS の lock.releaseLock）

    attachments = []
    try:
        if spreadsheet_id is None:
            f = make_drive(db).find_file_by_name(safety.output_root_folder_id(), ADMIN_FILE_PREFIX + get_month_key(today),
                                                 SPREADSHEET_MIME)
            spreadsheet_id = f.id if f else None
        if spreadsheet_id:
            attachments.append((_xlsx_name(now), export_xlsx(db, spreadsheet_id), XLSX_MIME))
    except Exception:  # noqa: BLE001 - GAS: Excel export failed → 添付なしで送る
        log.exception("Excel export failed")
    subject, body = mailbody.build_daily_mail(summary, sat_summary, ctx=ctx, due_summaries=due, now=timeutil.now_jst())
    result = _send_all(db, recipients, subject, body, attachments, KIND_DAILY, today)
    # 送れなかった宛先があれば失敗として sync_runs に残す（ほかの宛先には送ったまま）
    return {"success": result["failed"] == 0, **result, "recipients": len(recipients), "satDate": sat_date or "",
            "due": [s["date"] for s in due], "attachment": bool(attachments)}


def daily_report_job(db: Session) -> dict:
    """dailyReportJob: 月度ファイルを作り直してから日次メール。作り直しで失敗したらメールは出さない（GAS と同じ）。"""
    try:
        info = update_admin_sheets_for_today(db)
    except Exception as error:  # noqa: BLE001 - GAS: Logger.log('dailyReportJob error') でメールを出さない
        db.rollback()
        log.exception("dailyReportJob: updateAdminSheetsForToday failed")
        return {"success": False, "step": "updateAdminSheetsForToday", "error": f"{type(error).__name__}: {error}"}
    if info.get("success") is False:
        return info
    try:
        return send_daily_report(db, info["spreadsheetId"])
    except Exception as error:  # noqa: BLE001
        db.rollback()
        log.exception("dailyReportJob: sendDailyReport failed")
        return {"success": False, "step": "sendDailyReport", "error": f"{type(error).__name__}: {error}"}


def send_saturday_supplemental_mail(db: Session) -> dict:
    """MailService.sendSaturdaySupplementalMail: 翌日が出勤土曜なら、変更の有無に関わらず最終確定メールを送る。"""
    now = timeutil.now_jst()
    today = now.strftime("%Y-%m-%d")
    cal = mailbody.cal()
    ctx = cal.load_context(db)
    next_day = mailbody.add_days(today, 1)
    if not cal.is_work_saturday(ctx, next_day):
        log.info("Saturday supplemental: tomorrow is not a work Saturday, skip")
        return {"success": True, "sent": 0, "reason": "tomorrow is not a work Saturday"}
    sat_date = next_day
    raw = kv_get(db, KV_SAT_SNAPSHOT_PREFIX + sat_date)
    snapshot = json.loads(raw) if raw else None
    current = generate_report_summary(db, sat_date)
    subject, body, diff = mailbody.build_saturday_mail(sat_date, current, snapshot, now=now)
    log.info("Saturday supplemental: %s hasChanges=%s", sat_date, mailbody.has_changes(diff))
    recipients = mail_recipients(db)
    if not recipients:
        log.info("Saturday supplemental: no recipients")
        return {"success": True, "sent": 0, "reason": "no recipients"}

    attachments = []
    drive = None
    temp_id = None
    try:
        drive = make_drive(db)
        stamp = timeutil.to_jst(timeutil.now_jst()).strftime("%Y%m%d_%H%M%S")
        temp = drive.create_spreadsheet_in(safety.output_root_folder_id(), SAT_TEMP_PREFIX + "_" + stamp)
        temp_id = temp.id
        write_sheets(make_sheets(db), temp_id, build_one_day_sheets(current, sat_date))
        attachments.append((_xlsx_name(timeutil.now_jst()), drive.export(temp_id, XLSX_MIME), XLSX_MIME))
    except Exception:  # noqa: BLE001 - GAS: attachment generation failed → 添付なしで送る
        log.exception("Saturday supplemental: attachment generation failed")
    try:
        result = _send_all(db, recipients, subject, body, attachments, KIND_SATURDAY, sat_date)
    finally:
        if temp_id and drive is not None:
            try:
                drive.trash(temp_id)
            except Exception:  # noqa: BLE001 - GAS: Trash temp ss failed
                log.exception("Trash temp ss failed")
    kv_delete(db, KV_SAT_SNAPSHOT_PREFIX + sat_date)
    db.commit()
    return {"success": result["failed"] == 0, **result, "recipients": len(recipients), "satDate": sat_date,
            "hasChanges": mailbody.has_changes(diff), "attachment": bool(attachments)}


def saturday_deadline_mail_job(db: Session) -> dict:
    """saturdayDeadlineMailJob（金曜 15:02）。"""
    try:
        return send_saturday_supplemental_mail(db)
    except Exception as error:  # noqa: BLE001 - GAS: Logger.log('saturdayDeadlineMailJob error')
        db.rollback()
        log.exception("saturdayDeadlineMailJob failed")
        return {"success": False, "error": f"{type(error).__name__}: {error}"}

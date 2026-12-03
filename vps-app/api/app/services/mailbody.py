"""日次メールと出勤土曜の最終確定メールの件名・本文（GAS 版 src/MailService.gs を 1 文字ずつ写す）。担当 M。

- build_daily_mail(...)    : sendDailyReport の件名 ＋ buildMailBody
- build_saturday_mail(...) : sendSaturdaySupplementalMail の件名 ＋ _buildSatSupplementalBody
- diff_sat_summary(...)    : _diffSatSummary（朝の控えと 15 時の集計の差）
- snapshot_json(...)       : _saveSatSnapshot で kv に入れる JSON（GAS の JSON.stringify と同じ並び・空白なし）

集計（summary）は report.generate_report_summary が作る GAS と同じ形の dict:
    {"date", "byGroup": {拠点: {"total", "names", "namesBy", "bento", ...}}, "grandTotal", "groupOrder"}
受付期間・特弁の判定は担当 W の domain.calendar（実装仕様 7 章の名前・引数）を通す。
"""
from __future__ import annotations

import importlib
import json
import re
from datetime import date, datetime, timedelta
from typing import Any

from app import timeutil
from app.constants import EARLY_MENU_KEYS, MENU_DEFS, MENU_KEYS, get_menu_def
from app.serialize import fmt_number

LINE = "━━━━━━━━━━━━━━━━━━━━"
WD = ["日", "月", "火", "水", "木", "金", "土"]


def cal():
    """担当 W の domain.calendar（テストでは偽物に差し替える）。"""
    return importlib.import_module("app.domain.calendar")


# ===== 受付の判定（MenuService.periodOf・tokuOn・isOffered を W の公開関数で） =====


def period_of(key: str, ymd: str, ctx: Any) -> dict | None:
    """MenuService.periodOf: 有効で menu が key、from <= ymd <= to の最初の期間。"""
    for p in cal().public_periods(ctx, ymd):  # 有効で to >= ymd のもの（並びは ctx の順）
        if p.get("menu") == key and p.get("from", "") <= ymd <= p.get("to", ""):
            return p
    return None


def toku_on(ymd: str, ctx: Any) -> dict | None:
    """MenuService.tokuOn: 有効で date が ymd の最初の特弁。"""
    for t in cal().public_tokus(ctx, ymd):  # 有効で date >= ymd のもの
        if t.get("date") == ymd:
            return t
    return None


def is_offered(key: str, ymd: str, ctx: Any) -> bool:
    """MenuService.isOffered: そのメニューをその日に受け付けているか（締切は見ない）。"""
    d = get_menu_def(key)
    if not d:
        return False
    if d["kind"] == "always":
        return True
    if d["kind"] == "day":
        return toku_on(ymd, ctx) is not None
    return period_of(key, ymd, ctx) is not None


# ===== 書式（MailService.gs の _d・_jp・_md・_mdShort・_label・_unit） =====


def _date(ymd: str) -> date:
    return date.fromisoformat(ymd)


def _js_dow(d: date) -> int:
    """JS の getUTCDay（日曜 = 0）。"""
    return (d.weekday() + 1) % 7


def jp(ymd: str) -> str:
    """'yyyy年MM月dd日'。"""
    d = _date(ymd)
    return f"{d.year:04d}年{d.month:02d}月{d.day:02d}日"


def md(ymd: str) -> str:
    """'M月D日（曜）'（0 埋めしない）。"""
    d = _date(ymd)
    return f"{d.month}月{d.day}日（{WD[_js_dow(d)]}）"


def md_short(ymd: str) -> str:
    """'M/D（曜）'。"""
    d = _date(ymd)
    return f"{d.month}/{d.day}（{WD[_js_dow(d)]}）"


def mm_dd(ymd: str) -> str:
    """Utilities.formatDate(_d(ymd), 'Asia/Tokyo', 'MM月dd日')。"""
    d = _date(ymd)
    return f"{d.month:02d}月{d.day:02d}日"


def label(key: str) -> str:
    m = get_menu_def(key)
    return m["label"] if m else key


def unit(key: str) -> str:
    return "個" if key == "toku" else "杯"


def js_str(value: Any) -> str:
    """JS の文字列連結（'' + v）での数の書き方（980 → '980'、980.5 → '980.5'）。"""
    if isinstance(value, bool):
        return "true" if value else "false"
    if value is None:
        return "null"
    if isinstance(value, (int, float)) or type(value).__name__ == "Decimal":
        n = fmt_number(value)
        if isinstance(n, float) and n != n:
            return "NaN"
        return str(n)
    return str(value)


def empty_group() -> dict:
    """ReportService.emptyGroup。"""
    g: dict = {"total": 0, "names": [], "namesBy": {}}
    for m in MENU_DEFS:
        g[m["key"]] = 0
        g["namesBy"][m["key"]] = []
    return g


def _group(summary: dict, g: str) -> dict:
    return (summary.get("byGroup") or {}).get(g) or empty_group()


def _num(g: dict, key: str) -> int:
    """Number(g[key]) || 0。"""
    v = g.get(key)
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, (int, float)):
        return v if v == v else 0
    try:
        n = float(v)
    except (TypeError, ValueError):
        return 0
    return int(n) if n.is_integer() else n


def _bento_line(name: str, g: dict) -> str:
    b, o = _num(g, "bento"), _num(g, "okazu")
    return f"▼ {name}：{js_str(b + o)}名（弁当{js_str(b)} / おかずのみ{js_str(o)}）"


def _bento_grand_line(summary: dict) -> str:
    t = summary["grandTotal"]
    b, o = _num(t, "bento"), _num(t, "okazu")
    return f"▼ 全体合計：{js_str(b + o)}名（弁当{js_str(b)} + おかずのみ{js_str(o)}）"


def early_keys(summary: dict, ymd: str, ctx: Any) -> list[str]:
    """_earlyKeys: その日に載せる麺・丼・特弁（予約がある、または受付がある）。"""
    out = []
    for k in EARLY_MENU_KEYS:
        if _num(summary["grandTotal"], k) > 0:
            out.append(k)
        elif ctx is not None and is_offered(k, ymd, ctx):
            out.append(k)
    return out


def _names_lines(g: dict, keys: list[str], indent: str = "　") -> list[str]:
    out = []
    for k in keys:
        lst = (g.get("namesBy") or {}).get(k) or []
        if len(lst) > 0:
            out.append(f"{indent}{label(k)}（{len(lst)}）：" + "、".join(lst))
    if not out:
        out.append(indent + "（なし）")
    return out


def _menu_title(key: str, ymd: str, ctx: Any) -> str:
    if key == "toku" and ctx is not None:
        t = toku_on(ymd, ctx)
        if t:
            return "特弁「" + js_str(t.get("name", "")) + "」¥" + js_str(t.get("price"))
    return label(key)


def _deadline_ymd(ctx: Any, ymd: str) -> str:
    """formatDateYmd(MenuService.earlyDeadline(ymd))（締切の日時の日本時間の日付）。"""
    dl = cal().early_deadline(ctx, ymd)
    if isinstance(dl, datetime):
        return timeutil.to_jst(dl).strftime("%Y-%m-%d") if dl.tzinfo else dl.strftime("%Y-%m-%d")
    if isinstance(dl, date):
        return dl.strftime("%Y-%m-%d")
    return str(dl)[:10]


# ===== 日次メール =====


def build_mail_body(summary: dict, next_sat_summary: dict | None = None, *, ctx: Any = None,
                    due_summaries: list[dict] | None = None, now: datetime | None = None) -> str:
    """MailService.buildMailBody（日次メールの本文）。"""
    due = due_summaries or []
    date_label = jp(summary["date"])
    time_str = timeutil.to_jst(now or timeutil.now_jst()).strftime("%H:%M")
    groups = summary["groupOrder"]

    lines: list[str] = []
    add = lines.append
    add("総務ご担当者様")
    add("")
    add("お疲れ様です。")
    add("本日分のお弁当注文一覧を送付いたします。")
    add("添付のExcelファイルをご確認ください。")
    add("")
    add("■ 対象日: " + date_label)
    add("■ 注文集計時刻: " + time_str + "時点")
    add("")
    add(LINE)
    add("【西原屋さん連絡用】本日のお弁当手配")
    add(LINE)
    add("")
    for g in groups:
        add(_bento_line(g, _group(summary, g)))
    add("")
    add(_bento_grand_line(summary))

    # 本日の麺・丼・特弁（前の平日の朝にすでに注文済み）
    today_early = early_keys(summary, summary["date"], ctx)
    if today_early:
        add("")
        add("▼ 本日の麺・丼・特弁（前の平日の朝に注文済み・確認用）")
        for g in groups:
            gg = _group(summary, g)
            add("　" + g + "：" + " / ".join(label(k) + js_str(_num(gg, k)) + unit(k) for k in today_early))
        add("　合計：" + "・".join(label(k) + js_str(_num(summary["grandTotal"], k)) + unit(k) for k in today_early)
            + " 手配済みです")

    add("")
    add(LINE)
    add("【手配者名一覧】本日分")
    add(LINE)
    for g in groups:
        add("■ " + g + ":")
        lines.extend(_names_lines(_group(summary, g), ["bento", "okazu"] + today_early))

    # 翌日が出勤土曜の場合: 弁当・おかずのみの暫定集計を併記
    if next_sat_summary:
        add("")
        add(LINE)
        add("【明日（出勤土曜 " + mm_dd(next_sat_summary["date"]) + "）分・暫定】 締切: 本日15:00")
        add(LINE)
        for g in next_sat_summary["groupOrder"]:
            add(_bento_line(g, _group(next_sat_summary, g)))
        add("")
        add(_bento_grand_line(next_sat_summary))
        add("")
        add("【明日分・手配者名一覧】")
        for g in next_sat_summary["groupOrder"]:
            add("■ " + g + ":")
            lines.extend(_names_lines(_group(next_sat_summary, g), ["bento", "okazu"]))
        add("")
        add("※ 上記は本日朝時点の暫定値です。本日15時の締切後に変更があれば、別途「追加変更」メールでお知らせします。")
        if len(due) > 0:
            add("※ 明日分の麺・丼・特弁は、下の【ご注文分】に載せています。")

    # 本日8:00が締切の麺・丼・特弁（ご注文分）
    if len(due) > 0:
        add("")
        add(LINE)
        add("【ご注文分】麺・丼・特弁（本日8:00 確定）")
        add(LINE)
        add("本日の朝のご連絡で、以下もあわせて西原屋さんへご注文ください。")
        if len(due) > 1:
            add("（" + "・".join(md_short(s["date"]) for s in due) + " の分をまとめてお送りします）")
        for ds in due:
            keys = early_keys(ds, ds["date"], ctx)
            add("")
            is_sat = cal().is_work_saturday(ctx, ds["date"]) if ctx is not None else False
            titles = [_menu_title(k, ds["date"], ctx) for k in keys if k == "toku"]
            add("◆ " + md(ds["date"]) + ("・出勤土曜" if is_sat else "") + "分"
                + ("　" + "　".join(titles) if titles else ""))
            for g in ds["groupOrder"]:
                gg = _group(ds, g)
                add("　▼ " + g + "：" + " / ".join(label(k) + js_str(_num(gg, k)) for k in keys))
            add("　▼ 合計：" + " + ".join(label(k) + js_str(_num(ds["grandTotal"], k)) for k in keys))
            for g in ds["groupOrder"]:
                add("　■ " + g + ":")
                lines.extend(_names_lines(_group(ds, g), keys, "　　"))

    # 受付期間・特弁の予定
    if ctx is not None:
        today = summary["date"]
        # ctx.periods.filter(active && to >= today) を from の順に（同じ from は元の順）
        ps = sorted(cal().public_periods(ctx, today), key=lambda p: p.get("from", ""))
        ts = sorted([t for t in cal().public_tokus(ctx, today) if t.get("date", "") > today],
                    key=lambda t: t.get("date", ""))
        if ps or ts:
            add("")
            add(LINE)
            add("【受付期間・特弁の予定】")
            add(LINE)
            for p in ps:
                name = p.get("name") or ""
                add("・" + label(p.get("menu", "")) + "：" + md(p["from"]) + "〜" + md(p["to"])
                    + ("　" + name if name else "") + ("（受付中）" if p["from"] <= today else "（受付予定）"))
            for t in ts:
                add("・特弁：" + md(t["date"]) + "　" + js_str(t.get("name", "")) + " ¥" + js_str(t.get("price"))
                    + "（締切 " + md_short(_deadline_ymd(ctx, t["date"])) + " 8:00）")

    add("")
    add("※ 詳細は添付Excelをご参照ください。")
    add("※ このメールはお弁当予約アプリより自動送信されています。")
    add("※ 内容にご不明点がございましたら、システム管理者までお問い合わせください。")
    return "\n".join(lines)


def daily_subject(today: str, has_sat: bool, has_due: bool) -> str:
    """sendDailyReport の件名。"""
    return ("【お弁当注文表】本日分のお弁当注文一覧（" + jp(today) + "）"
            + (" ＋翌出勤土曜分（暫定）" if has_sat else "")
            + (" ＋麺・丼のご注文分" if has_due else ""))


def build_daily_mail(summary: dict, sat_summary: dict | None, *, ctx: Any, due_summaries: list[dict],
                     now: datetime | None = None) -> tuple[str, str]:
    """日次メールの (件名, 本文)。"""
    subject = daily_subject(summary["date"], bool(sat_summary), len(due_summaries) > 0)
    body = build_mail_body(summary, sat_summary, ctx=ctx, due_summaries=due_summaries, now=now)
    return subject, body


# ===== 出勤土曜の控えと差分 =====


def snapshot_minimal(summary: dict) -> dict:
    """_saveSatSnapshot の minimal（キーの並びも GAS と同じ）。"""
    minimal = {"date": summary["date"], "byGroup": {}, "grandTotal": summary["grandTotal"],
               "groupOrder": summary["groupOrder"]}
    for g in summary["groupOrder"]:
        d = summary["byGroup"][g]
        m = {"total": d["total"], "names": list(d["names"])}
        for k in MENU_KEYS:
            m[k] = d.get(k) or 0
        minimal["byGroup"][g] = m
    return minimal


def snapshot_json(summary: dict) -> str:
    """JSON.stringify(minimal) と同じ文字列。"""
    return json.dumps(snapshot_minimal(summary), ensure_ascii=False, separators=(",", ":"))


_NAME_TYPE = re.compile(r"(.+?)（(.+?)）")


def parse_name_type(nt: Any) -> tuple[str, str]:
    """_parseNameType: '氏名（弁当）' → ('氏名', '弁当')。"""
    s = js_str(nt)
    m = _NAME_TYPE.fullmatch(s)
    return (m.group(1), m.group(2)) if m else (s, "")


def diff_sat_summary(snapshot: dict | None, current: dict) -> dict:
    """_diffSatSummary: {added: [氏名（種別）], removed: [...], changed: [{name, from, to}]}。"""
    snap: dict[str, str] = {}
    curr: dict[str, str] = {}
    if snapshot:
        for g in snapshot["groupOrder"]:
            for nt in snapshot["byGroup"][g].get("names") or []:
                name, typ = parse_name_type(nt)
                snap[name] = typ
    for g in current["groupOrder"]:
        for nt in current["byGroup"][g].get("names") or []:
            name, typ = parse_name_type(nt)
            curr[name] = typ
    added, removed, changed = [], [], []
    for name, typ in curr.items():
        if name not in snap:
            added.append(name + "（" + typ + "）")
        elif snap[name] != typ:
            changed.append({"name": name, "from": snap[name], "to": typ})
    for name, typ in snap.items():
        if name not in curr:
            removed.append(name + "（" + typ + "）")
    return {"added": added, "removed": removed, "changed": changed}


def has_changes(diff: dict) -> bool:
    return not (len(diff["added"]) == 0 and len(diff["removed"]) == 0 and len(diff["changed"]) == 0)


def build_sat_supplemental_body(sat_ymd: str, current: dict, diff: dict, now: datetime | None = None) -> str:
    """_buildSatSupplementalBody（出勤土曜の最終確定メールの本文）。"""
    sat_label = jp(sat_ymd)
    time_str = timeutil.to_jst(now or timeutil.now_jst()).strftime("%H:%M")
    changes = has_changes(diff)
    lines: list[str] = []
    add = lines.append
    add("総務ご担当者様")
    add("")
    add("お疲れ様です。")
    add("本日朝のメールでお知らせした明日（" + sat_label + "・出勤土曜）分の")
    if changes:
        add("お弁当注文に変更がありました。最終確定状況をご連絡いたします。")
    else:
        add("お弁当注文に変更はありませんでした。最終確定状況をご連絡いたします。")
    add("")
    add("■ 対象日: " + sat_label)
    add("■ 締切時刻: 本日15:00")
    add("■ 確定時刻: " + time_str)
    add("")
    add(LINE)
    add("【朝メールからの変更点】")
    add(LINE)
    add("▼ 追加: " + str(len(diff["added"])) + "件")
    for s in diff["added"]:
        add("　・" + s)
    add("▼ 取消: " + str(len(diff["removed"])) + "件")
    for s in diff["removed"]:
        add("　・" + s)
    add("▼ 種別変更: " + str(len(diff["changed"])) + "件")
    for c in diff["changed"]:
        add("　・" + c["name"] + "：" + c["from"] + " → " + c["to"])
    add("")
    add(LINE)
    add("【最終確定後の集計】")
    add(LINE)
    for g in current["groupOrder"]:
        add(_bento_line(g, _group(current, g)))
    add("")
    add(_bento_grand_line(current))
    early = [k for k in EARLY_MENU_KEYS if _num(current["grandTotal"], k) > 0]
    if early:
        add("▼ 麺・丼・特弁（金曜の朝に注文済み）：" + " / ".join(label(k) + js_str(_num(current["grandTotal"], k))
                                                   for k in early))
    add("")
    add(LINE)
    add("【最終 手配者名一覧】")
    add(LINE)
    for g in current["groupOrder"]:
        add("■ " + g + ":")
        lines.extend(_names_lines(_group(current, g), ["bento", "okazu"] + early))
    add("")
    add("※ 本メールは出勤土曜の前日15時の締切時点で、変更の有無に関わらず送信されます。")
    if early:
        add("※ 麺・丼・特弁は金曜の朝8時に確定しているため、このメールでは変わりません。")
    add("※ このメールはお弁当予約アプリより自動送信されています。")
    return "\n".join(lines)


def saturday_subject(sat_ymd: str, changes: bool) -> str:
    """sendSaturdaySupplementalMail の件名。"""
    return ("【お弁当注文表・" + ("追加変更" if changes else "変更なし") + "】明日（出勤土曜 " + mm_dd(sat_ymd)
            + "）分の最終確定")


def build_saturday_mail(sat_ymd: str, current: dict, snapshot: dict | None,
                        now: datetime | None = None) -> tuple[str, str, dict]:
    """出勤土曜の最終確定メールの (件名, 本文, 差分)。"""
    diff = diff_sat_summary(snapshot, current)
    return (saturday_subject(sat_ymd, has_changes(diff)), build_sat_supplemental_body(sat_ymd, current, diff, now),
            diff)


def add_days(ymd: str, n: int) -> str:
    """MenuService.addDays。"""
    return (_date(ymd) + timedelta(days=n)).isoformat()

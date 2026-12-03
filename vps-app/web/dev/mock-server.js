#!/usr/bin/env node
// 画面（api/app/templates の *.j2 と web/static）をサーバー無しで確かめるための見本サーバー。
// GAS 版（src/Code.gs の api_bootstrap・api_applyPatch、src/AdminApi.gs）と同じ形の固定データを返す。
// メール・Drive・集計ファイルは動かさない。業務の決まりは画面の確認に要る分だけ真似る（主なエラー文は GAS と同じ）。
//
//   node vps-app/web/dev/mock-server.js [port]        既定 8767
//
// ページ: /（予約画面）、/?page=admin（総務設定。&embed=1 で重ね窓の中の形）、/?page=admin&as=user（権限なし＝denied）。
//         Jinja の代わりに簡易置換で組み立てる（{{ 名前|e }}・{{ init_json|safe }}・{% if not embedded %}…{% endif %}）。
// ログイン: GET /__logout で未ログインにする。未ログインのページは /auth/login?next=… へ 302、
//           Sec-Fetch-Dest: iframe（または ?frame=1）のときは login_top を 200 で返す。RPC は 401。
//           /auth/login はリンクを押すとログインした扱いで next へ戻る。
// 呼び出しの記録: GET /__calls（関数名・引数・X-Idempotency-Key）。GET /__reset で記録と失敗の予約を消す。
// 失敗の見本: GET /__fail?status=500&count=1 で次の書き込み（api_applyPatch と api_admin_* の書き込み）を status で
//            失敗させる（処理はしない）。&after=1 は処理した後に status を返す（届いたのに応答が失敗）。
//            GET /__fail?status=401 で次の呼び出し（読むだけのものを含む）をログイン切れにする。
// 画面は nginx と同じ CSP（script-src 'self'）で返す（インラインの script を使うと動かない）。
'use strict';

const http = require('http');
const fs = require('fs');
const path = require('path');

const PORT = Number(process.argv[2]) || 8767;
const STATIC_DIR = path.join(__dirname, '..', 'static');
const TEMPLATE_DIR = path.join(__dirname, '..', '..', 'api', 'app', 'templates');

// ---- GAS 版の Config.gs と同じ値 ----
const APP_TITLE = 'お弁当予約';
const PORTAL_URL = 'https://script.google.com/a/macros/lineworks-local.info/s/AKfycbx2eyJMOYP9o--GPBuhY-pj071IIR6Kqb_0xALwwNzdLQZux0dIAlL3P9EoCucnzXA/exec';
const MENU_DEFS = [
  { key: 'bento', label: '弁当', sym: '○', price: 450, kind: 'always' },
  { key: 'okazu', label: 'おかずのみ', sym: 'お', price: 350, kind: 'always' },
  { key: 'men', label: '麺', sym: '麺', price: 450, kind: 'period' },
  { key: 'don', label: '丼', sym: '丼', price: 450, kind: 'period' },
  { key: 'toku', label: '特弁', sym: '特', price: 0, kind: 'day' }
];
const EARLY_KEYS = ['men', 'don', 'toku'];
const DEFAULT_NOTICE = '【価格改定のお知らせ】2025/10/16注文分より、お弁当の価格が変わりました\n（従来：¥400 → 新価格：¥450 ※麺・丼も同価格）';
const DEFAULT_WARNING = '※ 幕ノ内等は、このアプリケーションからはご注文いただけません。\nご希望の場合は、前日の15時までに総務までご連絡ください。';
const USER_EMAIL = 'shared@lineworks-local.info';
const WD = ['日', '月', '火', '水', '木', '金', '土'];

// ---- 日付（JST の yyyy-MM-dd） ----
function pad(n) { return String(n).padStart(2, '0'); }
function jstNow() { return new Date(Date.now() + 9 * 3600 * 1000); }
function ymdOf(d) { return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()); }
function today() { return ymdOf(jstNow()); }
function nowText() { const d = jstNow(); return ymdOf(d) + ' ' + pad(d.getUTCHours()) + ':' + pad(d.getUTCMinutes()) + ':' + pad(d.getUTCSeconds()); }
function addDays(ds, n) { const d = new Date(ds + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return ymdOf(d); }
function dow(ds) { return new Date(ds + 'T12:00:00Z').getUTCDay(); }

// ---- マスタ（workers_cache と同じく、同じコードの行が 2 つある） ----
const WORKERS = [
  { code: '1001', name: '今泉 勇二', dept: '総務部', location: '本社工場', staffType: '社員' },
  { code: '1002', name: '山田 太郎', dept: '製造部', location: '新工場', staffType: '社員' },
  { code: '1003', name: '鈴木 花子', dept: '製造部', location: '新工場', staffType: 'パート' },
  { code: '1004', name: '田中 一郎', dept: '設計部', location: '本社工場', staffType: '社員' },
  { code: '1005', name: '佐藤 次郎', dept: '品質保証部', location: '本社工場', staffType: '派遣' },
  { code: '1002', name: '山田 太郎', dept: '製造部', location: '新工場', staffType: '社員' }
];
function workerByCode(code) { return WORKERS.find(w => w.code === String(code)) || null; }

// カレンダー: 今日の 60 日前から 60 日後まで。2 週目の水曜を祝日、3 週目の土曜を出勤土曜にする。
const CALENDAR = [];
(function() {
  const t = today();
  for (let i = -60; i <= 60; i++) {
    const ds = addDays(t, i);
    const w = dow(ds);
    let type = w === 0 || w === 6 ? '休日' : '出勤';
    let note = '';
    if (i >= 7 && i < 14 && w === 3) { type = '祝日'; note = '見本の祝日'; }
    if (i >= 14 && i < 21 && w === 6) { type = '出勤土曜'; }
    CALENDAR.push({ date: ds, type: type, weekday: WD[w], note: note });
  }
})();
const calMap = {};
CALENDAR.forEach(c => { calMap[c.date] = c; });
function isOff(ds) { const c = calMap[ds]; return !!(c && (c.type === '休日' || c.type === '祝日')); }
function isWorkSat(ds) { const c = calMap[ds]; return !!(c && c.type === '出勤土曜'); }
function isHoliday(ds) { const w = dow(ds); return isOff(ds) || w === 0 || (w === 6 && !isWorkSat(ds)); }

// ---- 麺・丼の期間と特弁（menu_periods・tokuben） ----
let idSeq = 0;
function newId(prefix) { const d = jstNow(); return prefix + ymdOf(d).replace(/-/g, '') + pad(d.getUTCHours()) + pad(d.getUTCMinutes()) + pad(d.getUTCSeconds()) + (++idSeq); }
function firstBizFrom(ds) { let d = ds; for (let i = 0; i < 14 && isHoliday(d); i++) d = addDays(d, 1); return d; }
const PERIODS = [
  { id: 'P1', menu: 'men', name: '冬の温かい麺', from: addDays(today(), -10), to: addDays(today(), 20), active: true, flyerId: 'mock-flyer-men', flyerName: '麺のチラシ.pdf' },
  { id: 'P2', menu: 'don', name: '', from: addDays(today(), 3), to: addDays(today(), 12), active: true, flyerId: '', flyerName: '' }
];
const TOKUS = [
  { id: 'T1', date: firstBizFrom(addDays(today(), 9)), name: '特製すき焼き弁当', price: 900, active: true, flyerId: 'mock-flyer-toku', flyerName: '特弁.pdf' }
];
const ADMIN_LOG = [
  { at: addDays(today(), -2) + ' 10:15:00', who: USER_EMAIL, text: '期間を追加：麺「冬の温かい麺」 ' + PERIODS[0].from + '〜' + PERIODS[0].to }
];

// ---- 予約（reservations。取消は行の削除） ----
let RESERVATIONS = [];
(function() {
  const t = today();
  for (let i = -20; i <= 10; i++) {
    const ds = addDays(t, i);
    if (isHoliday(ds)) continue;
    RESERVATIONS.push(mkRow({ workerCode: '1001', workerName: '今泉 勇二', date: ds, orderState: i % 3 === 0 ? 'okazu' : 'bento', location: '本社工場' }));
    if (i % 2 === 0) RESERVATIONS.push(mkRow({ workerCode: '1002', workerName: '山田 太郎', date: ds, orderState: 'bento', location: '新工場' }));
  }
  const menDay = firstBizFrom(addDays(t, 5));
  RESERVATIONS = RESERVATIONS.filter(r => !(r.workerCode === '1002' && r.date === menDay));
  RESERVATIONS.push(mkRow({ workerCode: '1002', workerName: '山田 太郎', date: menDay, orderState: 'men', location: '新工場' }));
})();
function mkRow(c) {
  const w = workerByCode(c.workerCode);
  return { workerCode: String(c.workerCode), workerName: c.workerName || '', dept: w ? w.dept : '', staffType: w ? w.staffType : '',
    date: c.date, orderState: c.orderState, location: c.location || '', updatedAt: nowText(), updatedBy: USER_EMAIL };
}
function inRange(from, to) { return RESERVATIONS.filter(r => r.date >= from && r.date <= to).map(r => Object.assign({}, r)); }
function upsert(c) {
  const i = RESERVATIONS.findIndex(r => r.workerCode === String(c.workerCode) && r.date === c.date);
  if (!c.orderState) { if (i >= 0) RESERVATIONS.splice(i, 1); return null; }
  const row = mkRow(c);
  if (i >= 0) RESERVATIONS[i] = row; else RESERVATIONS.push(row);
  return Object.assign({}, row);
}

// ---- 受付の判定（MenuService と同じ考え方） ----
function ctxNow() { return { periods: PERIODS, tokus: TOKUS }; }
function offered(k, ds, ctx) {
  const m = MENU_DEFS.find(x => x.key === k);
  if (!m) return false;
  if (m.kind === 'always') return true;
  if (m.kind === 'day') return ctx.tokus.some(t => t.active && t.date === ds);
  return ctx.periods.some(p => p.active && p.menu === k && p.from <= ds && ds <= p.to);
}
function snapshot() { return { periods: PERIODS.map(p => Object.assign({}, p)), tokus: TOKUS.map(t => Object.assign({}, t)) }; }
function restore(s) { PERIODS.length = 0; s.periods.forEach(p => PERIODS.push(p)); TOKUS.length = 0; s.tokus.forEach(t => TOKUS.push(t)); }

function validateChange(c) {
  const t = today();
  if (!c) return '変更データが空です';
  if (!c.workerCode) return '作業員コードが必要です';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(c.date || ''))) return '日付形式が不正です (YYYY-MM-DD)';
  if (c.orderState && !MENU_DEFS.some(m => m.key === c.orderState)) return '注文状態が不正です: ' + c.orderState;
  if (c.date < t) return '過去の日付は変更できません';
  if (c.date > addDays(t, 14)) return '予約できるのは2週間先までです';
  if (c.orderState && isHoliday(c.date)) return '休日は注文できません';
  if (c.date === t && jstNow().getUTCHours() >= 8) return '当日分の締切(AM8:00)を過ぎています';
  if (c.orderState && EARLY_KEYS.indexOf(c.orderState) >= 0 && !offered(c.orderState, c.date, ctxNow())) {
    return MENU_DEFS.find(m => m.key === c.orderState).label + 'はこの日は受付していません';
  }
  return '';
}

// ---- 総務設定 ----
function countRange(menu, from, to) { return RESERVATIONS.filter(r => r.orderState === menu && r.date >= from && r.date <= to).length; }
function adminData() {
  return {
    me: USER_EMAIL,
    today: today(),
    nowIso: new Date().toISOString(),
    menus: MENU_DEFS,
    periods: PERIODS.map(p => Object.assign({}, p, { count: countRange(p.menu, p.from, p.to) })),
    tokus: TOKUS.map(t => Object.assign({}, t, { count: countRange('toku', t.date, t.date) })),
    workers: WORKERS.map(w => ({ code: w.code, name: w.name, dept: w.dept, location: w.location })),
    calendar: CALENDAR,
    log: ADMIN_LOG.slice(-50).reverse()
  };
}
function adminLog(text) { ADMIN_LOG.push({ at: nowText(), who: USER_EMAIL, text: text }); }
function isOrdered(menu, ds) {
  const now = jstNow();
  return now >= new Date(ds + 'T08:00:00Z') && menu !== '';
}
// AdminApi.gs の _withLockAndImpact_ と同じ流れ（反映 → 外れる予約を数える → 確認が要れば元に戻して needConfirm）
function withImpact(impactArg, logText, applyFn) {
  let impact = null, confirmedKeys = null;
  if (impactArg) {
    impact = typeof impactArg === 'string' ? impactArg : impactArg.how;
    confirmedKeys = typeof impactArg === 'string' ? null : (impactArg.keys || []);
    if (['keep', 'bento', 'cancel'].indexOf(impact) === -1) throw new Error('外れる予約の扱いが正しくありません。');
  }
  const t = today();
  const before = snapshot();
  const rs = RESERVATIONS.filter(r => r.date >= t && EARLY_KEYS.indexOf(r.orderState) >= 0).map(r => Object.assign({}, r));
  const offeredBefore = {};
  rs.forEach(r => { offeredBefore[r.workerCode + '_' + r.date] = offered(r.orderState, r.date, before); });
  applyFn();
  const after = ctxNow();
  const affected = rs.filter(r => offeredBefore[r.workerCode + '_' + r.date] && !offered(r.orderState, r.date, after));
  const keysNow = affected.map(r => r.workerCode + '_' + r.date).sort();
  const changed = confirmedKeys !== null && JSON.stringify(keysNow) !== JSON.stringify(confirmedKeys.slice().sort());
  if (affected.length > 0 && (!impact || changed)) {
    restore(before);
    return { ok: false, needConfirm: true, changed: changed,
      affected: affected.map(r => ({ key: r.workerCode + '_' + r.date, date: r.date, name: r.workerName, menu: r.orderState, ordered: isOrdered(r.orderState, r.date) })) };
  }
  if (affected.length > 0 && impact !== 'keep') {
    affected.forEach(r => upsert({ workerCode: r.workerCode, workerName: r.workerName, date: r.date, orderState: impact === 'bento' ? 'bento' : '', location: r.location }));
  }
  const how = { keep: '残す', bento: '弁当に切替', cancel: '取消' }[impact] || '';
  adminLog(logText + (affected.length > 0 ? '（外れた予約' + affected.length + '件を' + how + '）' : ''));
  return { ok: true, data: adminData() };
}
function ymd(v) { return String(v || '').slice(0, 10); }

// ---- RPC（仕様書 2-2 の 12 関数） ----
const RPC = {
  api_bootstrap: () => {
    const t = today();
    const monthStart = t.slice(0, 8) + '01';
    return {
      workers: WORKERS.map(w => Object.assign({}, w)),
      calendar: CALENDAR,
      reservations: inRange(addDays(t, -45), addDays(t, 45)),
      notice: DEFAULT_NOTICE,
      warning: DEFAULT_WARNING,
      rules: { deadlineHour: 8, satDeadlineHour: 15, earlyDeadlineHour: 8, reservationWindowDays: 14, monthStartDay: 16 },
      menus: MENU_DEFS,
      menuPeriods: PERIODS.filter(p => p.active && p.to >= monthStart).map(p => ({ id: p.id, menu: p.menu, name: p.name, from: p.from, to: p.to, flyerId: p.flyerId })),
      tokus: TOKUS.filter(x => x.active && x.date >= monthStart).map(x => ({ id: x.id, date: x.date, name: x.name, price: x.price, flyerId: x.flyerId })),
      isAdmin: true,
      adminUrl: 'http://127.0.0.1:' + PORT + '/?page=admin',
      currentUser: { email: USER_EMAIL, name: '' },
      today: t
    };
  },
  api_applyPatch: (changes) => {
    if (!changes || !Array.isArray(changes) || changes.length === 0) return [];
    return changes.map(c => {
      const key = c.workerCode + '_' + c.date;
      const cur = RESERVATIONS.find(r => r.workerCode + '_' + r.date === key);
      const err = validateChange(c);
      if (err) {
        return { success: false, workerCode: c.workerCode, date: c.date, row: null, error: err, permanent: true, current: cur ? Object.assign({}, cur) : null };
      }
      return { success: true, workerCode: c.workerCode, date: c.date, row: upsert(c), error: null };
    });
  },
  api_getReservationsInRange: (from, to) => inRange(from, to),
  api_admin_bootstrap: () => adminData(),
  api_admin_uploadFlyer: (f) => {
    if (!f || !f.base64) throw new Error('ファイルが空です。');
    if (!/^application\/pdf$|^image\//.test(String(f.mimeType || ''))) throw new Error('PDF か画像のファイルを選んでください。');
    if (Buffer.from(f.base64, 'base64').length > 10 * 1024 * 1024) throw new Error('ファイルが大きすぎます（10MBまで）。');
    const res = { fileId: newId('mock-file-'), fileName: String(f.name || ''), shared: true };
    adminLog('チラシを保存：' + res.fileName);
    return res;
  },
  api_admin_savePeriod: (p, impact) => {
    if (!p || (p.menu !== 'men' && p.menu !== 'don')) throw new Error('メニューを選んでください。');
    const from = ymd(p.from), to = ymd(p.to);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) throw new Error('開始日と終了日を入れてください。');
    if (to < from) throw new Error('終了日が開始日より前になっています。');
    const label = MENU_DEFS.find(m => m.key === p.menu).label;
    const text = (p.id ? '期間を編集：' : '期間を追加：') + label + (p.name ? '「' + p.name + '」' : '') + ' ' + from + '〜' + to + (p.active ? '' : '（停止中）');
    return withImpact(impact, text, () => {
      const row = { id: p.id || newId('P'), menu: p.menu, name: String(p.name || ''), from: from, to: to, active: !!p.active,
        flyerId: String(p.flyerId || ''), flyerName: String(p.flyerName || '') };
      const i = p.id ? PERIODS.findIndex(x => x.id === p.id) : -1;
      if (p.id && i < 0) throw new Error('この期間は、ほかの人が削除したようです。画面を開き直してください。');
      if (i >= 0) PERIODS[i] = row; else PERIODS.push(row);
    });
  },
  api_admin_setPeriodActive: (id, active, impact) => withImpact(impact, (active ? '期間を有効化：' : '期間を一時停止：') + id, () => {
    const p = PERIODS.find(x => x.id === id);
    if (!p) throw new Error('期間が見つかりません。');
    p.active = !!active;
  }),
  api_admin_deletePeriod: (id, impact) => withImpact(impact, '期間を削除：' + id, () => {
    const i = PERIODS.findIndex(x => x.id === id);
    if (i >= 0) PERIODS.splice(i, 1);
  }),
  api_admin_saveToku: (t, impact) => {
    if (!t) throw new Error('入力が空です。');
    const date = ymd(t.date);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('日付を入れてください。');
    if (!String(t.name || '').trim()) throw new Error('名前を入れてください。');
    if (isHoliday(date)) throw new Error(date + ' は休日です。営業日を選んでください。');
    const price = Math.max(0, Math.round(Number(t.price) || 0));
    const dup = TOKUS.filter(x => x.active && x.date === date && x.id !== String(t.id || ''))[0];
    if (dup) throw new Error(date + ' にはすでに特弁「' + dup.name + '」があります。1日に1つまでです。');
    const text = (t.id ? '特弁を編集：' : '特弁を追加：') + date + ' ' + t.name + ' ¥' + price;
    return withImpact(impact, text, () => {
      const row = { id: t.id || newId('T'), date: date, name: String(t.name).trim(), price: price, active: true,
        flyerId: String(t.flyerId || ''), flyerName: String(t.flyerName || '') };
      const i = t.id ? TOKUS.findIndex(x => x.id === t.id) : -1;
      if (t.id && i < 0) throw new Error('この特弁は、ほかの人が削除したようです。画面を開き直してください。');
      if (i >= 0) TOKUS[i] = row; else TOKUS.push(row);
    });
  },
  api_admin_deleteToku: (id, impact) => withImpact(impact, '特弁を削除：' + id, () => {
    const i = TOKUS.findIndex(x => x.id === id);
    if (i >= 0) TOKUS.splice(i, 1);
  }),
  api_admin_getReservation: (workerCode, date) => {
    const r = RESERVATIONS.find(x => x.workerCode === String(workerCode) && x.date === date);
    return { orderState: r ? r.orderState : '', location: r ? r.location : '', ordered: r ? isOrdered(r.orderState, date) : false };
  },
  api_admin_fixReservation: (fix) => {
    if (!fix || !String(fix.reason || '').trim()) throw new Error('理由を入れてください（履歴に残ります）。');
    const w = workerByCode(fix.workerCode);
    if (!w) throw new Error('作業員が見つかりません。');
    const cur = RESERVATIONS.find(x => x.workerCode === String(fix.workerCode) && x.date === fix.date);
    const from = cur ? cur.orderState : '';
    const to = fix.orderState || '';
    if (from === to) throw new Error('いまの予約と同じです。');
    upsert({ workerCode: w.code, workerName: w.name, date: fix.date, orderState: to, location: (cur && cur.location) || w.location });
    const lbl = k => (k ? MENU_DEFS.find(m => m.key === k).label : 'なし（取消）');
    adminLog('締切後の修正：' + fix.date + ' ' + w.name + ' ' + lbl(from) + ' → ' + lbl(to) + '（理由：' + String(fix.reason).trim() + '）');
    return { ok: true, ordered: from ? isOrdered(from, fix.date) : false, fromLabel: from ? lbl(from) : '', data: adminData() };
  }
};
const WRITE_FNS = ['api_applyPatch', 'api_admin_uploadFlyer', 'api_admin_savePeriod', 'api_admin_setPeriodActive',
  'api_admin_deletePeriod', 'api_admin_saveToku', 'api_admin_deleteToku', 'api_admin_fixReservation'];

// ---- ページ（Jinja の代わりの簡易置換） ----
function esc(s) {
  return String(s === null || s === undefined ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&#34;').replace(/'/g, '&#39;');
}
function jsonForScript(o) { return JSON.stringify(o).replace(/</g, '\\u003c').replace(/>/g, '\\u003e').replace(/&/g, '\\u0026'); }
function render(name, vars) {
  let s = fs.readFileSync(path.join(TEMPLATE_DIR, name), 'utf8');
  s = s.replace(/\{% if not embedded %\}([\s\S]*?)\{% endif %\}/g, (m, body) => (vars.embedded ? '' : body));
  s = s.replace(/\{\{ init_json\|safe \}\}/g, () => vars.init_json);
  s = s.replace(/\{\{ \(currentUserEmail or '([^']*)'\)\|e \}\}/g, (m, dflt) => esc(vars.currentUserEmail || dflt));
  s = s.replace(/\{\{ (\w+)\|e \}\}/g, (m, k) => esc(vars[k]));
  if (/\{\{|\{%/.test(s)) throw new Error('置換し残し: ' + name);
  return s;
}

let loggedIn = true;
let failNext = null; // { status, count, after }
const done = {}; // 二重押し対策のキー → 1 回目の結果（サーバーと同じく 2 回目は同じ結果を返す）
const calls = [];
// nginx と同じ CSP（仕様書 2-1。担当 F の nginx.conf に合わせる）。
const CSP = "default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline' https://fonts.googleapis.com; font-src https://fonts.gstatic.com; img-src 'self' data: blob:; frame-src 'self' https://drive.google.com; connect-src 'self'; frame-ancestors 'self'";
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'application/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.svg': 'image/svg+xml' };

function send(res, status, body, type, extra) {
  res.writeHead(status, Object.assign({ 'Content-Type': type || 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }, extra || {}));
  res.end(typeof body === 'string' || Buffer.isBuffer(body) ? body : JSON.stringify(body));
}
function sendPage(res, name, vars) {
  try { send(res, 200, render(name, vars), TYPES['.html'], { 'Content-Security-Policy': CSP }); } catch (e) { send(res, 500, String(e.message), 'text/plain; charset=utf-8'); }
}

http.createServer((req, res) => {
  const url = new URL(req.url, 'http://localhost');
  const origin = 'http://127.0.0.1:' + PORT;
  if (url.pathname === '/__calls') { return send(res, 200, calls); }
  if (url.pathname === '/__reset') { calls.length = 0; failNext = null; loggedIn = true; return send(res, 200, { ok: true }); }
  if (url.pathname === '/__logout') { loggedIn = false; return send(res, 200, { ok: true }); }
  if (url.pathname === '/__fail') {
    failNext = { status: Number(url.searchParams.get('status')) || 500, count: Number(url.searchParams.get('count')) || 1,
      after: url.searchParams.get('after') === '1' };
    return send(res, 200, { ok: true });
  }
  if (url.pathname === '/auth/login') {
    // ログイン画面の代わり。リンクを押すとログインした扱いで next へ戻る。
    const next = url.searchParams.get('next') || '/';
    const safe = /^\/(?!\/)/.test(next) ? next : '/';
    return send(res, 200, '<!doctype html><meta charset="utf-8"><title>mock login</title><p>見本サーバーのログイン画面</p>' +
      '<p><a id="back" href="/auth/mock-done?next=' + encodeURIComponent(safe) + '">ログインして戻る</a></p>', TYPES['.html']);
  }
  if (url.pathname === '/auth/mock-done') {
    loggedIn = true;
    const next = url.searchParams.get('next') || '/';
    res.writeHead(302, { Location: /^\/(?!\/)/.test(next) ? next : '/' });
    return res.end();
  }
  if (url.pathname.startsWith('/api/rpc/')) {
    const name = decodeURIComponent(url.pathname.slice('/api/rpc/'.length));
    let raw = '';
    req.on('data', c => { raw += c; });
    req.on('end', () => {
      let args = [];
      try { args = raw ? JSON.parse(raw) : []; } catch (e) { return send(res, 400, { ok: false, error: '入力が不正です' }); }
      const key = req.headers['x-idempotency-key'] || '';
      calls.push({ name: name, args: name === 'api_admin_uploadFlyer' ? '(省略)' : args, idempotencyKey: key });
      if (req.method !== 'POST') { return send(res, 405, { ok: false, error: 'POST だけを受けます' }); }
      if (!loggedIn || (failNext && failNext.status === 401)) {
        if (failNext && failNext.status === 401) failNext = null;
        return send(res, 401, { ok: false, error: 'ログインしてください。', login: '/auth/login' });
      }
      if (!Object.prototype.hasOwnProperty.call(RPC, name)) { return send(res, 501, { ok: false, error: '不明な関数です: ' + name }); }
      const write = WRITE_FNS.indexOf(name) >= 0;
      if (write && key && done[key]) { return send(res, 200, done[key]); }
      const fail = write && failNext && failNext.count > 0 ? failNext : null;
      if (fail) { fail.count--; if (fail.count <= 0) { failNext = null; } }
      if (fail && !fail.after) { return send(res, fail.status, { ok: false, error: 'サーバーでエラーが起きました。' }); }
      try {
        const body = { ok: true, result: RPC[name].apply(null, Array.isArray(args) ? args : []) };
        if (write && key) { done[key] = body; }
        if (fail) { return send(res, fail.status, { ok: false, error: 'サーバーでエラーが起きました。' }); }
        send(res, 200, body);
      } catch (e) {
        send(res, 400, { ok: false, error: e.message });
      }
    });
    return;
  }
  if (url.pathname.startsWith('/static/')) {
    const file = path.normalize(path.join(STATIC_DIR, url.pathname.slice('/static/'.length)));
    if (!file.startsWith(STATIC_DIR + path.sep)) { return send(res, 403, 'forbidden', 'text/plain'); }
    return fs.readFile(file, (err, buf) => {
      if (err) { return send(res, 404, 'not found', 'text/plain'); }
      send(res, 200, buf, TYPES[path.extname(file)] || 'application/octet-stream', { 'Content-Security-Policy': CSP });
    });
  }
  if (url.pathname !== '/') { return send(res, 404, 'not found', 'text/plain'); }
  // ページ（api の pages.py の代わり）
  if (!loggedIn) {
    const loginUrl = '/auth/login?next=' + encodeURIComponent(url.pathname + url.search);
    if (req.headers['sec-fetch-dest'] === 'iframe' || url.searchParams.get('frame') === '1') {
      return sendPage(res, 'login_top.html.j2', { appTitle: APP_TITLE, loginUrl: loginUrl });
    }
    res.writeHead(302, { Location: loginUrl });
    return res.end();
  }
  const init = { INIT_TODAY: today(), INIT_CURRENT_USER_EMAIL: USER_EMAIL };
  const base = { appTitle: APP_TITLE, portalUrl: PORTAL_URL, todayStr: today(), currentUserEmail: USER_EMAIL,
    appUrl: origin + '/', embedded: url.searchParams.get('embed') === '1', init_json: jsonForScript(init) };
  if (url.searchParams.get('page') === 'admin') {
    return sendPage(res, url.searchParams.get('as') === 'user' ? 'denied.html.j2' : 'admin.html.j2', base);
  }
  return sendPage(res, 'index.html.j2', base);
}).listen(PORT, '127.0.0.1', () => {
  console.log('mock server: http://127.0.0.1:' + PORT + '/');
});

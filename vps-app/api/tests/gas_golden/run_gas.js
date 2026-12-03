/*
 * GAS 版のコード（src/Config.gs・SheetService.gs・MenuService.gs・ReportService.gs・MailService.gs）を
 * そのまま Node で動かし、メールの件名・本文と、月度ファイル・一時ファイルのセルの中身を golden.json に書く。
 *
 *   node run_gas.js <src のフォルダ> <fixtures.json> <書き出し先 golden.json>
 *
 * Google のサービス（SpreadsheetApp・DriveApp・MailApp など）は、ここで偽物を作って差し込む。
 * GAS のコードには手を入れない（読み込むだけ）。
 */
'use strict';

const fs = require('fs');
const path = require('path');
const vm = require('vm');

const [srcDir, fixturesPath, outPath] = process.argv.slice(2);
// GAS のスクリプトのタイムゾーン（appsscript.json の Asia/Tokyo）と同じにする（getMonthKey が getDate() などを使うため）
process.env.TZ = 'Asia/Tokyo';
if (new Date('2026-01-01T00:00:00Z').getHours() !== 9) {
  console.error('タイムゾーンを Asia/Tokyo にできませんでした');
  process.exit(2);
}
const fixtures = JSON.parse(fs.readFileSync(fixturesPath, 'utf8'));
// Cutover.gs: getSourceSpreadsheet と時刻の関数が先頭で移転モードを見る（MIGRATED_TO_URL が無ければ今と同じ）
const FILES = ['Config.gs', 'Cutover.gs', 'SheetService.gs', 'MenuService.gs', 'ReportService.gs', 'MailService.gs'];
const code = FILES.map(f => fs.readFileSync(path.join(srcDir, f), 'utf8')).join('\n;\n');

function clone(v) { return JSON.parse(JSON.stringify(v)); }

function jstFields(date) {
  const d = new Date(date.getTime() + 9 * 3600 * 1000);
  const p = n => ('0' + n).slice(-2);
  return {
    yyyy: String(d.getUTCFullYear()), MM: p(d.getUTCMonth() + 1), dd: p(d.getUTCDate()),
    HH: p(d.getUTCHours()), mm: p(d.getUTCMinutes()), ss: p(d.getUTCSeconds())
  };
}
function formatDate(date, tz, fmt) {
  if (tz !== 'Asia/Tokyo') throw new Error('unexpected tz ' + tz);
  const fields = jstFields(date);
  return fmt.replace(/yyyy|MM|dd|HH|mm|ss/g, t => fields[t]);
}

// ===== 偽のスプレッドシート（セルの値・背景色・太字・固定・列幅の自動調整を覚える） =====
let nextId = 1;
class FakeSheet {
  constructor(name) { this.name = name; this.clear(); this.frozenRows = 0; this.frozenCols = 0; this.autoResized = []; }
  clear() { this.values = {}; this.bg = {}; this.bold = {}; }
  getName() { return this.name; }
  setFrozenRows(n) { this.frozenRows = n; }
  setFrozenColumns(n) { this.frozenCols = n; }
  autoResizeColumns(start, n) { for (let i = 0; i < n; i++) this.autoResized.push(start + i); }
  autoResizeColumn(c) { this.autoResized.push(c); }
  getRange(row, col, nr, nc) { return new FakeRange(this, row, col, nr || 1, nc || 1); }
  dump() {
    // セルは "行,列"（1 始まり）→ 値。空のセル・色なし・太字でないセルは載せない
    const sorted = m => {
      const out = {};
      Object.keys(m).sort((a, b) => {
        const [ar, ac] = a.split(',').map(Number), [br, bc] = b.split(',').map(Number);
        return ar - br || ac - bc;
      }).forEach(k => { out[k] = m[k]; });
      return out;
    };
    return {
      name: this.name, frozenRows: this.frozenRows, frozenColumns: this.frozenCols,
      autoResizedColumns: Array.from(new Set(this.autoResized)).sort((a, b) => a - b),
      values: sorted(this.values), backgrounds: sorted(this.bg), bold: Object.keys(sorted(this.bold))
    };
  }
}
class FakeRange {
  constructor(sheet, row, col, nr, nc) { Object.assign(this, { sheet, row, col, nr, nc }); }
  _each(fn) {
    for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) fn(this.row + i + ',' + (this.col + j), i, j);
    return this;
  }
  setValues(vals) {
    if (vals.length !== this.nr || vals.some(r => r.length !== this.nc)) throw new Error('setValues の大きさが違います');
    return this._each((k, i, j) => { const v = vals[i][j]; if (v === '' || v === null) delete this.sheet.values[k]; else this.sheet.values[k] = v; });
  }
  setFontWeight(w) { return this._each(k => { if (w === 'bold') this.sheet.bold[k] = true; else delete this.sheet.bold[k]; }); }
  setBackground(c) { return this._each(k => { if (c) this.sheet.bg[k] = c; else delete this.sheet.bg[k]; }); }
  setBackgrounds(bgs) { return this._each((k, i, j) => { const c = bgs[i][j]; if (c) this.sheet.bg[k] = c; else delete this.sheet.bg[k]; }); }
  getValues() { throw new Error('not used'); }
}
class FakeSpreadsheet {
  constructor(name) { this.id = 'ss' + (nextId++); this.name = name; this.sheets = [new FakeSheet('シート1')]; this.trashed = false; }
  getId() { return this.id; }
  getName() { return this.name; }
  getSheets() { return this.sheets.slice(); }
  getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; }
  insertSheet(n) { const s = new FakeSheet(n); this.sheets.push(s); return s; }
  deleteSheet(s) { this.sheets = this.sheets.filter(x => x !== s); }
  dump() { return { name: this.name, sheets: this.sheets.map(s => s.dump()) }; }
}

// ===== 1 つのシナリオを動かす =====
function runScenario(sc) {
  const data = clone(fixtures.base);
  Object.assign(data, clone(sc.data || {}));
  const props = {};
  const mails = [];
  const logs = [];
  const books = {};          // id → FakeSpreadsheet
  const folderFiles = [];     // 出力フォルダの中のファイル（id）
  let nowMs = 0;

  function tab(name) {
    const key = { workers_cache: 'workers', calendar_cache: 'calendar', reservations: 'reservations', mail_recipients: 'mail_recipients',
                  menu_periods: 'menu_periods', tokuben: 'tokuben' }[name];
    if (!key) throw new Error('unexpected sheet ' + name);
    const rows = data[key];
    return {
      getLastRow: () => rows.length + 1,
      getRange: (r, c, nr, nc) => ({
        getValues: () => rows.slice(r - 2, r - 2 + nr).map(row => { const out = []; for (let j = 0; j < nc; j++) out.push(row[c - 1 + j] === undefined ? '' : row[c - 1 + j]); return out; })
      })
    };
  }

  const ctx = {
    console,
    Logger: { log: m => logs.push(String(m)) },
    Utilities: {
      formatDate,
      base64Decode: () => { throw new Error('not used'); },
      newBlob: () => { throw new Error('not used'); }
    },
    PropertiesService: { getScriptProperties: () => ({
      getProperty: k => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = String(v); }, deleteProperty: k => { delete props[k]; }
    }) },
    LockService: { getDocumentLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) },
    MailApp: { sendEmail: (to, subject, body, options) => {
      mails.push({ to, subject, body, attachments: ((options || {}).attachments || []).map(b => b.name) });
    } },
    UrlFetchApp: { fetch: () => ({ getResponseCode: () => 200, getBlob: () => ({ name: '', setName(n) { this.name = n; return this; } }) }) },
    ScriptApp: { getOAuthToken: () => 'token' },
    Session: { getActiveUser: () => ({ getEmail: () => '' }) },
    SpreadsheetApp: {
      create: name => { const ss = new FakeSpreadsheet(name); books[ss.id] = ss; return ss; },
      openById: id => books[id],
      flush: () => {}
    },
    DriveApp: {
      getFolderById: () => ({
        getFilesByName: name => {
          const hits = folderFiles.filter(id => books[id].name === name && !books[id].trashed);
          return { hasNext: () => hits.length > 0, next: () => ({ getId: () => hits.shift() }) };
        }
      }),
      getFileById: id => ({
        moveTo: () => { folderFiles.push(id); },
        setTrashed: t => { books[id].trashed = t; }
      }),
      getRootFolder: () => ({ removeFile: () => {} })
    }
  };
  vm.createContext(ctx);
  vm.runInContext(
    'var __RealDate = Date; var __now = 0;' +
    'Date = class extends __RealDate { constructor(...a) { if (a.length === 0) super(__now); else super(...a); } static now() { return __now; } };',
    ctx);
  vm.runInContext(code, ctx, { filename: 'gas.js' });
  // シートの読み書きは偽のタブへ（Config.gs の getOrCreateSheet を差し替える）
  ctx.getOrCreateSheet = name => tab(name);

  function setNow(text) {
    nowMs = new Date(text.replace(' ', 'T') + '+09:00').getTime();
    vm.runInContext('__now = ' + nowMs + ';', ctx);
  }

  const out = [];
  sc.steps.forEach(step => {
    const before = { mails: mails.length, books: Object.keys(books).length };
    if (step.op === 'mutate') {
      (step.delete || []).forEach(([codeV, date]) => {
        data.reservations = data.reservations.filter(r => !(r[0] === codeV && r[4] === date));
      });
      (step.set || []).forEach(([codeV, date, state]) => {
        data.reservations.forEach(r => { if (r[0] === codeV && r[4] === date) r[5] = state; });
      });
      (step.add || []).forEach(r => data.reservations.push(r));
      out.push({ op: 'mutate' });
      return;
    }
    setNow(step.now);
    if (step.op === 'daily') vm.runInContext('dailyReportJob()', ctx);
    else if (step.op === 'saturday') vm.runInContext('saturdayDeadlineMailJob()', ctx);
    else throw new Error('unknown op ' + step.op);
    const newBooks = Object.keys(books).slice(before.books);
    out.push({
      op: step.op, now: step.now,
      mails: mails.slice(before.mails),
      props: clone(props),
      monthFile: step.op === 'daily' ? (() => {
        const key = vm.runInContext('ReportService.getMonthKey(new Date())', ctx);
        const id = folderFiles.find(i => books[i].name === 'お弁当予約_総務管理_' + key);
        return id ? books[id].dump() : null;
      })() : undefined,
      tempFiles: step.op === 'saturday' ? newBooks.map(id => Object.assign(books[id].dump(), { trashed: books[id].trashed })) : undefined,
      logs: logs.splice(0).filter(l => /error|failed/i.test(l))
    });
  });
  return out;
}

const result = { scenarios: {}, monthKeys: {} };
fixtures.scenarios.forEach(sc => { result.scenarios[sc.name] = runScenario(sc); });
{
  const ctx = { console, Logger: { log() {} }, Utilities: { formatDate } };
  vm.createContext(ctx);
  vm.runInContext(code, ctx);
  fixtures.month_keys.forEach(d => {
    result.monthKeys[d] = vm.runInContext('ReportService.getMonthKey(' + JSON.stringify(d) + ')', ctx);
  });
}
fs.writeFileSync(outPath, JSON.stringify(result, null, 1) + '\n', 'utf8');

// Cutover.gs - VPS 版（https://bento.lineworks-local.net/）への切り替え（移転モード）
//
// スクリプトのプロパティ MIGRATED_TO_URL に新しいアドレスが入っている間だけ「移転モード」。
// プロパティが無ければ、今までと同じ動き（この判定でプロパティを読む以外は何も変えない）。
//
// 移転モードのとき:
// - doGet: 先頭で、新しいアドレスへの案内ページを返す（?page=admin なら新しいアドレスの /?page=admin）。
// - 画面から呼ばれる関数（api_* 12 個。Code.gs・AdminApi.gs）は、先頭の assertNotMigrated_() で止まる。
// - データのスプレッドシートを開く入口 getSourceSpreadsheet()（Config.gs）でも止める。手で動かす関数
//   （previewDailyMail・debugMailSetup・firstTimeSetup など）もシートはここを通るので、書き込みが漏れない（罠 47）。
// - 時刻のトリガーの関数（MIGRATION_TRIGGER_FUNCTIONS）は、先頭の skipBecauseMigrated_() で何もせずに戻る。
//
// 止める理由: 切り替えの後は VPS が正で、毎晩（戻せる期間は毎時）このスプレッドシートへ書き出す。
// GAS から書かれると、その書き出しで上書きされて消える。
//
// 下の運用関数は、スクリプトの持ち主（imaizumi@）が GAS エディタから手で実行する（罠 48・81・92）。
// 手順は docs/cutover-runbook.md。

var MIGRATED_TO_URL_KEY = 'MIGRATED_TO_URL';

// 移転先の形（https だけ。空白・引用符・山かっこを含まない）
var MIGRATED_TO_URL_PATTERN_ = /^https:\/\/[^\s"'<>]+$/;

// 切り替え当日に enterMigrationModeForBento が入れる値（既定値としては使わない）
var BENTO_MIGRATION_URL_ = 'https://bento.lineworks-local.net/';

// 運用関数を動かせる人（スクリプトの持ち主）
var CUTOVER_OWNER_EMAIL_ = 'imaizumi@lineworks-local.info';

// このプロジェクトの時刻のトリガー（Triggers.gs の setupTriggers が作る 4 つ）
var MIGRATION_TRIGGER_FUNCTIONS = ['syncAll', 'dailyReportJob', 'saturdayDeadlineMailJob', 'updateAdminSheetsForToday'];

// 移転モードで画面の関数を止めたときの文（画面はこの文をそのまま出す）
var MIGRATION_STOP_MESSAGE_ = 'お弁当予約は新しい場所に移りました。画面を開き直してください。';

// 実行ごとに 1 回だけプロパティを読む（getSourceSpreadsheet は 1 回の実行で何度も呼ばれるため）
var _migratedToUrlCache_ = null;

function getMigratedToUrl_() {
  if (_migratedToUrlCache_ !== null) return _migratedToUrlCache_;
  try {
    var v = String(PropertiesService.getScriptProperties().getProperty(MIGRATED_TO_URL_KEY) || '').trim();
    _migratedToUrlCache_ = v;
    return v;
  } catch (e) {
    // プロパティが読めないときは今までと同じ動きにする（キャッシュしない）
    Logger.log('getMigratedToUrl_: プロパティを読めませんでした: ' + e.message);
    return '';
  }
}

function invalidateMigrationCache_() {
  _migratedToUrlCache_ = null;
}

function isMigrationMode_() {
  return !!getMigratedToUrl_();
}

function isValidMigrationUrl_(url) {
  return MIGRATED_TO_URL_PATTERN_.test(String(url == null ? '' : url).trim());
}

// 'https://bento.lineworks-local.net/' の形（末尾の / は 1 つ）
function migrationBaseUrl_(url) {
  return String(url == null ? '' : url).trim().replace(/\/+$/, '') + '/';
}

// 画面の関数と getSourceSpreadsheet の先頭で呼ぶ。移転モードなら例外にする。
function assertNotMigrated_() {
  if (isMigrationMode_()) {
    throw new Error(MIGRATION_STOP_MESSAGE_);
  }
}

// トリガーの関数の先頭で呼ぶ。移転モードなら true（呼び出し側は何もせずに戻る）。
function skipBecauseMigrated_(fnName) {
  if (!isMigrationMode_()) return false;
  Logger.log(fnName + ': 移転モード（' + getMigratedToUrl_() + '）のため何もしません');
  return true;
}

// ===== doGet の移転ページ =====

function escapeHtmlCutover_(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

// page=admin だけを引き継ぐ（ほかの引数は捨てる）
function migratedTargetUrl_(url, page) {
  var base = migrationBaseUrl_(url);
  return page === 'admin' ? base + '?page=admin' : base;
}

// doGet の先頭で、移転モードのときだけ呼ぶ。
// ボタンは target="_blank"（別のタブで開く。社内ポータルとの取り決め 2026-12-03：ポータルの枠の中で画面全体を動かさない）。
// 自動の移動（window.top.location）は入れない。このページは新しい社内ポータルのタブ（iframe）の中にも
// 出るので、押す前にポータルごと別の画面へ移ってしまうため（ブラウザが止めることもある。罠 29）。
// 押したときだけ移るボタンにする。
function renderMigratedPage_(e) {
  var title = APP_TITLE + '（移転のお知らせ）';
  var url = getMigratedToUrl_();
  if (!isValidMigrationUrl_(url)) {
    Logger.log('renderMigratedPage_: ' + MIGRATED_TO_URL_KEY + ' の形が正しくないため、固定の文を出します');
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html><head><meta charset="utf-8"></head>' +
      '<body style="font-family:sans-serif;margin:40px 16px">' +
      '<p>お弁当予約は新しい場所に移ります。新しいアドレスは総務にお問い合わせください。</p>' +
      '</body></html>')
      .setTitle(title)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  var page = (e && e.parameter && e.parameter.page) || '';
  var target = migratedTargetUrl_(url, page);
  var html = [
    '<!DOCTYPE html><html><head><meta charset="utf-8">',
    '<meta name="viewport" content="width=device-width, initial-scale=1">',
    '<base target="_blank">',
    '<style>body{font-family:sans-serif;margin:40px 16px;line-height:1.7;color:#222}',
    '.go{display:inline-block;padding:18px 36px;font-size:22px;font-weight:bold;color:#fff;background:#b5651d;',
    'border-radius:8px;text-decoration:none}.url{font-size:14px;color:#555;word-break:break-all}</style></head><body>',
    '<h1 style="font-size:20px">お弁当予約は新しい場所に移ります</h1>',
    '<p>お弁当予約は新しい場所に移ります。少しお待ちのうえ、画面を開き直してください。</p>',
    '<p><a class="go" href="' + escapeHtmlCutover_(target) + '" target="_blank" rel="noopener">新しい場所で開く</a></p>',
    '<p class="url">新しいアドレス: ' + escapeHtmlCutover_(migrationBaseUrl_(url)) +
      '<br>ブックマークをお使いの方は、差し替えをお願いします。</p>',
    '</body></html>'
  ].join('');
  return HtmlService.createHtmlOutput(html)
    .setTitle(title)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ===== 運用関数を動かしてよい人の確認（罠 48・81・92） =====
// Web アプリは持ち主として実行されるが、画面（google.script.run）から呼ぶと「操作している人」は
// 利用者のアカウントになるので、持ち主以外は通らない。エディタから持ち主が実行すれば通る。
// マニフェストに userinfo.email があること（無いとエディタからの実行でメールが空になる。罠 81）。

function assertCutoverOperator_() {
  var active = '';
  var effective = '';
  try { active = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase(); } catch (e1) { active = ''; }
  try { effective = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase(); } catch (e2) { effective = ''; }
  if (!active || !effective || active !== effective || active !== CUTOVER_OWNER_EMAIL_) {
    throw new Error('この操作は、スクリプトの持ち主が GAS エディタから実行してください。');
  }
  return active;
}

function triggerHandlers_() {
  return ScriptApp.getProjectTriggers().map(function(t) { return t.getHandlerFunction(); });
}

// ===== GAS エディタから実行する運用関数 =====

// 例: enterMigrationMode('https://bento.lineworks-local.net/')
// アドレスは必ず引数で渡す（既定値を持たない）。エディタからは下の enterMigrationModeForBento を使う。
function enterMigrationMode(url) {
  assertCutoverOperator_();
  return enterMigrationMode_(url);
}

// エディタの実行ボタンは引数を渡せないので、切り替え当日はこれを実行する。
function enterMigrationModeForBento() {
  assertCutoverOperator_();
  return enterMigrationMode_(BENTO_MIGRATION_URL_);
}

function enterMigrationMode_(url) {
  var value = String(url == null ? '' : url).trim();
  if (!isValidMigrationUrl_(value)) {
    throw new Error('移転先は https:// で始まる形で、引数に渡してください: ' + value);
  }
  value = migrationBaseUrl_(value);
  PropertiesService.getScriptProperties().setProperty(MIGRATED_TO_URL_KEY, value);
  invalidateMigrationCache_();
  Logger.log('移転モードにしました: ' + value);
  return value;
}

// 戻すとき。プロパティを消して、今までと同じ動きに戻す。トリガーは restoreTriggersAfterRollback で戻す。
function exitMigrationMode() {
  assertCutoverOperator_();
  PropertiesService.getScriptProperties().deleteProperty(MIGRATED_TO_URL_KEY);
  invalidateMigrationCache_();
  Logger.log('移転モードを外しました。');
  return true;
}

// 時刻のトリガー（MIGRATION_TRIGGER_FUNCTIONS）を消す。ほかの関数のトリガーは消さずにログに出す。
// 見えるのは実行している人のトリガーだけ。ほかの人の分は GAS の「トリガー」画面で確かめる。
function removeAllTriggersForMigration() {
  assertCutoverOperator_();
  var removed = [];
  ScriptApp.getProjectTriggers().forEach(function(t) {
    var fn = t.getHandlerFunction();
    if (MIGRATION_TRIGGER_FUNCTIONS.indexOf(fn) !== -1) {
      var id = '';
      try { id = String(t.getUniqueId()); } catch (e) { id = ''; }
      ScriptApp.deleteTrigger(t);
      removed.push(fn + (id ? ' (' + id + ')' : ''));
    }
  });
  var left = triggerHandlers_();
  Logger.log('削除したトリガー: ' + (removed.length ? removed.join(', ') : 'なし') +
    '\n残っているトリガー: ' + (left.length ? left.join(', ') : 'なし'));
  return { removed: removed, left: left };
}

// 戻すとき（exitMigrationMode の後）。今のコードの setupTriggers で 4 つのトリガーを作り直す
// （setupTriggers は既存のトリガーを全部消してから作るので、2 回実行しても重ならない）。
function restoreTriggersAfterRollback() {
  assertCutoverOperator_();
  invalidateMigrationCache_();
  if (isMigrationMode_()) {
    throw new Error('移転モードのままです。先に exitMigrationMode を実行してください。');
  }
  setupTriggers();
  var after = triggerHandlers_();
  Logger.log('トリガー（後）: ' + (after.length ? after.join(', ') : 'なし'));
  return after;
}

// 今の状態（移転モードか、トリガーの一覧）をログに出す。何も変えない。シートを開かない。
function showMigrationStatus() {
  assertCutoverOperator_();
  invalidateMigrationCache_();
  var status = { migratedTo: getMigratedToUrl_(), triggers: triggerHandlers_() };
  Logger.log('移転モード: ' + (status.migratedTo || '（なし。今までと同じ動き）') +
    '\nトリガー: ' + (status.triggers.length ? status.triggers.join(', ') : 'なし'));
  return status;
}

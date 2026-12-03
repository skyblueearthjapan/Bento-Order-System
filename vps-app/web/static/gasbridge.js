// VPS 版: GAS の google.script.run の代わりに、サーバーの POST /api/rpc/<関数名> を呼ぶ。
// 予約画面（ui.js の GasPromise.call）と総務設定（admin.js の call）の両方がこれを使う。
// - 本文は引数の JSON 配列。200 の {ok:true,result} で resolve し、それ以外はサーバーの文言を
//   .message に持つ Error で reject する（GAS 版の withFailureHandler と同じく、画面は err.message を表示する）。
// - 401（ログイン切れ・未ログイン）はログイン画面へ移る。埋め込みの中なら画面全体（window.top）を移し、
//   移せないとき（ほかのサイトの枠の中）は「ログイン」ボタン（target="_top"）を出す。
// - 総務設定の書き込み（api_admin_* の書き込み）には操作ごとに X-Idempotency-Key を付ける。
//   同じ操作（関数名と引数が同じ）の再送では同じキーを使い、200（成功）か 400（業務エラー）が来たら捨てる。
//   通信エラー・5xx・409（処理中）では、サーバーで処理が済んでいるかもしれないので残す。
//   api_applyPatch には付けない（同じ値の再送は無害。保存の流れを変えない）。
(function() {
  'use strict';

  var IDEMPOTENT_FNS = ['api_admin_uploadFlyer', 'api_admin_savePeriod', 'api_admin_setPeriodActive',
    'api_admin_deletePeriod', 'api_admin_saveToku', 'api_admin_deleteToku', 'api_admin_fixReservation'];
  var opKeys = {};
  var goingToLogin = false;

  function newIdempotencyKey() {
    if (window.crypto && typeof window.crypto.randomUUID === 'function') { return window.crypto.randomUUID(); }
    var bytes = new Uint8Array(16);
    window.crypto.getRandomValues(bytes);
    var hex = '';
    for (var i = 0; i < bytes.length; i++) { hex += (bytes[i] < 16 ? '0' : '') + bytes[i].toString(16); }
    return hex;
  }

  function loginUrl(loc) {
    return '/auth/login?next=' + encodeURIComponent(loc.pathname + loc.search);
  }

  // ほかのサイトの枠の中で、画面全体を移せないときに出す（login_top.html.j2 と同じ形）
  function showLoginTop() {
    var box = document.getElementById('loginTopBox');
    if (box) { return; }
    box = document.createElement('div');
    box.id = 'loginTopBox';
    box.style.cssText = 'position:fixed;inset:0;z-index:5000;display:flex;justify-content:center;align-items:center;' +
      'padding:16px;background:rgba(40,30,15,0.5)';
    var inner = document.createElement('div');
    inner.style.cssText = 'background:#fff;border-radius:14px;padding:22px 24px;max-width:420px;text-align:center;' +
      'border-left:4px solid #e8a33c;box-shadow:0 4px 20px rgba(90,60,20,0.2);font-size:14px;color:#5a4a3a;line-height:1.8';
    var p = document.createElement('p');
    p.style.cssText = 'margin-bottom:14px';
    p.textContent = 'ログインの有効期限が切れました。「ログイン」を押して、ログインし直してください。';
    var a = document.createElement('a');
    a.className = 'portal-btn';
    a.href = loginUrl(window.location);
    a.target = '_top';
    a.textContent = 'ログイン';
    inner.appendChild(p);
    inner.appendChild(a);
    box.appendChild(inner);
    document.body.appendChild(box);
  }

  function goToLogin() {
    if (goingToLogin) { return; }
    goingToLogin = true;
    if (window.top === window.self) {
      window.location.href = loginUrl(window.location);
      return;
    }
    try {
      // 同じ origin の枠（総務設定の重ね窓）なら、予約画面ごとログインへ移す
      var top = window.top;
      var url = loginUrl(top.location);
      top.location.href = url;
    } catch (e) {
      showLoginTop();
    }
  }

  function gasRpc(name, args) {
    var headers = { 'Content-Type': 'application/json' };
    var body = JSON.stringify(args || []);
    var opSig = '';
    if (IDEMPOTENT_FNS.indexOf(name) >= 0) {
      opSig = name + '\u0000' + body;
      if (!Object.prototype.hasOwnProperty.call(opKeys, opSig)) { opKeys[opSig] = newIdempotencyKey(); }
      headers['X-Idempotency-Key'] = opKeys[opSig];
    }
    return fetch('/api/rpc/' + encodeURIComponent(name), {
      method: 'POST',
      headers: headers,
      body: body,
      credentials: 'same-origin'
    }).then(function(res) {
      if (opSig && (res.status === 200 || res.status === 400)) { delete opKeys[opSig]; }
      if (res.status === 401) {
        goToLogin();
        throw new Error('ログインの有効期限が切れました。ログイン画面へ移ります。');
      }
      return res.json().then(function(data) {
        if (res.status === 200 && data && data.ok) { return data.result; }
        throw new Error((data && data.error) || ('サーバーでエラーが発生しました（' + res.status + '）'));
      }, function() {
        throw new Error('サーバーでエラーが発生しました（' + res.status + '）');
      });
    }, function() {
      throw new Error('通信できませんでした。ネットワークの状態を確かめて、もう一度お試しください。');
    });
  }

  window.gasRpc = gasRpc;
})();

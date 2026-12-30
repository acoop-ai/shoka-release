// 年末商品の消化率表の画面（0.3.0）: 会社の4ドメインでログイン → 窓口（GAS）から計画の本・ひな形・入れた実績を1回でもらう。
//   1 実績を入れる＝ブラウザで読んで窓口へ。計画に無い商品も覚え、数えるのは計画の商品だけ（同じ中身は何回入れても1回分）。
//   2 確かめて保存する＝保存する Excel（見本の形・式のまま）をそのまま描く（役員資料・部門損益と同じ Excel の表示の部品）。
//     店舗間移動（0.6.0）＝商品・持ち出す店・持ち込む店・日・数を入れると、2つの店の計画（送り込みの数）が変わる。表の矢印を押すと相手の店へ。
//   3 管理（PO だけ）＝計画の本・ひな形の入れ替えと記録。入れた実績を外すのも PO だけ（窓口が毎回確かめる。画面で隠すのは見た目だけ）。
//   信頼境界: 入れたファイル・窓口の返事は、どれも確かめる前の値。画面に出す字は esc() か textContent を通す。
(function () {
  'use strict';
  var C = window.APP_CONFIG || {};
  var S = window.Shoka, NY = window.ShokaNewYear, F = window.ShokaFormSample, FS = window.ShokaFormShan, BK = window.BumonBook, V = window.BumonView, X = window.YakuinXlsx;
  var APP_BUILD = 'shoka-web-0.9.2'; // 画面の版（公開のたびに上げる・index.html の ?v= とそろえる）
  var MB = window.Mitsubachi || null; // ミツバチの部品（_共通/ミツバチ の写し・直すのは正だけ）
  var SESSION_KEY = 'shoka-session-v1';
  // 表の形（PO 2026-12-21）: 店舗向け＝見本 3-1/3-2 の形（店ごとのシート）・本部向け＝バイヤーの進捗リストの縦の形。その人のブラウザが覚え、どの商品群も出力も同じ形
  var FORM_KEY = 'shoka-form-v1';
  var FORMS = [{ v: 'store', t: '店舗向け' }, { v: 'hq', t: '本部向け' }];
  var PUT_MAX = 40, PUT_MAX_CHARS = 3000000; // 1回で窓口に送る本数・字数（窓口の REC_MAX_PUT・REQUEST_MAX_CHARS の内側）
  var TPL_AREAS = ['首都圏', '北関東']; // ひな形（店舗向けの書式の見本）を入れるエリア。ほかのエリア（東北 3 エリア）は首都圏のひな形の書式で作る（PO 2026-12-21）
  var TPL_BASE = '首都圏';
  var WD = ['日', '月', '火', '水', '木', '金', '土'];
  var $ = function (id) { return document.getElementById(id); };
  var st = { session: '', principal: null, book0: null, book: null, moves: [], zeros: [], moveBad: new Map(), turned: new Map(), moveLand: new Map(), moveOver: [], view: null, soldMap: null, want: null, soft: false, idx: null, tpl: {}, ledger: new S.Ledger([]), ver: 0, planJans: new Set(), dept: null, planId: null, area: '', start: '', sheet: 0, hist: [], wired: false, pick: new Set(), form: loadForm() };

  // ---------- 小さな道具 ----------
  function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function int(n) { var s = String(Math.round(n)); var neg = s.charAt(0) === '-'; if (neg) s = s.slice(1); var o = ''; while (s.length > 3) { o = ',' + s.slice(-3) + o; s = s.slice(0, -3); } return (neg ? '−' : '') + s + o; }
  function pct(x) { return x == null || !isFinite(x) ? '—' : (x * 100).toFixed(1) + '%'; }
  function pt(x) { if (x == null || !isFinite(x)) return '—'; var v = (x * 100).toFixed(1); return (x > 0 ? '+' : x < 0 ? '−' : '±') + v.replace('-', '') + 'pt'; }
  var md = S.md; // 月/日
  /** 並んだ日をつないで「11/5〜11/30・12/3」の形に */
  function dayRanges(days) {
    var out = []; var a = null, b = null;
    days.forEach(function (d) { if (b && S.addDays(b, 1) === d) { b = d; return; } if (a) out.push(a === b ? md(a) : md(a) + '〜' + md(b)); a = b = d; });
    if (a) out.push(a === b ? md(a) : md(a) + '〜' + md(b));
    return out.join('・');
  }
  function wd(d) { return new Date(d + 'T00:00:00Z').getUTCDay(); }
  function cum(a, i) { return i < 0 ? 0 : S.cum(a, i); }
  function isoOf(t) { return t.getFullYear() + '-' + String(t.getMonth() + 1).padStart(2, '0') + '-' + String(t.getDate()).padStart(2, '0'); }
  function todayIso() { return isoOf(new Date()); }
  function planById(id) { return st.book ? st.book.plans.find(function (p) { return p.id === id; }) : null; }
  function plan() { return planById(st.planId); }
  function sum(a) { return a.reduce(function (x, y) { return x + y; }, 0); }
  function isPO() { return !!(st.principal && st.principal.role === 'PO'); }
  function rid() { var a = new Uint8Array(12); crypto.getRandomValues(a); return Array.prototype.map.call(a, function (b) { return (b < 16 ? '0' : '') + b.toString(16); }).join(''); }
  function b64ToBytes(s) { var bin = atob(s); var u = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
  function bytesToB64(u) { var s = ''; for (var i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); }
  function loadForm() { try { return localStorage.getItem(FORM_KEY) === 'hq' ? 'hq' : 'store'; } catch (_) { return 'store'; } }
  function saveForm(v) { try { localStorage.setItem(FORM_KEY, v); } catch (_) { /* 覚えられない端末では、開いている間だけ */ } }
  function formName(form) { return form === 'hq' ? '本部向け' : '店舗向け'; }
  // ---------- 待ち（ミツバチの部品・0.6.1）: 0.3 秒を超えた待ちだけカードを出す。置き場の真ん中に寄せるのは部品 ----------
  //   画面ぜんたい（開く・ログイン・出力）＝幕／表を作る間＝表の場所の真ん中／実績・計画の本を入れる間＝その欄の札／利用ガイド＝本文の真ん中。釦の中の字（移動しています…）には出さない
  var busyH = null;
  function plainWait(host, cls, text) { var p = document.createElement('p'); p.className = cls; p.textContent = text; host.appendChild(p); return { stage: function (t) { p.textContent = t; }, end: function () { if (p.parentNode) p.parentNode.removeChild(p); } }; }
  function busy(on, msg) {
    var v = $('busy');
    if (on && busyH) { busyH.stage(msg || ''); return; } // 続きの待ちは同じカードの字だけ替える
    if (busyH) { busyH.end(); busyH = null; }
    v.textContent = ''; v.classList.remove('on'); v.hidden = !on;
    if (!on) return;
    if (MB) busyH = MB.wait(v, { text: msg || '読み込み中…', onShown: function () { v.classList.add('on'); } }); // カードが出るまでは透明の幕（押せないだけ）
    else { v.classList.add('on'); busyH = plainWait(v, 'busybox', msg || '読み込み中…'); }
  }
  /** やり直せば直るエラーか（窓口につながらない・60 秒たっても返事が無い） */
  function retryable(e) { return !!e && (e.code === 'TIMEOUT' || e.code === 'NET'); }
  /** 幕に「もう一度」（again）と、もう1つの道（other）を出す。部品が無い端末では false＝呼んだ側が字で出す */
  function busyRetry(title, text, again, otherLabel, other) {
    if (!MB) return false;
    busy(false); var v = $('busy'); v.hidden = false; v.classList.add('on');
    MB.error(v, { title: title, text: text, retryLabel: 'もう一度', onRetry: function () { busy(false); again(); }, closeLabel: otherLabel, onClose: function () { busy(false); other(); } });
    return true;
  }
  /** 欄の中の札（行の中・箱を作らない） */
  function lineWait(host, text) { host.textContent = ''; return MB ? MB.wait(host, { text: text, place: 'inline' }) : plainWait(host, 'sumline', text); }

  // ---------- 窓口 ----------
  async function callGAS(action, data, requestId) {
    if (!C.gasUrl) throw new Error('窓口のアドレスが設定されていません（公開の準備の前）。');
    var ctl = typeof AbortController !== 'undefined' ? new AbortController() : null;
    var stop = setTimeout(function () { if (ctl) ctl.abort(); }, 60000);
    try {
      var res = await fetch(C.gasUrl, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: action, data: data || {}, session: st.session, requestId: requestId || '' }), signal: ctl ? ctl.signal : undefined, credentials: 'omit', cache: 'no-store' });
      var j = await res.json();
      if (!j.ok) { var e = new Error(j.message || '処理を完了できませんでした。'); e.code = j.code; throw e; }
      return j.data;
    } catch (err) {
      if (err && err.name === 'AbortError') { var e2 = new Error('窓口の返事が60秒ありませんでした。少し待ってから、もう一度お試しください。'); e2.code = 'TIMEOUT'; throw e2; }
      if (err && err.code === 'SESSION') { forgetSession(); showLogin('ログインの期限が切れました。もう一度ログインしてください。'); }
      if (err && err.name === 'TypeError') { var e3 = new Error('窓口につながりませんでした。通信を確かめて、もう一度お試しください。'); e3.code = 'NET'; throw e3; }
      throw err;
    } finally { clearTimeout(stop); }
  }

  // ---------- ログイン（Google の窓で選ぶ・札は7日） ----------
  function saveSession(s) { try { localStorage.setItem(SESSION_KEY, JSON.stringify(s)); } catch (_) { /* 覚えられない端末では、開いている間だけ */ } }
  function loadSession() { try { var s = JSON.parse(localStorage.getItem(SESSION_KEY) || 'null'); return s && typeof s.token === 'string' && s.exp > Date.now() + 60000 ? s : null; } catch (_) { return null; } }
  function forgetSession() { st.session = ''; try { localStorage.removeItem(SESSION_KEY); } catch (_) { /* 無くてよい */ } }
  function showLogin(msg) {
    $('loginBox').hidden = false;
    $('loginErr').textContent = msg || '';
    var box = $('accounts'); box.textContent = '';
    if (C.dev && Array.isArray(C.devAccounts)) {
      var p = document.createElement('p'); p.textContent = '確かめ用（作り物のアカウント）:'; box.appendChild(p);
      C.devAccounts.forEach(function (a) { var b = document.createElement('button'); b.type = 'button'; b.className = 'btn'; b.textContent = a.label; b.onclick = function () { startSession(a.token); }; box.appendChild(b); });
    } else {
      var g = document.createElement('button'); g.type = 'button'; g.className = 'btn main'; g.id = 'googleLogin'; g.textContent = 'Google でログイン'; g.onclick = googleLogin; box.appendChild(g);
    }
  }
  async function startSession(accessToken) {
    $('loginErr').textContent = '';
    busy(true, 'ログインしています…');
    var err = null;
    try {
      var d = await callGAS('startSession', { accessToken: accessToken, withWorkspace: true });
      st.session = d.session;
      saveSession({ token: d.session, exp: d.expiresAt, principal: d.principal });
      await afterLogin(d.principal, d.workspace);
    } catch (e) { err = e; }
    finally { busy(false); }
    if (err && !(retryable(err) && busyRetry('ログインできませんでした', err.message, function () { startSession(accessToken); }, '閉じる', function () { $('loginErr').textContent = err.message; }))) $('loginErr').textContent = err.message;
  }
  var clientId = '';
  var loginTimer = null;
  async function googleLogin() {
    try {
      if (!clientId) { var b = await callGAS('bootstrap', {}); clientId = b.clientId; }
      if (!clientId) throw new Error('ログインの設定（Client ID）が窓口にありません。');
      await loadGis();
      var tc = google.accounts.oauth2.initTokenClient({
        client_id: clientId, scope: 'openid email profile', prompt: 'select_account',
        callback: function (r) { clearTimeout(loginTimer); if (r && r.access_token) startSession(r.access_token); else $('loginErr').textContent = 'ログインできませんでした。'; },
        error_callback: function (er) { clearTimeout(loginTimer); $('loginErr').textContent = er && er.type === 'popup_failed_to_open' ? 'ログインの窓が開けませんでした。ブラウザの「ポップアップを止める」を外してから、もう一度押してください。' : 'ログインの窓が閉じられました。もう一度押してください。'; }
      });
      tc.requestAccessToken();
      var btn = $('googleLogin'); if (btn) { btn.disabled = true; loginTimer = setTimeout(function () { btn.disabled = false; }, 20000); }
    } catch (e) { $('loginErr').textContent = e.message; var b2 = $('googleLogin'); if (b2) b2.disabled = false; }
  }
  function loadGis() { return new Promise(function (ok, ng) { if (window.google && google.accounts && google.accounts.oauth2) return ok(); var s = document.createElement('script'); s.src = 'https://accounts.google.com/gsi/client'; s.async = true; s.onload = function () { ok(); }; s.onerror = function () { ng(new Error('Google のログインの部品を読めませんでした。通信を確かめてください。')); }; document.head.appendChild(s); }); }
  async function afterLogin(principal, ws) {
    st.principal = principal;
    $('loginBox').hidden = true;
    $('who').textContent = principal.email + '（' + principal.roleLabel + '）';
    $('logout').hidden = false;
    document.querySelectorAll('.po-only').forEach(function (n) { n.hidden = !isPO(); });
    await setWorkspace(ws);
  }
  function getWorkspace() { return callGAS('getWorkspace', {}); }
  async function resume() {
    var s = loadSession();
    if (!s) return showLogin();
    st.session = s.token;
    busy(true, '読み込み中…'); var err = null;
    try { var ws = await getWorkspace(); await afterLogin(s.principal, ws); }
    catch (e) { err = e; }
    finally { busy(false); }
    if (!err || err.code === 'SESSION') return; // 期限切れは callGAS がログインの画面を出す
    if (!(retryable(err) && busyRetry('開けませんでした', err.message, resume, 'ログインし直す', function () { showLogin(); }))) showLogin(err.message);
  }
  async function logout() { try { await callGAS('endSession', {}); } catch (_) { /* 札を捨てるだけでよい */ } forgetSession(); location.reload(); }

  // ---------- 窓口からもらった物を置く ----------
  async function setWorkspace(ws) {
    var recs = await Promise.all(ws.recs.map(async function (x) { return Object.assign(await S.unpackRec(b64ToBytes(x.z)), { key: x.key, added: x.added, by: x.by }); })); // 実績は縮めて届く（窓口の packRec_）
    st.tpl = {};
    (ws.templates || []).forEach(function (t) { if (TPL_AREAS.indexOf(t.area) >= 0 && typeof t.b64 === 'string') st.tpl[t.area] = { b64: t.b64, info: t.info || {} }; });
    tplCache = {}; books.clear();
    var b = ws.plan;
    if (b && Array.isArray(b.stores)) S.fillAreas(recs, S.StoreIndex(b.stores)); // エリアの抜けた帳票は、数のある店のエリアの分として数える（0.6.2）
    st.planJans = S.planJansOf(b); // 旧JAN も
    st.ledger = new S.Ledger(recs.map(function (r) { return S.planView(r, st.planJans); }), S.oldsOf(b), b.since); st.ver++; // 数えるのは、いまの計画の商品だけ（後から計画に足した商品も数える・0.6.5）。旧JAN（計画の本の olds）の数も、その商品の数に足す
    st.book0 = b && Array.isArray(b.plans) && Array.isArray(b.stores) ? b : null; // 元の計画の本。使うのは、店舗間移動を当てた st.book
    st.moves = ws.moves; st.zeros = ws.zeros || []; applyMoves();
    st.planInfo = ws.planInfo || null;
    st.missing = Array.isArray(ws.missing) ? ws.missing : [];
    if (isPO()) renderAdmin();
    // 釦とドラッグは、計画の本が無いときもつなぐ（最初の日は「3 管理」で計画の本を入れるため・0.3.1）
    if (!st.wired) { wire(); st.wired = true; }
    if (!st.book) {
      $('concl').textContent = isPO() ? '計画の本がまだ入っていません。下の「3 管理」で計画の本（JSON）とひな形を入れてください。' : '準備中です（計画の本がまだ入っていません）。';
      $('main').classList.add('noplan');
      return;
    }
    $('main').classList.remove('noplan');
    st.idx = S.StoreIndex(st.book.stores);
    $('build').textContent = '計画の本: ' + String(st.book.made || '').replace('T', ' ') + ' 作成・' + st.book.plans.length + ' 商品群';
    if (bookAreas().indexOf(st.area) < 0) st.area = bookAreas()[0] || '';
    if (!plan()) {
      var first = firstPlan(st.area);
      st.dept = first ? first.dept : st.book.depts[0]; st.planId = first ? first.id : null;
    }
    renderIntake();
    renderAll();
    $('findQ').disabled = false; clearTimeout(find.prep); find.prep = setTimeout(prepFind, 1500); // 最初の表を先に出す（すぐ打たれたら、その場で作る）
  }

  // ---------- 取り込み（ブラウザで読む → 窓口へ） ----------
  var adding = false;
  async function addFiles(list) {
    var files = Array.from(list || []);
    if (!files.length || !st.book) return;
    if (adding) { $('intakeMsg').textContent = 'いま入れている途中です。終わってから、もう一度入れてください。'; return; }
    adding = true;
    $('intakeMsg').textContent = ''; var iw = lineWait($('inWait'), '読んでいます…（' + files.length + '本）');
    var rows = []; var send = [];
    try {
      for (var i = 0; i < files.length; i++) {
        var f = files[i]; var row = { name: f.name, state: '使わない', note: '' };
        rows.push(row);
        try {
          if (!/\.xlsx$/i.test(f.name)) throw Object.assign(new Error(), { userMessage: 'xlsx ではありません。' });
          var rec = await S.readActual(new Uint8Array(await f.arrayBuffer()), st.idx);
          rec.name = f.name; rec.size = f.size;
          var keep = S.keepRec(rec, st.planJans); rec = keep.rec;
          var view = S.planView(rec, st.planJans);
          var c = st.ledger.classify(view, st.book.year);
          var add = c.state === '同じ' ? S.notKept(st.ledger.recs, rec) : 0;
          if (add) c = { state: '入れ替えた', note: '同じ中身です。計画に無い ' + add + '品も覚えました。' };
          row.state = c.state; row.note = c.note;
          if (keep.extra && !add) row.note += keep.all ? '（計画に無い ' + keep.extra + '品は、計画に足したときに数えます）' : '（計画に無い ' + keep.extra + '品は覚えません）';
          if (rec.unmapped.length) row.note += ' ／ 店の名前が分からない列: ' + rec.unmapped.join('・') + '（この列は数えていません）';
          if (c.state === '入れた' || c.state === '入れ替えた' || c.state === '古い') { row.rec = rec; row.view = view; send.push(row); }
        } catch (e) { row.note = e.userMessage || ('読めませんでした（' + e.message + '）'); }
      }
      // 窓口へ（40本・300万字ずつ）。返事の「入れた」「同じ」だけを台帳に足す
      var groups = []; var g = []; var size = 0;
      send.forEach(function (r) { var n = JSON.stringify(r.rec).length; if (g.length && (g.length >= PUT_MAX || size + n > PUT_MAX_CHARS)) { groups.push(g); g = []; size = 0; } g.push(r); size += n; });
      if (g.length) groups.push(g);
      for (var k = 0; k < groups.length; k++) {
        iw.stage('窓口へ入れています…（' + (k + 1) + '/' + groups.length + '）');
        var grp = groups[k];
        try {
          var d = await callGAS('putActuals', { items: grp.map(function (r) { return r.rec; }) }, rid());
          (d.results || []).forEach(function (res) {
            var r = grp[res.i]; if (!r) return;
            if (res.state === '入れた' || res.state === '同じ') { r.view.key = r.rec.key = res.key; r.view.added = r.rec.added = res.added; st.ledger.recs.push(r.view); }
            else { r.state = '使わない'; r.note = '窓口が受け取りませんでした（' + (res.note || '') + '）'; }
          });
          st.ledger._index(); st.ver++;
        } catch (e) { grp.forEach(function (r) { r.state = '使わない'; r.note = '入れられませんでした（' + e.message + '）。もう一度入れてください。'; }); }
      }
    } finally { adding = false; iw.end(); }
    var counts = {};
    rows.forEach(function (r) { counts[r.state] = (counts[r.state] || 0) + 1; });
    var ul = $('batch'); ul.hidden = false;
    ul.innerHTML = rows.map(function (r) {
      var cls = { '入れた': 'in', '入れ替えた': 'swap', '同じ': 'dup', '古い': 'old' }[r.state] || 'ng';
      return '<li><span class="tag ' + cls + '">' + esc(r.state) + '</span><span>' + esc(r.note) + '</span><span class="fn">' + esc(r.name) + '</span></li>';
    }).join('');
    $('intakeMsg').textContent = Object.keys(counts).map(function (k2) { return k2 + ' ' + counts[k2] + '本'; }).join('・');
    renderIntake();
    renderAll();
  }
  async function removeRec(key) {
    if (!isPO()) return;
    var r = st.ledger.recs.find(function (x) { return x.key === key; }); if (!r) return;
    if (!window.confirm(md(r.from) + ' の実績（' + r.name + '）を外します。外した物は記録に残り、ファイルを入れ直せば戻ります。外しますか？')) return;
    $('intakeMsg').textContent = ''; var rw = lineWait($('inWait'), '外しています…');
    try {
      await callGAS('removeActual', { key: key }, rid());
      st.ledger.recs = st.ledger.recs.filter(function (x) { return x.key !== key; }); st.ledger._index(); st.ver++;
      $('intakeMsg').textContent = '1本外しました（入れ直せば戻ります）。';
    } catch (e) { $('intakeMsg').textContent = '外せませんでした（' + e.message + '）'; }
    finally { rw.end(); }
    renderIntake(); renderAll();
  }

  // ---------- 管理（PO だけ） ----------
  function renderAdmin() {
    var rows = [['計画の本', st.planInfo]].concat(TPL_AREAS.map(function (a) { return ['ひな形（' + a + '）', st.tpl[a] ? st.tpl[a].info : null]; }));
    $('tBook').tBodies[0].innerHTML = rows.map(function (r) {
      var i = r[1];
      return '<tr><th scope="row">' + esc(r[0]) + '</th>' + (i ? '<td>' + esc(i.version) + '</td><td class="fname">' + esc(i.name) + '</td><td>' + esc(i.at) + '</td>' : '<td colspan="3" class="miss">まだ入っていません</td>') + '</tr>';
    }).join('');
  }
  async function addBookFiles(list) {
    var files = Array.from(list || []); if (!files.length || !isPO()) return;
    var out = []; $('adminMsg').textContent = ''; var aw = lineWait($('adminWait'), '入れています…');
    for (var i = 0; i < files.length; i++) {
      var f = files[i];
      try {
        if (/\.json$/i.test(f.name)) {
          var text = await f.text(); var b = JSON.parse(text);
          if (!b || !Array.isArray(b.plans) || !Array.isArray(b.stores)) throw new Error('計画の本の形ではありません');
          aw.stage('計画の本を入れています…');
          await callGAS('replacePlan', { json: text, name: f.name }, rid());
          out.push('計画の本を入れ替えました（' + b.plans.length + ' 商品群）');
        } else if (/\.xlsx$/i.test(f.name)) {
          var area = TPL_AREAS.filter(function (a) { return f.name.indexOf(a) >= 0; })[0];
          if (!area) throw new Error('ファイル名にエリア（首都圏・北関東）が入っていません');
          var bytes = new Uint8Array(await f.arrayBuffer());
          await F.loadTemplate(bytes); // 画面で開けるひな形か、先に確かめる
          aw.stage('ひな形（' + area + '）を入れています…');
          await callGAS('replaceTemplate', { area: area, b64: bytesToB64(bytes), name: f.name, version: isoOf(new Date(f.lastModified || Date.now())) }, rid());
          out.push('ひな形（' + area + '）を入れ替えました');
        } else throw new Error('JSON（計画の本）か xlsx（ひな形）ではありません');
      } catch (e) { out.push(f.name + '：入れられませんでした（' + e.message + '）'); }
    }
    $('adminMsg').textContent = out.join('・'); aw.stage('読み直しています…');
    try { await setWorkspace(await getWorkspace()); } catch (e) { $('adminMsg').textContent += '（読み直せませんでした: ' + e.message + '）'; } finally { aw.end(); }
  }
  async function loadLog() {
    var box = $('logBox'); box.textContent = '読んでいます…';
    try {
      var d = await callGAS('getLog', {});
      var h = '<table class="t"><thead><tr>' + d.head.map(function (x) { return '<th>' + esc(x) + '</th>'; }).join('') + '</tr></thead><tbody>' +
        d.rows.map(function (r) { return '<tr>' + r.map(function (x) { return '<td>' + esc(x) + '</td>'; }).join('') + '</tr>'; }).join('') + '</tbody></table>';
      box.innerHTML = d.rows.length ? h : '記録はまだありません。';
    } catch (e) { box.textContent = '読めませんでした（' + e.message + '）'; }
  }
  /** その日に売っている商品群か（初回の納品〜販売の終わり・納品日が計画表に無ければ 12/1 から） */
  /** その商品を、そのエリアで売り始める日（いちばん早い納品日・納品日の無い計画は商品群の初回の納品から）。年末小物のように 12/25 から納める物を、前の日で「入っていない」にしない（0.6.0） */
  function saleFrom(p, it, a) {
    var first = null, any = false; Object.keys(it.deliv || {}).forEach(function (c) { var s = st.idx.byCode.get(c); if (!s || s.area !== a) return; it.deliv[c].forEach(function (x) { if (x[2] || !(x[1] > 0)) return; if (!x[0]) any = true; else if (!first || x[0] < first) first = x[0]; }); });
    return !any && first ? first : p.first_delivery || st.book.year + '-12-01';
  }
  /** そのエリアに計画の数がある商品か（計画 0 の商品は、入っていなくても黄色にしない） */
  function hasPlan(it, a) {
    return S.areaPlanOf(it, a) > 0 || Object.keys(it.deliv || {}).some(function (c) { var s = st.idx.byCode.get(c); return !!s && s.area === a && it.deliv[c].some(function (x) { return x[1] > 0; }); });
  }
  /** 実績1本ごとの、エリア別に入っている計画の商品。上の「入っている日」の表と下の一覧は、どちらもこれを数える（PO 2026-12-22「上と下の数が合っていない」） */
  var takenMap = new Map(); // 実績の1本 → [エリアの順に、入っている商品の並び]
  function countTaken() {
    var areas = bookAreas(); takenMap = new Map();
    st.ledger.recs.forEach(function (r) { var jans = st.ledger.jansOf(r); takenMap.set(r, areas.map(function (a) { return takenIn(r, a, jans); })); });
  }
  /** その日（1日分の実績の並び）の、エリア i に入っている商品。rec＝押したときに開く1本（いちばん多く入っている物・同じなら処理日時の新しい物） */
  function dayIn(list, i) {
    var best = null, bn = 0, n = 0; var all = null;
    (list || []).forEach(function (r) {
      var t = takenMap.get(r)[i]; if (!t.length) return; n++;
      if (!best || t.length > bn || (t.length === bn && r.processed > best.processed)) { best = r; bn = t.length; }
      if (!all) all = t; else { var s = new Set(all); t.forEach(function (x) { s.add(x); }); all = Array.from(s); }
    });
    return best ? { items: all, rec: best, n: n } : null;
  }
  var cov = { cell: new Map(), hole: [], part: [] }; // 入っている日の表の、押すと出す中身
  function renderIntake() {
    PopWin.close(); cov = { cell: new Map(), hole: [], part: [] };
    var y = st.book.year; var recs = st.ledger.recs; countTaken();
    $('cnt-files').textContent = recs.length;
    $('allSum').textContent = '入っている実績（' + recs.length + '本）';
    // 入っている日（今年・前年 × 11/1〜12/31 と、年明けの 1/1〜1/7）
    var last = y + '-12-31', days = S.daysBetween(y + '-11-01', last).concat(NY.daysOf(y)), today = todayIso();
    var areas = bookAreas(); var byDay = new Map(); // 日 → その日の実績
    recs.forEach(function (r) { if (r.from !== r.to) return; var l = byDay.get(r.from); if (l) l.push(r); else byDay.set(r.from, [r]); });
    var upto = today > last || days.some(function (d) { return d > last && (byDay.has(d) || byDay.has(S.lastYear(d))); }) ? days[days.length - 1] : last; // 開いたときに見せる右の端（年明けの分があれば 1/7 まで）
    var h = '<thead><tr><th class="y"></th><th class="a"></th>' + days.map(function (d) { var w = wd(d); return '<th class="' + (w === 0 ? 'sun' : w === 6 ? 'sat' : '') + (d === upto ? ' upto' : '') + '">' + md(d) + '</th>'; }).join('') + '</tr></thead><tbody>';
    var ends = []; var parts = 0, holes = 0; // たたんだときの1行（どこまで入っているか・足りない日）
    [[y, '今年'], [y - 1, '前年']].forEach(function (yy) {
      var end = ''; var short = new Set(), hole = new Set();
      areas.forEach(function (a, i) {
        var got1 = false, gap = [], myHole = [], lack = new Map();
        h += '<tr' + (i ? '' : ' class="yr"') + '>' + (i ? '' : '<th class="y" scope="rowgroup" rowspan="' + areas.length + '">' + yy[1] + '</th>') + '<th class="a" scope="row">' + esc(a) + '</th>';
        var items = areaItems(a).filter(function (k) { return hasPlan(k.it, a); }).map(function (k) { return { p: k.p, it: k.it, from: saleFrom(k.p, k.it, a) }; });
        days.forEach(function (d) {
          var dd = yy[0] === y ? d : S.lastYear(d); var x = dayIn(byDay.get(dd), i);
          if (x) { got1 = true; gap.forEach(function (g) { hole.add(g); myHole.push(g); }); gap = []; if (d > end) end = d; } else if (got1 && d.slice(5) !== '01-01') gap.push(d); // 抜け＝入っている日と日の間の、入っていない日（1/1 は休みの店が多く、帳票が無いことがある＝言わない）
          var got = x ? new Set(x.items.map(function (k) { return k.it; })) : null;
          var miss = x ? items.filter(function (k) { return !got.has(k.it) && d >= k.from && d <= k.p.sell_end; }) : []; // 計画があって、その日に売っているのに、入っていない商品（あれば黄）
          if (miss.length) { short.add(d); cov.cell.set('cv:' + dd + '|' + i, { d: dd, a: a, key: x.rec.key, its: miss.map(function (k) { return k.it; }) }); miss.forEach(function (k) { if (!lack.has(k.it)) lack.set(k.it, []); lack.get(k.it).push(d); }); }
          var tip = md(dd) + ' ' + a + (x ? '：' + x.items.length + '品が入っている' + (x.n > 1 ? '（' + x.n + '本）' : '') + '。' + (miss.length ? '入っていない商品 ' + miss.length + '品（押すと中身）' : '押すと下の一覧のその日へ') : '：まだ入っていない');
          h += '<td class="' + (!x ? 'none' : miss.length ? 'part' : 'have') + (d === today && yy[0] === y ? ' today' : '') + '" title="' + esc(tip) + '">' +
            (x ? '<button type="button" class="cvb" tabindex="-1" ' + (miss.length ? 'data-al="cv:' + dd + '|' + i + '"' : 'data-go="' + esc(x.rec.key) + '" data-a="' + esc(a) + '"') + '>' + x.items.length + '</button>' : '') + '</td>'; // 矢印の動きは下の一覧で（Tab で 600 個を通らない）
        });
        h += '</tr>'; var nm = yy[1] + ' ' + a;
        if (myHole.length) cov.hole.push({ t: nm, days: myHole }); if (lack.size) cov.part.push({ t: nm, list: Array.from(lack, function (z) { return { it: z[0], days: z[1] }; }) });
      });
      if (end) ends.push(yy[1] + ' ' + md(end) + ' まで'); parts += short.size; holes += hole.size;
    });
    $('covSum').innerHTML = '入っている日の表' + (ends.length ? '（' + ends.join('・') + '）' : '') + (holes ? '<button type="button" class="tag ng" data-al="covH" aria-haspopup="dialog">抜け ' + holes + '日</button>' : '') + (parts ? '<button type="button" class="tag part" data-al="covP" aria-haspopup="dialog">入っていない商品あり</button>' : '');
    $('cov').innerHTML = h + '</tbody>';
    covEnd();
    renderFiles();
  }
  /** 12月の終わりの側（年が明けたら 1/7 まで）を見せる（たたんでいる間は幅が無いので、開いたときにも） */
  function covEnd() { var cw = document.querySelector('.covwrap'), th = cw.querySelector('th.upto'); cw.scrollLeft = th ? th.offsetLeft + th.offsetWidth - cw.clientWidth : cw.scrollWidth; }
  /** 入っている実績の一覧。たたんでいる間は描かず、開いたときに描く */
  function renderFiles() {
    closeIn();
    if (!st.book || !$('allFiles').open) { $('tFiles').tBodies[0].textContent = ''; return; }
    var sorted = st.ledger.recs.slice().sort(function (a, b) { return a.from < b.from ? 1 : a.from > b.from ? -1 : a.processed < b.processed ? 1 : -1; });
    var areas = bookAreas();
    $('tFiles').tHead.innerHTML = '<tr><th>売上の日</th><th>処理日時</th><th class="num">商品</th><th class="num">店</th>' + areas.map(function (a) { return '<th class="num">' + esc(a) + '</th>'; }).join('') + '<th>ファイル</th><th></th></tr>';
    $('tFiles').tBodies[0].innerHTML = sorted.map(function (r) {
      var stores = new Set(r.facts.map(function (f) { return f[1]; })).size; var taken = takenMap.get(r);
      var all = new Set(); taken.forEach(function (t) { t.forEach(function (x) { all.add(x.it.jan); }); }); // 商品＝どれかのエリアの計画の商品で、入っている物（帳票の見出しの単品指定は 99 品までしか書かれないので数えない・0.5.4）
      return '<tr><td>' + dayOf(r) + '</td><td>' + esc(r.processed.replace('T', ' ')) + '</td><td class="num">' + (all.size || '—') + '</td><td class="num">' + stores + '</td>' +
        areas.map(function (a, i) {
          var n = taken[i].length;
          return '<td class="num">' + (n ? '<button type="button" class="nb" data-in="' + esc(r.key) + '" data-a="' + esc(a) + '" aria-haspopup="dialog" aria-expanded="false" aria-label="' + esc(a) + ' ' + n + '品の一覧">' + n + '</button>' : '<span class="nil">—</span>') + '</td>';
        }).join('') +
        '<td class="fname">' + esc(r.name) + '</td><td>' + (isPO() ? '<button type="button" class="btn sm" data-rm="' + esc(r.key) + '">外す</button>' : '') + '</td></tr>';
    }).join('');
  }
  function dayOf(r) { return (r.from === r.to ? r.from.replace(/-/g, '/') : r.from + '〜' + r.to) + (S.yearsAgo(r.from, st.book.year) ? '（前年）' : ''); }

  // ---------- 入っている実績の、エリアごとの商品（PO 2026-12-22: エリア別の列・数字を押すと商品の一覧） ----------
  /** そのエリアの計画の商品（同じ JAN は1つ・商品群の順） */
  function areaItems(a) {
    if (!areaItemsCache.has(st.book)) areaItemsCache.set(st.book, new Map());
    var m = areaItemsCache.get(st.book); if (m.has(a)) return m.get(a);
    var seen = new Set(); var out = [];
    st.book.plans.forEach(function (p) { itemsOf(p, a).forEach(function (it) { if (!seen.has(it.jan)) { seen.add(it.jan); out.push({ p: p, it: it }); } }); });
    m.set(a, out); return out;
  }
  /** その1本に入っている、そのエリアの計画の商品。エリアの指定がある帳票は、そのエリアだけ */
  function takenIn(r, a, jans) {
    if (!S.coversArea(r, a)) return [];
    return areaItems(a).filter(function (x) { return S.takenBy(x.it, jans); });
  }
  var inBtn = null; // 一覧を開いている数字
  function closeIn(focus) {
    if (!inBtn) return;
    var b = inBtn; inBtn = null; $('inPop').hidden = true; $('inBody').textContent = '';
    b.setAttribute('aria-expanded', 'false'); if (focus && b.isConnected) b.focus({ preventScroll: true });
  }
  /** 上の「入っている日」の数字 → 下の一覧の同じ日・同じエリアの数字へ（一覧がたたんであれば開く）。押した所と着いた所に同じ印を付ける */
  var goNext = null; // 一覧が開いたら動く先
  function goFile(key, a) {
    if (!$('allFiles').open) { goNext = [key, a]; $('allFiles').open = true; return; } // 一覧は、開いた合図のあとに描かれる
    closeIn(); goNext = null;
    var to = function (sel, at) { return Array.from(document.querySelectorAll(sel)).find(function (x) { return x.getAttribute(at) === key && x.getAttribute('data-a') === a; }); };
    var b = to('#tFiles [data-in]', 'data-in'); if (!b) return;
    document.querySelectorAll('#tFiles tr.here, #cov .cvb.here').forEach(function (x) { x.classList.remove('here'); });
    var tr = b.closest('tr'); tr.classList.add('here'); var c = to('#cov .cvb', 'data-go'); if (c) c.classList.add('here');
    var box = b.closest('.tbl'); box.scrollTop += tr.getBoundingClientRect().top - box.getBoundingClientRect().top - (box.clientHeight - tr.offsetHeight) / 2;
    box.scrollIntoView({ block: 'nearest' }); b.focus({ preventScroll: true });
  }
  function openIn(b) {
    var r = st.ledger.recs.find(function (x) { return x.key === b.getAttribute('data-in'); }); var a = b.getAttribute('data-a'); if (!r) return;
    closeIn(); inBtn = b; b.setAttribute('aria-expanded', 'true');
    var list = takenIn(r, a, st.ledger.jansOf(r)); var sold = new Map(); // JAN → そのエリアの店で売れた数
    r.facts.forEach(function (f) { var s = st.idx.byCode.get(f[1]); if (s && s.area === a) sold.set(f[0], (sold.get(f[0]) || 0) + f[2]); });
    var last = null; var cnt = new Map(); list.forEach(function (x) { cnt.set(x.p, (cnt.get(x.p) || 0) + 1); });
    $('inT').textContent = a + '・' + dayOf(r) + '・' + list.length + '品';
    $('inBody').innerHTML = list.map(function (x) {
      var olds = (x.it.olds || []).filter(function (o) { return sold.has(o); });
      var q = olds.reduce(function (t, o) { return t + sold.get(o); }, sold.get(x.it.jan) || 0);
      var h = x.p !== last ? '<tr class="gh"><th colspan="3" scope="rowgroup">' + esc(x.p.dept + ' ' + x.p.name) + '<span class="n">' + cnt.get(x.p) + '品</span></th></tr>' : ''; last = x.p;
      return h + '<tr><td>' + esc(x.it.jan) + (olds.length ? '<span class="old">旧 ' + esc(olds.join('・')) + '</span>' : '') + '</td><td class="nm">' + esc(x.it.name) + '</td><td class="num">' + int(q) + '</td></tr>';
    }).join('');
    // 置き場: 押した行を隠さない（行の下・空きが少なければ上）＝隣のエリアの数字も続けて押せる
    var pop = $('inPop'); pop.hidden = false; $('inBox').scrollTop = 0;
    var br = b.closest('tr').getBoundingClientRect(); var vw = document.documentElement.clientWidth, vh = window.innerHeight; var top0 = document.querySelector('header.top').offsetHeight;
    var below = vh - br.bottom - 14, above = br.top - top0 - 14; var up = below < 300 && above > below;
    pop.style.maxHeight = Math.max(200, Math.min(480, up ? above : below)) + 'px';
    var left = Math.max(8, Math.min(b.getBoundingClientRect().left - 160, vw - pop.offsetWidth - 8));
    pop.style.left = (left + window.scrollX) + 'px';
    pop.style.top = ((up ? br.top - 6 - pop.offsetHeight : br.bottom + 6) + window.scrollY) + 'px';
    $('inClose').focus({ preventScroll: true });
  }

  // ---------- 選ぶ ----------
  function seg(el, items, cur, key) {
    el.innerHTML = items.map(function (x) { return '<button type="button" data-' + key + '="' + esc(x.v) + '" aria-pressed="' + (x.v === cur) + '"' + (x.off ? ' disabled title="' + esc(x.off) + '"' : '') + '>' + esc(x.t) + (x.n ? '<span class="n">' + esc(x.n) + '</span>' : '') + '</button>'; }).join('');
  }
  function snapshot() { return { dept: st.dept, planId: st.planId, area: st.area, start: st.start, sheet: st.sheet, form: st.form, y: window.scrollY, at: viewAt() }; }
  /** いまの所を「ひとつ前に戻る」に1つ積む */
  function remember() { st.hist.push(snapshot()); if (st.hist.length > 50) st.hist.shift(); $('back').disabled = false; st.want = null; }
  /** 商品群とエリアを選ぶ。もう開いていれば false */
  function toTable(p, area) { if (st.planId === p.id && st.area === area) return false; st.dept = p.dept; st.planId = p.id; st.area = area; st.start = ''; st.sheet = 0; return true; }
  function change(fn) {
    remember(); fn(); renderAll();
  }
  function goBack() {
    var s = st.hist.pop(); if (!s) return;
    Object.assign(st, { dept: s.dept, planId: s.planId, area: s.area, start: s.start, sheet: s.sheet });
    if (s.form && s.form !== st.form) { st.form = s.form; saveForm(s.form); }
    st.want = s.at; hideTip(); mv.go++; // 表の中の同じ所へ
    $('back').disabled = !st.hist.length; renderAll(); window.scrollTo(0, s.y);
    if (s.guide) openGuide(s.guide); // ガイドから飛んだ所なら、ガイドの元の節へ
  }
  var areaCache = new WeakMap(), areaItemsCache = new WeakMap(); // 計画の本・商品群 → エリア／計画の本 → エリア → 商品（計画の本が替わると、物ごと替わる）
  /** 計画の本の全部の商品群の、商品のあるエリア（店の並びの順） */
  function bookAreas() {
    if (areaCache.has(st.book)) return areaCache.get(st.book);
    var has = new Set(); st.book.plans.forEach(function (p) { areasOf(p).forEach(function (a) { has.add(a); }); });
    var out = []; st.book.stores.slice().sort(function (a, b) { return a.order - b.order; }).forEach(function (s) { if (has.has(s.area) && out.indexOf(s.area) < 0) out.push(s.area); });
    areaCache.set(st.book, out);
    return out;
  }
  /** 商品のあるエリア（店の並びの順）。本はエリアごとに1冊 */
  function areasOf(p) {
    if (areaCache.has(p)) return areaCache.get(p);
    var has = new Set();
    p.items.forEach(function (it) {
      (it.areas || []).forEach(function (a) { has.add(a); });
      Object.keys(it.deliv || {}).forEach(function (c) { var s = st.idx.byCode.get(c); if (s) has.add(s.area); });
    });
    var out = [];
    st.book.stores.slice().sort(function (a, b) { return a.order - b.order; }).forEach(function (s) { if (has.has(s.area) && out.indexOf(s.area) < 0) out.push(s.area); });
    areaCache.set(p, out);
    return out;
  }
  /** そのエリアの品数（商品群の札の数。表に出る商品と同じ） */
  function itemsOf(p, a) {
    return p.items.filter(function (it) {
      return (it.areas || []).indexOf(a) >= 0 || Object.keys(it.deliv || {}).some(function (c) { var s = st.idx.byCode.get(c); return s && s.area === a; });
    });
  }
  function itemsIn(p, a) { return itemsOf(p, a).length; }
  /** そのエリアで出す商品群か（PO 2026-12-22: エリアを選ぶと、そのエリアの商品群だけ出す）。店に納める商品が無い商品群は、隠さずどのエリアでも出して知らせる */
  function inArea(p, a) { var as = areasOf(p); return !as.length || as.indexOf(a) >= 0; }
  /** そのエリアの最初の商品群（部門を渡すと、その部門の中） */
  function firstPlan(a, dept) { return st.book.plans.find(function (p) { return (!dept || p.dept === dept) && inArea(p, a); }) || null; }
  /** まとめて出力するエリア＝同じ商品群を分け合うエリア（首都圏・北関東／北東北・宮城・山形）。元の計画で決める（エリアをまたぐ移動で、関東と東北がつながらないように） */
  function areaGroup(a) {
    var has = new Set([a]);
    st.book0.plans.forEach(function (p) { var as = areasOf(p); if (as.indexOf(a) >= 0) as.forEach(function (x) { has.add(x); }); });
    return bookAreas().filter(function (x) { return has.has(x); });
  }
  /** エリアを替える。いまの商品群がそのエリアに無ければ、同じ部門の最初の商品群 → 無ければそのエリアの最初の商品群 */
  function selectArea(a) {
    if (a === st.area) return;
    change(function () {
      st.area = a; st.sheet = 0;
      var p = plan(); if (p && inArea(p, a)) return;
      var q = firstPlan(a, st.dept) || firstPlan(a);
      if (q) { st.dept = q.dept; st.planId = q.id; st.start = ''; }
    });
  }
  function selectPlan(id) {
    var p = planById(id); if (!p) return;
    change(function () {
      st.dept = p.dept; st.planId = p.id; st.start = ''; st.sheet = 0;
      if (!inArea(p, st.area)) st.area = areasOf(p)[0];
    });
  }

  // ---------- 描く ----------
  function renderAll() {
    var p = plan(); if (!p) return;
    if (!inArea(p, st.area)) { st.area = areasOf(p)[0]; st.sheet = 0; } // 移動の取り消しで、見ていた表が無くなったときも
    seg($('areaTabs'), bookAreas().map(function (a) { return { v: a, t: a }; }), st.area, 'area');
    seg($('deptTabs'), st.book.depts.map(function (d) { return { v: d, t: d, off: firstPlan(st.area, d) ? '' : st.area + 'の商品はありません' }; }), st.dept, 'dept');
    seg($('planTabs'), st.book.plans.filter(function (x) { return x.dept === st.dept && inArea(x, st.area); }).map(function (x) { return { v: x.id, t: x.name, n: itemsIn(x, st.area) + '品' }; }), st.planId, 'plan');
    seg($('formTabs'), FORMS, st.form, 'form');
    var v = S.buildView(st.book, p, st.ledger, { area: st.area, start: st.start }); st.view = v; st.soldMap = null;
    renderStart(p, v);
    renderSideTree();
    renderSummary(p, v);
    showBook(p);
    renderMove();
  }
  function renderStart(p, v) {
    var y = st.book.year; var days = S.daysBetween(y + '-12-01', p.sell_end);
    var dflt = S.defaultStart(p, y); // 年末の物＝12/24・クリスマスの物＝12/21（前はまとめの列）
    $('start').innerHTML = days.map(function (d) { return '<option value="' + d + '"' + (d === v.start ? ' selected' : '') + '>' + md(d) + '（' + WD[wd(d)] + '）' + (d === dflt ? ' 標準' : '') + '</option>'; }).join('');
  }
  var rateCache = { key: null, map: new Map() };
  /** 実績が届いていないことの短い字（目次の「未」・PO 2026-12-23）。そろっていれば ''。旧JAN は数えない */
  function lackText(v) {
    if (!v.asOf) return ''; var out = [], L = v.lacks;
    if (v.missDays.length) out.push('実績が届いていない日 ' + v.missDays.length + '日');
    if (L.length) out.push('実績が届いていない商品 ' + L.length + '品');
    if (v.silent.length) out.push('実績が届いていない店 ' + v.silent.length + '店');
    return out.join('・');
  }
  function planRate(p) { // 目次の消化率（選んでいるエリアの数＝見出しと同じ）。実績が変わったときだけ数え直す
    var key = p.id + '|' + st.area;
    if (rateCache.key !== st.ver) rateCache = { key: st.ver, map: new Map() };
    if (!rateCache.map.has(key)) {
      var v = p.id === st.planId && !st.start ? st.view : S.buildView(st.book, p, st.ledger, { area: st.area }), t = v.total; // 開いている表は、いま数えた物をそのまま使う
      var ai = asOfIdx(v);
      rateCache.map.set(key, { r: ai < 0 ? null : cum(t.q, ai) / (t.plan || 1), lack: lackText(v) });
    }
    return rateCache.map.get(key);
  }
  function renderSideTree() {
    var h = '';
    $('cnt-area').textContent = st.area; $('cnt-area').hidden = !st.area; // 目次は、選んでいるエリアの商品群だけ
    st.book.depts.forEach(function (d) {
      var ps = st.book.plans.filter(function (p) { return p.dept === d && inArea(p, st.area); }); if (!ps.length) return;
      h += '<li class="dh">' + esc(d) + '</li>';
      ps.forEach(function (p) {
        var x = planRate(p), r = x.r;
        h += '<li><a href="#view" data-plan="' + esc(p.id) + '"' + (p.id === st.planId ? ' aria-current="true"' : '') + '><span>' + esc(p.name) + '</span><span class="cnt' + (r != null && x.lack ? ' lack" title="' + esc(x.lack) : '') + '">' + (r != null && x.lack ? '<i>未</i>' : '') + (r == null ? '—' : pct(r)) + '</span></a></li>';
      });
    });
    $('planTree').innerHTML = h;
  }
  function asOfIdx(v) {
    if (!v.asOf) return -1;
    for (var i = 0; i < v.cols.length; i++) if (v.cols[i].indexOf(v.asOf) >= 0) return i;
    return -1;
  }
  /** 計画表に確かめの要る商品と店（見ているエリアの店だけ・店の並びの表の順）。同じ中身の店はまとめて1行。店ごとの印が無い古い計画の本は、商品の字のまま */
  function checksOf(p) {
    var area = st.area, byCode = new Map(st.book.stores.map(function (s) { return [String(s.code), s]; }));
    var out = [];
    p.items.forEach(function (it) {
      if (!it.checks) { if (/要確認/.test(it.status || '')) out.push({ it: it, rows: [{ what: String(it.status).replace(/^要確認:/, ''), stores: [] }] }); return; }
      var groups = new Map();
      Object.keys(it.checks).map(function (c) { return byCode.get(String(c)); }).filter(function (s) { return s && (!area || s.area === area); })
        .sort(function (a, b) { return a.order - b.order; }).forEach(function (s) {
          String(it.checks[s.code]).split(/[；／]/).forEach(function (x) { x = x.trim(); if (!/^要確認/.test(x)) return; x = x.replace(/^要確認[:：]?/, ''); if (!groups.has(x)) groups.set(x, []); groups.get(x).push(s.short); });
        });
      if (groups.size) out.push({ it: it, rows: Array.from(groups, function (g) { return { what: g[0], stores: g[1] }; }) });
    });
    return out;
  }
  /** 前年比（今年 ÷ 前年同日）: 100% 以上＝青・未満＝赤（Excel の前年比の列と同じしきい＝表示の丸め 100.0%） */
  function ratioHtml(x) { return '<span class="' + (x >= 0.9995 ? 'up' : 'down') + '">' + pct(x) + '</span>'; }
  function renderSummary(p, v) {
    var t = v.total; var ai = asOfIdx(v); var ref = ai >= 0 ? ai : v.cols.length - 1;
    var sold = cum(t.q, ai); var rate = ai >= 0 && t.plan ? sold / t.plan : null; // 分母＝納品数の合計（在庫とみなす・見本と同じ）
    var lyRate = t.lyPlan ? cum(t.lyq, ref) / t.lyPlan : null;
    var title = p.dept + ' ' + p.name + (st.area ? '（' + st.area + '）' : '');
    $('asofTop').textContent = v.asOf ? '今年の実績: ' + md(v.asOf) + ' まで' : '';
    var lyShown = false; // 前年と比べる数を出したか（前年の実績が入っていない日の知らせを添える）
    if (v.asOf) {
      var lyTxt = '';
      if (lyRate != null) lyTxt = '・前年の同じ日 ' + pct(lyRate) + '（' + pt(rate != null ? rate - lyRate : null) + '）'; // 前年の計画がある商品群（おせち）
      // どの商品群も: 前年同日の売れた数と前年比（Excel の 前年同日・前年比 の列の全計と同じ数・PO 12/17・おせちは 12/27）
      if (t.lySHas) { lyTxt += '・前年同日 ' + int(t.lyS) + ' 個' + (t.lyS ? '・前年比 ' + ratioHtml(sold / t.lyS) : ''); lyShown = true; }
      else lyTxt = '・前年の実績はまだ入っていません';
      $('concl').innerHTML = esc(title) + '：' + md(v.asOf) + ' までの消化率 ' + pct(rate) + '<span class="sub">売れた ' + int(sold) + ' ／ 計画 ' + int(t.plan) + ' 個' + (t.plan ? '・送り込みの残り ' + int(t.left) + ' 個' : '') + lyTxt + '</span>';
    } else {
      $('concl').innerHTML = esc(title) + '：今年の実績はまだ入っていません<span class="sub">計画 ' + int(t.plan) + ' 個・' + (p.first_delivery ? '初回の納品 ' + md(p.first_delivery) : '納品日は計画表に無し') + '・販売の終わり ' + md(p.sell_end) + (lyRate != null ? '・前年の最終の消化率 ' + pct(lyRate) : '') + '</span>';
    }
    st.lyShown = lyShown; renderAlerts(p, v);
  }

  // ---------- 知らせ（PO 2026-12-23: 出しておくのは札だけ・押すと、すぐ横に中身） ----------
  // 数字の下の札・表の升・入っている日の表が、同じ中身（alertOf）を小窓（PopWin＝_共通/小窓）で出す。中身の鍵:
  //   L 実績が届いていない商品（i:JAN＝その商品だけ）・D 届いていない日・S 実績が届いていない店・P 計画が届いていない店（s:店＝その店だけ）・Y 前年の日・N 残数マイナス・C 計画表・G 出していない店
  //   covH・covP・cv:日|エリア＝「入っている日の表」の抜け・入っていない商品・黄色の升
  function renderAlerts(p, v) {
    var h = [], nOld = v.notAsked.length - v.lacks.length, chk = checksOf(p); PopWin.close();
    var add = function (key, tone, t, n) { h.push('<button type="button" class="al ' + tone + '" data-al="' + key + '" aria-haspopup="dialog" aria-expanded="false">' + t + ' <b>' + n + '</b></button>'); };
    if (v.missDays.length) add('D', 'warn', '実績が届いていない日', v.missDays.length + '日');
    if (v.lacks.length) add('L', 'warn', '実績が届いていない商品', v.lacks.length + '品');
    else if (nOld) add('L', 'mild', '取り出しに無い旧JAN', nOld + '品');
    if (v.silent.length) add('S', 'warn', '実績が届いていない店', v.silent.length + '店');
    if (v.noPlan.length) add('P', 'warn', '計画が届いていない店', v.noPlan.length + '店');
    if (st.lyShown && v.lyMissDays.length) add('Y', 'mild', '前年の実績が無い日', v.lyMissDays.length + '日');
    if (v.total.neg) add('N', 'mild', '残数がマイナス', v.total.neg + 'か所');
    if (chk.length) add('C', 'mild', '計画表に確かめの要る商品', chk.length + '品');
    if (v.gone.length) add('G', 'mute', '出していない店', v.gone.length + '店');
    $('notes').innerHTML = h.join('');
  }
  function daysHtml(ds) { return '<b class="dd">' + esc(dayRanges(ds)) + '</b>（' + ds.length + '日）'; }
  function itemLi(it) { return '<li>' + esc(it.name) + ' <span class="jan">' + esc(it.jan) + '</span></li>'; }
  /** 商品と日の並びを、同じ日の物どうしにまとめて出す（多い所はたたむ） */
  function lackGroups(list) {
    var g = new Map(); list.forEach(function (x) { var k = x.days.join(); if (!g.has(k)) g.set(k, { days: x.days, its: [] }); g.get(k).its.push(x.it); });
    return Array.from(g.values()).sort(function (a, b) { return b.days.length - a.days.length; }).map(function (x) {
      var li = x.its.map(itemLi); return '<p>' + daysHtml(x.days) + (x.its.length > 1 ? '・' + x.its.length + '品' : '') + '</p><ul>' + li.slice(0, 8).join('') + '</ul>' + (li.length > 8 ? '<details><summary>ほか ' + (li.length - 8) + '品</summary><ul>' + li.slice(8).join('') + '</ul></details>' : '');
    }).join('');
  }
  function fixHtml(text, jans) {
    return '<p class="fix">' + text + '</p><p class="btns">' + (jans && jans.length ? '<button type="button" class="btn sm" data-copy="' + esc(jans.join(',')) + '">JAN を写す' + (jans.length > 1 ? '（' + jans.length + '品）' : '') + '</button>' : '') + '<button type="button" class="btn sm" data-jump="drop">「1 実績を入れる」へ</button></p>';
  }
  var TAKE = '「単品別店舗別実績」を、';
  /** 店1つの中身（計画が届いていない・実績が届いていない） */
  function storeHtml(code) {
    var v = st.view, np = v.noPlan.indexOf(code) >= 0, sl = v.silent.find(function (x) { return x.code === code; }), h = '';
    var nd = null; v.areas.forEach(function (a) { a.children.forEach(function (n) { if (n.code === code) nd = n; }); });
    if (sl) h += '<p>実績が届いていない日 ' + daysHtml(sl.days) + '</p><p class="nt">どの商品の数も、1つも届いていません（休みの日なら、このままで合っています）。</p>' + fixHtml('営業していた日なら、' + TAKE + '店舗「全て」でその日の分を取り直して入れます。');
    if (np) {
      var q = nd ? sum(nd.q) : 0;
      h += '<p>この商品群の<b>計画が届いていません</b>。消化率は出せないので、売れた数と前年比で見ます。</p><p>' + (v.asOf ? md(v.asOf) + ' まで 売れた ' + int(q) + ' 個' + (nd && nd.lySHas ? '・前年同日 ' + int(nd.lyS) + ' 個' + (nd.lyS ? '・前年比 ' + ratioHtml(q / nd.lyS) : '') : '') : '今年の実績はまだありません') + '</p><p class="fix">計画のある店なら、計画表にこの店の数を足すと、消化率も出ます。</p>';
    }
    return h;
  }
  /** 鍵 → { t 題, h 中身 } */
  function alertOf(key) {
    var v = st.view, p = plan(), k = key.slice(0, 2), id = key.slice(2);
    if (k === 'i:') {
      var x = v.lacks.find(function (y) { return y.it.jan === id; }); if (!x) return null; var no = new Set(x.days);
      var js = [id].concat(x.it.olds || []), has = S.daysBetween(v.begin, v.asOf).filter(function (d) { return !no.has(d) && js.some(function (j) { return st.ledger.has(d, j, st.area); }); });
      return { t: x.it.name, h: '<p class="jan">' + esc(id) + '</p><p>実績が届いていない日 ' + daysHtml(x.days) + '</p><p>届いている日 ' + (has.length ? daysHtml(has) : 'なし') + '</p><p class="nt">売れた数と消化率は、届いている日の分だけです。</p>' + fixHtml(TAKE + 'この JAN・店舗「全て」で、届いていない日を1日ずつ取って入れると合います。', [id]) };
    }
    if (k === 's:') return { t: storeName(id), h: storeHtml(id) };
    if (k === 'cv') { var c = cov.cell.get(key); return c && { t: md(c.d) + ' ' + c.a + '：入っていない商品 ' + c.its.length + '品', h: '<ul>' + c.its.map(itemLi).join('') + '</ul>' + fixHtml(TAKE + 'この JAN・店舗「全て」で、' + md(c.d) + 'の1日分を取って入れます。', c.its.map(function (it) { return it.jan; })) + '<p class="btns"><button type="button" class="btn sm" data-go="' + esc(c.key) + '" data-a="' + esc(c.a) + '">入っている商品を見る</button></p>' }; }
    if (key === 'covH') return { t: '1本も入っていない日', h: cov.hole.map(function (r) { return '<p><b>' + esc(r.t) + '</b>　' + daysHtml(r.days) + '</p>'; }).join('') + fixHtml(TAKE + 'その日の分を1日ずつ取って入れます。') };
    if (key === 'covP') return { t: '入っていない商品のある日', h: cov.part.map(function (r) { return '<h4>' + esc(r.t) + '</h4>' + lackGroups(r.list); }).join('') };
    if (key === 'D') return { t: '実績が届いていない日', h: '<p>' + daysHtml(v.missDays) + '</p><p class="nt">この日の分は、売れた数に入っていません。</p>' + fixHtml(TAKE + 'その日の分を1日ずつ取って入れると、数えられます。') };
    if (key === 'L') {
      var olds = v.notAsked.filter(function (it) { return /（旧JAN）$/.test(it.name); });
      return { t: v.lacks.length ? '実績が届いていない商品' : '取り出しに無い旧JAN', h: lackGroups(v.lacks) + (olds.length ? '<p><b>旧JAN</b>（取り出しに足すと、旧JAN で売れた分も数えます）</p><ul>' + olds.map(itemLi).join('') + '</ul>' : '') + (v.lacks.length ? '<p class="nt">売れた数と消化率は、届いている日の分だけです。</p>' : '') + fixHtml(TAKE + 'この JAN・店舗「全て」で、届いていない日を1日ずつ取って入れると合います。', v.notAsked.map(function (it) { return it.jan; })) };
    }
    if (key === 'S') return { t: '実績が届いていない店', h: v.silent.map(function (x) { return '<p><b>' + esc(storeName(x.code)) + '</b>　' + daysHtml(x.days) + '</p>'; }).join('') + '<p class="nt">その日は、どの商品の数も1つも届いていません（休みの日なら、このままで合っています）。</p>' + fixHtml('営業していた日なら、' + TAKE + '店舗「全て」でその日の分を取り直して入れます。') };
    if (key === 'P') return { t: '計画が届いていない店', h: '<p class="big">' + v.noPlan.map(function (c) { return esc(storeName(c)); }).join('・') + '</p><p>表には出しています。消化率は出せないので、売れた数と前年比で見ます。</p><p class="fix">計画のある店なら、計画表にこの店の数を足すと、消化率も出ます。</p>' };
    if (key === 'G') return { t: '出していない店', h: '<p class="big">' + v.gone.map(function (c) { return esc(storeName(c)); }).join('・') + '</p><p>閉店した店か、計画にも実績（今年・前年）にも1度も出てこない店です。計画か実績が入ると、表に出ます。</p>' };
    if (key === 'Y') return { t: '前年の実績が無い日', h: '<p>' + daysHtml(v.lyMissDays) + '</p><p class="nt">前年と比べる数に、この日の分は入っていません。</p>' + fixHtml(TAKE + '前年の同じ日で1日ずつ取って入れると、数えられます。') };
    if (key === 'N') return { t: '残数がマイナス ' + v.total.neg + 'か所', h: '<p>計画より多く売れた商品×店です。送り込みより前に仕入れを起こしていた、と判定しています。</p>' };
    var chk = checksOf(p);
    if (key === 'C') return { t: '計画表に確かめの要る商品', h: (chk.some(function (c) { return c.rows.some(function (r) { return /入数|計算値/.test(r.what); }); }) ? '<p class="nt">数は「ケース×入数」で出しています。</p>' : '') + '<ul class="chk">' + chk.map(function (c) {
      return '<li><b>' + esc(c.it.name) + '</b> <span class="jan">' + esc(c.it.jan) + '</span><ul>' + c.rows.map(function (r) { return '<li>' + (r.stores.length ? '<span class="st">' + r.stores.map(esc).join('・') + '</span>：' : '') + esc(r.what) + '</li>'; }).join('') + '</ul></li>';
    }).join('') + '</ul>' };
    return null;
  }
  function openAlert(el) {
    var ks = el.getAttribute('data-al').split(' '), it = ks.some(function (k) { return k.slice(0, 2) === 'i:'; }); // 商品の中身には、どの商品も届いていない日も入っている
    var l = ks.filter(function (k) { return !(it && k === 'D'); }).map(alertOf).filter(function (x) { return x && x.h; }); if (!l.length) return;
    PopWin.open(el, { cls: 'warn', label: l[0].t, html: l.map(function (x) { return '<h3>' + esc(x.t) + '</h3>' + x.h; }).join('') });
  }
  function wireAlerts() {
    document.addEventListener('click', function (e) {
      var c = e.target.closest('.pw [data-copy]'), j = e.target.closest('.pw [data-jump]'), g = e.target.closest('.pw [data-go]');
      if (c) { var say = function (t) { c.textContent = t; }; try { navigator.clipboard.writeText(c.getAttribute('data-copy').split(',').join('\n')).then(function () { say('写しました'); }, function () { say('写せませんでした'); }); } catch (_) { say('写せませんでした'); } return; }
      if (j) { PopWin.close(); jumpTo(j.getAttribute('data-jump')); return; }
      if (g) { PopWin.close(); goFile(g.getAttribute('data-go'), g.getAttribute('data-a')); return; }
      var t = e.target.closest('[data-al]'); if (!t || e.target.closest('.mvm')) return;
      if (t.nodeName === 'TD' && mv.open && !e.target.closest('.alb')) return; // 移動の箱を開いている間は、升を押すと商品を選ぶ
      openAlert(t);
    });
  }

  // ---------- Excel の本（作る・見る・保存する） ----------
  // 店舗向け＝engine/form_sample.js（ひな形はエリアごと・管理で入れる）・本部向け＝engine/form_shan.js（ひな形は書式だけ engine/shan_tpl.js・どの商品群も同じ）
  var shanTpl = null;
  var NO_FS = '本部向けの形の部品を読めませんでした。画面を開き直してください（Ctrl＋F5）。';
  /** 形の作り手（本部向けの部品が無いときは「作れませんでした」の知らせへ） */
  function formOf(form) { if (form !== 'hq') return F; if (!FS || !FS.build) throw new Error(NO_FS); return FS; }
  function tplFor(form, area) {
    if (form !== 'hq') return templateOf(area);
    if (!FS || !FS.loadTemplate) return Promise.reject(new Error(NO_FS));
    if (!shanTpl) {
      shanTpl = Promise.resolve().then(function () {
        if (typeof window.SHOKA_SHAN_TPL !== 'string') throw new Error(NO_FS);
        return FS.loadTemplate(b64ToBytes(window.SHOKA_SHAN_TPL));
      });
      shanTpl.catch(function () { shanTpl = null; });
    }
    return shanTpl;
  }
  var tplCache = {};
  function templateOf(area) {
    if (!tplCache[area]) {
      var ta = TPL_AREAS.indexOf(area) < 0 ? TPL_BASE : area; // 東北 3 エリアは首都圏のひな形の書式
      var t = st.tpl[ta];
      tplCache[area] = t ? Promise.resolve().then(function () { return F.loadTemplate(b64ToBytes(t.b64)); }) : Promise.reject(new Error('ひな形（' + ta + '）がまだ入っていません。管理の画面で入れてください。'));
      tplCache[area].catch(function () { delete tplCache[area]; });
    }
    return tplCache[area];
  }
  var books = new Map(); // 鍵（実績の版・表の形・商品群・エリア・日の列の始まり）→ 本
  function keyOf(form, p, area, start) { return st.ver + '|' + form + '|' + p.id + '|' + area + '|' + (start || ''); }
  function bookKey(p, area) { return keyOf(st.form, p, area, st.start); }
  function viewsOf(wb) {
    return {
      styles: wb.book.styles, sst: wb.book.sst, files: wb.book.files,
      sheets: wb.names().map(function (n) {
        var m = wb.model(n), merges = [], re = /<mergeCell\b[^>]*ref="([^"]+)"/g, g;
        while ((g = re.exec(m.tail))) merges.push(X.rangeOf(g[1]));
        return { name: n, sheet: m, merges: merges };
      })
    };
  }
  /** 本を作る（同じ鍵は1回だけ・作っている間に同じ物を頼まれても2回作らない） */
  function getBook(p, area) {
    var key = bookKey(p, area); var b = books.get(key);
    if (b) return b;
    b = { key: key, form: st.form, plan: p.id, area: area, state: 'busy', models: {} };
    books.set(key, b);
    if (books.size > 12) books.delete(books.keys().next().value);
    var start = st.start || undefined, form = st.form; var t0 = performance.now();
    b.promise = tplFor(form, area)
      .then(function (tpl) { return (heavyBook(p, area) ? painted() : new Promise(function (res) { setTimeout(res, 0); })).then(function () { return formOf(form).build(st.book, p, st.ledger, { area: area, start: start, tpl: tpl }); }); })
      .then(function (r) { b.res = r; b.buildMs = Math.round(performance.now() - t0); return BK.openWorkbook(r.bytes); })
      .then(function (wb) { b.views = viewsOf(wb); b.state = 'ok'; b.ms = Math.round(performance.now() - t0); },
        function (e) { b.state = 'ng'; b.err = e.message || String(e); });
    return b;
  }
  var HEAVY = 600; // 商品 × シート。測って決めた（設計.md「待ちのハチ」）
  var dom = { key: '', panes: {}, css: {} }, xlStyle = null;
  /** 画面を1回描いてから次へ（本を作る間は画面が止まる＝その前に待ちのカードを出しておく。隠れた画面では描かれないので 80 ミリ秒で進む） */
  function painted() { return new Promise(function (res) { var t = setTimeout(res, 80); requestAnimationFrame(function () { requestAnimationFrame(function () { clearTimeout(t); res(); }); }); }); }
  /** 作るのに 0.3 秒を超える見込みの本か（そのエリアの商品 × シートの数）。軽い本では出さない（ちらつかせない） */
  function heavyBook(p, area) {
    return itemsOf(p, area).length * (S.storesOf(st.book, p, st.ledger, area, st.book.year + '-12-01').codes.length + 1) >= HEAVY;
  }
  var xlH = null, xlText = '';
  function endXlWait() { if (xlH) xlH.end(); xlH = null; xlText = ''; $('xlWrap').classList.remove('waiting'); }
  function waitViewer(text, heavy) {
    if (xlH && xlText === text) return; // 同じ本の待ちは1つ
    clearViewer(''); var wrap = $('xlWrap'); wrap.hidden = false; wrap.classList.add('waiting'); xlText = text;
    var vis = window.innerHeight - wrap.getBoundingClientRect().top - 24; // 表の場所が画面の下で切れるときは、見えている高さの真ん中に
    wrap.style.setProperty('--mb-place-min', (vis >= 170 && vis < 420 ? Math.round(vis) : Math.min(420, Math.round(window.innerHeight / 2))) + 'px');
    xlH = MB ? MB.wait(wrap, { text: text, delay: heavy ? 0 : undefined }) : plainWait(wrap, 'empty', text);
  }
  function clearViewer(msg) {
    endXlWait();
    $('xlBar').hidden = true; $('xlCap').hidden = true;
    dom = { key: '', panes: {}, css: {} };
    var wrap = $('xlWrap'); wrap.innerHTML = msg ? '<p class="empty">' + esc(msg) + '</p>' : ''; wrap.hidden = !msg;
  }
  function showBook(p) {
    setOut();
    if (!areasOf(p).length) { clearViewer('この商品群には、店に納める商品がありません。'); return; }
    var b = getBook(p, st.area);
    if (b.state === 'busy') {
      if (st.soft && dom.key) $('xlCap').textContent = '移動した数で表を作り直しています…'; // 前の表を出したまま待つ（画面が跳ねない）
      else waitViewer(S.bookLabel(st.area, plan()) + 'の表を作っています…', heavyBook(p, st.area));
      b.promise.then(function () { var q = plan(); if (q && b.key === bookKey(q, st.area)) showBook(q); });
      return;
    }
    if (b.state === 'ng') { clearViewer('本を作れませんでした: ' + b.err); return; }
    renderViewer(b);
  }
  function renderViewer(b) {
    var wrap = $('xlWrap'), views = b.views; endXlWait();
    var want = st.want; st.want = null; hideTip();
    if (want && want.name) { var wi = views.sheets.findIndex(function (s) { return s.name === want.name; }); if (wi >= 0) st.sheet = wi; }
    var i = st.sheet = Math.max(0, Math.min(st.sheet, views.sheets.length - 1));
    $('sheetTabs').innerHTML = views.sheets.map(function (s, j) { return '<button type="button" class="tb" data-sheet="' + j + '" aria-pressed="' + (j === i) + '">' + esc(s.name) + '</button>'; }).join('');
    var sv = st.view, tabs = $('sheetTabs').children; // 店のシートの札にも（札の字はシートの名前のまま＝印は CSS で出す）
    [[sv.noPlan, '計画なし'], [sv.silent.map(function (x) { return x.code; }), '実績なし']].forEach(function (q) { q[0].forEach(function (c) { var t = tabs[b.res.at.tab(c)]; if (t && b.res.at.tab(c)) t.setAttribute('data-m', q[1]); }); });
    $('xlBar').hidden = false;
    $('xlCap').innerHTML = '<span class="hlm">この表で確認</span>' + esc(formName(b.form)) + '・シート「' + esc(views.sheets[i].name) + '」・保存する本と同じ中身<span class="lgd">空欄＝納品の前・計画の無い商品・実績がまだ無い日 ／ 0＝売れなかった</span>' + (alertRows(b, i).size ? '<span class="lgd alk"><i></i>届いていない所（押すと中身）</span>' : '') + (marksOf(b).has(i) ? '<span class="lgd mvl"><span class="mvk out">↑ 持ち出し</span><span class="mvk in">↓ 持ち込み</span>押すと相手の店へ</span>' : '');
    $('xlCap').hidden = false;
    var left = wrap.scrollLeft, top = wrap.scrollTop, same = dom.key === b.key;
    if (!same) { dom = { key: b.key, panes: {}, css: {} }; wrap.innerHTML = ''; }
    var pane = dom.panes[i];
    if (!pane) {
      var t0 = performance.now();
      if (!b.models[i]) b.models[i] = V.sheetModel(views, i);
      var model = b.models[i], prefix = 'xv' + i; // 書式の名前はシートごとに別
      var parts = partsOf(model, prefix);
      pane = document.createElement('div'); pane.className = 'xlpane'; dom.panes[i] = pane;
      pane.__parts = parts; if (parts) parts.forEach(function (p) { pane.appendChild(p); }); else pane.appendChild(V.toDom(model, prefix));
      var zm = /<sheetView\b[^>]*\bzoomScale="(\d+)"/.exec(views.sheets[i].sheet.head || ''); // Excel で開いたときと同じ倍率（見本は 70%）
      var zoom = zm ? Number(zm[1]) / 100 : 1; if (zm) pane.style.zoom = zoom;
      dom.css[i] = V.cssOf(model, prefix);
      if (!xlStyle) { xlStyle = document.createElement('style'); document.head.appendChild(xlStyle); }
      xlStyle.textContent = Object.keys(dom.css).map(function (k) { return dom.css[k]; }).join('\n');
      wrap.appendChild(pane); wrap.hidden = false;
      if (parts) firstParts(parts, pane, wrap, zoom, want ? want.xt : same ? top : 0, b.key + '#' + i, function (q) { fitPart(b, i, q); }); else { fitNums(pane.firstChild); putMarks(b, i); }
      b.draw = Math.round(performance.now() - t0);
    }
    Object.keys(dom.panes).forEach(function (k) { dom.panes[k].classList.toggle('off', Number(k) !== i); });
    wrap.hidden = false;
    fitFrozen(pane, wrap);
    if (want) { wrap.scrollLeft = want.xl; wrap.scrollTop = want.xt; } else if (same) { wrap.scrollLeft = left; wrap.scrollTop = top; } // シートを替えても同じ所を見比べる
    PopWin.place(); // 押した所が隠れたら（シートを替えたとき）、小窓も閉じる
    window.__shokaShown = { key: b.key, sheet: i, build: b.buildMs, total: b.ms, draw: b.draw, at: performance.now() }; // 速さを測る道具が読む
  }
  // 大きい表（縦の形の年末商材は約 1,200 行）は、結んだ升を切らない所で約 60 行ずつの塊（別々の表・同じ列の幅）に分ける。
  //   見えている塊だけをすぐ作って ### を確かめ、残りは手が空いたときに1塊ずつ作る（送って近づいたら、その場で作る）。
  //   画面から遠い塊は配置の計算を省く（content-visibility）・### の確かめは近づいたときに1回だけ。
  //   行を足すたびに表全体を測り直す形は、CPU を4倍遅くして終わりの行まで 8 秒かかった（0.4.8 の試し）。
  //   上に止める見出しの行がある表（おせちの形）は分けない（見出しは表の中でしか止まらない）
  var SPLIT_MIN = 200, PART_ROWS = 60;
  function partsOf(model, prefix) {
    var rows = model.rows; if (rows.length < SPLIT_MIN) return null;
    if (rows.some(function (row) { return row.cells.some(function (c) { return c.st; }); })) return null;
    var cuts = [0], reach = 0, from = 0;
    for (var r = 0; r < rows.length; r++) {
      if (r - from >= PART_ROWS && reach <= r) { cuts.push(r); from = r; } // 上の行の結んだ升が r より下へ続いていない所だけで切る
      rows[r].cells.forEach(function (c) { if (c.rs > 1) reach = Math.max(reach, r + c.rs); });
    }
    if (cuts.length < 2) return null;
    var W = model.width + 'px', top = 0;
    return cuts.map(function (a, k) {
      var z = k + 1 < cuts.length ? cuts[k + 1] : rows.length, h = 0;
      for (var r2 = a; r2 < z; r2++) h += rows[r2].px;
      var p = document.createElement('div'); p.className = 'xlpart'; p.style.width = W; p.style.height = h + 'px'; // 作るまでは同じ高さの空き（送る長さが変わらない）
      p.__top = top; p.__h = h; p.__a = a; p.__z = z; top += h;
      p.__make = function () {
        p.__make = null; p.style.height = '';
        p.appendChild(V.toDom({ cols: model.cols, rows: rows.slice(a, z), width: model.width }, prefix));
        p.style.contentVisibility = 'auto'; p.style.containIntrinsicSize = 'auto ' + W + ' auto ' + h + 'px';
      };
      return p;
    });
  }
  /** 見えている塊をすぐ作って確かめ、残りは後で（作った物は __shokaFull＝速さを測る道具が読む） */
  function firstParts(parts, pane, wrap, zoom, top, key, fit) {
    var from = top / zoom, to = from + wrap.clientHeight / zoom;
    var now = parts.filter(function (p) { return p.__top < to && p.__top + p.__h > from; });
    now.forEach(function (p) { p.__make(); });
    now.forEach(fit); // 作ってからまとめて測る（測るたびに配置をやり直さない）
    var io = new IntersectionObserver(function (es) {
      es.forEach(function (e) { var p = e.target; if (!e.isIntersecting || p.__fit) return; if (p.__make) p.__make(); io.unobserve(p); fit(p); });
    }, { root: wrap, rootMargin: '600px 0px' });
    parts.forEach(function (p) { if (!p.__fit) io.observe(p); });
    var k = 0;
    setTimeout(function idle() {
      if (!pane.isConnected) { io.disconnect(); return; } // 別の本に替わった
      while (k < parts.length && !parts[k].__make) k++;
      if (k >= parts.length) { window.__shokaFull = { key: key, at: performance.now() }; return; }
      parts[k].__make(); setTimeout(idle, 0);
    }, 0);
  }
  /** 止める列（見本は A〜K）が表の窓の 6 割より広いとき（狭い画面）は止めない＝右の数が見えなくならないように */
  function fitFrozen(pane, wrap) {
    pane.classList.remove('nofz');
    var fz = pane.querySelectorAll('td.fz'); if (!fz.length) return;
    var w0 = wrap.getBoundingClientRect().left, right = 0;
    for (var k = 0; k < Math.min(fz.length, 400); k++) right = Math.max(right, fz[k].getBoundingClientRect().right - w0);
    if (right > wrap.clientWidth * 0.6) pane.classList.add('nofz');
  }
  /** 列に入りきらない字を Excel と同じにする: 「縮小して全体を表示」のセルは字を小さく・ほかの数は ###（押さえると数が出る）。先に全部を測り、あとでまとめて直す */
  var CELL_PAD = 6;
  function fitNums(roots) {
    roots = Array.isArray(roots) ? roots : [roots]; // 表ごと、または足した行の並び
    var over = [];
    roots.forEach(function (root) { var tds = root.querySelectorAll('td.n, td.sh'); for (var k = 0; k < tds.length; k++) { var td = tds[k], sw = td.scrollWidth, cw = td.clientWidth; if (sw > cw + 1) over.push({ td: td, sw: sw, cw: cw }); } });
    if (!over.length) return;
    var size = {};
    over.forEach(function (o) {
      if (!o.td.classList.contains('sh')) return;
      var c = o.td.className; if (!(c in size)) size[c] = parseFloat(getComputedStyle(o.td).fontSize) || 11;
      var room = o.cw - CELL_PAD, need = o.sw - CELL_PAD;
      o.fs = room > 0 && need > 0 ? Math.max(5, Math.floor(size[c] * room / need * 0.97 * 10) / 10) : 0; // 0.97＝表の倍率（70%）で字の幅が丸められても はみ出さない余り
    });
    over.forEach(function (o) {
      o.td.title = o.td.textContent;
      if (o.td.classList.contains('sh')) { if (o.fs) o.td.style.fontSize = o.fs + 'px'; return; }
      var t = o.td.textContent, dot = t.indexOf('.'); // 表示形式の無い割り切れない数は、Excel と同じに、列に入る桁まで丸める（### にしない・PO 12/22）
      if (dot > 0 && t.length - dot > 4 && isFinite(Number(t))) { var keep = Math.floor((o.cw - CELL_PAD) / (o.sw - CELL_PAD) * t.length) - dot - 1; if (keep >= 0) { o.td.textContent = String(Number(Number(t).toFixed(keep))); return; } }
      o.td.textContent = new Array(Math.max(2, Math.floor(o.cw / 8))).join('#');
    });
    // 字は大きさに比例して縮まないことがある（字の間・最小の幅）＝縮めたあともはみ出す物だけ、もう1回（測る→まとめて直す）
    var again = over.filter(function (o) { return o.fs && o.td.scrollWidth > o.td.clientWidth + 1; })
      .map(function (o) { return { o: o, sw: o.td.scrollWidth, cw: o.td.clientWidth }; });
    again.forEach(function (x) { var room = x.cw - CELL_PAD, need = x.sw - CELL_PAD; if (room > 0 && need > 0) x.o.td.style.fontSize = Math.max(5, Math.floor(x.o.fs * room / need * 10) / 10 - 0.2) + 'px'; });
  }
  function download(bytes, name, type) {
    var url = URL.createObjectURL(new Blob([bytes], { type: type }));
    var a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }

  // ---------- 出力（主＝選んでいる部門をすべて ZIP・選んで出力・端に全部門を一括。PO 2026-12-15） ----------
  var XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  var exporting = false;
  /** 出力できる本 [{ p, area }]（部門の順・エリアは店の並びの順） */
  function outBooks(keep) {
    var list = [];
    if (!st.book) return list;
    st.book.plans.forEach(function (p) { if (!keep(p)) return; areasOf(p).forEach(function (a) { list.push({ p: p, area: a }); }); });
    return list;
  }
  /** 「部門をすべて出力」の本: 選んでいる部門の、見ているエリアの仲間の分（関東を見ているときに東北は入れない） */
  function deptBooks() {
    if (!st.book || !st.area) return [];
    var g = areaGroup(st.area);
    return outBooks(function (p) { return p.dept === st.dept; }).filter(function (x) { return g.indexOf(x.area) >= 0; });
  }
  function setOut() {
    var dept = deptBooks(), all = outBooks(function () { return true; });
    var das = dept.length ? bookAreas().filter(function (a) { return dept.some(function (x) { return x.area === a; }); }) : [];
    $('outDept').textContent = st.dept ? st.dept + 'をすべて出力（' + das.concat((dept.length === 1 ? 'Excel ' : 'ZIP ') + dept.length + '冊').join('・') + '）' : 'この部門をすべて出力';
    $('outDept').disabled = exporting || !dept.length;
    $('outPick').disabled = exporting || !all.length;
    $('outAll').textContent = '全部門を一括（ZIP・' + all.length + '冊）';
    $('outAll').disabled = exporting || !all.length;
    $('outPicked').disabled = exporting || !pickedList().length;
  }
  /** 本の Excel（見ている本は作ってある物を使う・ほかは Excel だけ作る＝画面に描く分は作らない）。日の列の始まりは、見ている商品群だけ選んだ日・ほかは標準 */
  function bookRes(p, area, form) {
    var start = p.id === st.planId ? st.start : '';
    var b = books.get(keyOf(form, p, area, start));
    if (b && b.state === 'ok') return Promise.resolve(b.res);
    if (b && b.state === 'busy') return b.promise.then(function () { if (b.state !== 'ok') throw new Error(b.err); return b.res; });
    return tplFor(form, area).then(function (tpl) { return formOf(form).build(st.book, p, st.ledger, { area: area, start: start || undefined, tpl: tpl }); });
  }
  async function exportBooks(list, zipBase) {
    if (exporting || !list.length) return;
    exporting = true; setOut(); $('outMsg').textContent = '';
    var t0 = performance.now(), got = [], ng = [], form = st.form; // 出力は選んでいる形（押した時の形のまま・途中で切り替えても混ざらない）
    try {
      for (var i = 0; i < list.length; i++) {
        busy(true, '本を作っています ' + (i + 1) + ' / ' + list.length + '（' + S.bookLabel(list[i].area, list[i].p) + '）');
        await new Promise(function (r) { setTimeout(r, 0); }); // 数を出してから作る（止まって見せない）
        try { got.push(await bookRes(list[i].p, list[i].area, form)); } catch (e) { ng.push(S.bookLabel(list[i].area, list[i].p) + '：' + (e.message || e)); }
      }
      var ngText = ng.length ? '・作れなかった本 ' + ng.length + '冊（' + ng.join('／') + '）' : '';
      if (!got.length) { $('outMsg').textContent = '作れませんでした' + ngText; return; }
      var name;
      if (list.length === 1) { name = got[0].fileName; download(got[0].bytes, name, XLSX_TYPE); }
      else {
        busy(true, 'ZIP にまとめています…');
        var last = got.reduce(function (m, r) { return r.asOf && r.asOf > m ? r.asOf : m; }, '');
        name = '消化率表 ' + zipBase + (form === 'hq' ? '（本部向け）' : '') + (last ? ' ' + Number(last.slice(5, 7)) + '月' + Number(last.slice(8, 10)) + '日まで' : '') + '.zip';
        var zip = await window.YakuinZip.writeZip(got.map(function (r) { return { name: r.fileName, bytes: r.bytes }; }), { compress: false }); // xlsx は中が縮めてある＝縮め直さない
        download(zip, name, 'application/zip');
      }
      $('outMsg').textContent = '保存しました: ' + name + (list.length > 1 ? '（' + got.length + '冊）' : '') + '・' + (Math.round(performance.now() - t0) / 1000).toFixed(1) + ' 秒' + ngText;
    } finally { busy(false); exporting = false; setOut(); }
  }
  function outDept() { var g = areaGroup(st.area); exportBooks(deptBooks(), (g.indexOf(bookAreas()[0]) < 0 ? g.join('・') + ' ' : '') + st.dept); } // 東北の ZIP は名前の頭にエリア（関東の ZIP と同じ名前にしない）
  function outAll() { exportBooks(outBooks(function () { return true; }), '全部門'); }
  // 選んで出力: 部門×商品群×エリアの升に印（開いたときは、見ている本に印）。押した釦のすぐ下に開く
  function renderPick() {
    var AREAS = bookAreas();
    var h = '<thead><tr><th>部門</th><th>商品群</th>' + AREAS.map(function (a) { return '<th class="c">' + esc(a) + '</th>'; }).join('') + '</tr></thead><tbody>';
    st.book.depts.forEach(function (d) {
      var ps = st.book.plans.filter(function (p) { return p.dept === d; });
      var ks = outBooks(function (p) { return p.dept === d; }).map(function (x) { return x.p.id + '|' + x.area; });
      var on = ks.length && ks.every(function (k) { return st.pick.has(k); });
      ps.forEach(function (p, i) {
        h += '<tr' + (d === st.dept ? ' class="cur"' : '') + '>';
        if (i === 0) h += '<th scope="rowgroup" rowspan="' + ps.length + '"><label class="ck"><input type="checkbox" data-pdept="' + esc(d) + '"' + (on ? ' checked' : '') + (ks.length ? '' : ' disabled') + '> ' + esc(d) + '</label></th>';
        h += '<td>' + esc(p.name) + '</td>';
        var as = areasOf(p);
        AREAS.forEach(function (a) {
          var k = p.id + '|' + a;
          if (as.indexOf(a) < 0) h += '<td class="c sub">—</td>';
          else h += '<td class="c"><label class="ck"><input type="checkbox" data-pk="' + esc(k) + '" aria-label="' + esc(a + p.name) + '"' + (st.pick.has(k) ? ' checked' : '') + '></label></td>';
        });
        h += '</tr>';
      });
    });
    $('tPick').innerHTML = h + '</tbody>';
    var n = pickedList().length;
    $('outPicked').textContent = n ? '選んだ ' + n + '冊を出力（' + (n === 1 ? 'Excel' : 'ZIP') + '）' : '選んだ本を出力';
    setOut();
  }
  function openPick(open) {
    var box = $('pickBox'); var o = open == null ? box.hidden : open;
    if (o && !st.pick.size && plan() && st.area) st.pick.add(plan().id + '|' + st.area);
    box.hidden = !o; $('outPick').setAttribute('aria-expanded', String(o));
    if (o) renderPick();
  }
  function pickedList() { return outBooks(function () { return true; }).filter(function (x) { return st.pick.has(x.p.id + '|' + x.area); }); } // 計画の本が替わって無くなった印は数えない
  function outPicked() { var list = pickedList(); exportBooks(list, '選んだ' + list.length + '冊'); }

  // ---------- つなぐ ----------
  // ---------- 店舗間移動（0.6.0・PO 2026-12-22） ----------
  //   入れる＝商品・持ち出す店・持ち込む店・移動日・数 → 窓口に1件 → 計画に足し引きした本（S.applyMoves）で、見出し・表・出力を全部描き直す（計画の本は書き換えない）。
  //   見せる＝表の「その商品×移動日」の升に、持ち出し（橙・上へ抜ける矢印）／持ち込み（青・下へ入る矢印）。押すと相手の店の升まで案内する。
  var mv = { open: false, item: '', from: '', to: '', busy: false, rid: '', key: '', all: false, go: 0, tip: null, tipTimer: null, pin: false, pos: '' };
  var SIDE = { out: '持ち出し', in: '持ち込み' };
  function still() { return !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches); }
  function storeOf(code) { return st.book.stores.find(function (s) { return String(s.code) === String(code); }); }
  function storeName(code) { var s = storeOf(code); return s ? s.short : String(code); }
  function moveById(id) { return st.moves.concat(st.zeros).find(function (m) { return m.id === id; }); }
  function moveArea(m) { var s = storeOf(m.from); return s ? s.area : m.area; }
  /** 移動の片方の店が、どの表のどの商品に出るか → { plan, area, jan }。持ち込みは、エリアが違うと別の商品群のことがある（S.landOf・0.6.7） */
  function sideOf(m, side) { var l = side === 'in' ? st.moveLand.get(m.id) : null, s = side === 'in' ? storeOf(m.to) : null; return l || { plan: m.plan, area: s ? s.area : moveArea(m), jan: m.jan }; }
  function touches(m, planId, area) { return ['out', 'in'].some(function (side) { var x = sideOf(m, side); return x.plan === planId && x.area === area; }); }
  function crosses(m) { return sideOf(m, 'in').area !== moveArea(m); }
  /** 移動の店の名前（エリアをまたぐときは、エリアも添える） */
  function moveStore(m, side) { return storeName(side === 'out' ? m.from : m.to) + (crosses(m) ? '（' + sideOf(m, side).area + '）' : ''); }
  /** 元の計画の本に、いま使う移動を当てる */
  function applyMoves() {
    var r = S.applyMoves(st.book0, st.moves); st.book = r.book; st.moveOver = r.over; st.moveLand = r.lands; mv.views = new Map();
    st.moveBad = new Map(r.bad.map(function (x) { return [x.move.id, x.why]; })); st.turned = S.turnedMoves(st.book0, st.moves);
  }
  /** 移動が変わった → 当て直して描き直す。表は同じシート・同じ所のまま（店が増えてシートの番号がずれても名前で合わせる） */
  function setMoves(r) {
    st.moves = r.moves || []; st.zeros = r.zeros || []; st.want = viewAt(); applyMoves(); st.ver++;
    st.soft = true; try { renderAll(); } finally { st.soft = false; }
  }
  function viewAt() { var w = $('xlWrap'); var on = $('sheetTabs').querySelector('[aria-pressed="true"]'); return { xl: w.scrollLeft, xt: w.scrollTop, name: on ? on.textContent : '' }; }
  function moveItems(p) { return itemsOf(p, st.area).filter(function (it) { return S.movable(it, st.area); }); }
  function moveFrom(p) { var d = st.book.year + '-12-01'; return p.first_delivery && p.first_delivery < d ? p.first_delivery : d; } // 窓口の moveFrom_ と同じ
  /** 店×商品の いまの計画と残り（残り＝計画 − 売れた数。表の残数と同じ数） */
  function stockOf(it, code) {
    if (!st.soldMap) { st.soldMap = new Map(); st.view.cats.forEach(function (c) { c.children.forEach(function (n) { n.children.forEach(function (x) { st.soldMap.set(n.item.jan + '|' + x.code, sum(x.q)); }); }); }); }
    var pl = S.planOf(it, code); return { plan: pl, left: pl - (st.soldMap.get(it.jan + '|' + code) || 0) };
  }
  /** 持ち込む店の いまの計画と残り。よそのエリアの店は、着く表の数（計画の無い店の残りは出さない） */
  function stockTo(it, code) {
    var s = storeOf(code); if (!s || s.area === st.area) return stockOf(it, code);
    var l = S.landOf(st.book0, { plan: st.planId, jan: it.jan, from: mv.from || anyStoreHere(), to: code, date: $('mvDate').value }), p = planById(l.plan.id), x = p.items.find(function (y) { return y.jan === l.item.jan; }), ap = S.planOf(x, code) ? 0 : S.areaPlanOf(x, s.area);
    var out = { plan: ap || S.planOf(x, code), left: null, ap: !!ap, at: s.area + 'の「' + p.dept + ' ' + p.name + '」の表に入ります' };
    if (ap || !(out.plan > 0)) return out;
    var k = p.id + '|' + x.jan + '|' + s.area, v = mv.views.get(k); if (!v) { v = S.buildView(st.book, Object.assign({}, p, { items: [x] }), st.ledger, { area: s.area }); mv.views.set(k, v); }
    var q = 0; v.cats.forEach(function (c) { c.children.forEach(function (n) { n.children.forEach(function (y) { if (y.code === String(code)) q += sum(y.q); }); }); });
    out.left = out.plan - q; return out;
  }
  function anyStoreHere() { return String(st.book.stores.find(function (s) { return s.area === st.area; }).code); }
  function shownMoves() { return st.moves.concat(st.zeros).filter(function (m) { return mv.all || touches(m, st.planId, st.area); }); }

  function renderMove() {
    var p = plan(); if (!p) return;
    var items = moveItems(p), here = st.moves.filter(function (m) { return touches(m, p.id, st.area); }).length;
    $('mvOpen').disabled = !items.length; $('mvWhy').hidden = !!items.length;
    $('mvCnt').textContent = here ? here + '件' : ''; $('mvCnt').hidden = !here;
    var bad = st.moves.filter(function (m) { return st.moveBad.has(m.id) || askable(m); }).length;
    $('cnt-mv').textContent = st.moves.length; $('mvBad').hidden = !bad; $('mvBad').textContent = '確かめが要る移動 ' + bad + '件';
    if (!items.length) mv.open = false;
    if (mv.ask && (!mv.open || mv.ask.at !== p.id + '|' + st.area)) closeAsk();
    $('mvBox').hidden = !mv.open; $('mvOpen').setAttribute('aria-expanded', String(mv.open));
    if (!mv.open) return;
    if (!items.some(function (it) { return it.jan === mv.item; })) mv.item = '';
    var names = {}; items.forEach(function (it) { names[it.name] = (names[it.name] || 0) + 1; });
    $('mvItem').innerHTML = '<option value="">商品を選ぶ（下の表の商品を押しても選べます）</option>' + p.categories.map(function (c) {
      var l = items.filter(function (it) { return it.category === c; });
      return l.length ? '<optgroup label="' + esc(c) + '">' + l.map(function (it) { return '<option value="' + esc(it.jan) + '"' + (it.jan === mv.item ? ' selected' : '') + '>' + esc(it.name + (names[it.name] > 1 ? '（' + it.jan + '）' : '')) + '</option>'; }).join('') + '</optgroup>' : '';
    }).join('');
    var d = $('mvDate'); d.min = moveFrom(p); d.max = p.sell_end; if (!d.value || d.value < d.min || d.value > d.max) { var t = todayIso(); d.value = t < d.min ? d.min : t > d.max ? d.max : t; }
    renderStores(); renderMoveList();
  }
  function moveItem() { var p = plan(); return mv.item ? p.items.find(function (x) { return x.jan === mv.item; }) : null; }
  /** 2つの店の選び口（店の並びは正の表の順）。計画の無い店からは持ち出せない。持ち込む店は、ほかのエリアの店も選べる（PO 2026-12-23・いま見ているエリアが先） */
  function renderStores() {
    var it = moveItem(), day = $('mvDate').value;
    var every = st.book.stores.filter(function (s) { return !(s.closed && s.closed <= day); }).sort(function (a, b) { return a.order - b.order; }), list = every.filter(function (s) { return s.area === st.area; });
    var opt = function (cur, off) { return '<option value="">店を選ぶ</option>' + opts(list, cur, off); };
    var opts = function (l, cur, off) { return l.map(function (s) {
      var c = String(s.code), k = it && s.area === st.area ? stockOf(it, c) : null;
      return '<option value="' + esc(c) + '"' + (c === cur ? ' selected' : '') + (off(c, k) ? ' disabled' : '') + '>' + esc(s.short + (k ? k.plan ? '（計画 ' + int(k.plan) + '・残り ' + int(k.left) + '）' : '（計画なし）' : '')) + '</option>';
    }).join(''); };
    var others = every.map(function (s) { return s.area; }).filter(function (a, i, l) { return a !== st.area && l.indexOf(a) === i; });
    if (it && mv.from && !(stockOf(it, mv.from).plan > 0)) mv.from = '';
    if (mv.to && mv.to === mv.from) mv.to = '';
    [mv.from, mv.to].forEach(function (c, i) { if (c && !(i ? every : list).some(function (s) { return String(s.code) === c; })) mv[i ? 'to' : 'from'] = ''; });
    $('mvFrom').innerHTML = opt(mv.from, function (c, k) { return !!k && !(k.plan > 0); }); var same = function (c) { return c === mv.from; };
    $('mvTo').innerHTML = '<option value="">店を選ぶ</option><optgroup label="' + esc(st.area) + '">' + opts(list, mv.to, same) + '</optgroup>' + others.map(function (a) { return '<optgroup label="' + esc(a) + '">' + opts(every.filter(function (s) { return s.area === a; }), mv.to, same) + '</optgroup>'; }).join('');
    $('mvFrom').disabled = $('mvTo').disabled = !it;
    preview();
  }
  /** 入れる前に、2つの店の計画と残りが「いま → 移動の後」でどう変わるかを見せる */
  function preview() {
    var it = moveItem(), q = moveQty(); var ready = !!(it && mv.from && mv.to && q > 0);
    [['mvFromN', mv.from, -1], ['mvToN', mv.to, 1]].forEach(function (x) {
      var k = it && x[1] ? (x[2] > 0 ? stockTo : stockOf)(it, x[1]) : null; var n = q > 0 ? q * x[2] : 0;
      var ba = function (a) { return int(a) + (n ? ' → <b>' + int(a + n) + '</b>' : ''); };
      $(x[0]).innerHTML = k ? (k.ap ? 'エリアの計画 ' : '計画 ') + ba(k.plan) + (k.left === null ? '' : '<span class="sep">残り ' + ba(k.left) + '</span>') + (k.at ? '<span class="at">' + esc(k.at) + '</span>' : '') : '&nbsp;';
    });
    $('mvCase').textContent = it && it.irisu > 1 ? '（1ケース ' + it.irisu + '個）' : '';
    $('mvBox').classList.toggle('ready', ready);
    var k = it && mv.from ? stockOf(it, mv.from) : null;
    $('mvWarn').textContent = !k || !(q > 0) ? '' : q > k.plan ? storeName(mv.from) + 'の計画 ' + int(k.plan) + '個より多い数は動かせません。' : q > k.left ? storeName(mv.from) + (k.left > 0 ? 'の残り ' + int(k.left) + '個より多い数です。' : 'は、いまの数では残りがありません（残数 ' + int(k.left) + '）。') + '合っていれば、そのまま移動できます。' : '';
    $('mvWarn').classList.toggle('ng', !!k && q > k.plan);
    $('mvAdd').disabled = mv.busy;
  }
  function moveQty() { var v = $('mvQty').value.trim(); return /^\d{1,5}$/.test(v) ? Number(v) : 0; }
  function moveSay(html, ng) { $('mvMsg').innerHTML = html; $('mvMsg').classList.toggle('ng', !!ng); }
  function moveItemOf(m) { var p = planById(m.plan); return p && p.items.find(function (x) { return x.jan === m.jan; }); }
  function moveText(m) { var it = moveItemOf(m); return (it ? it.name : m.name) + '　' + moveStore(m, 'out') + ' → ' + moveStore(m, 'in') + '　' + int(m.qty) + '個（' + md(m.date) + '）'; }
  async function addMove() {
    if (mv.busy) return;
    var p = plan(), it = moveItem(), q = moveQty(), d = $('mvDate').value; var miss = null;
    if (!it) miss = ['mvItem', '商品を選んでください。']; else if (!mv.from) miss = ['mvFrom', '持ち出す店を選んでください。']; else if (!mv.to) miss = ['mvTo', '持ち込む店を選んでください。'];
    else if (!d || d < $('mvDate').min || d > $('mvDate').max) miss = ['mvDate', '移動日は ' + md($('mvDate').min) + '〜' + md($('mvDate').max) + ' で入れてください。'];
    else if (!q) miss = ['mvQty', '数を 1 以上の整数で入れてください。']; else if (q > stockOf(it, mv.from).plan) miss = ['mvQty', storeName(mv.from) + 'の計画 ' + int(stockOf(it, mv.from).plan) + '個より多い数は動かせません。'];
    if (miss) { moveSay(esc(miss[1]), true); $(miss[0]).focus(); return; }
    var data = { plan: p.id, jan: it.jan, from: mv.from, to: mv.to, date: d, qty: q, back: false };
    if (!askNew(data)) await sendMove(data, '移動しました');
  }
  /** 1件を窓口へ。通信が切れて同じ物を送り直すときは、同じ操作番号のまま（2件にならない）。逆向きの移動を、ほかの人が先に入れていたら、書かずに「確かめ」が返る */
  async function sendMove(data, done) {
    var key = JSON.stringify(data); if (mv.key !== key || !mv.rid) { mv.key = key; mv.rid = rid(); }
    mv.busy = true; $('mvAdd').disabled = true; $('mvAdd').textContent = '移動しています…'; $('mvBox').classList.add('going'); moveSay('');
    try {
      var r = await callGAS('addMove', data, mv.rid); mv.rid = ''; mv.busy = false;
      if (r.state === '確かめ') { setMoves(r); if (!askNew(data)) moveSay('逆向きの移動が、もう入っています。画面を読み込み直してから、もう一度入れてください', true); return; }
      $('mvQty').value = ''; closeAsk();
      setMoves(r);
      moveSay('<b>' + esc(done) + '</b>　' + esc(moveText(r.move)) + ' <button type="button" class="btn sm" data-mvsee="' + esc(r.move.id) + '">表で見る</button>');
    } catch (e) { mv.busy = false; moveSay('移動できませんでした（' + esc(e.message) + '）', true); }
    finally { $('mvAdd').textContent = '移動する'; $('mvAdd').disabled = false; $('mvBox').classList.remove('going'); }
  }
  async function cancelMove(id, btn) {
    var m = moveById(id); if (!m || mv.busy) return;
    mv.busy = true; btn.disabled = true; btn.textContent = '取り消しています…'; var txt = moveText(m), undo = [{ id: id, was: 0, qty: m.qty }];
    try {
      var r = await callGAS('cancelMove', { id: id }, rid()); mv.busy = false; mv.undo = undo; closeAsk(); setMoves(r);
      moveSay('<b>取り消しました</b>　' + esc(txt) + ' <button type="button" class="btn sm" id="mvUndo">元に戻す</button>');
    } catch (e) { mv.busy = false; btn.disabled = false; btn.textContent = '取り消す'; moveSay('取り消せませんでした（' + esc(e.message) + '）', true); }
  }
  // ----- 逆向きの移動の確かめと、数の直し（0.9.1・PO 2026-12-29「訂正なのか本当に差し戻しなのかを確認して進められるように」） -----
  //   mv.ask = { kind: new（いま入れようとした data）| old（入れてある逆向きの移動 id）| fix（一覧の「数を直す」）, rows: [{ id, was, now（打った字）}]＝元の移動, qty: 戻しの数, over: 元の移動に当てきれない数, at }
  /** 逆向きで、まだ確かめていない移動 */
  function askable(m) { return st.turned.has(m.id); }
  /** これから入れる移動が逆向きなら、確かめの箱を出す → 出したか */
  function askNew(data) { var l = S.backMoves(st.book0, st.moves, data); if (l.length) openAsk('new', l, { data: data, qty: data.qty }); return !!l.length; }
  function openAsk(kind, list, more) {
    var a = mv.ask = Object.assign({ kind: kind, at: st.planId + '|' + st.area, rows: list.map(function (x) { return { id: x.move.id, was: x.move.qty, now: String(x.move.qty - x.take) }; }) }, more);
    a.over = Math.max(0, (a.qty || 0) - sum(list.map(function (x) { return x.take; }))); moveSay(''); renderAsk(); markAsk();
    $('mvAsk').scrollIntoView({ block: 'nearest' }); var i = $('mvAsk').querySelector('input:not(:disabled)'); if (i) { i.focus(); i.select(); }
  }
  function closeAsk() { if (!mv.ask) return; mv.ask = null; $('mvAsk').hidden = true; $('mvAsk').innerHTML = ''; markAsk(); }
  /** 下の一覧の、元の移動の行にも色を付ける */
  function markAsk() { var ids = mv.ask ? mv.ask.rows.map(function (r) { return r.id; }) : []; document.querySelectorAll('#tMoves tr[data-mv]').forEach(function (tr) { tr.classList.toggle('mvhit', ids.indexOf(tr.getAttribute('data-mv')) >= 0); }); }
  function moveWay(m) { return '<span class="mvk out">' + esc(moveStore(m, 'out')) + '</span> → <span class="mvk in">' + esc(moveStore(m, 'in')) + '</span>'; }
  /** 入れた日時と、入れた人（苗字＋略式の役職・PO 2026-12-30） */
  function moveAt(m) { return esc(String(m.at || '').slice(5, 16).replace(/-/g, '/')) + (m.by ? '<span class="who">' + esc(m.mine ? '自分' : m.by) + '</span>' : ''); }
  function renderAsk() {
    var a = mv.ask, first = moveById(a.rows[0].id), it = moveItemOf(first), n = a.kind === 'new' ? a.data : a.kind === 'old' ? moveById(a.id) : null, off = a.kind === 'old' && !n.can;
    $('mvAsk').innerHTML = '<p class="h">' + (n ? '<b>逆向きの移動が、もう入っています。数の直しですか？　本当に戻しましたか？</b>' : '<b>正しい数に直してください</b>') + '<span>' + esc(it ? it.name : first.name) + '</span></p>' +
      '<div class="tbl fit"><table class="t"><thead><tr><th></th><th>移動日</th><th>持ち出し → 持ち込み</th><th class="num">数</th><th>入れた日時・人</th></tr></thead><tbody>' + a.rows.map(function (r, i) {
        var m = moveById(r.id);
        return '<tr class="mvhit"><td>元の移動</td><td>' + md(m.date) + '</td><td>' + moveWay(m) + '</td><td class="num fx"><label>' + int(m.qty) + ' → <input type="text" inputmode="numeric" maxlength="5" autocomplete="off" data-askq="' + i + '" value="' + esc(r.now) + '" aria-label="' + esc(moveText(m)) + ' の正しい数"> 個</label></td><td>' + moveAt(m) + '</td></tr>';
      }).join('') + (n ? '<tr><td>' + (a.kind === 'new' ? 'いま入れる分' : '逆向きの移動') + '</td><td>' + md(n.date) + '</td><td>' + moveWay(n) + '</td><td class="num">' + int(n.qty) + ' 個</td><td>' + (a.kind === 'new' ? '' : moveAt(n)) + '</td></tr>' : '') + '</tbody></table></div>' +
      '<div class="pick"><div><button type="button" class="btn main" data-ask="fix"></button><span id="mvAskFix"></span></div>' + (n ? '<div><button type="button" class="btn" data-ask="back"' + (off ? ' disabled' : '') + '>本当に戻した</button><span>' + (a.kind === 'new' ? '元の移動は残して、' + int(n.qty) + '個を入れます' : off ? '選べるのは、これを入れた本人と管理者だけです' : '2つとも、このまま残します') + '</span></div>' : '') + '<div><button type="button" class="btn sm" data-ask="no">やめる</button></div></div>';
    $('mvAsk').hidden = false; askLabel();
  }
  /** 打ってある数 → 直す中身（正しくない・変わっていないなら null） */
  function askChanges() {
    var a = mv.ask, bad = a.rows.some(function (r) { return !/^\d{1,5}$/.test(r.now.trim()); }); if (bad) return null;
    var l = a.rows.map(function (r) { return { id: r.id, was: r.was, qty: Number(r.now) }; }).filter(function (c) { return c.was !== c.qty; }); if (!l.length) return null;
    return a.kind === 'old' ? l.concat([{ id: a.id, was: moveById(a.id).qty, qty: a.over }]) : l;
  }
  /** 釦に、押すと何になるかを書く */
  function askLabel() {
    var a = mv.ask, b = $('mvAsk').querySelector('[data-ask="fix"]'), l = askChanges(), mine = (l || []).filter(function (c) { return c.id !== a.id; }), c = mine[0]; b.disabled = !l;
    b.textContent = !l ? '元の数を直す' : mine.length > 1 ? '元の ' + mine.length + '件を直す' : '元の数を ' + int(c.was) + ' → ' + int(c.qty) + ' に直す';
    $('mvAskFix').textContent = a.kind === 'fix' ? '' : a.kind === 'old' ? '逆向きの ' + int(moveById(a.id).qty) + '個は ' + int(a.over) + '個に直します' : 'いまの ' + int(a.qty) + '個は入れません' + (a.over ? '。多い分の ' + int(a.over) + '個は、直したあとに入れてください' : '');
  }
  async function sendFix(changes, done, btn) {
    if (mv.busy) return; mv.busy = true; var a = mv.ask, over = a && a.kind === 'new' ? a.over : 0, say = changes.filter(function (c) { return !a || c.id !== a.id; }).map(function (c) { var m = moveById(c.id); return m ? moveText(m).replace(int(m.qty) + '個（', int(c.was) + ' → ' + int(c.qty) + '個（') : ''; }).filter(Boolean).join('・');
    var bs = document.querySelectorAll('#mvAsk button, #mvUndo'), b = a ? $('mvAsk').querySelector('[data-ask="fix"]') : btn, was = b.textContent; bs.forEach(function (x) { x.disabled = true; }); b.disabled = true; b.textContent = a ? '直しています…' : '戻しています…';
    try {
      var r = await callGAS('fixMoves', { changes: changes }, rid()); mv.busy = false; if (a && a.kind === 'new') $('mvQty').value = over || ''; closeAsk(); setMoves(r);
      if (r.state === '変わった') { moveSay('ほかの人が先に直していました。いまの数に替えたので、もう一度確かめてください。', true); return; }
      mv.undo = changes.map(function (c) { return { id: c.id, was: c.qty, qty: c.was }; });
      moveSay('<b>' + esc(done) + '</b>　' + esc(say) + (a ? ' <button type="button" class="btn sm" id="mvUndo">元に戻す</button>' : ''));
    } catch (e) { mv.busy = false; bs.forEach(function (x) { x.disabled = false; }); b.disabled = false; b.textContent = was; moveSay('直せませんでした（' + esc(e.message) + '）', true); }
  }
  /** 入れてある逆向きの移動を「本当に戻した」にする */
  async function keepBack(id, btn) {
    if (mv.busy) return; mv.busy = true; btn.disabled = true; btn.textContent = '残しています…'; var m = moveById(id), txt = moveText(m);
    try { var r = await callGAS('markBack', { id: id, back: true }, rid()); mv.busy = false; closeAsk(); setMoves(r); moveSay('<b>戻した移動として残しました</b>　' + esc(txt)); }
    catch (e) { mv.busy = false; btn.disabled = false; btn.textContent = '本当に戻した'; moveSay('残せませんでした（' + esc(e.message) + '）', true); }
  }
  function clickAsk(b) {
    var a = mv.ask, k = b.getAttribute('data-ask'); if (!a || mv.busy) return;
    if (k === 'no') { closeAsk(); return; }
    if (k === 'fix') { var l = askChanges(); if (l) sendFix(l, '直しました'); return; }
    if (a.kind === 'old') keepBack(a.id, b); else sendMove(Object.assign({}, a.data, { back: true }), '戻した分を入れました');
  }
  /** 直した記録（窓口の「2026-12-29 12:50:11 30→12 だれ」）→ 一覧に出す字 */
  function fixText(m) { var x = /^\d{4}-(\d\d)-(\d\d) (\d\d:\d\d):\d\d (\d+)→(\d+)(?: (.+))?$/.exec(m.fix || ''); return x ? x[1] + '/' + x[2] + ' ' + x[3] + ' に ' + int(Number(x[4])) + ' → ' + int(Number(x[5])) + (x[6] ? '（' + x[6] + '）' : '') : ''; }

  function renderMoveList() {
    var list = shownMoves().sort(function (a, b) { return a.zero !== b.zero ? (a.zero ? 1 : -1) : askable(a) !== askable(b) ? (askable(a) ? -1 : 1) : a.date < b.date ? 1 : a.date > b.date ? -1 : a.at < b.at ? 1 : -1; }); var every = st.moves.length + st.zeros.length, other = every - list.length;
    $('mvAllBox').hidden = !every || (!mv.all && !other); $('mvAll').textContent = mv.all ? 'この商品群だけにする' : 'ほかの商品群・エリアの移動も出す（' + other + '件）'; $('mvAll').setAttribute('aria-pressed', String(mv.all));
    $('mvList').hidden = !list.length; $('mvNone').hidden = !!list.length;
    if (!list.length) { $('tMoves').innerHTML = ''; return; }
    $('tMoves').innerHTML = '<thead><tr><th>移動日</th>' + (mv.all ? '<th>商品群</th><th>エリア</th>' : '') + '<th>商品</th><th>持ち出し → 持ち込み</th><th class="num">数</th><th>入れた日時・人</th><th></th></tr></thead><tbody>' + list.map(function (m) {
      var p = planById(m.plan), it = moveItemOf(m), why = st.moveBad.get(m.id);
      return '<tr data-mv="' + esc(m.id) + '"' + (m.zero ? ' class="zero"' : '') + '><td>' + md(m.date) + '</td>' + (mv.all ? '<td>' + esc(p ? p.dept + ' ' + p.name : m.plan) + '</td><td>' + esc(moveArea(m) + (crosses(m) ? ' → ' + sideOf(m, 'in').area : '')) + '</td>' : '') + '<td class="nm">' + esc(it ? it.name : m.name) + (why ? '<span class="tag ng">数に入っていません: ' + esc(why) + '</span>' : m.zero ? '<span class="tag old">0個に直した分</span>' : askable(m) ? '<span class="tag part">逆向きの移動</span>' : m.back ? '<span class="tag old">戻した分</span>' : '') + '</td>' +
        '<td>' + moveWay(m) + '</td><td class="num">' + (m.zero ? 0 : int(m.qty)) + '</td><td>' + moveAt(m) + (fixText(m) ? '<span class="old">直し ' + esc(fixText(m)) + '</span>' : '') + '</td>' +
        '<td class="act">' + (m.zero ? '<button type="button" class="btn sm" data-mvre="' + esc(m.id) + '">元に戻す</button>' : (why ? '' : '<button type="button" class="btn sm" data-mvsee="' + esc(m.id) + '">表で見る</button> ') + (askable(m) ? '<button type="button" class="btn sm ask" data-mvask="' + esc(m.id) + '">確かめる</button> ' : '<button type="button" class="btn sm" data-mvfix="' + esc(m.id) + '">数を直す</button> ') + (m.can ? '<button type="button" class="btn sm del" data-mvdel="' + esc(m.id) + '">取り消す</button>' : '')) + '</td></tr>';
    }).join('') + '</tbody>'; markAsk();
  }
  function openMove(open) { mv.open = open === undefined ? !mv.open : open; moveSay(''); closeAsk(); renderMove(); }

  // ----- 表の中の矢印 -----
  /** 移動の升（その商品×移動日・表に無い日なら日の列の初め） */
  function placeOf(b, m, side) { var code = side === 'out' ? m.from : m.to, at = b.res.at, jan = sideOf(m, side).jan; return at.find(code, jan, m.date) || (b.res.days.length ? at.find(code, jan, b.res.days[0]) : null); }
  function marksOf(b) {
    if (b.marks) return b.marks; b.marks = new Map(); var by = new Map();
    st.moves.forEach(function (m) {
      if (st.moveBad.has(m.id)) return;
      ['out', 'in'].forEach(function (side) {
        var o = sideOf(m, side); if (o.plan !== b.plan || o.area !== b.area) return; // エリアをまたぐ移動は、片方ずつ別の表に出る
        var at = placeOf(b, m, side); if (!at) return; var k = [at.sheet, at.r, at.c, side].join('|'); var x = by.get(k);
        if (!x) { x = { r: at.r, c: at.c, side: side, ids: [] }; by.set(k, x); if (!b.marks.has(at.sheet)) b.marks.set(at.sheet, []); b.marks.get(at.sheet).push(x); }
        x.ids.push(m.id);
      });
    });
    return b.marks;
  }
  function rowAt(model, r) { if (!model.__at) { model.__at = new Map(); model.rows.forEach(function (x, k) { model.__at.set(x.r, k); }); } return model.__at.get(r); }
  /** 表の升（行 r・列 c）の td。まだ作っていない塊なら、その場で作る */
  function cellAt(b, i, r, c) {
    var pane = dom.panes[i], model = b.models[i]; var k = pane && model ? rowAt(model, r) : undefined; if (k === undefined) return null;
    var host = pane, a = 0;
    if (pane.__parts) { host = pane.__parts.find(function (x) { return x.__a <= k && k < x.__z; }); a = host.__a; if (host.__make) host.__make(); }
    var j = model.rows[k].cells.findIndex(function (x) { return x.c === c; }); var tr = host.firstChild.tBodies[0].rows[k - a];
    return tr && j >= 0 ? tr.cells[j] : null;
  }
  var ARROW = 'M6 .8 11.2 7H8v8.2H4V7H.8z';
  function arrowOf() { var s = document.createElementNS(SVGNS, 'svg'), p = document.createElementNS(SVGNS, 'path'); s.setAttribute('viewBox', '0 0 12 16'); s.setAttribute('class', 'mva'); s.setAttribute('aria-hidden', 'true'); p.setAttribute('d', ARROW); s.appendChild(p); return s; }
  function markText(m, side) { return SIDE[side] + ' ' + moveStore(m, side === 'out' ? 'in' : 'out') + (side === 'out' ? 'へ ' : 'から ') + int(m.qty) + '個（' + md(m.date) + '）'; }
  /** 作った所（シート全体か、1つの塊）に矢印を置く。### の確かめ（fitNums）のあと */
  /** 表の中の、届いていない所（画面だけ・保存する Excel には出さない）→ Map(行 → [{ c, key, kind, n }])。
   *  kind: name＝商品名の下の「未 20日」・day＝その日の数の升（ななめの線）・day0＝日の見出しの升（線と角の三角）・head＝店の名前の升（「！」） */
  function alertRows(b, i) {
    if (!b.al) { if (!st.view || b.key !== bookKey(plan(), st.area)) return new Map(); b.al = []; b.view = st.view; }
    if (b.al[i]) return b.al[i];
    var m = b.al[i] = new Map(), at = b.res.at, v = b.view;
    var add = function (l, key, kind, n) { l.forEach(function (x) { if (!m.has(x.r)) m.set(x.r, []); m.get(x.r).push({ c: x.c, key: key, kind: kind, n: n }); }); };
    v.lacks.forEach(function (x) { var q = at.row(x.it.jan, i); if (!q) return; add([{ r: q.r + 1, c: q.c }], 'i:' + x.it.jan, 'name', x.days.length); add(at.days(x.it.jan, x.days, i), 'i:' + x.it.jan, 'day'); });
    if (v.missDays.length) add(at.heads(v.missDays, i), 'D', 'day0');
    new Set(v.noPlan.concat(v.silent.map(function (x) { return x.code; }))).forEach(function (c) { add(at.store(c, i), 's:' + c, 'head'); });
    return m;
  }
  function putAlerts(b, i, part) {
    var rows = b.models[i].rows, m = alertRows(b, i); if (!m.size) return;
    for (var k = part ? part.__a : 0, z = part ? part.__z : rows.length; k < z; k++) (m.get(rows[k].r) || []).forEach(function (x) {
      var td = cellAt(b, i, rows[k].r, x.c); if (!td) return; var had = td.getAttribute('data-al'); if (had && had.split(' ').indexOf(x.key) >= 0) return;
      td.setAttribute('data-al', had ? had + ' ' + x.key : x.key); td.removeAttribute('title'); if (x.kind !== 'name' && x.kind !== 'head') td.classList.add('ald'); if (x.kind === 'day' || td.querySelector('.alb')) return;
      var bt = document.createElement('button'); bt.type = 'button'; bt.className = 'alb ' + x.kind; bt.setAttribute('aria-haspopup', 'dialog'); bt.setAttribute('aria-expanded', 'false');
      bt.textContent = x.kind === 'name' ? '未 ' + x.n + '日' : x.kind === 'head' ? '！' : ''; bt.setAttribute('aria-label', x.kind === 'name' ? '実績が届いていない日 ' + x.n + '日。押すと中身' : '届いていない物があります。押すと中身');
      td.classList.add('alc'); td.insertBefore(bt, td.firstChild);
    });
  }
  function putMarks(b, i, part) {
    putAlerts(b, i, part);
    (marksOf(b).get(i) || []).forEach(function (x) {
      if (part) { var k = rowAt(b.models[i], x.r); if (k === undefined || k < part.__a || k >= part.__z) return; }
      var td = cellAt(b, i, x.r, x.c); if (!td || td.querySelector('.mvm.' + x.side)) return;
      var bt = document.createElement('button'); bt.type = 'button'; bt.className = 'mvm ' + x.side; bt.setAttribute('data-ids', x.ids.join(',')); bt.setAttribute('data-side', x.side);
      bt.setAttribute('aria-label', x.ids.map(function (id) { return markText(moveById(id), x.side); }).join('・') + '。押すと相手の店へ'); bt.appendChild(arrowOf());
      td.classList.add('mvc'); td.classList.add('mv-' + x.side); td.removeAttribute('title'); td.appendChild(bt);
    });
  }
  function fitPart(b, i, p) { p.__fit = true; fitNums(p); putMarks(b, i, p); }
  function markIds(bt) { return bt.getAttribute('data-ids').split(',').map(moveById).filter(Boolean); }
  /** 矢印の札: 相手の店・数・日と「相手の表へ」。重ねる・Tab で出る（押す前に行き先が分かる） */
  function showTip(bt, pin) {
    clearTimeout(mv.tipTimer); if (mv.tip === bt && !pin) return; mv.tip = bt; mv.pin = !!pin; mv.pos = scrollPos();
    var side = bt.getAttribute('data-side'), other = side === 'out' ? 'in' : 'out', unit = st.form === 'hq' ? '列' : '表'; var tip = $('mvTip');
    tip.innerHTML = markIds(bt).map(function (m) { return '<div class="r"><span class="mvk ' + side + '">' + SIDE[side] + '</span><span>' + esc(moveStore(m, other)) + (side === 'out' ? 'へ ' : 'から ') + '<b>' + int(m.qty) + '個</b>（' + md(m.date) + '）</span><button type="button" class="btn sm" data-mvgo="' + esc(m.id) + '" data-side="' + other + '">' + esc(storeName(side === 'out' ? m.to : m.from)) + 'の' + unit + 'へ →</button></div>'; }).join('');
    tip.hidden = false; var r = bt.getBoundingClientRect(), vw = document.documentElement.clientWidth; var up = r.bottom + 8 + tip.offsetHeight > window.innerHeight;
    tip.style.left = Math.max(8, Math.min(r.left + r.width / 2 - tip.offsetWidth / 2, vw - tip.offsetWidth - 8)) + 'px'; tip.style.top = (up ? r.top - 8 - tip.offsetHeight : r.bottom + 8) + 'px';
  }
  function scrollPos() { var w = $('xlWrap'); return [w.scrollLeft, w.scrollTop, window.scrollY].map(Math.round).join('|'); }
  function hideTip() { clearTimeout(mv.tipTimer); mv.tip = null; mv.pin = false; $('mvTip').hidden = true; }
  function hideTipSoon() { clearTimeout(mv.tipTimer); if (!mv.pin) mv.tipTimer = setTimeout(hideTip, 260); } // 札の釦まで動かす間は消さない
  /** 小さな札が、升 → 相手のシートの札 → 相手の升へ飛ぶ。裏のタブで動きが止まっても先へ進む */
  function fly(a, z, m, side) {
    return new Promise(function (done) {
      var e = document.createElement('div'); e.className = 'mvfly ' + side; e.appendChild(arrowOf()); e.appendChild(document.createTextNode(int(m.qty) + '個')); document.body.appendChild(e);
      var x0 = a.left + a.width / 2 - e.offsetWidth / 2, y0 = a.top + a.height / 2 - 15, x1 = z.left + z.width / 2 - e.offsetWidth / 2, y1 = z.top + z.height / 2 - 15; var over = false;
      var end = function () { if (over) return; over = true; e.remove(); done(); };
      if (e.animate) e.animate([{ transform: 'translate(' + x0 + 'px,' + y0 + 'px)', opacity: 1 }, { transform: 'translate(' + ((x0 + x1) / 2) + 'px,' + (Math.min(y0, y1) - 26) + 'px)', opacity: 1, offset: .5 }, { transform: 'translate(' + x1 + 'px,' + y1 + 'px)', opacity: .9 }], { duration: 420, easing: 'ease-in-out', fill: 'forwards' }).onfinish = end;
      setTimeout(end, 520);
    });
  }
  /** 移動の片方の店の升へ案内する（履歴に1つ積む＝「ひとつ前に戻る」で元の升へ） */
  async function goMove(m, side, from) {
    var o = m && sideOf(m, side), p = o && planById(o.plan); if (!p) return;
    var area = o.area, a = from && from.isConnected ? from.getBoundingClientRect() : null, anim = !!(a && from.classList.contains('mvm')) && !still(), turn = ++mv.go; hideTip();
    if (from && from.hasAttribute('data-mvgo') && mv.from0) { a = mv.from0; anim = !still(); }
    remember(); if (toTable(p, area)) renderAll();
    var b = getBook(p, area); if (b.state === 'busy') await b.promise;
    if (turn !== mv.go || b.state !== 'ok' || b.key !== bookKey(plan(), st.area)) return; // その間に別の所を選んだ
    var at = placeOf(b, m, side); if (!at) return;
    if (at.sheet !== st.sheet) {
      var tab = $('sheetTabs').querySelector('[data-sheet="' + at.sheet + '"]');
      if (anim && tab) { await fly(a, tab.getBoundingClientRect(), m, 'out'); if (turn !== mv.go) return; a = tab.getBoundingClientRect(); }
    }
    var td = openCell(b, at); if (!td) return;
    if (anim) { await fly(a, td.getBoundingClientRect(), m, 'in'); if (turn !== mv.go || !td.isConnected) return; }
    td.classList.remove('mvland'); void td.offsetWidth; td.classList.add('mvland'); setTimeout(function () { td.classList.remove('mvland'); }, 2600);
    var bt = td.querySelector('.mvm.' + side); if (bt) { bt.focus({ preventScroll: true }); showTip(bt); }
  }
  /** 升のあるシートを開いて、その升を見える所へ（無ければ null） */
  function openCell(b, at) {
    st.sheet = at.sheet; renderViewer(b);
    var td = cellAt(b, at.sheet, at.r, at.c); if (!td) return null; showCell(td);
    if (dom.panes[at.sheet].__parts) { var part = td.closest('.xlpart'); if (!part.__fit) fitPart(b, at.sheet, part); }
    return td;
  }
  /** 升を、止めてある列と見出しに隠れない所（枠の中ほど）へ。画面の外なら表ごと見える所へ */
  function showCell(td) {
    var w = $('xlWrap'), r = td.getBoundingClientRect(), b = w.getBoundingClientRect();
    w.scrollLeft += r.left - b.left - (w.clientWidth - r.width) / 2; w.scrollTop += r.top - b.top - (w.clientHeight - r.height) / 2;
    r = td.getBoundingClientRect(); if (r.top < 64 + 40 || r.bottom > window.innerHeight - 60) window.scrollTo(0, $('xlBar').getBoundingClientRect().top + window.scrollY - 64 - 8);
  }
  /** 箱を開いている間、下の表の商品（と店）を押すと、入力に入る */
  function pickFromTable(td) {
    var b = books.get(bookKey(plan(), st.area)); if (!b || b.state !== 'ok') return; var i = st.sheet, model = b.models[i], part = td.closest('.xlpart'), tr = td.parentNode; if (!model || tr.parentNode.nodeName !== 'TBODY') return;
    var row = model.rows[tr.sectionRowIndex + (part ? part.__a : 0)], cell = row && row.cells[td.cellIndex]; var h = cell ? b.res.at.hit(i, row.r, cell.c) : null; if (!h) return;
    var it = moveItems(plan()).find(function (x) { return x.jan === h.jan; }); if (!it) return;
    mv.item = it.jan; if (h.code && S.planOf(it, h.code) > 0) mv.from = h.code; renderMove(); moveSay('表から選びました: ' + esc(it.name) + (mv.from ? '・持ち出す店 ' + esc(storeName(mv.from)) : ''));
  }
  function wireMove() {
    $('mvOpen').onclick = function () { openMove(); }; $('mvClose').onclick = function () { openMove(false); $('mvOpen').focus(); };
    $('mvBad').onclick = function () { mv.all = true; openMove(true); };
    $('mvNav').onclick = function (e) { e.preventDefault(); if (!$('mvOpen').disabled) openMove(true); jumpTo('mvOpen'); closeSide(); };
    $('mvItem').onchange = function () { mv.item = $('mvItem').value; closeAsk(); renderStores(); };
    $('mvFrom').onchange = function () { mv.from = $('mvFrom').value; closeAsk(); renderStores(); }; $('mvTo').onchange = function () { mv.to = $('mvTo').value; closeAsk(); renderStores(); };
    $('mvDate').onchange = function () { closeAsk(); renderStores(); }; $('mvQty').oninput = function () { closeAsk(); preview(); };
    $('mvAsk').oninput = function (e) { var i = e.target.getAttribute('data-askq'); if (mv.ask && i !== null) { mv.ask.rows[Number(i)].now = e.target.value; askLabel(); } };
    $('mvQty').onkeydown = function (e) { if (e.key === 'Enter' && !e.isComposing) addMove(); };
    $('mvAdd').onclick = addMove; $('mvAll').onclick = function () { mv.all = !mv.all; renderMoveList(); };
    $('mvBox').addEventListener('click', function (e) {
      var s = e.target.closest('[data-mvsee]'), d = e.target.closest('[data-mvdel]'), k = e.target.closest('[data-ask]'), o = e.target.closest('[data-mvask]'), f = e.target.closest('[data-mvfix]'), z = e.target.closest('[data-mvre]'), u = e.target.closest('#mvUndo');
      if (k) { clickAsk(k); return; }
      if (o) { var t = moveById(o.getAttribute('data-mvask')); openAsk('old', st.turned.get(t.id), { id: t.id, qty: t.qty }); return; }
      if (z) { var y = moveById(z.getAttribute('data-mvre')); closeAsk(); sendFix([{ id: y.id, was: 0, qty: y.qty }], '元に戻しました', z); return; }
      if (f) { openAsk('fix', [{ move: moveById(f.getAttribute('data-mvfix')), take: 0 }], {}); return; }
      if (s) { var m = moveById(s.getAttribute('data-mvsee')), i = m && sideOf(m, 'in'); goMove(m, m && crosses(m) && i.plan === st.planId && i.area === st.area ? 'in' : 'out', s); } else if (d) cancelMove(d.getAttribute('data-mvdel'), d); else if (u) { closeAsk(); sendFix(mv.undo, '元に戻しました', u); }
    });
    wireAlerts();
    var w = $('xlWrap'), tip = $('mvTip');
    w.addEventListener('click', function (e) {
      var bt = e.target.closest('.mvm');
      if (bt) { var l = markIds(bt); if (l.length === 1) goMove(l[0], bt.getAttribute('data-side') === 'out' ? 'in' : 'out', bt); else { mv.from0 = bt.getBoundingClientRect(); showTip(bt, true); } return; }
      var td = e.target.closest('table.xl td'); if (td && mv.open && !e.target.closest('.alb')) pickFromTable(td);
    });
    w.addEventListener('pointerover', function (e) { var bt = e.pointerType !== 'touch' && e.target.closest('.mvm'); if (bt) { mv.from0 = bt.getBoundingClientRect(); showTip(bt); } });
    w.addEventListener('pointerout', function (e) { if (e.target.closest('.mvm')) hideTipSoon(); });
    w.addEventListener('focusin', function (e) { var bt = e.target.closest('.mvm'); if (bt) { mv.from0 = bt.getBoundingClientRect(); showTip(bt); } });
    var gone = function () { if (mv.tip && mv.pos !== scrollPos()) hideTip(); }; // 案内で送った分の遅れて届く合図では消さない（札を出したあとに動いたときだけ）
     w.addEventListener('scroll', gone, { passive: true }); window.addEventListener('scroll', gone, { passive: true });
    tip.addEventListener('pointerenter', function () { clearTimeout(mv.tipTimer); }); tip.addEventListener('pointerleave', hideTipSoon);
    tip.addEventListener('click', function (e) { var g = e.target.closest('[data-mvgo]'); if (g) goMove(moveById(g.getAttribute('data-mvgo')), g.getAttribute('data-side'), g); });
    document.addEventListener('click', function (e) { if (mv.tip && !e.target.closest('.mvm, #mvTip')) hideTip(); }, true); // 先に消す（同じ押しで出した札は消さない）
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && mv.tip) hideTip(); });
  }

  // ---------- 商品を探す（PO 2026-12-23・ヘッダの欄。どのエリア・部門を見ていても、計画の本の全部の商品から探す） ----------
  //   字の直し方＝_共通/探す欄 の写し（search-norm.js・search-words.js）。まだ読めていない間は、全角半角・かなカナだけをそろえて探す
  //   当たり＝欄のすぐ下の一覧（商品 → エリアごとの 売れた数／計画・いつまで・まだ入っていない日）→ 押すと、その表の商品の行へ
  var FIND_ALIAS = [['切餅', '切り餅', '切もち', '切りもち'], ['もち米', 'もち精米', 'もちごめ']]; // 年末商品だけの別の書き方
  var FIND_MAX = 30;
  var find = { book: null, rows: [], keys: new Map(), sn: false, timer: 0, q: '', stats: new Map(), ver: -1, turn: 0, prep: 0 };
  function finder() {
    var SN = window.SearchNorm; if (!SN || typeof SN.key !== 'function' || !SN.count().yomi) return null;
    if (!find.sn) { SN.load({ alias: FIND_ALIAS }); find.sn = true; find.keys.clear(); }
    return SN;
  }
  function plainKey(s) { return String(s || '').normalize('NFKC').toLowerCase().replace(/[ァ-ヶ]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0x60); }); }
  /** 探される字: 名前・メーカー・JAN・旧JAN */
  function hayOf(it) { return [it.name, it.maker, it.jan].concat(it.olds || []).filter(Boolean).join(' '); }
  function keyFor(t) { var k = find.keys.get(t); if (k === undefined) { var SN = finder(); k = SN ? SN.key(t) : plainKey(t); find.keys.set(t, k); } return k; }
  function findRows() {
    if (find.book === st.book) return find.rows;
    find.book = st.book; find.rows = [];
    st.book.plans.forEach(function (p) { p.items.forEach(function (it) { var as = bookAreas().filter(function (a) { return itemsOf(p, a).indexOf(it) >= 0; }); if (as.length) find.rows.push({ p: p, it: it, areas: as, t: hayOf(it) }); }); });
    return find.rows;
  }
  /** 探すための字を、手の空いた間に少しずつ作っておく（はじめて打ったときに待たせない） */
  function prepFind() {
    if (!st.book) return; var i = 0, later = window.requestIdleCallback || function (f) { return setTimeout(function () { f({ timeRemaining: function () { return 8; } }); }, 60); };
    var turn = ++find.turn, tries = 0;
    later(function step(dl) {
      if (turn !== find.turn || !st.book) return;
      if (!finder()) { if (++tries < 40) setTimeout(function () { later(step); }, 250); return; } // 部品がまだ読めていない
      var rows = findRows(); do { for (var n = 0; n < 5 && i < rows.length; n++) keyFor(rows[i++].t); } while (i < rows.length && dl.timeRemaining() > 4);
      if (i < rows.length) later(step);
    });
  }
  /** その商品のエリアの数（表と同じ数え方＝buildView を1品だけで） */
  function statOf(x, a) {
    if (find.ver !== st.ver) { find.ver = st.ver; find.stats.clear(); }
    var k = x.p.id + '|' + x.it.jan + '|' + a, s = find.stats.get(k); if (s) return s;
    var v = S.buildView(st.book, Object.assign({}, x.p, { items: [x.it] }), st.ledger, { area: a }), t = v.total;
    s = { plan: t.plan, q: sum(t.q), asOf: v.asOf, miss: new Set(v.missDays.concat(v.lacks.length ? v.lacks[0].days : [])).size };
    find.stats.set(k, s); return s;
  }
  function areaBtn(x, a) {
    var s = statOf(x, a);
    return '<button type="button" class="fa" data-fp="' + esc(x.p.id) + '" data-fj="' + esc(x.it.jan) + '" data-fa="' + esc(a) + '"><span class="l1"><b>' + esc(a) + '</b>' + (s.miss ? '<em>未 ' + s.miss + '日</em>' : '') + '<span class="rt">' + (s.asOf && s.plan ? pct(s.q / s.plan) : '—') + '</span></span>' +
      '<span class="l2">' + (s.asOf ? '売れた ' + int(s.q) + ' ／ 計画 ' + int(s.plan) + '・' + md(s.asOf) + 'まで' : '計画 ' + int(s.plan) + '・実績はまだ') + '</span></button>';
  }
  function runFind(raw) {
    raw = String(raw || '').trim(); find.q = raw;
    if (!raw || !st.book) { closeFind(); return; }
    var SN = finder(), Q = SN ? SN.terms(raw) : plainKey(raw).split(/\s+/).filter(Boolean);
    var got = Q.length ? findRows().filter(function (x) { var k = keyFor(x.t); return SN ? SN.hit(k, Q) : Q.every(function (w) { return k.indexOf(w) >= 0; }); }) : [];
    var here = function (x) { return x.areas.indexOf(st.area) >= 0 ? 0 : 1; };
    got = got.map(function (x, i) { return [here(x), i, x]; }).sort(function (a, b) { return a[0] - b[0] || a[1] - b[1]; }).map(function (x) { return x[2]; }); // いま見ているエリアの商品を先に
    var more = got.length - FIND_MAX;
    $('findCnt').textContent = got.length ? got.length + '件' + (more > 0 ? '（はじめの ' + FIND_MAX + '件。字を足すと絞れます）' : '') + '・エリアを押すと、その表の商品の行へ' : '「' + raw + '」の商品は、計画の本にありません';
    $('findList').innerHTML = got.slice(0, FIND_MAX).map(function (x) {
      return '<li><div class="fn"><b>' + esc(x.it.name) + '</b><span>' + esc(x.it.jan) + (x.it.olds && x.it.olds.length ? '（旧 ' + esc(x.it.olds.join('・')) + '）' : '') + (x.it.maker ? '・' + esc(x.it.maker) : '') + '</span><span>' + esc(x.p.dept + ' ' + x.p.name) + '</span></div><div class="fas">' + x.areas.map(function (a) { return areaBtn(x, a); }).join('') + '</div></li>';
    }).join('');
    var pop = $('findPop'), r = $('findQ').getBoundingClientRect(); pop.hidden = false; $('findList').scrollTop = 0; $('findQ').setAttribute('aria-expanded', 'true');
    pop.style.left = Math.max(8, Math.min(r.left, document.documentElement.clientWidth - pop.offsetWidth - 8)) + 'px';
  }
  function closeFind() { clearTimeout(find.timer); if ($('findPop').hidden) return; $('findPop').hidden = true; $('findQ').setAttribute('aria-expanded', 'false'); }
  /** 当たりのエリアを押した → その表の商品の行へ（履歴に1つ積む＝「ひとつ前に戻る」で元の所へ） */
  async function goItem(planId, jan, area) {
    var p = planById(planId); if (!p) return;
    var turn = ++mv.go; hideTip(); closeFind(); closeSide(); if ($('mvBox').hidden === false) mv.item = jan; // 店舗間移動の箱が開いていれば、その商品も選ぶ
    remember(); if (!toTable(p, area) && !$('mvBox').hidden) renderMove();
    st.sheet = 0; renderAll();
    var b = getBook(plan(), area); if (b.state === 'busy') { jumpTo('xlBar'); await b.promise; }
    if (turn !== mv.go || b.key !== bookKey(plan(), st.area)) return; // その間に別の所を選んだ
    var at = b.state === 'ok' ? b.res.at.row(jan) : null; if (!at) { jumpTo('concl'); return; }
    var td = openCell(b, at); if (!td) { jumpTo('xlWrap'); return; }
    var tr = td.parentNode; document.querySelectorAll('#xlWrap tr.fdrow').forEach(function (x) { x.classList.remove('fdrow'); });
    void tr.offsetWidth; tr.classList.add('fdrow'); setTimeout(function () { tr.classList.remove('fdrow'); }, 6200);
    $('xlWrap').focus({ preventScroll: true });
  }
  function wireFind() {
    var q = $('findQ'), pop = $('findPop');
    // 日本語を打っている途中（変換の前）も探す。終わりに残るローマ字1〜2字（おみk）は外して探す
    q.addEventListener('input', function (e) { var v = q.value; if (e.isComposing) v = v.replace(/([^\x00-\x7f])[a-zａ-ｚ]{1,2}$/i, '$1'); clearTimeout(find.timer); find.timer = setTimeout(function () { runFind(v); }, 120); });
    q.addEventListener('focus', function () { if (q.value.trim() && pop.hidden) runFind(q.value); });
    var btns = function () { return Array.from(pop.querySelectorAll('.fa')); };
    q.addEventListener('keydown', function (e) {
      if (e.isComposing || e.keyCode === 229) return; // 変換を決める Enter
      if (e.key === 'Enter') { e.preventDefault(); if (find.q !== q.value.trim() || pop.hidden) runFind(q.value); var l = btns(), same = l.filter(function (b) { return b.getAttribute('data-fa') === st.area; }); if (l.length) (same[0] || l[0]).focus(); }
      else if (e.key === 'ArrowDown') { var b = btns()[0]; if (b) { e.preventDefault(); b.focus(); } }
      else if (e.key === 'Escape') { if (!pop.hidden) { e.preventDefault(); closeFind(); } }
    });
    pop.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') { closeFind(); q.focus(); return; }
      var d = e.key === 'ArrowDown' || e.key === 'ArrowRight' ? 1 : e.key === 'ArrowUp' || e.key === 'ArrowLeft' ? -1 : 0; if (!d) return;
      var l = btns(), i = l.indexOf(document.activeElement); if (i < 0) return; e.preventDefault(); if (i + d < 0) q.focus(); else if (l[i + d]) l[i + d].focus();
    });
    pop.addEventListener('click', function (e) { var b = e.target.closest('.fa'); if (b) goItem(b.getAttribute('data-fp'), b.getAttribute('data-fj'), b.getAttribute('data-fa')); });
    document.addEventListener('click', function (e) { if (!pop.hidden && !e.target.closest('#findPop, #findBox')) closeFind(); });
    window.addEventListener('resize', closeFind);
  }

  function wire() {
    wireMove(); wireFind();
    var drop = $('drop'); var file = $('file');
    $('pick').onclick = function (e) { e.stopPropagation(); file.click(); };
    drop.onclick = function () { file.click(); };
    drop.onkeydown = function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); file.click(); } };
    file.onchange = function () { addFiles(file.files).then(function () { file.value = ''; }); };
    ['dragenter', 'dragover'].forEach(function (t) { drop.addEventListener(t, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (t) { drop.addEventListener(t, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
    drop.addEventListener('drop', function (e) { addFiles(e.dataTransfer.files); });
    window.addEventListener('dragover', function (e) { e.preventDefault(); });
    window.addEventListener('drop', function (e) { e.preventDefault(); });
    $('tFiles').addEventListener('click', function (e) { var b = e.target.closest('[data-rm]'); if (b) removeRec(b.getAttribute('data-rm')); });
    $('allFiles').addEventListener('toggle', function () { renderFiles(); if (goNext && $('allFiles').open) goFile(goNext[0], goNext[1]); });
    $('covDet').addEventListener('toggle', function () { if ($('covDet').open) covEnd(); });
    $('cov').addEventListener('click', function (e) { var b = e.target.closest('[data-go]'); if (b) goFile(b.getAttribute('data-go'), b.getAttribute('data-a')); });
    // エリアの数字: 押すと一覧・もう一度押す／閉じる／Esc／外を押すと閉じる
    document.addEventListener('click', function (e) {
      var b = e.target.closest('#tFiles [data-in]');
      if (b) { if (b === inBtn) closeIn(true); else openIn(b); } else if (inBtn && !e.target.closest('#inPop')) closeIn();
    });
    $('inClose').onclick = function () { closeIn(true); };
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && inBtn) closeIn(true); });
    window.addEventListener('resize', function () { closeIn(); });
    var bd = $('bookDrop'), bf = $('bookFile');
    $('bookPick').onclick = function (e) { e.stopPropagation(); bf.click(); };
    bd.onclick = function () { bf.click(); };
    bd.onkeydown = function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); bf.click(); } };
    bf.onchange = function () { addBookFiles(bf.files).then(function () { bf.value = ''; }); };
    ['dragenter', 'dragover'].forEach(function (t) { bd.addEventListener(t, function (e) { e.preventDefault(); e.stopPropagation(); bd.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (t) { bd.addEventListener(t, function (e) { e.preventDefault(); bd.classList.remove('over'); }); });
    bd.addEventListener('drop', function (e) { e.stopPropagation(); addBookFiles(e.dataTransfer.files); });
    $('logDet').addEventListener('toggle', function () { if ($('logDet').open) loadLog(); });
    $('deptTabs').onclick = function (e) { var b = e.target.closest('[data-dept]'); if (!b) return; var d = b.getAttribute('data-dept'); var p = firstPlan(st.area, d); if (p) selectPlan(p.id); };
    $('planTabs').onclick = function (e) { var b = e.target.closest('[data-plan]'); if (b) selectPlan(b.getAttribute('data-plan')); };
    $('areaTabs').onclick = function (e) { var b = e.target.closest('[data-area]'); if (b) selectArea(b.getAttribute('data-area')); };
    $('formTabs').onclick = function (e) { var b = e.target.closest('[data-form]'); if (!b) return; var v = b.getAttribute('data-form') === 'hq' ? 'hq' : 'store'; if (v === st.form) return; change(function () { st.form = v; saveForm(v); st.sheet = 0; }); };
    $('start').onchange = function () { var v = $('start').value; change(function () { st.start = v; }); };
    $('sheetTabs').addEventListener('click', function (e) {
      var b = e.target.closest('[data-sheet]'); if (!b) return;
      st.sheet = Number(b.getAttribute('data-sheet'));
      var bk = books.get(bookKey(plan(), st.area)); if (bk && bk.state === 'ok') renderViewer(bk);
      var again = $('sheetTabs').querySelector('[data-sheet="' + st.sheet + '"]'); if (again) again.focus();
    });
    $('outDept').onclick = outDept;
    $('outAll').onclick = outAll;
    $('outPick').onclick = function () { openPick(); };
    $('pickClose').onclick = function () { openPick(false); $('outPick').focus(); };
    $('outPicked').onclick = outPicked;
    $('tPick').addEventListener('change', function (e) {
      var c = e.target; var k = c.getAttribute('data-pk'), d = c.getAttribute('data-pdept');
      if (k) { if (c.checked) st.pick.add(k); else st.pick.delete(k); }
      if (d) outBooks(function (p) { return p.dept === d; }).forEach(function (x) { var kk = x.p.id + '|' + x.area; if (c.checked) st.pick.add(kk); else st.pick.delete(kk); });
      renderPick();
    });
    $('planTree').addEventListener('click', function (e) {
      var a = e.target.closest('[data-plan]'); if (!a) return; e.preventDefault();
      selectPlan(a.getAttribute('data-plan')); jumpTo('view'); closeSide();
    });
    document.querySelectorAll('#tree > li > a').forEach(function (a) { a.addEventListener('click', function (e) { e.preventDefault(); jumpTo(a.getAttribute('data-sec')); closeSide(); }); });
    $('back').onclick = goBack;
    $('totop').onclick = function () { window.scrollTo(0, 0); };
    $('menu').onclick = function () { var s = $('side'); var o = !s.classList.contains('open'); s.classList.toggle('open', o); $('menu').setAttribute('aria-expanded', o); };
    window.addEventListener('scroll', spySide, { passive: true });
  }

  function closeSide() { $('side').classList.remove('open'); $('menu').setAttribute('aria-expanded', 'false'); }
  /** 画面のその場所へ（たたんである所は開く・左の目次は狭い画面なら引き出す・隠れている部品は、それを持つ段へ）。光らせるのは利用ガイドから飛んだときだけ（左の目次で選んだ所は光らせない・PO 12/15） */
  function jumpTo(id, light) {
    var el = $(id); if (!el) return;
    for (var dt = el.closest('details'); dt; dt = dt.parentElement.closest('details')) dt.open = true; // たたんだ箱の中の物も
    if (el.closest('#side')) {
      var s = $('side'); if (getComputedStyle($('menu')).display !== 'none' && !s.classList.contains('open')) { s.classList.add('open'); $('menu').setAttribute('aria-expanded', 'true'); }
      el.scrollIntoView({ block: 'nearest' });
    } else {
      if (el.closest('[hidden]') || !el.getClientRects().length) el = el.closest('section.screen') || el;
      window.scrollTo(0, el.getBoundingClientRect().top + window.scrollY - 64 - 8);
    }
    if (light) lightUp(el); else unlit();
  }
  /** 着いた所を光らせる: 薄い黄色の枠が 10 秒ゆっくり点滅（PO 12/15）。続けて飛んだら前の所は消して、新しい所を初めから */
  var lit = { el: null, timer: null };
  function unlit() { var e = lit.el; if (!e) return; lit.el = null; clearTimeout(lit.timer); e.classList.remove('lit'); }
  function lightUp(el) {
    unlit();
    // 枠の外の光りは、横に送る枠（overflow）に切られて見えない（入っている日の表＝枠いっぱいの表・PO 12/15）→ 切る枠のほうを光らせる
    var r = el.getBoundingClientRect();
    for (var p = el.parentElement; p && p !== document.body && !(p.matches && p.matches('section.screen')); p = p.parentElement) {
      var cs = getComputedStyle(p); if (cs.overflowX === 'visible' && cs.overflowY === 'visible') continue;
      var pr = p.getBoundingClientRect();
      if (pr.left > r.left - 6 || pr.right < r.right + 6 || pr.top > r.top - 6 || pr.bottom < r.bottom + 6) { el = p; r = pr; }
    }
    el.classList.remove('lit'); void el.offsetWidth; el.classList.add('lit'); lit.el = el;
    lit.timer = setTimeout(unlit, 10200);
  }
  function spySide() {
    var cur = window.scrollY + 120 >= $('view').offsetTop ? 'view' : 'intake';
    document.querySelectorAll('#tree > li > a').forEach(function (a) { a.setAttribute('aria-current', String(a.getAttribute('data-sec') === cur)); });
  }

  // ---------- 利用ガイド（本文は窓口から＝ログインした人だけ・決まったタグだけ残す・サイド目次と本文が連動・画面のその場所へ直接飛ぶ） ----------
  // 行き先（tools/make_guide.py の GO と同じ・tests/test_guide.js が見比べる）。管理者だけの行き先は、管理者の節にしか無い（窓口が PO 以外に送らない）
  var GUIDE_GO = ['drop', 'cov', 'allFiles', 'planTree', 'viewBar', 'start', 'concl', 'outTop', 'outPick', 'outAll', 'xlBar', 'xlWrap', 'mvOpen', 'admin', 'bookDrop', 'logDet'];
  var GUIDE_ALLOW = { SECTION: ['id', 'data-role'], H3: [], P: ['class'], UL: ['class'], OL: [], LI: [], DL: ['class'], DT: [], DD: [], STRONG: [], B: [], BR: [], FIGURE: ['class'], BUTTON: ['type', 'data-go'], SPAN: ['class'],
    svg: ['viewBox', 'role', 'aria-label'], rect: ['x', 'y', 'width', 'height', 'rx', 'class'], text: ['x', 'y', 'class'], path: ['d', 'class'], circle: ['cx', 'cy', 'r', 'class'] };
  var SVGNS = 'http://www.w3.org/2000/svg';
  function sanitizeGuide(html) {
    var doc = new DOMParser().parseFromString('<div>' + String(html || '') + '</div>', 'text/html');
    function clean(node, out) {
      Array.prototype.forEach.call(node.childNodes, function (n) {
        if (n.nodeType === 3) { out.appendChild(document.createTextNode(n.nodeValue)); return; }
        if (n.nodeType !== 1) return;
        var isSvg = n.namespaceURI === SVGNS; var name = isSvg ? n.localName : n.tagName; var allow = GUIDE_ALLOW[name];
        if (!allow) { clean(n, out); return; } // 知らないタグは中の字だけ残す
        var e = isSvg ? document.createElementNS(SVGNS, name) : document.createElement(name);
        allow.forEach(function (a) {
          if (!n.hasAttribute(a)) return; var v = n.getAttribute(a);
          if (a === 'data-go' && GUIDE_GO.indexOf(v) < 0) return;
          if (a === 'type' && v !== 'button') return;
          if ((a === 'id' || a === 'class') && !/^[\w\- ]{1,60}$/.test(v)) return;
          e.setAttribute(a, v);
        });
        clean(n, e); out.appendChild(e);
      });
    }
    var frag = document.createDocumentFragment();
    clean(doc.body.firstChild, frag);
    return frag;
  }
  var guide = { loadedFor: '', busy: false, lastFocus: null, from: '' };
  function guideBody() { return $('guideBody'); }
  function guideSecs() { return Array.prototype.slice.call(guideBody().querySelectorAll('section')); }
  function guideSpy(force) {
    var body = guideBody(); var top = body.getBoundingClientRect().top + 30; var secs = guideSecs(); var cur = typeof force === 'string' ? force : '';
    if (!cur) secs.forEach(function (s) { if (s.getBoundingClientRect().top <= top) cur = s.id; });
    if (!cur && secs[0]) cur = secs[0].id;
    if (typeof force !== 'string' && secs.length && body.scrollTop + body.clientHeight >= body.scrollHeight - 2) { // いちばん下では、見えている最後の節
      var bottom = body.getBoundingClientRect().bottom; secs.forEach(function (s) { if (s.getBoundingClientRect().top < bottom - 40) cur = s.id; });
    }
    $('guideNav').querySelectorAll('a').forEach(function (a) { a.setAttribute('aria-current', String(a.getAttribute('data-g') === cur)); });
    return cur;
  }
  function guideScroll(id) {
    var s = $(id); if (!s) return; var body = guideBody();
    body.scrollTop = body.scrollTop + s.getBoundingClientRect().top - body.getBoundingClientRect().top - 8; guideSpy(id);
  }
  /** 利用ガイドのいちばん下: 待つ間のハチの絵を選ぶ所（画面の側で足す＝窓口は変えない） */
  function addBeePick(body) {
    if (!MB) return;
    var s = document.createElement('section'); s.id = 'g-bee'; var h = document.createElement('h3'); h.textContent = '待つ間のハチの絵'; var p = document.createElement('p'); p.textContent = '読み込みが長いときに出るハチの絵を選べます。選びは、この PC が覚えます。'; var d = document.createElement('div'); d.id = 'beePick';
    s.appendChild(h); s.appendChild(p); s.appendChild(d); body.insertBefore(s, body.querySelector('.g-ai')); MB.picker(d, { label: 'ハチの絵' });
  }
  async function loadGuide() {
    var body = guideBody(); var who = st.principal ? st.principal.email + '|' + st.principal.role : '';
    if (!who) { body.innerHTML = '<p class="gwait">ログインすると、利用ガイドが開きます。</p>'; $('guideNav').innerHTML = ''; return false; }
    if (guide.loadedFor === who || guide.busy) return true;
    guide.busy = true; body.innerHTML = ''; $('guideNav').innerHTML = ''; var gw = MB ? MB.wait(body, { text: '利用ガイドを読んでいます…' }) : plainWait(body, 'gwait', '利用ガイドを読んでいます…');
    try {
      var d = await callGAS('getGuide', {});
      gw.end(); body.innerHTML = ''; body.appendChild(sanitizeGuide(d.html)); addBeePick(body);
      if (d.title) $('g-title').textContent = d.title;
      $('guideNav').innerHTML = guideSecs().map(function (s) { var h = s.querySelector('h3'); return h ? '<a href="#' + esc(s.id) + '" data-g="' + esc(s.id) + '">' + esc(h.textContent) + '</a>' : ''; }).join('');
      guide.loadedFor = who; guideSpy(); return true;
    } catch (e) {
      gw.end(); body.innerHTML = '';
      if (MB && retryable(e)) MB.error(body, { title: '利用ガイドを開けませんでした', text: e.message, retryLabel: 'もう一度', onRetry: function () { loadGuide(); } });
      else body.innerHTML = '<p class="gwait">利用ガイドを開けませんでした: ' + esc(e.message || e) + '</p><p><button type="button" class="btn sm" id="guideRetry">もう一度</button></p>';
      return false;
    } finally { guide.busy = false; }
  }
  async function openGuide(secId) {
    guide.lastFocus = document.activeElement; $('guide').hidden = false; $('guideBack').hidden = true; $('guideClose').focus();
    var ok = await loadGuide();
    if (ok && secId) guideScroll(secId); else guideSpy();
  }
  function closeGuide() { $('guide').hidden = true; if (guide.lastFocus && guide.lastFocus.focus) guide.lastFocus.focus(); }
  /** ガイドから画面のその場所へ。戻り＝上の帯の「利用ガイドに戻る」と「ひとつ前に戻る」（どちらもガイドの元の節へ） */
  function guideGo(target) {
    guide.from = guideSpy();
    st.hist.push(Object.assign(snapshot(), { guide: guide.from })); if (st.hist.length > 50) st.hist.shift(); $('back').disabled = false;
    closeGuide(); jumpTo(target, true); $('guideBack').hidden = false;
  }
  function wireGuide() {
    var g = $('guide');
    $('guideBtn').onclick = function () { openGuide(); };
    $('guideBack').onclick = function () { openGuide(guide.from); };
    $('guideClose').onclick = closeGuide;
    $('guideNav').addEventListener('click', function (e) { var a = e.target.closest('[data-g]'); if (!a) return; e.preventDefault(); guideScroll(a.getAttribute('data-g')); });
    guideBody().addEventListener('scroll', function () { guideSpy(); }, { passive: true });
    g.addEventListener('click', function (e) {
      if (e.target === g) { closeGuide(); return; }
      var b = e.target.closest('[data-go]'); if (b) { guideGo(b.getAttribute('data-go')); return; }
      if (e.target.closest('#guideRetry')) loadGuide().then(function () { guideSpy(); });
    });
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && !g.hidden) closeGuide(); });
  }


  $('logout').onclick = logout;
  $('appVer').textContent = '版 ' + APP_BUILD; // 公開した版を画面で確かめる所（コピー台の合格の条件）
  wireGuide(); // ログインの前でも開ける（本文はログインした人にだけ窓口が返す）
  resume();
})();

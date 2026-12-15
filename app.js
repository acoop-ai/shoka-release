// 年末商品の消化率表の画面（0.3.0）: 会社の4ドメインでログイン → 窓口（GAS）から計画の本・ひな形・入れた実績を1回でもらう。
//   1 実績を入れる＝ブラウザで読んで、計画の商品だけを窓口へ（同じ中身は何回入れても1回分）。
//   2 確かめて保存する＝保存する Excel（見本の形・式のまま）をそのまま描く（役員資料・部門損益と同じ Excel の表示の部品）。
//   3 管理（PO だけ）＝計画の本・ひな形の入れ替えと記録。入れた実績を外すのも PO だけ（窓口が毎回確かめる。画面で隠すのは見た目だけ）。
//   信頼境界: 入れたファイル・窓口の返事は、どれも確かめる前の値。画面に出す字は esc() か textContent を通す。
(function () {
  'use strict';
  var C = window.APP_CONFIG || {};
  var S = window.Shoka, F = window.ShokaFormSample, BK = window.BumonBook, V = window.BumonView, X = window.YakuinXlsx;
  var APP_BUILD = 'shoka-web-0.3.2'; // 画面の版（公開のたびに上げる・index.html の ?v= とそろえる）
  var SESSION_KEY = 'shoka-session-v1';
  var PUT_MAX = 40, PUT_MAX_CHARS = 3000000; // 1回で窓口に送る本数・字数（窓口の REC_MAX_PUT・REQUEST_MAX_CHARS の内側）
  var AREAS = ['首都圏', '北関東'];
  var WD = ['日', '月', '火', '水', '木', '金', '土'];
  var $ = function (id) { return document.getElementById(id); };
  var st = { session: '', principal: null, book: null, idx: null, tpl: {}, ledger: new S.Ledger([]), ver: 0, planJans: new Set(), dept: null, planId: null, area: '', start: '', sheet: 0, hist: [], wired: false };

  // ---------- 小さな道具 ----------
  function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function int(n) { var s = String(Math.round(n)); var neg = s.charAt(0) === '-'; if (neg) s = s.slice(1); var o = ''; while (s.length > 3) { o = ',' + s.slice(-3) + o; s = s.slice(0, -3); } return (neg ? '−' : '') + s + o; }
  function pct(x) { return x == null || !isFinite(x) ? '—' : (x * 100).toFixed(1) + '%'; }
  function pt(x) { if (x == null || !isFinite(x)) return '—'; var v = (x * 100).toFixed(1); return (x > 0 ? '+' : x < 0 ? '−' : '±') + v.replace('-', '') + 'pt'; }
  function md(d) { return Number(d.slice(5, 7)) + '/' + Number(d.slice(8, 10)); }
  function wd(d) { return new Date(d + 'T00:00:00Z').getUTCDay(); }
  function cum(a, i) { return i < 0 ? 0 : S.cum(a, i); }
  function isoOf(t) { return t.getFullYear() + '-' + String(t.getMonth() + 1).padStart(2, '0') + '-' + String(t.getDate()).padStart(2, '0'); }
  function todayIso() { return isoOf(new Date()); }
  function plan() { return st.book ? st.book.plans.find(function (p) { return p.id === st.planId; }) : null; }
  function isPO() { return !!(st.principal && st.principal.role === 'PO'); }
  function rid() { var a = new Uint8Array(12); crypto.getRandomValues(a); return Array.prototype.map.call(a, function (b) { return (b < 16 ? '0' : '') + b.toString(16); }).join(''); }
  function b64ToBytes(s) { var bin = atob(s); var u = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
  function bytesToB64(u) { var s = ''; for (var i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); }
  function busy(on, msg) { $('busy').hidden = !on; $('busyMsg').textContent = msg || ''; }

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
    try {
      var d = await callGAS('startSession', { accessToken: accessToken, withWorkspace: true });
      st.session = d.session;
      saveSession({ token: d.session, exp: d.expiresAt, principal: d.principal });
      afterLogin(d.principal, d.workspace);
    } catch (e) { $('loginErr').textContent = e.message; }
    finally { busy(false); }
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
  function afterLogin(principal, ws) {
    st.principal = principal;
    $('loginBox').hidden = true;
    $('who').textContent = principal.email + '（' + principal.roleLabel + '）';
    $('logout').hidden = false;
    document.querySelectorAll('.po-only').forEach(function (n) { n.hidden = !isPO(); });
    setWorkspace(ws);
  }
  async function resume() {
    var s = loadSession();
    if (!s) return showLogin();
    st.session = s.token;
    busy(true, '読み込み中…');
    try { var ws = await callGAS('getWorkspace', {}); afterLogin(s.principal, ws); }
    catch (e) { if (e.code !== 'SESSION') showLogin(e.message); }
    finally { busy(false); }
  }
  async function logout() { try { await callGAS('endSession', {}); } catch (_) { /* 札を捨てるだけでよい */ } forgetSession(); location.reload(); }

  // ---------- 窓口からもらった物を置く ----------
  function setWorkspace(ws) {
    ws = ws || {};
    st.tpl = {};
    (ws.templates || []).forEach(function (t) { if (AREAS.indexOf(t.area) >= 0 && typeof t.b64 === 'string') st.tpl[t.area] = { b64: t.b64, info: t.info || {} }; });
    tplCache = {}; books.clear();
    st.ledger = new S.Ledger(Array.isArray(ws.recs) ? ws.recs : []); st.ver++;
    var b = ws.plan;
    st.book = b && Array.isArray(b.plans) && Array.isArray(b.stores) ? b : null;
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
    st.planJans = new Set();
    st.book.plans.forEach(function (p) { p.items.forEach(function (it) { st.planJans.add(it.jan); }); });
    $('build').textContent = '計画の本: ' + String(st.book.made || '').replace('T', ' ') + ' 作成・' + st.book.plans.length + ' 商品群';
    if (!plan()) {
      st.dept = st.book.depts[0];
      var first = st.book.plans.find(function (p) { return p.dept === st.dept; });
      st.planId = first ? first.id : null;
    }
    renderIntake();
    renderAll();
  }

  // ---------- 取り込み（ブラウザで読む → 計画の商品だけを窓口へ） ----------
  var adding = false;
  async function addFiles(list) {
    var files = Array.from(list || []);
    if (!files.length || !st.book) return;
    if (adding) { $('intakeMsg').textContent = 'いま入れている途中です。終わってから、もう一度入れてください。'; return; }
    adding = true;
    $('intakeMsg').textContent = '読んでいます…（' + files.length + '本）';
    var rows = []; var send = [];
    try {
      for (var i = 0; i < files.length; i++) {
        var f = files[i]; var row = { name: f.name, state: '使わない', note: '' };
        rows.push(row);
        try {
          if (!/\.xlsx$/i.test(f.name)) throw Object.assign(new Error(), { userMessage: 'xlsx ではありません。' });
          var rec = await S.readActual(new Uint8Array(await f.arrayBuffer()), st.idx);
          rec.name = f.name; rec.size = f.size;
          var jans = rec.asked || Object.keys(rec.names);
          var extra = jans.filter(function (j) { return !st.planJans.has(j); }).length;
          slim(rec); // 窓口へは計画の商品だけ（ほかの商品の数は送らない・覚えない）
          var c = st.ledger.classify(rec, st.book.year);
          row.state = c.state; row.note = c.note;
          if (extra) row.note += '（計画に無い商品 ' + extra + '品は数えません）';
          if (rec.unmapped.length) row.note += ' ／ 店の名前が分からない列: ' + rec.unmapped.join('・') + '（この列は数えていません）';
          if (c.state === '入れた' || c.state === '入れ替えた' || c.state === '古い') { row.rec = rec; send.push(row); }
        } catch (e) { row.note = e.userMessage || ('読めませんでした（' + e.message + '）'); }
      }
      // 窓口へ（40本・300万字ずつ）。返事の「入れた」「同じ」だけを台帳に足す
      var groups = []; var g = []; var size = 0;
      send.forEach(function (r) { var n = JSON.stringify(r.rec).length; if (g.length && (g.length >= PUT_MAX || size + n > PUT_MAX_CHARS)) { groups.push(g); g = []; size = 0; } g.push(r); size += n; });
      if (g.length) groups.push(g);
      for (var k = 0; k < groups.length; k++) {
        $('intakeMsg').textContent = '窓口へ入れています…（' + (k + 1) + '/' + groups.length + '）';
        var grp = groups[k];
        try {
          var d = await callGAS('putActuals', { items: grp.map(function (r) { return r.rec; }) }, rid());
          (d.results || []).forEach(function (res) {
            var r = grp[res.i]; if (!r) return;
            if (res.state === '入れた' || res.state === '同じ') { r.rec.key = res.key; r.rec.added = res.added; st.ledger.recs.push(r.rec); }
            else { r.state = '使わない'; r.note = '窓口が受け取りませんでした（' + (res.note || '') + '）'; }
          });
          st.ledger._index(); st.ver++;
        } catch (e) { grp.forEach(function (r) { r.state = '使わない'; r.note = '入れられませんでした（' + e.message + '）。もう一度入れてください。'; }); }
      }
    } finally { adding = false; }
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
  /** 計画の商品だけに絞る（数・名前・単品指定）。中身の印（hash）は読んだときの物のまま＝同じファイルは同じ印 */
  function slim(rec) {
    rec.facts = rec.facts.filter(function (f) { return st.planJans.has(f[0]); });
    if (rec.asked) rec.asked = rec.asked.filter(function (j) { return st.planJans.has(j); });
    var nm = {}; Object.keys(rec.names || {}).forEach(function (j) { if (st.planJans.has(j)) nm[j] = rec.names[j]; }); rec.names = nm;
  }
  async function removeRec(key) {
    if (!isPO()) return;
    var r = st.ledger.recs.find(function (x) { return x.key === key; }); if (!r) return;
    if (!window.confirm(md(r.from) + ' の実績（' + r.name + '）を外します。外した物は記録に残り、ファイルを入れ直せば戻ります。外しますか？')) return;
    $('intakeMsg').textContent = '外しています…';
    try {
      await callGAS('removeActual', { key: key }, rid());
      st.ledger.recs = st.ledger.recs.filter(function (x) { return x.key !== key; }); st.ledger._index(); st.ver++;
      $('intakeMsg').textContent = '1本外しました（入れ直せば戻ります）。';
    } catch (e) { $('intakeMsg').textContent = '外せませんでした（' + e.message + '）'; }
    renderIntake(); renderAll();
  }

  // ---------- 管理（PO だけ） ----------
  function renderAdmin() {
    var rows = [['計画の本', st.planInfo]].concat(AREAS.map(function (a) { return ['ひな形（' + a + '）', st.tpl[a] ? st.tpl[a].info : null]; }));
    $('tBook').tBodies[0].innerHTML = rows.map(function (r) {
      var i = r[1];
      return '<tr><th scope="row">' + esc(r[0]) + '</th>' + (i ? '<td>' + esc(i.version) + '</td><td class="fname">' + esc(i.name) + '</td><td>' + esc(i.at) + '</td>' : '<td colspan="3" class="miss">まだ入っていません</td>') + '</tr>';
    }).join('');
  }
  async function addBookFiles(list) {
    var files = Array.from(list || []); if (!files.length || !isPO()) return;
    var out = [];
    for (var i = 0; i < files.length; i++) {
      var f = files[i];
      try {
        if (/\.json$/i.test(f.name)) {
          var text = await f.text(); var b = JSON.parse(text);
          if (!b || !Array.isArray(b.plans) || !Array.isArray(b.stores)) throw new Error('計画の本の形ではありません');
          $('adminMsg').textContent = '計画の本を入れています…';
          await callGAS('replacePlan', { json: text, name: f.name }, rid());
          out.push('計画の本を入れ替えました（' + b.plans.length + ' 商品群）');
        } else if (/\.xlsx$/i.test(f.name)) {
          var area = AREAS.filter(function (a) { return f.name.indexOf(a) >= 0; })[0];
          if (!area) throw new Error('ファイル名にエリア（首都圏・北関東）が入っていません');
          var bytes = new Uint8Array(await f.arrayBuffer());
          await F.loadTemplate(bytes); // 画面で開けるひな形か、先に確かめる
          $('adminMsg').textContent = 'ひな形（' + area + '）を入れています…';
          await callGAS('replaceTemplate', { area: area, b64: bytesToB64(bytes), name: f.name, version: isoOf(new Date(f.lastModified || Date.now())) }, rid());
          out.push('ひな形（' + area + '）を入れ替えました');
        } else throw new Error('JSON（計画の本）か xlsx（ひな形）ではありません');
      } catch (e) { out.push(f.name + '：入れられませんでした（' + e.message + '）'); }
    }
    $('adminMsg').textContent = out.join('・');
    try { var ws = await callGAS('getWorkspace', {}); setWorkspace(ws); } catch (e) { $('adminMsg').textContent += '（読み直せませんでした: ' + e.message + '）'; }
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
  function expectedJans(dateThisYear) {
    var s = new Set();
    st.book.plans.forEach(function (p) {
      var b = p.first_delivery && p.first_delivery < st.book.year + '-12-01' ? p.first_delivery : (p.first_delivery || st.book.year + '-12-01');
      if (dateThisYear >= b && dateThisYear <= p.sell_end) p.items.forEach(function (it) { s.add(it.jan); });
    });
    return s;
  }
  function renderIntake() {
    var y = st.book.year; var recs = st.ledger.recs;
    $('cnt-files').textContent = recs.length;
    $('allSum').textContent = '入っている実績（' + recs.length + '本）';
    // 入っている日（今年・前年 × 11/1〜12/31）
    var days = S.daysBetween(y + '-11-01', y + '-12-31'); var today = todayIso();
    var h = '<thead><tr><th class="y"></th>' + days.map(function (d) { var w = wd(d); return '<th class="' + (w === 0 ? 'sun' : w === 6 ? 'sat' : '') + '">' + md(d) + '</th>'; }).join('') + '</tr></thead><tbody>';
    [[y, '今年'], [y - 1, '前年']].forEach(function (yy) {
      h += '<tr><th class="y">' + yy[1] + '</th>';
      days.forEach(function (d) {
        var dd = yy[0] === y ? d : S.lastYear(d); var cv = st.ledger.cover.get(dd);
        var exp = expectedJans(d); var have = 0;
        if (cv) exp.forEach(function (j) { if (cv.has(j)) have++; });
        var cls = !cv ? 'none' : !exp.size ? 'have' : have >= exp.size ? 'have' : 'part';
        var t = !cv ? '' : (exp.size ? have + '/' + exp.size : cv.size);
        h += '<td class="' + cls + (d === today && yy[0] === y ? ' today' : '') + '" title="' + md(dd) + (cv ? '：計画の商品 ' + exp.size + '品のうち ' + have + '品が入っている' : '：まだ入っていない') + '">' + (cv ? (exp.size ? have : cv.size) : '') + '</td>';
      });
      h += '</tr>';
    });
    $('cov').innerHTML = h + '</tbody>';
    var cw = document.querySelector('.covwrap'); cw.scrollLeft = cw.scrollWidth; // 12月の終わりの側を見せる
    var sorted = recs.slice().sort(function (a, b) { return a.from < b.from ? 1 : a.from > b.from ? -1 : a.processed < b.processed ? 1 : -1; });
    $('tFiles').tBodies[0].innerHTML = sorted.map(function (r) {
      var stores = new Set(r.facts.map(function (f) { return f[1]; })).size;
      return '<tr><td>' + (r.from === r.to ? r.from.replace(/-/g, '/') : r.from + '〜' + r.to) + (Number(r.from.slice(0, 4)) !== y ? '（前年）' : '') + '</td><td>' + esc(r.processed.replace('T', ' ')) + '</td><td class="num">' + (r.asked ? r.asked.length : '—') + '</td><td class="num">' + stores + '</td><td class="fname">' + esc(r.name) + '</td><td>' + (isPO() ? '<button type="button" class="btn sm" data-rm="' + esc(r.key) + '">外す</button>' : '') + '</td></tr>';
    }).join('');
  }

  // ---------- 選ぶ ----------
  function seg(el, items, cur, key) {
    el.innerHTML = items.map(function (x) { return '<button type="button" data-' + key + '="' + esc(x.v) + '" aria-pressed="' + (x.v === cur) + '">' + esc(x.t) + (x.n ? '<span class="n">' + esc(x.n) + '</span>' : '') + '</button>'; }).join('');
  }
  function snapshot() { return { dept: st.dept, planId: st.planId, area: st.area, start: st.start, sheet: st.sheet, y: window.scrollY }; }
  function change(fn) {
    st.hist.push(snapshot()); if (st.hist.length > 50) st.hist.shift();
    fn(); $('back').disabled = false; renderAll();
  }
  function goBack() {
    var s = st.hist.pop(); if (!s) return;
    Object.assign(st, { dept: s.dept, planId: s.planId, area: s.area, start: s.start, sheet: s.sheet });
    $('back').disabled = !st.hist.length; renderAll(); window.scrollTo(0, s.y);
  }
  /** 商品のあるエリア（店の並びの順）。本はエリアごとに1冊 */
  function areasOf(p) {
    var has = new Set();
    p.items.forEach(function (it) {
      (it.areas || []).forEach(function (a) { has.add(a); });
      Object.keys(it.deliv || {}).forEach(function (c) { var s = st.idx.byCode.get(c); if (s) has.add(s.area); });
    });
    var out = [];
    st.book.stores.slice().sort(function (a, b) { return a.order - b.order; }).forEach(function (s) { if (has.has(s.area) && out.indexOf(s.area) < 0) out.push(s.area); });
    return out;
  }
  function selectPlan(id) {
    var p = st.book.plans.find(function (x) { return x.id === id; }); if (!p) return;
    change(function () {
      st.dept = p.dept; st.planId = p.id; st.start = ''; st.sheet = 0;
      var as = areasOf(p); if (as.indexOf(st.area) < 0) st.area = as[0] || '';
    });
  }

  // ---------- 描く ----------
  function renderAll() {
    var p = plan(); if (!p) return;
    var areas = areasOf(p); if (areas.indexOf(st.area) < 0) st.area = areas[0] || '';
    seg($('deptTabs'), st.book.depts.map(function (d) { return { v: d, t: d }; }), st.dept, 'dept');
    seg($('planTabs'), st.book.plans.filter(function (x) { return x.dept === st.dept; }).map(function (x) { return { v: x.id, t: x.name, n: x.items.length + '品' }; }), st.planId, 'plan');
    seg($('areaTabs'), areas.map(function (a) { return { v: a, t: a }; }), st.area, 'area');
    var v = S.buildView(st.book, p, st.ledger, { area: st.area || '全部', start: st.start || undefined });
    renderStart(p, v);
    renderSideTree();
    renderSummary(p, v);
    showBook(p);
  }
  function renderStart(p, v) {
    var y = st.book.year; var days = S.daysBetween(y + '-12-01', p.sell_end);
    var first = p.first_delivery;
    var dflt = first && first >= y + '-12-01' ? first : y + '-12-01';
    $('start').innerHTML = days.map(function (d) { return '<option value="' + d + '"' + (d === v.start ? ' selected' : '') + '>' + md(d) + '（' + WD[wd(d)] + '）' + (d === dflt ? ' 初めの日' : '') + '</option>'; }).join('');
  }
  var rateCache = { key: null, map: new Map() };
  function planRate(p) { // 目次の消化率。実績が変わったときだけ数え直す
    if (rateCache.key !== st.ver) rateCache = { key: st.ver, map: new Map() };
    if (!rateCache.map.has(p.id)) {
      var v = S.buildView(st.book, p, st.ledger, {}); var t = v.total; var ai = asOfIdx(v);
      rateCache.map.set(p.id, ai < 0 ? null : cum(t.q, ai) / (t.plan || 1));
    }
    return rateCache.map.get(p.id);
  }
  function renderSideTree() {
    var h = '';
    st.book.depts.forEach(function (d) {
      h += '<li class="dh">' + esc(d) + '</li>';
      st.book.plans.filter(function (p) { return p.dept === d; }).forEach(function (p) {
        var r = planRate(p);
        h += '<li><a href="#view" data-plan="' + esc(p.id) + '"' + (p.id === st.planId ? ' aria-current="true"' : '') + '><span>' + esc(p.name) + '</span><span class="cnt">' + (r == null ? '—' : pct(r)) + '</span></a></li>';
      });
    });
    $('planTree').innerHTML = h;
  }
  function asOfIdx(v) {
    if (!v.asOf) return -1;
    for (var i = 0; i < v.cols.length; i++) if (v.cols[i].indexOf(v.asOf) >= 0) return i;
    return -1;
  }
  function renderSummary(p, v) {
    var t = v.total; var ai = asOfIdx(v); var ref = ai >= 0 ? ai : v.cols.length - 1;
    var sold = cum(t.q, ai); var rate = ai >= 0 && t.plan ? sold / t.plan : null; // 分母＝納品数の合計（在庫とみなす・見本と同じ）
    var lyRate = t.lyPlan ? cum(t.lyq, ref) / t.lyPlan : null;
    var title = p.dept + ' ' + p.name + (st.area ? '（' + st.area + '）' : '');
    $('asofTop').textContent = v.asOf ? '今年の実績: ' + md(v.asOf) + ' まで' : '';
    if (v.asOf) {
      $('concl').innerHTML = esc(title) + '：' + md(v.asOf) + ' までの消化率 ' + pct(rate) + '<span class="sub">売れた ' + int(sold) + ' ／ 計画 ' + int(t.plan) + ' 個' + (lyRate != null ? '・前年の同じ日 ' + pct(lyRate) + '（' + pt(rate != null ? rate - lyRate : null) + '）' : '') + '</span>';
    } else {
      $('concl').innerHTML = esc(title) + '：今年の実績はまだ入っていません<span class="sub">計画 ' + int(t.plan) + ' 個・' + (p.first_delivery ? '初回の納品 ' + md(p.first_delivery) : '納品日は計画表に無し') + '・販売の終わり ' + md(p.sell_end) + (lyRate != null ? '・前年の最終の消化率 ' + pct(lyRate) : '') + '</span>';
    }
    // 知らせ（見比べ・直し方を添える）
    var notes = '';
    if (v.notAsked.length) {
      notes += '<div class="notebox"><b>実績の取り出しに入っていない商品 ' + v.notAsked.length + '品</b>（Excel では空き）。次の取り出しから「単品指定」に足すと数えられます。' +
        '<details><summary>商品と JAN を見る</summary><ul>' + v.notAsked.map(function (it) { return '<li>' + esc(it.jan) + '　' + esc(it.name) + '</li>'; }).join('') + '</ul>' +
        '<button type="button" class="btn sm" id="copyJan">JAN を写す（' + v.notAsked.length + '品）</button> <span id="copyMsg"></span></details></div>';
    }
    if (t.neg) notes += '<div class="notebox"><b>残数がマイナスの商品×店 ' + t.neg + '</b>＝送り込みより前に仕入れを起こしていた、と判定しています（Excel の残数のマイナス）。</div>';
    var chk = p.items.filter(function (it) { return /要確認/.test(it.status || ''); });
    if (chk.length) notes += '<div class="notebox"><b>計画表に確かめの要る商品 ' + chk.length + '品</b>（数は「ケース×入数」で出しています）<details><summary>見る</summary><ul>' + chk.map(function (it) { return '<li>' + esc(it.name) + '：' + esc(it.status) + '</li>'; }).join('') + '</ul></details></div>';
    $('notes').innerHTML = notes;
    var c = $('copyJan');
    if (c) c.onclick = function () { var txt = v.notAsked.map(function (it) { return it.jan; }).join('\n'); try { navigator.clipboard.writeText(txt).then(function () { $('copyMsg').textContent = '写しました'; }, function () { $('copyMsg').textContent = '写せませんでした'; }); } catch (e) { $('copyMsg').textContent = '写せませんでした'; } };
  }

  // ---------- Excel の本（作る・見る・保存する） ----------
  var SHAN = 'グロ|シャンメリー'; // 進捗リストの形（縦）で作る商品群
  var tplCache = {};
  function templateOf(area) {
    if (!tplCache[area]) {
      var t = st.tpl[area];
      tplCache[area] = t ? Promise.resolve().then(function () { return F.loadTemplate(b64ToBytes(t.b64)); }) : Promise.reject(new Error('ひな形（' + area + '）がまだ入っていません。管理の画面で入れてください。'));
      tplCache[area].catch(function () { delete tplCache[area]; });
    }
    return tplCache[area];
  }
  var books = new Map(); // 鍵（実績の版・商品群・エリア・日の列の始まり）→ 本
  function bookKey(p, area) { return st.ver + '|' + p.id + '|' + area + '|' + (st.start || ''); }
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
    b = { key: key, state: 'busy', models: {} };
    books.set(key, b);
    if (books.size > 12) books.delete(books.keys().next().value);
    var start = st.start || undefined; var t0 = performance.now();
    b.promise = templateOf(area)
      .then(function (tpl) { return new Promise(function (res) { setTimeout(res, 0); }).then(function () { return F.build(st.book, p, st.ledger, { area: area, start: start, tpl: tpl }); }); })
      .then(function (r) { b.res = r; b.buildMs = Math.round(performance.now() - t0); return BK.openWorkbook(r.bytes); })
      .then(function (wb) { b.views = viewsOf(wb); b.state = 'ok'; b.ms = Math.round(performance.now() - t0); },
        function (e) { b.state = 'ng'; b.err = e.message || String(e); });
    return b;
  }
  var dom = { key: '', panes: {}, css: {} }, xlStyle = null;
  function clearViewer(msg) {
    $('xlBar').hidden = true; $('xlCap').hidden = true;
    dom = { key: '', panes: {}, css: {} };
    var wrap = $('xlWrap'); wrap.innerHTML = msg ? '<p class="empty">' + esc(msg) + '</p>' : ''; wrap.hidden = !msg;
  }
  function setSave(b) {
    var ok = b && b.state === 'ok';
    $('saveOne').disabled = !ok;
    $('saveOne').textContent = ok ? 'この本を保存（' + st.area + plan().name + '）' : 'この本を保存';
    var p = plan(); var two = p && p.id !== SHAN && areasOf(p).length > 1;
    $('saveBoth').hidden = !two; $('saveBoth').disabled = !ok;
  }
  function showBook(p) {
    if (p.id === SHAN) { setSave(null); clearViewer('シャンメリーは、バイヤーの進捗リストと同じ形（日付が縦）で作ります。この形はこれから入れます。'); return; }
    if (!st.area) { setSave(null); clearViewer('この商品群には、店に納める商品がありません。'); return; }
    var b = getBook(p, st.area);
    setSave(b);
    if (b.state === 'busy') {
      clearViewer(st.area + plan().name + 'の本を作っています…');
      b.promise.then(function () { var q = plan(); if (q && b.key === bookKey(q, st.area)) showBook(q); });
      return;
    }
    if (b.state === 'ng') { clearViewer('本を作れませんでした: ' + b.err); return; }
    renderViewer(b);
  }
  function renderViewer(b) {
    var wrap = $('xlWrap'), views = b.views;
    var i = Math.max(0, Math.min(st.sheet, views.sheets.length - 1));
    $('sheetTabs').innerHTML = views.sheets.map(function (s, j) { return '<button type="button" class="tb" data-sheet="' + j + '" aria-pressed="' + (j === i) + '">' + esc(s.name) + '</button>'; }).join('');
    $('xlBar').hidden = false;
    $('xlCap').innerHTML = '<span class="hlm">この表で確認</span>シート「' + esc(views.sheets[i].name) + '」・保存する本と同じ中身';
    $('xlCap').hidden = false;
    var left = wrap.scrollLeft, top = wrap.scrollTop, same = dom.key === b.key;
    if (!same) { dom = { key: b.key, panes: {}, css: {} }; wrap.innerHTML = ''; }
    var pane = dom.panes[i];
    if (!pane) {
      var t0 = performance.now();
      if (!b.models[i]) b.models[i] = V.sheetModel(views, i);
      var table = V.toDom(b.models[i], 'xv' + i); // 書式の名前はシートごとに別
      pane = document.createElement('div'); pane.className = 'xlpane'; pane.appendChild(table); dom.panes[i] = pane;
      var zm = /<sheetView\b[^>]*\bzoomScale="(\d+)"/.exec(views.sheets[i].sheet.head || ''); // Excel で開いたときと同じ倍率（見本は 70%）
      if (zm) pane.style.zoom = Number(zm[1]) / 100;
      dom.css[i] = V.cssOf(b.models[i], 'xv' + i);
      if (!xlStyle) { xlStyle = document.createElement('style'); document.head.appendChild(xlStyle); }
      xlStyle.textContent = Object.keys(dom.css).map(function (k) { return dom.css[k]; }).join('\n');
      wrap.appendChild(pane); wrap.hidden = false;
      fitNums(table);
      b.draw = Math.round(performance.now() - t0);
    }
    Object.keys(dom.panes).forEach(function (k) { dom.panes[k].classList.toggle('off', Number(k) !== i); });
    wrap.hidden = false;
    fitFrozen(pane, wrap);
    if (same) { wrap.scrollLeft = left; wrap.scrollTop = top; } // シートを替えても同じ所を見比べる
    window.__shokaShown = { key: b.key, sheet: i, build: b.buildMs, total: b.ms, draw: b.draw, at: performance.now() }; // 速さを測る道具が読む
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
  function fitNums(root) {
    var over = []; var tds = root.querySelectorAll('td.n, td.sh');
    for (var k = 0; k < tds.length; k++) { var td = tds[k], sw = td.scrollWidth, cw = td.clientWidth; if (sw > cw + 1) over.push({ td: td, sw: sw, cw: cw }); }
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
      o.td.textContent = new Array(Math.max(2, Math.floor(o.cw / 8))).join('#');
    });
    // 字は大きさに比例して縮まないことがある（字の間・最小の幅）＝縮めたあともはみ出す物だけ、もう1回（測る→まとめて直す）
    var again = over.filter(function (o) { return o.fs && o.td.scrollWidth > o.td.clientWidth + 1; })
      .map(function (o) { return { o: o, sw: o.td.scrollWidth, cw: o.td.clientWidth }; });
    again.forEach(function (x) { var room = x.cw - CELL_PAD, need = x.sw - CELL_PAD; if (room > 0 && need > 0) x.o.td.style.fontSize = Math.max(5, Math.floor(x.o.fs * room / need * 10) / 10 - 0.2) + 'px'; });
  }
  function download(r) {
    var url = URL.createObjectURL(new Blob([r.bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    var a = document.createElement('a'); a.href = url; a.download = r.fileName; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }
  function saveOne() {
    var b = books.get(bookKey(plan(), st.area)); if (!b || b.state !== 'ok') return;
    download(b.res); $('outMsg').textContent = '保存しました: ' + b.res.fileName;
  }
  function saveBoth() {
    var p = plan(); var as = areasOf(p);
    $('outMsg').textContent = 'もう1つのエリアの本を作っています…';
    var bs = as.map(function (a) { return getBook(p, a); });
    Promise.all(bs.map(function (b) { return b.promise; })).then(function () {
      var ng = bs.filter(function (b) { return b.state !== 'ok'; });
      if (ng.length) { $('outMsg').textContent = '作れなかった本があります: ' + ng.map(function (b) { return b.err; }).join('・'); return; }
      bs.forEach(function (b, k) { setTimeout(function () { download(b.res); }, k * 400); });
      $('outMsg').textContent = '保存しました: ' + bs.map(function (b) { return b.res.fileName; }).join('・');
    });
  }

  // ---------- つなぐ ----------
  function wire() {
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
    var bd = $('bookDrop'), bf = $('bookFile');
    $('bookPick').onclick = function (e) { e.stopPropagation(); bf.click(); };
    bd.onclick = function () { bf.click(); };
    bd.onkeydown = function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); bf.click(); } };
    bf.onchange = function () { addBookFiles(bf.files).then(function () { bf.value = ''; }); };
    ['dragenter', 'dragover'].forEach(function (t) { bd.addEventListener(t, function (e) { e.preventDefault(); e.stopPropagation(); bd.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (t) { bd.addEventListener(t, function (e) { e.preventDefault(); bd.classList.remove('over'); }); });
    bd.addEventListener('drop', function (e) { e.stopPropagation(); addBookFiles(e.dataTransfer.files); });
    $('logDet').addEventListener('toggle', function () { if ($('logDet').open) loadLog(); });
    $('deptTabs').onclick = function (e) { var b = e.target.closest('[data-dept]'); if (!b) return; var d = b.getAttribute('data-dept'); var p = st.book.plans.find(function (x) { return x.dept === d; }); if (p) selectPlan(p.id); };
    $('planTabs').onclick = function (e) { var b = e.target.closest('[data-plan]'); if (b) selectPlan(b.getAttribute('data-plan')); };
    $('areaTabs').onclick = function (e) { var b = e.target.closest('[data-area]'); if (b) change(function () { st.area = b.getAttribute('data-area'); st.sheet = 0; }); };
    $('start').onchange = function () { var v = $('start').value; change(function () { st.start = v; }); };
    $('sheetTabs').addEventListener('click', function (e) {
      var b = e.target.closest('[data-sheet]'); if (!b) return;
      st.sheet = Number(b.getAttribute('data-sheet'));
      var bk = books.get(bookKey(plan(), st.area)); if (bk && bk.state === 'ok') renderViewer(bk);
      var again = $('sheetTabs').querySelector('[data-sheet="' + st.sheet + '"]'); if (again) again.focus();
    });
    $('saveOne').onclick = saveOne;
    $('saveBoth').onclick = saveBoth;
    $('planTree').addEventListener('click', function (e) {
      var a = e.target.closest('[data-plan]'); if (!a) return; e.preventDefault();
      selectPlan(a.getAttribute('data-plan')); jumpTo('view'); closeSide();
    });
    document.querySelectorAll('#tree > li > a').forEach(function (a) { a.addEventListener('click', function (e) { e.preventDefault(); jumpTo(a.getAttribute('data-sec')); closeSide(); }); });
    $('back').onclick = goBack;
    $('totop').onclick = function () { window.scrollTo(0, 0); };
    $('menu').onclick = function () { var s = $('side'); var o = !s.classList.contains('open'); s.classList.toggle('open', o); $('menu').setAttribute('aria-expanded', o); };
    window.addEventListener('scroll', spySide, { passive: true });
    wireGuide();
  }

  function closeSide() { $('side').classList.remove('open'); $('menu').setAttribute('aria-expanded', 'false'); }
  function jumpTo(id) {
    var el = $(id); if (!el) return;
    window.scrollTo(0, el.getBoundingClientRect().top + window.scrollY - 64);
    el.classList.remove('lit'); void el.offsetWidth; el.classList.add('lit');
  }
  function spySide() {
    var cur = window.scrollY + 120 >= $('view').offsetTop ? 'view' : 'intake';
    document.querySelectorAll('#tree > li > a').forEach(function (a) { a.setAttribute('aria-current', String(a.getAttribute('data-sec') === cur)); });
  }

  // 利用ガイド（サイド目次＋本文の連動・この画面の所へ直接飛ぶ）
  function wireGuide() {
    var g = $('guide'); var body = $('guideBody'); var nav = $('guideNav'); var lastFocus = null;
    var secs = Array.from(body.querySelectorAll('section'));
    nav.innerHTML = secs.map(function (s) { return '<a href="#' + s.id + '" data-g="' + s.id + '">' + esc(s.querySelector('h3').textContent) + '</a>'; }).join('');
    function spy() {
      var top = body.getBoundingClientRect().top; var cur = secs[0].id;
      secs.forEach(function (s) { if (s.getBoundingClientRect().top - top <= 24) cur = s.id; });
      if (body.scrollTop + body.clientHeight >= body.scrollHeight - 2) cur = secs[secs.length - 1].id;
      nav.querySelectorAll('a').forEach(function (a) { a.setAttribute('aria-current', String(a.getAttribute('data-g') === cur)); });
    }
    body.addEventListener('scroll', spy, { passive: true });
    nav.addEventListener('click', function (e) {
      var a = e.target.closest('[data-g]'); if (!a) return; e.preventDefault();
      var s = $(a.getAttribute('data-g')); body.scrollTop = body.scrollTop + (s.getBoundingClientRect().top - body.getBoundingClientRect().top) - 4;
      nav.querySelectorAll('a').forEach(function (x) { x.setAttribute('aria-current', String(x === a)); });
    });
    function close() { g.hidden = true; if (lastFocus) lastFocus.focus(); }
    $('guideBtn').onclick = function () { lastFocus = document.activeElement; g.hidden = false; spy(); $('guideClose').focus(); };
    $('guideClose').onclick = close;
    g.addEventListener('click', function (e) { if (e.target === g) close(); var b = e.target.closest('[data-go]'); if (b) { close(); jumpTo(b.getAttribute('data-go')); } });
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && !g.hidden) close(); });
  }


  $('logout').onclick = logout;
  $('appVer').textContent = '版 ' + APP_BUILD; // 公開した版を画面で確かめる所（コピー台の合格の条件）
  resume();
})();

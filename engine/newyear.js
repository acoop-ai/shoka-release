// 年明け（1/1〜1/7）の残数の消化（PO 2026-12-25）。消化率表の右に付ける塊の数をここだけで数える（2つの形の Excel が同じ数を使う）。
//   対象＝12/31 まで売る商品群。クリスマスの物には出さない。
//   年越しの残数＝店ごと・商品ごとに 計画 − 12/31 までに売れた数（マイナスは 0＝表の「送り込みの残り」と同じ数え方）。
//   単価＝その日の売上（税抜）÷ 売れた数。値下げ率＝元の売価からどれだけ下がったか（今年の元＝計画の売価・前年の元＝前年の12月の平均の単価。計画の本に前年の売価が無いため）。
//   予測＝実績の無い日は、前年の同じ日に同じ店で売れた数だけ売れる、と置いたときの残り（推定）。
(function (root) {
  'use strict';
  var isNode = typeof module !== 'undefined' && module.exports;
  var S = isNode ? require('./sellthrough.js') : root.Shoka;
  var DAYS = 7, MARKS = [3, 7]; // 1/1 から何日ぶんか・残りを予測する日（三が日の終わりと、おしまいの日）

  function zeros() { var a = []; for (var i = 0; i < DAYS; i++) a.push(null); return a; }
  /** 1つの升の束。null＝まだ分からない（0 と区別する）。a・w・b＝売上／元の売価の分かる分の売上／その分を元の売価で売ったときの額 */
  function side() { return { left0: null, left: zeros(), q: zeros(), a: zeros(), w: zeros(), b: zeros() }; }
  function node() { return { base: null, lyBase: null, now: side(), ly: side(), mark: MARKS.map(function () { return null; }) }; }
  function plus(x, y) { return y === null || y === undefined ? x : (x || 0) + y; }
  function addSide(d, s) { d.left0 = plus(d.left0, s.left0); ['left', 'q', 'a', 'w', 'b'].forEach(function (k) { for (var i = 0; i < DAYS; i++) d[k][i] = plus(d[k][i], s[k][i]); }); }
  function add(d, s) { addSide(d.now, s.now); addSide(d.ly, s.ly); d.mark = d.mark.map(function (x, i) { return plus(x, s.mark[i]); }); }
  function sum(a, n) { var s = null; for (var i = 0; i < (n || a.length); i++) s = plus(s, a[i]); return s; }

  /** 年明けの日（計画の年の次の 1/1〜1/7） */
  function daysOf(year) { var o = []; for (var i = 1; i <= DAYS; i++) o.push((year + 1) + '-01-0' + i); return o; }

  /**
   * g＝form_sample.gather の結果（店×商品の計画と 12/31 までの数）。
   * 返す: null（出さない）か { days, asOf（今年の年明けの実績がある最後の日・無ければ ''）, started（年越しの残数を出せる）, from（年越しの残数の元＝12月の実績がある最後の日）, lyReady（予測を出せる）, item(jan, 店の番号|null), cat(名前, 店の番号|null), total(店の番号|null) }
   */
  function build(book, plan, ledger, area, g) {
    if (String(plan.sell_end || book.year + '-12-31') !== book.year + '-12-31') return null;
    var days = daysOf(book.year), jans = []; g.cats.forEach(function (c) { c.items.forEach(function (it) { jans.push(it.jan); }); });
    var came = function (d) { return jans.some(function (j) { return ledger.has(d, j, area); }); };
    var now = days.map(came), ly = days.map(function (d) { return came(S.lastYear(d)); });
    var asOf = ''; now.forEach(function (x, i) { if (x) asOf = days[i]; });
    var started = !!asOf || g.asOf === book.year + '-12-31';
    if (!started && !ly.some(Boolean)) return null;
    var nNow = asOf ? days.indexOf(asOf) + 1 : 0, noPlan = new Set(g.v.noPlan);
    // 前年の12月がそろっているか（そろっていない商品の「年越しの残数」は出さない＝多く見せない）
    var decs = S.daysBetween((book.year - 1) + '-12-01', (book.year - 1) + '-12-31');

    /** 残りの動き: 残り left0 から、日ごとに売れた数を引く。n＝実績のある日の数 */
    function runLeft(sd, left0, q, n) { sd.left0 = left0; var x = left0; for (var i = 0; i < n; i++) { x = Math.max(0, x - (q[i] || 0)); if (q[i] !== null) sd.left[i] = x; } return x; }
    function runMarks(nd, x, lyq) {
      MARKS.forEach(function (m, k) {
        var r = x, ok = true;
        if (m <= nNow) { r = null; for (var j = m - 1; j >= 0 && r === null; j--) r = nd.now.left[j]; nd.mark[k] = r === null ? nd.now.left0 : r; return; } // もう実績がある
        for (var i = nNow; i < m; i++) { if (!ly[i] && i) ok = false; /* 1/1 は休みの店が多く、帳票が無いことがある＝0 とみなす */ r = Math.max(0, r - (lyq[i] || 0)); }
        nd.mark[k] = ok ? r : null;
      });
    }
    var per = new Map(); // 「商品|店」「商品|」「区分|店」… → 束
    var at = function (k) { var x = per.get(k); if (!x) per.set(k, x = node()); return x; };
    g.cats.forEach(function (cat) {
      cat.items.forEach(function (it) {
        var price = S.priceOf(it, area).price; price = price > 0 ? price : null;
        var lyPrice = null, whole = true;
        if (ly.some(Boolean)) {
          var pq = 0, pa = 0;
          decs.forEach(function (d) { if (!ledger.has(d, it.jan, area)) { if (d >= S.lastYear(plan.first_delivery || book.year + '-12-01')) whole = false; return; } g.stores.forEach(function (s) { var x = ledger.get(d, it.jan, s.code, area); if (x && x[0] > 0) { pq += x[0]; pa += x[1]; } }); });
          if (pq > 0 && pa > 0) lyPrice = pa / pq;
        }
        var all = at('i|' + it.jan + '|'), ap = { n: 0, sold: 0, q: zeros(), ly: zeros() };
        g.stores.forEach(function (s) {
          var cell = s.cells.get(it.jan); if (!cell || cell.blank) return;
          var nd = node(), sold = sum(cell.q) || 0;
          var take = function (sd, i, x, base) { if (!x) return; sd.q[i] = x[0]; sd.a[i] = x[1]; if (base && x[0] > 0) { sd.w[i] = x[1]; sd.b[i] = x[0] * base; } };
          days.forEach(function (d, i) { take(nd.now, i, now[i] ? ledger.get(d, it.jan, s.code, area) : null, price); take(nd.ly, i, ly[i] ? ledger.get(S.lastYear(d), it.jan, s.code, area) : null, lyPrice); });
          var on = cell.plan > 0 || cell.ap || sold > 0 || sum(nd.now.q) > 0; // 計画も売れた数も無い店は空ける（表と同じ）
          if (!on) nd.now = side(); if (!on && cell.lyPlan === null && !noPlan.has(s.code)) return; // 前年だけ計画のあった店は、前年の分を出す（表の「前年同日」と同じ）
          if (on && cell.plan !== null && started) runMarks(nd, runLeft(nd.now, Math.max(0, cell.plan - sold), nd.now.q, nNow), nd.ly.q);
          if (cell.lyPlan !== null && whole) runLeft(nd.ly, Math.max(0, cell.lyPlan - cell.lyAll), nd.ly.q, DAYS);
          if (cell.ap) { ap.n++; ap.sold += sold; for (var i = 0; i < DAYS; i++) { ap.q[i] = plus(ap.q[i], nd.now.q[i]); ap.ly[i] = plus(ap.ly[i], nd.ly.q[i]); } }
          per.set('i|' + it.jan + '|' + s.code, nd); add(all, nd); add(at('c|' + cat.name + '|' + s.code), nd); add(at('t||' + s.code), nd);
        });
        var aP = S.areaPlanOf(it, area);
        if (aP > 0 && started) { var x = node(); runMarks(x, runLeft(x.now, Math.max(0, aP - ap.sold), ap.q, nNow), ap.ly); add(all, x); } // エリアの合計だけの計画（東北）: 残りはエリアでだけ数える
        all.base = price; all.lyBase = lyPrice;
        g.stores.forEach(function (s) { var x = per.get('i|' + it.jan + '|' + s.code); if (x) { x.base = price; x.lyBase = lyPrice; } });
        add(at('c|' + cat.name + '|'), all); add(at('t||'), all);
      });
    });
    var pick = function (k) { return per.get(k) || node(); };
    return {
      days: days, asOf: asOf, started: started, from: g.asOf, lyReady: ly.slice(1).every(Boolean), lyAny: ly.some(Boolean), marks: MARKS.map(function (m) { return { day: days[m - 1], real: m <= nNow }; }),
      item: function (jan, code) { return pick('i|' + jan + '|' + (code || '')); },
      cat: function (name, code) { return pick('c|' + name + '|' + (code || '')); },
      total: function (code) { return pick('t||' + (code || '')); }
    };
  }

  /** 束の 1日分（i）か、はじめの n 日の計 → { q 売れた数, left 残り, price 単価, off 値下げ率（%） } */
  function cut(sd, i, n) {
    var get = function (k) { return n ? sum(sd[k], n) : sd[k][i]; }, q = get('q'), a = get('a'), w = get('w'), b = get('b'), left = null;
    if (n) { for (var j = n - 1; j >= 0 && left === null; j--) left = sd.left[j]; } else left = sd.left[i];
    return { q: q, left: left, price: q > 0 ? a / q : null, off: b > 0 ? Math.max(0, (1 - w / b) * 100) : null };
  }
  /** 年を越した残りの、何%が売り切れたか */
  function gone(left0, left) { return left0 > 0 && left !== null ? (1 - left / left0) * 100 : null; }

  var api = { build: build, cut: cut, gone: gone, daysOf: daysOf, DAYS: DAYS, MARKS: MARKS };
  if (isNode) module.exports = api; else root.ShokaNewYear = api;
})(typeof window !== 'undefined' ? window : globalThis);

// 年末商品の消化率表 — 計算の部品（ブラウザと Node で同じ）。
//   readActual: 単品別店舗別実績（xlsx）を読む（日付・処理日時・単品指定・店舗指定・売れた数と金額）
//   Ledger: 入れた実績の束。同じ日×同じ商品は「処理日時の新しいファイル」が勝つ。取り出した商品で行が無い＝その日は売れていない（0）。
//           取り出した商品＝見出しの単品指定＋行のある商品（見出しに無い行があれば、同じ見出しの帳票で行のあった商品も）。
//           どのファイルにも無い日×商品＝まだ入っていない（未）。
//   buildView: 計画の本の1つの商品群について、カテゴリ・商品・店 × 日 の表を作る（今年と前年の同じ日）。
//   countCell: 店1つ×商品1つの数え方（画面と2つの形の Excel は、どれもここで数えた数を使う）。
//   unpackRec: 窓口が縮めて覚えている実績を、読んだときの形に戻す（縮めるのは窓口の packRec_）。
//   applyMoves: 店舗間移動を計画の本に当てる（元の本は変えない・画面と2つの形の Excel は、当てた後の本を使う）。
(function (root) {
  'use strict';
  var Xlsx = (typeof module !== 'undefined' && module.exports) ? require('../vendor/xlsx.js') : root.YakuinXlsx;

  function fail(msg) { var e = new Error(msg); e.userMessage = msg; return e; }
  function nfkc(s) { return String(s == null ? '' : s).normalize('NFKC'); }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function iso(y, m, d) { return y + '-' + pad(Number(m)) + '-' + pad(Number(d)); }
  function addDays(isoDate, n) { var t = new Date(isoDate + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); }
  var lyOf = new Map(); // 日 → 前年の同じ月日（何十万回も引くので覚えておく）
  function lastYear(d) { var x = lyOf.get(d); if (!x) lyOf.set(d, x = (Number(d.slice(0, 4)) - 1) + d.slice(4)); return x; }
  /** 月/日 */
  function md(d) { return Number(d.slice(5, 7)) + '/' + Number(d.slice(8, 10)); }
  /** 本の名前のエリア＋商品群（「北東北」＋「東北 ハム」は「北東北 ハム」・ほかは続けて書く） */
  function bookLabel(area, plan) { return /^東北 /.test(plan.name) ? area + plan.name.slice(2) : area + plan.name; }
  /** そのエリアの合計だけの計画の数（計画の本の area_plan＝店ごとの計画が無く、エリアの合計だけがある商品・東北の進捗表・PO 2026-12-21）。無ければ 0 */
  function areaPlanOf(it, area) { var x = it && it.area_plan && area ? it.area_plan[area] : 0; return typeof x === 'number' && x > 0 ? x : 0; }
  /** そのエリアの原価・売価（計画の本の area_price＝エリアで値段が違う商品だけ・無いエリアは商品の値段・PO 2026-12-21） */
  function priceOf(it, area) {
    var p = it && it.area_price && area ? it.area_price[area] : null;
    var num = function (x) { return typeof x === 'number' ? x : null; };
    return { cost: p && num(p.cost) !== null ? p.cost : num(it.cost), price: p && num(p.price) !== null ? p.price : num(it.price) };
  }
  function daysBetween(a, b) { var out = []; for (var d = a; d <= b; d = addDays(d, 1)) out.push(d); return out; }

  // ---------- 店の引き当て（正の表 store_order.csv の store_order_lib.norm_name と同じ決まり＋冨→富） ----------
  var PREFIXES = ['jaファーマーズ', 'aコープ', 'a&coop', 'jaf', '新鮮ぐんま'];
  function normName(s) {
    var t = nfkc(s).toLowerCase().replace(/[\s　]+/g, '').replace(/[薮籔]/g, '藪').replace(/冨/g, '富');
    for (var i = 0; i < PREFIXES.length; i++) { var p = PREFIXES[i]; if (t.indexOf(p) === 0 && t.length > p.length) { t = t.slice(p.length); break; } }
    if (t.length > 1 && t.charAt(t.length - 1) === '店') t = t.slice(0, -1);
    return t;
  }
  function StoreIndex(stores) {
    var byName = new Map(); var byCode = new Map();
    stores.forEach(function (s) {
      byCode.set(String(s.code), s);
      [s.short, s.formal].concat(s.aliases || []).forEach(function (nm) { var k = normName(nm); if (k) byName.set(k, String(s.code)); });
    });
    var cache = new Map();
    function codeOf(name) {
      if (cache.has(name)) return cache.get(name);
      var k = normName(name); var hit = byName.get(k) || null;
      if (!hit && k.length >= 2) { // 短く書いた名前（店名の後ろの部分だけ など）は1店だけに当たるときだけ
        var hits = [];
        stores.forEach(function (s) {
          var names = [s.short, s.formal].concat(s.aliases || []);
          for (var i = 0; i < names.length; i++) { var nn = normName(names[i]); if (nn && (nn.indexOf(k) >= 0 || k.indexOf(nn) >= 0)) { hits.push(String(s.code)); break; } }
        });
        if (hits.length === 1) hit = hits[0];
      }
      cache.set(name, hit); return hit;
    }
    return { codeOf: codeOf, byCode: byCode };
  }

  // ---------- 実績のファイルを読む ----------
  function hashText(s) { var h = 2166136261 >>> 0; for (var i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619) >>> 0; } return ('0000000' + h.toString(16)).slice(-8); }
  function janText(v) {
    if (v == null) return '';
    if (typeof v === 'number') return String(Math.round(v));
    return nfkc(v).trim().replace(/\.0$/, '');
  }
  async function readActual(bytes, storeIndex) {
    var book;
    try { book = await Xlsx.openBook(bytes); } catch (e) { throw fail('Excel のファイル（xlsx）として開けません。'); }
    var g = Xlsx.gridOf(book);
    var v = function (r, c) { return g.value(r, c); };
    if (String(v(1, 1) || '').indexOf('単品別店舗別実績') < 0) throw fail('「単品別店舗別実績」の帳票ではありません。');
    var proc = nfkc(v(1, 5)); var m = /(\d{4})年(\d{1,2})月(\d{1,2})日(\d{1,2})時(\d{1,2})分/.exec(proc);
    var processed = m ? iso(m[1], m[2], m[3]) + 'T' + pad(Number(m[4])) + ':' + pad(Number(m[5])) : '';
    var h3 = nfkc(v(3, 1));
    m = /日付:(\d{4})年(\d{1,2})月(\d{1,2})日~(\d{4})年(\d{1,2})月(\d{1,2})日/.exec(h3);
    if (!m) throw fail('3行めの「日付」が読めません。');
    var from = iso(m[1], m[2], m[3]); var to = iso(m[4], m[5], m[6]);
    m = /単品指定:([^\]]*)/.exec(h3);
    var asked = m ? m[1].split('、').map(function (x) { return x.trim(); }).filter(Boolean) : null;
    m = /店舗指定:(.*?)\]/.exec(h3);
    var areas = null, shops = '';
    if (m) {
      var group = function (re) { var x = re.exec(m[1]); return x && x[1].indexOf('全て') < 0 ? x[1].split(',').map(function (y) { return y.trim(); }).filter(Boolean) : null; };
      areas = group(/グループ1:([^)]*)/);
      var g2 = group(/グループ2:([^)]*)/), areaNames = new Set(); (storeIndex.byCode || new Map()).forEach(function (s) { areaNames.add(s.area); });
      if (g2 && g2.length && g2.every(function (a) { return areaNames.has(a); })) areas = g2; // グループ2 でエリアを選んだ帳票（東北＝北東北・宮城・山形 など）は、そのエリアの分だけ
      var g3 = /店舗:([^)]*)/.exec(m[1]); if (g3 && g3[1].trim() && g3[1].indexOf('全て') < 0) shops = g3[1]; // 店を選んで取った帳票
    }
    var cols = [];
    for (var c = 1; c <= g.maxCol; c++) if (v(6, c) === '売上数量') cols.push({ name: String(v(5, c) || '').trim(), cq: c, ca: c + 1 });
    if (!cols.length) throw fail('6行めに「売上数量」の見出しがありません。');
    // 店舗指定のグループの名前が店のエリアの名前でない（「東北」「全て」など）ときは、列の店のエリアをその帳票のエリアにする（東北 3 エリア・2026-12-21・「全て」は 2026-12-23）
    if (storeIndex.byCode) {
      var known = new Set(); storeIndex.byCode.forEach(function (s) { known.add(s.area); });
      if (!areas || areas.some(function (a) { return !known.has(a); })) {
        var colAreas = [];
        cols.forEach(function (col) { var cd = col.name === '総合計' ? null : storeIndex.codeOf(col.name); var s = cd && storeIndex.byCode.get(cd); if (s && colAreas.indexOf(s.area) < 0) colAreas.push(s.area); });
        areas = colAreas; // 分かる店が1つも無い帳票は、どのエリアの分でもない（空のまま＝ほかの帳票の数を 0 で隠さない）
      }
      // 店を選んで取った帳票は使わない: 帳票に無い店を「売れていない（0）」と数えて、先に入っている正しい数を消してしまう（2026-12-23）。エリアの全部の店を選んだ物は使う
      if (shops) {
        var picked = new Set(); shops.split(',').forEach(function (x) { var cd = storeIndex.codeOf(x.replace(/^\s*\d+\s*:/, '').trim()); if (cd) picked.add(cd); });
        var lack = !areas; storeIndex.byCode.forEach(function (s, cd) { if (areas && areas.indexOf(s.area) >= 0 && !(s.closed && s.closed <= from) && !picked.has(cd)) lack = true; });
        if (lack) throw fail('店を選んで取った帳票です。入れるとほかの店が 0 になるので使いません。店舗は「全て」で取ってください。');
      }
    }
    var facts = []; var unmapped = new Set(); var names = {};
    for (var r = 8; r <= g.maxRow; r++) {
      var jan = janText(v(r, 1));
      if (!/^\d{8}(\d{5})?$/.test(jan)) continue;
      names[jan] = String(v(r, 2) || '');
      for (var k = 0; k < cols.length; k++) {
        var col = cols[k];
        if (col.name === '総合計') continue;
        var q = v(r, col.cq); var a = v(r, col.ca);
        if (q == null && a == null) continue;
        var code = storeIndex.codeOf(col.name);
        if (!code) { unmapped.add(col.name); continue; }
        facts.push([jan, code, Number(q) || 0, Number(a) || 0]);
      }
    }
    facts.sort(function (x, y) { return x[0] < y[0] ? -1 : x[0] > y[0] ? 1 : x[1] < y[1] ? -1 : x[1] > y[1] ? 1 : 0; });
    return { from: from, to: to, processed: processed, asked: asked, areas: areas, facts: facts, names: names,
      unmapped: Array.from(unmapped), hash: hashText(from + to + JSON.stringify(asked) + JSON.stringify(facts)) };
  }

  /** 窓口が縮めた実績（gzip）→ 読んだときの形。facts は、商品ごとに { j 商品・r 店の並びの番号 } と、店の並び s・数 q・金額 a（, でつなぎ、0 は空） */
  async function unpackRec(bytes) {
    var o = JSON.parse(await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'))).text());
    var f = o.facts, q = f.q.split(','), a = f.a.split(','), shops = f.s.map(function (x) { return x.split(','); }), out = [], n = 0;
    f.j.forEach(function (jan, i) { shops[f.r[i]].forEach(function (code) { out.push([jan, code, Number(q[n]), Number(a[n])]); n++; }); }); // Number('') は 0
    o.facts = out; return o;
  }

  // ---------- 入れた実績の束 ----------
  /** その帳票が、そのエリアの分を持つか（エリアを渡さない・エリアの決まっていない帳票は、どのエリアでも） */
  function coversArea(rec, area) { return !area || !rec.areas || rec.areas.indexOf(area) >= 0; }
  /** 窓口から読んだ帳票のエリアが空（0.6.1 までに「全て」で取って入れた物）なら、数のある店のエリアにする。空のままだと、どのエリアにも数えない */
  function fillAreas(recs, storeIndex) {
    recs.forEach(function (rec) {
      if (!rec || !Array.isArray(rec.areas) || rec.areas.length) return;
      var as = []; (rec.facts || []).forEach(function (f) { var s = storeIndex.byCode.get(String(f[1])); if (s && as.indexOf(s.area) < 0) as.push(s.area); });
      rec.areas = as;
    });
    return recs;
  }
  // rec = readActual の結果＋{ name, size, added（入れた時刻）}
  // olds: Map(JAN → [同じ商品の別の JAN]) ＝計画の本の商品の olds（旧JAN・PO 2026-12-21）。get は旧JAN の数も足して返す
  function Ledger(recs, olds, since) { this.recs = (recs || []).slice(); this.olds = olds || new Map(); this.since = since || {}; this._index(); }
  /** 計画の本の全部の商品 */
  function eachItem(book, fn) { (book && Array.isArray(book.plans) ? book.plans : []).forEach(function (p) { (p && Array.isArray(p.items) ? p.items : []).forEach(function (it) { if (it) fn(it); }); }); }
  /** 計画の本から、同じ商品の別の JAN（旧JAN）の表: JAN → [旧JAN] */
  function oldsOf(book) {
    var m = new Map(); eachItem(book, function (it) { if (Array.isArray(it.olds) && it.olds.length) m.set(String(it.jan), it.olds.map(String)); }); return m;
  }
  /** この1本が取り出した JAN（単品指定＋行のある JAN）。同じファイルを入れ直したとき、前に入れた分より増えたかを見る */
  function ownJans(rec) { var s = new Set(rec.asked || []); rec.facts.forEach(function (f) { s.add(f[0]); }); return Array.from(s); }
  // ---------- 覚える実績と、数える実績（0.6.5・PO 2026-12-23「前に入れた実績も自動で数えるように」） ----------
  // 窓口には、計画に無い商品も覚えておく。数えるのは、いまの計画の商品だけ（planView）。だから、後から計画に足した商品も、入れ直さずに数えられる。
  var KEEP_EXTRA = 300; // 計画に無い商品がこれより多い帳票は、計画の商品だけを覚える（1本の行は、計画の全商品と合わせても窓口の上限 6万行の内側）
  /** 計画の本の商品の JAN（旧JAN も） */
  function planJansOf(book) {
    var s = new Set(); eachItem(book, function (it) { s.add(it.jan); (Array.isArray(it.olds) ? it.olds : []).forEach(function (o) { s.add(String(o)); }); }); return s;
  }
  /** いまの計画の商品だけに絞った写し（元は変えない。元は src）。中身の印（hash）は読んだときの物のまま＝同じファイルは同じ印 */
  function planView(rec, jans) {
    var v = Object.assign({}, rec), last = '', on = false, more = false; v.src = rec;
    v.facts = rec.facts.filter(function (f) { if (f[0] !== last) { last = f[0]; on = jans.has(last); if (!on) more = true; } return on; }); // 行は JAN の順＝同じ JAN は続く
    if (rec.asked) { v.asked = rec.asked.filter(function (j) { return jans.has(j); }); if (v.asked.length < rec.asked.length) more = true; }
    v.more = more; // 計画に無い商品も覚えている1本か
    v.names = {}; Object.keys(rec.names || {}).forEach(function (j) { if (jans.has(j)) v.names[j] = rec.names[j]; });
    return v;
  }
  /** 窓口に覚える形: { rec, extra（計画に無い商品の数）, all（計画に無い商品も覚えるか） }。
   *  計画に無い商品は、0 の行を省く（商品と店ごとに1行は残す＝取り出した印。無い行は 0 と数えるので、数は変わらない） */
  function keepRec(rec, jans) {
    var isJan = function (j) { return /^\d{8}(\d{5})?$/.test(j); }, seen = new Set(), shops = new Set(), extra = new Set();
    var asked = rec.asked ? rec.asked.filter(isJan) : null; // 見出しが長いと、終わりが「（JAN）　他」になる。その1つは前の版と同じく落とす（見出しの印を、前に入れた帳票とそろえるため）
    var facts = rec.facts.filter(function (f) {
      if (jans.has(f[0])) { shops.add(f[1]); return true; }
      if (!f[2] && !f[3] && seen.has(f[0]) && shops.has(f[1])) return false;
      seen.add(f[0]); shops.add(f[1]); extra.add(f[0]); return true;
    });
    (asked || []).forEach(function (j) { if (!jans.has(j)) extra.add(j); });
    var full = Object.assign({}, rec, { asked: asked, facts: facts });
    if (extra.size <= KEEP_EXTRA) return { rec: full, extra: extra.size, all: true };
    var v = planView(Object.assign({}, rec, { asked: asked }), jans); delete v.src;
    return { rec: v, extra: extra.size, all: false };
  }
  /** 同じファイルが入っているとき、覚えている分に無い商品の数（0.6.4 までに入れた物は、計画の商品だけを覚えている） */
  function notKept(recs, rec) {
    var had = new Set(), hit = false; recs.forEach(function (x) { if (x.hash !== rec.hash) return; hit = true; ownJans(x.src || x).forEach(function (j) { had.add(j); }); });
    return hit ? ownJans(rec).filter(function (j) { return !had.has(j); }).length : 0;
  }
  // 見出しの「単品指定」に無い商品の行がある帳票（2026-12-17 本番: 見出しは 99 品・行は 288 品）は、見出しが取り出した商品の全部を表していない。
  // その帳票の商品＝見出しの商品＋行のある商品＋同じ見出しの帳票で1日でも行があった商品（同じ取り出し方なら同じ商品を取り出している）。
  function askedKey(rec) { return rec.asked ? rec.asked.join(',') : ''; }
  function extraOf(recs) {
    var extra = new Map(); // 見出しの印 → Map(JAN → 行があった帳票の、いちばん早い取り出しの時刻)
    var askedSets = new Map(); // 見出しの印 → Set(見出しの JAN)（同じ見出しは1回だけ作る）
    recs.forEach(function (rec) {
      if (!rec.asked || rec.from !== rec.to) return;
      var k = askedKey(rec);
      if (!askedSets.has(k)) askedSets.set(k, new Set(rec.asked));
      var a = askedSets.get(k); var s = null; var last = '';
      for (var i = 0; i < rec.facts.length; i++) {
        var j = rec.facts[i][0];
        if (j === last || a.has(j)) continue; // 行は JAN の順に並んでいる＝同じ JAN は続く
        last = j;
        if (!s) { if (!extra.has(k)) extra.set(k, new Map()); s = extra.get(k); }
        if (!s.has(j) || rec.processed < s.get(j)) s.set(j, rec.processed);
      }
    });
    return extra;
  }
  /** 後から計画に足した商品（計画の本の since＝足した時刻）を、この1本が取り出したか分からないか（0.6.6）。分からなければ 0 と数えず「届いていない」にする。
   *  ① 足す前に入れ、計画の商品だけを覚えた物（0.6.4 まで。0.6.5 からは計画に無い商品も覚える＝planView の more）＝行があっても落ちている
   *  ② 足す前に取り出した物で、同じ見出しのどの帳票にも、足す前はその商品の行が無い（first＝行があったいちばん早い取り出しの時刻）＝見出しは100品で切れるので、後から単品指定に足しても見出しが変わらない */
  var KEEP_ALL_FROM = '2026-12-23T14:55'; // 0.6.5 を出した時刻
  function unsure(rec, jan, since, first) {
    var from = since && since[jan]; if (!from) return false;
    var at = String(rec.added || '').replace(' ', 'T');
    if (at && at < from && !(rec.more && at >= KEEP_ALL_FROM)) return true;
    return rec.processed < from && !(first < from);
  }
  /** この1本が取り出した商品（JAN の一覧）。行が無い商品＝その日は売れていない（0）。
   *  own＝見出しか行にある商品・guess＝この1本には無く、同じ見出しのほかの日の帳票から見て、取り出したはずの商品 */
  function coveredJans(rec, extra, since) {
    var own = new Set(ownJans(rec)), guess = [], more = rec.asked && extra.get(askedKey(rec));
    if (more) more.forEach(function (first, j) { if (!own.has(j) && !unsure(rec, j, since, first)) guess.push(j); });
    return { own: Array.from(own), guess: guess };
  }
  Ledger.prototype._index = function () {
    var self = this;
    var byDay = new Map(); // 日 → Map(JAN → [rec…]（処理日時の新しい順）)＝エリアの違うファイルを両方使う（東北と北関東を別に取り出す・PO 2026-12-21）
    var rowsBy = new Map(), seen = new Set(), last = new Map(), areaDays = {}; // 日 → Map(店 → [数の行の数, 売れた商品の数])・1度でも数のある店・エリアの帳票のある日の数
    var usable = this.recs.filter(function (x) { return x.from === x.to; })
      .sort(function (a, b) { return a.processed < b.processed ? -1 : a.processed > b.processed ? 1 : ((a.added || '') < (b.added || '') ? -1 : (a.added || '') > (b.added || '') ? 1 : 0); });
    var extra = extraOf(usable);
    usable.forEach(function (rec) {
      var cnt = new Map();
      rec.facts.forEach(function (f) { var n = cnt.get(f[1]); if (!n) cnt.set(f[1], n = [0, 0]); n[0]++; if (f[2] > 0) { n[1]++; if (rec.from > (last.get(f[1]) || '')) last.set(f[1], rec.from); } });
      if (!rowsBy.has(rec.from)) rowsBy.set(rec.from, new Map());
      var rb = rowsBy.get(rec.from); cnt.forEach(function (n, c) { seen.add(c); var o = rb.get(c) || [0, 0]; rb.set(c, [Math.max(n[0], o[0]), Math.max(n[1], o[1])]); }); // 同じ日に2本あるときは、多いほう
      var jans = coveredJans(rec, extra, self.since);
      if (!byDay.has(rec.from)) byDay.set(rec.from, new Map());
      var bd = byDay.get(rec.from);
      // 見出しか行にある1本を先に、はずだけの1本（0 と数える）はその後ろに並べる: 1日分を何本かに分けて取ると、後の1本の「はず」の 0 が、先の1本の数を消していた（もち米 12/24・2026-12-25）
      var listOf = function (j) { var l = bd.get(j); if (!l) { bd.set(j, l = []); l.own = 0; } return l; };
      jans.own.forEach(function (j) { var l = listOf(j); l.unshift(rec); l.own++; });
      jans.guess.forEach(function (j) { var l = listOf(j); l.splice(l.own, 0, rec); });
    });
    this.rowsBy = rowsBy; this.seen = seen; this.last = last; // last＝店 → 1つでも売れた、いちばん新しい日
    this.areaDays = areaDays;
    this.byDay = byDay; this.extra = extra; this.byRec = new Map(); // byRec は rowsOf が作る
  };
  /** この1本の JAN → Map(店 → [数, 金])。引かれたときに作る（入れ直して使わなくなった帳票の分は作らない・0.6.8） */
  Ledger.prototype.rowsOf = function (rec) {
    var m = this.byRec.get(rec); if (m) return m; this.byRec.set(rec, m = new Map());
    rec.facts.forEach(function (f) { var s = m.get(f[0]); if (!s) m.set(f[0], s = new Map()); var p = s.get(f[1]); if (p) { p[0] += f[2]; p[1] += f[3]; } else s.set(f[1], [f[2], f[3]]); });
    return m;
  };
  /** その日×商品×店の [数, 金]。まだ入っていなければ null（入っていて行が無い＝売れていない＝[0,0]）。
   *  同じ商品の別の JAN（旧JAN）があれば、その数も足す（入っている JAN だけ・どれも入っていなければ null） */
  Ledger.prototype.get = function (date, jan, code, areaOfCode) {
    var got = this.raw(date, jan, code, areaOfCode);
    var olds = this.olds.get(jan); if (!olds) return got;
    for (var i = 0; i < olds.length; i++) { var x = this.raw(date, olds[i], code, areaOfCode); if (x) got = got ? [got[0] + x[0], got[1] + x[1]] : [x[0], x[1]]; }
    return got;
  };
  /** 1つの JAN だけの [数, 金]（旧JAN を足さない） */
  Ledger.prototype.raw = function (date, jan, code, areaOfCode) {
    var rec = this.recFor(date, jan, areaOfCode); if (!rec) return null;
    var m = this.rowsOf(rec).get(jan); if (!m) return [0, 0];
    return m.get(code) || [0, 0];
  };
  /** その日×商品で、そのエリアを含むファイルのうち処理日時のいちばん新しい物（エリアを渡さなければ、どのエリアでも） */
  Ledger.prototype.recFor = function (date, jan, area) {
    var bd = this.byDay.get(date); var l = bd ? bd.get(jan) : null; if (!l) return null;
    for (var i = 0; i < l.length; i++) if (coversArea(l[i], area)) return l[i];
    return null;
  };
  /** その日×商品の実績が、そのエリアの分で入っているか（エリアを渡さなければ、どのエリアでも） */
  Ledger.prototype.has = function (date, jan, area) { return !!this.recFor(date, jan, area); };
  /** その日に、そのエリアを含む実績が1本でも入っているか */
  Ledger.prototype.hasDay = function (date, area) {
    var bd = this.byDay.get(date); if (!bd) return false; if (!area) return true;
    var hit = false; bd.forEach(function (l) { if (!hit) for (var i = 0; i < l.length; i++) if (coversArea(l[i], area)) { hit = true; break; } });
    return hit;
  };
  /** その日の、店ごとの [数の行の数, 売れた商品の数]（どの商品でも） */
  Ledger.prototype.storeRows = function (date) { return this.rowsBy.get(date) || new Map(); };
  /** 実績にどの年も1度も出てこない店か。エリアの帳票が 10 日分に満たないうちは分からない（false） */
  Ledger.prototype.unseen = function (code, area) {
    if (this.seen.has(code)) return false; var self = this;
    if (this.areaDays[area] === undefined) this.areaDays[area] = Array.from(this.byDay.keys()).filter(function (d) { return self.hasDay(d, area); }).length;
    return this.areaDays[area] >= 10;
  };
  /** この1本が取り出した JAN の集まり（行が無い商品＝その日は売れていない も入る） */
  Ledger.prototype.jansOf = function (rec) { var c = coveredJans(rec, this.extra, this.since); return new Set(c.own.concat(c.guess)); };
  /** 商品（計画の本の1行）が、その JAN の集まりに入っているか。旧JAN で入っていても、その商品が入っている */
  function takenBy(it, jans) { return jans.has(it.jan) || (it.olds || []).some(function (o) { return jans.has(o); }); }
  Ledger.prototype.dates = function () { return Array.from(this.byDay.keys()).sort(); };
  /** 計画の年の分か前年の分か（0＝今年・1＝前年・null＝使わない）。年明けの 1/1〜1/7 は、前の年末の続き（PO 2026-12-25） */
  function yearsAgo(date, planYear) {
    var y = Number(date.slice(0, 4)), d = date.slice(5);
    if (d < '07-01') { if (d > '01-07') return null; y--; }
    return planYear === y ? 0 : planYear === y + 1 ? 1 : null;
  }
  /** 入れる前に、この1本がどう扱われるかを決める（画面の行に出す字）。 */
  Ledger.prototype.classify = function (rec, planYear) {
    var ago = planYear ? yearsAgo(rec.from, planYear) : 0;
    if (rec.from !== rec.to) return { state: '使わない', note: md(rec.from) + '〜' + md(rec.to) + ' の合計（2日以上）は日ごとに分けられません。1日ずつ取ってください。' };
    if (ago === null) return { state: '使わない', note: rec.from.slice(0, 4) + '年' + md(rec.from) + ' の実績です（' + planYear + '年と前年の年末、その年明けの 1/1〜1/7 だけ使います）。' };
    var sames = this.recs.filter(function (x) { return x.hash === rec.hash; });
    if (sames.length) { // 同じファイル: 前に入れたときより数える商品が増えた（計画の本に旧JAN を足した など）なら、増えた商品の分を足す
      var had = new Set(); sames.forEach(function (x) { ownJans(x).forEach(function (j) { had.add(j); }); });
      var more = ownJans(rec).filter(function (j) { return !had.has(j); });
      if (!more.length) return { state: '同じ', note: '同じ中身がもう入っています（' + sames[0].name + '）。' };
      return { state: '入れ替えた', note: md(rec.from) + (ago ? '（前年）' : '') + '：前に入れたときは数えなかった ' + more.length + '品を足します。' };
    }
    var bd = this.byDay.get(rec.from);
    var jans = coveredJans(rec, extraOf(this.recs.concat([rec])), this.since);
    var older = 0, newer = 0;
    var meets = function (o) { return !o.areas || !rec.areas || o.areas.some(function (a) { return rec.areas.indexOf(a) >= 0; }); }; // エリアが重なる（東北だけの実績は北関東の実績を入れ替えない）
    var versus = function (guess) { return function (j) { // いま使っている1本と比べる（はずだけの1本は、見出しか行にある1本に負ける）
      var l = bd.get(j) || [], i = l.findIndex(meets); if (i < 0) return;
      var was = i >= l.own; if (guess && !was) return; if ((was && !guess) || l[i].processed <= rec.processed) older++; else newer++;
    }; };
    if (bd) { jans.own.forEach(versus(false)); jans.guess.forEach(versus(true)); }
    var day = md(rec.from) + (ago ? '（前年）' : '');
    if (newer && !older) return { state: '古い', note: day + '：同じ日に処理日時の新しい実績があるので、そちらを使います（' + newer + '品）。' };
    if (older) return { state: '入れ替えた', note: day + '：' + older + '品を処理日時の新しいこの数に入れ替えます' + (newer ? '（' + newer + '品は前の方が新しいのでそのまま）' : '') + '。' };
    return { state: '入れた', note: day + '：' + (jans.own.length + jans.guess.length) + '品・' + new Set(rec.facts.map(function (f) { return f[1]; })).size + '店' };
  };

  // ---------- 店舗間移動（PO 2026-12-22） ----------
  // 納品の1件は [納品日, 数]。移動の1件は [移動日, ±数, 移動の番号]＝3つめがある物が移動
  /** 計画（移動があれば移動後）の数 */
  function planOf(it, code) { return ((it.deliv && it.deliv[code]) || []).reduce(function (s, x) { return s + x[1]; }, 0); }
  /** 元の計画（移動の前）の数 */
  function planBefore(it, code) { return ((it.deliv && it.deliv[code]) || []).reduce(function (s, x) { return s + (x[2] ? 0 : x[1]); }, 0); }
  /** 商品がそのエリアで店の計画を持つか（エリアの合計だけの計画の商品は、店の間で動かせない） */
  function movable(it, area) { return !areaPlanOf(it, area); }
  /** 移動1件を、いまの計画の本に当てられるか。だめなら理由・よければ '' */
  function moveTrouble(book, m) {
    var p = book.plans.find(function (x) { return x.id === m.plan; }); if (!p) return 'この商品群が計画の本にありません';
    var it = p.items.find(function (x) { return x.jan === m.jan; }); if (!it) return 'この商品が計画の本にありません';
    var by = function (c) { return book.stores.find(function (s) { return String(s.code) === String(c); }); };
    var a = by(m.from), b = by(m.to); if (!a || !b) return 'この店が計画の本にありません';
    if (a === b) return '移動元と移動先が同じ店です';
    if (!movable(it, a.area)) return 'この商品はエリアの合計だけの計画です';
    if (!(Number.isInteger(m.qty) && m.qty > 0)) return '数が正しくありません';
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(m.date))) return '移動日が正しくありません';
    return '';
  }
  /** その商品群を売っている日か（移動日に選べる日＝窓口の moveFrom_ と同じ） */
  function onSale(p, year, date) { var dec1 = year + '-12-01'; return date >= (p.first_delivery && p.first_delivery < dec1 ? p.first_delivery : dec1) && date <= (p.sell_end || year + '-12-31'); }
  /** 動かした商品が、移動先の店のエリアで入る所 → { plan, item, area }（PO 2026-12-23「エリアを跨いでも」・0.6.7）。元の計画の本で決める・窓口の landOf_ と同じ決まり。
   *  ① 同じエリア、または同じ商品群がそのエリアにもこの商品を持つ → 同じ商品群  ② 別の商品群が、そのエリアにこの商品（旧JAN も同じ商品）を持ち、移動日に売っている → その商品群（例 精肉の年末小物〈首都圏〉→ 年末商品〈北関東〉）
   *  ③ どちらも無い → 同じ商品群に、移動先の店だけを足す */
  function landOf(book, m) {
    var p = book.plans.find(function (x) { return x.id === m.plan; }), it = p && p.items.find(function (x) { return x.jan === m.jan; }); if (!it) return null;
    var area = function (c) { var s = book.stores.find(function (x) { return String(x.code) === String(c); }); return s ? s.area : ''; }, a = area(m.from), b = area(m.to);
    var here = { plan: p, item: it, area: b }, js = [it.jan].concat(it.olds || []).map(String); if (a === b || (it.areas || []).indexOf(b) >= 0) return here;
    for (var i = 0; i < book.plans.length; i++) {
      var q = book.plans[i]; if (q === p || !onSale(q, book.year, m.date)) continue;
      var x = q.items.find(function (y) { return (y.areas || []).indexOf(b) >= 0 && [y.jan].concat(y.olds || []).some(function (j) { return js.indexOf(String(j)) >= 0; }); });
      if (x) return { plan: q, item: x, area: b };
    }
    return here;
  }
  /** 戻しの数を、残っている元の移動のどれに当てるか（同じ数の物 → 足りる物のうち新しい物 → 新しい順）→ [{ move, take }] */
  function takeBack(rows, qty) {
    var out = rows.map(function (r) { return { move: r.move, take: 0 }; }), hit = -1, left = qty;
    rows.forEach(function (r, i) { if (r.rest > qty) hit = i; }); rows.forEach(function (r, i) { if (r.rest === qty) hit = i; });
    if (hit >= 0) { out[hit].take = qty; return out; }
    for (var i = rows.length - 1; i >= 0; i--) { out[i].take = Math.min(rows[i].rest, left); left -= out[i].take; }
    return out;
  }
  /** 逆向きの移動を見つける（0.9.0・PO 2026-12-29「訂正なのか本当に差し戻しなのか」）。moves の並び＝入れた順に見て、同じ商品・同じ2店の、逆向きの分がまだ残っている所へ入れた物。日は問わない。
   *  → { rest: Map(2店 → 残っている移動), found: Map(移動の番号 → 元の移動と当てた数 [{ move, take }])＝「本当に戻した」の印が無い物だけ }。窓口の backLeft_ と同じ決まり */
  function backWalk(book, moves) {
    var rest = new Map(), found = new Map();
    (book ? moves || [] : []).forEach(function (m) {
      if (moveTrouble(book, m)) return;
      var k = pairOf(m), list = rest.get(k) || [], opp = oppOf(list, m), left = m.qty, l = landOf(book, m);
      if (opp.length) {
        var t = takeBack(opp, m.qty); if (!m.back) found.set(m.id, t);
        t.forEach(function (x, i) { opp[i].rest -= x.take; left -= x.take; }); list = list.filter(function (r) { return r.rest > 0; });
      }
      if (left > 0) list.push({ move: m, rest: left, land: l.plan.id + '|' + l.item.jan });
      rest.set(k, list);
    });
    return { rest: rest, found: found };
  }
  function pairOf(m) { var a = String(m.from), b = String(m.to); return a < b ? a + '|' + b : b + '|' + a; }
  function oppOf(list, m) { return list.filter(function (r) { return String(r.move.from) === String(m.to) && String(r.move.to) === String(m.from) && r.land === m.plan + '|' + m.jan; }); }
  /** これから入れる移動 n と逆向きの、残っている元の移動 → [{ move, take }]（無ければ空） */
  function backMoves(book, moves, n) { var opp = oppOf(backWalk(book, moves).rest.get(pairOf(n)) || [], n); return opp.length ? takeBack(opp, n.qty) : []; }
  /** 入れてある移動のうち、逆向きで、まだ確かめていない物 → Map(移動の番号 → [{ move, take }]) */
  function turnedMoves(book, moves) { return backWalk(book, moves).found; }
  /** 移動を当てた計画の本 → { book, bad: [{ move, why }], over: [{ plan, jan, code, plan_qty }], lands: Map(移動の番号 → { plan, jan, area }＝着いた所) }。元の本は変えない。移動が無ければ同じ本のまま（出力は1字も変わらない）。
   *  移動先が商品群の店に無ければ、店の並びの順の所へ足す。移動の無い商品群・商品は元の物のまま（同じ物＝覚えた数を使い回せる） */
  function applyMoves(book, moves) {
    var bad = [], ok = [];
    (book ? moves || [] : []).forEach(function (m) { var why = moveTrouble(book, m); if (why) bad.push({ move: m, why: why }); else ok.push(m); });
    var lands = new Map(); if (!ok.length) return { book: book, bad: bad, over: [], lands: lands };
    var order = new Map(book.stores.map(function (s) { return [String(s.code), s.order]; }));
    var plans = new Map(), items = new Map(); // 計画の無い店も全店を表に出している（0.6.3）＝移動で入っても、それまで出ていた売れた数は変えない
    var areaBy = new Map(book.stores.map(function (s) { return [String(s.code), s.area]; }));
    /** 書き換えてよい写し（商品群と商品）。元の本の物は変えない */
    var open = function (src, jan) {
      var p = plans.get(src.id); if (!p) { p = Object.assign({}, src, { items: src.items.slice(), stores: src.stores.slice() }); plans.set(src.id, p); }
      var key = src.id + '|' + jan, it = items.get(key);
      if (!it) {
        var i = p.items.findIndex(function (x) { return x.jan === jan; });
        it = p.items[i] = Object.assign({}, p.items[i], { deliv: Object.assign({}, p.items[i].deliv), blank: Object.assign({}, p.items[i].blank), moves: [] });
        items.set(key, it);
      }
      return { p: p, it: it };
    };
    var addStore = function (src, p, c) {
      if (p.stores.some(function (x) { return String(x) === c; })) return;
      var a = areaBy.get(c); // 元の商品群が扱っていないエリア＝移した店だけを出す（storesOf）
      if (!src.items.some(function (x) { return (x.areas || []).indexOf(a) >= 0; }) && !src.stores.some(function (x) { return areaBy.get(String(x)) === a; }) && (p.moveAreas || []).indexOf(a) < 0) p.moveAreas = (p.moveAreas || []).concat([a]);
      var at = p.stores.findIndex(function (x) { return order.get(String(x)) > order.get(c); });
      p.stores.splice(at < 0 ? p.stores.length : at, 0, c);
    };
    ok.forEach(function (m) {
      var src = book.plans.find(function (x) { return x.id === m.plan; }), l = landOf(book, m), from = String(m.from), to = String(m.to);
      var o = open(src, m.jan), n = open(l.plan, l.item.jan); lands.set(m.id, { plan: l.plan.id, jan: l.item.jan, area: l.area });
      o.it.moves.push(m); if (n.it !== o.it) n.it.moves.push(m);
      o.it.deliv[from] = (o.it.deliv[from] || []).concat([[m.date, -m.qty, m.id]]); addStore(src, o.p, from);
      if (areaPlanOf(n.it, l.area)) { n.it.area_plan = Object.assign({}, n.it.area_plan); n.it.area_plan[l.area] += m.qty; return; } // 着いたエリアは、この商品がエリアの合計だけの計画＝その合計に足す
      n.it.deliv[to] = (n.it.deliv[to] || []).concat([[m.date, m.qty, m.id]]);
      if (n.it.blank[to]) { delete n.it.blank[to]; (n.it.fromMove = n.it.fromMove || {})[to] = true; } // 扱いの無かった店にも入る（それまで数えていない＝移動日から数える）
      addStore(l.plan, n.p, to);
    });
    var over = [];
    items.forEach(function (it, key) { Object.keys(it.deliv).forEach(function (c) { var n = planOf(it, c); if (n < 0) over.push({ plan: key.split('|').slice(0, -1).join('|'), jan: it.jan, code: c, plan_qty: n }); }); });
    return { book: Object.assign({}, book, { plans: book.plans.map(function (p) { return plans.get(p.id) || p; }) }), bad: bad, over: over, lands: lands };
  }
  /** 数え始めの日（この店に初めて納める日）。null＝初めから数える（納品日の無い計画・計画の無い店）。
   *  移動: 持ち出しは見ない。元の計画に納品日が無ければ初めからのまま。元の計画が無く移動だけで入った店は移動日から＝ただし、その前に売れた数があれば初めから（出ていた数を消さない）。
   *  soldTo(日)＝その日より前に売れた数があるか */
  function countFrom(dl, soldTo) {
    var first = null, moved = null, own = false;
    dl.forEach(function (x) {
      if (!x[2]) own = true; else if (x[1] < 0) return;
      if (!x[0]) return;
      if (x[2]) { if (!moved || x[0] < moved) moved = x[0]; } else if (!first || x[0] < first) first = x[0];
    });
    if (!moved) return first;
    if (own) return first && moved < first ? moved : first;
    return soldTo(moved) ? null : moved;
  }
  /** その店×商品の数え始めの日 */
  function cellFrom(ledger, it, code, area, begin) {
    return countFrom((it.deliv && it.deliv[code]) || [], function (to) { return !(it.fromMove && it.fromMove[code]) && soldBefore(ledger, it.jan, code, area, begin, to); });
  }
  /** 始まりの日から to の前の日までに、売れた数があるか */
  function soldBefore(ledger, jan, code, area, begin, to) {
    for (var d = begin; d < to; d = addDays(d, 1)) { var got = ledger.get(d, jan, code, area); if (got && got[0]) return true; }
    return false;
  }

  // ---------- 表を作る ----------
  function emptyNode(label, n) { return { label: label, plan: 0, lyPlan: 0, neg: 0, left: 0, q: new Array(n).fill(0), lyq: new Array(n).fill(0), lyS: 0, lySHas: false, children: [] }; }
  /** 店1つ×商品1つの数え方（画面と2つの形の Excel で、数えるのはここだけ・0.6.8）。cols＝列ごとの日・asOf＝今年の実績がある最後の日。
   *  今年も前年も、数え始めの日（cellFrom＝その店のその商品の最初の納品日・PO 2026-12-23）から。まとめの列の途中までしか今年の実績が無いときは、前年もその日まで（PO 12/22）。先の列は前年の全部の日。
   *  → { q・a 列ごとの売れた数と金額（届いた日が無い列は null）, sold 売れた日があるか, miss 届いていない日, ly 列ごとの前年の数（行の無い列は null）, lyAny 前年の行が1日でもあるか, lyS 前年同日＝asOf までの前年の数（行が無ければ null・PO 12/17）, lyAll 前年の、売り終わりまでの全部の数（今年がどこまで入っていても同じ） } */
  function countCell(ledger, it, code, area, cols, asOf, begin) {
    var none = function () { return new Array(cols.length).fill(null); }, first = cellFrom(ledger, it, code, area, begin);
    var c = { q: none(), a: none(), sold: false, miss: [], ly: none(), lyAny: false, lyS: null, lyAll: 0 };
    cols.forEach(function (ds, i) {
      var ahead = !asOf || ds[0] > asOf;
      ds.forEach(function (d) {
        var on = !first || d >= first, past = !!asOf && d <= asOf;
        if (on && past) { var got = ledger.get(d, it.jan, code, area); if (!got) c.miss.push(d); else { c.q[i] += got[0]; c.a[i] += got[1]; if (got[0]) c.sold = true; } }
        var ly = ledger.get(lastYear(d), it.jan, code, area); if (!ly) return; c.lyAny = true; if (!on) return; c.lyAll += ly[0];
        if (past || ahead) c.ly[i] += ly[0];
        if (past) c.lyS += ly[0];
      });
    });
    return c;
  }
  function addInto(dst, src) {
    dst.plan += src.plan; dst.lyPlan += src.lyPlan; dst.neg += src.neg; dst.left += src.left;
    dst.lyS += src.lyS; if (src.lySHas) dst.lySHas = true;
    for (var i = 0; i < dst.q.length; i++) {
      dst.q[i] += src.q[i]; dst.lyq[i] += src.lyq[i];
    }
  }
  /**
   * opts: { area: 1つのエリア（無ければ商品群の全部のエリア）, start: 日ごとの列の始まり（YYYY-MM-DD・無ければ標準の始まり） }
   * 返す: { cols:[[日…]], nb（まとめの列の数 0〜2）, asOf, cats, areas, total, counts（商品|店 → countCell の結果。閉店・取扱なしの所は無い） }
   *   cats[].children＝商品（その children＝店）／areas[].children＝店
   *   node.q[i]＝列 i の売れた数。消化率の分母＝納品数の合計（plan＝在庫とみなす・見本と同じ）。neg＝残数がマイナスの商品×店の数。
   *   left＝送り込みの残り（PO 2026-12-22）: 店ごと・商品ごとに、計画より売れていない分だけの和（計画を超えて売れた店の分と差し引きしない・まだ納めていない分も入る＝残数と同じ数え方）。
   *     エリアの合計だけの計画の商品（東北）は、エリアで 計画 − 売れた数（マイナスは 0）。Excel の計の行の「送り込みの残り」と同じ数。
   *   前年の消化率＝前年の計画がある商品×店だけの 前年累計÷前年計画（lyq・lyPlan・前年の見本と同じ）。
   *   前年同日（lyS・lySHas）＝計画か今年の売れた数がある商品×店の、asOf までの前年の同じ月日の和（Excel の「前年同日 売れた数」の列と同じ数）。
   *   lyMissDays＝今年の実績はあるのに、前年の同じ月日にこの商品群の実績が無い日（asOf まで）。
   */
  /** 標準の日の列の始まり（PO 2026-12-15）: 年末の物（12/26 以降まで売る）＝23日までを、クリスマスの物（12/21〜12/25 に売り終わる）＝20日までを、まとめの列にする。
   *  初回の納品がそれより後なら初回の納品から。11月から売る物も、12/1 より前（11月の分）は別の1列 */
  function defaultStart(plan, year) {
    var end = plan.sell_end || (year + '-12-31');
    var first = plan.first_delivery || (year + '-12-01');
    var dec1 = year + '-12-01';
    var s = first < dec1 ? dec1 : first;
    var cut = end > year + '-12-25' ? year + '-12-24' : (end >= year + '-12-21' ? year + '-12-21' : null);
    if (cut && cut > s) s = cut;
    return s > end ? end : s;
  }
  /** 表に出す店＝その商品群のエリアの全店（PO 2026-12-23「計画の有無にかかわらず、全店を表示」・店の並びの順）。
   *  出さない店 gone＝計画が無く、閉店した店（売れた数が届いたら、閉店の印があっても出す＝計から黙って落とさない・0.6.4）か、実績にどの年も1度も出てこない店（エリアの帳票が 10 日分以上あるときだけ見分ける）。
   *  noPlan＝この商品群の計画が1つも無い店（エリアの合計の計画だけの商品群は、店の計画が無いのがふつう＝入れない）。
   *  moveAreas＝この商品群をもともと扱っていないエリア（よそのエリアから店舗間移動で入った・0.6.7）: 移した店だけを出し、ほかの店を「計画が無い」と言わない */
  function storesOf(planBook, plan, ledger, area, begin) {
    var planned = new Set(), areas = new Set(), byArea = new Set(), has = new Set(plan.stores.map(String)), only = new Set(plan.moveAreas || []);
    planBook.stores.forEach(function (s) { if (has.has(String(s.code))) areas.add(s.area); });
    plan.items.forEach(function (it) {
      (it.areas || []).forEach(function (a) { areas.add(a); });
      Object.keys(it.deliv || {}).forEach(function (c) { if (planOf(it, c) > 0) planned.add(c); });
      Object.keys(it.area_plan || {}).forEach(function (a) { if (areaPlanOf(it, a) > 0) byArea.add(a); });
    });
    var out = { codes: [], noPlan: [], gone: [] };
    planBook.stores.filter(function (s) { return areas.has(s.area) && (!area || s.area === area); })
      .sort(function (a, b) { return a.order - b.order; }).forEach(function (s) {
        var code = String(s.code); if (only.has(s.area)) { if (has.has(code)) out.codes.push(code); return; }
        if (!planned.has(code) && ((s.closed && s.closed <= begin && !((ledger.last.get(code) || '') >= begin)) || ledger.unseen(code, s.area))) { out.gone.push(code); return; }
        out.codes.push(code); if (!planned.has(code) && !byArea.has(s.area)) out.noPlan.push(code);
      });
    return out;
  }
  /** 実績が届いていない店と日: その日、エリアのほかの店はふつうに売れているのに、その店はどの商品の行も1つも無い。
   *  帳票は、その日に1つも売れなかった店の列を出さない。だから、その店がふつうなら売る商品の数（エリアの店の真ん中 × その店のふだんの割合）が
   *  6 未満の日は、売れなかっただけかもしれないので言わない（行の数で数えると、0 の行も数えて小さい店を誤って出す・0.6.4）。1度も行の無い店は全部の日を出す → [{ code, days }] */
  function silentStores(planBook, ledger, codes, days) {
    var by = new Map(planBook.stores.map(function (s) { return [String(s.code), s]; })), groups = new Map(), out = [];
    codes.forEach(function (c) { var a = by.get(c).area; if (!groups.has(a)) groups.set(a, []); groups.get(a).push(c); });
    groups.forEach(function (list, a) {
      var sold = {}, came = {}, eligible = [];
      days.forEach(function (d) {
        if (!ledger.hasDay(d, a)) return; var rows = ledger.storeRows(d);
        var ns = list.map(function (c) { return (rows.get(c) || [0, 0])[1]; }).sort(function (x, y) { return x - y; }), mid = ns[Math.floor(ns.length / 2)];
        list.forEach(function (c) { if (rows.get(c)) came[c] = true; });
        if (mid < 5) return; eligible.push([d, mid, rows]); list.forEach(function (c) { sold[c] = (sold[c] || 0) + (rows.get(c) || [0, 0])[1]; });
      });
      var all = eligible.reduce(function (t, e) { return t + e[1]; }, 0);
      list.forEach(function (c) {
        var cl = by.get(c).closed, miss = eligible.filter(function (e) { return !e[2].get(c) && !(cl && cl <= e[0]) && (!came[c] || sold[c] / all * e[1] >= 6); }).map(function (e) { return e[0]; });
        if (miss.length) out.push({ code: c, days: miss });
      });
    });
    return out;
  }
  function buildView(planBook, plan, ledger, opts) {
    opts = opts || {};
    var stores = new Map(planBook.stores.map(function (s) { return [String(s.code), s]; }));
    var year = planBook.year;
    // 表の始まり＝選んだ日（12月の任意の日・無ければ標準の始まり）。初回の納品〜前の日は、月ごとに1列にまとめる（見本の「18-23」・11月の分と12月1日〜の分は別の列）。
    var end = plan.sell_end || (year + '-12-31');
    var first = plan.first_delivery || (year + '-12-01');
    var dec1 = year + '-12-01';
    var start = opts.start && opts.start >= dec1 && opts.start <= end ? opts.start : defaultStart(plan, year);
    var begin = start < first ? start : first;
    var days = daysBetween(start, end);
    var bcols = []; // まとめの列（無いこともある）
    if (start > begin) daysBetween(begin, addDays(start, -1)).forEach(function (d) { var c = bcols[bcols.length - 1]; if (c && c[0].slice(0, 7) === d.slice(0, 7)) c.push(d); else bcols.push([d]); });
    var nb = bcols.length; // まとめの列の数（0〜2）
    var cols = bcols.concat(days.map(function (d) { return [d]; }));
    var n = cols.length;
    var shown = storesOf(planBook, plan, ledger, opts.area, begin), codes = shown.codes, noPlan = new Set(shown.noPlan);
    var janSet = plan.items.map(function (it) { return it.jan; });
    var areaKey = opts.area || null; // 1つのエリアの表＝そのエリアを含む実績だけを見る（東北と北関東を別に取り出す・PO 2026-12-21）
    var areaList = []; codes.forEach(function (c) { var a = stores.get(c).area; if (areaList.indexOf(a) < 0) areaList.push(a); });
    // 全部の表は、商品群の店のエリアを含む実績だけを見る（東北の帳票の日で、首都圏・北関東の店を「未」にしない）
    var hasIn = function (d, j) { return areaKey ? ledger.has(d, j, areaKey) : areaList.some(function (a) { return ledger.has(d, j, a); }); };
    var planHasAt = function (d) { return janSet.some(function (j) { return hasIn(d, j); }); };
    var asOf = null; // 今年の実績がある最後の日（この商品群の商品で）
    ledger.dates().forEach(function (d) { if (d >= begin && d <= end && planHasAt(d)) asOf = d; });
    var ly = plan.lastyear && plan.lastyear.plan ? plan.lastyear.plan : {};
    var total = emptyNode('合計', n), counts = new Map();
    var catMap = new Map(); plan.categories.forEach(function (c) { catMap.set(c, emptyNode(c, n)); });
    var storeMap = new Map();
    codes.forEach(function (c) { var s = stores.get(c); var nd = emptyNode(s.short, n); nd.code = c; nd.area = s.area; storeMap.set(c, nd); });
    var lacks = []; // 実績が足りない商品と、その日（ほかの商品の実績は入っているのに、この商品が無い日が1日でもある物。日は、どの商品も入っていない日も足した全部）: [{ it, days }]
    var notAsked = []; // 取り出しに入っていない商品（その日の実績は入っているのに、この商品が無い日が1日でも）
    var missDays = {}; // まだ1本も入っていない日（数えるはずの日のうち）
    var codeSet = new Set(codes);
    var apNodes = new Map(); var areaPlanNode = function (a) { if (!apNodes.has(a)) apNodes.set(a, emptyNode('', n)); return apNodes.get(a); };
    var only = plan.moveAreas || []; // 店舗間移動だけで出たエリア＝動かした商品だけを数える（Excel に載る商品と同じ・0.6.7）
    plan.items.forEach(function (it) {
      var notHere = only.length ? only.filter(function (a) { return !Object.keys(it.deliv || {}).some(function (c) { var s = stores.get(c); return s && s.area === a; }); }) : only;
      var askMiss = null, noDay = new Set(); var apSold = {}; // エリアの合計だけの計画の店の、売れた数（エリアごと）
      var itemNode = emptyNode(it.name, n); itemNode.item = it;
      var lyRow = ly[it.jan] || {};
      // 数えるのは Excel の本に載る商品だけ（そのエリアに納める商品）＝見出しの消化率と、表の全計が必ず同じ数（0.7.0。前は、ほかのエリアだけの計画の商品がここで売れると、見出しにだけ足していた）
      var home = {}; (it.areas || []).forEach(function (a) { home[a] = true; }); Object.keys(it.deliv || {}).forEach(function (c) { if (codeSet.has(c)) home[stores.get(c).area] = true; });
      codes.forEach(function (code) {
        if ((it.blank && it.blank[code]) || (notHere.length && notHere.indexOf(stores.get(code).area) >= 0)) return; // 閉店・取扱なし＝空ける
        var area = stores.get(code).area; if (!home[area]) return;
        var planQ = planOf(it, code);
        var lyPlan = lyRow[code] || 0;
        var ap = !planQ && areaPlanOf(it, area) > 0; // 店の計画が無く、エリアの合計の計画だけがある
        var cell = emptyNode('', n), c = countCell(ledger, it, code, area, cols, asOf, begin); counts.set(it.jan + '|' + code, c);
        if (planQ || ap) c.miss.forEach(function (d) { if (ledger.hasDay(d, area)) (askMiss = askMiss || new Set()).add(d); else { missDays[d] = 1; noDay.add(d); } }); // 届いていない日を言うのは、計画のある所だけ（計画の無い所は、納品の前の日も数えてしまう）
        if (!planQ && !c.sold && !lyPlan && !ap && !(noPlan.has(code) && c.lyS !== null)) return; // 計画も売れた数も無い所は空ける（前年同日も数えない＝Excel と同じ）。計画が1つも無い店だけは、前年に売れた商品も数える（進みを前年比で見るため）
        cell.plan = planQ; cell.lyPlan = lyPlan; cell.q = c.q.map(Number); // 届いた日が無い列は 0
        if (c.lyS !== null) { cell.lyS = c.lyS; cell.lySHas = true; }
        // 残数（納品数 − 売れた数）がマイナス＝送り込みより前に仕入れを起こしていた、と判定（PO 2026-12-14・見本の残数と同じ）
        var cq = cum(cell.q, n - 1); // asOf より後の列は 0
        if (ap) apSold[area] = (apSold[area] || 0) + cq;
        else if (cq > planQ) cell.neg = noPlan.has(code) ? 0 : 1; else cell.left = planQ - cq;
        if (lyPlan && c.lyAny) cell.lyq = c.ly.map(Number); else cell.lyPlan = 0; // 前年の消化率は、前年の計画と数の両方がある所だけ
        addInto(itemNode, cell); addInto(total, cell);
        if (catMap.get(it.category)) addInto(catMap.get(it.category), cell);
        addInto(storeMap.get(code), cell);
        cell.label = stores.get(code).short; cell.code = code;
        itemNode.children.push(cell);
      });
      areaList.forEach(function (a) {
        var P = areaPlanOf(it, a); if (!P) return;
        var ac = emptyNode('', n); ac.plan = P; ac.left = Math.max(0, P - (apSold[a] || 0));
        addInto(itemNode, ac); addInto(total, ac); if (catMap.get(it.category)) addInto(catMap.get(it.category), ac); addInto(areaPlanNode(a), ac);
      });
      if (itemNode.plan || itemNode.q.some(Boolean) || itemNode.lyPlan) {
        catMap.get(it.category).children.push(itemNode);
        if (asOf && askMiss) { notAsked.push(it); lacks.push({ it: it, days: Array.from(new Set(Array.from(askMiss).concat(Array.from(noDay)))).sort() }); }
        // 同じ商品の別の JAN（旧JAN）: この商品群の実績が入っている日（今年は asOf まで・前年は同じ月日）に、旧JAN が取り出しに無い＝取り出しに足す JAN として知らせる
        if (asOf) (it.olds || []).forEach(function (o) {
          var miss = cols.some(function (ds) { return ds.some(function (d) { return [d <= asOf ? d : '', lastYear(d)].some(function (x) { return !!x && planHasAt(x) && !hasIn(x, o); }); }); });
          if (miss) notAsked.push({ jan: o, name: it.name + '（旧JAN）' });
        });
      }
    });
    var areas = [];
    codes.forEach(function (c) { var a = stores.get(c).area; if (areas.indexOf(a) < 0) areas.push(a); });
    var areaNodes = areas.map(function (a) {
      var an = emptyNode(a + ' 計', n);
      if (apNodes.has(a)) addInto(an, apNodes.get(a));
      codes.forEach(function (c) { if (stores.get(c).area === a) { addInto(an, storeMap.get(c)); an.children.push(storeMap.get(c)); } });
      return an;
    });
    var cats = plan.categories.map(function (c) { return catMap.get(c); }).filter(function (x) { return x.children.length; });
    // 前年の実績が入っていない日（今年はこの商品群の実績がある日のうち、前年の同じ月日にこの商品群の実績が1本も無い日・asOf まで）
    var lyMissDays = [];
    if (asOf) cols.forEach(function (ds) { ds.forEach(function (d) { if (d <= asOf && planHasAt(d) && !planHasAt(lastYear(d))) lyMissDays.push(d); }); });
    var silent = asOf ? silentStores(planBook, ledger, codes, daysBetween(begin, asOf)) : [];
    return { stores: codes, noPlan: shown.noPlan, gone: shown.gone, silent: silent, cols: cols, nb: nb, counts: counts, asOf: asOf, begin: begin, end: end, start: start, cats: cats, areas: areaNodes, total: total, notAsked: notAsked, lacks: lacks, missDays: Object.keys(missDays).sort(), lyMissDays: lyMissDays };
  }
  /** 列 i までの累計 */
  function cum(arr, i) { var s = 0; for (var k = 0; k <= i; k++) s += arr[k]; return s; }

  var api = { readActual: readActual, Ledger: Ledger, coversArea: coversArea, fillAreas: fillAreas, planJansOf: planJansOf, planView: planView, keepRec: keepRec, notKept: notKept, storesOf: storesOf, oldsOf: oldsOf, bookLabel: bookLabel, StoreIndex: StoreIndex, yearsAgo: yearsAgo, buildView: buildView, defaultStart: defaultStart, cum: cum, countCell: countCell, priceOf: priceOf, areaPlanOf: areaPlanOf, takenBy: takenBy,
    applyMoves: applyMoves, landOf: landOf, backMoves: backMoves, turnedMoves: turnedMoves, moveTrouble: moveTrouble, movable: movable, planOf: planOf, planBefore: planBefore, countFrom: countFrom, unpackRec: unpackRec,
    fail: fail, md: md, addDays: addDays, lastYear: lastYear, daysBetween: daysBetween };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Shoka = api;
})(typeof window !== 'undefined' ? window : globalThis);

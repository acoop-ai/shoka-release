// おせち・そばの見本（3-1・3-2）と同じ形の消化率表（xlsx）を作る部品（外の部品なし・ブラウザと Node で同じ）。
//   書式（字・罫線・塗り・行の高さ・列の幅・結合・印刷・固定）は、見本から作ったひな形（template/おせち形_ひな形.xlsx）の行を写す。
//   計算で出せる所は式（合計・消化率・残数・小計・エリア計＝店のシートの足し上げ）。式の答えも入れる（開いた直後から数が見える）。
//   店のシートに入れる値: 計画（納品数の合計）・日ごとの売れた数と金額（店に初めて納める日から・入っていない日は空）。
//   一覧の終わりに部門の全計の行。カテゴリ計と全計のすぐ下に「前年」の行＝日の列ごとの前年の同じ月日の売れた数（見本の欄外の前年の進み方を、計に並べる。PO 2026-12-21）。前年の行の 合計＝前年同日。その下に「前年比」の行＝日の列ごとと合計の 今年 ÷ 前年（PO 2026-12-22「進捗率がわかるように」）。旧JAN のある商品は JAN の下に「旧 …」。
//   前年（前年の計画がある商品群だけ）: 残数の右に 前年同日の消化率・差（pt）と、その元の 前年の計画・前年同日までの売れた数（PO 2026-12-15）。
//   前年の計画が無い商品群: 残数の右に 前年同日までの売れた数・前年比（合計 ÷ 前年同日・100% 以上は青・未満は赤）の2列（PO 2026-12-17）。
//   名前・規格・メーカーが列に入らないときは、少しなら縮小・長ければ改行して行を高くする（PO 2026-12-15「見切れを無くす」）。
//   書き出す字の注記（D の金額の行）は、バイヤーの注記だけ（計画表を読んだときの確かめの印は出さない）。
//   閉店・取扱なしの店×商品は空ける（削らない）。日の列の数は、選んだ始まりの日〜販売の終わり（見本は 8 列）。始まりより前は「まとめ」の1列。
(function (root) {
  'use strict';
  var isNode = typeof module !== 'undefined' && module.exports;
  var Zip = isNode ? require('../vendor/zip.js') : root.YakuinZip;
  var S = isNode ? require('./sellthrough.js') : root.Shoka;
  var P = isNode ? require('./xl_pack.js') : root.ShokaPack;
  var C = isNode ? require('./xl_calc.js') : root.ShokaCalc;

  // ひな形（見本）の行番号
  var T = {
    title1: 1, title2: 2, gap3: 3, list: 4, cat1Title: 5, cat1Head: 6,
    itemQ: 9, itemA: 10, subQ: 51, subA: 52, catGap: 53, catTitle: 54, catHead: 55, lastGap: 253
  };
  var PAGE_ROWS = 47; // 1枚に入る行（見本の改ページと同じ見当）
  var PAGE_PT = PAGE_ROWS * 24; // 名前を改行して高くした行も数える
  function rangeOf(a, b) { var out = []; for (var i = a; i <= b; i++) out.push(i); return out; }
  var cn = P.colName;

  function clean(x) { return String(x || '').replace(/\s+x14ac:[A-Za-z]+="[^"]*"/g, ''); }

  /** ひな形を読む → { styles, theme, area, store }（シートごとに 行→{attrs, cells: 列→書式}・列の幅・頭と尻の設定） */
  async function loadTemplate(bytes) {
    var zip = Zip.openZip(bytes);
    var td = new TextDecoder();
    var text = async function (n) { return td.decode(await zip.bytes(n)); };
    function sheet(xml) {
      var i = xml.indexOf('<sheetData>'), j = xml.indexOf('</sheetData>');
      var rows = new Map(); var re = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g; var m;
      var body = xml.slice(i + 11, j);
      while ((m = re.exec(body))) {
        var r = Number(/\br="(\d+)"/.exec(m[1])[1]);
        var attrs = clean(m[1]).replace(/\s*\br="\d+"/, '').replace(/\s*\bspans="[^"]*"/, '');
        var cells = new Map(); var rc = /<c r="([A-Z]+)\d+"(?: s="(\d+)")?\/>/g; var mc;
        while ((mc = rc.exec(m[2] || ''))) cells.set(colIndex(mc[1]), mc[2] === undefined ? undefined : Number(mc[2]));
        rows.set(r, { attrs: attrs ? ' ' + attrs.trim() : '', cells: cells });
      }
      var cols = []; var rcol = /<col\b([^>]*?)\/>/g; var mcol;
      var colsXml = (/<cols>([\s\S]*?)<\/cols>/.exec(xml) || [])[1] || '';
      while ((mcol = rcol.exec(colsXml))) {
        var a = mcol[1];
        cols.push({ min: Number(/min="(\d+)"/.exec(a)[1]), max: Number(/max="(\d+)"/.exec(a)[1]), attrs: a.replace(/\s*\b(min|max)="\d+"/g, '').trim() });
      }
      var pick = function (re2) { var x = re2.exec(xml); return x ? clean(x[0]) : ''; };
      return {
        rows: rows, cols: cols,
        sheetPr: pick(/<sheetPr\b[\s\S]*?<\/sheetPr>|<sheetPr\b[^>]*\/>/),
        sheetFormatPr: pick(/<sheetFormatPr\b[^>]*\/>/),
        phoneticPr: pick(/<phoneticPr\b[^>]*\/>/), printOptions: pick(/<printOptions\b[^>]*\/>/),
        pageMargins: pick(/<pageMargins\b[^>]*\/>/), pageSetup: pick(/<pageSetup\b[^>]*\/>/)
      };
    }
    return {
      styles: await text('xl/styles.xml'), theme: await text('xl/theme/theme1.xml'),
      area: sheet(await text('xl/worksheets/sheet1.xml')), store: sheet(await text('xl/worksheets/sheet2.xml'))
    };
  }
  /** ＭＳ Ｐ明朝の字の幅（em）の見積もり（ブラウザで全部の字を測った平均・2026-12-15） */
  var NARROW = '（）「」【】〈〉『』［］｛｝、。・’”';
  function emOf(text) {
    var w = 0;
    for (var ch of String(text || '')) {
      var c = ch.codePointAt(0);
      if (c < 0x80) w += /[0-9]/.test(ch) ? 0.5 : /[A-Z]/.test(ch) ? 0.65 : /[a-z]/.test(ch) ? 0.45 : ch === ' ' ? 0.31 : 0.42;
      else if (c >= 0xff61 && c <= 0xff9f) w += 0.55;
      else if (c >= 0x3040 && c <= 0x309f) w += 0.9;
      else if (c >= 0x30a0 && c <= 0x30ff) w += 0.86;
      else if (c >= 0xff10 && c <= 0xff19) w += 0.63;
      else if ((c >= 0xff21 && c <= 0xff3a) || (c >= 0xff41 && c <= 0xff5a)) w += 0.68;
      else if (NARROW.indexOf(ch) >= 0) w += 0.5;
      else if (ch === '　' || ch === '．') w += 0.66;
      else w += 1;
    }
    return w;
  }
  /** 書式（styles.xml）に、元の書式の配置・表示形式だけ替えた物を足す。本ごとに作る（ひな形は替えない） */
  function Styles(xml) {
    var cx = /<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/.exec(xml);
    var xfs = cx[2].match(/<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g);
    var fonts = /<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(xml)[1].match(/<font\b[^>]*\/>|<font\b[^>]*>[\s\S]*?<\/font>/g);
    var added = [], fmts = [], cache = new Map(), fmtId = new Map(), nextFmt = 300;
    var fl = /<fills count="(\d+)">([\s\S]*?)<\/fills>/.exec(xml);
    var fills = fl ? fl[2].match(/<fill\b[^>]*\/>|<fill\b[^>]*>[\s\S]*?<\/fill>/g) : [], addedFills = [];
    function xfOf(s) { return (s < xfs.length ? xfs[s] : added[s - xfs.length]) || xfs[0]; } // 足した書式の上にも重ねられる（中央寄せ → 縮小 など）
    function fillId(s) { return Number((/\bfillId="(\d+)"/.exec(xfOf(s || 0)) || [0, 0])[1]); }
    function fillXml(s) { var i = fillId(s); return i < fills.length ? fills[i] : addedFills[i - fills.length]; }
    function fillIndex(x) { var i = fills.indexOf(x); if (i >= 0) return i; i = addedFills.indexOf(x); if (i < 0) { addedFills.push(x); i = addedFills.length - 1; } return fills.length + i; }
    function fontPt(s) { var x = xfOf(s); var f = fonts[Number((/fontId="(\d+)"/.exec(x) || [0, 0])[1])] || ''; return Number((/<sz val="([\d.]+)"/.exec(f) || [0, 11])[1]); }
    function fmt(code) { if (!fmtId.has(code)) { fmtId.set(code, nextFmt); fmts.push('<numFmt numFmtId="' + nextFmt + '" formatCode="' + code.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;') + '"/>'); nextFmt++; } return fmtId.get(code); }
    /** opt: { wrap, shrink, vcenter, left, center, fmt（表示形式の字） } → 新しい書式の番号 */
    function variant(s, opt) {
      s = s || 0; var key = s + '|' + JSON.stringify(opt); if (cache.has(key)) return cache.get(key);
      var x = xfOf(s);
      var head = /^<xf\b([^>]*?)\/?>/.exec(x)[1];
      var al = /<alignment\b([^>]*?)\/>/.exec(x); var aa = al ? al[1] : '';
      var rest = x.replace(/^<xf\b[^>]*?\/?>/, '').replace(/<\/xf>$/, '').replace(/<alignment\b[^>]*?\/>/, '');
      aa = aa.replace(/\s*\b(wrapText|shrinkToFit)="[^"]*"/g, '');
      if (opt.vcenter) aa = aa.replace(/\s*\bvertical="[^"]*"/, '') + ' vertical="center"';
      if (opt.left) aa = aa.replace(/\s*\bhorizontal="[^"]*"/, '') + ' horizontal="left"';
      if (opt.center) aa = aa.replace(/\s*\bhorizontal="[^"]*"/, '') + ' horizontal="center"';
      if (opt.wrap) aa += ' wrapText="1"';
      if (opt.shrink) aa += ' shrinkToFit="1"';
      head = head.replace(/\s*\bapplyAlignment="[^"]*"/, '') + ' applyAlignment="1"';
      if (opt.fmt) head = head.replace(/\bnumFmtId="\d+"/, 'numFmtId="' + fmt(opt.fmt) + '"').replace(/\s*\bapplyNumberFormat="[^"]*"/, '') + ' applyNumberFormat="1"';
      if (opt.fill) head = head.replace(/\s*\b(fillId|applyFill)="[^"]*"/g, '') + ' fillId="' + fillIndex(opt.fill) + '" applyFill="1"';
      var nx = '<xf' + head + '>' + (aa.trim() ? '<alignment ' + aa.trim() + '/>' : '') + rest + '</xf>';
      var id = xfs.length + added.length; added.push(nx); cache.set(key, id); return id;
    }
    function out() {
      var y = xml.replace(cx[0], '<cellXfs count="' + (xfs.length + added.length) + '">' + cx[2] + added.join('') + '</cellXfs>');
      if (addedFills.length) y = y.replace(fl[0], '<fills count="' + (fills.length + addedFills.length) + '">' + fl[2] + addedFills.join('') + '</fills>');
      if (fmts.length) {
        var nf = /<numFmts count="(\d+)">([\s\S]*?)<\/numFmts>/.exec(y);
        y = nf ? y.replace(nf[0], '<numFmts count="' + (Number(nf[1]) + fmts.length) + '">' + nf[2] + fmts.join('') + '</numFmts>')
          : y.replace(/(<styleSheet\b[^>]*>)/, '$1<numFmts count="' + fmts.length + '">' + fmts.join('') + '</numFmts>');
      }
      return y;
    }
    return { fontPt: fontPt, variant: variant, fillId: fillId, fillXml: fillXml, xml: out };
  }
  /** 字の注記（D の金額の行）: 計画表を読んだときの確かめの印は外し、バイヤーの注記だけ残す */
  function noteOf(status) {
    return String(status || '').split(/[；／]/).map(function (x) { return x.trim(); })
      .filter(function (x) { return x && !/塗り|要確認|数量確定（ファイル名）|数量決定（シート名|数が文字で入力|店の見出し|入数が計画/.test(x); }).join('　');
  }
  /** 店舗間移動の注記（その店の分・移動日の順）: 「移動 12/22 吉井へ10・12/23 大胡から5（元の計画 30）」。移動が無ければ '' */
  function moveNote(it, code, nameOf, ap) { // ap＝店の計画が無く、エリアの合計の計画に足した
    var ms = (it.moves || []).filter(function (m) { return String(m.from) === String(code) || String(m.to) === String(code); });
    if (!ms.length) return '';
    return '移動 ' + ms.slice().sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; }).map(function (m) {
      var out = String(m.from) === String(code); return md(m.date) + ' ' + nameOf(out ? m.to : m.from) + (out ? 'へ' : 'から') + m.qty;
    }).join('・') + (ap ? '（エリアの計画に足した数）' : '（元の計画 ' + S.planBefore(it, code) + '）');
  }
  function colIndex(s) { var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n; }

  var LEFT_LABEL = '送り込みの残り'; // 計の「残数」のすぐ下（本部向けの部品も同じ名前）
  var HL_COLS = { 23: 1, 24: 1 }; // ひな形の 消化率（W）・残数（X）の列。前年の消化率と差もこの列の書式を写す
  var HL_FILL = '<fill><patternFill patternType="solid"><fgColor rgb="FFE2EFDA"/><bgColor indexed="64"/></patternFill></fill>';
  /** 作る列 g（日の列が k 本）→ ひな形の列（見本は日が 8 本） */
  function tplCol(g, k) {
    if (g <= 13) return g;
    if (g < 14 + k) { var i = g - 14; return i === 0 ? 14 : (i === k - 1 ? 21 : 15); }
    if (g <= 23 + k) return g - k + 8;
    if (g < 24 + 2 * k) { var j = g - 24 - k; return j === 0 ? 32 : (j === k - 1 ? 39 : 33); }
    return g - 2 * k + 16;
  }
  function md(iso) { return Number(iso.slice(5, 7)) + '/' + Number(iso.slice(8, 10)); }
  function rangeLabel(ds, next) { // next＝日の列の最初の日（同じ月なら見本と同じ「18-23」・違う月なら「11/1-11/30」）
    if (!ds.length) return '';
    var a = ds[0], b = ds[ds.length - 1];
    if (a.slice(5, 7) === b.slice(5, 7) && (!next || next.slice(5, 7) === a.slice(5, 7))) return Number(a.slice(8, 10)) + '-' + Number(b.slice(8, 10)); // 見本の「18-23」
    return md(a) + '-' + md(b);
  }

  /** 店×商品×列の数を集める（画面と同じ決まり: 店に初めて納める日から・まだの日は空） */
  function gather(planBook, plan, ledger, opts) {
    var v = S.buildView(planBook, plan, ledger, { area: opts.area, start: opts.start });
    var nb = v.nb != null ? v.nb : (v.before ? 1 : 0);
    var mDays = nb ? v.cols[0] : [];
    var spans = v.cols.slice(nb ? 1 : 0); // 日の列（11月から売る物の「12月1日〜」のまとめも、ここの1列）
    var days = spans.map(function (x) { return x[0]; });
    var colsDays = [mDays].concat(spans);
    var storeBy = new Map(planBook.stores.map(function (s) { return [String(s.code), s]; }));
    var codes = v.stores.filter(function (c) { var s = storeBy.get(c); return s && s.area === opts.area; }) // 画面と同じ店
      .sort(function (a, b) { return storeBy.get(a).order - storeBy.get(b).order; });
    var codeSet = new Set(codes), noPlan = new Set(v.noPlan);
    var items = plan.items.filter(function (it) {
      if (it.areas && it.areas.indexOf(opts.area) >= 0) return true;
      return Object.keys(it.deliv || {}).some(function (c) { return codeSet.has(c); });
    });
    var cats = plan.categories.map(function (c) { return { name: c, items: items.filter(function (it) { return it.category === c; }) }; })
      .filter(function (c) { return c.items.length; });
    var asOf = v.asOf;
    var ly = (plan.lastyear && plan.lastyear.plan) || {};
    var hasLy = Object.keys(ly).length > 0; // 前年の計画がある商品群だけ、前年の列を出す
    var flatDays = [].concat.apply(mDays, spans);
    function sumCol(jan, code, ds, first) {
      var q = 0, a = 0, any = false;
      for (var i = 0; i < ds.length; i++) {
        var d = ds[i];
        if (!asOf || d > asOf) continue;
        if (first && d < first) continue;
        var got = ledger.get(d, jan, code, opts.area);
        if (got === null) continue;
        any = true; q += got[0]; a += got[1];
      }
      return any ? [q, a] : null;
    }
    // 列ごとの前年の日: まとめの列の途中までしか今年の実績が無いときは、前年もその日まで（今年と同じ日数で比べる・前年の列の和＝前年同日。PO 12/22）。先の列は前年の全部の日
    var lyDays = colsDays.map(function (ds) { return asOf && ds.length && ds[0] <= asOf ? ds.filter(function (d) { return d <= asOf; }) : ds; });
    function lyCol(jan, code, ds, first) {
      var q = 0, any = false;
      for (var i = 0; i < ds.length; i++) { if (first && ds[i] < first) continue; var got = ledger.get(S.lastYear(ds[i]), jan, code, opts.area); if (got) { any = true; q += got[0]; } }
      return any ? q : null;
    }
    var stores = codes.map(function (code) {
      var s = storeBy.get(code);
      var cells = new Map(); // jan → { blank, plan, q: [], a: [] }
      items.forEach(function (it) {
        var blank = !!(it.blank && it.blank[code]);
        var dl = (it.deliv && it.deliv[code]) || [];
        var first = S.cellFrom(ledger, it, code, opts.area, v.begin); // 画面の buildView と同じ決まり
        var cell = { blank: blank, plan: dl.length ? dl.reduce(function (t, x) { return t + x[1]; }, 0) : null, q: [], a: [], moved: dl.some(function (x) { return !!x[2]; }) };
        cell.ap = !blank && cell.plan === null && S.areaPlanOf(it, opts.area) > 0; // エリアの合計の計画だけ（東北の進捗表・PO 12/21）
        colsDays.forEach(function (ds, i) { var g = blank ? null : sumCol(it.jan, code, ds, first); cell.q[i] = g ? g[0] : null; cell.a[i] = g ? g[1] : null; });
        // 計画も売れた数も無い店は空ける（画面の buildView と同じ）。0 と数えると、ほかの店が納品前でも計に 0 が出て「売れなかった」に見える（PO 12/22）
        if (!(cell.plan > 0) && !cell.ap && !cell.q.some(function (x) { return !!x; })) { cell.q = cell.q.map(function () { return null; }); cell.a = cell.a.map(function () { return null; }); }
        // 前年も、今年と同じ数え始めの日（first）から（PO 2026-12-23・0.6.6）
        // 前年（画面と同じ決まり）: 前年の計画と前年の数の両方がある所だけ。前年同日まで＝同じ月日の列（今年の実績がある最後の日まで）の前年の数
        cell.lyPlan = null; cell.lySame = null; cell.lyS = null;
        var lp = !blank && ly[it.jan] && ly[it.jan][code];
        if (lp) {
          var lyAny = false, lyq = 0;
          flatDays.forEach(function (d) { var got = ledger.get(S.lastYear(d), it.jan, code, opts.area); if (got) { lyAny = true; if (asOf && d <= asOf && (!first || d >= first)) lyq += got[0]; } });
          if (lyAny) { cell.lyPlan = lp; cell.lySame = asOf ? lyq : null; }
        }
        // 前年の計画が無い商品群: 前年同日までの売れた数（計画か今年の売れた数がある所だけ・前年に行の無い所は空＝画面の buildView と同じ。PO 12/17）
        if (!hasLy && !blank && ((cell.plan || 0) > 0 || cell.q.some(function (x) { return !!x; }) || cell.ap || noPlan.has(code))) cell.lyS = S.lySame(ledger, it.jan, code, opts.area, flatDays, asOf, first);
        // 前年の日ごとの数（計の下の「前年」の行・PO 12/21）: 前年同日と同じ店×商品だけ（前年の計画がある商品群＝前年の計画と前年の数がある所・ほか＝計画か今年の売れた数がある所）。
        //   列ごとに前年の同じ月日の和（今年の実績の最後の日より後も＝前年の進み方を先まで見せる）・前年の行が1日も無い列は空
        cell.lyDay = null;
        if (hasLy ? cell.lyPlan !== null : (!blank && ((cell.plan || 0) > 0 || cell.q.some(function (x) { return !!x; }) || cell.ap || noPlan.has(code)))) cell.lyDay = lyDays.map(function (ds) { return lyCol(it.jan, code, ds, first); });
        cells.set(it.jan, cell);
      });
      return { code: code, name: s.short, cells: cells };
    });
    var areaMode = items.some(function (it) { return S.areaPlanOf(it, opts.area) > 0; }); // エリアの合計だけの計画がある本＝店の計の消化率・残数は出さない
    return { v: v, mDays: mDays, days: days, spans: spans, k: days.length, stores: stores, cats: cats, asOf: asOf, hasLy: hasLy, lyMode: hasLy ? 'plan' : 'same', areaMode: areaMode };
  }

  /** 1枚のシートを組む（値と式・書式）。返す: { name, rows, merges, breaks, printArea, printTitles, head, tail } */
  function layoutSheet(tpl, kind, name, g, ctx) {
    var t = kind === 'area' ? tpl.area : tpl.store;
    var k = g.k; var lastCol = 26 + 2 * k;
    var COL = { L: 12, M: 13, d0: 14, V: 14 + k, W: 15 + k, X: 16 + k, Y: 17 + k, Z: 18 + k, AA: 19 + k, AB: 20 + k }; // 右の空いた列（見本の AP まで）は書式だけ写す
    var lastDay = COL.d0 + k - 1;
    var lyOn = g.hasLy; // 前年の計画がある商品群（おせち）: 前年同日の消化率・差・前年の計画・前年同日の売れた数（4列）
    var lySOn = !g.hasLy; // 前年の計画が無い商品群: 前年同日の売れた数（Y）・前年比（Z）の2列（PO 12/17）
    var lastUse = lyOn ? COL.AB : lySOn ? COL.Z : COL.X;
    var sty = ctx.sty;
    var rows = new Map(); var merges = []; var breaks = [];
    var fitCells = [], tallRows = [], fmtCells = [], centerCells = [];
    /** 作る列 → 書式と幅を写すひな形の列（前年の列: 消化率と差・前年比＝見本の消化率の列・前年の計画と売れた数＝計画の列） */
    function srcCol(c) {
      if (lyOn && c >= COL.Y && c <= COL.AB) return c <= COL.Z ? tplCol(COL.W, k) : COL.L;
      if (lySOn && (c === COL.Y || c === COL.Z)) return c === COL.Y ? COL.L : tplCol(COL.W, k);
      return tplCol(c, k);
    }
    function rowAt(r, tr) {
      var src = t.rows.get(tr) || { attrs: '', cells: new Map() };
      var hl = kind === 'store' ? tpl.area.rows.get(tr) : null; // 店のシートも、消化率・残数の列はエリア計と同じ塗り（PO 12/17・見本は店のシートだけ塗りが無い）
      var row = { attrs: src.attrs, cells: new Map(), tpl: tr };
      for (var c = 1; c <= lastCol; c++) {
        var tc = srcCol(c); var from = hl && HL_COLS[tc] && hl.cells.has(tc) ? hl : src;
        if (from.cells.has(tc)) row.cells.set(c, { s: from.cells.get(tc) });
      }
      rows.set(r, row); return row;
    }
    /** 列の幅の元（店のシートの消化率・残数の列は、エリア計の見本の幅＝同じ字の大きさで切れない） */
    function colDef(tc) { var cs = kind === 'store' && HL_COLS[tc] ? tpl.area.cols : t.cols; return cs.find(function (x) { return x.min <= tc && tc <= x.max; }); }
    function widthOf(c) { var d = colDef(srcCol(c)); var w = d && /width="([\d.]+)"/.exec(d.attrs); return w ? Number(w[1]) : 9; }
    function htOf(r) { var row = rows.get(r); var m = row && /\bht="([\d.]+)"/.exec(row.attrs); return m ? Number(m[1]) : 24; }
    /** 列に入りきらない字: 少し（2割まで）なら縮小・それより長ければ改行して行を高くする（Excel の列の幅＝幅×8px・字は ＭＳ Ｐ明朝）。
     *  縮小は入りきらないときだけ効く＝ぎりぎり（8割5分より上）の字にも付けておく（確認の画面の字はＭＳ Ｐゴシックで少し広い） */
    function fit(r, c, text) {
      if (!text) return 1;
      var cell = cellOf(r, c); var pt = sty.fontPt(cell.s);
      var room = widthOf(c) * 8 - 6, need = emOf(text) * pt * 96 / 72;
      var ratio = need / room;
      if (ratio <= 0.85) return 0;
      fitCells.push(r + ':' + c);
      if (ratio <= 1.2) { cell.s = sty.variant(cell.s, { shrink: true }); return 0; }
      cell.s = sty.variant(cell.s, { wrap: true, vcenter: true });
      var lines = Math.ceil(ratio * 1.08);
      return Math.ceil(lines * pt * 1.18 + 6);
    }
    function setHt(r, ht) {
      var row = rows.get(r); if (ht <= htOf(r)) return;
      row.attrs = /\bht="/.test(row.attrs) ? row.attrs.replace(/\bht="[\d.]+"/, 'ht="' + ht + '"') : row.attrs + ' ht="' + ht + '" customHeight="1"';
      tallRows.push(r);
    }
    var ZFMT = '[Blue]+0.00;[Red]-0.00;0.00'; // 前年との差: 前年より進んでいる＝青・遅れている＝赤
    /** 前年同日の消化率と差（その行の 前年の計画・前年同日までの売れた数 から） */
    function lyF(q) {
      fx(q, COL.Y, 'IF(OR(N(' + A(COL.AA, q) + ')=0,' + A(COL.AB, q) + '=""),"",' + A(COL.AB, q) + '/' + A(COL.AA, q) + '*100)'); pct(q, COL.Y);
      fx(q, COL.Z, 'IF(OR(' + A(COL.W, q) + '="",' + A(COL.Y, q) + '=""),"",' + A(COL.W, q) + '-' + A(COL.Y, q) + ')');
      var zc = cellOf(q, COL.Z); zc.s = sty.variant(zc.s, { fmt: ZFMT }); fmtCells.push(q + ':' + COL.Z);
    }
    // 前年比（今年の売れた数 ÷ 前年同日までの売れた数・100 倍の数）: 100% 以上＝青・未満＝赤（3つの段の1つめと2つめに条件＝0 にも色・マイナスの字も出る。しきいは表示の丸めに合わせて 99.95）
    var RFMT = '[Red][<99.95]0.0"%";[Blue][>=99.95]0.0"%";0.0"%"';
    function ratioF(q) {
      fx(q, COL.Z, 'IF(N(' + A(COL.Y, q) + ')=0,"",' + A(COL.V, q) + '/' + A(COL.Y, q) + '*100)'); // 前年が空か 0 なら空
      rateFmt(q, COL.Z, RFMT);
    }
    var PCT = '0.00"%"'; // 消化率に % を付ける（値は今までどおり 100 倍の数・見本の 0.00 に字を足すだけ・PO 12/17）
    function rateFmt(q, c, fmt) { var cell = cellOf(q, c); cell.s = sty.variant(sty.variant(cell.s, { fmt: fmt }), { shrink: true }); fmtCells.push(q + ':' + c); fitCells.push(q + ':' + c); } // 率は列に入らなければ縮小（1000% を超えても ### にしない・PO 12/22）
    function pct(q, c) { rateFmt(q, c, PCT); }
    function rateW(q) { fx(q, COL.W, 'IF(' + A(COL.L, q) + '=0,"",' + A(COL.V, q) + '/' + A(COL.L, q) + '*100)'); pct(q, COL.W); }
    function cellOf(r, c) { var row = rows.get(r); var cell = row.cells.get(c); if (!cell) { cell = {}; row.cells.set(c, cell); } return cell; }
    function put(r, c, v) { var cell = cellOf(r, c); cell.v = v; cell.f = null; }
    function fx(r, c, f) { var cell = cellOf(r, c); cell.f = f; cell.v = null; }
    var A = function (c, r) { return cn(c) + r; };
    var D3 = P.qname(ctx.first + ':' + ctx.last) + '!'; // '最初の店:最後の店'!
    var sum3 = function (c, r) { return 'SUM(' + D3 + A(c, r) + ')'; };
    var sum3b = function (c, r) { return 'IF(COUNT(' + D3 + A(c, r) + ')=0,"",SUM(' + D3 + A(c, r) + '))'; }; // どの店にも数が無い日＝空（まだ来ていない日を 0 と見せない）
    var cnt0 = function (rng, f) { return 'IF(COUNT(' + rng + ')=0,"",' + f + ')'; };
    var st = kind === 'store' ? ctx.store : null;
    var mLabel = rangeLabel(g.mDays, g.days[0]);
    /** 計のすぐ下の「前年」の行（PO 12/21「カテゴリごと合計・商品群ごと合計に前年の実績を併記」）: 日の列ごとの前年の同じ月日の売れた数。
     *  店のシート＝その店のカテゴリの商品の和（値）・エリア計＝店の足し上げ・全計の前年（cat なし）＝カテゴリの前年の行の足し上げ。前年の行が無い列は空。書式は計の金額の行を写す */
    var lyDayRows = [];
    function lyDayRow(q, cat) {
      rowAt(q, T.subA); put(q, 11, '前年');
      for (var c = COL.M; c <= lastDay; c++) {
        if (!cat) { var ref = lyDayRows.map(function (x) { return A(c, x); }).join(','); fx(q, c, 'IF(COUNT(' + ref + ')=0,"",SUM(' + ref + '))'); }
        else if (st) put(q, c, lyOfCat(cat, c - COL.M));
        else fx(q, c, sum3b(c, q));
      }
      // 合計の列＝前年同日（今年の実績の最後の日までの、前年の同じ月日の和＝計の行の右の前年同日と同じ数・PO 12/21「合計欄の下に前年の数字」）。計の行（2行上）の数を指す＝右の前年の列と食い違わない
      var s = q - 2, p = q + 1, lyc = lyOn ? COL.AB : COL.Y;
      fx(q, COL.V, 'IF(' + A(lyc, s) + '="","",' + A(lyc, s) + ')');
      // すぐ下の行＝前年比（今年 ÷ 前年・PO 12/22「進捗率がわかるように」）: 日の列＝その列の計 ÷ 前年・合計の列＝前年同日比。
      //   前年が空か 0・今年の数がまだ無い列は空
      rowAt(p, T.subA); put(p, 11, '前年比'); fit(p, 11, '前年比');
      for (var c2 = COL.M; c2 <= COL.V; c2++) {
        fx(p, c2, 'IF(OR(N(' + A(c2, q) + ')=0,' + A(c2, s) + '=""),"",' + A(c2, s) + '/' + A(c2, q) + '*100)');
        rateFmt(p, c2, RFMT);
      }
    }
    function lyOfCat(cat, i) {
      var s = 0, any = false;
      cat.items.forEach(function (it) { var cell = st.cells.get(it.jan); var x = cell && cell.lyDay ? cell.lyDay[i] : null; if (x !== null && x !== undefined) { any = true; s += x; } });
      return any ? s : null;
    }

    /** 計の「残数」のすぐ下（計の金額の行）に「送り込みの残り」（PO 2026-12-22）: 店ごと・商品ごとに、計画より売れていない分だけの和。
     *  残数の計は、計画を超えて売れた店の分と差し引きになり、残っている数が見えないため。q＝計の数量の行・f＝式 */
    function leftAt(q, f) {
      put(q + 1, COL.W, LEFT_LABEL); setHt(q + 1, fit(q + 1, COL.W, LEFT_LABEL));
      fx(q + 1, COL.X, f); cellOf(q + 1, COL.X).s = cellOf(q, COL.X).s; // 書式は残数の升と同じ（金額の行の升は、ひな形で小数2桁の所がある）
    }
    /** 店ごとの計画がある商品が、そのカテゴリにあるか（エリアの合計だけの計画の本＝東北で、店のシートに出すかを決める） */
    function hasStorePlan(cat) { return !g.areaMode || cat.items.some(function (it) { return g.stores.some(function (s) { var x = s.cells.get(it.jan); return !!x && x.plan > 0; }); }); }

    // 頭（1〜6行）
    rowAt(1, T.title1); put(1, 2, ctx.title + (kind === 'area' ? '出荷計' : '出荷計画書')); merges.push('B1:I2');
    rowAt(2, T.title2); rowAt(3, T.gap3);
    rowAt(4, T.list); put(4, 2, '②商品リスト');
    function heads(r, full) {
      put(r, 2, 'JANコード'); put(r, 3, '商品名'); put(r, 5, '規格'); put(r, 6, '入数'); put(r, 7, '原価'); put(r, 8, '売価'); put(r, 9, '込売価'); put(r, 10, '値入率');
      merges.push('C' + r + ':D' + r);
      if (!full) return;
      // 日の見出しは中央寄せ（PO 12/15・字の見出しはひな形のまま左に寄るため）。長いまとめの見出し「11/27-11/30」は縮小
      var day = function (c, t) { put(r, c, t); var cell = cellOf(r, c); cell.s = sty.variant(cell.s, { center: true }); centerCells.push(r + ":" + c); fit(r, c, t); };
      put(r, COL.L, '計画'); if (mLabel) day(COL.M, mLabel); else put(r, COL.M, mLabel);
      g.spans.forEach(function (ds, i) { day(COL.d0 + i, ds.length > 1 ? md(ds[0]) + '-' + md(ds[ds.length - 1]) : md(ds[0])); });
      put(r, COL.W, '消化率'); put(r, COL.X, '残数');
      if (lyOn) { put(r, COL.Y, '消化率'); put(r, COL.Z, '差(pt)'); put(r, COL.AA, '計画'); put(r, COL.AB, '売れた数'); }
      if (lySOn) { put(r, COL.Y, '売れた数'); put(r, COL.Z, '前年比'); }
    }
    var itemRows = {}; // JAN → 数量の行（画面が、店舗間移動の矢印を出す升を引く）
    var r = 7; var no = 0; var subRows = []; var leftRows = []; var pageStart = 7;
    g.cats.forEach(function (cat, ci) {
      var top;
      if (ci === 0) {
        rowAt(5, T.cat1Title); put(5, 2, cat.name); merges.push('B5:I5'); put(5, COL.L, name); put(5, COL.V, '合計');
        if (lyOn) { put(5, COL.Y, '前年同日'); put(5, COL.Z, '前年との'); put(5, COL.AA, '前年'); put(5, COL.AB, '前年同日'); }
        if (lySOn) put(5, COL.Y, '前年同日');
        rowAt(6, T.cat1Head); heads(6, true);
        top = 7;
      } else {
        top = r;
        rowAt(r, T.catTitle); put(r, 2, cat.name); merges.push('B' + r + ':I' + r); r++;
        rowAt(r, T.catHead); heads(r, false); r++;
      }
      var a = r;
      cat.items.forEach(function (it) {
        no++;
        rowAt(r, T.itemQ); rowAt(r + 1, T.itemA);
        put(r, 1, no); put(r, 2, String(it.jan)); put(r, 3, it.maker || ''); put(r, 4, it.name || ''); put(r, 5, it.spec || '');
        put(r, 6, typeof it.irisu === 'number' ? it.irisu : null); var pr = S.priceOf(it, ctx.area); put(r, 7, pr.cost); put(r, 8, pr.price); // エリアの値段（PO 12/21）
        fx(r, 9, 'IF(' + A(8, r) + '=0,"",ROUNDDOWN(' + A(8, r) + '*' + ctx.tax + ',0))');
        fx(r, 10, 'IF(' + A(8, r) + '=0,"",1-' + A(7, r) + '/' + A(8, r) + ')');
        put(r, 11, '数量'); put(r + 1, 11, '金額');
        setHt(r, Math.max(fit(r, 3, it.maker), fit(r, 4, it.name), fit(r, 5, it.spec)));
        itemRows[it.jan] = r;
        var note = [noteOf(it.status), st ? moveNote(it, st.code, ctx.storeName, (st.cells.get(it.jan) || {}).ap) : ''].filter(Boolean).join('　');
        if (note) { put(r + 1, 4, note); setHt(r + 1, fit(r + 1, 4, note)); } // 長い注記も改行して全部見せる（止めた列の中ははみ出して見えないため）
        if (it.olds && it.olds.length) { var oj = '旧 ' + it.olds.join('・'); put(r + 1, 2, oj); setHt(r + 1, fit(r + 1, 2, oj)); } // 同じ商品の旧JAN（数に合算）を JAN の下に（PO 12/21）
        var cell = st ? st.cells.get(it.jan) : null;
        if (st && cell.blank) { r += 2; return; } // 閉店・取扱なし＝空ける
        if (st) {
          put(r, COL.L, cell.plan);
          if (cell.plan !== null) fx(r + 1, COL.L, A(COL.L, r) + '*' + A(8, r));
          for (var i = 0; i <= k; i++) { put(r, COL.M + i, cell.q[i]); put(r + 1, COL.M + i, cell.a[i]); }
        } else {
          var aP = S.areaPlanOf(it, ctx.area); fx(r, COL.L, sum3(COL.L, r) + (aP ? '+' + aP : '')); fx(r + 1, COL.L, A(COL.L, r) + '*' + A(8, r)); // エリアの合計の計画も足す（PO 12/21）
          for (var j = 0; j <= k; j++) { fx(r, COL.M + j, sum3b(COL.M + j, r)); fx(r + 1, COL.M + j, sum3b(COL.M + j, r + 1)); }
        }
        fx(r, COL.V, 'SUM(' + A(COL.M, r) + ':' + A(lastDay, r) + ')'); fx(r + 1, COL.V, 'SUM(' + A(COL.M, r + 1) + ':' + A(lastDay, r + 1) + ')');
        rateW(r);
        if (st && cell.ap) put(r, COL.X, null); else fx(r, COL.X, A(COL.L, r) + '-' + A(COL.V, r)); // 店の計画が無い＝残数は空
        if (lyOn) {
          if (st) { if (cell.lyPlan !== null) { put(r, COL.AA, cell.lyPlan); put(r, COL.AB, cell.lySame); } }
          else { fx(r, COL.AA, sum3b(COL.AA, r)); fx(r, COL.AB, sum3b(COL.AB, r)); }
          lyF(r);
        }
        if (lySOn) {
          if (st) put(r, COL.Y, cell.lyS); else fx(r, COL.Y, sum3b(COL.Y, r)); // 前年に行の無い商品×店は空（0 と見せない）
          ratioF(r);
        }
        r += 2;
      });
      var b = r - 1;
      rowAt(r, T.subQ); rowAt(r + 1, T.subA); put(r, 4, cat.name + '計'); put(r, 11, '数量'); put(r + 1, 11, '金額'); // 何のカテゴリの計か（PO 12/15）
      for (var c = COL.L; c <= lastDay; c++) {
        var rg = cn(c) + a + ':' + cn(c) + b, wrap = c === COL.L ? function (f) { return f; } : function (f) { return cnt0(rg, f); };
        fx(r, c, wrap('SUMIF($K$' + a + ':$K$' + b + ',"数量",' + rg + ')'));
        fx(r + 1, c, wrap('SUMIF($K$' + a + ':$K$' + b + ',"金額",' + rg + ')'));
      }
      fx(r, COL.V, 'SUM(' + A(COL.M, r) + ':' + A(lastDay, r) + ')'); fx(r + 1, COL.V, 'SUM(' + A(COL.M, r + 1) + ':' + A(lastDay, r + 1) + ')');
      if (st && g.areaMode) { put(r, COL.W, null); put(r, COL.X, null); } else { rateW(r); fx(r, COL.X, A(COL.L, r) + '-' + A(COL.V, r)); }
      // 送り込みの残り: 店のシート＝残数がプラスの商品の和・エリア計＝店のシートの足し上げ＋エリアの合計だけの計画の商品（エリアで 計画 − 売れた数・マイナスは 0）
      var lf = hasStorePlan(cat) ? [st ? 'SUMIF(' + A(COL.X, a) + ':' + A(COL.X, b) + ',">0")' : sum3(COL.X, r + 1)] : [];
      if (!st) cat.items.forEach(function (it, i) { if (S.areaPlanOf(it, ctx.area) > 0) { var q = a + 2 * i; lf.push('MAX(0,' + A(COL.X, q) + '-' + sum3(COL.X, q) + ')'); } });
      if (lf.length) { leftAt(r, lf.join('+')); leftRows.push(r + 1); }
      if (lyOn) {
        [COL.AA, COL.AB].forEach(function (c) { var rg = cn(c) + a + ':' + cn(c) + b; fx(r, c, cnt0(rg, 'SUMIF($K$' + a + ':$K$' + b + ',"数量",' + rg + ')')); });
        lyF(r);
      }
      if (lySOn) {
        var yr = cn(COL.Y) + a + ':' + cn(COL.Y) + b; fx(r, COL.Y, cnt0(yr, 'SUMIF($K$' + a + ':$K$' + b + ',"数量",' + yr + ')'));
        ratioF(r);
      }
      subRows.push(r); r += 2;
      lyDayRow(r, cat); lyDayRows.push(r); r += 2; // 前年・前年比
      rowAt(r, T.catGap); r++;
      if (ci > 0 && htSum(pageStart, r - 1) > PAGE_PT) { breaks.push(top - 1); pageStart = top; }
    });
    // 部門の全計（一覧の終わり・カテゴリの小計の足し上げ・名前は PO 12/15「一番下は全計」）
    var totR = r;
    rowAt(r, T.subQ); rowAt(r + 1, T.subA); put(r, 4, '全計'); put(r, 11, '数量'); put(r + 1, 11, '金額');
    var refs = function (c, half) { return subRows.map(function (x) { return A(c, x + half); }).join(','); };
    var lyTot = lyOn ? [COL.AA, COL.AB] : lySOn ? [COL.Y] : [];
    var totCols = [COL.L].concat(rangeOf(COL.M, lastDay)).concat(lyTot);
    totCols.forEach(function (c) {
      [0, 1].forEach(function (half) {
        if (half && lyTot.indexOf(c) >= 0) return;
        var f = 'SUM(' + refs(c, half) + ')';
        fx(r + half, c, c === COL.L ? f : 'IF(COUNT(' + refs(c, half) + ')=0,"",' + f + ')');
      });
    });
    fx(r, COL.V, 'SUM(' + A(COL.M, r) + ':' + A(lastDay, r) + ')'); fx(r + 1, COL.V, 'SUM(' + A(COL.M, r + 1) + ':' + A(lastDay, r + 1) + ')');
    if (st && g.areaMode) { put(r, COL.W, null); put(r, COL.X, null); } else { rateW(r); fx(r, COL.X, A(COL.L, r) + '-' + A(COL.V, r)); }
    if (leftRows.length) leftAt(r, 'SUM(' + leftRows.map(function (x) { return A(COL.X, x); }).join(',') + ')');
    if (lyOn) lyF(r);
    if (lySOn) ratioF(r);
    r += 2;
    lyDayRow(r, null); r += 2;
    rowAt(r, T.lastGap);
    if (htSum(pageStart, r) > PAGE_PT && g.cats.length > 1) breaks.push(totR - 1);
    var listEnd = totR + 3; // 全計の前年比の行まで
    function htSum(a, b) { var t2 = 0; for (var i = a; i <= b; i++) t2 += htOf(i); return t2; }
    // 消化率・残数（と前年の消化率・差）の列は、どのシートも4行目から下を塗る（エリア計の見本と同じ見え方・見本に塗りが無いエリアも同じ色で）
    var hlCols = [COL.W, COL.X].concat(lyOn || lySOn ? [COL.Y, COL.Z] : []); // 前年の計画が無い商品群の 前年同日・前年比 も同じ塗り
    var hlNew = [], hlFill = []; // 確かめ（tests/compare_form.py）に渡す: 塗りのために作ったセル・塗りだけ足したセル
    for (var hr = 4; hr <= r; hr++) {
      if (!rows.has(hr)) continue;
      var w0 = rows.get(hr).cells.get(COL.W); var base = w0 && w0.s !== undefined ? w0.s : 0; // 無いセルは、塗る前の消化率の列の書式から作る
      hlCols.forEach(function (c) {
        var had = rows.get(hr).cells.has(c);
        var cell = cellOf(hr, c);
        if (cell.s === undefined) cell.s = base;
        if (had && sty.fillId(cell.s)) return;
        if (!sty.fillId(cell.s)) cell.s = sty.variant(cell.s, { fill: ctx.hlFill });
        (had ? hlFill : hlNew).push(hr + ':' + c);
      });
    }

    // 列の幅（ひな形の列を写す）
    var colXml = '<cols>';
    for (var c2 = 1; c2 <= lastCol; c2++) {
      var def = colDef(srcCol(c2));
      if (def) colXml += '<col min="' + c2 + '" max="' + c2 + '" ' + def.attrs + '/>';
    }
    var tailDef = t.cols.find(function (x) { return x.min <= 43 && 43 <= x.max; });
    if (tailDef) colXml += '<col min="' + (lastCol + 1) + '" max="256" ' + tailDef.attrs + '/>';
    colXml += '</cols>';
    // 確かめ（tests/compare_form.py）に渡す: 前年の計画が無い商品群に足した 前年同日・前年比 の列のセル（見本に無い列・見本の計画と消化率の列の書式を写す）
    var lyCells = [];
    if (lySOn) rows.forEach(function (row, rr) { [COL.Y, COL.Z].forEach(function (c) { if (row.cells.has(c)) lyCells.push(rr + ':' + c); }); });
    var view = '<sheetViews><sheetView' + (ctx.selected ? ' tabSelected="1"' : '') + ' zoomScale="70" zoomScaleNormal="70" workbookViewId="0">' +
      '<pane xSplit="11" ySplit="6" topLeftCell="L7" activePane="bottomRight" state="frozen"/><selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="L7" sqref="L7"/></sheetView></sheetViews>';
    return {
      name: name, rows: rows, merges: merges, breaks: breaks, itemRows: itemRows,
      printArea: P.qname(name) + '!$A$1:$' + cn(lastUse) + '$' + listEnd, printTitles: P.qname(name) + '!$1:$6', // 消化率・残数・前年も紙に入れる
      fit: fitCells, tall: tallRows, fmt: fmtCells, colMap: lyOn ? rangeOf(COL.Y, COL.AB).map(function (c) { return [c, srcCol(c)]; }) : lySOn ? [[COL.Y, srcCol(COL.Y)], [COL.Z, srcCol(COL.Z)]] : [],
      hlNew: hlNew, hlFill: hlFill, hlArea: kind === 'store', center: centerCells, lyCells: lyCells,
      head: { sheetPr: t.sheetPr, view: view, sheetFormatPr: t.sheetFormatPr, cols: colXml },
      tail: { phoneticPr: t.phoneticPr, printOptions: t.printOptions, pageMargins: t.pageMargins, pageSetup: t.pageSetup }
    };
  }

  /** 画面が升を引く口（店舗間移動の矢印・表の商品を押して選ぶ）。シートは 0＝エリア計・1〜＝店
   *   find(店, JAN, 日) → { sheet, r, c }（無ければ null）／hit(シート, 行) → { jan, code }（商品の行でなければ null・エリア計は code が空） */
  function atOf(sheets, g) {
    var colOf = {}; g.mDays.forEach(function (d) { colOf[d] = 13; }); g.spans.forEach(function (ds, i) { ds.forEach(function (d) { colOf[d] = 14 + i; }); }); // M＝まとめ・N〜＝日の列
    var cols = function (dates) { return Array.from(new Set(dates.map(function (d) { return colOf[d]; }).filter(Boolean))); };
    return {
      // 商品名の升（探す欄が飛ぶ先＝エリア計。シートを渡すと、その店のシートの行・その店で扱わない商品は null）
      row: function (jan, sheet) {
        var i = sheet || 0, r = sheets[i] && sheets[i].itemRows[jan]; if (!r) return null;
        if (i) { var c = g.stores[i - 1].cells.get(jan); if (!c || c.blank || !((c.plan || 0) > 0 || c.ap || c.q.some(Boolean))) return null; }
        return { sheet: i, r: r, c: 4 };
      },
      // その日々の数の升（届いていない日の印）: 商品の行×その日の列。店のシートは、その店で扱う商品だけ
      days: function (jan, dates, sheet) { var p = this.row(jan, sheet); return p ? cols(dates).map(function (c) { return { r: p.r, c: c }; }) : []; },
      heads: function (dates) { return cols(dates).map(function (c) { return { r: 6, c: c }; }); }, // その日々の見出しの升
      store: function (code, sheet) { return sheet && String(g.stores[sheet - 1].code) === String(code) ? [{ r: 5, c: 12 }] : []; }, // 店の名前の升（店のシートの上）
      tab: function (code) { return g.stores.findIndex(function (s) { return String(s.code) === String(code); }) + 1; }, // その店のシートの番号（無ければ 0）
      find: function (code, jan, date) { var i = g.stores.findIndex(function (s) { return String(s.code) === String(code); }); var r = i < 0 ? 0 : sheets[i + 1].itemRows[jan]; return r && colOf[date] ? { sheet: i + 1, r: r, c: colOf[date] } : null; },
      hit: function (sheet, r) { var m = sheets[sheet] ? sheets[sheet].itemRows : {}; var j = Object.keys(m).find(function (x) { return m[x] === r || m[x] + 1 === r; }); return j ? { jan: j, code: sheet ? String(g.stores[sheet - 1].code) : '' } : null; }
    };
  }

  /**
   * 本を作る。opts: { area: '首都圏'|'北関東', start, template（ひな形の bytes）または tpl（読んだひな形）, when }
   * 返す: { bytes, fileName, sheets（名前の並び）, formulas（式の数）, asOf, days, mDays }
   */
  async function build(planBook, plan, ledger, opts) {
    var tpl = opts.tpl || await loadTemplate(opts.template);
    var g = gather(planBook, plan, ledger, opts);
    if (!g.cats.length) throw new Error(opts.area + 'に、' + plan.name + 'の商品がありません。');
    if (!g.stores.length) throw new Error(opts.area + 'に、' + plan.name + 'を扱う店がありません。');
    var ctx = {
      year: planBook.year, area: opts.area, title: planBook.year + '年　' + plan.dept + '年末「' + plan.name + '」',
      tax: plan.name === 'お飾り' ? '1.1' : '1.08',
      first: g.stores[0].name, last: g.stores[g.stores.length - 1].name,
      storeName: function (code) { var s = planBook.stores.find(function (x) { return String(x.code) === String(code); }); return s ? s.short : String(code); },
      sty: Styles(tpl.styles)
    };
    var w5 = tpl.area.rows.get(5); var s5 = w5 && w5.cells.get(23); // 見本のエリア計の消化率の列の塗り（無ければ同じ薄い緑）
    ctx.hlFill = s5 !== undefined && ctx.sty.fillId(s5) ? ctx.sty.fillXml(s5) : HL_FILL;
    var sheets = [layoutSheet(tpl, 'area', opts.area + '計', g, Object.assign({}, ctx, { selected: true }))];
    g.stores.forEach(function (s) { sheets.push(layoutSheet(tpl, 'store', s.name, g, Object.assign({}, ctx, { store: s }))); });
    // 式の答え（式の字から計算する＝式と答えが食い違わない）
    var byName = new Map(sheets.map(function (s) { return [s.name, s]; }));
    var calc = C.Calc({
      order: sheets.map(function (s) { return s.name; }),
      cell: function (nm, r, c) { var s = byName.get(nm); var row = s && s.rows.get(r); var x = row && row.cells.get(c); return x ? { v: x.v, f: x.f } : null; }
    });
    var nf = 0; var answers = [];
    sheets.forEach(function (s) {
      s.rows.forEach(function (row, r) { row.cells.forEach(function (cell, c) { if (cell.f) { nf++; answers.push([cell, calc.value(s.name, r, c)]); } }); });
    });
    answers.forEach(function (x) { x[0].v = x[1]; });
    var sst = new P.Sst();
    var out = sheets.map(function (s) { return { name: s.name, xml: P.sheetXml(s, sst) }; });
    var names = [];
    sheets.forEach(function (s, i) { names.push({ name: '_xlnm.Print_Area', sheet: i, ref: s.printArea }); names.push({ name: '_xlnm.Print_Titles', sheet: i, ref: s.printTitles }); });
    var bytes = await P.pack({ sheets: out, styles: ctx.sty.xml(), theme: tpl.theme, sst: sst, names: names, active: 0 }, { when: opts.when });
    var upto = g.asOf ? ' ' + Number(g.asOf.slice(5, 7)) + '月' + Number(g.asOf.slice(8, 10)) + '日まで' : '';
    return { bytes: bytes, fileName: '消化率表 ' + S.bookLabel(opts.area, plan) + upto + '.xlsx', sheets: sheets.map(function (s) { return s.name; }), formulas: nf, asOf: g.asOf, days: g.days, spans: g.spans, mDays: g.mDays, at: atOf(sheets, g),
      trace: sheets.map(function (s) { return { name: s.name, k: g.k, rows: Array.from(s.rows.entries()).map(function (x) { return [x[0], x[1].tpl]; }), fit: s.fit, tall: s.tall, fmt: s.fmt, colMap: s.colMap, hlNew: s.hlNew, hlFill: s.hlFill, hlArea: s.hlArea, center: s.center, lyCells: s.lyCells }; }), lyMode: g.lyMode };
  }

  var api = { build: build, loadTemplate: loadTemplate, gather: gather, tplCol: tplCol, LEFT_LABEL: LEFT_LABEL };
  if (isNode) module.exports = api; else root.ShokaFormSample = api;
})(typeof window !== 'undefined' ? window : globalThis);

// 縦の形の消化率表（バイヤーの「シャンメリー進捗リスト」と同じ形＝日付が縦）を作る部品（外の部品なし・ブラウザと Node で同じ）。
//   この形で作る商品群は下の PLAN_IDS（ここ1か所）。ほかの商品群は おせちの形（form_sample.js）。商品群はそれぞれ別の本のまま（形だけが同じ）。
//   1冊＝1エリア・1枚のシート。商品ごとの塊を縦に並べ、店は横（正の表の順）:
//     店の番号 → 見出し → 納品（納品日ごとに1行・ケース）→ 仕入の合計 →（店舗間移動があれば 移動日ごとに1行・個・＋と−）→ 計画数 → 実績（まとめ＋日ごと）→ 合計・残数・消化率・売上実績・平均単価・粗利
//   書式（字・罫線・塗り・行の高さ・段の折りたたみ・列の幅・改ページの見え方・印刷の倍率）は、進捗リストから値を抜いたひな形の行と列を写す。
//   計算で出せる所は式（答えも入れる）。元の表の式の誤りは直す（ほかの商品の入数・納価を指す式・手で打った数・0 で割る所）。
//   売れた数の数え方は おせちの形と同じ（form_sample.gather: 店に初めて納める日から・来ていない日は空）。一覧の終わりに全計の塊。
//   区分（計画の本の categories）が2つ以上ある本は、区分の終わりごとに「〇〇計」の塊（バイヤーの年末商材進捗リストの「鏡餅計」「切餅計」と同じ）。区分が1つの本は全計だけ。
//   前年の計画が無い商品群: 消化率の下に「前年同日」（前年の同じ月日までの売れた数・前年に行の無い店は空）と「前年比」（合計 ÷ 前年同日）の2行（PO 2026-12-17）。
//   どの塊（商品・区分の計・全計）も、合計とＣＳ の右に「前年」「前年比」の2列＝日ごとの前年の同じ月日の売れた数（店の和）と、今年 ÷ 前年。合計の行＝前年同日と前年同日比（PO 2026-12-22「前年の数量及び進捗の両方」）。計の塊の数は店舗向けの計の下の前年の行と同じ。旧JAN のある商品は JAN の下に「旧 …」。
//   区分が2つ以上の本は、1枚めに「カテゴリの進捗」のシート（区分 × 店の消化率・前年同日比・残数…）。中身は2枚めの「〇〇計」の塊を指す式＝同じ数（PO 2026-12-25「本部向けの方でも同様にカテゴリーでの進捗を追えるように」）。
//   日付は「12月21日」の字で書く（見本の表示と同じ字・画面の Excel の表示でもそのまま見える）。
//   シートに書く字（商品名・店名など）は値（共有の文字）として書く。式はこの部品が組んだ物だけ（データを式に混ぜない）。
(function (root) {
  'use strict';
  var isNode = typeof module !== 'undefined' && module.exports;
  var Zip = isNode ? require('../vendor/zip.js') : root.YakuinZip;
  var P = isNode ? require('./xl_pack.js') : root.ShokaPack;
  var C = isNode ? require('./xl_calc.js') : root.ShokaCalc;
  var F = isNode ? require('./form_sample.js') : root.ShokaFormSample;
  var S = isNode ? require('./sellthrough.js') : root.Shoka;

  // ひな形（進捗リストの1つめの塊）の行番号
  var T = { code1: 1, codeN: 19, head: 2, deliv: 3, buy: 4, plan: 5, act0: 6, actMid: 7, actLast: 11, total: 12, rest: 13, rate: 14, sales: 15, avg: 16, profit: 17, gap: 18 };
  var STORE_COL = 9; // ひな形の店の列（I）。店の列はどれもこの列の書式
  // 消化率: 5割より下は赤い字（元の表の条件付き書式「0.5 より小さい＝赤」と同じ見え方。表示の丸め 0% に合わせて 49.5%）
  var RATE_FMT = '[Red][<0.495]0%;[>=0.495]0%;0%';
  // 前年比（合計 ÷ 前年同日）: 100% 以上＝青・未満＝赤（3つの段の1つめと2つめに条件・しきいは表示の丸め 0.0% に合わせて 99.95%）
  var LYR_FMT = '[Red][<0.9995]0.0%;[Blue][>=0.9995]0.0%;0.0%';
  var MOVE_FMT = '+#,##0;-#,##0;0'; // 店舗間移動の数（個）
  var CAT_SHEET = 'カテゴリの進捗', CAT_GAP = 10, TINT = { up: 'CFE3F7', down: 'F9D5D3' }; // 区分の消化率が、計画のある店の平均より 10 ポイント以上 高い店＝青・低い店＝赤の地
  var cn = P.colName, rangeOf = P.rangeOf;

  /** ひな形を読む → { styles, theme, rows（行→{attrs, cells: 列→書式}）, cols, totalCol, csCol, 頭と尻の設定 } */
  async function loadTemplate(bytes) {
    var bad = function () { return S.fail('縦の形（シャンメリー進捗リストの形）のひな形ではありません。'); };
    if (!bytes) throw S.fail('縦の形（シャンメリー進捗リストの形）のひな形がありません。');
    var zip = Zip.openZip(bytes);
    var td = new TextDecoder();
    var text = async function (n) { return td.decode(await zip.bytes(n)); };
    if (!zip.has('xl/worksheets/sheet1.xml') || !zip.has('xl/styles.xml') || !zip.has('xl/theme/theme1.xml')) throw bad();
    var xml = await text('xl/worksheets/sheet1.xml');
    var sh = P.readTemplateSheet(xml, T.codeN); if (!sh) throw bad(); // 使うのは 1つめの塊と、2つめの塊の店の番号の行まで
    var rows = sh.rows;
    // 形の確かめ（違うひな形を入れたら止める）: 見出しの行の右端＝合計の列・その右＝ＣＳ の列・実績の行は折りたたみの段
    var head = rows.get(T.head), buy = rows.get(T.buy), act = rows.get(T.act0);
    var totalCol = head ? Math.max.apply(null, Array.from(head.cells.keys()).concat([0])) : 0;
    var csCol = totalCol + 1;
    if (totalCol < STORE_COL + 1 || !buy || !buy.cells.has(csCol) || !act || !/outlineLevel=/.test(act.attrs) || !rows.has(T.gap) || !rows.has(T.codeN)) throw bad();
    var viewTag = /<sheetView\b([^>]*?)\/?>/.exec(xml);
    return Object.assign(sh, {
      styles: await text('xl/styles.xml'), theme: await text('xl/theme/theme1.xml'), totalCol: totalCol, csCol: csCol,
      viewAttrs: viewTag ? viewTag[1].replace(/\s+x14ac:[A-Za-z]+="[^"]*"/g, '').replace(/\s*\btabSelected="[^"]*"/, '').trim() : 'workbookViewId="0"',
      pageSetup: sh.pageSetup.replace(/\s+r:id="[^"]*"/, '')
    });
  }

  /** 書式（styles.xml）に、元の書式の表示形式だけ替えた物を足す（本ごとに作る・ひな形は替えない） */
  function Styles(xml) {
    var cx = /<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/.exec(xml);
    if (!cx) throw S.fail('ひな形の書式が読めません。');
    var xfs = cx[2].match(/<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g);
    var xfOf = function (s) { return xfs[s] || added[s - xfs.length] || xfs[0]; }; // 足した書式も元にできる
    var next = 164; var idRe = /numFmtId="(\d+)"/g; var mi;
    var nfs = /<numFmts\b[^>]*>([\s\S]*?)<\/numFmts>/.exec(xml);
    while (nfs && (mi = idRe.exec(nfs[1]))) next = Math.max(next, Number(mi[1]) + 1);
    var added = [], fmts = [], fonts = [], fills = [], borders = [], cache = new Map();
    function withFmt(s, code) {
      var key = s + '|' + code; if (cache.has(key)) return cache.get(key);
      var id = next++;
      fmts.push('<numFmt numFmtId="' + id + '" formatCode="' + P.escAttr(code) + '"/>');
      var x = xfOf(s).replace(/\bnumFmtId="\d+"/, 'numFmtId="' + id + '"');
      x = /\bapplyNumberFormat="/.test(x) ? x.replace(/\bapplyNumberFormat="\d"/, 'applyNumberFormat="1"') : x.replace(/^<xf\b/, '<xf applyNumberFormat="1"');
      var n = xfs.length + added.length; added.push(x); cache.set(key, n); return n;
    }
    /** 元の書式に「縮小して全体を表示」を足した物 */
    function withShrink(s) {
      var key = s + '|縮小'; if (cache.has(key)) return cache.get(key);
      var x = xfOf(s);
      if (/<alignment /.test(x)) x = x.replace(/ ?(wrapText|shrinkToFit)="[^"]*"/g, '').replace(/<alignment/, '<alignment shrinkToFit="1"');
      else if (/\/>$/.test(x)) x = x.replace(/\/>$/, '><alignment shrinkToFit="1"/></xf>');
      else x = x.replace(/^(<xf[^>]*>)/, '$1<alignment shrinkToFit="1"/>');
      x = /applyAlignment="/.test(x) ? x.replace(/applyAlignment="[^"]*"/, 'applyAlignment="1"') : x.replace(/^<xf/, '<xf applyAlignment="1"');
      var n = xfs.length + added.length; added.push(x); cache.set(key, n); return n;
    }
    /** 元の書式の字を小さくして、折り返して中央にそろえた物（狭い列に長い名前を2行で入れる） */
    function withSmallWrap(s, pt) {
      var key = s + '|折返' + pt; if (cache.has(key)) return cache.get(key);
      var fx0 = /<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(xml); var x = withShrink(s); x = xfOf(x);
      var list = fx0 ? fx0[1].match(/<font\b[^>]*\/>|<font\b[^>]*>[\s\S]*?<\/font>/g) : [];
      var base = list[Number((/\bfontId="(\d+)"/.exec(x) || [0, 0])[1])];
      if (base && /<sz val="[^"]*"\/>/.test(base)) {
        x = x.replace(/\bfontId="\d+"/, 'fontId="' + (list.length + fonts.length) + '"').replace(/ applyFont="[^"]*"/, '').replace(/^<xf/, '<xf applyFont="1"');
        fonts.push(base.replace(/<sz val="[^"]*"\/>/, '<sz val="' + pt + '"/>'));
      }
      x = x.replace(/<alignment[^>]*>/, '<alignment horizontal="center" vertical="center" wrapText="1"/>');
      var n = xfs.length + added.length; added.push(x); cache.set(key, n); return n;
    }
    /** 新しい書式: { sz, bold, fill（RGB）, fmt, align, line（細い罫線）, shrink }（カテゴリの進捗のシート） */
    function make(o) {
      var key = JSON.stringify(o); if (cache.has(key)) return cache.get(key);
      var inner = function (tag) { return new RegExp('<' + tag + '\\b[^>]*>([\\s\\S]*?)<\\/' + tag + '>').exec(xml)[1]; };
      var nFont = inner('fonts').match(/<font\b/g).length, nFill = inner('fills').match(/<fill\b/g).length;
      fonts.push('<font>' + (o.bold ? '<b/>' : '') + '<sz val="' + (o.sz || 11) + '"/><color theme="1"/><name val="ＭＳ Ｐゴシック"/><family val="3"/><charset val="128"/></font>');
      if (o.fill) fills.push('<fill><patternFill patternType="solid"><fgColor rgb="FF' + o.fill + '"/><bgColor indexed="64"/></patternFill></fill>');
      if (o.fmt) fmts.push('<numFmt numFmtId="' + (next++) + '" formatCode="' + P.escAttr(o.fmt) + '"/>');
      if (o.line && !borders.length) borders.push('<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>');
      var x = '<xf numFmtId="' + (o.fmt ? next - 1 : 0) + '" fontId="' + (nFont + fonts.length - 1) + '" fillId="' + (o.fill ? nFill + fills.length - 1 : 0) + '" borderId="' + (o.line ? inner('borders').match(/<border\b/g).length : 0) + '" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="' + (o.align || 'left') + '" vertical="center"' + (o.shrink ? ' shrinkToFit="1"' : '') + '/></xf>';
      var n = xfs.length + added.length; added.push(x); cache.set(key, n); return n;
    }
    function grow(y, tag, one, more) { // 字・塗り・罫線の一覧の終わりに足す
      return more.length ? y.replace(new RegExp('<' + tag + '\\b[^>]*>([\\s\\S]*?)<\\/' + tag + '>'), function (m, inner) { return '<' + tag + ' count="' + (inner.match(new RegExp('<' + one + '\\b', 'g')).length + more.length) + '">' + inner + more.join('') + '</' + tag + '>'; }) : y;
    }
    function out() {
      if (!added.length) return xml;
      var y = xml.replace(cx[0], '<cellXfs count="' + (xfs.length + added.length) + '">' + cx[2] + added.join('') + '</cellXfs>');
      y = grow(grow(grow(y, 'fonts', 'font', fonts), 'fills', 'fill', fills), 'borders', 'border', borders);
      if (!fmts.length) return y;
      var nf = /<numFmts count="(\d+)">([\s\S]*?)<\/numFmts>/.exec(y);
      return nf ? y.replace(nf[0], '<numFmts count="' + (Number(nf[1]) + fmts.length) + '">' + nf[2] + fmts.join('') + '</numFmts>')
        : y.replace(/(<styleSheet\b[^>]*>)/, '$1<numFmts count="' + fmts.length + '">' + fmts.join('') + '</numFmts>');
    }
    return { withFmt: withFmt, withShrink: withShrink, withSmallWrap: withSmallWrap, make: make, isGeneral: function (s) { return /numFmtId="0"/.test(xfOf(s)); }, xml: out };
  }

  function dayLabel(iso) { return Number(iso.slice(5, 7)) + '月' + Number(iso.slice(8, 10)) + '日'; }
  /** まとめの行の字: 日の行と同じ月なら見本と同じ「～20日」・月が違えば「～11月30日」 */
  function sumLabel(mDays, firstDay) {
    var last = mDays[mDays.length - 1];
    if (firstDay && last.slice(0, 7) === firstDay.slice(0, 7)) return '～' + Number(last.slice(8, 10)) + '日';
    return '～' + dayLabel(last);
  }
  /** 1枚の紙に入るシートの高さ（pt）: 用紙（A4 とみなす）の縦 − 上下の余白、を印刷の倍率で割る */
  function pagePt(tpl) {
    var ps = tpl.pageSetup || '', pm = tpl.pageMargins || '';
    var num = function (re, s, d) { var m = re.exec(s); return m ? Number(m[1]) : d; };
    var paperIn = /orientation="landscape"/.test(ps) ? 8.27 : 11.69;
    var scale = num(/\bscale="(\d+)"/, ps, 100) / 100;
    var room = (paperIn - num(/\btop="([\d.]+)"/, pm, 0.75) - num(/\bbottom="([\d.]+)"/, pm, 0.75)) * 72;
    return room / scale * 0.97;
  }

  /** 画面が升を引く口（店舗間移動の矢印・表の商品を押して選ぶ。形は form_sample.atOf と同じ）。base＝商品の塊のシートの番号（前に「カテゴリの進捗」があれば 1）・cat＝その進捗のシートの升。find＝その日の実績の行×店の列／hit(シート, 行, 列) */
  function atOf(g, blocks, COL, base, cat) {
    var here = function (sheet) { return sheet === undefined || sheet === base; };
    var idx = {}; (g.mDays.length ? [g.mDays] : []).concat(g.spans).forEach(function (ds, k) { ds.forEach(function (d) { idx[d] = k; }); });
    var rowsOf = function (b, dates) { return Array.from(new Set(dates.map(function (d) { return idx[d]; }).filter(function (k) { return k !== undefined; }))).map(function (k) { return b.acts[k]; }); };
    return {
      row: function (jan, sheet) { var b = here(sheet) ? blocks.find(function (x) { return x.jan === jan; }) : null; return b ? { sheet: base, r: b.d0, c: 2 } : null; }, // 探す欄が飛ぶ先＝商品名の升
      // 届いていない日の印の升（form_sample.atOf と同じ口）: その日の実績の行の、見出し・店の列・合計
      days: function (jan, dates, sheet) { if (!here(sheet)) return []; var b = blocks.find(function (x) { return x.jan === jan; }); return b ? rowsOf(b, dates).reduce(function (l, r) { l.push({ r: r, c: 8 }); for (var c = COL.st0; c <= COL.tot; c++) l.push({ r: r, c: c }); return l; }, []) : []; },
      heads: function (dates, sheet) { return !here(sheet) ? [] : blocks.reduce(function (l, b) { return l.concat(rowsOf(b, dates).map(function (r) { return { r: r, c: 8 }; })); }, []); },
      store: function (code, sheet) { var i = g.stores.findIndex(function (s) { return String(s.code) === String(code); }); return i < 0 ? [] : !here(sheet) ? [{ r: cat.headRow, c: cat.st0 + i }] : blocks.map(function (b) { return { r: b.head, c: COL.st0 + i }; }); },
      tab: function () { return 0; },
      find: function (code, jan, date) { var i = g.stores.findIndex(function (s) { return String(s.code) === String(code); }); var b = blocks.find(function (x) { return x.jan === jan; }); return i >= 0 && b && idx[date] !== undefined ? { sheet: base, r: b.acts[idx[date]], c: COL.st0 + i } : null; },
      link: function (sheet) { return cat && sheet !== base ? cat.links : []; }, // 区分の名前の升 → 日ごとの数のある「〇〇計」の塊
      hit: function (sheet, r, c) { var b = !here(sheet) ? null : blocks.find(function (x) { return x.top <= r && r < x.gap; }); return b ? { jan: b.jan, code: c >= COL.st0 && c <= COL.stN ? String(g.stores[c - COL.st0].code) : '' } : null; }
    };
  }

  /**
   * 本を作る。opts: { area: '首都圏'|'北関東', start（日の列の始まり・無ければ 12/1）, template（ひな形の bytes）または tpl（読んだひな形）, when }
   * 返す: { bytes, fileName, sheets（名前の並び）, formulas（式の数）, asOf, days, mDays }
   */
  async function build(planBook, plan, ledger, opts) {
    opts = opts || {};
    if (!F || !F.gather) throw new Error('form_sample.js を先に読み込んでください（売れた数の数え方を同じにするため）。');
    var tpl = opts.tpl || await loadTemplate(opts.template);
    var g = F.gather(planBook, plan, ledger, opts);
    var lyRows = g.lyMode === 'same'; // 前年同日・前年比の2行
    var items = []; g.cats.forEach(function (c) { c.items.forEach(function (it) { items.push(it); }); });
    // 計画も売れた数も無い商品は出さない（計画 0 の商品で塊を空けない。PO 12/15）。店は、計画が無くても全店を出す（PO 12/23）
    var live = function (cell) { return !!cell && !cell.blank && ((cell.plan || 0) > 0 || cell.q.some(function (x) { return !!x; }) || !!cell.ap || cell.moved); }; // 全部よその店へ移した店も、移動の行を見せるため出す
    items = items.filter(function (it) { return g.stores.some(function (s) { return live(s.cells.get(it.jan)); }); });
    if (!items.length) throw S.fail(opts.area + 'に、' + plan.name + 'の商品がありません。');
    if (!g.stores.length) throw S.fail(opts.area + 'に、' + plan.name + 'を扱う店がありません。');
    var sty = Styles(tpl.styles);
    var nS = g.stores.length;
    var COL = { st0: STORE_COL, stN: STORE_COL + nS - 1, tot: STORE_COL + nS, cs: STORE_COL + nS + 1, ly: STORE_COL + nS + 2, lyr: STORE_COL + nS + 3 }; // ly・lyr＝前年・前年比（PO 12/22）
    var name = 'Ｒ' + (planBook.year - 2018) + plan.name + '計画 (' + opts.area + ')'; // 見本のシート名（Ｒ8シャンメリー計画 (首都圏)）
    var rows = new Map(), merges = [], breaks = [];
    var rateStyle = new Map();

    function srcCol(c) { if (c <= 8) return c; if (c <= COL.stN) return STORE_COL; if (c === COL.tot) return tpl.totalCol; if (c === COL.cs) return tpl.csCol; return null; }
    function rowAt(r, tr) {
      var src = tpl.rows.get(tr) || { attrs: '', cells: new Map() };
      var row = { attrs: src.attrs, cells: new Map() };
      for (var c = 1; c <= COL.cs; c++) { var tc = srcCol(c); if (tc && src.cells.has(tc)) row.cells.set(c, { s: src.cells.get(tc) }); }
      rows.set(r, row); return row;
    }
    function cellOf(r, c) { var row = rows.get(r); var cell = row.cells.get(c); if (!cell) { cell = {}; row.cells.set(c, cell); } return cell; }
    function put(r, c, v) { var cell = cellOf(r, c); cell.v = (v === undefined ? null : v); cell.f = null; } // 値（字は共有の文字＝式にならない）
    function fx(r, c, f) { var cell = cellOf(r, c); cell.f = f; cell.v = null; } // 式（この部品が組んだ物だけ）
    function rate(r, c) { var cell = cellOf(r, c); if (!rateStyle.has(cell.s)) rateStyle.set(cell.s, sty.withFmt(cell.s, RATE_FMT)); cell.s = rateStyle.get(cell.s); }
    var A = function (c, r) { return cn(c) + r; };
    var AD = function (c, r) { return '$' + cn(c) + '$' + r; };
    var rng = function (r) { return A(COL.st0, r) + ':' + A(COL.stN, r); };
    var rowSum = function (r) { return 'SUM(' + rng(r) + ')'; };
    var rowSumB = function (r) { return 'IF(COUNT(' + rng(r) + ')=0,"",SUM(' + rng(r) + '))'; }; // どの店にも数が無い日＝空
    function eachStore(fn) { for (var i = 0; i < nS; i++) fn(COL.st0 + i, g.stores[i]); }
    function codeVal(code) { return /^\d+$/.test(String(code)) ? Number(code) : String(code); }

    var actLabels = (g.mDays.length ? [sumLabel(g.mDays, g.days[0])] : []).concat(g.spans.map(function (ds) { // 「12月1日～20日」のまとめ（11月から売る物）も1行
      return ds.length > 1 ? dayLabel(ds[0]) + '～' + Number(ds[ds.length - 1].slice(8, 10)) + '日' : dayLabel(ds[0]);
    }));
    var actCols = (g.mDays.length ? [0] : []).concat(g.days.map(function (d, i) { return i + 1; })); // gather の列（0＝まとめ）

    function codeRow(r, first) { rowAt(r, first ? T.code1 : T.codeN); eachStore(function (c, s) { put(r, c, codeVal(s.code)); }); }
    function headRow(r) {
      rowAt(r, T.head);
      ['JAN', '品名', '規格', '入数', '納価　', '売価　', '値入率', '納品日'].forEach(function (t, k) { put(r, k + 1, t); });
      eachStore(function (c, s) { put(r, c, s.name); });
      put(r, COL.tot, '合計');
    }
    /** 塊の行番号を決める（納品の行の数 nd・移動の行の数 nm・実績の行の数は全部の塊で同じ） */
    function layout(top, nd, isSum, nm) {
      var b = { top: top, code: top, head: top + 1, d0: top + 2, d1: top + 1 + nd };
      b.buy = b.d1 + 1; b.nm = nm || 0; b.plan = b.buy + 1 + b.nm;
      b.acts = actLabels.map(function (x, k) { return b.plan + 1 + k; });
      b.total = b.plan + 1 + actLabels.length; b.rest = b.total + 1;
      if (isSum) { b.left = b.rest + 1; b.rate = b.left + 1; } else b.rate = b.rest + 1; // 計の塊だけ「送り込みの残り」の行（PO 12/22）
      if (lyRows) { b.lyS = b.rate + 1; b.lyR = b.lyS + 1; b.sales = b.lyR + 1; } else b.sales = b.rate + 1;
      b.avg = b.sales + 1; b.profit = b.avg + 1; b.gap = b.profit + 1;
      return b;
    }
    /** 仕入の合計・計画数・実績・合計〜粗利の行（式と見出し）。total: 全計の塊（商品の塊を足す） */
    function lowerRows(b, total, sumOf) {
      var r = b.buy;
      rowAt(r, T.buy); put(r, 7, '仕入'); put(r, 8, '合計'); merges.push('G' + r + ':G' + b.plan);
      eachStore(function (c) { fx(r, c, 'SUM(' + A(c, b.d0) + ':' + A(c, b.d1) + ')'); });
      fx(r, COL.tot, rowSum(r)); if (!total) put(r, COL.cs, 'ＣＳ');
      r = b.plan; rowAt(r, T.plan); put(r, 8, '計画数');
      eachStore(function (c) { fx(r, c, total ? sumOf(c, 'plan') : A(c, b.buy) + '*' + AD(4, b.d0) + (b.nm ? '+SUM(' + A(c, b.buy + 1) + ':' + A(c, b.buy + b.nm) + ')' : '')); }); // 店舗間移動（個）も足す。元の表の「ほかの商品の入数を指す式」を直す
      fx(r, COL.tot, rowSum(r));
      if (!total) fx(r, COL.cs, 'ROUND(' + A(COL.tot, r) + '/' + A(4, b.d0) + ',1)'); // ケース（割り切れない数で列からはみ出して ### にならないよう小数1桁・PO 12/22）
      b.acts.forEach(function (ar, k) {
        rowAt(ar, k === 0 ? T.act0 : (k === b.acts.length - 1 ? T.actLast : T.actMid));
        put(ar, 8, actLabels[k]);
        fx(ar, COL.tot, rowSumB(ar));
      });
      var a0 = b.acts[0], aN = b.acts[b.acts.length - 1];
      put(a0, 7, '実績'); merges.push('G' + a0 + ':G' + b.profit);
      r = b.total; rowAt(r, T.total); put(r, 8, '合計');
      eachStore(function (c) { fx(r, c, 'SUM(' + A(c, a0) + ':' + A(c, aN) + ')'); });
      fx(r, COL.tot, rowSum(r)); if (!total) put(r, COL.cs, 'ＣＳ');
      r = b.rest; rowAt(r, T.rest); put(r, 8, '残数');
      eachStore(function (c) { fx(r, c, A(c, b.plan) + '-' + A(c, b.total)); });
      fx(r, COL.tot, rowSum(r));
      if (!total) fx(r, COL.cs, 'ROUND(' + A(COL.tot, r) + '/' + A(4, b.d0) + ',1)');
      if (total) { // 送り込みの残り（式は sumBlock で）。狭い列なので、名前は小さい字で2行・行も2行分の高さ
        var lr = rowAt(b.left, T.rest); put(b.left, 8, F.LEFT_LABEL); var lc = cellOf(b.left, 8); lc.s = sty.withSmallWrap(lc.s || 0, 7);
        lr.attrs = lr.attrs.replace(/\s*\b(ht|customHeight)="[^"]*"/g, '') + ' ht="20.25" customHeight="1"';
      }
      r = b.rate; rowAt(r, T.rate); put(r, 8, '消化率');
      rangeOf(COL.st0, COL.tot).forEach(function (c) { fx(r, c, 'IF(N(' + A(c, b.plan) + ')=0,"",' + A(c, b.total) + '/' + A(c, b.plan) + ')'); rate(r, c); });
      if (lyRows) {
        // 前年同日（商品の塊の店の数は、下の商品の段で入れる）・前年比（前年が空か 0 なら空）。書式は 残数・消化率 の行を写す
        r = b.lyS; rowAt(r, T.rest); put(r, 8, '前年同日');
        if (total) eachStore(function (c) { fx(r, c, sumOf(c, 'lyS', true)); });
        fx(r, COL.tot, rowSumB(r));
        r = b.lyR; rowAt(r, T.rate); put(r, 8, '前年比');
        rangeOf(COL.st0, COL.tot).forEach(function (c) { fx(r, c, 'IF(N(' + A(c, b.lyS) + ')=0,"",' + A(c, b.total) + '/' + A(c, b.lyS) + ')'); var cell = cellOf(r, c); cell.s = sty.withFmt(cell.s, LYR_FMT); });
      }
      r = b.sales; rowAt(r, T.sales); put(r, 8, '売上実績');
      if (total) eachStore(function (c) { fx(r, c, sumOf(c, 'sales', true)); });
      fx(r, COL.tot, rowSum(r));
      r = b.avg; rowAt(r, T.avg); put(r, 8, '平均単価');
      rangeOf(COL.st0, COL.tot).forEach(function (c) { fx(r, c, 'IF(N(' + A(c, b.total) + ')=0,"",' + A(c, b.sales) + '/' + A(c, b.total) + ')'); });
      r = b.profit; rowAt(r, T.profit); put(r, 8, '粗利');
      eachStore(function (c) { fx(r, c, total ? sumOf(c, 'profit', true) : 'IF(' + A(c, b.avg) + '="","",(' + A(c, b.avg) + '-' + AD(5, b.d0) + ')*' + A(c, b.total) + ')'); }); // 元の表の「ほかの商品の納価を指す式」を直す
      fx(r, COL.tot, rowSum(r));
      rowAt(b.gap, T.gap);
    }

    var blocks = [], order = [], sums = [], catBlocks = []; var top = 1; // blocks＝商品の塊・sums＝計の塊・order＝並びの順の全部の塊（改ページ用）
    var multi = new Set(items.map(function (it) { return it.category; })).size > 1; // 区分が2つ以上＝区分ごとの計の塊も
    /** 足し上げの塊（区分の計・全計）: parts（商品の塊）を店ごとに足す。おせちの形の「一番下は全計」と同じ */
    /** 数える商品: pick＝{ jan（1品） } か { cat（区分の名前・null＝全部） } */
    function picked(pick, c, it) { return pick.jan ? it.jan === pick.jan : (pick.cat === null || c.name === pick.cat); }
    /** gather の列 i の前年の売れた数（店×商品の和・前年の行が無ければ null） */
    function lyOf(pick, i) {
      var s = 0, any = false;
      g.cats.forEach(function (c) {
        c.items.forEach(function (it) { if (!picked(pick, c, it)) return; g.stores.forEach(function (st) { var cell = st.cells.get(it.jan); var x = cell && cell.lyDay ? cell.lyDay[i] : null; if (x !== null && x !== undefined) { any = true; s += x; } }); });
      });
      return any ? s : null;
    }
    /** 前年同日（前年の日ごとの数と同じ店×商品の、今年の実績の最後の日までの前年の和・無ければ null） */
    function lySameOf(pick, store) { // store＝その店だけ
      var s = 0, any = false; var list = store ? [store] : g.stores;
      g.cats.forEach(function (c) {
        c.items.forEach(function (it) { if (!picked(pick, c, it)) return; list.forEach(function (st) { var cell = st.cells.get(it.jan); if (!cell || !cell.lyDay) return; var x = g.hasLy ? cell.lySame : cell.lyS; if (x !== null && x !== undefined) { any = true; s += x; } }); });
      });
      return any ? s : null;
    }
    /** 塊の右の「前年」「前年比」の2列（PO 12/22）。書式は合計の列を写す。前年比＝今年 ÷ 前年（前年が空か 0・今年の数がまだ無い行は空） */
    function lyCols(b, pick) {
      var like = function (r, c) { cellOf(r, c).s = cellOf(r, COL.tot).s; };
      var ratio = function (r) {
        fx(r, COL.lyr, 'IF(OR(N(' + A(COL.ly, r) + ')=0,' + A(COL.tot, r) + '=""),"",' + A(COL.tot, r) + '/' + A(COL.ly, r) + ')');
        cellOf(r, COL.lyr).s = sty.withFmt(cellOf(b.rate, COL.tot).s, LYR_FMT);
      };
      put(b.head, COL.ly, '前年'); like(b.head, COL.ly); put(b.head, COL.lyr, '前年比'); like(b.head, COL.lyr);
      b.acts.forEach(function (ar, k) {
        put(ar, COL.ly, lyOf(pick, actCols[k])); like(ar, COL.ly); like(ar, COL.lyr); ratio(ar);
      });
      put(b.total, COL.ly, lySameOf(pick)); like(b.total, COL.ly); ratio(b.total); // 前年同日・前年同日比（PO 12/21「前年同日比＝進捗率」）
    }
    function sumBlock(label, parts, cat) {
      var tb = layout(top, 1, true);
      codeRow(tb.code, false); headRow(tb.head);
      rowAt(tb.d0, T.deliv); put(tb.d0, 2, label);
      var sumOf = function (c, key, blankIfNone) {
        var x = parts.map(function (b) { return A(c, b[key]); }).join(',');
        return blankIfNone ? 'IF(COUNT(' + x + ')=0,"",SUM(' + x + '))' : 'SUM(' + x + ')';
      };
      eachStore(function (c) { fx(tb.d0, c, sumOf(c, 'buy')); });
      fx(tb.d0, COL.tot, rowSum(tb.d0));
      lowerRows(tb, true, sumOf);
      // 送り込みの残り: 店の列＝残数がプラスの商品の和・合計の列＝店の和（エリアの合計だけの計画の商品＝エリアで 計画 − 売れた数・マイナスは 0）
      eachStore(function (c) { if (g.areaMode) put(tb.left, c, null); else fx(tb.left, c, parts.map(function (p) { return 'MAX(0,' + A(c, p.rest) + ')'; }).join('+')); });
      fx(tb.left, COL.tot, g.areaMode ? parts.map(function (p) { return 'SUMIF(' + rng(p.rest) + ',">0")' + (p.areaPlan ? '+MAX(0,' + A(COL.tot, p.rest) + '-' + rowSum(p.rest) + ')' : ''); }).join('+') : rowSum(tb.left));
      if (g.areaMode) {
        eachStore(function (c) { put(tb.plan, c, null); put(tb.rest, c, null); });
        fx(tb.plan, COL.tot, 'SUM(' + parts.map(function (b) { return A(COL.tot, b.plan); }).join(',') + ')');
        fx(tb.rest, COL.tot, A(COL.tot, tb.plan) + '-' + A(COL.tot, tb.total));
      }
      eachStore(function (c) { tb.acts.forEach(function (ar, k) { var x = parts.map(function (b) { return A(c, b.acts[k]); }).join(','); fx(ar, c, 'IF(COUNT(' + x + ')=0,"",SUM(' + x + '))'); }); });
      lyCols(tb, { cat: cat });
      tb.label = cat === null ? label : String(cat || ''); tb.cat = cat; sums.push(tb);
      order.push(tb); top = tb.gap + 1;
      return tb;
    }
    /** 1枚めの「カテゴリの進捗」: 区分（終わりに全計）× 店の表を、見る順に縦に並べる。数は2枚めの計の塊を指す式。返す物はシート（P.sheetXml の形）＋ 升の場所 */
    function progress() {
      var A0 = 3, line = { line: true, shrink: true }, on = function (o) { return sty.make(Object.assign({}, line, o)); }; // 店の列の始まり（A＝区分・B＝合計）
      var out = { rows: new Map(), head: null, links: [], rates: [] };
      var row = function (r, ht) { var x = { attrs: ' ht="' + ht + '" customHeight="1"', cells: new Map() }; out.rows.set(r, x); return x.cells; };
      var from = function (b, key, c) { return b[key] ? P.qname(name) + '!' + A(c === 2 ? COL.tot : COL.st0 + c - A0, b[key]) : null; };
      var PCT = '0%', NUM = '#,##0;[Red]-#,##0';
      var tables = [ // key＝計の塊の行・ly＝前年同日の数（塊に行が無い本は、ここで数える）
        { t: '消化率', key: 'rate', fmt: PCT }, { t: '前年同日比', fmt: PCT, ratio: true }, { t: '残数', key: 'rest', fmt: NUM }, { t: '売れた数', key: 'total', fmt: NUM }, { t: '計画数', key: 'plan', fmt: NUM }, { t: '前年同日の売れた数', key: 'lyS', fmt: NUM, ly: true }
      ].filter(function (x) { return !(x.ratio || x.ly) || lySameOf({ cat: null }) !== null; });
      var head = row(1, 24), big = sty.make({ sz: 14, bold: true, shrink: true }); head.set(1, { v: name, s: big }); head.set(A0, { v: CAT_SHEET + (g.asOf ? '（' + dayLabel(g.asOf) + 'まで）' : ''), s: sty.make({ sz: 14, bold: true }) }); // 左の2列は止まる＝題を分けて置く
      var note = row(2, 18); note.set(1, { v: '消化率の色＝計画のある店の平均と比べて', s: sty.make({ sz: 10, shrink: true }) });
      note.set(A0, { v: '進んでいる', s: on({ fill: TINT.up, align: 'center' }) }); note.set(A0 + 1, { v: '遅れている', s: on({ fill: TINT.down, align: 'center' }) }); note.set(A0 + 2, { v: '10 ポイント以上の差', s: sty.make({ sz: 10 }) });
      var r = 4, at = new Map(); // at: 表の名前 → 初めの行
      tables.forEach(function (tb) { at.set(tb.t, r + 1); tb.r = r; r += sums.length + 2; });
      tables.forEach(function (tb) {
        var h = row(tb.r, 20); h.set(1, { v: tb.t, s: on({ sz: 12, bold: true, fill: '92D050' }) }); h.set(2, { v: '合計', s: on({ bold: true, fill: '92D050', align: 'center' }) });
        g.stores.forEach(function (s, i) { h.set(A0 + i, { v: s.name, s: on({ fill: '92D050', align: 'center' }) }); });
        if (!out.head) out.head = tb.r;
        sums.forEach(function (b, k) {
          var rr = tb.r + 1 + k, all = b.cat === null, cells = row(rr, 18), line1 = [];
          cells.set(1, { v: b.label, s: on({ bold: all, fill: all ? 'F2F2F2' : null }) }); out.links.push({ r: rr, c: 1, to: { sheet: 1, r: b.d0, c: 2 } });
          for (var c = 2; c < A0 + nS; c++) {
            var cell = { s: on({ bold: all || c === 2, fill: all || c === 2 ? 'F2F2F2' : null, fmt: tb.fmt, align: 'right' }) }, f = tb.key ? from(b, tb.key, c) : null; cells.set(c, cell);
            if (tb.ratio) { var q = A(c, at.get('売れた数') + k), ly = A(c, at.get('前年同日の売れた数') + k); cell.f = 'IF(N(' + ly + ')=0,"",' + q + '/' + ly + ')'; }
            else if (tb.ly && !f) cell.v = lySameOf({ cat: b.cat }, c === 2 ? null : g.stores[c - A0]);
            else if (!(g.areaMode && c > 2 && (tb.key === 'plan' || tb.key === 'rest'))) cell.f = f; // エリアの合計だけの計画は、店の計画と残数が無い
            if (tb.key === 'rate' && c > 2 && !all) line1.push(cell);
          }
          if (tb.key === 'rate') out.rates.push([line1, k]);
        });
      });
      var cols = '<cols><col min="1" max="1" width="26" customWidth="1"/><col min="2" max="' + (A0 + nS - 1) + '" width="10" customWidth="1"/></cols>';
      var body = { rows: out.rows, merges: ['A1:B1', 'A2:B2'], head: { sheetPr: '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>', view: '<sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"><pane xSplit="2" topLeftCell="C1" activePane="topRight" state="frozen"/><selection pane="topRight" activeCell="C1" sqref="C1"/></sheetView></sheetViews>', sheetFormatPr: '<sheetFormatPr defaultRowHeight="13.5"/>', cols: cols },
        tail: { phoneticPr: '<hyperlinks>' + out.links.map(function (x) { return '<hyperlink ref="' + A(x.c, x.r) + '" location="' + P.escAttr(P.qname(name) + '!' + A(x.to.c, x.to.r)) + '" display="' + P.escAttr(out.rows.get(x.r).cells.get(x.c).v) + '"/>'; }).join('') + '</hyperlinks>', pageMargins: tpl.pageMargins, pageSetup: '<pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/>' },
        headRow: out.head, st0: A0, links: out.links,
        /** 式の答えと、消化率の色（画面に出る％の差で見る） → 式の数 */
        finish: function (calc) {
          var n = 0; out.rows.forEach(function (x, r1) { x.cells.forEach(function (cell, c) { if (cell.f) { n++; cell.v = calc.value(CAT_SHEET, r1, c); } }); });
          var numAt = function (t, k, i) { return Number(out.rows.get(at.get(t) + k).cells.get(A0 + i).v) || 0; };
          out.rates.forEach(function (x) { // 比べる先＝計画のある店だけの平均（合計の率は、計画の無い店で売れた分も入って高く出る）
            var on1 = x[0].map(function (cell, i) { return { cell: cell, i: i }; }).filter(function (y) { return typeof y.cell.v === 'number'; });
            var sold = 0, plan1 = 0; on1.forEach(function (y) { sold += numAt('売れた数', x[1], y.i); plan1 += numAt('計画数', x[1], y.i); });
            on1.forEach(function (y) { var d = Math.round(y.cell.v * 100) - Math.round(sold / plan1 * 100); if (Math.abs(d) >= CAT_GAP) y.cell.s = on({ bold: false, fill: d > 0 ? TINT.up : TINT.down, fmt: PCT, align: 'right' }); });
          });
          return n;
        } };
      return body;
    }
    items.forEach(function (it, bi) {
      var irisu = typeof it.irisu === 'number' && it.irisu > 0 ? it.irisu : 1; // 入数の無い商品は 1（数のまま）
      var dates = new Set();
      var mvDates = new Set(); // 店舗間移動の日（PO 2026-12-22）
      g.stores.forEach(function (s) { ((it.deliv || {})[s.code] || []).forEach(function (x) { if (x[2]) mvDates.add(x[0]); else dates.add(x[0] || ''); }); });
      var ms = Array.from(mvDates).sort();
      var ds = Array.from(dates).sort(); if (!ds.length) ds = [''];
      var b = layout(top, ds.length, false, ms.length); b.jan = it.jan;
      codeRow(b.code, bi === 0); headRow(b.head);
      ds.forEach(function (d, k) {
        var r = b.d0 + k; rowAt(r, T.deliv);
        if (k === 0) {
          put(r, 1, String(it.jan)); put(r, 2, it.name || ''); put(r, 3, it.spec || ''); put(r, 4, irisu);
          var pr = S.priceOf(it, opts.area); put(r, 5, pr.cost); put(r, 6, pr.price); // エリアの値段（PO 12/21）
          fx(r, 7, 'IF(N(' + A(6, r) + ')=0,"",1-' + A(5, r) + '/' + A(6, r) + ')');
        }
        put(r, 8, d ? dayLabel(d) : null);
        eachStore(function (c, s) {
          var cell = s.cells.get(it.jan); if (cell && cell.blank) return; // 閉店・取扱なし＝空ける
          var q = 0, any = false; ((it.deliv || {})[s.code] || []).forEach(function (x) { if (!x[2] && (x[0] || '') === d) { q += x[1]; any = true; } });
          if (any) put(r, c, q / irisu); // 納品はケース（計画数＝ケース×入数）
        });
        fx(r, COL.tot, rowSum(r));
      });
      lowerRows(b, false);
      ms.forEach(function (d, k) { // 移動の行（個・移動元は −・移動先は ＋。計画数に足す）
        var r = b.buy + 1 + k; rowAt(r, T.deliv);
        put(r, 8, '移動 ' + Number(d.slice(5, 7)) + '/' + Number(d.slice(8, 10))); var lc = cellOf(r, 8); lc.s = sty.withShrink(lc.s || 0);
        eachStore(function (c, s) {
          var q = 0, any = false; ((it.deliv || {})[s.code] || []).forEach(function (x) { if (x[2] && x[0] === d) { q += x[1]; any = true; } });
          var cell = cellOf(r, c); cell.s = sty.withFmt(cell.s || 0, MOVE_FMT); if (any) put(r, c, q);
        });
        fx(r, COL.tot, rowSum(r)); var tc = cellOf(r, COL.tot); tc.s = sty.withFmt(tc.s || 0, MOVE_FMT);
      });
      var aP = S.areaPlanOf(it, opts.area);
      b.areaPlan = aP > 0;
      if (aP) { // エリアの合計だけの計画（東北の進捗表・PO 12/21）
        eachStore(function (c, s) { var cell = s.cells.get(it.jan); if (cell && cell.ap) { put(b.plan, c, null); put(b.rest, c, null); } });
        fx(b.plan, COL.tot, rowSum(b.plan) + '+' + aP);
        fx(b.rest, COL.tot, A(COL.tot, b.plan) + '-' + A(COL.tot, b.total));
      }
      (it.olds || []).forEach(function (o, k) { put(b.d0 + 1 + k, 1, '旧 ' + o); var oc = cellOf(b.d0 + 1 + k, 1); oc.s = sty.withShrink(oc.s || 0); }); // 同じ商品の旧JAN（数に合算）を JAN の下に1行に1つ（PO 12/21・列に入らない分は縮小 12/22）
      eachStore(function (c, s) {
        var cell = s.cells.get(it.jan);
        b.acts.forEach(function (ar, k) { put(ar, c, cell ? cell.q[actCols[k]] : null); });
        var amt = null; if (cell) actCols.forEach(function (i) { if (cell.a[i] !== null && cell.a[i] !== undefined) amt = (amt || 0) + cell.a[i]; });
        put(b.sales, c, amt);
        if (lyRows) put(b.lyS, c, cell ? cell.lyS : null); // 前年に行の無い店は空（0 と見せない）
      });
      lyCols(b, { jan: it.jan });
      blocks.push(b); order.push(b); catBlocks.push(b); top = b.gap + 1;
      // 区分の終わり（商品は区分の順に並ぶ＝gather の cats の順）に「〇〇計」（区分が2つ以上の本だけ）
      var next = items[bi + 1];
      if (multi && (!next || next.category !== it.category)) { sumBlock(String(it.category || '') + '計', catBlocks, it.category); catBlocks = []; }
    });
    // 全計（一覧の終わり・商品の塊の足し上げ）
    var tb = sumBlock('全計', blocks, null);
    var last = tb.gap;

    // 改ページ: 塊を2枚に分けない（1枚に入る高さは、ひな形の用紙・余白・倍率から）
    var defH = Number((/defaultRowHeight="([\d.]+)"/.exec(tpl.sheetFormatPr) || [0, 13.5])[1]);
    var htOf = function (r) { var row = rows.get(r); var m = row && /\bht="([\d.]+)"/.exec(row.attrs); return m ? Number(m[1]) : defH; };
    var PAGE = pagePt(tpl), used = 0;
    order.forEach(function (b) {
      var h = 0; for (var r = b.top; r <= b.gap; r++) h += htOf(r);
      if (used && used + h > PAGE) { breaks.push(b.top - 1); used = 0; }
      used += h;
    });

    // 列の幅（ひな形の列を写す）
    var colDef = function (tc) { return tpl.cols.find(function (x) { return x.min <= tc && tc <= x.max; }); };
    var colXml = '<cols>';
    for (var c = 1; c <= COL.lyr; c++) { var def = colDef(c >= COL.cs ? tpl.totalCol : srcCol(c)); if (def) colXml += '<col min="' + c + '" max="' + c + '" ' + def.attrs + '/>'; } // ＣＳ・前年・前年比の列は合計の列と同じ幅
    var tailDef = colDef(tpl.csCol + 1);
    if (tailDef) colXml += '<col min="' + (COL.lyr + 1) + '" max="256" ' + tailDef.attrs + '/>';
    colXml += '</cols>';
    // 表示: 見本と同じ（改ページの見え方・倍率）＋商品の列（A〜H）を固定（店を右へ送っても、どの商品の数かが見える・紙の形は変わらない）
    var view = '<sheetViews><sheetView ' + (multi ? '' : 'tabSelected="1" ') + tpl.viewAttrs + '><pane xSplit="8" topLeftCell="I1" activePane="topRight" state="frozen"/><selection pane="topRight" activeCell="I1" sqref="I1"/></sheetView></sheetViews>';
    var sheet = {
      name: name, rows: rows, merges: merges, breaks: breaks,
      head: { sheetPr: tpl.sheetPr, view: view, sheetFormatPr: tpl.sheetFormatPr, cols: colXml },
      tail: { phoneticPr: tpl.phoneticPr, printOptions: tpl.printOptions, pageMargins: tpl.pageMargins, pageSetup: tpl.pageSetup + tpl.headerFooter }
    };

    // 式の答え（式の字から計算する＝式と答えが食い違わない）
    var prog = null, names = multi ? [CAT_SHEET, name] : [name], base = names.length - 1;
    var calc = C.Calc({
      order: names,
      cell: function (nm, r, c) { var row = (nm === name ? rows : prog.rows).get(r); var x = row && row.cells.get(c); return x ? { v: x.v, f: x.f } : null; }
    });
    var nf = 0, answers = [];
    rows.forEach(function (row, r) { row.cells.forEach(function (cell, c) { if (cell.f) { nf++; answers.push([cell, calc.value(name, r, c)]); } }); });
    answers.forEach(function (x) { x[0].v = x[1]; });
    // 数の升は、列に入らなければ縮小（### にしない・PO 12/22「表示のエラー」）。表示形式の無い割り切れない数（入数に満たない納品のケースなど）は小数1桁で見せる（値は丸めない）
    rows.forEach(function (row) {
      row.cells.forEach(function (cell, c) {
        if (typeof cell.v !== 'number') return;
        var s0 = cell.s || 0;
        if (c >= COL.st0 && Math.abs(cell.v - Math.round(cell.v)) > 1e-9 && sty.isGeneral(s0)) s0 = sty.withFmt(s0, '0.0');
        cell.s = sty.withShrink(s0);
      });
    });
    var sst = new P.Sst(); var out = [{ name: name, xml: P.sheetXml(sheet, sst) }];
    if (multi) { prog = progress(); nf += prog.finish(calc); out.unshift({ name: CAT_SHEET, xml: P.sheetXml(prog, sst) }); }
    var bytes = await P.pack({
      sheets: out, styles: sty.xml(), theme: tpl.theme, sst: sst,
      names: [{ name: '_xlnm.Print_Area', sheet: base, ref: P.qname(name) + '!$A$1:$' + cn(COL.lyr) + '$' + last }], active: 0
    }, { when: opts.when });
    var upto = g.asOf ? ' ' + Number(g.asOf.slice(5, 7)) + '月' + Number(g.asOf.slice(8, 10)) + '日まで' : '';
    return { bytes: bytes, fileName: '消化率表 ' + S.bookLabel(opts.area, plan) + '（本部向け）' + upto + '.xlsx', sheets: names, formulas: nf, asOf: g.asOf, days: g.days, spans: g.spans, mDays: g.mDays, at: atOf(g, blocks, COL, base, prog) };
  }

  var api = { build: build, loadTemplate: loadTemplate };
  if (isNode) module.exports = api; else root.ShokaFormShan = api;
})(typeof window !== 'undefined' ? window : globalThis);

// xlsx を組み立てる部品（外の部品なし・ブラウザと Node で同じ）。
//   書式（styles.xml・theme）は見本から写した物をそのまま使い、シートの XML と共有の文字だけ作る。
//   外のつながり（ほかの本への参照）・壊れた名前・プリンタの設定・calcChain は持ち込まない。
(function (root) {
  'use strict';
  var isNode = typeof module !== 'undefined' && module.exports;
  var Zip = isNode ? require('../vendor/zip.js') : root.YakuinZip;
  var colIndex = (isNode ? require('./xl_calc.js') : root.ShokaCalc).colIndex;

  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function escAttr(s) { return esc(s).replace(/"/g, '&quot;'); }
  function colName(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function ref(r, c) { return colName(c) + r; }

  function Sst() { this.list = []; this.map = new Map(); this.count = 0; }
  Sst.prototype.add = function (t) { t = String(t); this.count++; if (this.map.has(t)) return this.map.get(t); var i = this.list.length; this.list.push(t); this.map.set(t, i); return i; };
  Sst.prototype.xml = function () {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + this.count + '" uniqueCount="' + this.list.length + '">' +
      this.list.map(function (t) { return '<si><t' + (/^\s|\s$/.test(t) ? ' xml:space="preserve"' : '') + '>' + esc(t) + '</t></si>'; }).join('') + '</sst>';
  };

  /** 1つのセル。cell: { s, v, f }（v＝値・式の答え。f＝式。v が文字なら共有の文字へ） */
  function cellXml(r, c, cell, sst) {
    var a = ' r="' + ref(r, c) + '"' + (cell.s !== undefined && cell.s !== null ? ' s="' + cell.s + '"' : '');
    var v = cell.v;
    if (cell.f) {
      var fx = '<f>' + esc(cell.f) + '</f>';
      if (v === null || v === undefined) return '<c' + a + '>' + fx + '</c>';
      if (typeof v === 'object' && v.error) return '<c' + a + ' t="e">' + fx + '<v>' + esc(v.error) + '</v></c>';
      if (typeof v === 'string') return '<c' + a + ' t="str">' + fx + '<v>' + esc(v) + '</v></c>';
      if (typeof v === 'boolean') return '<c' + a + ' t="b">' + fx + '<v>' + (v ? 1 : 0) + '</v></c>';
      return '<c' + a + '>' + fx + '<v>' + numText(v) + '</v></c>';
    }
    if (v === null || v === undefined || v === '') return '<c' + a + '/>';
    if (typeof v === 'number') return '<c' + a + '><v>' + numText(v) + '</v></c>';
    return '<c' + a + ' t="s"><v>' + sst.add(v) + '</v></c>';
  }
  function numText(v) {
    if (typeof v !== 'number' || !isFinite(v)) throw new Error('数でない値（' + v + '）を数のセルに入れようとしました。');
    return String(Math.abs(v) < 1e-12 ? 0 : Number(v.toPrecision(15)));
  }

  /**
   * シートの XML。
   * sh: { head: { sheetPr, view, sheetFormatPr, cols }, rows: Map(r → { attrs, cells: Map(c → cell) }), merges: [ 'A1:B2' ],
   *       tail: { phoneticPr, printOptions, pageMargins, pageSetup }, breaks: [行] }
   */
  function sheetXml(sh, sst) {
    var rs = Array.from(sh.rows.keys()).sort(function (a, b) { return a - b; });
    var maxR = rs.length ? rs[rs.length - 1] : 1; var maxC = 1;
    var body = rs.map(function (r) {
      var row = sh.rows.get(r);
      var cs = Array.from(row.cells.keys()).sort(function (a, b) { return a - b; });
      if (cs.length && cs[cs.length - 1] > maxC) maxC = cs[cs.length - 1];
      var inner = cs.map(function (c) { return cellXml(r, c, row.cells.get(c), sst); }).join('');
      return '<row r="' + r + '"' + (row.attrs || '') + (inner ? '>' + inner + '</row>' : '/>');
    }).join('');
    var h = sh.head; var t = sh.tail || {};
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      (h.sheetPr || '') + '<dimension ref="A1:' + ref(maxR, maxC) + '"/>' + (h.view || '') + (h.sheetFormatPr || '') + (h.cols || '') +
      '<sheetData>' + body + '</sheetData>' +
      (sh.merges && sh.merges.length ? '<mergeCells count="' + sh.merges.length + '">' + sh.merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join('') + '</mergeCells>' : '') +
      (t.conditional || '') + (t.phoneticPr || '') + (t.printOptions || '') + (t.pageMargins || '') + (t.pageSetup || '') +
      (sh.breaks && sh.breaks.length ? '<rowBreaks count="' + sh.breaks.length + '" manualBreakCount="' + sh.breaks.length + '">' + sh.breaks.map(function (b) { return '<brk id="' + b + '" max="16383" man="1"/>'; }).join('') + '</rowBreaks>' : '') +
      '</worksheet>';
  }

  function rangeOf(a, z) { var out = []; for (var i = a; i <= z; i++) out.push(i); return out; }
  function clean(x) { return String(x || '').replace(/\s+x14ac:[A-Za-z]+="[^"]*"/g, ''); }
  /** ひな形のシートを読む（中身は読まず、書式だけ） → { rows: 行→{ attrs, cells: 列→書式 }, cols: 列の幅, 頭と尻の設定 }。maxRow＝読む行の終わり（無ければ全部） */
  function readTemplateSheet(xml, maxRow) {
    var i = xml.indexOf('<sheetData>'), j = xml.indexOf('</sheetData>'); if (i < 0 || j < 0) return null;
    var body = xml.slice(i + 11, j), rows = new Map(), re = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g, m;
    while ((m = re.exec(body))) {
      var r = Number(/\br="(\d+)"/.exec(m[1])[1]); if (maxRow && r > maxRow) continue;
      var attrs = clean(m[1]).replace(/\s*\br="\d+"/, '').replace(/\s*\bspans="[^"]*"/, '').trim();
      var cells = new Map(), rc = /<c r="([A-Z]+)\d+"(?: s="(\d+)")?[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g, mc;
      while ((mc = rc.exec(m[2] || ''))) cells.set(colIndex(mc[1]), mc[2] === undefined ? undefined : Number(mc[2]));
      rows.set(r, { attrs: attrs ? ' ' + attrs : '', cells: cells });
    }
    var cols = [], colsXml = (/<cols>([\s\S]*?)<\/cols>/.exec(xml) || [])[1] || '', rcol = /<col\b([^>]*?)\/>/g, mcol;
    while ((mcol = rcol.exec(colsXml))) cols.push({ min: Number(/min="(\d+)"/.exec(mcol[1])[1]), max: Number(/max="(\d+)"/.exec(mcol[1])[1]), attrs: mcol[1].replace(/\s*\b(min|max)="\d+"/g, '').trim() });
    var pick = function (re2) { var x = re2.exec(xml); return x ? clean(x[0]) : ''; };
    return {
      rows: rows, cols: cols,
      sheetPr: pick(/<sheetPr\b[\s\S]*?<\/sheetPr>|<sheetPr\b[^>]*\/>/), sheetFormatPr: pick(/<sheetFormatPr\b[^>]*\/>/),
      phoneticPr: pick(/<phoneticPr\b[^>]*\/>/), printOptions: pick(/<printOptions\b[^>]*\/>/),
      pageMargins: pick(/<pageMargins\b[^>]*\/>/), pageSetup: pick(/<pageSetup\b[^>]*\/>/), headerFooter: pick(/<headerFooter\b[^>]*\/>/)
    };
  }

  /** シート名を式・名前の中で使う形（いつも ' で囲む） */
  function qname(name) { return "'" + String(name).replace(/'/g, "''") + "'"; }

  /**
   * 本にする。book: { sheets: [{ name, xml }], styles, theme, sst, names: [{ name, sheet（番号）, ref }], active }
   */
  async function pack(book, opts) {
    opts = opts || {};
    var te = new TextEncoder();
    var files = [];
    var add = function (name, text) { files.push({ name: name, bytes: te.encode(text) }); };
    var n = book.sheets.length;
    add('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      book.sheets.map(function (s, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join('') +
      '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>');
    add('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    var now = (opts.when || new Date()).toISOString().replace(/\.\d+Z$/, 'Z');
    add('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>');
    add('docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
      '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>ワークシート</vt:lpstr></vt:variant><vt:variant><vt:i4>' + n + '</vt:i4></vt:variant></vt:vector></HeadingPairs>' +
      '<TitlesOfParts><vt:vector size="' + n + '" baseType="lpstr">' + book.sheets.map(function (s) { return '<vt:lpstr>' + esc(s.name) + '</vt:lpstr>'; }).join('') + '</vt:vector></TitlesOfParts></Properties>');
    var names = (book.names || []).slice().sort(function (a, b) { return a.name < b.name ? -1 : a.name > b.name ? 1 : a.sheet - b.sheet; });
    add('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<workbookPr defaultThemeVersion="166925"/><bookViews><workbookView xWindow="-120" yWindow="-120" windowWidth="29040" windowHeight="15720" activeTab="' + (book.active || 0) + '"/></bookViews><sheets>' +
      book.sheets.map(function (s, i) { return '<sheet name="' + escAttr(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') + '</sheets>' +
      (names.length ? '<definedNames>' + names.map(function (d) { return '<definedName name="' + d.name + '" localSheetId="' + d.sheet + '">' + esc(d.ref) + '</definedName>'; }).join('') + '</definedNames>' : '') +
      '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>');
    add('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      book.sheets.map(function (s, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join('') +
      '<Relationship Id="rId' + (n + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' +
      '<Relationship Id="rId' + (n + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId' + (n + 3) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>');
    book.sheets.forEach(function (s, i) { add('xl/worksheets/sheet' + (i + 1) + '.xml', s.xml); });
    add('xl/theme/theme1.xml', book.theme);
    add('xl/styles.xml', book.styles);
    add('xl/sharedStrings.xml', book.sst.xml());
    return Zip.writeZip(files, { compress: opts.compress !== false, when: opts.when });
  }

  var api = { pack: pack, readTemplateSheet: readTemplateSheet, rangeOf: rangeOf, escAttr: escAttr, sheetXml: sheetXml, Sst: Sst, colName: colName, ref: ref, qname: qname, esc: esc };
  if (isNode) module.exports = api; else root.ShokaPack = api;
})(typeof window !== 'undefined' ? window : globalThis);

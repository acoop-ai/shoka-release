// 式の答えを出す小さな部品（外の部品なし・ブラウザと Node で同じ）。
//   書き出す Excel の式は、ここで計算した答えを <v> に入れる（開いた直後・プレビューでも数が見える）。
//   扱える形: 数・"文字"・セル（A1 / $A$1 / シート名!A1 / 'シート:シート'!A1＝3D）・範囲・+ - * /・単項の -・比べる（= <> < > <= >=）・かっこ
//   関数: SUM・SUMIF（等しい と、数との大小 ">0" など）・MAX・COUNT・N・OR・IF・ROUND・ROUNDDOWN・IFERROR。それ以外は Error（作る側の間違いとして止める）。
(function (root) {
  'use strict';
  var DIV0 = { error: '#DIV/0!' };
  var VALUE = { error: '#VALUE!' };
  function isErr(v) { return v && typeof v === 'object' && v.error; }
  function colIndex(s) { var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n; }

  function tokenize(src) {
    var t = []; var i = 0; var s = String(src);
    while (i < s.length) {
      var ch = s[i];
      if (ch === ' ') { i++; continue; }
      if (ch === '"') { var j = s.indexOf('"', i + 1); if (j < 0) throw new Error('式の文字が閉じていません: ' + s); t.push({ k: 'str', v: s.slice(i + 1, j) }); i = j + 1; continue; }
      if (ch === "'") { // 'シート' または 'シート:シート' の後ろに !
        var q = s.indexOf("'!", i + 1); if (q < 0) throw new Error('シート名が閉じていません: ' + s);
        t.push({ k: 'sheet', v: s.slice(i + 1, q).replace(/''/g, "'") }); i = q + 2; continue;
      }
      var m = /^(\d+(\.\d+)?([eE][-+]?\d+)?)/.exec(s.slice(i));
      if (m && !/^[A-Z]/.test(s.slice(i))) { t.push({ k: 'num', v: Number(m[1]) }); i += m[1].length; continue; }
      m = /^(\$?[A-Z]{1,3}\$?\d+)(:(\$?[A-Z]{1,3}\$?\d+))?/.exec(s.slice(i));
      if (m && !/^[A-Z]+\(/.test(s.slice(i))) { t.push({ k: 'ref', a: m[1], b: m[3] || null }); i += m[0].length; continue; }
      m = /^([A-Z][A-Z0-9.]*)\(/.exec(s.slice(i));
      if (m) { t.push({ k: 'fn', v: m[1] }); i += m[1].length; continue; }
      m = /^([^\s!'"(),:+\-*/=<>&]+)!/.exec(s.slice(i)); // シート名!（かっこ無し）
      if (m) { t.push({ k: 'sheet', v: m[1] }); i += m[0].length; continue; }
      m = /^(<=|>=|<>|[-+*/(),=<>])/.exec(s.slice(i));
      if (m) { t.push({ k: 'op', v: m[1] }); i += m[1].length; continue; }
      throw new Error('式が読めません（' + s.slice(i, i + 10) + '）: ' + s);
    }
    return t;
  }
  function parseRef(a) { var m = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(a); return { c: colIndex(m[1]), r: Number(m[2]) }; }

  /** 式を木にする */
  function parse(src) {
    var t = tokenize(src); var p = 0;
    function peek() { return t[p]; }
    function eat(k, v) { var x = t[p]; if (!x || x.k !== k || (v !== undefined && x.v !== v)) throw new Error('式の形が違います（' + (x ? x.v || x.k : '終わり') + '）: ' + src); p++; return x; }
    function cmp() {
      var a = add();
      while (peek() && peek().k === 'op' && /^(=|<>|<|>|<=|>=)$/.test(peek().v)) { var op = t[p++].v; a = { k: 'bin', op: op, a: a, b: add() }; }
      return a;
    }
    function add() {
      var a = mul();
      while (peek() && peek().k === 'op' && (peek().v === '+' || peek().v === '-')) { var op = t[p++].v; a = { k: 'bin', op: op, a: a, b: mul() }; }
      return a;
    }
    function mul() {
      var a = unary();
      while (peek() && peek().k === 'op' && (peek().v === '*' || peek().v === '/')) { var op = t[p++].v; a = { k: 'bin', op: op, a: a, b: unary() }; }
      return a;
    }
    function unary() {
      if (peek() && peek().k === 'op' && peek().v === '-') { p++; return { k: 'neg', a: unary() }; }
      if (peek() && peek().k === 'op' && peek().v === '+') { p++; return unary(); }
      return prim();
    }
    function prim() {
      var x = peek(); if (!x) throw new Error('式が途中で終わっています: ' + src);
      if (x.k === 'num') { p++; return { k: 'num', v: x.v }; }
      if (x.k === 'str') { p++; return { k: 'str', v: x.v }; }
      if (x.k === 'sheet') { p++; var r = eat('ref'); return refNode(r, x.v); }
      if (x.k === 'ref') { p++; return refNode(x, null); }
      if (x.k === 'fn') {
        p++; eat('op', '('); var args = [];
        if (!(peek() && peek().k === 'op' && peek().v === ')')) { args.push(cmp()); while (peek() && peek().k === 'op' && peek().v === ',') { p++; args.push(cmp()); } }
        eat('op', ')'); return { k: 'fn', name: x.v, args: args };
      }
      if (x.k === 'op' && x.v === '(') { p++; var e = cmp(); eat('op', ')'); return e; }
      throw new Error('式の形が違います（' + (x.v || x.k) + '）: ' + src);
    }
    function refNode(x, sheet) {
      var a = parseRef(x.a); var b = x.b ? parseRef(x.b) : null;
      var sh = sheet; var sh2 = null;
      if (sheet && sheet.indexOf(':') > 0) { sh = sheet.split(':')[0]; sh2 = sheet.split(':')[1]; }
      return { k: b ? 'range' : 'ref', sheet: sh, sheet2: sh2, r1: a.r, c1: a.c, r2: b ? b.r : a.r, c2: b ? b.c : a.c };
    }
    var root = cmp();
    if (p !== t.length) throw new Error('式の終わりに余り（' + (t[p].v || t[p].k) + '）: ' + src);
    return root;
  }

  /**
   * 本（シートの束）の式を計算する。
   * book: { order: [シート名…], cell(sheet, r, c) → { v, f } | null }（f があれば式・v は入れた値）
   * 返す: { value(sheet, r, c) }（式は計算して覚える・循環は止める）
   */
  function Calc(book) {
    var memo = new Map(); var busy = new Set(); var trees = new Map();
    function key(s, r, c) { return s + '\u0000' + r + '\u0000' + c; }
    function value(s, r, c) {
      var k = key(s, r, c);
      if (memo.has(k)) return memo.get(k);
      var cell = book.cell(s, r, c);
      var v;
      if (!cell) v = null;
      else if (cell.f === undefined || cell.f === null) v = cell.v === undefined ? null : cell.v;
      else {
        if (busy.has(k)) throw new Error('式が自分を指しています: ' + s + '!' + r + ',' + c);
        busy.add(k);
        var tree = trees.get(cell.f); if (!tree) { tree = parse(cell.f); trees.set(cell.f, tree); }
        v = ev(tree, s);
        busy.delete(k);
      }
      memo.set(k, v);
      return v;
    }
    function sheetsOf(n, cur) {
      if (!n.sheet) return [cur];
      if (!n.sheet2) return [n.sheet];
      var i = book.order.indexOf(n.sheet), j = book.order.indexOf(n.sheet2);
      if (i < 0 || j < 0) throw new Error('3D の範囲のシートがありません: ' + n.sheet + ':' + n.sheet2);
      return book.order.slice(Math.min(i, j), Math.max(i, j) + 1);
    }
    function cells(n, cur) { // 範囲の値を全部
      var out = [];
      sheetsOf(n, cur).forEach(function (s) {
        for (var r = Math.min(n.r1, n.r2); r <= Math.max(n.r1, n.r2); r++) for (var c = Math.min(n.c1, n.c2); c <= Math.max(n.c1, n.c2); c++) out.push(value(s, r, c));
      });
      return out;
    }
    function num(v) { // 足し引きの値（空＝0・文字の "" は #VALUE!）
      if (isErr(v)) return v;
      if (v === null || v === undefined) return 0;
      if (typeof v === 'number') return v;
      if (typeof v === 'boolean') return v ? 1 : 0;
      if (v === '') return VALUE;
      var x = Number(v); return isFinite(x) ? x : VALUE;
    }
    function ev(n, cur) {
      switch (n.k) {
        case 'num': return n.v;
        case 'str': return n.v;
        case 'ref': { var ss = sheetsOf(n, cur); if (ss.length > 1) throw new Error('3D の参照は SUM の中だけ'); return value(ss[0], n.r1, n.c1); }
        case 'range': throw new Error('範囲は関数の中だけ');
        case 'neg': { var a = num(ev(n.a, cur)); return isErr(a) ? a : -a; }
        case 'bin': {
          var av = ev(n.a, cur), bv = ev(n.b, cur);
          if (/^(=|<>|<|>|<=|>=)$/.test(n.op)) {
            if (isErr(av)) return av; if (isErr(bv)) return bv;
            var x = av === null ? (typeof bv === 'string' ? '' : 0) : av, y = bv === null ? (typeof av === 'string' ? '' : 0) : bv; // 空のセルは "" とも 0 とも等しい（Excel と同じ）
            if (typeof x !== typeof y) return n.op === '<>' ? true : (n.op === '=' ? false : (typeof x === 'string')); // 文字は数より大きい（Excel と同じ）
            switch (n.op) { case '=': return x === y; case '<>': return x !== y; case '<': return x < y; case '>': return x > y; case '<=': return x <= y; default: return x >= y; }
          }
          var a1 = num(av), b1 = num(bv);
          if (isErr(a1)) return a1; if (isErr(b1)) return b1;
          switch (n.op) { case '+': return a1 + b1; case '-': return a1 - b1; case '*': return a1 * b1; default: return b1 === 0 ? DIV0 : a1 / b1; }
        }
        case 'fn': return fn(n, cur);
      }
      throw new Error('式の形が違います');
    }
    function fn(n, cur) {
      var a = n.args;
      switch (n.name) {
        case 'SUM': {
          var s = 0;
          for (var i = 0; i < a.length; i++) {
            var vs = a[i].k === 'range' || (a[i].k === 'ref' && a[i].sheet2) ? cells(a[i], cur) : [ev(a[i], cur)];
            for (var j = 0; j < vs.length; j++) { var v = vs[j]; if (isErr(v)) return v; if (typeof v === 'number') s += v; }
          }
          return s;
        }
        case 'SUMIF': {
          var crit = ev(a[1], cur); var rng = cells(a[0], cur); var sr = cells(a[2] || a[0], cur); var t = 0;
          var cmp = typeof crit === 'string' ? /^(>=|<=|>|<)(-?[0-9.]+)$/.exec(crit) : null; // ">0" など＝数のセルだけを比べる（Excel と同じ）
          var lim = cmp ? Number(cmp[2]) : 0, op = cmp ? cmp[1] : '';
          for (var k = 0; k < rng.length; k++) {
            var hit = cmp ? typeof rng[k] === 'number' && (op === '>' ? rng[k] > lim : op === '<' ? rng[k] < lim : op === '>=' ? rng[k] >= lim : rng[k] <= lim) : rng[k] === crit;
            if (hit && typeof sr[k] === 'number') t += sr[k];
          }
          return t;
        }
        case 'MAX': { // 数・セル・四則だけ（範囲は使わない）
          var mx = null;
          for (var i4 = 0; i4 < a.length; i4++) { var mv = num(ev(a[i4], cur)); if (isErr(mv)) return mv; if (mx === null || mv > mx) mx = mv; }
          return mx === null ? 0 : mx;
        }
        case 'COUNT': { // 数のセルの数（範囲の中の誤り・文字は数えない）
          var cnt = 0;
          for (var i2 = 0; i2 < a.length; i2++) {
            var vs2 = a[i2].k === 'range' || a[i2].k === 'ref' ? cells(a[i2], cur) : [ev(a[i2], cur)];
            for (var j2 = 0; j2 < vs2.length; j2++) if (typeof vs2[j2] === 'number') cnt++;
          }
          return cnt;
        }
        case 'N': { var nv = ev(a[0], cur); if (isErr(nv)) return nv; return typeof nv === 'number' ? nv : nv === true ? 1 : 0; }
        case 'OR': {
          for (var i3 = 0; i3 < a.length; i3++) { var ov = ev(a[i3], cur); if (isErr(ov)) return ov; if (ov === true || (typeof ov === 'number' && ov !== 0)) return true; }
          return false;
        }
        case 'IF': { var c = ev(a[0], cur); if (isErr(c)) return c; var yes = c === true || (typeof c === 'number' && c !== 0); return yes ? ev(a[1], cur) : (a.length > 2 ? ev(a[2], cur) : false); }
        case 'IFERROR': { var v1 = ev(a[0], cur); return isErr(v1) ? ev(a[1], cur) : v1; }
        case 'ROUND': { var x5 = num(ev(a[0], cur)), d5 = num(ev(a[1], cur)); if (isErr(x5)) return x5; var f5 = Math.pow(10, d5); return (x5 < 0 ? -1 : 1) * Math.floor(Math.abs(x5) * f5 + 0.5 + 1e-9) / f5; }
        case 'ROUNDDOWN': { var x = num(ev(a[0], cur)), d = num(ev(a[1], cur)); if (isErr(x)) return x; var f = Math.pow(10, d); return (x < 0 ? -1 : 1) * Math.floor(Math.abs(x) * f + 1e-9) / f; }
      }
      throw new Error('この部品では計算できない関数です: ' + n.name);
    }
    return { value: value };
  }

  var api = { Calc: Calc, parse: parse, isErr: isErr, colIndex: colIndex };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.ShokaCalc = api;
})(typeof window !== 'undefined' ? window : globalThis);

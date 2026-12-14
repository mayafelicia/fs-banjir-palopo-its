// Mesin rumus Excel kecil: membaca rumus dari Excel desain dan menghitungnya di browser.
// Evaluasi malas (hanya sel yang dibutuhkan) dengan memo; memo dihapus tiap kali masukan berubah.
(function (root) {
  'use strict';
  const ERR = (code) => ({ err: code });
  const isErr = (v) => v !== null && typeof v === 'object' && v.err !== undefined;
  const isArr = (v) => Array.isArray(v);
  const NA = ERR('#N/A'), VALUE = ERR('#VALUE!'), DIV0 = ERR('#DIV/0!'), NUM = ERR('#NUM!'), REF = ERR('#REF!');

  // ---------- tokenizer ----------
  function tokenize(s) {
    const t = []; let i = 0;
    const re = {
      ws: /^\s+/,
      str: /^"((?:[^"]|"")*)"/,
      sref: /^(?:'((?:[^']|'')+)'|([A-Za-z0-9_\.]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3})/,
      ref: /^(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![A-Za-z0-9_\(]))/,
      num: /^(\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+(?:[eE][+-]?\d+)?)/,
      fn: /^(?:_xlfn\.|_xlws\.)?([A-Z][A-Z0-9\.]*)\(/,
      bool: /^(TRUE|FALSE)(?![A-Za-z0-9_\(])/,
      err: /^#(N\/A|VALUE!|DIV\/0!|NUM!|REF!|NAME\?)/,
      op: /^(<>|<=|>=|[-+*\/^&=<>%,;(){}:])/
    };
    while (i < s.length) {
      const r = s.slice(i); let m;
      if ((m = re.ws.exec(r))) { i += m[0].length; continue; }
      if ((m = re.str.exec(r))) { t.push({ k: 'str', v: m[1].replace(/""/g, '"') }); i += m[0].length; continue; }
      if ((m = re.sref.exec(r))) { t.push({ k: 'ref', sheet: (m[1] || m[2]).replace(/''/g, "'"), v: m[3] }); i += m[0].length; continue; }
      if ((m = re.fn.exec(r))) { t.push({ k: 'fn', v: m[1] }); i += m[0].length; continue; }
      if ((m = re.bool.exec(r))) { t.push({ k: 'bool', v: m[1] === 'TRUE' }); i += m[0].length; continue; }
      if ((m = re.ref.exec(r))) { t.push({ k: 'ref', sheet: null, v: m[1] }); i += m[0].length; continue; }
      if ((m = re.num.exec(r))) { t.push({ k: 'num', v: parseFloat(m[1]) }); i += m[0].length; continue; }
      if ((m = re.err.exec(r))) { t.push({ k: 'errlit', v: '#' + m[1] }); i += m[0].length; continue; }
      if ((m = re.op.exec(r))) { t.push({ k: 'op', v: m[1] }); i += m[0].length; continue; }
      throw new Error('token? ' + r.slice(0, 30));
    }
    return t;
  }

  function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
  function parseRef(a, sheet) {
    const p = a.replace(/\$/g, '').split(':');
    const one = (x) => { const m = /^([A-Z]+)(\d+)?$/.exec(x); return { c: colNum(m[1]), r: m[2] ? parseInt(m[2]) - 1 : null }; };
    const A = one(p[0]), B = p[1] ? one(p[1]) : A;
    if (A.r === null) return { k: 'range', sheet, r1: 0, c1: A.c, r2: 1e6, c2: B.c, full: true };
    if (!p[1]) return { k: 'cell', sheet, r: A.r, c: A.c };
    return { k: 'range', sheet, r1: Math.min(A.r, B.r), c1: Math.min(A.c, B.c), r2: Math.max(A.r, B.r), c2: Math.max(A.c, B.c) };
  }

  // ---------- parser (precedence climbing) ----------
  function parse(src, sheet) {
    const t = tokenize(src); let p = 0;
    const peek = () => t[p], next = () => t[p++];
    const isOp = (v) => t[p] && t[p].k === 'op' && t[p].v === v;
    const PREC = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
    function expr(minP) {
      let left = unary();
      for (;;) {
        const tk = peek();
        if (!tk || tk.k !== 'op' || PREC[tk.v] === undefined || PREC[tk.v] < minP) break;
        next();
        const pr = PREC[tk.v];
        const right = expr(tk.v === '^' ? pr + 1 : pr + 1);
        left = { k: 'bin', op: tk.v, a: left, b: right };
      }
      return left;
    }
    function unary() {
      if (isOp('-')) { next(); return { k: 'neg', a: unary() }; }
      if (isOp('+')) { next(); return unary(); }
      let e = primary();
      while (isOp('%')) { next(); e = { k: 'bin', op: '/', a: e, b: { k: 'lit', v: 100 } }; }
      return e;
    }
    function primary() {
      const tk = next();
      if (!tk) throw new Error('akhir rumus');
      switch (tk.k) {
        case 'num': return { k: 'lit', v: tk.v };
        case 'str': return { k: 'lit', v: tk.v };
        case 'bool': return { k: 'lit', v: tk.v };
        case 'errlit': return { k: 'lit', v: ERR(tk.v) };
        case 'ref': return parseRef(tk.v, tk.sheet || sheet);
        case 'fn': {
          const args = [];
          if (!isOp(')')) {
            for (;;) {
              if (isOp(',') || isOp(')')) args.push({ k: 'lit', v: null }); else args.push(expr(1));
              if (isOp(',')) { next(); continue; }
              break;
            }
          }
          if (!isOp(')')) throw new Error('kurung ) hilang');
          next();
          return { k: 'fn', name: tk.v, args };
        }
        case 'op':
          if (tk.v === '(') { const e = expr(1); next(); return e; }
          if (tk.v === '{') {
            const rows = [[]];
            for (;;) {
              const neg = isOp('-') ? (next(), -1) : 1;
              const x = next();
              rows[rows.length - 1].push(x.k === 'num' ? neg * x.v : x.v);
              if (isOp(',')) { next(); continue; }
              if (isOp(';')) { next(); rows.push([]); continue; }
              if (isOp('}')) { next(); break; }
            }
            return { k: 'lit', v: rows };
          }
      }
      throw new Error('tak terduga ' + JSON.stringify(tk));
    }
    const ast = expr(1);
    if (p < t.length) throw new Error('sisa token ' + JSON.stringify(t[p]));
    return ast;
  }

  // ---------- coercion ----------
  function toNum(v) {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (isErr(v)) return v;
    if (typeof v === 'string') { const s = v.trim(); if (s !== '' && !isNaN(+s)) return +s; if (/^-?\d{1,3}(\.\d{3})*,\d+$|^-?\d+,\d+$/.test(s)) return +s.replace(/\./g, '').replace(',', '.'); return VALUE; }
    return VALUE;
  }
  function numStr(n) {
    if (Number.isInteger(n)) return String(n);
    let s = n.toPrecision(15); if (s.indexOf('e') < 0 && s.indexOf('.') >= 0) s = s.replace(/0+$/, '').replace(/\.$/, '');
    return s;
  }
  function toStr(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'number') return numStr(v);
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return String(v);
  }
  function toBool(v) {
    if (typeof v === 'boolean') return v;
    if (v === null) return false;
    if (typeof v === 'number') return v !== 0;
    if (typeof v === 'string') { const u = v.toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; return VALUE; }
    return v;
  }
  function cmp(a, b) {
    // Excel: kosong cocok dengan 0 atau "" sesuai jenis lawannya
    if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
    if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
    const rank = (x) => typeof x === 'number' ? 0 : typeof x === 'string' ? 1 : 2;
    if (rank(a) !== rank(b)) return rank(a) - rank(b);
    if (typeof a === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); }
    if (typeof a === 'boolean') { a = +a; b = +b; }
    return a < b ? -1 : a > b ? 1 : 0;
  }
  function flat(v) { if (isArr(v)) { const o = []; for (const r of v) for (const x of r) o.push(x); return o; } return [v]; }
  function map2(a, b, f) {
    if (!isArr(a) && !isArr(b)) return f(a, b);
    const A = isArr(a) ? a : [[a]], B = isArr(b) ? b : [[b]];
    const R = Math.max(A.length, B.length), C = Math.max(A[0].length, B[0].length);
    const out = [];
    for (let i = 0; i < R; i++) { const row = []; for (let j = 0; j < C; j++) {
      const x = A[A.length === 1 ? 0 : i] ? A[A.length === 1 ? 0 : i][A[0].length === 1 ? 0 : j] : NA;
      const y = B[B.length === 1 ? 0 : i] ? B[B.length === 1 ? 0 : i][B[0].length === 1 ? 0 : j] : NA;
      row.push(x === undefined || y === undefined ? NA : f(x, y)); } out.push(row); }
    return out;
  }
  function map1(a, f) { return isArr(a) ? a.map((r) => r.map(f)) : f(a); }
  function arith(op, x, y) {
    if (isErr(x)) return x; if (isErr(y)) return y;
    x = toNum(x); y = toNum(y); if (isErr(x)) return x; if (isErr(y)) return y;
    switch (op) {
      case '+': return x + y; case '-': return x - y; case '*': return x * y;
      case '/': return y === 0 ? DIV0 : x / y;
      case '^': { const r = Math.pow(x, y); return isNaN(r) ? NUM : r; }
    }
  }

  // ---------- date helpers (serial Excel, basis 1899-12-30) ----------
  const D0 = Date.UTC(1899, 11, 30);
  const fromSerial = (n) => new Date(D0 + Math.floor(n) * 864e5);
  const toSerial = (d) => Math.round((d.getTime() - D0) / 864e5);

  // ---------- TEXT / FIXED (format angka gaya Indonesia: titik ribuan, koma desimal) ----------
  function fmtNum(x, dec, group) {
    const s = Math.abs(x).toFixed(dec); let [i, f] = s.split('.');
    if (group) i = i.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
    return (x < 0 && +s !== 0 ? '-' : '') + i + (f ? ',' + f : '');
  }
  function textFmt(x, fmt) {
    if (typeof x !== 'number') return toStr(x);
    const pct = fmt.indexOf('%') >= 0; if (pct) x *= 100;
    const m = /([#0,]*)(?:\.(0+))?/.exec(fmt.replace(/[^#0,\.]/g, ''));
    const dec = m && m[2] ? m[2].length : 0;
    const group = fmt.indexOf(',') >= 0;
    return fmtNum(x, dec, group) + (pct ? '%' : '');
  }

  function wild(pat) {
    return new RegExp('^' + pat.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/\*/g, '.*').replace(/\?/g, '.').replace(/\u0001/g, '\\*') + '$', 'i');
  }
  function crit(c) {
    if (typeof c === 'number') return (v) => typeof v === 'number' && v === c;
    const s = toStr(c); let m = /^(<=|>=|<>|<|>|=)?(.*)$/.exec(s); const op = m[1] || '=', rhs = m[2];
    const n = rhs !== '' && !isNaN(+rhs) ? +rhs : null;
    return (v) => {
      if (n !== null && typeof v === 'number') { switch (op) { case '=': return v === n; case '<>': return v !== n; case '<': return v < n; case '>': return v > n; case '<=': return v <= n; case '>=': return v >= n; } }
      if (op === '=') return rhs === '' ? (v === null || v === '') : (typeof v === 'string' && wild(rhs).test(v));
      if (op === '<>') return rhs === '' ? !(v === null || v === '') : !(typeof v === 'string' && wild(rhs).test(v));
      return false;
    };
  }
  function percentile(arr, k) {
    const a = arr.filter((x) => typeof x === 'number').sort((x, y) => x - y);
    if (!a.length) return NUM; const h = (a.length - 1) * k, lo = Math.floor(h);
    return lo + 1 < a.length ? a[lo] + (h - lo) * (a[lo + 1] - a[lo]) : a[lo];
  }
  function ceilSig(x, s) { if (s === 0) return 0; return Math.ceil(x / s - 1e-12) * s; }
  function roundX(x, d) { const f = Math.pow(10, d); const y = Math.abs(x) * f; return Math.sign(x) * Math.round(y + 1e-9) / f; }

  // ---------- Workbook ----------
  class Book {
    constructor(sheets) {
      this.sheets = sheets; // name -> grid (2D array)
      this.ast = new Map(); this.memo = new Map(); this.over = new Map(); this.busy = new Set();
    }
    key(s, r, c) { return s + '!' + r + ',' + c; }
    raw(s, r, c) { const k = this.key(s, r, c); if (this.fo && this.fo.has(k)) return this.fo.get(k); const g = this.sheets[s]; if (!g || !g[r]) return null; const v = g[r][c]; return v === undefined ? null : v; }
    // nilai biasa menimpa sel; teks berawalan '=' menimpa rumus sel (tetap dihitung, mis. rumus asli + tambahan dari Excel revisi)
    set(s, r, c, v) { const k = this.key(s, r, c); if (!this.fo) this.fo = new Map(); if (typeof v === 'string' && v[0] === '=') { this.over.delete(k); this.fo.set(k, v); this.ast.delete(k); } else { if (this.fo.delete(k)) this.ast.delete(k); this.over.set(k, v); } this.memo.clear(); }
    rawAsli(s, r, c) { const g = this.sheets[s]; if (!g || !g[r]) return null; const v = g[r][c]; return v === undefined ? null : v; }
    reset() { this.over.clear(); if (this.fo) { for (const k of this.fo.keys()) this.ast.delete(k); this.fo.clear(); } this.memo.clear(); }
    get(s, r, c) {
      const k = this.key(s, r, c);
      if (this.over.has(k)) return this.over.get(k);
      if (this.memo.has(k)) return this.memo.get(k);
      const v = this.raw(s, r, c);
      if (typeof v !== 'string' || v[0] !== '=') return v;
      if (this.busy.has(k)) return ERR('#CIRC');
      let a = this.ast.get(k);
      if (!a) { try { a = parse(v.slice(1), s); } catch (e) { a = { k: 'lit', v: ERR('#PARSE ' + e.message) }; } this.ast.set(k, a); }
      this.busy.add(k);
      let out; const sel0 = this.sel; this.sel = { r, c };
      try { out = this.ev(a, s); if (a.k === 'cell' || a.k === 'range') out = this.val(out); if (isArr(out)) out = out[0][0]; if (out === null) out = 0; }
      finally { this.busy.delete(k); this.sel = sel0; }
      this.memo.set(k, out);
      return out;
    }
    // ambil nilai A1, mis. book.A('02_BENDUNG','D27')
    A(s, a1) { const p = parseRef(a1, s); return this.get(s, p.r, p.c); }
    setA(s, a1, v) { const p = parseRef(a1, s); this.set(s, p.r, p.c, v); }
    rangeArr(R) {
      const g = this.sheets[R.sheet] || []; const r2 = R.full ? g.length - 1 : R.r2;
      const out = []; for (let r = R.r1; r <= r2; r++) { const row = []; for (let c = R.c1; c <= R.c2; c++) row.push(this.get(R.sheet, r, c)); out.push(row); }
      return out;
    }
    val(x) { if (x && x.k === 'cell') return this.get(x.sheet, x.r, x.c); if (x && x.k === 'range') return this.rangeArr(x); return x; }
    ev(a, s) {
      switch (a.k) {
        case 'lit': return a.v;
        case 'cell': case 'range': return a; // referensi; di-deref oleh pemakai
        case 'neg': return map1(this.val(this.ev(a.a, s)), (x) => { if (isErr(x)) return x; x = toNum(x); return isErr(x) ? x : -x; });
        case 'bin': {
          const x = this.val(this.ev(a.a, s)), y = this.val(this.ev(a.b, s));
          const op = a.op;
          if ('+-*/^'.indexOf(op) >= 0) return map2(x, y, (p, q) => arith(op, p, q));
          if (op === '&') return map2(x, y, (p, q) => isErr(p) ? p : isErr(q) ? q : toStr(p) + toStr(q));
          return map2(x, y, (p, q) => {
            if (isErr(p)) return p; if (isErr(q)) return q; const c = cmp(p, q);
            switch (op) { case '=': return c === 0; case '<>': return c !== 0; case '<': return c < 0; case '>': return c > 0; case '<=': return c <= 0; case '>=': return c >= 0; }
          });
        }
        case 'fn': return this.call(a.name, a.args, s);
      }
    }
    call(name, args, s) {
      const E = (i) => this.val(this.ev(args[i], s));
      const R = (i) => this.ev(args[i], s);
      const N = (i) => { const v = E(i); return isArr(v) ? map1(v, toNum) : toNum(v); };
      const nums = (vals, fromRange) => {
        const o = [];
        for (const v of vals) for (const x of flat(v)) {
          if (isErr(x)) return x;
          if (typeof x === 'number') o.push(x);
          else if (!fromRange && typeof x === 'boolean') o.push(+x);
        }
        return o;
      };
      const lazy = (i) => {
        const r = R(i);
        if (r && r.k === 'range') {
          const g = this.sheets[r.sheet] || []; const r2 = r.full ? g.length - 1 : r.r2; const nc = r.c2 - r.c1 + 1, nr = Math.max(0, r2 - r.r1 + 1);
          return { n: nr * nc, at: (k) => { const v = this.get(r.sheet, r.r1 + Math.floor(k / nc), r.c1 + (k % nc)); return v === null ? null : v; } };
        }
        const a = flat(this.val(r)); return { n: a.length, at: (k) => a[k] };
      };
      const allArgs = () => args.map((_, i) => { const r = R(i); return { v: this.val(r), rng: r && (r.k === 'range' || isArr(this.val(r))) }; });
      const unary = (f) => { const v = N(0); return map1(v, (x) => isErr(x) ? x : (() => { const r = f(x); return isNaN(r) || !isFinite(r) ? NUM : r; })()); };
      switch (name) {
        case 'IF': {
          const c = E(0);
          if (isArr(c)) { const t = args.length > 1 ? E(1) : true, f = args.length > 2 ? E(2) : false;
            return map2(map2(c, t, (cc, tt) => [cc, tt]), f, (ct, ff) => { const b = toBool(ct[0]); return isErr(b) ? b : b ? ct[1] : ff; }); }
          if (isErr(c)) return c; const b = toBool(c); if (isErr(b)) return b;
          return b ? (args.length > 1 ? E(1) : true) : (args.length > 2 ? E(2) : false);
        }
        case 'IFERROR': { const v = E(0); if (isArr(v)) { const alt = E(1); return map1(v, (x) => isErr(x) ? alt : x); } return isErr(v) ? E(1) : v; }
        case 'ISERROR': return map1(E(0), isErr);
        case 'ISNUMBER': return map1(E(0), (x) => typeof x === 'number');
        case 'NA': return NA;
        case 'N': { const v = E(0); const x = isArr(v) ? flat(v)[0] : v; return isErr(x) ? x : typeof x === 'number' ? x : typeof x === 'boolean' ? +x : 0; }
        case 'AND': case 'OR': {
          let res = name === 'AND';
          for (let i = 0; i < args.length; i++) for (const x of flat(E(i))) {
            if (isErr(x)) return x; if (x === null || typeof x === 'string') continue;
            const b = toBool(x); res = name === 'AND' ? res && b : res || b;
          }
          return res;
        }
        case 'MAX': case 'MIN': {
          const all = allArgs(); const o = [];
          for (const a of all) { const n = nums([a.v], a.rng); if (isErr(n)) return n; o.push(...n); }
          if (!o.length) return 0; return name === 'MAX' ? Math.max(...o) : Math.min(...o);
        }
        case 'SUM': case 'AVERAGE': case 'COUNTA': {
          const all = allArgs(); const o = []; let cnt = 0;
          for (const a of all) { if (name === 'COUNTA') { for (const x of flat(a.v)) if (x !== null && x !== '') cnt++; continue; }
            const n = nums([a.v], a.rng); if (isErr(n)) return n; o.push(...n); }
          if (name === 'COUNTA') return cnt;
          const sm = o.reduce((p, q) => p + q, 0); return name === 'SUM' ? sm : (o.length ? sm / o.length : DIV0);
        }
        case 'COUNT': { let cnt = 0; for (const a of allArgs()) for (const x of flat(a.v)) if (typeof x === 'number') cnt++; return cnt; }
        case 'STDEV': case 'STDEV.S': case 'STDEVP': case 'STDEV.P': case 'VAR': case 'VAR.S': case 'VARP': case 'VAR.P': {
          const o = []; for (const a of allArgs()) { const n = nums([a.v], a.rng); if (isErr(n)) return n; o.push(...n); }
          const pop = /P$/.test(name), k = o.length - (pop ? 0 : 1); if (k <= 0) return DIV0;
          const mu = o.reduce((p, q) => p + q, 0) / o.length, v = o.reduce((p, q) => p + (q - mu) * (q - mu), 0) / k;
          return /^VAR/.test(name) ? v : Math.sqrt(v);
        }
        case 'SUMPRODUCT': {
          const arrs = args.map((_, i) => { const v = E(i); return isArr(v) ? v : [[v]]; });
          let tot = 0;
          for (let i = 0; i < arrs[0].length; i++) for (let j = 0; j < arrs[0][0].length; j++) {
            let p = 1; for (const A of arrs) { const x = A[i] ? A[i][j] : 0; if (isErr(x)) return x; p *= typeof x === 'number' ? x : (typeof x === 'boolean' && arrs.length === 1 ? 0 : 0); } tot += p; }
          return tot;
        }
        case 'COUNTIF': case 'COUNTIFS': {
          // rentang kriteria dibaca malas: sel berikutnya hanya dihitung untuk baris yang masih lolos
          let mask = null, n = 0;
          for (let i = 0; i < args.length; i += 2) {
            const L = lazy(i), f = crit(E(i + 1));
            if (!mask) { n = L.n; mask = new Array(n).fill(true); }
            for (let k = 0; k < n; k++) if (mask[k] && !f(L.at(k))) mask[k] = false;
          }
          let cnt = 0; for (let k = 0; k < n; k++) if (mask[k]) cnt++;
          return cnt;
        }
        case 'SUMIF': { // SUMIF(rentang, kriteria, [rentang jumlah])
          const L = lazy(0), f = crit(E(1)), S = args.length > 2 ? lazy(2) : L; let tot = 0;
          for (let k = 0; k < L.n; k++) if (f(L.at(k))) { const x = S.at(k); if (isErr(x)) return x; if (typeof x === 'number') tot += x; }
          return tot;
        }
        case 'AVERAGEIF': { // AVERAGEIF(rentang, kriteria, [rentang rerata]); tanpa yang lolos = #DIV/0!
          const L = lazy(0), f = crit(E(1)), S = args.length > 2 ? lazy(2) : L; let tot = 0, n = 0;
          for (let k = 0; k < L.n; k++) if (f(L.at(k))) { const x = S.at(k); if (isErr(x)) return x; if (typeof x === 'number') { tot += x; n++; } }
          return n ? tot / n : DIV0;
        }
        case 'AVERAGEIFS': { // AVERAGEIFS(rentang rerata, rentang1, kriteria1, ...)
          const S = lazy(0); const mask = new Array(S.n).fill(true);
          for (let i = 1; i < args.length; i += 2) { const L = lazy(i), f = crit(E(i + 1)); for (let k = 0; k < S.n; k++) if (mask[k] && !f(L.at(k))) mask[k] = false; }
          let tot = 0, n = 0; for (let k = 0; k < S.n; k++) if (mask[k]) { const x = S.at(k); if (isErr(x)) return x; if (typeof x === 'number') { tot += x; n++; } }
          return n ? tot / n : DIV0;
        }
        case 'SUMIFS': { // SUMIFS(rentang jumlah, rentang1, kriteria1, ...)
          const S = lazy(0); const mask = new Array(S.n).fill(true);
          for (let i = 1; i < args.length; i += 2) { const L = lazy(i), f = crit(E(i + 1)); for (let k = 0; k < S.n; k++) if (mask[k] && !f(L.at(k))) mask[k] = false; }
          let tot = 0; for (let k = 0; k < S.n; k++) if (mask[k]) { const x = S.at(k); if (isErr(x)) return x; if (typeof x === 'number') tot += x; }
          return tot;
        }
        case 'MAXIFS': case 'MINIFS': { // MAXIFS(rentang nilai, rentang1, kriteria1, ...); tanpa yang lolos = 0 (sama Excel)
          const S = lazy(0); const mask = new Array(S.n).fill(true);
          for (let i = 1; i < args.length; i += 2) { const L = lazy(i), f = crit(E(i + 1)); for (let k = 0; k < S.n; k++) if (mask[k] && !f(L.at(k))) mask[k] = false; }
          let m = null; for (let k = 0; k < S.n; k++) if (mask[k]) { const x = S.at(k); if (isErr(x)) return x; if (typeof x === 'number') m = m === null ? x : (name === 'MAXIFS' ? Math.max(m, x) : Math.min(m, x)); }
          return m === null ? 0 : m;
        }
        case 'INDEX': {
          let arr = E(0); if (!isArr(arr)) arr = [[arr]];
          let r = args.length > 1 ? toNum(E(1)) : 1, c = args.length > 2 ? toNum(E(2)) : null;
          if (isErr(r)) return r; if (isErr(c)) return c;
          r = Math.trunc(r);
          if (c === null) { if (arr.length === 1) { c = r; r = 1; } else c = 1; }
          c = Math.trunc(c);
          if (r < 0 || c < 0 || r > arr.length || c > arr[0].length) return REF;
          if (r === 0 && c === 0) return arr;
          if (r === 0) return arr.map((row) => [row[c - 1]]);
          if (c === 0) return [arr[r - 1].slice()];
          const v = arr[r - 1][c - 1]; return v === undefined ? null : v;
        }
        case 'MATCH': {
          const v = E(0); const rng = flat(E(1)); const t = args.length > 2 ? toNum(E(2)) : 1;
          if (isErr(v)) return v;
          if (t === 0) {
            const re = typeof v === 'string' && /[*?]/.test(v) ? wild(v) : null;
            for (let i = 0; i < rng.length; i++) { const x = rng[i]; if (re ? (typeof x === 'string' && re.test(x)) : (x !== null && cmp(x, v) === 0 && typeof x === typeof v)) return i + 1; }
            return NA;
          }
          // pencarian biner seperti Excel (data dianggap terurut)
          let lo = 0, hi = rng.length - 1, ans = -1;
          const ok = (x) => x !== null && !isErr(x) && typeof x === typeof v;
          if (t > 0) {
            while (lo <= hi) { const mid = (lo + hi) >> 1; let m = mid; while (m <= hi && !ok(rng[m])) m++;
              if (m > hi) { hi = mid - 1; continue; }
              if (cmp(rng[m], v) <= 0) { ans = m; lo = m + 1; } else hi = mid - 1; }
          } else {
            while (lo <= hi) { const mid = (lo + hi) >> 1; let m = mid; while (m <= hi && !ok(rng[m])) m++;
              if (m > hi) { hi = mid - 1; continue; }
              if (cmp(rng[m], v) >= 0) { ans = m; lo = m + 1; } else hi = mid - 1; }
          }
          return ans < 0 ? NA : ans + 1;
        }
        case 'VLOOKUP': case 'HLOOKUP': { // pencarian tabel: tepat (FALSE) atau mendekati (data terurut naik)
          const v = E(0); if (isErr(v)) return v; let tb = E(1); if (!isArr(tb)) tb = [[tb]];
          const k = Math.trunc(toNum(E(2))); const dekat = args.length > 3 ? toBool(E(3)) : true; const H = name === 'HLOOKUP';
          const n = H ? tb[0].length : tb.length, kunci = (i) => (H ? tb[0][i] : tb[i][0]), ambil = (i) => { const x = H ? (tb[k - 1] || [])[i] : tb[i][k - 1]; return x === undefined ? null : x; };
          if (!(k >= 1) || k > (H ? tb.length : tb[0].length)) return k < 1 ? VALUE : REF;
          if (!dekat) { const re = typeof v === 'string' && /[*?]/.test(v) ? wild(v) : null;
            for (let i = 0; i < n; i++) { const x = kunci(i); if (re ? (typeof x === 'string' && re.test(x)) : (x !== null && typeof x === typeof v && cmp(x, v) === 0)) return ambil(i); }
            return NA; }
          let ans = -1; for (let i = 0; i < n; i++) { const x = kunci(i); if (x === null || isErr(x) || typeof x !== typeof v) continue; if (cmp(x, v) <= 0) ans = i; else break; }
          return ans < 0 ? NA : ambil(ans);
        }
        case 'SUBSTITUTE': { const t = E(0); if (isErr(t)) return t; const s0 = toStr(t), a0 = toStr(E(1)), b0 = toStr(E(2));
          if (a0 === '') return s0;
          if (args.length > 3) { const ke = Math.trunc(toNum(E(3))); let i = -1; for (let c = 0; c < ke; c++) { i = s0.indexOf(a0, i + 1); if (i < 0) return s0; } return s0.slice(0, i) + b0 + s0.slice(i + a0.length); }
          return s0.split(a0).join(b0); }
        case 'ROW': case 'COLUMN': { // tanpa argumen = sel yang sedang dihitung
          if (!args.length) { const p = this.sel || { r: 0, c: 0 }; return (name === 'ROW' ? p.r : p.c) + 1; }
          const r = R(0); if (r && (r.k === 'cell' || r.k === 'range')) return (name === 'ROW' ? r.r1 !== undefined ? r.r1 : r.r : r.c1 !== undefined ? r.c1 : r.c) + 1; return VALUE; }
        case 'ROWS': { const r = R(0); if (r && r.k === 'range') return (r.full ? (this.sheets[r.sheet] || []).length - r.r1 : r.r2 - r.r1 + 1); if (r && r.k === 'cell') return 1; const v = this.val(r); return isArr(v) ? v.length : 1; }
        case 'CHOOSE': { const i = toNum(E(0)); if (isErr(i)) return i; if (i < 1 || i >= args.length) return VALUE; return E(Math.trunc(i)); }
        case 'SEARCH': { const f = toStr(E(0)), w = toStr(E(1)); const st = args.length > 2 ? toNum(E(2)) : 1;
          const re = new RegExp(f.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.'), 'i');
          const m = re.exec(w.slice(st - 1)); return m ? m.index + st : VALUE; }
        case 'LEFT': { const v = toStr(E(0)); const n = args.length > 1 ? toNum(E(1)) : 1; return v.slice(0, n); }
        case 'RIGHT': { const v = toStr(E(0)); const n = args.length > 1 ? toNum(E(1)) : 1; return n <= 0 ? '' : v.slice(-n); }
        case 'MID': { const v = toStr(E(0)); const st0 = toNum(E(1)), n = toNum(E(2)); if (!(st0 >= 1) || n < 0) return VALUE; return v.substr(st0 - 1, n); }
        case 'LEN': { const v = E(0); if (isErr(v)) return v; return toStr(v).length; }
        case 'TRIM': { const v = E(0); if (isErr(v)) return v; return toStr(v).trim().replace(/ +/g, ' '); }
        case 'VALUE': { const v = E(0); if (typeof v === 'number') return v; const s2 = toStr(v).trim(); if (s2 === '' || isNaN(+s2)) return VALUE; return +s2; }
        case 'TEXT': { const v = E(0); if (isErr(v)) return v; return textFmt(toNum(v), toStr(E(1))); }
        case 'FIXED': { const v = toNum(E(0)); if (isErr(v)) return v; const d = args.length > 1 ? toNum(E(1)) : 2; const nc = args.length > 2 ? toBool(E(2)) : false;
          return fmtNum(roundX(v, d), Math.max(0, d), !nc); }
        case 'MONTH': return map1(E(0), (x) => { if (isErr(x)) return x; const n = toNum(x); return isErr(n) ? n : fromSerial(n).getUTCMonth() + 1; });
        case 'EDATE': { const d = fromSerial(toNum(E(0))), m = Math.trunc(toNum(E(1)));
          const y = d.getUTCFullYear(), mo = d.getUTCMonth() + m, day = d.getUTCDate();
          const last = new Date(Date.UTC(y, mo + 1, 0)).getUTCDate();
          return toSerial(new Date(Date.UTC(y, mo, Math.min(day, last)))); }
        case 'PERCENTILE': { const a = flat(E(0)); for (const x of a) if (isErr(x)) return x; return percentile(a, toNum(E(1))); }
        case 'ARRAYFORMULA': return E(0);
        case 'ROUND': { const x = N(0), d = toNum(E(1)); if (isErr(x)) return x; return roundX(x, d); }
        case 'ROUNDUP': case 'ROUNDDOWN': { const x = N(0), d = toNum(E(1)); if (isErr(x)) return x; const f = Math.pow(10, d); const y = Math.abs(x) * f;
          return Math.sign(x) * (name === 'ROUNDUP' ? Math.ceil(y - 1e-9) : Math.floor(y + 1e-9)) / f; }
        case 'CEILING': { const x = N(0), sg = args.length > 1 ? toNum(E(1)) : 1; if (isErr(x)) return x; if (isErr(sg)) return sg; return ceilSig(x, sg); }
        case 'INT': return unary(Math.floor);
        case 'MROUND': { const x = N(0), m = toNum(E(1)); if (isErr(x)) return x; if (m === 0) return 0; return Math.round(x / m + 1e-12) * m; }
        // tanggal sebagai nomor seri Excel (hari sejak 30-12-1899)
        case 'DATE': { const y = N(0), m = N(1), d = N(2); for (const v of [y, m, d]) if (isErr(v)) return v; return (Date.UTC(Math.trunc(y), Math.trunc(m) - 1, Math.trunc(d)) - Date.UTC(1899, 11, 30)) / 86400000; }
        case 'EOMONTH': { const x = N(0), k = N(1); if (isErr(x)) return x; if (isErr(k)) return k; const t = new Date(Date.UTC(1899, 11, 30) + Math.floor(x) * 86400000); return (Date.UTC(t.getUTCFullYear(), t.getUTCMonth() + Math.trunc(k) + 1, 0) - Date.UTC(1899, 11, 30)) / 86400000; }
        case 'DAY': case 'MONTH': case 'YEAR': { const x = N(0); if (isErr(x)) return x; const t = new Date(Date.UTC(1899, 11, 30) + Math.floor(x) * 86400000); return name === 'DAY' ? t.getUTCDate() : name === 'MONTH' ? t.getUTCMonth() + 1 : t.getUTCFullYear(); }
        case 'ABS': return unary(Math.abs);
        case 'SQRT': return unary(Math.sqrt);
        case 'SIN': return unary(Math.sin); case 'COS': return unary(Math.cos); case 'TAN': return unary(Math.tan);
        case 'ASIN': return unary(Math.asin); case 'ACOS': return unary(Math.acos); case 'ATAN': return unary(Math.atan);
        case 'TANH': return unary(Math.tanh); case 'ACOSH': return unary(Math.acosh); case 'SINH': return unary(Math.sinh); case 'COSH': return unary(Math.cosh); case 'ASINH': return unary(Math.asinh);
        case 'LN': return unary(Math.log); case 'EXP': return unary(Math.exp); case 'LOG10': return unary(Math.log10);
        case 'RADIANS': return unary((x) => x * Math.PI / 180);
        case 'DEGREES': return unary((x) => x * 180 / Math.PI);
        case 'PI': return Math.PI;
      }
      return ERR('#NAME? ' + name);
    }
  }

  const api = { Book, parse, isErr, fmtNum };
  if (typeof module !== 'undefined') module.exports = api; else root.XL = api;
})(this);

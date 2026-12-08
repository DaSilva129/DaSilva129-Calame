/* Calame · moteur de formules du tableur (sans dépendance).
 * Syntaxe Excel : opérateurs, références (A1, $A$1, A1:B3, Feuille!A1), ~70 fonctions courantes.
 * Les erreurs sont stockées avec les codes du fichier (#DIV/0!, #VALUE!...) et affichées en français. */
(() => {
  'use strict';

  const ERR_FR = { '#VALUE!': '#VALEUR!', '#NAME?': '#NOM?', '#NUM!': '#NOMBRE!', '#CIRC!': '#CIRC!' };
  const err = (e) => ({ e });
  const isErr = (v) => v !== null && typeof v === 'object' && !Array.isArray(v) && 'e' in v;
  const isRange = (v) => v !== null && typeof v === 'object' && Array.isArray(v.rows);
  const MAX_AREA = 200000;

  const colIndex = (s) => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; };
  const colName = (n) => { let s = ''; for (let k = n + 1; k > 0; k = Math.floor((k - 1) / 26)) s = String.fromCharCode(65 + ((k - 1) % 26)) + s; return s; };
  const addr = (r, c) => `${colName(c)}${r + 1}`;

  const RE_SHEET = /^(?:'((?:[^']|'')+)'|([A-Za-zÀ-ÿ_][\wÀ-ÿ.]*))!/;
  const RE_CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)/;
  const RE_NUM = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/;
  const RE_NAME = /^[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*/;

  /* ---------- Analyse lexicale ---------- */
  function tokenize(src) {
    const toks = [];
    let i = 0;
    const cellAt = (pos, sheet) => {
      const m = RE_CELL.exec(src.slice(pos));
      if (!m || /[\w(]/.test(src[pos + m[0].length] || '')) return null;
      const ref = { t: 'ref', sheet, abs: [m[3] === '$', m[1] === '$'], r: Number(m[4]) - 1, c: colIndex(m[2]), start: pos, end: pos + m[0].length }; // abs = [ligne figée, colonne figée]
      if (src[ref.end] === ':') {
        const m2 = RE_CELL.exec(src.slice(ref.end + 1));
        if (m2 && !/[\w(]/.test(src[ref.end + 1 + m2[0].length] || '')) {
          ref.r2 = Number(m2[4]) - 1;
          ref.c2 = colIndex(m2[2]);
          ref.abs2 = [m2[3] === '$', m2[1] === '$'];
          ref.end = ref.end + 1 + m2[0].length;
        }
      }
      return ref;
    };
    while (i < src.length) {
      const ch = src[i];
      if (/\s/.test(ch)) { i++; continue; }
      if (ch === '"') {
        let j = i + 1;
        let s = '';
        while (j < src.length) {
          if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; }
          s += src[j++];
        }
        toks.push({ t: 'str', v: s, start: i, end: j + 1 });
        i = j + 1;
        continue;
      }
      const rest = src.slice(i);
      const num = RE_NUM.exec(rest);
      if (num && /[\d.]/.test(ch)) { toks.push({ t: 'num', v: Number(num[0]), start: i, end: i + num[0].length }); i += num[0].length; continue; }
      const sh = RE_SHEET.exec(rest);
      if (sh) {
        const name = sh[1] ? sh[1].replace(/''/g, "'") : sh[2];
        const ref = cellAt(i + sh[0].length, name);
        if (ref) { toks.push(ref); i = ref.end; continue; }
        toks.push({ t: 'err', v: '#REF!', start: i, end: i + sh[0].length }); i += sh[0].length; continue;
      }
      const nm = RE_NAME.exec(rest);
      if (nm) {
        const after = src[i + nm[0].length];
        if (after === '(') { toks.push({ t: 'fn', v: nm[0].toUpperCase(), start: i, end: i + nm[0].length }); i += nm[0].length; continue; }
        const ref = cellAt(i, null);
        if (ref) { toks.push(ref); i = ref.end; continue; }
        const up = nm[0].toUpperCase();
        if (['TRUE', 'FALSE', 'VRAI', 'FAUX'].includes(up)) toks.push({ t: 'bool', v: up === 'TRUE' || up === 'VRAI', start: i, end: i + nm[0].length });
        else toks.push({ t: 'name', v: nm[0], start: i, end: i + nm[0].length });
        i += nm[0].length;
        continue;
      }
      if (ch === '$') {
        const ref = cellAt(i, null);
        if (ref) { toks.push(ref); i = ref.end; continue; }
      }
      const two = src.slice(i, i + 2);
      if (['<>', '<=', '>='].includes(two)) { toks.push({ t: 'op', v: two, start: i, end: i + 2 }); i += 2; continue; }
      if ('+-*/^&=<>%'.includes(ch)) { toks.push({ t: 'op', v: ch, start: i, end: i + 1 }); i++; continue; }
      if (ch === '(') { toks.push({ t: 'lp', start: i, end: i + 1 }); i++; continue; }
      if (ch === ')') { toks.push({ t: 'rp', start: i, end: i + 1 }); i++; continue; }
      if (ch === ',' || ch === ';') { toks.push({ t: 'sep', start: i, end: i + 1 }); i++; continue; }
      throw new Error(`Caractère inattendu « ${ch} »`);
    }
    return toks;
  }

  /* ---------- Analyse syntaxique (descente récursive, priorités Excel) ---------- */
  function parse(src) {
    const toks = tokenize(src);
    let p = 0;
    const peek = () => toks[p];
    const isOp = (...ops) => peek() && peek().t === 'op' && ops.includes(peek().v);
    const expect = (t) => { if (!peek() || peek().t !== t) throw new Error('Syntaxe incorrecte'); return toks[p++]; };

    function expr() {
      let a = concat();
      while (isOp('=', '<>', '<', '>', '<=', '>=')) { const op = toks[p++].v; a = { k: 'bin', op, a, b: concat() }; }
      return a;
    }
    function concat() {
      let a = additive();
      while (isOp('&')) { p++; a = { k: 'bin', op: '&', a, b: additive() }; }
      return a;
    }
    function additive() {
      let a = mult();
      while (isOp('+', '-')) { const op = toks[p++].v; a = { k: 'bin', op, a, b: mult() }; }
      return a;
    }
    function mult() {
      let a = power();
      while (isOp('*', '/')) { const op = toks[p++].v; a = { k: 'bin', op, a, b: power() }; }
      return a;
    }
    function power() {
      let a = unary();
      while (isOp('^')) { p++; a = { k: 'bin', op: '^', a, b: unary() }; }
      return a;
    }
    function unary() {
      if (isOp('-', '+')) { const op = toks[p++].v; return { k: 'un', op, a: unary() }; }
      return percent();
    }
    function percent() {
      let a = primary();
      while (isOp('%')) { p++; a = { k: 'pct', a }; }
      return a;
    }
    function primary() {
      const t = peek();
      if (!t) throw new Error('Formule incomplète');
      if (t.t === 'num' || t.t === 'str' || t.t === 'bool') { p++; return { k: 'lit', v: t.v }; }
      if (t.t === 'err') { p++; return { k: 'lit', v: err(t.v) }; }
      if (t.t === 'name') { p++; return { k: 'lit', v: err('#NAME?') }; }
      if (t.t === 'ref') { p++; return { k: 'ref', ...t }; }
      if (t.t === 'lp') { p++; const e = expr(); expect('rp'); return e; }
      if (t.t === 'fn') {
        p++;
        expect('lp');
        const args = [];
        if (peek() && peek().t !== 'rp') {
          args.push(expr());
          while (peek() && peek().t === 'sep') { p++; args.push(expr()); }
        }
        expect('rp');
        return { k: 'fn', name: t.v, args };
      }
      throw new Error('Syntaxe incorrecte');
    }

    if (!toks.length) throw new Error('Formule vide');
    const ast = expr();
    if (p < toks.length) throw new Error('Syntaxe incorrecte');
    return ast;
  }

  /* ---------- Conversions et comparaisons ---------- */
  const fmtNum = (n) => (Number.isInteger(n) && Math.abs(n) < 1e15 ? String(n) : String(Number(n.toPrecision(15))));
  const toNum = (v) => {
    if (isErr(v)) return v;
    if (v === null) return 0;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'string' && /^\s*[-+]?(\d+([.,]\d*)?|[.,]\d+)([eE][-+]?\d+)?\s*$/.test(v)) return Number(v.replace(/\s/g, '').replace(',', '.'));
    return err('#VALUE!');
  };
  const toText = (v) => {
    if (isErr(v)) return v;
    if (v === null) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') return fmtNum(v).replace('.', ',');
    return String(v);
  };
  const toBool = (v) => {
    if (isErr(v)) return v;
    if (v === null) return false;
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    if (typeof v === 'string') { const u = v.toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; }
    return err('#VALUE!');
  };
  const rank = (v) => (v === null || typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
  function compare(a, b) {
    if (isErr(a)) return a;
    if (isErr(b)) return b;
    const x = a === null && typeof b === 'string' ? '' : a;
    const y = b === null && typeof a === 'string' ? '' : b;
    if (rank(x) !== rank(y)) return rank(x) - rank(y);
    if (typeof x === 'string') return x.toLowerCase().localeCompare(y.toLowerCase(), 'fr');
    const nx = x === null ? 0 : x === true ? 1 : x === false ? 0 : x;
    const ny = y === null ? 0 : y === true ? 1 : y === false ? 0 : y;
    return nx === ny ? 0 : nx < ny ? -1 : 1;
  }

  // Critère COUNTIF / SUMIF : "5", ">=10", "<>abc", "*texte*"
  function criteria(c) {
    if (typeof c === 'number') return (v) => typeof v === 'number' && v === c;
    const m = /^(<>|<=|>=|=|<|>)?(.*)$/.exec(toText(c));
    const op = m[1] || '=';
    const raw = m[2];
    if (raw.trim() !== '' && Number.isFinite(Number(raw.replace(',', '.')))) {
      const num = Number(raw.replace(',', '.'));
      return (v) => {
        if (typeof v !== 'number') return op === '<>';
        return op === '=' ? v === num : op === '<>' ? v !== num : op === '<' ? v < num : op === '>' ? v > num : op === '<=' ? v <= num : v >= num;
      };
    }
    const re = new RegExp(`^${raw.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.')}$`, 'i');
    return (v) => {
      const hit = v !== null && re.test(toText(v));
      return op === '<>' ? !hit : hit;
    };
  }

  /* ---------- Dates (numéros de série Excel) ---------- */
  const toDate = (serial) => new Date((Math.floor(serial) - 25569) * 864e5);
  const fromDate = (y, m, d) => Date.UTC(y, m - 1, d) / 864e5 + 25569;
  const nowSerial = () => Date.now() / 864e5 + 25569;

  /* ---------- Moteur ---------- */
  // ctx.getCell(si, r, c) : valeur calculée d'une cellule ; ctx.si : feuille courante
  function evalNode(n, ctx) {
    switch (n.k) {
      case 'lit': return n.v;
      case 'ref': {
        const si = n.sheet === null ? ctx.si : ctx.sheetIndex(n.sheet);
        if (si < 0) return err('#REF!');
        if (!n.r2 && n.r2 !== 0) return ctx.getCell(si, n.r, n.c);
        const r1 = Math.min(n.r, n.r2); const r2 = Math.max(n.r, n.r2);
        const c1 = Math.min(n.c, n.c2); const c2 = Math.max(n.c, n.c2);
        if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_AREA) return err('#VALUE!');
        const rows = [];
        for (let r = r1; r <= r2; r++) {
          const row = [];
          for (let c = c1; c <= c2; c++) row.push(ctx.getCell(si, r, c));
          rows.push(row);
        }
        return { rows };
      }
      case 'un': {
        const v = toNum(evalNode(n.a, ctx));
        if (isErr(v)) return v;
        return n.op === '-' ? -v : v;
      }
      case 'pct': {
        const v = toNum(evalNode(n.a, ctx));
        return isErr(v) ? v : v / 100;
      }
      case 'bin': {
        const a = evalNode(n.a, ctx);
        const b = evalNode(n.b, ctx);
        const single = (x) => (isRange(x) ? (x.rows.length === 1 && x.rows[0].length === 1 ? x.rows[0][0] : err('#VALUE!')) : x);
        const x = single(a);
        const y = single(b);
        if (n.op === '&') {
          if (isErr(x)) return x;
          if (isErr(y)) return y;
          return toText(x) + toText(y);
        }
        if (['=', '<>', '<', '>', '<=', '>='].includes(n.op)) {
          const c = compare(x, y);
          if (isErr(c)) return c;
          return { '=': c === 0, '<>': c !== 0, '<': c < 0, '>': c > 0, '<=': c <= 0, '>=': c >= 0 }[n.op];
        }
        const nx = toNum(x);
        const ny = toNum(y);
        if (isErr(nx)) return nx;
        if (isErr(ny)) return ny;
        switch (n.op) {
          case '+': return nx + ny;
          case '-': return nx - ny;
          case '*': return nx * ny;
          case '/': return ny === 0 ? err('#DIV/0!') : nx / ny;
          case '^': { const r = Math.pow(nx, ny); return Number.isFinite(r) ? r : err('#NUM!'); }
          default: return err('#VALUE!');
        }
      }
      case 'fn': return callFn(n, ctx);
      default: return err('#VALUE!');
    }
  }

  // Valeurs aplaties (plages et valeurs isolées) pour SUM, COUNT, etc.
  function flat(args, ctx) {
    const out = [];
    for (const a of args) {
      const v = evalNode(a, ctx);
      if (isRange(v)) v.rows.forEach((row) => row.forEach((x) => out.push({ v: x, fromRange: true })));
      else out.push({ v, fromRange: false });
    }
    return out;
  }
  const nums = (items) => {
    const out = [];
    for (const it of items) {
      if (isErr(it.v)) return it.v;
      if (it.fromRange) { if (typeof it.v === 'number') out.push(it.v); continue; }
      const n = toNum(it.v);
      if (isErr(n)) return n;
      out.push(n);
    }
    return out;
  };
  const pick = (args, ctx) => args.map((a) => evalNode(a, ctx));
  const round = (x, d, mode) => {
    const f = 10 ** d;
    const y = Math.abs(x) * f;
    const r = mode === 'up' ? Math.ceil(y - 1e-9) : mode === 'down' ? Math.floor(y + 1e-9) : Math.round(y + 1e-9);
    return Math.sign(x) * r / f;
  };

  function callFn(n, ctx) {
    const A = n.args;
    const one = (i) => (A[i] ? evalNode(A[i], ctx) : undefined);
    const scalar = (i) => { const v = one(i); return isRange(v) ? v.rows[0][0] : v; };
    const num1 = (i) => toNum(scalar(i));
    const fnName = FR_FN[n.name] || n.name;
    const agg = (f) => { const items = flat(A, ctx); const v = nums(items); return isErr(v) ? v : f(v); };
    switch (fnName) {
      case 'SUM': return agg((v) => v.reduce((s, x) => s + x, 0));
      case 'PRODUCT': return agg((v) => v.reduce((s, x) => s * x, v.length ? 1 : 0));
      case 'AVERAGE': return agg((v) => (v.length ? v.reduce((s, x) => s + x, 0) / v.length : err('#DIV/0!')));
      case 'MIN': return agg((v) => (v.length ? Math.min(...v) : 0));
      case 'MAX': return agg((v) => (v.length ? Math.max(...v) : 0));
      case 'MEDIAN': return agg((v) => {
        if (!v.length) return err('#NUM!');
        const s = [...v].sort((a, b) => a - b);
        const m = Math.floor(s.length / 2);
        return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
      });
      case 'COUNT': return flat(A, ctx).filter((it) => typeof it.v === 'number' || (!it.fromRange && typeof it.v === 'string' && isFinite(Number(it.v)) && it.v.trim() !== '')).length;
      case 'COUNTA': return flat(A, ctx).filter((it) => it.v !== null && it.v !== '').length;
      case 'COUNTBLANK': return flat(A, ctx).filter((it) => it.v === null || it.v === '').length;
      case 'COUNTIF': {
        const rng = one(0);
        if (!isRange(rng)) return err('#VALUE!');
        const test = criteria(scalar(1));
        return rng.rows.flat().filter((v) => test(v)).length;
      }
      case 'SUMIF':
      case 'AVERAGEIF': {
        const rng = one(0);
        if (!isRange(rng)) return err('#VALUE!');
        const test = criteria(scalar(1));
        const sumR = A[2] ? one(2) : rng;
        const vals = [];
        rng.rows.forEach((row, r) => row.forEach((v, c) => {
          if (!test(v)) return;
          const s = isRange(sumR) ? sumR.rows[r]?.[c] : sumR;
          if (typeof s === 'number') vals.push(s);
        }));
        if (fnName === 'SUMIF') return vals.reduce((s, x) => s + x, 0);
        return vals.length ? vals.reduce((s, x) => s + x, 0) / vals.length : err('#DIV/0!');
      }
      case 'SUMPRODUCT': {
        const a = one(0);
        const b = A[1] ? one(1) : null;
        if (!isRange(a) || (b && !isRange(b))) return err('#VALUE!');
        const fa = a.rows.flat();
        const fb = b ? b.rows.flat() : fa.map(() => 1);
        if (fa.length !== fb.length) return err('#VALUE!');
        return fa.reduce((s, x, i) => s + (typeof x === 'number' && typeof fb[i] === 'number' ? x * fb[i] : 0), 0);
      }
      case 'IF': {
        const c = toBool(scalar(0));
        if (isErr(c)) return c;
        const pickV = (v) => (v === null || v === undefined ? 0 : v);
        if (c) return A[1] ? pickV(scalar(1)) : 0;
        return A[2] ? pickV(scalar(2)) : false;
      }
      case 'IFERROR': {
        const v = scalar(0);
        return isErr(v) ? scalar(1) : v;
      }
      case 'AND':
      case 'OR': {
        const items = flat(A, ctx).filter((it) => it.v !== null && (!it.fromRange || typeof it.v === 'boolean' || typeof it.v === 'number'));
        if (!items.length) return err('#VALUE!');
        const bools = items.map((it) => toBool(it.v));
        const bad = bools.find(isErr);
        if (bad) return bad;
        return fnName === 'AND' ? bools.every(Boolean) : bools.some(Boolean);
      }
      case 'NOT': { const b = toBool(scalar(0)); return isErr(b) ? b : !b; }
      case 'TRUE': return true;
      case 'FALSE': return false;
      case 'ABS': { const x = num1(0); return isErr(x) ? x : Math.abs(x); }
      case 'INT': { const x = num1(0); return isErr(x) ? x : Math.floor(x); }
      case 'SIGN': { const x = num1(0); return isErr(x) ? x : Math.sign(x); }
      case 'ROUND':
      case 'ROUNDUP':
      case 'ROUNDDOWN': {
        const x = num1(0);
        const d = A[1] ? num1(1) : 0;
        if (isErr(x)) return x;
        if (isErr(d)) return d;
        return round(x, Math.trunc(d), fnName === 'ROUND' ? 'half' : fnName === 'ROUNDUP' ? 'up' : 'down');
      }
      case 'CEILING': case 'FLOOR': {
        const x = num1(0);
        const s = A[1] ? num1(1) : 1;
        if (isErr(x)) return x;
        if (isErr(s)) return s;
        if (s === 0) return 0;
        return fnName === 'CEILING' ? Math.ceil(x / s) * s : Math.floor(x / s) * s;
      }
      case 'MOD': {
        const x = num1(0); const y = num1(1);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        if (y === 0) return err('#DIV/0!');
        return x - y * Math.floor(x / y);
      }
      case 'POWER': { const x = num1(0); const y = num1(1); if (isErr(x)) return x; if (isErr(y)) return y; const r = x ** y; return Number.isFinite(r) ? r : err('#NUM!'); }
      case 'SQRT': { const x = num1(0); if (isErr(x)) return x; return x < 0 ? err('#NUM!') : Math.sqrt(x); }
      case 'EXP': { const x = num1(0); return isErr(x) ? x : Math.exp(x); }
      case 'LN': { const x = num1(0); if (isErr(x)) return x; return x <= 0 ? err('#NUM!') : Math.log(x); }
      case 'LOG10': { const x = num1(0); if (isErr(x)) return x; return x <= 0 ? err('#NUM!') : Math.log10(x); }
      case 'LOG': { const x = num1(0); const b = A[1] ? num1(1) : 10; if (isErr(x)) return x; return x <= 0 ? err('#NUM!') : Math.log(x) / Math.log(b); }
      case 'PI': return Math.PI;
      case 'EVEN': case 'ODD': {
        const x = num1(0); if (isErr(x)) return x;
        const sg = x < 0 ? -1 : 1;
        if (fnName === 'EVEN') return x === 0 ? 0 : sg * Math.ceil(Math.abs(x) / 2) * 2;
        let n = Math.ceil(Math.abs(x));
        if (n === 0) n = 1;
        if (n % 2 === 0) n += 1;
        return sg * n;
      }
      case 'ISEVEN': { const x = num1(0); return isErr(x) ? x : Math.trunc(x) % 2 === 0; }
      case 'ISODD': { const x = num1(0); return isErr(x) ? x : Math.trunc(x) % 2 !== 0; }
      case 'CONCATENATE':
      case 'CONCAT': {
        const items = flat(A, ctx);
        let s = '';
        for (const it of items) { const t = toText(it.v); if (isErr(t)) return t; s += t; }
        return s;
      }
      case 'LEN': { const s = toText(scalar(0)); return isErr(s) ? s : s.length; }
      case 'UPPER': { const s = toText(scalar(0)); return isErr(s) ? s : s.toUpperCase(); }
      case 'LOWER': { const s = toText(scalar(0)); return isErr(s) ? s : s.toLowerCase(); }
      case 'PROPER': { const s = toText(scalar(0)); return isErr(s) ? s : s.toLowerCase().replace(/(^|[\s'-])(\p{L})/gu, (m, a, b) => a + b.toUpperCase()); }
      case 'TRIM': { const s = toText(scalar(0)); return isErr(s) ? s : s.trim().replace(/\s+/g, ' '); }
      case 'LEFT': case 'RIGHT': {
        const s = toText(scalar(0)); const k = A[1] ? num1(1) : 1;
        if (isErr(s)) return s; if (isErr(k)) return k;
        return k <= 0 ? '' : fnName === 'LEFT' ? s.slice(0, k) : s.slice(-k);
      }
      case 'MID': {
        const s = toText(scalar(0)); const st = num1(1); const k = num1(2);
        if (isErr(s)) return s; if (isErr(st)) return st; if (isErr(k)) return k;
        return st < 1 || k < 0 ? err('#VALUE!') : s.slice(st - 1, st - 1 + k);
      }
      case 'REPT': {
        const s = toText(scalar(0)); const k = num1(1);
        if (isErr(s)) return s; if (isErr(k)) return k;
        return k < 0 || s.length * k > 32767 ? err('#VALUE!') : s.repeat(k);
      }
      case 'SUBSTITUTE': {
        const s = toText(scalar(0)); const o = toText(scalar(1)); const w = toText(scalar(2));
        if (isErr(s)) return s; if (isErr(o)) return o; if (isErr(w)) return w;
        return o === '' ? s : s.split(o).join(w);
      }
      case 'VALUE': { const v = toNum(scalar(0)); return v; }
      case 'TEXT': {
        const v = num1(0); const f = toText(scalar(1));
        if (isErr(v)) return v; if (isErr(f)) return f;
        const dec = (/\.(0+)/.exec(f) || [, ''])[1].length;
        const pct = f.includes('%');
        const x = pct ? v * 100 : v;
        const body = x.toLocaleString('fr-FR', { minimumFractionDigits: dec, maximumFractionDigits: dec, useGrouping: f.includes(',') });
        return pct ? `${body} %` : body;
      }
      case 'ISNUMBER': { const v = scalar(0); return typeof v === 'number'; }
      case 'ISTEXT': { const v = scalar(0); return typeof v === 'string'; }
      case 'ISBLANK': { const v = scalar(0); return v === null; }
      case 'ISERROR': { const v = scalar(0); return isErr(v); }
      case 'ISNA': { const v = scalar(0); return isErr(v) && v.e === '#N/A'; }
      case 'ISLOGICAL': { const v = scalar(0); return typeof v === 'boolean'; }
      case 'IFNA': { const v = scalar(0); return isErr(v) && v.e === '#N/A' ? scalar(1) : v; }
      case 'VLOOKUP':
      case 'HLOOKUP': {
        const key = scalar(0);
        const tbl = one(1);
        const idx = num1(2);
        const exact = A[3] ? toBool(scalar(3)) === false : false;
        if (!isRange(tbl)) return err('#VALUE!');
        if (isErr(idx)) return idx;
        const lines = fnName === 'VLOOKUP' ? tbl.rows : tbl.rows[0].map((_, c) => tbl.rows.map((row) => row[c]));
        if (idx < 1 || idx > lines[0].length) return err('#REF!');
        let found = -1;
        if (exact) found = lines.findIndex((row) => compare(row[0], key) === 0);
        else for (let i = 0; i < lines.length; i++) { const c = compare(lines[i][0], key); if (c <= 0) found = i; else break; }
        if (found < 0) return err('#N/A');
        return lines[found][idx - 1];
      }
      case 'MATCH': {
        const key = scalar(0);
        const rng = one(1);
        const type = A[2] ? num1(2) : 1;
        if (!isRange(rng)) return err('#VALUE!');
        const flatVals = rng.rows.flat();
        let at = -1;
        if (type === 0) at = flatVals.findIndex((v) => compare(v, key) === 0);
        else for (let i = 0; i < flatVals.length; i++) { const c = compare(flatVals[i], key); if (c <= 0) at = i; else break; }
        return at < 0 ? err('#N/A') : at + 1;
      }
      case 'INDEX': {
        const rng = one(0);
        const r = num1(1) || 1;
        const c = A[2] ? num1(2) : 1;
        if (!isRange(rng)) return err('#VALUE!');
        const row = rng.rows[r - 1];
        if (!row) return err('#REF!');
        const v = row[c - 1];
        return v === undefined ? err('#REF!') : v;
      }
      case 'ROWS': { const rng = one(0); return isRange(rng) ? rng.rows.length : 1; }
      case 'COLUMNS': { const rng = one(0); return isRange(rng) ? (rng.rows[0] || []).length : 1; }
      case 'TODAY': return Math.floor(nowSerial());
      case 'NOW': return nowSerial();
      case 'DATE': {
        const y = num1(0); const m = num1(1); const d = num1(2);
        if (isErr(y) || isErr(m) || isErr(d)) return err('#VALUE!');
        return fromDate(y, m, d);
      }
      case 'YEAR': case 'MONTH': case 'DAY': {
        const s = num1(0); if (isErr(s)) return s;
        const d = toDate(s);
        return fnName === 'YEAR' ? d.getUTCFullYear() : fnName === 'MONTH' ? d.getUTCMonth() + 1 : d.getUTCDate();
      }
      default:
        return err('#NAME?');
    }
  }

  /**
   * Crée un moteur de calcul pour un classeur.
   * sheets : [{ name, data }] ; getCell calcule à la demande, avec cache et détection des cycles.
   */
  function createEngine(sheets) {
    const memo = new Map();
    const busy = new Set();
    const byName = new Map(sheets.map((s, i) => [s.name.toLowerCase(), i]));
    const sheetIndex = (name) => (byName.has(String(name).toLowerCase()) ? byName.get(String(name).toLowerCase()) : -1);
    const asts = new Map();

    function raw(si, r, c) {
      const row = sheets[si] && sheets[si].data[r];
      return row ? row[c] : undefined;
    }

    function getCell(si, r, c) {
      const v = raw(si, r, c);
      if (v === undefined || v === null) return null;
      if (typeof v !== 'object') return v;
      if (typeof v.f !== 'string') return null;
      const key = `${si}:${r}:${c}`;
      if (memo.has(key)) return memo.get(key);
      if (busy.has(key)) return err('#CIRC!');
      busy.add(key);
      let out;
      try {
        let ast = asts.get(v.f);
        if (!ast) { ast = parse(v.f); asts.set(v.f, ast); }
        const ctx = { si, sheetIndex, getCell };
        out = evalNode(ast, ctx);
        if (isRange(out)) out = out.rows[0][0];
        if (out === undefined) out = null;
      } catch (e) {
        out = err(e.message === 'Formule vide' ? '#VALUE!' : '#NAME?');
      }
      busy.delete(key);
      memo.set(key, out);
      return out;
    }

    return { getCell, sheetIndex };
  }

  /* ---------- Outils pour la saisie et la structure ---------- */
  // Affichage en français : codes d'erreur traduits, nombres au format français
  function display(v, st) {
    if (isErr(v)) return ERR_FR[v.e] || v.e;
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'VRAI' : 'FAUX';
    const nf = st && st.nf;
    if (typeof v === 'number') {
      if (nf === 'int') return v.toLocaleString('fr-FR', { maximumFractionDigits: 0 });
      if (nf === 'num2') return v.toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      if (nf === 'pct') return `${(v * 100).toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} %`;
      if (nf === 'eur') return `${v.toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} €`;
      if (nf === 'date') return toDate(v).toLocaleDateString('fr-FR', { timeZone: 'UTC' });
      return fmtNum(v).replace('.', ',');
    }
    return String(v);
  }

  // Réécrit les jetons d'une formule : fn(token) renvoie le texte de remplacement ou undefined
  function rewriteTokens(src, fn) {
    let toks;
    try { toks = tokenize(src); } catch (_) { return src; }
    let out = '';
    let last = 0;
    for (const t of toks) {
      const rep = fn(t);
      if (rep === undefined) continue;
      out += src.slice(last, t.start) + rep;
      last = t.end;
    }
    return out + src.slice(last);
  }
  const rewriteRefs = (src, fn) => rewriteTokens(src, (t) => (t.t === 'ref' ? fn(t) : undefined));

  // Noms de fonctions français -> Excel ; séparateur « ; » -> « , » (format de fichier)
  const FR_FN = {
    SOMME: 'SUM', MOYENNE: 'AVERAGE', SI: 'IF', ET: 'AND', OU: 'OR', NON: 'NOT', ARRONDI: 'ROUND',
    'ARRONDI.SUP': 'ROUNDUP', 'ARRONDI.INF': 'ROUNDDOWN', ENT: 'INT', RACINE: 'SQRT', PUISSANCE: 'POWER',
    PRODUIT: 'PRODUCT', MEDIANE: 'MEDIAN', NB: 'COUNT', NBVAL: 'COUNTA', 'NB.VIDE': 'COUNTBLANK',
    'NB.SI': 'COUNTIF', 'SOMME.SI': 'SUMIF', 'MOYENNE.SI': 'AVERAGEIF', SOMMEPROD: 'SUMPRODUCT',
    SIERREUR: 'IFERROR', 'SI.NON.DISP': 'IFNA', CONCATENER: 'CONCATENATE', NBCAR: 'LEN', MAJUSCULE: 'UPPER',
    MINUSCULE: 'LOWER', NOMPROPRE: 'PROPER', GAUCHE: 'LEFT', DROITE: 'RIGHT', STXT: 'MID', SUBSTITUE: 'SUBSTITUTE',
    TEXTE: 'TEXT', CNUM: 'VALUE', ESTNUM: 'ISNUMBER', ESTTEXTE: 'ISTEXT', ESTVIDE: 'ISBLANK', ESTERREUR: 'ISERROR',
    ESTNA: 'ISNA', ESTLOGIQUE: 'ISLOGICAL', RECHERCHEV: 'VLOOKUP', RECHERCHEH: 'HLOOKUP', EQUIV: 'MATCH',
    LIGNES: 'ROWS', COLONNES: 'COLUMNS', AUJOURDHUI: 'TODAY', MAINTENANT: 'NOW', ANNEE: 'YEAR', MOIS: 'MONTH',
    JOUR: 'DAY', PLAFOND: 'CEILING', PLANCHER: 'FLOOR', SIGNE: 'SIGN', VRAI: 'TRUE', FAUX: 'FALSE',
    PAIR: 'EVEN', IMPAIR: 'ODD', ESTPAIR: 'ISEVEN', ESTIMPAIR: 'ISODD',
  };
  function normalizeFormula(src) {
    return rewriteTokens(src, (t) => {
      if (t.t === 'fn' && FR_FN[t.v]) return FR_FN[t.v];
      if (t.t === 'sep') return ',';
      return undefined;
    });
  }

  // Décalage relatif pour un collage (dr lignes, dc colonnes)
  function shiftFormula(src, dr, dc) {
    return rewriteRefs(src, (t) => {
      const sh = (t.sheet ? `${t.sheet.includes(' ') ? `'${t.sheet}'` : t.sheet}!` : '');
      const one = (r, c, ab) => {
        const nr = ab[0] ? r : r + dr;
        const nc = ab[1] ? c : c + dc;
        if (nr < 0 || nc < 0) return '#REF!';
        return `${ab[1] ? '$' : ''}${colName(nc)}${ab[0] ? '$' : ''}${nr + 1}`;
      };
      const a = one(t.r, t.c, t.abs);
      if (t.r2 === undefined) return sh + a;
      const b = one(t.r2, t.c2, t.abs2);
      return sh + (a.includes('#') || b.includes('#') ? '#REF!' : `${a}:${b}`);
    });
  }

  // Insertion (count > 0) ou suppression (count < 0) de lignes ou colonnes dans la feuille « target »
  function shiftStructure(src, currentSheetName, target, axis, at, count) {
    return rewriteRefs(src, (t) => {
      const refSheet = t.sheet === null ? currentSheetName : t.sheet;
      if (String(refSheet).toLowerCase() !== String(target).toLowerCase()) return undefined;
      const del = Math.max(0, -count);
      const lo = at;
      const hi = at + del - 1;
      // position d'un indice après modification ; null = cellule supprimée
      const adj = (x) => {
        if (count > 0) return x >= at ? x + count : x;
        if (x > hi) return x - del;
        if (x >= lo) return null;
        return x;
      };
      const sheetPrefix = t.sheet ? `${t.sheet.includes(' ') ? `'${t.sheet}'` : t.sheet}!` : '';
      const fmt = (r, c, ab) => `${ab[1] ? '$' : ''}${colName(c)}${ab[0] ? '$' : ''}${r + 1}`;
      const pos = axis === 'row' ? (x) => [x, t.c] : (x) => [t.r, x];
      if (t.r2 === undefined) {
        const v = adj(axis === 'row' ? t.r : t.c);
        if (v === null) return '#REF!';
        const [r, c] = pos(v);
        return sheetPrefix + fmt(r, c, t.abs);
      }
      const s1 = axis === 'row' ? t.r : t.c;
      const s2 = axis === 'row' ? t.r2 : t.c2;
      let a1;
      let a2;
      if (count > 0) { a1 = adj(s1); a2 = adj(s2); }
      else {
        if (s1 >= lo && s2 <= hi) return '#REF!';
        a1 = s1 > hi ? s1 - del : s1 >= lo ? lo : s1;
        a2 = s2 > hi ? s2 - del : s2 >= lo ? lo - 1 : s2;
      }
      const [r1, c1] = pos(a1);
      const [r2, c2] = axis === 'row' ? [a2, t.c2] : [t.r2, a2];
      return sheetPrefix + `${fmt(r1, c1, t.abs)}:${fmt(r2, c2, t.abs2)}`;
    });
  }

  const api = { tokenize, parse, createEngine, display, shiftFormula, shiftStructure, rewriteRefs, rewriteTokens, normalizeFormula, colName, colIndex, addr, isErr, ERR_FR, FR_FN, fmtNum };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else window.CalameFormula = api;
})();

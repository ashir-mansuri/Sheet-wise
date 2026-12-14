/* Sheetwise formula engine (engine.js)
 * Tokenizer -> Pratt parser (AST with text spans) -> evaluator with Excel rules.
 * No DOM access, so it runs in the browser, in tests.html and in Node.
 */

export const MAX_ROWS = 1048576;
export const MAX_COLS = 16384;

/* ---------- Errors and special values ---------- */

export class XlError {
  constructor(code, note = null) { this.code = code; this.note = note; }
  toString() { return this.code; }
}
export const err = (code, note = null) => new XlError(code, note);
export const isErr = (v) => v instanceof XlError;
const MISSING = Symbol('missing');
const ERROR_CODES = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!'];

export class FormulaError extends Error {
  constructor(code, pos = 0, detail = '') { super(code); this.code = code; this.pos = pos; this.detail = detail; }
}

/* ---------- Addresses ---------- */

export function colName(c) {
  let s = '';
  let n = c + 1;
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
export function colIndex(letters) {
  let c = 0;
  for (const ch of letters.toUpperCase()) c = c * 26 + (ch.charCodeAt(0) - 64);
  return c - 1;
}
export const addr = (r, c) => colName(c) + (r + 1);
export function parseAddr(a) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(a).trim());
  if (!m) return null;
  return { r: Number(m[2]) - 1, c: colIndex(m[1]) };
}
export function parseRange(text) {
  const [a, b] = String(text).split(':');
  const p = parseAddr(a);
  const q = b ? parseAddr(b) : p;
  if (!p || !q) return null;
  return { r1: Math.min(p.r, q.r), c1: Math.min(p.c, q.c), r2: Math.max(p.r, q.r), c2: Math.max(p.c, q.c) };
}
export const rangeText = (g) => (g.r1 === g.r2 && g.c1 === g.c2 ? addr(g.r1, g.c1) : `${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)}`);

export class RangeRef {
  constructor(sheet, r1, c1, r2, c2) {
    this.sheet = sheet;
    this.r1 = Math.min(r1, r2); this.r2 = Math.max(r1, r2);
    this.c1 = Math.min(c1, c2); this.c2 = Math.max(c1, c2);
  }
  get rows() { return this.r2 - this.r1 + 1; }
  get cols() { return this.c2 - this.c1 + 1; }
  get size() { return this.rows * this.cols; }
}

/* ---------- Locales (function names and separators) ---------- */
// Function names stay behind this table so a German version can map SVERWEIS -> VLOOKUP later.
export const FORMULA_LOCALES = {
  en: { argSep: ',', decimal: '.', arrayCol: ',', arrayRow: ';', fn: {} },
  de: {
    argSep: ';', decimal: ',', arrayCol: '.', arrayRow: ';',
    fn: {
      SUMME: 'SUM', MITTELWERT: 'AVERAGE', ANZAHL: 'COUNT', ANZAHL2: 'COUNTA', MIN: 'MIN', MAX: 'MAX', WENN: 'IF', SVERWEIS: 'VLOOKUP',
      XVERWEIS: 'XLOOKUP', FILTER: 'FILTER', SORTIEREN: 'SORT', EINDEUTIG: 'UNIQUE', SEQUENZ: 'SEQUENCE', VSTAPELN: 'VSTACK', HSTAPELN: 'HSTACK',
      RMZ: 'PMT', NBW: 'NPV', IKV: 'IRR', LET: 'LET', LAMBDA: 'LAMBDA', 'SCHÄTZER.LINEAR': 'FORECAST.LINEAR',
    },
  },
};

/* ---------- Tokenizer ---------- */

const RE = {
  ws: /\s+/y,
  str: /"(?:[^"]|"")*"/y,
  errLit: /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!)/iy,
  sheetQ: /'((?:[^']|'')+)'!/y,
  sheetB: /([A-Za-z_][A-Za-z0-9_.]*)!/y,
  cell: /(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?/y,
  colRange: /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/y,
  rowRange: /(\$?)(\d+):(\$?)(\d+)/y,
  ident: /[A-Za-z_\\][A-Za-z0-9_.]*/y,
};
const IDENT_CHAR = /[A-Za-z0-9_.(![]/;

function at(re, text, i) { re.lastIndex = i; const m = re.exec(text); return m; }

function makeCellPart(colAbs, col, rowAbs, row) {
  const c = colIndex(col);
  const r = Number(row) - 1;
  if (c < 0 || c >= MAX_COLS || r < 0 || r >= MAX_ROWS) return null;
  return { col: c, row: r, colAbs: colAbs === '$', rowAbs: rowAbs === '$' };
}

function readRef(text, i, sheet, sheetRaw, start) {
  // cell or cell range
  let m = at(RE.cell, text, i);
  if (m && !IDENT_CHAR.test(text[i + m[0].length] || '')) {
    const a = makeCellPart(m[1], m[2], m[3], m[4]);
    if (a) {
      if (m[6]) {
        const b = makeCellPart(m[5], m[6], m[7], m[8]);
        if (b) return { type: 'range', kind: 'cell', sheet, sheetRaw, a, b, start, end: i + m[0].length, refStart: i };
      } else {
        return { type: 'ref', sheet, sheetRaw, a, start, end: i + m[0].length, refStart: i };
      }
    }
  }
  m = at(RE.colRange, text, i);
  if (m && !IDENT_CHAR.test(text[i + m[0].length] || '')) {
    const a = { col: colIndex(m[2]), row: null, colAbs: m[1] === '$', rowAbs: false };
    const b = { col: colIndex(m[4]), row: null, colAbs: m[3] === '$', rowAbs: false };
    if (a.col < MAX_COLS && b.col < MAX_COLS) return { type: 'range', kind: 'col', sheet, sheetRaw, a, b, start, end: i + m[0].length, refStart: i };
  }
  m = at(RE.rowRange, text, i);
  if (m && !IDENT_CHAR.test(text[i + m[0].length] || '')) {
    const a = { col: null, row: Number(m[2]) - 1, colAbs: false, rowAbs: m[1] === '$' };
    const b = { col: null, row: Number(m[4]) - 1, colAbs: false, rowAbs: m[3] === '$' };
    if (a.row >= 0 && b.row >= 0 && a.row < MAX_ROWS && b.row < MAX_ROWS) return { type: 'range', kind: 'row', sheet, sheetRaw, a, b, start, end: i + m[0].length, refStart: i };
  }
  return null;
}

/** Structured references: Table1[Sales], Table1[@Sales], [@Sales], Table1[@[Unit price]], Table1[#All]. */
function readStruct(text, j, table, start) {
  let depth = 0; let k = j;
  for (; k < text.length; k++) { if (text[k] === '[') depth++; else if (text[k] === ']') { depth--; if (depth === 0) break; } }
  if (depth !== 0) return null;
  const inner = text.slice(j + 1, k);
  let thisRow = false; let col = inner; let special = null;
  const tr = /^\[#This Row\],\s*\[(.+)\]$/i.exec(inner);
  if (tr) { thisRow = true; col = tr[1]; }
  else if (col.startsWith('@')) { thisRow = true; col = col.slice(1); }
  if (col.startsWith('[') && col.endsWith(']')) col = col.slice(1, -1);
  if (col.startsWith('#')) { special = col.toLowerCase(); col = null; }
  if (col === '') col = null;
  return { type: 'struct', table, col: col ? col.replace(/'(.)/g, '$1') : null, thisRow, special, start, end: k + 1, raw: text.slice(start, k + 1) };
}

/** Split formula text (with or without the leading "=") into tokens with positions. */
export function tokenize(text, { tolerant = false, locale = 'en' } = {}) {
  const L = FORMULA_LOCALES[locale] || FORMULA_LOCALES.en;
  const numRe = new RegExp(`(?:\\d+(?:\\${L.decimal}\\d*)?|\\${L.decimal}\\d+)(?:[eE][+-]?\\d+)?`, 'y');
  const out = [];
  let i = text[0] === '=' ? 1 : 0;
  const bad = (msg) => {
    if (!tolerant) throw new FormulaError(msg, i);
    out.push({ type: 'bad', start: i, end: i + 1, text: text[i] });
    i += 1;
  };
  while (i < text.length) {
    const ch = text[i];
    let m;
    if ((m = at(RE.ws, text, i))) { i += m[0].length; continue; }
    if (ch === '"') {
      m = at(RE.str, text, i);
      if (m) { out.push({ type: 'str', value: m[0].slice(1, -1).replace(/""/g, '"'), start: i, end: i + m[0].length }); i += m[0].length; continue; }
      if (tolerant) { out.push({ type: 'str', value: text.slice(i + 1), start: i, end: text.length, open: true }); i = text.length; continue; }
      throw new FormulaError('openString', i);
    }
    if (ch === '{') {
      // Array constant: {1,2,3} is a row, {1;2;3} a column.
      const close = text.indexOf('}', i);
      if (close < 0) { if (tolerant) { out.push({ type: 'bad', start: i, end: text.length, text: text.slice(i) }); i = text.length; continue; } throw new FormulaError('unexpected', i); }
      const body = text.slice(i + 1, close);
      const rows = []; let row = []; let cell = ''; let inStr = false;
      const push = () => {
        const t = cell.trim(); let v;
        if (t.startsWith('"')) v = t.slice(1, -1).replace(/""/g, '"');
        else if (/^(TRUE|FALSE)$/i.test(t)) v = /^TRUE$/i.test(t);
        else if (t.startsWith('#')) v = err(t.toUpperCase());
        else { v = Number(t.replace(L.decimal, '.')); if (t === '' || Number.isNaN(v)) { if (!tolerant) throw new FormulaError('unexpected', i); v = 0; } }
        row.push(v); cell = '';
      };
      for (const c2 of body) {
        if (c2 === '"') inStr = !inStr;
        if (!inStr && c2 === L.arrayCol) { push(); continue; }
        if (!inStr && c2 === L.arrayRow) { push(); rows.push(row); row = []; continue; }
        cell += c2;
      }
      push(); rows.push(row);
      const W = Math.max(...rows.map((r) => r.length));
      if (rows.some((r) => r.length !== W) && !tolerant) throw new FormulaError('unexpected', i);
      out.push({ type: 'array', value: rows, raw: text.slice(i, close + 1), start: i, end: close + 1 });
      i = close + 1; continue;
    }
    if (ch === '#') {
      m = at(RE.errLit, text, i);
      if (m) { out.push({ type: 'err', value: m[0].toUpperCase(), start: i, end: i + m[0].length }); i += m[0].length; continue; }
      bad('unknownToken'); continue;
    }
    // sheet prefix
    let sheet = null; let sheetRaw = ''; let j = i;
    if (ch === "'") {
      m = at(RE.sheetQ, text, i);
      if (m) { sheet = m[1].replace(/''/g, "'"); sheetRaw = m[0]; j = i + m[0].length; }
    } else if ((m = at(RE.sheetB, text, i))) {
      sheet = m[1]; sheetRaw = m[0]; j = i + m[0].length;
    }
    if (sheet !== null) {
      const r = readRef(text, j, sheet, sheetRaw, i);
      if (r) { if (r.type === 'ref' && text[r.end] === '#') { r.spill = true; r.end += 1; } out.push(r); i = r.end; continue; }
      if (tolerant) { out.push({ type: 'sheetonly', sheet, sheetRaw, start: i, end: j }); i = j; continue; }
      throw new FormulaError('badRef', i);
    }
    if (/[A-Za-z$0-9]/.test(ch)) {
      const r = readRef(text, i, null, '', i);
      if (r) { if (r.type === 'ref' && text[r.end] === '#') { r.spill = true; r.end += 1; } out.push(r); i = r.end; continue; }
    }
    if ((m = at(numRe, text, i))) {
      out.push({ type: 'num', value: Number(m[0].replace(L.decimal, '.')), raw: m[0], start: i, end: i + m[0].length });
      i += m[0].length; continue;
    }
    if (ch === '[') {
      const st = readStruct(text, i, null, i);
      if (st) { out.push(st); i = st.end; continue; }
      bad('unknownToken'); continue;
    }
    if ((m = at(RE.ident, text, i))) {
      const word = m[0];
      const end = i + word.length;
      if (text[end] === '[') {
        const st = readStruct(text, end, word, i);
        if (st) { out.push(st); i = st.end; continue; }
      }
      let k = end; while (text[k] === ' ') k++;
      const up = word.toUpperCase();
      if (text[k] === '(') {
        out.push({ type: 'func', name: L.fn[up] || up, raw: word, start: i, end });
      } else if (up === 'TRUE' || up === 'FALSE') {
        out.push({ type: 'bool', value: up === 'TRUE', start: i, end });
      } else {
        out.push({ type: 'name', name: word, start: i, end });
      }
      i = end; continue;
    }
    const two = text.substr(i, 2);
    if (two === '<=' || two === '>=' || two === '<>') { out.push({ type: 'op', value: two, start: i, end: i + 2 }); i += 2; continue; }
    if ('+-*/^&=<>%'.includes(ch)) { out.push({ type: 'op', value: ch, start: i, end: i + 1 }); i += 1; continue; }
    if (ch === '(') { out.push({ type: 'lp', start: i, end: i + 1 }); i += 1; continue; }
    if (ch === ')') { out.push({ type: 'rp', start: i, end: i + 1 }); i += 1; continue; }
    if (ch === L.argSep) { out.push({ type: 'sep', start: i, end: i + 1 }); i += 1; continue; }
    bad('unknownToken');
  }
  return out;
}

/* ---------- Parser (Pratt) ---------- */

const INFIX = {
  '=': [10, 11], '<>': [10, 11], '<': [10, 11], '>': [10, 11], '<=': [10, 11], '>=': [10, 11],
  '&': [20, 21],
  '+': [30, 31], '-': [30, 31],
  '*': [40, 41], '/': [40, 41],
  '^': [50, 51], // left-associative, as in Excel: 2^3^2 = 64
};
const POSTFIX_BP = 60; // %
const PREFIX_BP = 70; // negation binds tighter than ^: -2^2 = 4

let nodeIds = 0;
const node = (o) => ({ id: ++nodeIds, ...o });

function parseTokens(tokens, textLength) {
  let p = 0;
  const peek = () => tokens[p];
  const next = () => tokens[p++];
  const fail = (code, t) => { throw new FormulaError(code, t ? t.start : textLength); };

  /** Arguments after an opening bracket, up to the closing one. */
  function argList(start) {
    const args = [];
    if (peek() && peek().type === 'rp') return { args, end: next().end };
    for (;;) {
      const q = peek();
      if (!q) fail('missingParen');
      if (q.type === 'sep' || q.type === 'rp') args.push(node({ type: 'missing', start: q.start, end: q.start }));
      else args.push(expr(0));
      const s = next();
      if (!s) fail('missingParen');
      if (s.type === 'rp') return { args, end: s.end };
      if (s.type !== 'sep') fail('unexpected', s);
    }
  }
  function funcCall(t) {
    const open = next();
    if (!open || open.type !== 'lp') fail('expectedParen', open);
    const { args, end } = argList(open.start);
    return node({ type: 'call', name: t.name, raw: t.raw, args, start: t.start, end });
  }
  function bracketed(t) {
    const inner = expr(0);
    const close = next();
    if (!close) fail('missingParen');
    if (close.type !== 'rp') fail('unexpected', close);
    return node({ type: 'paren', expr: inner, start: t.start, end: close.end });
  }
  /** A call straight after a call or brackets runs the LAMBDA it returns: LAMBDA(x,x*2)(5). */
  function invokeTail(callee) {
    while (peek() && peek().type === 'lp') {
      const open = next();
      const { args, end } = argList(open.start);
      callee = node({ type: 'invoke', callee, args, start: callee.start, end });
    }
    return callee;
  }

  function prefix() {
    const t = next();
    if (!t) fail('unexpectedEnd');
    switch (t.type) {
      case 'num': return node({ type: 'num', value: t.value, raw: t.raw, start: t.start, end: t.end });
      case 'str': return node({ type: 'str', value: t.value, start: t.start, end: t.end });
      case 'bool': return node({ type: 'bool', value: t.value, start: t.start, end: t.end });
      case 'err': return node({ type: 'err', value: t.value, start: t.start, end: t.end });
      case 'array': return node({ type: 'array', value: t.value, raw: t.raw, start: t.start, end: t.end });
      case 'ref': return node({ type: 'ref', sheet: t.sheet, sheetRaw: t.sheetRaw, a: t.a, spill: !!t.spill, start: t.start, end: t.end });
      case 'range': return node({ type: 'range', kind: t.kind, sheet: t.sheet, sheetRaw: t.sheetRaw, a: t.a, b: t.b, start: t.start, end: t.end });
      case 'name': return node({ type: 'name', name: t.name, start: t.start, end: t.end });
      case 'struct': return node({ type: 'struct', table: t.table, col: t.col, thisRow: t.thisRow, special: t.special, raw: t.raw, start: t.start, end: t.end });
      case 'func': return invokeTail(funcCall(t));
      case 'lp': return invokeTail(bracketed(t));
      case 'op':
        if (t.value === '-' || t.value === '+') {
          const arg = expr(PREFIX_BP);
          return node({ type: t.value === '-' ? 'neg' : 'pos', arg, start: t.start, end: arg.end });
        }
        return fail('unexpected', t);
      default:
        return fail('unexpected', t);
    }
  }

  function expr(minBp) {
    let left = prefix();
    for (;;) {
      const t = peek();
      if (!t || t.type !== 'op') break;
      if (t.value === '%') {
        if (POSTFIX_BP < minBp) break;
        next();
        left = node({ type: 'postfix', op: '%', arg: left, start: left.start, end: t.end });
        continue;
      }
      const bp = INFIX[t.value];
      if (!bp || bp[0] < minBp) break;
      next();
      const right = expr(bp[1]);
      left = node({ type: 'bin', op: t.value, left, right, start: left.start, end: right.end });
    }
    return left;
  }

  if (!tokens.length) fail('empty');
  const ast = expr(0);
  if (p < tokens.length) fail(tokens[p].type === 'rp' ? 'extraParen' : 'unexpected', tokens[p]);
  return ast;
}

/** Parse "=..." into an AST. Missing closing brackets are added, as Excel does. */
export function parseFormula(text, { locale = 'en', checkArity = true } = {}) {
  let src = text[0] === '=' ? text : '=' + text;
  let ast;
  try {
    ast = parseTokens(tokenize(src, { locale }), src.length);
  } catch (e) {
    if (!(e instanceof FormulaError) || e.code !== 'missingParen') throw e;
    const open = countOpenParens(src);
    if (open <= 0) throw e;
    src += ')'.repeat(open);
    ast = parseTokens(tokenize(src, { locale }), src.length);
  }
  if (checkArity) checkCalls(ast);
  return { text: src, ast };
}

function countOpenParens(src) {
  let n = 0;
  for (const t of tokenize(src, { tolerant: true })) { if (t.type === 'lp') n++; else if (t.type === 'rp') n--; }
  return n;
}

function walkAst(n, fn) {
  if (!n) return;
  fn(n);
  if (n.type === 'bin') { walkAst(n.left, fn); walkAst(n.right, fn); }
  else if (n.type === 'neg' || n.type === 'pos' || n.type === 'postfix') walkAst(n.arg, fn);
  else if (n.type === 'paren') walkAst(n.expr, fn);
  else if (n.type === 'invoke') { walkAst(n.callee, fn); n.args.forEach((a) => walkAst(a, fn)); }
  else if (n.type === 'call') n.args.forEach((a) => walkAst(a, fn));
}

function checkCalls(ast) {
  walkAst(ast, (n) => {
    if (n.type !== 'call') return;
    const f = FUNCTIONS[n.name];
    if (!f) return;
    const count = n.args.length;
    if (count < f.min) throw new FormulaError('tooFewArgs', n.start, n.name);
    if (count > f.max) throw new FormulaError('tooManyArgs', n.start, n.name);
  });
}

/** Facts about a formula the grader and the UI need. */
export function formulaInfo(text) {
  let parsed;
  try { parsed = parseFormula(text, { checkArity: false }); } catch { return null; }
  const refs = []; const functions = []; let parens = 0; const ops = []; const structs = []; const names = [];
  walkAst(parsed.ast, (n) => {
    if (n.type === 'ref' || n.type === 'range') refs.push(n);
    if (n.type === 'struct') structs.push(n);
    if (n.type === 'name') names.push(n.name);
    if (n.type === 'call') functions.push(n.name);
    if (n.type === 'paren') parens++;
    if (n.type === 'bin') ops.push(n.op);
  });
  return { ast: parsed.ast, text: parsed.text, refs, functions, parens, ops, structs, names };
}

/* ---------- Reference text helpers: shifting (fill, copy) and F4 ---------- */

function partText(p, kind) {
  if (kind === 'col') return (p.colAbs ? '$' : '') + colName(p.col);
  if (kind === 'row') return (p.rowAbs ? '$' : '') + (p.row + 1);
  return (p.colAbs ? '$' : '') + colName(p.col) + (p.rowAbs ? '$' : '') + (p.row + 1);
}
export function refTokenText(t) {
  if (t.type === 'ref') return t.sheetRaw + partText(t.a, 'cell') + (t.spill ? '#' : '');
  return t.sheetRaw + partText(t.a, t.kind) + ':' + partText(t.b, t.kind);
}

function shiftPart(p, dr, dc) {
  const q = { ...p };
  if (q.col !== null && !q.colAbs) q.col += dc;
  if (q.row !== null && !q.rowAbs) q.row += dr;
  if ((q.col !== null && (q.col < 0 || q.col >= MAX_COLS)) || (q.row !== null && (q.row < 0 || q.row >= MAX_ROWS))) return null;
  return q;
}

/** Copy a formula dr rows down and dc columns right, adjusting relative references. */
export function shiftFormula(text, dr, dc) {
  if (text[0] !== '=') return text;
  const tokens = tokenize(text, { tolerant: true });
  let out = '';
  let last = 0;
  for (const t of tokens) {
    if (t.type !== 'ref' && t.type !== 'range') continue;
    out += text.slice(last, t.start);
    const a = shiftPart(t.a, dr, dc);
    const b = t.type === 'range' ? shiftPart(t.b, dr, dc) : null;
    if (!a || (t.type === 'range' && !b)) out += '#REF!';
    else out += refTokenText({ ...t, a, b });
    last = t.end;
  }
  return out + text.slice(last);
}

/** F4: cycle A1 -> $A$1 -> A$1 -> $A1 -> A1 for the reference at the caret. */
export function cycleRefAt(text, caret) {
  const tokens = tokenize(text, { tolerant: true });
  const t = tokens.find((k) => (k.type === 'ref' || k.type === 'range') && caret >= k.start && caret <= k.end);
  if (!t) return null;
  const next = (p) => {
    const mode = (p.colAbs ? 2 : 0) + (p.rowAbs ? 1 : 0); // 0 rel, 3 abs, 1 row-abs, 2 col-abs
    const order = { 0: [true, true], 3: [false, true], 1: [true, false], 2: [false, false] };
    const [colAbs, rowAbs] = order[mode];
    return { ...p, colAbs: p.col === null ? false : colAbs, rowAbs: p.row === null ? false : rowAbs };
  };
  const nt = { ...t, a: next(t.a), b: t.b ? next(t.b) : null };
  const piece = refTokenText(nt);
  const newText = text.slice(0, t.start) + piece + text.slice(t.end);
  return { text: newText, start: t.start, end: t.start + piece.length };
}

/** References in formula text (tolerant), in order, for colouring and point mode. */
export function refsInText(text) {
  if (!text || text[0] !== '=') return [];
  return tokenize(text, { tolerant: true }).filter((t) => t.type === 'ref' || t.type === 'range');
}

/* ---------- Values: numbers, text, comparison ---------- */

const escRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const CURRENCY_SIGNS = ['US$', '$', '₹', '€', '£', 'Rs.', 'Rs'];

/** Read a number the way Excel reads typed text. Returns { value, fmt } or null. */
export function parseNumberText(input, region = DEFAULT_REGION) {
  let s = String(input).trim();
  if (!s) return null;
  let neg = false; let pct = false; let cur = false;
  if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1).trim(); }
  const sign = () => { if (s[0] === '-') { neg = !neg; s = s.slice(1).trim(); } else if (s[0] === '+') s = s.slice(1).trim(); };
  sign();
  for (const c of CURRENCY_SIGNS) {
    if (s.startsWith(c)) { cur = true; s = s.slice(c.length).trim(); sign(); break; }
    if (s.endsWith(c)) { cur = true; s = s.slice(0, -c.length).trim(); break; }
  }
  if (s.endsWith('%')) { pct = true; s = s.slice(0, -1).trim(); }
  const d = escRe(region.decimal); const g = escRe(region.group);
  const plain = new RegExp(`^(?:\\d+(?:${d}\\d*)?|${d}\\d+)(?:[eE][+-]?\\d+)?$`);
  const western = new RegExp(`^\\d{1,3}(?:${g}\\d{3})+(?:${d}\\d*)?$`);
  const indian = new RegExp(`^\\d{1,2}(?:${g}\\d{2})*${g}\\d{3}(?:${d}\\d*)?$`);
  let grouped = false;
  if (western.test(s) || (region.grouping === 'indian' && indian.test(s))) grouped = true;
  else if (!plain.test(s)) return null;
  const norm = (grouped ? s.split(region.group).join('') : s).replace(region.decimal, '.');
  let value = Number(norm);
  if (!Number.isFinite(value)) return null;
  if (neg) value = -value;
  const decimals = (norm.split('.')[1] || '').replace(/[eE].*/, '').length;
  let fmt = null;
  if (pct) { value /= 100; fmt = { type: 'percent', decimals }; }
  else if (cur) fmt = { type: 'currency', decimals: 2 };
  else if (grouped) fmt = { type: 'number', decimals };
  return { value, fmt };
}

/* Dates: Excel's 1900 system, including the fictional 29 Feb 1900 (serial 60). */
const DAY_MS = 86400000;
const EPOCH = Date.UTC(1899, 11, 30);
export function dateToSerial(y, m, d) {
  if (y === 1900 && m === 2 && d === 29) return 60;
  const ms = Date.UTC(y, m - 1, d);
  let serial = Math.round((ms - EPOCH) / DAY_MS);
  if (serial < 61) serial -= 1; // dates before 1 Mar 1900 sit one lower, because of the fake leap day
  return serial;
}
export function serialToDate(serial) {
  const s = Math.floor(serial);
  if (s === 60) return { y: 1900, m: 2, d: 29 };
  const ms = EPOCH + (s < 60 ? s + 1 : s) * DAY_MS;
  const dt = new Date(ms);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
}
function validDate(y, m, d) {
  if (m < 1 || m > 12 || d < 1) return false;
  if (y === 1900 && m === 2 && d === 29) return true;
  const dim = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return d <= dim && y >= 1900 && y <= 9999;
}
function fullYear(y) {
  if (y.length <= 2) { const n = Number(y); return n < 30 ? 2000 + n : 1900 + n; }
  return Number(y);
}
/** Read a typed date in the region's order. Returns a serial number or null. */
export function parseDateText(input, region = DEFAULT_REGION) {
  const s = String(input).trim();
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);
  if (m) { const y = +m[1], mo = +m[2], d = +m[3]; return validDate(y, mo, d) ? dateToSerial(y, mo, d) : null; }
  m = /^(\d{1,2})([/.\-])(\d{1,2})\2(\d{2}|\d{4})$/.exec(s);
  if (!m) return null;
  let mo; let d;
  if (region.dateOrder === 'MDY') { mo = +m[1]; d = +m[3]; } else { d = +m[1]; mo = +m[3]; }
  const y = fullYear(m[4]);
  return validDate(y, mo, d) ? dateToSerial(y, mo, d) : null;
}

/** Excel-style text for a number inside formulas (15 significant digits). */
export function numberToText(x, decimal = '.') {
  if (x === 0) return '0';
  const p = Number(x.toPrecision(15));
  const ax = Math.abs(p);
  let s;
  if (ax >= 1e15 || ax < 1e-9) {
    const [mant, exp] = p.toExponential(14).split('e');
    const mm = mant.replace(/\.?0+$/, '');
    const e = Number(exp);
    s = `${mm}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`;
  } else {
    s = p.toFixed(Math.max(0, 14 - Math.floor(Math.log10(ax))));
    if (s.includes('.')) s = s.replace(/0+$/, '').replace(/\.$/, '');
  }
  return decimal === '.' ? s : s.replace('.', decimal);
}

/** General format as a cell shows it: at most 11 characters. */
export function generalDisplay(x, decimal = '.') {
  let s = numberToText(x);
  if (s.length > 11) {
    const neg = x < 0;
    const ax = Math.abs(x);
    const intLen = ax >= 1 ? Math.floor(Math.log10(ax)) + 1 : 1;
    const sci = () => {
      const [mant, exp] = x.toExponential(neg ? 4 : 5).split('e');
      const e = Number(exp);
      return `${mant.replace(/\.?0+$/, '')}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`;
    };
    if (s.includes('E') || intLen > (neg ? 10 : 11)) s = sci();
    else {
      const room = 11 - intLen - 1 - (neg ? 1 : 0);
      let fixed = x.toFixed(Math.max(0, room));
      if (fixed.includes('.')) fixed = fixed.replace(/0+$/, '').replace(/\.$/, '');
      const sig = fixed.replace(/[-.]/g, '').replace(/^0+/, '').length;
      const alt = sci();
      const sigSci = alt.split('E')[0].replace(/[-.]/g, '').length;
      s = sigSci > sig ? alt : fixed;
    }
  }
  return decimal === '.' ? s : s.replace('.', decimal);
}

function toNumber(v, region) {
  if (typeof v === 'number') return v;
  if (v === null || v === MISSING) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (isErr(v)) return v;
  if (typeof v === 'string') {
    const n = parseNumberText(v, region);
    if (n) return n.value;
    const d = parseDateText(v, region);
    if (d !== null) return d;
    return err('#VALUE!', { kind: 'textInMath', text: v });
  }
  return err('#VALUE!');
}

function toText(v, region) {
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return numberToText(v, region.decimal);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v === null || v === MISSING) return '';
  return String(v);
}

const typeRank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
const round15 = (x) => Number(x.toPrecision(15));
/** Excel comparison: numbers < text < logicals; text ignores case; blanks match 0, "" and FALSE. */
export function compareValues(a, b) {
  if (a === null || a === MISSING) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null || b === MISSING) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ra = typeRank(a); const rb = typeRank(b);
  if (ra !== rb) return ra < rb ? -1 : 1;
  if (ra === 0) { const x = round15(a); const y = round15(b); return x === y ? 0 : x < y ? -1 : 1; }
  if (ra === 1) { const x = a.toLowerCase(); const y = b.toLowerCase(); return x === y ? 0 : x < y ? -1 : 1; }
  return a === b ? 0 : a ? 1 : -1;
}

/* ---------- Functions ---------- */

export const FUNCTIONS = {};
function def(name, min, max, impl) { FUNCTIONS[name] = { name, min, max, impl }; }

// Which level teaches each function still to come, for friendly #NAME? notes.
export const CURRICULUM = {
  2: 'IF IFS AND OR NOT COUNTIF COUNTIFS SUMIF SUMIFS AVERAGEIF AVERAGEIFS LEFT RIGHT MID LEN TRIM UPPER LOWER PROPER FIND SEARCH SUBSTITUTE CONCAT TEXTJOIN TEXT TODAY YEAR MONTH DAY EDATE EOMONTH NETWORKDAYS WEEKDAY DATEDIF ROUND ROUNDUP ROUNDDOWN INT MOD IFERROR IFNA',
  3: 'VLOOKUP HLOOKUP INDEX MATCH XLOOKUP XMATCH CLEAN SUMPRODUCT',
  4: 'FILTER SORT SORTBY UNIQUE SEQUENCE TAKE DROP CHOOSECOLS CHOOSEROWS VSTACK HSTACK TEXTSPLIT LET PMT IPMT PPMT FV PV NPV IRR XNPV XIRR TREND FORECAST.LINEAR FORECAST.ETS SQRT NORM.S.INV STDEV.S',
  5: 'LAMBDA MAP REDUCE BYROW BYCOL SCAN GROUPBY PIVOTBY REGEXTEST REGEXEXTRACT REGEXREPLACE OFFSET INDIRECT',
};
export function functionLevel(name) {
  for (const [lvl, list] of Object.entries(CURRICULUM)) if (list.split(' ').includes(name)) return Number(lvl);
  return null;
}

function* rangeCells(rr, ctx) {
  const ext = rr.sheet.extent();
  const r2 = Math.min(rr.r2, ext.rows - 1); const c2 = Math.min(rr.c2, ext.cols - 1);
  for (let r = rr.r1; r <= r2; r++) for (let c = rr.c1; c <= c2; c++) yield ctx.wb.cellValue(rr.sheet, r, c);
}

/** Numbers for SUM/AVERAGE/MIN/MAX: references keep only numbers; typed arguments are converted. */
function aggNumbers(args, ctx) {
  const nums = [];
  for (const a of args) {
    if (a instanceof RangeRef || a instanceof ArrayValue) {
      for (const v of (a instanceof RangeRef ? rangeCells(a, ctx) : a.data.flat())) {
        if (isErr(v)) return v;
        if (typeof v === 'number') nums.push(v);
      }
    } else if (a === MISSING) {
      nums.push(0);
    } else {
      if (isErr(a)) return a;
      if (typeof a === 'number') nums.push(a);
      else if (typeof a === 'boolean') nums.push(a ? 1 : 0);
      else if (a === null) nums.push(0);
      else {
        const n = toNumber(a, ctx.region);
        if (isErr(n)) return n;
        nums.push(n);
      }
    }
  }
  return nums;
}

def('SUM', 1, 255, (args, ctx) => {
  const n = aggNumbers(args, ctx);
  return isErr(n) ? n : n.reduce((s, x) => s + x, 0);
});
def('AVERAGE', 1, 255, (args, ctx) => {
  const n = aggNumbers(args, ctx);
  if (isErr(n)) return n;
  if (!n.length) return err('#DIV/0!', { kind: 'averageEmpty' });
  return n.reduce((s, x) => s + x, 0) / n.length;
});
def('MIN', 1, 255, (args, ctx) => {
  const n = aggNumbers(args, ctx);
  return isErr(n) ? n : n.length ? Math.min(...n) : 0;
});
def('MAX', 1, 255, (args, ctx) => {
  const n = aggNumbers(args, ctx);
  return isErr(n) ? n : n.length ? Math.max(...n) : 0;
});
def('COUNT', 1, 255, (args, ctx) => {
  let k = 0;
  for (const a of args) {
    if (a instanceof RangeRef) { for (const v of rangeCells(a, ctx)) if (typeof v === 'number') k++; }
    else if (a instanceof ArrayValue) { for (const v of a.data.flat()) if (typeof v === 'number') k++; }
    else if (typeof a === 'number' || typeof a === 'boolean') k++;
    else if (typeof a === 'string' && !isErr(toNumber(a, ctx.region))) k++;
  }
  return k;
});
def('COUNTA', 1, 255, (args, ctx) => {
  let k = 0;
  for (const a of args) {
    if (a instanceof RangeRef) { for (const v of rangeCells(a, ctx)) if (v !== null) k++; }
    else if (a instanceof ArrayValue) { for (const v of a.data.flat()) if (v !== null) k++; }
    else if (a !== MISSING) k++;
  }
  return k;
});

/* ---------- Arrays (used by SUMPRODUCT now, and by dynamic arrays later) ---------- */

export class ArrayValue {
  constructor(data) { this.data = data; }
  get h() { return this.data.length; }
  get w() { return this.data[0] ? this.data[0].length : 0; }
}
function toArr(v, ctx) {
  if (v instanceof ArrayValue) return v;
  if (v instanceof RangeRef) {
    const ext = v.sheet.extent();
    const r2 = Math.min(v.r2, Math.max(v.r1, ext.rows - 1)); const c2 = Math.min(v.c2, Math.max(v.c1, ext.cols - 1));
    const d = [];
    for (let r = v.r1; r <= r2; r++) { const row = []; for (let c = v.c1; c <= c2; c++) row.push(ctx.wb.cellValue(v.sheet, r, c)); d.push(row); }
    return new ArrayValue(d);
  }
  return new ArrayValue([[v === MISSING ? null : v]]);
}
const isArrayish = (v) => (v instanceof ArrayValue && (v.h > 1 || v.w > 1)) || (v instanceof RangeRef && v.size > 1);
/** Element-by-element, broadcasting single rows or columns, as Excel does. */
function mapArrays(arrs, fn) {
  const H = Math.max(...arrs.map((a) => a.h)); const W = Math.max(...arrs.map((a) => a.w));
  const out = [];
  for (let r = 0; r < H; r++) {
    const row = [];
    for (let c = 0; c < W; c++) {
      const vals = arrs.map((a) => { const rr = a.h === 1 ? 0 : r; const cc = a.w === 1 ? 0 : c; return rr < a.h && cc < a.w ? a.data[rr][cc] : err('#N/A'); });
      row.push(fn(...vals));
    }
    out.push(row);
  }
  return new ArrayValue(out);
}
/** Every value inside a reference, array or single value. */
function flat(v, ctx) {
  if (v instanceof RangeRef || v instanceof ArrayValue) return toArr(v, ctx).data.flat();
  return [v === MISSING ? null : v];
}
function toBool(v, region) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === null || v === MISSING) return false;
  if (isErr(v)) return v;
  if (typeof v === 'string') { const u = v.trim().toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; }
  return err('#VALUE!');
}
const num = (v, ctx) => toNumber(scalar(v, ctx), ctx.region);
const txt = (v, ctx) => { const s = scalar(v, ctx); return isErr(s) ? s : toText(s, ctx.region); };
const intArg = (v, ctx) => { const n = num(v, ctx); return isErr(n) ? n : Math.trunc(n); };

/* ---------- Logic ---------- */
def('IF', 1, 3, (args, ctx) => {
  const [c, a = true, b = false] = args;
  const pick = (cv, x, y) => { const t = toBool(cv, ctx.region); if (isErr(t)) return t; const out = t ? x : y; return out === MISSING ? (t ? 0 : false) : out; };
  if (isArrayish(c)) return mapArrays([toArr(c, ctx), toArr(a, ctx), toArr(b, ctx)], pick);
  const out = pick(scalar(c, ctx), a, b);
  return out instanceof RangeRef || out instanceof ArrayValue || isErr(out) ? out : scalar(out, ctx);
});
def('IFS', 2, 254, (args, ctx) => {
  if (args.length % 2) return err('#N/A');
  for (let i = 0; i < args.length; i += 2) {
    const t = toBool(scalar(args[i], ctx), ctx.region);
    if (isErr(t)) return t;
    if (t) return args[i + 1];
  }
  return err('#N/A', { kind: 'ifsNoMatch' });
});
function logic(args, ctx, all) {
  let seen = false; let acc = all;
  for (const a of args) {
    const vals = a instanceof RangeRef || a instanceof ArrayValue ? flat(a, ctx).filter((v) => typeof v === 'boolean' || typeof v === 'number' || isErr(v)) : [scalar(a, ctx)];
    for (const v of vals) {
      if (v === null) continue;
      const b = toBool(v, ctx.region);
      if (isErr(b)) return b;
      seen = true; acc = all ? acc && b : acc || b;
    }
  }
  return seen ? acc : err('#VALUE!');
}
def('AND', 1, 255, (args, ctx) => logic(args, ctx, true));
def('OR', 1, 255, (args, ctx) => logic(args, ctx, false));
def('NOT', 1, 1, (args, ctx) => { const b = toBool(scalar(args[0], ctx), ctx.region); return isErr(b) ? b : !b; });
def('IFERROR', 2, 2, (args, ctx) => { const v = scalar(args[0], ctx); return isErr(v) ? args[1] : args[0]; });
def('IFNA', 2, 2, (args, ctx) => { const v = scalar(args[0], ctx); return isErr(v) && v.code === '#N/A' ? args[1] : args[0]; });

/* ---------- Conditional counting and summing ---------- */
function wildcardRe(pattern) {
  let re = '';
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === '~' && i + 1 < pattern.length) { re += escRe(pattern[++i]); continue; }
    re += ch === '*' ? '.*' : ch === '?' ? '.' : escRe(ch);
  }
  return new RegExp('^' + re + '$', 'i');
}
/** A test function for COUNTIF-style criteria: 10, ">=10", "East", "<>East", "Ea*", "". */
export function makeCriteria(crit, region) {
  if (isErr(crit)) return () => false;
  if (typeof crit === 'number') return (v) => (typeof v === 'number' ? v === crit : typeof v === 'string' && parseNumberText(v, region)?.value === crit);
  if (typeof crit === 'boolean') return (v) => v === crit;
  if (crit === null || crit === MISSING) return (v) => v === null || v === '';
  const s = String(crit);
  const m = /^(<=|>=|<>|=|<|>)?([\s\S]*)$/.exec(s);
  const op = m[1] || '='; const rest = m[2];
  const n = parseNumberText(rest, region); const d = n ? null : parseDateText(rest, region);
  const target = n ? n.value : d;
  if (target !== null && target !== undefined && rest.trim() !== '') {
    const asNum = (v) => (typeof v === 'number' ? v : typeof v === 'string' ? parseNumberText(v, region)?.value ?? null : null);
    return (v) => {
      const x = asNum(v);
      if (op === '<>') return x === null || x !== target;
      if (x === null) return false;
      return op === '=' ? x === target : op === '<' ? x < target : op === '>' ? x > target : op === '<=' ? x <= target : x >= target;
    };
  }
  const low = rest.toLowerCase();
  if (rest === '') {
    if (op === '=') return (v) => v === null || v === '';
    if (op === '<>') return (v) => v !== null && v !== '';
  }
  if (/^(true|false)$/i.test(rest) && (op === '=' || op === '<>')) { const b = /^true$/i.test(rest); return (v) => (op === '=' ? v === b : v !== b); }
  if (op === '=' || op === '<>') {
    const re = /[*?~]/.test(rest) ? wildcardRe(rest) : null;
    const eq = (v) => typeof v === 'string' && (re ? re.test(v) : v.toLowerCase() === low);
    return op === '=' ? eq : (v) => !eq(v);
  }
  return (v) => {
    if (typeof v !== 'string') return false;
    const c = compareValues(v, rest);
    return op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0;
  };
}
function critArgs(pairs, ctx) {
  // pairs: [[range, criteria], ...] -> { cells: [[values...]...], tests, h, w } or error
  let h = null; let w = null; const cols = [];
  for (const [rg, cr] of pairs) {
    if (!(rg instanceof RangeRef)) return err('#VALUE!', { kind: 'needRange' });
    if (h === null) { h = rg.rows; w = rg.cols; } else if (rg.rows !== h || rg.cols !== w) return err('#VALUE!', { kind: 'sizeMismatch' });
    const c = scalar(cr, ctx);
    cols.push({ vals: toArr(rg, ctx).data, test: makeCriteria(c, ctx.region) });
  }
  return { cols, h, w };
}
function matches(ca, r, c) { return ca.cols.every((k) => { const row = k.vals[r]; return k.test(row ? (row[c] ?? null) : null); }); }
def('COUNTIF', 2, 2, (args, ctx) => {
  const ca = critArgs([[args[0], args[1]]], ctx); if (isErr(ca)) return ca;
  let k = 0; for (let r = 0; r < ca.h; r++) for (let c = 0; c < ca.w; c++) if (matches(ca, r, c)) k++;
  return k;
});
def('COUNTIFS', 2, 254, (args, ctx) => {
  if (args.length % 2) return err('#VALUE!');
  const pairs = []; for (let i = 0; i < args.length; i += 2) pairs.push([args[i], args[i + 1]]);
  const ca = critArgs(pairs, ctx); if (isErr(ca)) return ca;
  let k = 0; for (let r = 0; r < ca.h; r++) for (let c = 0; c < ca.w; c++) if (matches(ca, r, c)) k++;
  return k;
});
function sumLike(sumRange, pairs, ctx, avg) {
  const ca = critArgs(pairs, ctx); if (isErr(ca)) return ca;
  if (!(sumRange instanceof RangeRef)) return err('#VALUE!', { kind: 'needRange' });
  const sv = toArr(new RangeRef(sumRange.sheet, sumRange.r1, sumRange.c1, sumRange.r1 + ca.h - 1, sumRange.c1 + ca.w - 1), ctx).data;
  let s = 0; let k = 0;
  for (let r = 0; r < ca.h; r++) for (let c = 0; c < ca.w; c++) {
    if (!matches(ca, r, c)) continue;
    const v = sv[r]?.[c] ?? null;
    if (isErr(v)) return v;
    if (typeof v === 'number') { s += v; k++; }
  }
  if (avg) return k ? s / k : err('#DIV/0!', { kind: 'averageEmpty' });
  return s;
}
def('SUMIF', 2, 3, (args, ctx) => sumLike(args[2] && args[2] !== MISSING ? args[2] : args[0], [[args[0], args[1]]], ctx, false));
def('AVERAGEIF', 2, 3, (args, ctx) => sumLike(args[2] && args[2] !== MISSING ? args[2] : args[0], [[args[0], args[1]]], ctx, true));
function sumsArgs(args, ctx, avg) {
  if (args.length < 3 || args.length % 2 === 0) return err('#VALUE!');
  const pairs = []; for (let i = 1; i < args.length; i += 2) pairs.push([args[i], args[i + 1]]);
  const s = args[0];
  if (s instanceof RangeRef && pairs[0][0] instanceof RangeRef && (s.rows !== pairs[0][0].rows || s.cols !== pairs[0][0].cols)) return err('#VALUE!', { kind: 'sizeMismatch' });
  return sumLike(s, pairs, ctx, avg);
}
def('SUMIFS', 3, 255, (args, ctx) => sumsArgs(args, ctx, false));
def('AVERAGEIFS', 3, 255, (args, ctx) => sumsArgs(args, ctx, true));
def('SUMPRODUCT', 1, 255, (args, ctx) => {
  const arrs = args.map((a) => toArr(a, ctx));
  const h = arrs[0].h; const w = arrs[0].w;
  if (arrs.some((a) => a.h !== h || a.w !== w)) return err('#VALUE!', { kind: 'sizeMismatch' });
  let s = 0;
  for (let r = 0; r < h; r++) for (let c = 0; c < w; c++) {
    let p = 1;
    for (const a of arrs) { const v = a.data[r][c]; if (isErr(v)) return v; p *= typeof v === 'number' ? v : 0; }
    s += p;
  }
  return s;
});

/* ---------- Text ---------- */
def('LEFT', 1, 2, (args, ctx) => { const s = txt(args[0], ctx); if (isErr(s)) return s; const n = args[1] === undefined || args[1] === MISSING ? 1 : intArg(args[1], ctx); if (isErr(n)) return n; return n < 0 ? err('#VALUE!') : s.slice(0, n); });
def('RIGHT', 1, 2, (args, ctx) => { const s = txt(args[0], ctx); if (isErr(s)) return s; const n = args[1] === undefined || args[1] === MISSING ? 1 : intArg(args[1], ctx); if (isErr(n)) return n; return n < 0 ? err('#VALUE!') : n === 0 ? '' : s.slice(-n); });
def('MID', 3, 3, (args, ctx) => { const s = txt(args[0], ctx); if (isErr(s)) return s; const a = intArg(args[1], ctx); if (isErr(a)) return a; const n = intArg(args[2], ctx); if (isErr(n)) return n; if (a < 1 || n < 0) return err('#VALUE!'); return s.substr(a - 1, n); });
def('LEN', 1, 1, (args, ctx) => { const s = txt(args[0], ctx); return isErr(s) ? s : s.length; });
def('TRIM', 1, 1, (args, ctx) => { const s = txt(args[0], ctx); return isErr(s) ? s : s.replace(/ +/g, ' ').replace(/^ | $/g, ''); });
def('CLEAN', 1, 1, (args, ctx) => { const s = txt(args[0], ctx); return isErr(s) ? s : s.replace(/[\x00-\x1f]/g, ''); });
def('UPPER', 1, 1, (args, ctx) => { const s = txt(args[0], ctx); return isErr(s) ? s : s.toUpperCase(); });
def('LOWER', 1, 1, (args, ctx) => { const s = txt(args[0], ctx); return isErr(s) ? s : s.toLowerCase(); });
def('PROPER', 1, 1, (args, ctx) => { const s = txt(args[0], ctx); return isErr(s) ? s : s.toLowerCase().replace(/(^|[^a-zÀ-ɏ])([a-zÀ-ɏ])/g, (m, a, b) => a + b.toUpperCase()); });
function findText(args, ctx, sensitive) {
  const f = txt(args[0], ctx); if (isErr(f)) return f;
  const s = txt(args[1], ctx); if (isErr(s)) return s;
  const st = args[2] === undefined || args[2] === MISSING ? 1 : intArg(args[2], ctx); if (isErr(st)) return st;
  if (st < 1 || st > s.length + 1) return err('#VALUE!');
  if (sensitive) { const i = s.indexOf(f, st - 1); return i < 0 ? err('#VALUE!', { kind: 'notFound' }) : i + 1; }
  if (/[*?~]/.test(f)) {
    const body = wildcardRe(f).source.slice(1, -1);
    const m = new RegExp(body, 'i').exec(s.slice(st - 1));
    return m ? m.index + st : err('#VALUE!', { kind: 'notFound' });
  }
  const i = s.toLowerCase().indexOf(f.toLowerCase(), st - 1);
  return i < 0 ? err('#VALUE!', { kind: 'notFound' }) : i + 1;
}
def('FIND', 2, 3, (args, ctx) => findText(args, ctx, true));
def('SEARCH', 2, 3, (args, ctx) => findText(args, ctx, false));
def('SUBSTITUTE', 3, 4, (args, ctx) => {
  const s = txt(args[0], ctx); if (isErr(s)) return s;
  const o = txt(args[1], ctx); if (isErr(o)) return o;
  const nw = txt(args[2], ctx); if (isErr(nw)) return nw;
  if (!o) return s;
  if (args[3] === undefined || args[3] === MISSING) return s.split(o).join(nw);
  const k = intArg(args[3], ctx); if (isErr(k)) return k; if (k < 1) return err('#VALUE!');
  let idx = -1; for (let i = 0; i < k; i++) { idx = s.indexOf(o, idx + 1); if (idx < 0) return s; }
  return s.slice(0, idx) + nw + s.slice(idx + o.length);
});
def('CONCAT', 1, 255, (args, ctx) => {
  let out = '';
  for (const a of args) for (const v of flat(a, ctx)) { if (isErr(v)) return v; out += toText(v, ctx.region); }
  return out;
});
def('TEXTJOIN', 3, 255, (args, ctx) => {
  const d = txt(args[0], ctx); if (isErr(d)) return d;
  const ign = toBool(scalar(args[1], ctx), ctx.region); if (isErr(ign)) return ign;
  const parts = [];
  for (const a of args.slice(2)) for (const v of flat(a, ctx)) {
    if (isErr(v)) return v;
    const s = toText(v, ctx.region);
    if (ign && s === '') continue;
    parts.push(s);
  }
  return parts.join(d);
});
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const weekday1 = (s) => ((((Math.floor(s) - 1) % 7) + 7) % 7) + 1; // 1 = Sunday
function splitSections(fmt) {
  const out = ['']; let q = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '"') q = !q;
    if (ch === '\\' && !q) { out[out.length - 1] += ch + (fmt[i + 1] ?? ''); i++; continue; }
    if (ch === ';' && !q) { out.push(''); continue; }
    out[out.length - 1] += ch;
  }
  return out;
}
/** The TEXT function: number and date format codes such as "0.00", "#,##0", "0%", "mm/dd/yyyy", "mmm yyyy", "dddd". */
export function formatCode(x, code) {
  const secs = splitSections(code);
  let sec = secs[0]; let neg = false;
  if (x < 0 && secs[1] !== undefined) { sec = secs[1]; x = -x; } else if (x === 0 && secs[2] !== undefined) sec = secs[2]; else if (x < 0) neg = true;
  const bare = sec.replace(/"[^"]*"|\\./g, '');
  const isDate = /[dy]/i.test(bare) || (/m/i.test(bare) && !/[0#?]/.test(bare));
  if (isDate) {
    const { y, m, d } = serialToDate(x);
    let out = ''; let i = 0;
    while (i < sec.length) {
      const rest = sec.slice(i);
      if (rest[0] === '"') { const j = sec.indexOf('"', i + 1); out += sec.slice(i + 1, j < 0 ? sec.length : j); i = j < 0 ? sec.length : j + 1; continue; }
      if (rest[0] === '\\') { out += rest[1] ?? ''; i += 2; continue; }
      const t = /^(yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d)/i.exec(rest);
      if (t) {
        const k = t[1].toLowerCase();
        out += { yyyy: String(y), yy: String(y).slice(-2), mmmmm: MONTHS[m - 1][0], mmmm: MONTHS[m - 1], mmm: MONTHS[m - 1].slice(0, 3), mm: String(m).padStart(2, '0'), m: String(m), dddd: DAYS[weekday1(x) - 1], ddd: DAYS[weekday1(x) - 1].slice(0, 3), dd: String(d).padStart(2, '0'), d: String(d) }[k];
        i += k.length; continue;
      }
      out += rest[0]; i++;
    }
    return out;
  }
  // Numbers: literal prefix, the digit pattern, literal suffix.
  let prefix = ''; let core = ''; let suffix = ''; let stage = 0; let pct = 0;
  for (let i = 0; i < sec.length; i++) {
    const ch = sec[i];
    if (ch === '"') { const j = sec.indexOf('"', i + 1); const lit = sec.slice(i + 1, j < 0 ? sec.length : j); i = j < 0 ? sec.length : j; if (stage === 0) prefix += lit; else { stage = 2; suffix += lit; } continue; }
    if (ch === '\\') { const lit = sec[i + 1] ?? ''; i++; if (stage === 0) prefix += lit; else { stage = 2; suffix += lit; } continue; }
    if (/[0#?.,]/.test(ch) && stage < 2 && (stage === 1 || ch !== ',')) { stage = 1; core += ch; continue; }
    if (ch === '%') pct++;
    if (stage === 0) prefix += ch; else { stage = 2; suffix += ch; }
  }
  x *= 100 ** pct;
  const [ip = '', fp = ''] = core.replace(/,/g, '').split('.');
  const maxDec = (fp.match(/[0#?]/g) || []).length; const minDec = (fp.match(/0/g) || []).length;
  const minInt = (ip.match(/0/g) || []).length;
  let s = roundTo(Math.abs(x), maxDec).toFixed(maxDec);
  let [a, b = ''] = s.split('.');
  while (b.length > minDec && b.endsWith('0')) b = b.slice(0, -1);
  if (a === '0' && minInt === 0) a = '';
  a = a.padStart(minInt, '0');
  if (core.includes(',')) a = a.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return (neg && Number(s) !== 0 ? '-' : '') + prefix + (b ? a + '.' + b : a) + suffix;
}
def('TEXT', 2, 2, (args, ctx) => {
  let v = scalar(args[0], ctx); if (isErr(v)) return v;
  const code = txt(args[1], ctx); if (isErr(code)) return code;
  if (typeof v === 'string') { const n = toNumber(v, ctx.region); if (isErr(n)) return v; v = n; }
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return formatCode(v ?? 0, code);
});

/* ---------- Dates ---------- */
function ymd(v, ctx) { const n = num(v, ctx); if (isErr(n)) return n; if (n < 0) return err('#NUM!'); return serialToDate(n); }
function serialFromParts(y, m, d) {
  if (y < 1900) y += 1900;
  const dt = new Date(Date.UTC(y, m - 1, 1));
  dt.setUTCDate(d);
  if (y === 1900 && m === 2 && d === 29) return 60;
  return dateToSerial(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
}
function addMonths(serial, months, endOfMonth) {
  const { y, m, d } = serialToDate(serial);
  const total = (y * 12 + (m - 1)) + months;
  const ny = Math.floor(total / 12); const nm = (total % 12) + 1;
  const dim = new Date(Date.UTC(ny, nm, 0)).getUTCDate();
  return dateToSerial(ny, nm, endOfMonth ? dim : Math.min(d, dim));
}
def('TODAY', 0, 0, () => { const t = new Date(); return dateToSerial(t.getFullYear(), t.getMonth() + 1, t.getDate()); });
def('DATE', 3, 3, (args, ctx) => {
  const [y, m, d] = args.map((a) => intArg(a, ctx));
  for (const x of [y, m, d]) if (isErr(x)) return x;
  if (y < 0 || y > 9999) return err('#NUM!');
  const s = serialFromParts(y, m, d);
  return s < 0 ? err('#NUM!') : s;
});
def('YEAR', 1, 1, (args, ctx) => { const p = ymd(args[0], ctx); return isErr(p) ? p : p.y; });
def('MONTH', 1, 1, (args, ctx) => { const p = ymd(args[0], ctx); return isErr(p) ? p : p.m; });
def('DAY', 1, 1, (args, ctx) => { const p = ymd(args[0], ctx); return isErr(p) ? p : (Math.floor(num(args[0], ctx)) === 0 ? 0 : p.d); });
def('EDATE', 2, 2, (args, ctx) => { const s = num(args[0], ctx); if (isErr(s)) return s; const k = intArg(args[1], ctx); if (isErr(k)) return k; return addMonths(Math.floor(s), k, false); });
def('EOMONTH', 2, 2, (args, ctx) => { const s = num(args[0], ctx); if (isErr(s)) return s; const k = intArg(args[1], ctx); if (isErr(k)) return k; return addMonths(Math.floor(s), k, true); });
def('WEEKDAY', 1, 2, (args, ctx) => {
  const s = num(args[0], ctx); if (isErr(s)) return s;
  const t = args[1] === undefined || args[1] === MISSING ? 1 : intArg(args[1], ctx); if (isErr(t)) return t;
  const w = weekday1(s); // 1 Sunday … 7 Saturday
  if (t === 1 || t === 17) return w;
  if (t === 2 || t === 11) return ((w + 5) % 7) + 1;
  if (t === 3) return (w + 5) % 7;
  if (t >= 12 && t <= 16) { const start = t - 10; return ((w - 1 - start + 7) % 7) + 1; } // 12 Tuesday … 16 Saturday as day 1
  return err('#NUM!');
});
def('NETWORKDAYS', 2, 3, (args, ctx) => {
  let a = num(args[0], ctx); if (isErr(a)) return a; let b = num(args[1], ctx); if (isErr(b)) return b;
  a = Math.floor(a); b = Math.floor(b);
  const hol = new Set();
  if (args[2] !== undefined && args[2] !== MISSING) for (const v of flat(args[2], ctx)) { if (isErr(v)) return v; if (typeof v === 'number') hol.add(Math.floor(v)); }
  const sign = a <= b ? 1 : -1; const lo = Math.min(a, b); const hi = Math.max(a, b);
  let k = 0;
  for (let s = lo; s <= hi; s++) { const w = weekday1(s); if (w !== 1 && w !== 7 && !hol.has(s)) k++; }
  return sign * k;
});
def('DATEDIF', 3, 3, (args, ctx) => {
  const a = num(args[0], ctx); if (isErr(a)) return a; const b = num(args[1], ctx); if (isErr(b)) return b;
  const unit = txt(args[2], ctx); if (isErr(unit)) return unit;
  if (a > b) return err('#NUM!');
  const p = serialToDate(a); const q = serialToDate(b);
  let months = (q.y - p.y) * 12 + (q.m - p.m); if (q.d < p.d) months--;
  switch (unit.toUpperCase()) {
    case 'Y': return Math.floor(months / 12);
    case 'M': return months;
    case 'D': return Math.floor(b) - Math.floor(a);
    case 'YM': return ((months % 12) + 12) % 12;
    case 'MD': { if (q.d >= p.d) return q.d - p.d; const dimPrev = new Date(Date.UTC(q.y, q.m - 1, 0)).getUTCDate(); return dimPrev - p.d + q.d; }
    case 'YD': { let s = dateToSerial(q.y, p.m, Math.min(p.d, new Date(Date.UTC(q.y, p.m, 0)).getUTCDate())); if (s > Math.floor(b)) s = dateToSerial(q.y - 1, p.m, Math.min(p.d, new Date(Date.UTC(q.y - 1, p.m, 0)).getUTCDate())); return Math.floor(b) - s; }
    default: return err('#NUM!');
  }
});

/* ---------- Rounding ---------- */
function roundTo(x, d, mode = 'round') {
  const f = 10 ** Math.abs(d);
  const ax = Math.abs(x);
  const y = Number((d >= 0 ? ax * f : ax / f).toPrecision(15));
  const r = mode === 'up' ? Math.ceil(y) : mode === 'down' ? Math.floor(y) : Math.round(y);
  const back = d >= 0 ? r / f : r * f;
  return Math.sign(x) * Number(back.toPrecision(15));
}
for (const [name, mode] of [['ROUND', 'round'], ['ROUNDUP', 'up'], ['ROUNDDOWN', 'down']]) {
  def(name, 2, 2, (args, ctx) => { const x = num(args[0], ctx); if (isErr(x)) return x; const d = intArg(args[1], ctx); if (isErr(d)) return d; return roundTo(x, d, mode); });
}
def('INT', 1, 1, (args, ctx) => { const x = num(args[0], ctx); return isErr(x) ? x : Math.floor(x); });
def('MOD', 2, 2, (args, ctx) => {
  const a = num(args[0], ctx); if (isErr(a)) return a; const b = num(args[1], ctx); if (isErr(b)) return b;
  if (b === 0) return err('#DIV/0!');
  return Number((a - b * Math.floor(a / b)).toPrecision(15));
});

/* ---------- Lookups ---------- */
function vector(v, ctx) {
  const a = toArr(v, ctx);
  if (a.h !== 1 && a.w !== 1) return null;
  return a.h === 1 ? a.data[0] : a.data.map((r) => r[0]);
}
const same = (a, b) => a !== null && compareValues(a, b) === 0 && typeof a === typeof b;
function exactIndex(vals, look, wild, fromEnd = false) {
  const re = wild && typeof look === 'string' && /[*?~]/.test(look) ? wildcardRe(look) : null;
  const order = vals.map((_, i) => i); if (fromEnd) order.reverse();
  for (const i of order) {
    const v = vals[i];
    if (re ? typeof v === 'string' && re.test(v) : typeof look === 'number' ? typeof v === 'number' && compareValues(v, look) === 0 : same(v, look)) return i;
  }
  return -1;
}
/** Excel's approximate match: a binary search for the last value <= the lookup value (data must be sorted). */
function approxIndex(vals, look) {
  let lo = 0; let hi = vals.length - 1; let res = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1; const v = vals[mid];
    if (v === null || typeof v !== typeof look) { // skip blanks and other types, as Excel does
      let k = mid; while (k <= hi && (vals[k] === null || typeof vals[k] !== typeof look)) k++;
      if (k > hi) { hi = mid - 1; continue; }
      if (compareValues(vals[k], look) <= 0) { res = k; lo = k + 1; } else hi = mid - 1;
      continue;
    }
    if (compareValues(v, look) <= 0) { res = mid; lo = mid + 1; } else hi = mid - 1;
  }
  return res;
}
function lookupCore(args, ctx, horizontal) {
  const look = scalar(args[0], ctx); if (isErr(look)) return look;
  const tbl = toArr(args[1], ctx);
  const k = intArg(args[2], ctx); if (isErr(k)) return k;
  const approx = args[3] === undefined || args[3] === MISSING ? true : toBool(scalar(args[3], ctx), ctx.region);
  if (isErr(approx)) return approx;
  if (k < 1) return err('#VALUE!');
  const keys = horizontal ? tbl.data[0] : tbl.data.map((r) => r[0]);
  if (k > (horizontal ? tbl.h : tbl.w)) return err('#REF!', { kind: 'colTooBig' });
  const i = approx ? approxIndex(keys, look) : exactIndex(keys, look, true);
  if (i < 0) return err('#N/A', { kind: 'notFound', approx: !!approx });
  const v = horizontal ? tbl.data[k - 1][i] : tbl.data[i][k - 1];
  return v === null ? 0 : v;
}
def('VLOOKUP', 3, 4, (args, ctx) => lookupCore(args, ctx, false));
def('HLOOKUP', 3, 4, (args, ctx) => lookupCore(args, ctx, true));
def('INDEX', 2, 3, (args, ctx) => {
  const src = args[0];
  const a = toArr(src, ctx);
  let r = intArg(args[1], ctx); if (isErr(r)) return r;
  let c = args[2] === undefined || args[2] === MISSING ? null : intArg(args[2], ctx); if (isErr(c)) return c;
  if (c === null) { if (a.h === 1 && a.w > 1) { c = r; r = 1; } else c = a.w === 1 ? 1 : 0; }
  if (r < 0 || c < 0 || r > a.h || c > a.w) return err('#REF!');
  if (src instanceof RangeRef) {
    const r1 = r === 0 ? src.r1 : src.r1 + r - 1; const r2 = r === 0 ? src.r2 : r1;
    const c1 = c === 0 ? src.c1 : src.c1 + c - 1; const c2 = c === 0 ? src.c2 : c1;
    return new RangeRef(src.sheet, r1, c1, r2, c2);
  }
  if (r === 0 || c === 0) return new ArrayValue(r === 0 ? a.data.map((row) => [row[c - 1]]) : [a.data[r - 1]]);
  return a.data[r - 1][c - 1];
});
def('MATCH', 2, 3, (args, ctx) => {
  const look = scalar(args[0], ctx); if (isErr(look)) return look;
  const vals = vector(args[1], ctx); if (!vals) return err('#N/A');
  const t = args[2] === undefined || args[2] === MISSING ? 1 : intArg(args[2], ctx); if (isErr(t)) return t;
  let i;
  if (t === 0) i = exactIndex(vals, look, true);
  else if (t > 0) i = approxIndex(vals, look);
  else { i = -1; for (let k = 0; k < vals.length; k++) { if (vals[k] !== null && compareValues(vals[k], look) >= 0) i = k; else break; } }
  return i < 0 ? err('#N/A', { kind: 'notFound' }) : i + 1;
});
function xIndex(vals, look, mode, search) {
  const fromEnd = search === -1 || search === -2;
  if (mode === 0 || mode === 2) return exactIndex(vals, look, mode === 2, fromEnd);
  let best = -1;
  const order = vals.map((_, i) => i); if (fromEnd) order.reverse();
  for (const i of order) {
    const v = vals[i]; if (v === null || typeof v !== typeof look) continue;
    const c = compareValues(v, look);
    if (c === 0) return i;
    if (mode === -1 && c < 0 && (best < 0 || compareValues(v, vals[best]) > 0)) best = i;
    if (mode === 1 && c > 0 && (best < 0 || compareValues(v, vals[best]) < 0)) best = i;
  }
  return best;
}
def('XLOOKUP', 3, 6, (args, ctx) => {
  const look = scalar(args[0], ctx); if (isErr(look)) return look;
  const la = toArr(args[1], ctx);
  if (la.h !== 1 && la.w !== 1) return err('#VALUE!');
  const vertical = la.w === 1 && la.h >= 1 && !(la.h === 1 && la.w > 1);
  const vals = vertical ? la.data.map((r) => r[0]) : la.data[0];
  const mode = args[4] === undefined || args[4] === MISSING ? 0 : intArg(args[4], ctx); if (isErr(mode)) return mode;
  const search = args[5] === undefined || args[5] === MISSING ? 1 : intArg(args[5], ctx); if (isErr(search)) return search;
  const i = xIndex(vals, look, mode, search);
  if (i < 0) return args[3] !== undefined && args[3] !== MISSING ? args[3] : err('#N/A', { kind: 'notFound' });
  const ret = args[2];
  if (ret instanceof RangeRef) {
    if (vertical ? ret.rows !== vals.length : ret.cols !== vals.length) return err('#VALUE!', { kind: 'sizeMismatch' });
    return vertical ? new RangeRef(ret.sheet, ret.r1 + i, ret.c1, ret.r1 + i, ret.c2) : new RangeRef(ret.sheet, ret.r1, ret.c1 + i, ret.r2, ret.c1 + i);
  }
  const ra = toArr(ret, ctx);
  if (vertical ? ra.h !== vals.length : ra.w !== vals.length) return err('#VALUE!', { kind: 'sizeMismatch' });
  return vertical ? new ArrayValue([ra.data[i]]) : new ArrayValue(ra.data.map((row) => [row[i]]));
});
def('XMATCH', 2, 4, (args, ctx) => {
  const look = scalar(args[0], ctx); if (isErr(look)) return look;
  const vals = vector(args[1], ctx); if (!vals) return err('#VALUE!');
  const mode = args[2] === undefined || args[2] === MISSING ? 0 : intArg(args[2], ctx); if (isErr(mode)) return mode;
  const search = args[3] === undefined || args[3] === MISSING ? 1 : intArg(args[3], ctx); if (isErr(search)) return search;
  const i = xIndex(vals, look, mode, search);
  return i < 0 ? err('#N/A', { kind: 'notFound' }) : i + 1;
});


/* ---------- Level 4: dynamic arrays ---------- */

const given = (v) => v !== undefined && v !== MISSING;
const optNum = (v, ctx, dflt) => (given(v) ? num(v, ctx) : dflt);
const optInt = (v, ctx, dflt) => (given(v) ? intArg(v, ctx) : dflt);
const optBool = (v, ctx, dflt) => (given(v) ? toBool(scalar(v, ctx), ctx.region) : dflt);
const emptyArr = (kind) => err('#CALC!', { kind });
const transpose = (d) => (d.length ? d[0].map((_, c) => d.map((row) => row[c])) : []);
const firstErr = (vals) => vals.find((v) => isErr(v));
const keyOf = (v) => (typeof v === 'string' ? 's:' + v.toLowerCase() : typeof v + ':' + String(v));

def('FILTER', 2, 3, (args, ctx) => {
  const A = toArr(args[0], ctx); const I = toArr(args[1], ctx);
  let rowsMode;
  if (I.w === 1 && I.h === A.h) rowsMode = true;
  else if (I.h === 1 && I.w === A.w) rowsMode = false;
  else return err('#VALUE!', { kind: 'filterSize' });
  const keep = [];
  for (const v of I.data.flat()) { if (isErr(v)) return v; const b = toBool(v, ctx.region); if (isErr(b)) return b; keep.push(b); }
  const out = rowsMode ? A.data.filter((_, i) => keep[i]) : A.data.map((row) => row.filter((_, i) => keep[i]));
  if (!out.length || !out[0].length) return given(args[2]) ? args[2] : emptyArr('filterEmpty');
  return new ArrayValue(out);
});
function sortRows(rows, keys) {
  return rows.map((row, i) => ({ row, i })).sort((x, y) => {
    for (const k of keys) { const c = compareValues(k.get(x), k.get(y)); if (c) return k.desc ? -c : c; }
    return x.i - y.i;
  }).map((x) => x.row);
}
def('SORT', 1, 4, (args, ctx) => {
  const A = toArr(args[0], ctx);
  const idx = optInt(args[1], ctx, 1); if (isErr(idx)) return idx;
  const ord = optInt(args[2], ctx, 1); if (isErr(ord)) return ord;
  const byCol = optBool(args[3], ctx, false); if (isErr(byCol)) return byCol;
  const data = byCol ? transpose(A.data) : A.data;
  if (idx < 1 || idx > (data[0] || []).length || (ord !== 1 && ord !== -1)) return err('#VALUE!');
  const out = sortRows(data, [{ get: (x) => x.row[idx - 1], desc: ord === -1 }]);
  return new ArrayValue(byCol ? transpose(out) : out);
});
def('SORTBY', 2, 253, (args, ctx) => {
  const A = toArr(args[0], ctx);
  const keys = [];
  for (let i = 1; i < args.length; i += 2) {
    const B = toArr(args[i], ctx);
    const ord = optInt(args[i + 1], ctx, 1); if (isErr(ord)) return ord;
    if (ord !== 1 && ord !== -1) return err('#VALUE!');
    let vals;
    if (B.w === 1 && B.h === A.h) vals = B.data.map((r) => r[0]);
    else if (B.h === 1 && B.w === A.h && A.h > 1) vals = B.data[0];
    else return err('#VALUE!', { kind: 'sortbySize' });
    keys.push({ get: (x) => vals[x.i], desc: ord === -1 });
  }
  return new ArrayValue(sortRows(A.data, keys));
});
def('UNIQUE', 1, 3, (args, ctx) => {
  const A = toArr(args[0], ctx);
  const byCol = optBool(args[1], ctx, false); if (isErr(byCol)) return byCol;
  const once = optBool(args[2], ctx, false); if (isErr(once)) return once;
  const data = byCol ? transpose(A.data) : A.data;
  const counts = new Map(); const order = [];
  for (const row of data) { const k = row.map(keyOf).join('|'); if (!counts.has(k)) { counts.set(k, 0); order.push([k, row]); } counts.set(k, counts.get(k) + 1); }
  const out = order.filter(([k]) => !once || counts.get(k) === 1).map(([, row]) => row);
  if (!out.length) return emptyArr('uniqueEmpty');
  return new ArrayValue(byCol ? transpose(out) : out);
});
def('SEQUENCE', 1, 4, (args, ctx) => {
  const rows = intArg(args[0], ctx); if (isErr(rows)) return rows;
  const cols = optInt(args[1], ctx, 1); if (isErr(cols)) return cols;
  const start = optNum(args[2], ctx, 1); if (isErr(start)) return start;
  const step = optNum(args[3], ctx, 1); if (isErr(step)) return step;
  if (rows < 1 || cols < 1) return emptyArr('sequenceEmpty');
  if (rows * cols > 1048576) return err('#VALUE!');
  return new ArrayValue(Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => start + (r * cols + c) * step)));
});
function takeDrop(args, ctx, take) {
  const A = toArr(args[0], ctx);
  const nr = given(args[1]) ? intArg(args[1], ctx) : null; if (isErr(nr)) return nr;
  const nc = given(args[2]) ? intArg(args[2], ctx) : null; if (isErr(nc)) return nc;
  const cut = (len, n) => {
    if (n === null) return [0, len];
    if (take) return n >= 0 ? [0, Math.min(n, len)] : [Math.max(0, len + n), len];
    return n >= 0 ? [Math.min(n, len), len] : [0, Math.max(0, len + n)];
  };
  const [r1, r2] = cut(A.h, nr); const [c1, c2] = cut(A.w, nc);
  if (r2 <= r1 || c2 <= c1) return emptyArr(take ? 'takeEmpty' : 'dropEmpty');
  return new ArrayValue(A.data.slice(r1, r2).map((row) => row.slice(c1, c2)));
}
def('TAKE', 2, 3, (args, ctx) => takeDrop(args, ctx, true));
def('DROP', 2, 3, (args, ctx) => takeDrop(args, ctx, false));
function choose(args, ctx, cols) {
  const A = toArr(args[0], ctx);
  const len = cols ? A.w : A.h; const picks = [];
  for (const a of args.slice(1)) for (const v of flat(a, ctx)) {
    const n = toNumber(v, ctx.region); if (isErr(n)) return n;
    const k = Math.trunc(n);
    if (k === 0 || Math.abs(k) > len) return err('#VALUE!', { kind: 'chooseRange' });
    picks.push(k > 0 ? k - 1 : len + k);
  }
  return new ArrayValue(cols ? A.data.map((row) => picks.map((i) => row[i])) : picks.map((i) => A.data[i]));
}
def('CHOOSECOLS', 2, 254, (args, ctx) => choose(args, ctx, true));
def('CHOOSEROWS', 2, 254, (args, ctx) => choose(args, ctx, false));
def('VSTACK', 1, 254, (args, ctx) => {
  const arrs = args.map((a) => toArr(a, ctx)); const W = Math.max(...arrs.map((a) => a.w));
  return new ArrayValue(arrs.flatMap((a) => a.data.map((row) => [...row, ...Array(W - row.length).fill(err('#N/A'))])));
});
def('HSTACK', 1, 254, (args, ctx) => {
  const arrs = args.map((a) => toArr(a, ctx)); const H = Math.max(...arrs.map((a) => a.h));
  return new ArrayValue(Array.from({ length: H }, (_, r) => arrs.flatMap((a) => (r < a.h ? a.data[r] : Array(a.w).fill(err('#N/A'))))));
});
def('TOCOL', 1, 3, (args, ctx) => new ArrayValue(toArr(args[0], ctx).data.flat().filter((v) => v !== null).map((v) => [v])));
def('TEXTSPLIT', 2, 6, (args, ctx) => {
  const text = txt(args[0], ctx); if (isErr(text)) return text;
  const delims = (a) => (given(a) ? flat(a, ctx).map((v) => toText(v, ctx.region)).filter((d) => d !== '') : []);
  const cd = delims(args[1]); const rd = delims(args[2]);
  const ignore = optBool(args[3], ctx, false); if (isErr(ignore)) return ignore;
  const insensitive = optInt(args[4], ctx, 0) === 1;
  const pad = given(args[5]) ? scalar(args[5], ctx) : err('#N/A');
  const splitBy = (str, ds) => {
    if (!ds.length) return [str];
    const re = new RegExp(ds.map((d) => d.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|'), insensitive ? 'gi' : 'g');
    const parts = str.split(re);
    return ignore ? parts.filter((x) => x !== '') : parts;
  };
  const rows = splitBy(text, rd).map((line) => splitBy(line, cd));
  const W = Math.max(...rows.map((r) => r.length));
  if (!rows.length || !W) return emptyArr('textsplitEmpty');
  return new ArrayValue(rows.map((r) => [...r, ...Array(W - r.length).fill(pad)]));
});
def('ROWS', 1, 1, (args, ctx) => (args[0] instanceof RangeRef ? args[0].rows : toArr(args[0], ctx).h));
def('COLUMNS', 1, 1, (args, ctx) => (args[0] instanceof RangeRef ? args[0].cols : toArr(args[0], ctx).w));
def('ROW', 0, 1, (args, ctx) => (given(args[0]) ? (args[0] instanceof RangeRef ? args[0].r1 + 1 : err('#VALUE!')) : ctx.row + 1));
def('COLUMN', 0, 1, (args, ctx) => (given(args[0]) ? (args[0] instanceof RangeRef ? args[0].c1 + 1 : err('#VALUE!')) : ctx.col + 1));

/* ---------- Level 4: finance ---------- */

function pmtCalc(r, n, pv, fv, type) {
  if (r === 0) return -(pv + fv) / n;
  const f = (1 + r) ** n;
  return -(r * (fv + pv * f)) / ((1 + r * type) * (f - 1));
}
function fvCalc(r, n, pmt, pv, type) {
  if (r === 0) return -(pv + pmt * n);
  const f = (1 + r) ** n;
  return -(pv * f + pmt * (1 + r * type) * (f - 1) / r);
}
function finArgs(args, ctx, n, defaults) {
  const out = [];
  for (let i = 0; i < n; i++) {
    const v = i < defaults.length && !given(args[i]) && defaults[i] !== undefined ? defaults[i] : num(args[i], ctx);
    if (isErr(v)) return v;
    out.push(v);
  }
  return out;
}
def('PMT', 3, 5, (args, ctx) => { const a = finArgs(args, ctx, 5, [undefined, undefined, undefined, 0, 0]); if (isErr(a)) return a; const [r, n, pv, fv, t] = a; if (n === 0) return err('#NUM!'); return pmtCalc(r, n, pv, fv, t ? 1 : 0); });
def('FV', 3, 5, (args, ctx) => { const a = finArgs(args, ctx, 5, [undefined, undefined, undefined, 0, 0]); if (isErr(a)) return a; const [r, n, pmt, pv, t] = a; return fvCalc(r, n, pmt, pv, t ? 1 : 0); });
def('PV', 3, 5, (args, ctx) => {
  const a = finArgs(args, ctx, 5, [undefined, undefined, undefined, 0, 0]); if (isErr(a)) return a;
  const [r, n, pmt, fv, t] = a;
  if (r === 0) return -(fv + pmt * n);
  const f = (1 + r) ** n;
  return -(fv + pmt * (1 + r * (t ? 1 : 0)) * (f - 1) / r) / f;
});
function ipmtCalc(r, per, n, pv, fv, type) {
  const pmt = pmtCalc(r, n, pv, fv, type);
  if (type === 1 && per === 1) return 0;
  let ip = fvCalc(r, per - 1, pmt, pv, type) * r;
  if (type === 1) ip /= 1 + r;
  return ip;
}
def('IPMT', 4, 6, (args, ctx) => {
  const a = finArgs(args, ctx, 6, [undefined, undefined, undefined, undefined, 0, 0]); if (isErr(a)) return a;
  const [r, per, n, pv, fv, t] = a;
  if (per < 1 || per > n) return err('#NUM!');
  return ipmtCalc(r, per, n, pv, fv, t ? 1 : 0);
});
def('PPMT', 4, 6, (args, ctx) => {
  const a = finArgs(args, ctx, 6, [undefined, undefined, undefined, undefined, 0, 0]); if (isErr(a)) return a;
  const [r, per, n, pv, fv, t] = a;
  if (per < 1 || per > n) return err('#NUM!');
  return pmtCalc(r, n, pv, fv, t ? 1 : 0) - ipmtCalc(r, per, n, pv, fv, t ? 1 : 0);
});
def('NPV', 2, 254, (args, ctx) => {
  const r = num(args[0], ctx); if (isErr(r)) return r;
  const vals = aggNumbers(args.slice(1), ctx); if (isErr(vals)) return vals;
  return vals.reduce((s, v, i) => s + v / (1 + r) ** (i + 1), 0);
});
function solveRate(f, df, guess) {
  let x = guess;
  for (let i = 0; i < 100; i++) {
    const y = f(x); const d = df(x);
    if (!Number.isFinite(y) || !Number.isFinite(d) || d === 0) break;
    const nx = x - y / d;
    if (Math.abs(nx - x) < 1e-12) return nx;
    x = nx;
    if (x <= -1) x = -0.999999;
  }
  // Fall back to bisection between -0.99 and 10.
  let lo = -0.99; let hi = 10; let flo = f(lo);
  if (!Number.isFinite(flo) || flo * f(hi) > 0) return null;
  for (let i = 0; i < 300; i++) { const mid = (lo + hi) / 2; const fm = f(mid); if (Math.abs(fm) < 1e-12) return mid; if (flo * fm < 0) hi = mid; else { lo = mid; flo = fm; } }
  return (lo + hi) / 2;
}
def('IRR', 1, 2, (args, ctx) => {
  const vals = aggNumbers([args[0]], ctx); if (isErr(vals)) return vals;
  if (!vals.some((v) => v > 0) || !vals.some((v) => v < 0)) return err('#NUM!');
  const g = optNum(args[1], ctx, 0.1); if (isErr(g)) return g;
  const f = (r) => vals.reduce((s, v, i) => s + v / (1 + r) ** i, 0);
  const df = (r) => vals.reduce((s, v, i) => s - (i * v) / (1 + r) ** (i + 1), 0);
  const x = solveRate(f, df, g);
  return x === null ? err('#NUM!') : x;
});
function datedFlows(args, ctx) {
  const vals = flat(args[0], ctx); const dates = flat(args[1], ctx);
  if (vals.length !== dates.length) return err('#NUM!');
  const v = []; const d = [];
  for (let i = 0; i < vals.length; i++) {
    const a = toNumber(vals[i], ctx.region); const b = toNumber(dates[i], ctx.region);
    if (isErr(a)) return a; if (isErr(b)) return b;
    v.push(a); d.push(Math.trunc(b));
  }
  if (d.some((x) => x < d[0])) return err('#NUM!');
  return { v, d };
}
def('XNPV', 3, 3, (args, ctx) => {
  const r = num(args[0], ctx); if (isErr(r)) return r;
  const fl = datedFlows([args[1], args[2]], ctx); if (isErr(fl)) return fl;
  return fl.v.reduce((s, x, i) => s + x / (1 + r) ** ((fl.d[i] - fl.d[0]) / 365), 0);
});
def('XIRR', 2, 3, (args, ctx) => {
  const fl = datedFlows([args[0], args[1]], ctx); if (isErr(fl)) return fl;
  if (!fl.v.some((v) => v > 0) || !fl.v.some((v) => v < 0)) return err('#NUM!');
  const g = optNum(args[2], ctx, 0.1); if (isErr(g)) return g;
  const t = fl.d.map((x) => (x - fl.d[0]) / 365);
  const f = (r) => fl.v.reduce((s, x, i) => s + x / (1 + r) ** t[i], 0);
  const df = (r) => fl.v.reduce((s, x, i) => s - (t[i] * x) / (1 + r) ** (t[i] + 1), 0);
  const x = solveRate(f, df, g);
  return x === null ? err('#NUM!') : x;
});

/* ---------- Level 4: forecasting, statistics and inventory maths ---------- */

function pairs(ys, xs, ctx) {
  const Y = flat(ys, ctx); const X = xs === null ? Y.map((_, i) => i + 1) : flat(xs, ctx);
  if (X.length !== Y.length) return err('#N/A');
  const px = []; const py = [];
  for (let i = 0; i < Y.length; i++) {
    if (isErr(Y[i])) return Y[i]; if (isErr(X[i])) return X[i];
    if (typeof Y[i] === 'number' && typeof X[i] === 'number') { px.push(X[i]); py.push(Y[i]); }
  }
  return { px, py };
}
function linfit(px, py, withConst = true) {
  const n = px.length;
  if (!withConst) { const sxy = px.reduce((s, x, i) => s + x * py[i], 0); const sxx = px.reduce((s, x) => s + x * x, 0); return sxx ? { b: sxy / sxx, a: 0 } : null; }
  const mx = px.reduce((s, x) => s + x, 0) / n; const my = py.reduce((s, y) => s + y, 0) / n;
  let sxy = 0; let sxx = 0;
  for (let i = 0; i < n; i++) { sxy += (px[i] - mx) * (py[i] - my); sxx += (px[i] - mx) ** 2; }
  if (!sxx) return null;
  const b = sxy / sxx;
  return { b, a: my - b * mx };
}
function forecastLinear(args, ctx) {
  const p2 = pairs(args[1], args[2], ctx); if (isErr(p2)) return p2;
  const fit = linfit(p2.px, p2.py); if (!fit) return err('#DIV/0!');
  const f = (x) => { const v = toNumber(x, ctx.region); return isErr(v) ? v : fit.a + fit.b * v; };
  return isArrayish(args[0]) ? mapArrays([toArr(args[0], ctx)], f) : f(scalar(args[0], ctx));
}
def('FORECAST.LINEAR', 3, 3, forecastLinear);
def('FORECAST', 3, 3, forecastLinear);
def('TREND', 1, 4, (args, ctx) => {
  const xs = given(args[1]) ? args[1] : null;
  const p2 = pairs(args[0], xs, ctx); if (isErr(p2)) return p2;
  const withConst = optBool(args[3], ctx, true); if (isErr(withConst)) return withConst;
  const fit = linfit(p2.px, p2.py, withConst); if (!fit) return err('#DIV/0!');
  const target = given(args[2]) ? toArr(args[2], ctx) : xs ? toArr(xs, ctx) : new ArrayValue(p2.px.map((x) => [x]));
  return mapArrays([target], (x) => { const v = toNumber(x, ctx.region); return isErr(v) ? v : fit.a + fit.b * v; });
});
def('SLOPE', 2, 2, (args, ctx) => { const p2 = pairs(args[0], args[1], ctx); if (isErr(p2)) return p2; const f = linfit(p2.px, p2.py); return f ? f.b : err('#DIV/0!'); });
def('INTERCEPT', 2, 2, (args, ctx) => { const p2 = pairs(args[0], args[1], ctx); if (isErr(p2)) return p2; const f = linfit(p2.px, p2.py); return f ? f.a : err('#DIV/0!'); });
function stdev(args, ctx, sample) {
  const n = aggNumbers(args, ctx); if (isErr(n)) return n;
  if (n.length < (sample ? 2 : 1)) return err('#DIV/0!');
  const m = n.reduce((s, x) => s + x, 0) / n.length;
  return Math.sqrt(n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - (sample ? 1 : 0)));
}
def('STDEV.S', 1, 255, (args, ctx) => stdev(args, ctx, true));
def('STDEV', 1, 255, (args, ctx) => stdev(args, ctx, true));
def('STDEV.P', 1, 255, (args, ctx) => stdev(args, ctx, false));
def('MEDIAN', 1, 255, (args, ctx) => { const n = aggNumbers(args, ctx); if (isErr(n)) return n; if (!n.length) return err('#NUM!'); const s2 = [...n].sort((a, b) => a - b); const m = s2.length >> 1; return s2.length % 2 ? s2[m] : (s2[m - 1] + s2[m]) / 2; });
def('LARGE', 2, 2, (args, ctx) => { const n = aggNumbers([args[0]], ctx); if (isErr(n)) return n; const k = intArg(args[1], ctx); if (isErr(k)) return k; if (k < 1 || k > n.length) return err('#NUM!'); return [...n].sort((a, b) => b - a)[k - 1]; });
def('SMALL', 2, 2, (args, ctx) => { const n = aggNumbers([args[0]], ctx); if (isErr(n)) return n; const k = intArg(args[1], ctx); if (isErr(k)) return k; if (k < 1 || k > n.length) return err('#NUM!'); return [...n].sort((a, b) => a - b)[k - 1]; });
const unary = (name, f) => def(name, 1, 1, (args, ctx) => {
  const g = (x) => { const v = toNumber(x, ctx.region); return isErr(v) ? v : f(v); };
  return isArrayish(args[0]) ? mapArrays([toArr(args[0], ctx)], g) : g(scalar(args[0], ctx));
});
unary('SQRT', (v) => (v < 0 ? err('#NUM!') : Math.sqrt(v)));
unary('ABS', (v) => Math.abs(v));
def('POWER', 2, 2, (args, ctx) => { const a = num(args[0], ctx); if (isErr(a)) return a; const b = num(args[1], ctx); if (isErr(b)) return b; const r = arith('^', a, b); return typeof r === 'number' && !Number.isFinite(r) ? err('#NUM!') : r; });
/** Inverse of the standard normal distribution (Acklam's method, refined with one Halley step). */
function normsinv(p) {
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  const lo = 0.02425; let x;
  if (p < lo) { const q = Math.sqrt(-2 * Math.log(p)); x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
  else if (p <= 1 - lo) { const q = p - 0.5; const r = q * q; x = (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1); }
  else { const q = Math.sqrt(-2 * Math.log(1 - p)); x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1); }
  const e = 0.5 * erfc(-x / Math.SQRT2) - p; const u = e * Math.sqrt(2 * Math.PI) * Math.exp((x * x) / 2);
  return x - u / (1 + (x * u) / 2);
}
function erfc(x) {
  const z = Math.abs(x); const t = 1 / (1 + 0.5 * z);
  const r = t * Math.exp(-z * z - 1.26551223 + t * (1.00002368 + t * (0.37409196 + t * (0.09678418 + t * (-0.18628806 + t * (0.27886807 + t * (-1.13520398 + t * (1.48851587 + t * (-0.82215223 + t * 0.17087277)))))))));
  return x >= 0 ? r : 2 - r;
}
function normCdf(z) {
  // Abramowitz-Stegun 26.2.17 is too coarse; use a series/continued fraction good to ~1e-15.
  const x = z / Math.SQRT2; const t = Math.abs(x);
  let erf;
  if (t < 2.5) { let sum = t; let term = t; for (let n = 1; n < 80; n++) { term *= -(t * t) / n; sum += term / (2 * n + 1); } erf = (2 / Math.sqrt(Math.PI)) * sum; }
  else { let f = 0; for (let n = 60; n >= 1; n--) f = (n / 2) / (t + f); erf = 1 - Math.exp(-t * t) / Math.sqrt(Math.PI) / (t + f); }
  return 0.5 * (1 + (x < 0 ? -erf : erf));
}
def('NORM.S.INV', 1, 1, (args, ctx) => { const p = num(args[0], ctx); if (isErr(p)) return p; if (p <= 0 || p >= 1) return err('#NUM!'); let x = normsinv(p); for (let i = 0; i < 3; i++) { const e = normCdf(x) - p; x -= e * Math.sqrt(2 * Math.PI) * Math.exp((x * x) / 2); } return x; });
def('NORM.INV', 3, 3, (args, ctx) => { const p = num(args[0], ctx); const m = num(args[1], ctx); const sd = num(args[2], ctx); for (const v of [p, m, sd]) if (isErr(v)) return v; if (p <= 0 || p >= 1 || sd <= 0) return err('#NUM!'); let x = normsinv(p); for (let i = 0; i < 3; i++) { const e = normCdf(x) - p; x -= e * Math.sqrt(2 * Math.PI) * Math.exp((x * x) / 2); } return m + sd * x; });
def('NORM.S.DIST', 2, 2, (args, ctx) => { const z = num(args[0], ctx); if (isErr(z)) return z; const cum = toBool(scalar(args[1], ctx), ctx.region); if (isErr(cum)) return cum; return cum ? normCdf(z) : Math.exp(-(z * z) / 2) / Math.sqrt(2 * Math.PI); });

/* ---------- Level 5: LAMBDA helpers ---------- */

const asFn = (v) => (v instanceof Callable ? v : null);
const one = (v, ctx) => { if (v instanceof ArrayValue || (v instanceof RangeRef && v.size > 1)) return err('#CALC!', { kind: 'nestedArray' }); return scalar(v, ctx); };
def('MAP', 2, 254, (args, ctx) => {
  const fn = asFn(args[args.length - 1]); if (!fn) return err('#VALUE!', { kind: 'needLambda' });
  const arrs = args.slice(0, -1).map((a) => toArr(a, ctx));
  if (fn.arity !== arrs.length) return err('#VALUE!', { kind: 'lambdaArgs' });
  return mapArrays(arrs, (...vals) => one(fn.call(vals, ctx), ctx));
});
def('REDUCE', 3, 3, (args, ctx) => {
  const fn = asFn(args[2]); if (!fn) return err('#VALUE!', { kind: 'needLambda' });
  let acc = given(args[0]) ? args[0] : 0;
  for (const v of toArr(args[1], ctx).data.flat()) { acc = fn.call([acc, v], ctx); if (isErr(acc)) return acc; }
  return acc;
});
def('SCAN', 3, 3, (args, ctx) => {
  const fn = asFn(args[2]); if (!fn) return err('#VALUE!', { kind: 'needLambda' });
  let acc = given(args[0]) ? args[0] : 0;
  return mapArrays([toArr(args[1], ctx)], (v) => { acc = one(fn.call([acc, v], ctx), ctx); return acc; });
});
function byLine(args, ctx, rows) {
  const fn = asFn(args[1]); if (!fn) return err('#VALUE!', { kind: 'needLambda' });
  const A = toArr(args[0], ctx);
  const lines = rows ? A.data : transpose(A.data);
  const res = lines.map((line) => one(fn.call([new ArrayValue(rows ? [line] : line.map((v) => [v]))], ctx), ctx));
  return new ArrayValue(rows ? res.map((v) => [v]) : [res]);
}
def('BYROW', 2, 2, (args, ctx) => byLine(args, ctx, true));
def('BYCOL', 2, 2, (args, ctx) => byLine(args, ctx, false));
def('MAKEARRAY', 3, 3, (args, ctx) => {
  const rows = intArg(args[0], ctx); const cols = intArg(args[1], ctx); const fn = asFn(args[2]);
  if (isErr(rows)) return rows; if (isErr(cols)) return cols; if (!fn) return err('#VALUE!');
  return new ArrayValue(Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => one(fn.call([r + 1, c + 1], ctx), ctx))));
});
def('ISOMITTED', 1, 1, (args) => args[0] === MISSING);

/* ---------- Level 5: GROUPBY and PIVOTBY ---------- */

/** Does the first row look like headers? Text on top of numbers. */
function looksLikeHeaders(vals) {
  if (vals.h < 2) return false;
  return vals.data[0].some((v) => typeof v === 'string') && vals.data[1].some((v) => typeof v === 'number');
}
function aggregate(fn, values, ctx) {
  const r = fn.call([new ArrayValue(values.map((v) => [v]))], ctx);
  return r instanceof ArrayValue ? (r.h === 1 && r.w === 1 ? r.data[0][0] : err('#CALC!')) : scalar(r, ctx);
}
function groupSetup(rowArg, valArg, fnArg, hdrArg, filterArg, ctx) {
  const R = toArr(rowArg, ctx); const V = toArr(valArg, ctx);
  const fn = asFn(fnArg); if (!fn) return err('#VALUE!', { kind: 'needLambda' });
  if (R.h !== V.h) return err('#VALUE!', { kind: 'groupSize' });
  let hdr = given(hdrArg) ? intArg(hdrArg, ctx) : looksLikeHeaders(V) ? 3 : 0; if (isErr(hdr)) return hdr;
  const hasHeaders = hdr === 1 || hdr === 3; const showHeaders = hdr === 2 || hdr === 3;
  let rows = R.data.map((r, i) => ({ keys: r, vals: V.data[i], i }));
  const heads = hasHeaders ? { keys: R.data[0], vals: V.data[0] } : { keys: R.data[0].map((_, k) => `Row Field ${k + 1}`), vals: V.data[0].map((_, k) => `Value ${k + 1}`) };
  if (hasHeaders) rows = rows.slice(1);
  if (given(filterArg)) {
    const F = toArr(filterArg, ctx).data.flat();
    const off = hasHeaders ? 1 : 0;
    rows = rows.filter((x) => { const b = toBool(F[x.i] ?? false, ctx.region); return b === true; });
    void off;
  }
  return { rows, fn, heads, showHeaders };
}
function groupOf(rows, pick) {
  const map = new Map();
  for (const r of rows) { const keyVals = pick(r); const k = keyVals.map(keyOf).join('|'); if (!map.has(k)) map.set(k, { keyVals, rows: [] }); map.get(k).rows.push(r); }
  return [...map.values()];
}
def('GROUPBY', 3, 8, (args, ctx) => {
  const g = groupSetup(args[0], args[1], args[2], args[3], args[6], ctx); if (isErr(g)) return g;
  const depth = optInt(args[4], ctx, 1); if (isErr(depth)) return depth;
  const sortBy = optInt(args[5], ctx, 1); if (isErr(sortBy)) return sortBy;
  const nk = g.heads.keys.length; const nv = g.heads.vals.length;
  let out = groupOf(g.rows, (r) => r.keys).map((grp) => [...grp.keyVals, ...Array.from({ length: nv }, (_, j) => aggregate(g.fn, grp.rows.map((r) => r.vals[j]), ctx))]);
  if (sortBy) { const col = Math.abs(sortBy) - 1; if (col >= nk + nv) return err('#VALUE!'); out = sortRows(out, [{ get: (x) => x.row[col], desc: sortBy < 0 }]); }
  const total = [...['Total', ...Array(nk - 1).fill('')], ...Array.from({ length: nv }, (_, j) => aggregate(g.fn, g.rows.map((r) => r.vals[j]), ctx))];
  if (depth > 0) out.push(total); else if (depth < 0) out.unshift(total);
  if (g.showHeaders) out.unshift([...g.heads.keys, ...g.heads.vals]);
  return out.length ? new ArrayValue(out) : emptyArr('groupEmpty');
});
def('PIVOTBY', 4, 11, (args, ctx) => {
  const g = groupSetup(args[0], args[2], args[3], args[4], args[9], ctx); if (isErr(g)) return g;
  const C = toArr(args[1], ctx); if (C.h !== toArr(args[0], ctx).h) return err('#VALUE!', { kind: 'groupSize' });
  const hasHeaders = g.rows.length && g.rows[0].i > 0;
  const colKey = (r) => C.data[r.i];
  const rowTot = optInt(args[5], ctx, 1); const rowSort = optInt(args[6], ctx, 1); const colTot = optInt(args[7], ctx, 1); const colSort = optInt(args[8], ctx, 1);
  for (const v of [rowTot, rowSort, colTot, colSort]) if (isErr(v)) return v;
  let rowGroups = groupOf(g.rows, (r) => r.keys).map((x) => x.keyVals);
  let colGroups = groupOf(g.rows, colKey).map((x) => x.keyVals);
  rowGroups = sortRows(rowGroups.map((k) => k), [{ get: (x) => x.row[0], desc: rowSort < 0 }]);
  colGroups = sortRows(colGroups.map((k) => k), [{ get: (x) => x.row[0], desc: colSort < 0 }]);
  const same = (a, b) => a.map(keyOf).join('|') === b.map(keyOf).join('|');
  const cell = (rk, ck) => {
    const vals = g.rows.filter((r) => (!rk || same(r.keys, rk)) && (!ck || same(colKey(r), ck))).map((r) => r.vals[0]);
    return vals.length ? aggregate(g.fn, vals, ctx) : '';
  };
  const out = [];
  out.push(['', ...colGroups.map((k) => k[0]), ...(colTot ? ['Total'] : [])]);
  for (const rk of rowGroups) out.push([rk[0], ...colGroups.map((ck) => cell(rk, ck)), ...(colTot ? [cell(rk, null)] : [])]);
  if (rowTot) out.push(['Total', ...colGroups.map((ck) => cell(null, ck)), ...(colTot ? [cell(null, null)] : [])]);
  void hasHeaders;
  return new ArrayValue(out);
});

/* ---------- Level 5: regular expressions ---------- */

function regex(pattern, flags, ctx) {
  try { return new RegExp(pattern, flags); } catch { return err('#VALUE!', { kind: 'badPattern' }); }
}
const elementwise = (arg, ctx, f) => (isArrayish(arg) ? mapArrays([toArr(arg, ctx)], (v) => f(isErr(v) ? v : toText(v, ctx.region))) : (() => { const t = txt(arg, ctx); return isErr(t) ? t : f(t); })());
def('REGEXTEST', 2, 3, (args, ctx) => {
  const pat = txt(args[1], ctx); if (isErr(pat)) return pat;
  const ci = optInt(args[2], ctx, 0) === 1;
  const re = regex(pat, ci ? 'i' : '', ctx); if (isErr(re)) return re;
  return elementwise(args[0], ctx, (t) => (isErr(t) ? t : re.test(t)));
});
def('REGEXEXTRACT', 2, 4, (args, ctx) => {
  const pat = txt(args[1], ctx); if (isErr(pat)) return pat;
  const mode = optInt(args[2], ctx, 0); const ci = optInt(args[3], ctx, 0) === 1;
  if (isErr(mode)) return mode;
  if (mode === 1) {
    const t = txt(args[0], ctx); if (isErr(t)) return t;
    const re = regex(pat, ci ? 'gi' : 'g', ctx); if (isErr(re)) return re;
    const all = [...t.matchAll(re)].map((m) => [m[0]]);
    return all.length ? new ArrayValue(all) : err('#N/A');
  }
  const re = regex(pat, ci ? 'i' : '', ctx); if (isErr(re)) return re;
  if (mode === 2) {
    const t = txt(args[0], ctx); if (isErr(t)) return t;
    const m = re.exec(t); if (!m) return err('#N/A');
    return new ArrayValue([m.length > 1 ? m.slice(1).map((x) => x ?? '') : [m[0]]]);
  }
  return elementwise(args[0], ctx, (t) => { if (isErr(t)) return t; const m = re.exec(t); return m ? m[0] : err('#N/A', { kind: 'noMatch' }); });
});
def('REGEXREPLACE', 3, 5, (args, ctx) => {
  const pat = txt(args[1], ctx); if (isErr(pat)) return pat;
  const rep = txt(args[2], ctx); if (isErr(rep)) return rep;
  const occ = optInt(args[3], ctx, 0); if (isErr(occ)) return occ;
  const ci = optInt(args[4], ctx, 0) === 1;
  const re = regex(pat, ci ? 'gi' : 'g', ctx); if (isErr(re)) return re;
  return elementwise(args[0], ctx, (t) => {
    if (isErr(t)) return t;
    if (occ === 0) return t.replace(re, rep);
    const ms = [...t.matchAll(re)]; const k = occ > 0 ? occ - 1 : ms.length + occ;
    const m = ms[k]; if (!m) return t;
    const one2 = new RegExp(pat, ci ? 'i' : '');
    return t.slice(0, m.index) + m[0].replace(one2, rep) + t.slice(m.index + m[0].length);
  });
});

/* ---------- Level 5: OFFSET, INDIRECT and information functions ---------- */

def('OFFSET', 3, 5, (args, ctx) => {
  const ref = args[0]; if (!(ref instanceof RangeRef)) return err('#VALUE!');
  const dr = intArg(args[1], ctx); const dc = intArg(args[2], ctx); if (isErr(dr)) return dr; if (isErr(dc)) return dc;
  const h = optInt(args[3], ctx, ref.rows); const w = optInt(args[4], ctx, ref.cols); if (isErr(h)) return h; if (isErr(w)) return w;
  const r1 = ref.r1 + dr; const c1 = ref.c1 + dc;
  if (r1 < 0 || c1 < 0 || h < 1 || w < 1 || r1 + h > MAX_ROWS || c1 + w > MAX_COLS) return err('#REF!');
  return new RangeRef(ref.sheet, r1, c1, r1 + h - 1, c1 + w - 1);
});
def('INDIRECT', 1, 2, (args, ctx) => {
  const t = txt(args[0], ctx); if (isErr(t)) return t;
  const m = /^(?:'?([^'!]+)'?!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)$/i.exec(t.trim());
  if (!m) { const nm = ctx.wb.names.get(t.trim().toUpperCase()); return nm && !nm.formula ? nameValue(nm, ctx) : err('#REF!'); }
  const sh = m[1] ? ctx.wb.sheet(m[1]) : ctx.sheet; if (!sh) return err('#REF!');
  const g = parseRange(m[2].replace(/\$/g, '').toUpperCase()); if (!g) return err('#REF!');
  return new RangeRef(sh, g.r1, g.c1, g.r2, g.c2);
});
const info = (name, f) => def(name, 1, 1, (args, ctx) => (isArrayish(args[0]) ? mapArrays([toArr(args[0], ctx)], f) : f(args[0] instanceof RangeRef ? ctx.wb.cellValue(args[0].sheet, args[0].r1, args[0].c1) : args[0] === MISSING ? null : args[0])));
info('ISNUMBER', (v) => typeof v === 'number');
info('ISTEXT', (v) => typeof v === 'string');
info('ISBLANK', (v) => v === null);
info('ISERROR', (v) => isErr(v));
info('ISNA', (v) => isErr(v) && v.code === '#N/A');
info('ISLOGICAL', (v) => typeof v === 'boolean');
def('ISFORMULA', 1, 1, (args) => (args[0] instanceof RangeRef ? args[0].sheet.get(args[0].r1, args[0].c1)?.kind === 'formula' : err('#VALUE!')));
def('NOW', 0, 0, () => { const t = new Date(); return dateToSerial(t.getFullYear(), t.getMonth() + 1, t.getDate()) + (t.getHours() * 3600 + t.getMinutes() * 60 + t.getSeconds()) / 86400; });
def('VALUE', 1, 1, (args, ctx) => { const v = scalar(args[0], ctx); if (typeof v === 'number') return v; const n = toNumber(v, ctx.region); return n; });

/* ---------- Functions as values: LAMBDA, LET and function names ---------- */

export class Callable {}
/** A LAMBDA: parameters, a body and the names it could see where it was written. */
export class LambdaValue extends Callable {
  constructor(params, body, scope) { super(); this.params = params; this.body = body; this.scope = scope; }
  get arity() { return this.params.length; }
  call(args, ctx) {
    if (args.length > this.params.length) return err('#VALUE!', { kind: 'lambdaArgs' });
    const vars = new Map();
    this.params.forEach((p, i) => { const a = args[i]; vars.set(p, a === undefined ? MISSING : a); });
    if (args.length < this.params.length) return err('#VALUE!', { kind: 'lambdaArgs' });
    return evaluate(this.body, { ...ctx, scope: { vars, parent: this.scope }, cache: null });
  }
}
/** A built-in function used as a value, as in GROUPBY(..., SUM). */
export class FnValue extends Callable {
  constructor(f) { super(); this.f = f; }
  get arity() { return 1; }
  call(args, ctx) { return this.f.impl(args, ctx); }
}
const SPECIAL = new Set(['LAMBDA', 'LET']);
def('LAMBDA', 1, 254, () => err('#CALC!'));
def('LET', 3, 253, () => err('#CALC!'));
/** Functions this course mentions but the practice grid leaves to real Excel. */
const EXCEL_ONLY = { 'FORECAST.ETS': true, 'FORECAST.ETS.CONFINT': true, 'FORECAST.ETS.SEASONALITY': true, 'TABLE': true };

function makeLambda(n, ctx) {
  if (!n.args.length) return err('#VALUE!');
  const params = [];
  for (const a of n.args.slice(0, -1)) {
    if (a.type !== 'name') return err('#VALUE!', { kind: 'lambdaParams' });
    params.push(a.name.toUpperCase());
  }
  return new LambdaValue(params, n.args[n.args.length - 1], ctx.scope || null);
}
function evalLet(n, ctx) {
  if (n.args.length < 3 || n.args.length % 2 === 0) return err('#VALUE!');
  const vars = new Map(); const inner = { ...ctx, scope: { vars, parent: ctx.scope || null }, cache: null };
  for (let i = 0; i < n.args.length - 1; i += 2) {
    const nm = n.args[i];
    if (nm.type !== 'name') return err('#VALUE!', { kind: 'letName' });
    vars.set(nm.name.toUpperCase(), evaluate(n.args[i + 1], inner));
  }
  return evaluate(n.args[n.args.length - 1], inner);
}
/** A defined name: a range, or a formula (constants and LAMBDA functions). */
function nameValue(nm, ctx) {
  if (nm.formula) {
    if (!nm.ast) { try { nm.ast = parseFormula(nm.formula, { checkArity: false }).ast; } catch { return err('#NAME?'); } }
    if (nm.evaluating) return err('#NUM!');
    nm.evaluating = true;
    try { return evaluate(nm.ast, { ...ctx, scope: null, cache: null }); } finally { nm.evaluating = false; }
  }
  const sh = ctx.wb.sheet(nm.sheet);
  if (!sh) return err('#REF!');
  return new RangeRef(sh, nm.r1, nm.c1, nm.r2, nm.c2);
}
/** A1#: the whole range a dynamic array spilled into. */
function spillRef(n, ctx) {
  const sh = n.sheet ? ctx.wb.sheet(n.sheet) : ctx.sheet;
  if (!sh) return err('#REF!');
  const r = n.a.row; const c = n.a.col;
  ctx.wb.cellValue(sh, r, c);
  const sp = sh.spills.get(sh.key(r, c));
  if (!sp) return err('#REF!', { kind: 'noSpill' });
  return new RangeRef(sh, sp.r1, sp.c1, sp.r2, sp.c2);
}

/** Functions that take single values; given a range or array they return an array of results. */
const LIFT = new Set(('TRIM CLEAN UPPER LOWER PROPER LEFT RIGHT MID LEN FIND SEARCH SUBSTITUTE TEXT VALUE ROUND ROUNDUP ROUNDDOWN INT MOD ' +
  'YEAR MONTH DAY DATE EDATE EOMONTH WEEKDAY DATEDIF NETWORKDAYS ABS SQRT POWER IFERROR IFNA NOT ISNUMBER ISTEXT ISBLANK ISERROR ISNA ' +
  'XLOOKUP VLOOKUP MATCH XMATCH PMT IPMT PPMT FV PV').split(' '));
/** Arguments that take a whole range by design, so they are never split up. */
const WHOLE = { VLOOKUP: [1], XLOOKUP: [1, 2], MATCH: [1], XMATCH: [1], NETWORKDAYS: [2] };
function lift(f, args, ctx) {
  const keep = WHOLE[f.name] || [];
  const spread = args.map((a, i) => (!keep.includes(i) && isArrayish(a) ? toArr(a, ctx) : null));
  if (!spread.some(Boolean)) return f.impl(args, ctx);
  const arrs = spread.filter(Boolean);
  return mapArrays(arrs, (...vals) => {
    let k = 0;
    const one2 = args.map((a, i) => (spread[i] ? vals[k++] : a));
    const r = f.impl(one2, ctx);
    return r instanceof RangeRef ? ctx.wb.cellValue(r.sheet, r.r1, r.c1) : r instanceof ArrayValue ? r.data[0][0] : r;
  });
}

/* ---------- Evaluator ---------- */

function scalar(v, ctx) {
  if (v instanceof Callable) return err('#CALC!', { kind: 'lambdaInCell' });
  if (v instanceof RangeRef) {
    if (v.size === 1) return ctx.wb.cellValue(v.sheet, v.r1, v.c1);
    return err('#VALUE!', { kind: 'multiCell' });
  }
  if (v instanceof ArrayValue) {
    if (v.h === 1 && v.w === 1) return v.data[0][0];
    return err('#VALUE!', { kind: 'multiCell' });
  }
  if (v === MISSING) return null;
  return v;
}

function rangeFromNode(n, ctx) {
  const sh = n.sheet ? ctx.wb.sheet(n.sheet) : ctx.sheet;
  if (!sh) return err('#REF!', { kind: 'noSheet', sheet: n.sheet });
  if (n.type === 'ref') return new RangeRef(sh, n.a.row, n.a.col, n.a.row, n.a.col);
  if (n.kind === 'col') return new RangeRef(sh, 0, n.a.col, MAX_ROWS - 1, n.b.col);
  if (n.kind === 'row') return new RangeRef(sh, n.a.row, 0, n.b.row, MAX_COLS - 1);
  return new RangeRef(sh, n.a.row, n.a.col, n.b.row, n.b.col);
}

function arith(op, a, b) {
  switch (op) {
    case '+': return a + b;
    case '-': return a - b;
    case '*': return a * b;
    case '/': return b === 0 ? err('#DIV/0!', { kind: 'divZero' }) : a / b;
    case '^':
      if (a === 0 && b === 0) return err('#NUM!');
      if (a === 0 && b < 0) return err('#DIV/0!');
      if (a < 0 && !Number.isInteger(b)) return err('#NUM!');
      return a ** b;
    default: return err('#VALUE!');
  }
}

function binScalar(op, L, R, ctx) {
  if ('+-*/^'.includes(op)) {
    const a = toNumber(L, ctx.region); if (isErr(a)) return a;
    const b = toNumber(R, ctx.region); if (isErr(b)) return b;
    const r = arith(op, a, b);
    if (typeof r === 'number' && !Number.isFinite(r)) return err('#NUM!');
    return r;
  }
  if (isErr(L)) return L;
  if (isErr(R)) return R;
  if (op === '&') return toText(L, ctx.region) + toText(R, ctx.region);
  const c = compareValues(L, R);
  switch (op) {
    case '=': return c === 0;
    case '<>': return c !== 0;
    case '<': return c < 0;
    case '>': return c > 0;
    case '<=': return c <= 0;
    default: return c >= 0;
  }
}

export function evaluate(n, ctx) {
  if (ctx.cache && ctx.cache.has(n)) return ctx.cache.get(n);
  switch (n.type) {
    case 'num': case 'str': case 'bool': return n.value;
    case 'array': return new ArrayValue(n.value.map((r) => [...r]));
    case 'err': return err(n.value);
    case 'missing': return MISSING;
    case 'ref':
      if (n.spill) return spillRef(n, ctx);
      return rangeFromNode(n, ctx);
    case 'range': return rangeFromNode(n, ctx);
    case 'name': {
      const up = n.name.toUpperCase();
      for (let sc = ctx.scope; sc; sc = sc.parent) if (sc.vars.has(up)) return sc.vars.get(up);
      const nm = ctx.wb.names.get(up);
      if (!nm) {
        const tb = ctx.wb.tableByName(n.name);
        if (tb) { const sh = ctx.wb.sheet(tb.sheet); return new RangeRef(sh, tb.r1 + 1, tb.c1, tb.r2, tb.c2); }
        // A function name on its own is a function value: GROUPBY(A2:A9,B2:B9,SUM)
        if (FUNCTIONS[up] && !SPECIAL.has(up)) return new FnValue(FUNCTIONS[up]);
        return err('#NAME?', { kind: 'unknownName', name: n.name });
      }
      return nameValue(nm, ctx);
    }
    case 'struct': {
      const tb = n.table ? ctx.wb.tableByName(n.table) : ctx.wb.tableAt(ctx.sheet, ctx.row, ctx.col);
      if (!tb) return err('#REF!', { kind: 'noTable', name: n.table || '' });
      const sh = ctx.wb.sheet(tb.sheet);
      let c1 = tb.c1; let c2 = tb.c2;
      if (n.col) { const ci = ctx.wb.tableColumn(tb, n.col); if (ci < 0) return err('#REF!', { kind: 'noColumn', name: n.col }); c1 = c2 = ci; }
      if (n.thisRow) { if (ctx.sheet !== sh || ctx.row <= tb.r1 || ctx.row > tb.r2) return err('#VALUE!'); return new RangeRef(sh, ctx.row, c1, ctx.row, c2); }
      if (n.special === '#headers') return new RangeRef(sh, tb.r1, c1, tb.r1, c2);
      if (n.special === '#all') return new RangeRef(sh, tb.r1, c1, tb.r2, c2);
      return new RangeRef(sh, tb.r1 + 1, c1, tb.r2, c2);
    }
    case 'paren': return evaluate(n.expr, ctx);
    case 'neg': case 'postfix': {
      const raw = evaluate(n.arg, ctx);
      const f = (x) => { const v = toNumber(x, ctx.region); return isErr(v) ? v : n.type === 'neg' ? -v : v / 100; };
      if (isArrayish(raw)) return mapArrays([toArr(raw, ctx)], f);
      return f(scalar(raw, ctx));
    }
    case 'pos': return evaluate(n.arg, ctx);
    case 'bin': {
      const Lr = evaluate(n.left, ctx); const Rr = evaluate(n.right, ctx);
      if (isArrayish(Lr) || isArrayish(Rr)) return mapArrays([toArr(Lr, ctx), toArr(Rr, ctx)], (a, b) => binScalar(n.op, a, b, ctx));
      return binScalar(n.op, scalar(Lr, ctx), scalar(Rr, ctx), ctx);
    }
    case 'call': {
      if (n.name === 'LAMBDA') return makeLambda(n, ctx);
      if (n.name === 'LET') return evalLet(n, ctx);
      const f = FUNCTIONS[n.name];
      if (!f) {
        // A LET variable or a defined name holding a LAMBDA: MARGIN(B2,C2)
        const up = n.name.toUpperCase();
        let fnv = null;
        for (let sc = ctx.scope; sc && !fnv; sc = sc.parent) if (sc.vars.has(up)) fnv = sc.vars.get(up);
        if (!fnv && ctx.wb.names.has(up)) fnv = nameValue(ctx.wb.names.get(up), ctx);
        if (fnv instanceof Callable) return fnv.call(n.args.map((a) => evaluate(a, ctx)), ctx);
        if (EXCEL_ONLY[n.name]) return err('#NAME?', { kind: 'excelOnly', name: n.name });
        const level = functionLevel(n.name);
        return err('#NAME?', level ? { kind: 'laterLevel', name: n.name, level } : { kind: 'notCovered', name: n.name });
      }
      const args = n.args.map((a) => evaluate(a, ctx));
      // Functions that expect single values work through a range or array one value at a time ("lifting").
      if (LIFT.has(n.name) && args.some(isArrayish)) return lift(f, args, ctx);
      return f.impl(args, ctx);
    }
    case 'invoke': {
      const fnv = evaluate(n.callee, ctx);
      if (isErr(fnv)) return fnv;
      if (!(fnv instanceof Callable)) return err('#VALUE!');
      return fnv.call(n.args.map((a) => evaluate(a, ctx)), ctx);
    }
    default: return err('#VALUE!');
  }
}

/* ---------- Literal input ---------- */

/** What a typed entry becomes: number, date, logical, error or text. */
export function parseLiteral(text, region = DEFAULT_REGION) {
  if (text[0] === "'") return { value: text.slice(1), fmt: null, forcedText: true };
  const t = text.trim();
  if (/^(true|false)$/i.test(t)) return { value: /^true$/i.test(t), fmt: null };
  const n = parseNumberText(t, region);
  if (n) return n;
  const d = parseDateText(t, region);
  if (d !== null) return { value: d, fmt: { type: 'date' } };
  const e = ERROR_CODES.find((code) => code === t.toUpperCase());
  if (e) return { value: err(e), fmt: null };
  return { value: text, fmt: null };
}

/* ---------- Display formats ---------- */

export const DEFAULT_REGION = {
  id: 'US', intl: 'en-US', decimal: '.', group: ',', grouping: 'western',
  currency: '$', currencyAfter: false, dateOrder: 'MDY', dateSep: '/',
};

const nfCache = new Map();
function nf(intl, decimals, grouping = true) {
  const k = `${intl}|${decimals}|${grouping}`;
  if (!nfCache.has(k)) nfCache.set(k, new Intl.NumberFormat(intl, { minimumFractionDigits: decimals, maximumFractionDigits: decimals, useGrouping: grouping }));
  return nfCache.get(k);
}
export function formatDate(serial, region = DEFAULT_REGION) {
  const { y, m, d } = serialToDate(serial);
  const mm = String(m).padStart(2, '0'); const dd = String(d).padStart(2, '0');
  const sep = region.dateSep;
  return region.dateOrder === 'MDY' ? `${mm}${sep}${dd}${sep}${y}` : `${dd}${sep}${mm}${sep}${y}`;
}

/** How a value looks in a cell with a given format and region. */
export function formatValue(v, fmt, region = DEFAULT_REGION) {
  if (v === null || v === undefined || v === MISSING) return '';
  if (isErr(v)) return v.code;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'string') return v;
  const type = fmt?.type || 'general';
  const dec = fmt?.decimals;
  switch (type) {
    case 'number': return nf(region.intl, dec ?? 2).format(v);
    case 'currency': {
      const body = nf(region.intl, dec ?? 2).format(Math.abs(v));
      const s = region.currencyAfter ? `${body} ${region.currency}` : `${region.currency}${body}`;
      return v < 0 ? `-${s}` : s;
    }
    case 'percent': return `${nf(region.intl, dec ?? 0, false).format(v * 100)}%`;
    case 'date': return v < 0 || v >= 2958466 ? '########' : formatDate(v, region);
    default: return generalDisplay(v, region.decimal);
  }
}

/* ---------- Workbook ---------- */

const KEYW = MAX_COLS;
export class Sheet {
  constructor(wb, name, rows = 20, cols = 8) {
    this.wb = wb; this.name = name; this.rows = rows; this.cols = cols;
    this.cells = new Map();
    this.colWidths = {}; // c -> px
    this.frozen = false;
    this.hidden = new Set(); // rows hidden by a filter
    this.filter = null; // { r1, c1, r2, c2, criteria: { [col]: [values shown] } }
    this._extent = null;
    this.spills = new Map(); // anchor key -> { r1, c1, r2, c2, data, pass }
    this.spillOwner = new Map(); // cell key -> anchor key
  }
  key(r, c) { return r * KEYW + c; }
  get(r, c) { return this.cells.get(this.key(r, c)) || null; }
  cell(r, c) {
    let cl = this.get(r, c);
    if (!cl) { cl = { r, c, input: '', kind: 'empty', v: null, f: null, ast: null, value: null, fmt: null, ro: false, ans: false, calc: -1 }; this.cells.set(this.key(r, c), cl); this._extent = null; }
    return cl;
  }
  extent() {
    if (!this._extent) {
      let rows = this.rows; let cols = this.cols;
      for (const cl of this.cells.values()) { if (cl.kind !== 'empty') { rows = Math.max(rows, cl.r + 1); cols = Math.max(cols, cl.c + 1); } }
      for (const sp of this.spills.values()) { rows = Math.max(rows, sp.r2 + 1); cols = Math.max(cols, sp.c2 + 1); }
      this._extent = { rows, cols };
    }
    return this._extent;
  }
  /** Store a known value directly (datasets), without reading it as typed text. */
  setValue(r, c, v, fmt = null) {
    const cl = this.cell(r, c);
    this._extent = null;
    const input = typeof v === 'number' ? numberToText(v, this.wb.region.decimal) : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v ?? '');
    Object.assign(cl, { input, kind: v === null || v === '' ? 'empty' : 'value', v, f: null, ast: null, value: v });
    if (fmt) cl.fmt = { ...fmt };
    return cl;
  }
  /** Store what the student typed. Throws FormulaError for a broken formula. */
  setInput(r, c, text) {
    const cl = this.cell(r, c);
    text = text ?? '';
    this._extent = null;
    if (text === '') { Object.assign(cl, { input: '', kind: 'empty', v: null, f: null, ast: null, value: null }); return cl; }
    if (text[0] === '=' && text.length > 1) {
      const p = parseFormula(text);
      Object.assign(cl, { input: p.text, kind: 'formula', f: p.text, ast: p.ast, v: null });
      return cl;
    }
    if (text === '=') throw new FormulaError('empty', 1);
    const lit = parseLiteral(text, this.wb.region);
    Object.assign(cl, { input: text, kind: 'value', v: lit.value, f: null, ast: null, value: lit.value });
    if (lit.fmt && (!cl.fmt || cl.fmt.type === 'general')) cl.fmt = lit.fmt;
    return cl;
  }
}

export class Workbook {
  constructor({ region = DEFAULT_REGION, dynamic = false } = {}) {
    this.sheets = []; this.names = new Map(); this.region = region;
    this.calcId = 0; this.circular = new Set(); this.charts = []; this.tables = [];
    this.dynamic = dynamic; // dynamic arrays: array results spill into neighbouring cells (Level 4 and up)
  }
  addSheet(name, rows, cols) { const s = new Sheet(this, name, rows, cols); this.sheets.push(s); return s; }
  sheet(n) {
    if (n instanceof Sheet) return n;
    if (typeof n === 'number') return this.sheets[n] || null;
    if (n === undefined || n === null) return this.sheets[0];
    const u = String(n).toUpperCase();
    return this.sheets.find((s) => s.name.toUpperCase() === u) || null;
  }
  tableByName(name) { const u = String(name).toUpperCase(); return this.tables.find((t) => t.name.toUpperCase() === u) || null; }
  tableAt(sheet, r, c) { const nm = (sheet?.name || '').toUpperCase(); return this.tables.find((t) => t.sheet.toUpperCase() === nm && r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2) || null; }
  tableColumn(tb, col) {
    const s = this.sheet(tb.sheet); const want = String(col).trim().toLowerCase();
    for (let c = tb.c1; c <= tb.c2; c++) { const v = s.get(tb.r1, c)?.v; if (v !== null && v !== undefined && String(v).trim().toLowerCase() === want) return c; }
    return -1;
  }
  addTable(sheet, g, name) {
    const nm = name || `Table${this.tables.length + 1}`;
    const tb = { name: nm, sheet: this.sheet(sheet).name, r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2 };
    this.tables.push(tb);
    return tb;
  }
  defineName(name, sheet, range) {
    if (typeof range === 'string' && range.trim()[0] === '=') {
      const g = parseRange(range.trim().slice(1).replace(/\$/g, ''));
      if (!g) { parseFormula(range.trim(), { checkArity: true }); this.names.set(name.toUpperCase(), { name, formula: range.trim() }); return; }
      range = g;
    }
    const g = typeof range === 'string' ? parseRange(range) : range;
    this.names.set(name.toUpperCase(), { name, sheet: typeof sheet === 'string' ? sheet : sheet.name, ...g });
  }
  /** Set a cell from A1 text: wb.set('Sheet1', 'B2', '=A1*2'). */
  set(sheet, a1, text) { const p = parseAddr(a1); this.sheet(sheet).setInput(p.r, p.c, String(text)); return this; }
  get(sheet, a1) { const p = parseAddr(a1); return this.sheet(sheet).get(p.r, p.c); }
  value(sheet, a1) { const p = parseAddr(a1); return this.cellValue(this.sheet(sheet), p.r, p.c); }

  cellValue(sheet, r, c) {
    const cl = sheet.get(r, c);
    if (!cl || cl.kind === 'empty') {
      if (!this.dynamic) return null;
      const k = sheet.key(r, c); const ak = sheet.spillOwner.get(k);
      if (ak === undefined) return null;
      const anchor = sheet.cells.get(ak);
      if (!anchor) return null;
      this.cellValue(sheet, anchor.r, anchor.c);
      const sp = sheet.spills.get(ak);
      if (!sp || r < sp.r1 || r > sp.r2 || c < sp.c1 || c > sp.c2) return null;
      return sp.data[r - sp.r1][c - sp.c1];
    }
    if (cl.kind !== 'formula') return cl.v;
    if (cl.calc === this.calcId) return cl.value;
    if (cl.visiting) {
      this.circular.add(`${sheet.name}!${addr(r, c)}`);
      return 0;
    }
    cl.visiting = true;
    const ctx = { wb: this, sheet, row: r, col: c, region: this.region };
    let v;
    try {
      const raw = evaluate(cl.ast, ctx);
      v = this.dynamic && !(raw instanceof Callable) ? this.spill(sheet, cl, raw, ctx) : scalar(raw, ctx);
    } catch (e) { v = err('#VALUE!'); }
    cl.visiting = false;
    if (v === null) v = 0;
    if (this.circular.has(`${sheet.name}!${addr(r, c)}`)) v = 0;
    cl.value = v; cl.calc = this.calcId;
    return v;
  }
  /** Place an array result: it fills the cells below and to the right, or shows #SPILL! if something is in the way. */
  spill(sheet, cl, raw, ctx) {
    const key = sheet.key(cl.r, cl.c);
    const clear = () => { const old = sheet.spills.get(key); if (!old) return; for (let r = old.r1; r <= old.r2; r++) for (let c = old.c1; c <= old.c2; c++) { const k = sheet.key(r, c); if (sheet.spillOwner.get(k) === key) sheet.spillOwner.delete(k); } sheet.spills.delete(key); sheet._extent = null; };
    if (!(raw instanceof ArrayValue) && !(raw instanceof RangeRef && raw.size > 1)) { clear(); return scalar(raw, ctx); }
    const arr = toArr(raw, ctx);
    if (arr.h === 1 && arr.w === 1) { clear(); const v = arr.data[0][0]; return v === null ? 0 : v; }
    const r2 = cl.r + arr.h - 1; const c2 = cl.c + arr.w - 1;
    if (r2 >= MAX_ROWS || c2 >= MAX_COLS) { clear(); return err('#SPILL!', { kind: 'edge' }); }
    for (let r = cl.r; r <= r2; r++) for (let c = cl.c; c <= c2; c++) {
      if (r === cl.r && c === cl.c) continue;
      const k = sheet.key(r, c); const other = sheet.get(r, c);
      const owner = sheet.spillOwner.get(k);
      if ((other && other.kind !== 'empty') || (owner !== undefined && owner !== key && sheet.spills.has(owner))) {
        clear(); return err('#SPILL!', { kind: 'blocked', cell: addr(r, c) });
      }
    }
    clear();
    const data = arr.data.map((row) => row.map((v) => (v === null || v === MISSING ? 0 : v instanceof Callable ? err('#CALC!') : v)));
    sheet.spills.set(key, { r1: cl.r, c1: cl.c, r2, c2, data, pass: this.calcId });
    for (let r = cl.r; r <= r2; r++) for (let c = cl.c; c <= c2; c++) sheet.spillOwner.set(sheet.key(r, c), key);
    sheet._extent = null;
    return data[0][0];
  }
  recalc() {
    // A cell may read a spill before its formula has run, so repeat until the spill ranges settle.
    for (let pass = 0; pass < (this.dynamic ? 4 : 1); pass++) {
      this.calcId++;
      this.circular = new Set();
      const before = this.dynamic ? this.spillSignature() : '';
      for (const s of this.sheets) for (const cl of [...s.cells.values()]) if (cl.kind === 'formula') this.cellValue(s, cl.r, cl.c);
      if (!this.dynamic) break;
      for (const s of this.sheets) {
        for (const [k, sp] of [...s.spills]) {
          const a = s.cells.get(k);
          if (!a || a.kind !== 'formula' || sp.pass !== this.calcId) { for (let r = sp.r1; r <= sp.r2; r++) for (let c = sp.c1; c <= sp.c2; c++) { const kk = s.key(r, c); if (s.spillOwner.get(kk) === k) s.spillOwner.delete(kk); } s.spills.delete(k); s._extent = null; }
        }
      }
      if (this.spillSignature() === before) break;
    }
    return this;
  }
  spillSignature() {
    let out = '';
    for (const s of this.sheets) for (const [k, sp] of s.spills) out += `${s.name}:${k}:${sp.r2}:${sp.c2}:${JSON.stringify(sp.data)};`;
    return out;
  }
  /** The spill range a cell belongs to, if any: { anchor: {r, c}, r1, c1, r2, c2 }. */
  spillAt(sheet, r, c) {
    const s = this.sheet(sheet); const ak = s.spillOwner.get(s.key(r, c));
    if (ak === undefined) return null;
    const sp = s.spills.get(ak); const a = s.cells.get(ak);
    return sp && a ? { anchor: { r: a.r, c: a.c }, r1: sp.r1, c1: sp.c1, r2: sp.r2, c2: sp.c2 } : null;
  }
  clone() {
    const w = new Workbook({ region: this.region, dynamic: this.dynamic });
    w.names = new Map([...this.names].map(([k, v]) => [k, { ...v, ast: null, evaluating: false }]));
    w.charts = this.charts.map((c) => ({ ...c }));
    w.tables = this.tables.map((t) => ({ ...t }));
    for (const s of this.sheets) {
      const t = w.addSheet(s.name, s.rows, s.cols);
      t.colWidths = { ...s.colWidths }; t.frozen = s.frozen; t.hidden = new Set(s.hidden);
      t.filter = s.filter ? JSON.parse(JSON.stringify(s.filter)) : null;
      t.meta = s.meta;
      for (const [k, cl] of s.cells) t.cells.set(k, { ...cl, fmt: cl.fmt ? { ...cl.fmt } : null, calc: -1, visiting: false });
    }
    return w.recalc();
  }

  /** Copy the source block over the target block (fill handle, Ctrl+D). Returns cells skipped as read-only. */
  fill(sheet, src, dst) {
    const s = this.sheet(sheet);
    const h = src.r2 - src.r1 + 1; const w = src.c2 - src.c1 + 1;
    const skipped = []; const changed = [];
    for (let r = dst.r1; r <= dst.r2; r++) {
      for (let c = dst.c1; c <= dst.c2; c++) {
        if (r >= src.r1 && r <= src.r2 && c >= src.c1 && c <= src.c2) continue;
        const sr = src.r1 + (((r - src.r1) % h) + h) % h;
        const sc = src.c1 + (((c - src.c1) % w) + w) % w;
        const from = s.get(sr, sc);
        const to = s.cell(r, c);
        if (to.ro) { skipped.push({ r, c }); continue; }
        const input = from ? (from.kind === 'formula' ? shiftFormula(from.f, r - sr, c - sc) : from.input) : '';
        changed.push({ r, c, before: to.input, beforeFmt: to.fmt });
        try { s.setInput(r, c, input); } catch { s.setInput(r, c, ''); }
        to.fmt = from?.fmt ? { ...from.fmt } : null;
      }
    }
    this.recalc();
    return { skipped, changed };
  }

  /** Sort whole rows of a block by one column. Formulas move like a cut and paste of the row. */
  sortRows(sheet, g, col, descending = false) {
    const s = this.sheet(sheet);
    const rows = [];
    for (let r = g.r1; r <= g.r2; r++) {
      const cells = [];
      for (let c = g.c1; c <= g.c2; c++) { const cl = s.get(r, c); cells.push(cl ? { input: cl.input, fmt: cl.fmt, kind: cl.kind, f: cl.f } : null); }
      rows.push({ r, key: this.cellValue(s, r, col), cells });
    }
    rows.sort((x, y) => {
      const bx = x.key === null || x.key === ''; const by = y.key === null || y.key === '';
      if (bx || by) return bx === by ? 0 : bx ? 1 : -1; // blanks always last
      const c = compareValues(x.key, y.key);
      return descending ? -c : c;
    });
    rows.forEach((row, i) => {
      const r = g.r1 + i;
      row.cells.forEach((src, j) => {
        const c = g.c1 + j;
        const to = s.cell(r, c);
        const input = src ? (src.kind === 'formula' ? shiftFormula(src.f, r - row.r, 0) : src.input) : '';
        try { s.setInput(r, c, input); } catch { s.setInput(r, c, ''); }
        to.fmt = src?.fmt ? { ...src.fmt } : null;
      });
    });
    return this.recalc();
  }
}

/* ---------- Evaluate Formula: a step-by-step trace ---------- */

function arrayPreview(rr, wb, region, max = 8) {
  const vals = [];
  const ext = rr.sheet.extent();
  const r2 = Math.min(rr.r2, ext.rows - 1); const c2 = Math.min(rr.c2, ext.cols - 1);
  let total = 0;
  const rows = [];
  for (let r = rr.r1; r <= r2; r++) {
    const row = [];
    for (let c = rr.c1; c <= c2; c++) {
      total++;
      if (vals.length < max) { const v = wb.cellValue(rr.sheet, r, c); vals.push(v); row.push(literal(v, region)); }
    }
    if (row.length) rows.push(row.join(','));
  }
  return '{' + rows.join(';') + (total > max ? ',…' : '') + '}';
}
function literal(v, region) {
  if (v === null || v === MISSING) return '';
  if (typeof v === 'string') return '"' + v.replace(/"/g, '""') + '"';
  if (typeof v === 'number') return numberToText(v, region.decimal);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (isErr(v)) return v.code;
  return String(v);
}

/** True when a node reads LET or LAMBDA names, which only exist while the whole call runs. */
function usesScope(n) {
  let found = false;
  walkAst(n, (x) => { if ((x.type === 'call' && (x.name === 'LAMBDA' || x.name === 'LET')) || x.type === 'invoke') found = true; });
  return found;
}
/** Steps for the Evaluate Formula panel: text at each step, the part about to resolve, and what it became. */
export function traceFormula(wb, sheetName, r, c) {
  const sheet = wb.sheet(sheetName);
  const cl = sheet.get(r, c);
  if (!cl || cl.kind !== 'formula') return null;
  const { ast } = parseFormula(cl.f, { checkArity: false });
  const ctx = { wb, sheet, row: r, col: c, region: wb.region, cache: new Map() };
  const order = [];
  (function post(n) {
    if (n.type === 'bin') { post(n.left); post(n.right); }
    else if (n.type === 'neg' || n.type === 'pos' || n.type === 'postfix') post(n.arg);
    else if (n.type === 'paren') post(n.expr);
    else if (n.type === 'call' && n.name !== 'LET' && n.name !== 'LAMBDA' && !n.args.some(usesScope)) n.args.forEach(post);
    else if (n.type === 'invoke') { post(n.callee); n.args.forEach(post); }
    const literalNode = ['num', 'str', 'bool', 'err', 'missing', 'paren', 'array'].includes(n.type);
    const foldedNeg = n.type === 'neg' && n.arg.type === 'num';
    if (!literalNode && !foldedNeg) order.push(n);
  })(ast);

  const display = (v) => {
    if (v instanceof Callable) return v instanceof LambdaValue ? 'LAMBDA' : v.f.name;
    if (v instanceof ArrayValue && (v.h > 1 || v.w > 1)) { const d = v.data.slice(0, 4).map((r) => r.slice(0, 4).map((x) => literal(x, wb.region)).join(',')); return '{' + d.join(';') + (v.h > 4 || v.w > 4 ? ',…' : '') + '}'; }
    return v instanceof RangeRef && v.size > 1 ? arrayPreview(v, wb, wb.region) : literal(scalar(v, ctx), wb.region);
  };
  const print = (root) => {
    const spans = new Map();
    const p = (n) => {
      const start = acc.length;
      if (ctx.cache.has(n)) acc += display(ctx.cache.get(n));
      else {
        switch (n.type) {
          case 'num': acc += n.raw; break;
          case 'str': acc += '"' + n.value.replace(/"/g, '""') + '"'; break;
          case 'bool': acc += n.value ? 'TRUE' : 'FALSE'; break;
          case 'err': acc += n.value; break;
          case 'missing': break;
          case 'ref': case 'range': acc += refTokenText(n); break;
          case 'name': acc += n.name; break;
          case 'struct': acc += n.raw; break;
          case 'array': acc += n.raw; break;
          case 'invoke': p(n.callee); acc += '('; n.args.forEach((a, i) => { if (i) acc += ','; p(a); }); acc += ')'; break;
          case 'neg': acc += '-'; p(n.arg); break;
          case 'pos': acc += '+'; p(n.arg); break;
          case 'postfix': p(n.arg); acc += '%'; break;
          case 'bin': p(n.left); acc += n.op; p(n.right); break;
          case 'paren':
            if (ctx.cache.has(n.expr)) p(n.expr); else { acc += '('; p(n.expr); acc += ')'; }
            break;
          case 'call':
            acc += n.name + '(';
            n.args.forEach((a, i) => { if (i) acc += ','; p(a); });
            acc += ')';
            break;
          default: break;
        }
      }
      spans.set(n, [start, acc.length]);
    };
    let acc = '=';
    p(root);
    return { text: acc, spans };
  };

  const steps = [];
  for (const n of order) {
    const before = print(ast);
    const v = evaluate(n, ctx);
    ctx.cache.set(n, v);
    const info = { kind: n.type };
    if (n.type === 'ref' || n.type === 'range') {
      info.ref = refTokenText(n).replace(/\$/g, '');
      const rr = v instanceof RangeRef ? v : null;
      if (rr) info.target = { sheet: rr.sheet.name, r1: rr.r1, c1: rr.c1, r2: Math.min(rr.r2, rr.sheet.extent().rows - 1), c2: Math.min(rr.c2, rr.sheet.extent().cols - 1) };
      if (rr && rr.size > 1) info.count = rr.size;
    }
    if (n.type === 'bin') info.op = n.op;
    if (n.type === 'call') info.name = n.name;
    if (n.type === 'name') info.name = n.name;
    const shown = display(v);
    const sv = (v instanceof RangeRef && v.size > 1) || v instanceof ArrayValue || v instanceof Callable ? v : scalar(v, ctx);
    steps.push({ text: before.text, hl: before.spans.get(n), result: shown, value: sv, info });
  }
  const final = print(ast);
  const value = wb.cellValue(sheet, r, c);
  return { steps, final: final.text, value };
}

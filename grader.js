/* Grader (grader.js): builds task workbooks, applies actions without a screen, and checks work.
 * Messages come back as string keys plus values, so strings.js can translate them.
 */
import * as E from './engine.js';
import { fillText } from './regions.js';

const ISO = /^\d{4}-\d{2}-\d{2}$/;

/* ---------- Building a workbook from lesson data ---------- */

function eachCell(rangeText, fn) {
  for (const part of [].concat(rangeText)) {
    const g = E.parseRange(part);
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c);
  }
}
const asFmt = (f) => (typeof f === 'string' ? { type: f } : f);

/** spec: { sheets: [{ name, data, at, rows, cols, widths, formats, formulas, answers, filter, given }], names } */
export function buildWorkbook(spec, R, vars = {}) {
  const wb = new E.Workbook({ region: R, dynamic: !!spec.dynamic });
  for (const sh of spec.sheets) {
    const data = typeof sh.data === 'function' ? sh.data(R, vars) : sh.data || [];
    const origin = E.parseAddr(sh.at || 'A1');
    const rows = Math.max(sh.rows || 0, origin.r + data.length + 2, 12);
    const cols = Math.max(sh.cols || 0, origin.c + Math.max(0, ...data.map((d) => d.length)) + 1, 6);
    const s = wb.addSheet(sh.name || 'Sheet1', rows, cols);
    s.meta = { title: sh.title ? fillText(sh.title, R, vars) : null };
    if (sh.widths) for (const [col, w] of Object.entries(sh.widths)) s.colWidths[E.colIndex(col)] = w;
    data.forEach((row, i) => row.forEach((v, j) => {
      if (v === null || v === undefined || v === '') return;
      const r = origin.r + i; const c = origin.c + j;
      if (typeof v === 'object') { s.setValue(r, c, v.v, v.fmt ? asFmt(v.fmt) : null); }
      else if (typeof v === 'number' || typeof v === 'boolean') s.setValue(r, c, v);
      else if (v[0] === '=') s.setInput(r, c, v);
      else if (ISO.test(v)) { const [y, m, d] = v.split('-').map(Number); s.setValue(r, c, E.dateToSerial(y, m, d), { type: 'date' }); }
      else s.setValue(r, c, fillText(v, R, vars));
      s.cell(r, c).ro = true;
    }));
    for (const [a1, f] of Object.entries(sh.formulas || {})) { const p = E.parseAddr(a1); s.setInput(p.r, p.c, f); s.cell(p.r, p.c).ro = true; }
    for (const [rg, f] of Object.entries(sh.formats || {})) eachCell(rg, (r, c) => { s.cell(r, c).fmt = asFmt(f); });
    if (sh.answers) eachCell(sh.answers, (r, c) => { const cl = s.cell(r, c); cl.ans = true; cl.ro = false; });
    if (sh.editable) eachCell(sh.editable, (r, c) => { s.cell(r, c).ro = false; });
    for (const [a1, f] of Object.entries(sh.prefill || {})) { const p = E.parseAddr(a1); s.setInput(p.r, p.c, f); }
    if (sh.filter) { const g = E.parseRange(sh.filter); s.filter = { ...g, criteria: {} }; }
    for (const tb of sh.tables || []) { const g = E.parseRange(tb.range); wb.addTable(s, g, tb.name); if (!s.filter) s.filter = { ...g, criteria: {} }; }
    if (sh.frozen) s.frozen = true;
  }
  for (const [n, ref] of Object.entries(spec.names || {})) {
    if (ref[0] === '=') { wb.defineName(n, wb.sheets[0].name, fillText(ref, R, vars)); continue; }
    const [sheet, rg] = ref.split('!');
    wb.defineName(n, sheet.replace(/^'|'$/g, ''), rg.replace(/\$/g, ''));
  }
  return wb.recalc();
}

/* ---------- Filters ---------- */

export function displayText(wb, sheet, r, c) {
  const s = wb.sheet(sheet);
  const cl = s.get(r, c);
  return E.formatValue(wb.cellValue(s, r, c), cl?.fmt, wb.region);
}

/** Hide rows that don't match the filter criteria. criteria: { [col]: [shown display texts] } */
export function applyFilter(wb, sheet) {
  const s = wb.sheet(sheet);
  s.hidden = new Set();
  if (!s.filter) return;
  for (let r = s.filter.r1 + 1; r <= s.filter.r2; r++) {
    for (const [col, shown] of Object.entries(s.filter.criteria)) {
      if (!shown) continue;
      const t = displayText(wb, s, r, Number(col)).toLowerCase();
      if (!shown.map((x) => x.toLowerCase()).includes(t)) { s.hidden.add(r); break; }
    }
  }
}

/* ---------- Actions (used by tasks' reference solutions and by Watch demos) ---------- */

function cellRef(wb, ref, defaultSheet) {
  const [a, b] = ref.includes('!') ? ref.split('!') : [null, ref];
  return { sheet: wb.sheet(a || defaultSheet), a1: b };
}

export function applyAction(wb, act, R, vars = {}) {
  const sheet = wb.sheet(act.sheet || 0);
  const fill = (t) => fillText(t, R, vars);
  switch (act.do) {
    case 'type': {
      const { sheet: s, a1 } = cellRef(wb, act.cell, sheet.name);
      const p = E.parseAddr(a1);
      s.setInput(p.r, p.c, fill(act.text));
      wb.recalc();
      break;
    }
    case 'fill': wb.fill(sheet, E.parseRange(act.from), E.parseRange(act.to)); break;
    case 'format': eachCell(act.range, (r, c) => { sheet.cell(r, c).fmt = { type: act.format, ...(act.decimals !== undefined ? { decimals: act.decimals } : {}) }; }); break;
    case 'sort': {
      const g = E.parseRange(act.range);
      wb.sortRows(sheet, g, E.colIndex(act.col), act.order === 'desc');
      applyFilter(wb, sheet);
      break;
    }
    case 'filter': {
      if (!sheet.filter) sheet.filter = { ...E.parseRange(act.range), criteria: {} };
      sheet.filter.criteria[E.colIndex(act.col)] = act.values.map(fill);
      applyFilter(wb, sheet);
      break;
    }
    case 'freeze': sheet.frozen = true; break;
    case 'table': { const g = E.parseRange(act.range); wb.addTable(sheet, g, act.name); sheet.filter = { ...g, criteria: {} }; wb.recalc(); break; }
    case 'name': {
      if (act.formula) { wb.defineName(act.name, sheet.name, fill(act.formula)); wb.recalc(); break; }
      const [sh, rg] = act.range.includes('!') ? act.range.split('!') : [sheet.name, act.range]; wb.defineName(act.name, sh, rg.replace(/\$/g, '')); wb.recalc(); break;
    }
    case 'chart': wb.charts = [{ sheet: sheet.name, type: act.chart, range: act.range }]; break;
    default: break; // select, say, pause, evaluate: screen-only
  }
}

/** The reference solution as a list of actions. */
export function solutionActions(task) {
  if (task.solve) return task.solve;
  const acts = (task.answers || []).filter((a) => a.solution !== undefined).map((a) => ({ do: 'type', cell: a.cell, text: a.solution, sheet: a.sheet }));
  for (const f of [].concat(task.fill || [])) acts.push({ do: 'fill', from: f.from, to: f.to, sheet: f.sheet });
  return acts;
}

/* ---------- Checking ---------- */

const near = (a, b, tol) => Math.abs(a - b) <= Math.max(tol, 1e-9 * Math.max(1, Math.abs(b)));
function sameValue(got, want, tol = 0.005) {
  if (E.isErr(want)) return E.isErr(got) && got.code === want.code;
  if (typeof want === 'number') return typeof got === 'number' && near(got, want, tol);
  if (typeof want === 'string') return typeof got === 'string' && got.trim().toLowerCase() === want.trim().toLowerCase();
  return got === want;
}
const strip$ = (s) => s.replace(/\$/g, '').toUpperCase();
const refKey = (t) => (t.sheet ? t.sheet.toUpperCase() + '!' : '') + strip$(E.refTokenText({ ...t, sheetRaw: '' }));

/** A $ the reference solution has but the student's formula lacks. For a fill, only the anchors that direction needs. */
function dollarCheck(si, ti, dir) {
  if (!si || !ti) return null;
  const needRow = !dir || dir === 'down' || dir === 'both'; const needCol = !dir || dir === 'right' || dir === 'both';
  for (const t of ti.refs) {
    const need = [t.a, t.b].filter(Boolean);
    if (!need.some((p) => (needCol && p.colAbs) || (needRow && p.rowAbs))) continue;
    const match = si.refs.find((u) => refKey(u) === refKey(t));
    if (!match) continue;
    const have = [match.a, match.b].filter(Boolean);
    const lacking = need.some((p, i) => (needCol && p.colAbs && !have[i]?.colAbs) || (needRow && p.rowAbs && !have[i]?.rowAbs));
    if (lacking) return { key: dir ? 'g.missingDollar' : 'g.missingDollarAny', vars: { cell: strip$(E.refTokenText({ ...t, sheetRaw: '' })), fixed: E.refTokenText({ ...t, sheetRaw: '' }), dir: dir || 'down' } };
  }
  return null;
}
/** The first call of a function in a parsed formula. */
function callOf(info, name) {
  let c = null;
  (function walk(n) { if (!n || c) return; if (n.type === 'call' && n.name === name) { c = n; return; } for (const k of ['left', 'right', 'arg', 'expr']) walk(n[k]); (n.args || []).forEach(walk); })(info?.ast);
  return c;
}
const argIs = (call, i, ...vals) => { const a = call?.args?.[i]; if (!a || a.type === 'missing') return vals.includes(undefined); if (a.type === 'bool') return vals.includes(a.value); if (a.type === 'num') return vals.includes(a.value); if (a.type === 'neg' && a.arg?.type === 'num') return vals.includes(-a.arg.value); return false; };

/** Mistake detectors: specific feedback for common errors. Returns {key, vars} or null. */
function detect(ctx) {
  const { stu, sol, got, want, cellA1, wb, sheet, dir } = ctx;
  const si = stu ? E.formulaInfo(stu) : null;
  const ti = sol ? E.formulaInfo(sol) : null;
  if (wb.circular.has(`${sheet.name}!${cellA1}`)) return { key: 'g.circular', vars: { cell: cellA1 } };
  const dollar = () => dollarCheck(si, ti, dir);
  // When a copied formula breaks, a missing $ is the usual root cause, even if the copy shows an error.
  if (dir) { const d = dollar(); if (d) return d; }

  if (si && ti) {
    // VLOOKUP without FALSE quietly returns an approximate match; with FALSE, tiers can't be found.
    const sv = callOf(si, 'VLOOKUP'); const tv = callOf(ti, 'VLOOKUP');
    if (sv && tv) {
      const exact = (c) => argIs(c, 3, false, 0);
      if (exact(tv) && !exact(sv)) return { key: 'g.vlookupApprox', vars: {} };
      if (!exact(tv) && exact(sv)) return { key: 'g.vlookupTiers', vars: {} };
    }
    if (sv && !tv && (callOf(ti, 'INDEX') || callOf(ti, 'XLOOKUP')) && E.isErr(got) && got.code === '#N/A') return { key: 'g.vlookupLeft', vars: {} };
    const sx = callOf(si, 'XLOOKUP'); const tx = callOf(ti, 'XLOOKUP');
    if (sx && tx && !argIs(tx, 4, undefined, 0) && argIs(sx, 4, undefined, 0)) return { key: 'g.xlookupMode', vars: {} };
    const sm = callOf(si, 'MATCH'); const tm = callOf(ti, 'MATCH');
    if (sm && tm && argIs(tm, 2, 0) && !argIs(sm, 2, 0)) return { key: 'g.matchExact', vars: {} };
  }
  if (si && ti && typeof got === 'number' && typeof want === 'number') {
    const fin = ['PMT', 'IPMT', 'PPMT', 'PV', 'FV'].find((f) => ti.functions.includes(f));
    if (fin && want !== 0 && near(got, -want, 1e-6)) return { key: 'g.pmtSign', vars: { fn: fin } };
    if (fin && /\/12/.test(ti.text) && !/\/12|\/ ?12/.test(si.text)) return { key: 'g.ratePeriod', vars: { fn: fin } };
  }
  if (E.isErr(got)) {
    if (got.code === '#SPILL!') return { key: 'g.spillBlocked', vars: { cell: got.note?.cell || '' } };
    if (got.note?.kind === 'filterEmpty') return { key: 'g.filterEmpty', vars: {} };
    if (got.note?.kind === 'filterSize') return { key: 'g.filterSize', vars: {} };
    if (got.note?.kind === 'noMatch') return { key: 'g.regexNoMatch', vars: {} };
    if (got.note?.kind === 'lambdaInCell') return { key: 'g.lambdaInCell', vars: {} };
    if (got.note?.kind === 'excelOnly') return { key: 'note.excelOnly', vars: { name: got.note.name } };
    if (got.note?.kind === 'sizeMismatch') return { key: 'g.sizeMismatch', vars: { cell: cellA1 } };
    // A custom function (a LAMBDA name) the task expects but the student hasn't defined yet.
    if (got.code === '#NAME?' && got.note?.kind === 'notCovered' && ti?.functions.includes(got.note.name)) return { key: 'g.defineFirst', vars: { name: got.note.name } };
    if (got.code === '#NAME?' && got.note) return { key: `note.${got.note.kind}`, vars: { name: got.note.name, level: got.note.level } };
    if (got.code === '#VALUE!' && si) {
      for (const t of si.refs) {
        if (t.type !== 'ref') continue;
        const s = t.sheet ? wb.sheet(t.sheet) : sheet;
        const v = s && wb.cellValue(s, t.a.row, t.a.col);
        if (typeof v === 'string' && /^\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4}$/.test(v.trim())) return { key: 'g.dateText', vars: { cell: E.addr(t.a.row, t.a.col), dateFmt: wb.region.dateFmt } };
      }
    }
    return { key: 'g.error', vars: { cell: cellA1, code: got.code } };
  }
  if (si && ti) {
    // Missing $ on a reference that must stay put when copied
    const d = dollar(); if (d) return d;
    // COUNT where COUNTA was needed, or the other way round
    if (si.functions.includes('COUNT') && ti.functions.includes('COUNTA') && !si.functions.includes('COUNTA')) return { key: 'g.countForText', vars: {} };
    if (si.functions.includes('COUNTA') && ti.functions.includes('COUNT') && !ti.functions.includes('COUNTA')) return { key: 'g.countaForNumbers', vars: {} };
    // Same function, different range
    const sr = si.refs.filter((t) => t.type === 'range'); const tr = ti.refs.filter((t) => t.type === 'range');
    const common = si.functions.find((f) => ti.functions.includes(f));
    if (common && sr.length && tr.length && refKey(sr[0]) !== refKey(tr[0])) {
      return { key: 'g.wrongRange', vars: { got: strip$(E.refTokenText({ ...sr[0], sheetRaw: '' })), want: strip$(E.refTokenText({ ...tr[0], sheetRaw: '' })), fn: common } };
    }
    // Brackets missing
    const sameCells = (x, y) => { const a = new Set(x.refs.map(refKey)); const b = new Set(y.refs.map(refKey)); return a.size === b.size && [...a].every((k) => b.has(k)); };
    if (ti.parens > 0 && si.parens === 0 && sameCells(si, ti)) return { key: 'g.precedence', vars: {} };
  }
  if (typeof got === 'number' && typeof want === 'number' && want !== 0) {
    if (near(got, want * 100, 1e-6)) return { key: 'g.times100', vars: {} };
    if (got !== 0 && near(got, 1 / want, 1e-6)) return { key: 'g.flipped', vars: {} };
  }
  if (si && ti && (ti.refs.length || ti.structs.length || ti.names.length) && !si.refs.length && !si.structs.length && !si.names.length) return { key: 'g.noRefs', vars: { example: ti.text } };
  return null;
}

function formatName(f) { return f; }

/** When the reference answer spills, the student's must spill to the same size with the same values. */
function spillCheck(exp, wb, sheet, p, tol) {
  if (!exp.dynamic) return null;
  const es = exp.sheet(sheet.name); const want = es.spills.get(es.key(p.r, p.c));
  if (!want) return null;
  const got = sheet.spills.get(sheet.key(p.r, p.c));
  const size = (x) => `${x.r2 - x.r1 + 1} × ${x.c2 - x.c1 + 1}`;
  if (!got) return { key: 'g.spillMissing', vars: { size: size(want) } };
  if (got.r2 - got.r1 !== want.r2 - want.r1 || got.c2 - got.c1 !== want.c2 - want.c1) return { key: 'g.spillSize', vars: { got: size(got), want: size(want) } };
  for (let r = 0; r < want.data.length; r++) for (let c = 0; c < want.data[r].length; c++) {
    if (!sameValue(got.data[r][c], want.data[r][c], tol)) {
      const fmt = sheet.get(p.r, p.c)?.fmt;
      return { key: 'g.spillValue', cell: E.addr(p.r + r, p.c + c), vars: { at: E.addr(p.r + r, p.c + c), got: E.formatValue(got.data[r][c], fmt, wb.region), want: E.formatValue(want.data[r][c], fmt, wb.region) } };
    }
  }
  return null;
}

/**
 * Grade a task. Returns { pass, items: [{ ok, key, vars, cell? }] } where items lists every check.
 * The first failing item is the one to show.
 */
export function grade(task, wb, R, vars = {}) {
  const items = [];
  const ok = (key, v = {}) => items.push({ ok: true, key, vars: v });
  const bad = (key, v = {}, cell) => items.push({ ok: false, key, vars: v, cell });
  const sheet0 = wb.sheet(task.sheet || 0);

  // Expected values: the task's own workbook with the reference solution applied.
  const exp = buildWorkbook(task.book, R, vars);
  for (const a of solutionActions(task)) applyAction(exp, a, R, vars);
  // Live tasks: the student chooses some inputs (a product mix, say); expected values use the student's choices.
  if (task.live) {
    for (const sh of task.book.sheets) for (const rg of [].concat(sh.editable || [])) eachCell(rg, (r, c) => {
      const cl = wb.sheet(sh.name).get(r, c);
      if (cl && cl.kind !== 'formula' && cl.kind !== 'empty') exp.sheet(sh.name).setValue(r, c, cl.v, exp.sheet(sh.name).get(r, c)?.fmt || null);
    });
  }
  exp.recalc();
  wb.recalc();
  // When rows may be sorted, compare each row with the expected row that has the same key (task.matchBy column).
  const expAt = (stuWb, sheetName, r, c) => {
    const es = exp.sheet(sheetName);
    if (task.matchBy) {
      const kc = E.colIndex(task.matchBy); const key = stuWb.cellValue(stuWb.sheet(sheetName), r, kc);
      for (let rr = 0; rr < es.rows; rr++) if (sameValue(exp.cellValue(es, rr, kc), key)) return exp.cellValue(es, rr, c);
    }
    return exp.cellValue(es, r, c);
  };


  for (const ans of task.answers || []) {
    const { sheet, a1 } = cellRef(wb, ans.cell, sheet0.name);
    const p = E.parseAddr(a1);
    const cl = sheet.get(p.r, p.c);
    const got = wb.cellValue(sheet, p.r, p.c);
    const want = expAt(wb, sheet.name, p.r, p.c);
    const label = ans.label ? fillText(ans.label, R, vars) : a1;
    const needsFormula = ans.formula ?? (typeof ans.solution === 'string' && ans.solution[0] === '=');

    if (!cl || cl.kind === 'empty') { bad('g.empty', { cell: a1 }, a1); continue; }
    if (needsFormula) {
      if (cl.kind !== 'formula') { bad('g.notFormula', { cell: a1 }, a1); continue; }
      const info = E.formulaInfo(cl.f);
      const reqs = [].concat(ans.require || task.require || []);
      const anyOf = ans.accept || task.accept;
      let missing = reqs.find((fn) => !info.functions.includes(fn));
      if (missing && anyOf && anyOf.some((group) => group.every((fn) => info.functions.includes(fn)))) missing = null;
      if (!sameValue(got, want, task.tol)) {
        const d = detect({ stu: cl.f, sol: fillText(ans.solution, R, vars), got, want, cellA1: a1, wb, sheet });
        if (d) bad(d.key, { cell: a1, got: E.formatValue(got, cl.fmt, R), ...d.vars }, a1);
        else if (missing) bad('g.requireFn', { fn: missing, cell: a1 }, a1);
        else bad('g.wrong', { cell: a1, got: E.formatValue(got, cl.fmt, R) }, a1);
        continue;
      }
      if (missing) { bad('g.requireFn', { fn: missing, cell: a1 }, a1); continue; }
      const banned = (ans.forbid || []).find((fn) => info.functions.includes(fn));
      if (banned) { bad('g.forbidFn', { fn: banned, cell: a1 }, a1); continue; }
      const solInfo = E.formulaInfo(fillText(ans.solution, R, vars));
      const anyRef = (x) => x.refs.length || x.structs.length || x.names.length;
      if (solInfo && anyRef(solInfo) && !anyRef(info)) { bad('g.noRefs', { cell: a1, example: solInfo.text }, a1); continue; }
      if (ans.struct && !info.structs.length) { bad('g.needStruct', { cell: a1, example: solInfo?.text || '' }, a1); continue; }
      if (ans.useName && !info.names.some((n) => n.toUpperCase() === ans.useName.toUpperCase()) && !info.functions.includes(ans.useName.toUpperCase())) { bad('g.needName', { cell: a1, name: ans.useName }, a1); continue; }
      const sp = spillCheck(exp, wb, sheet, p, task.tol);
      if (sp) { bad(sp.key, { cell: a1, ...sp.vars }, sp.cell || a1); continue; }
      ok('g.cellOk', { cell: label });
    } else {
      const kind = ans.kind;
      const isDate = typeof got === 'number' && cl.fmt?.type === 'date';
      if (kind === 'date' && !isDate) {
        bad(typeof got === 'string' ? 'g.dateText' : 'g.wantDate', { cell: a1, dateFmt: R.dateFmt }, a1); continue;
      }
      if (kind === 'number' && typeof got !== 'number') { bad('g.wantNumber', { cell: a1 }, a1); continue; }
      if (kind === 'text' && typeof got !== 'string') { bad('g.wantText', { cell: a1 }, a1); continue; }
      if (!sameValue(got, want, task.tol)) { bad('g.wrongValue', { cell: a1, got: E.formatValue(got, cl.fmt, R), want: E.formatValue(want, exp.sheet(sheet.name).get(p.r, p.c)?.fmt, R) }, a1); continue; }
      ok('g.cellOk', { cell: label });
    }
  }

  // Fill test: copy the student's first formula across the target range and check every result.
  for (const fillSpec of [].concat(task.fill || [])) {
    if (!items.every((i) => i.ok)) break;
    const s = wb.sheet(fillSpec.sheet || sheet0.name);
    const from = E.parseRange(fillSpec.from); const to = E.parseRange(fillSpec.to);
    const src = s.get(from.r1, from.c1);
    const dir = to.r2 > from.r2 && to.c2 > from.c2 ? 'both' : to.c2 > from.c2 ? 'right' : 'down';
    if (src?.kind === 'formula') {
      const test = wb.clone();
      const ts = test.sheet(s.name);
      for (let r = to.r1; r <= to.r2; r++) for (let c = to.c1; c <= to.c2; c++) ts.cell(r, c).ro = false;
      test.fill(ts, from, to);
      let failed = null;
      eachCell(fillSpec.to, (r, c) => {
        if (failed) return;
        const g = test.cellValue(ts, r, c); const w = expAt(test, s.name, r, c);
        if (!sameValue(g, w, task.tol)) failed = { r, c, g, w };
      });
      if (failed) {
        const a1 = E.addr(failed.r, failed.c);
        const copied = ts.get(failed.r, failed.c);
        const solSrc = exp.sheet(s.name).get(from.r1, from.c1);
        const d = detect({ stu: src.f, sol: solSrc?.f, got: failed.g, want: failed.w, cellA1: a1, wb: test, sheet: ts, dir });
        bad(d ? d.key : 'g.fillWrong', { cell: a1, copied: copied?.f || '', got: E.formatValue(failed.g, copied?.fmt, R), dir, ...(d ? d.vars : {}) }, E.rangeText(from));
      } else {
        let missing = null;
        eachCell(fillSpec.to, (r, c) => {
          if (missing) return;
          if (!sameValue(wb.cellValue(s, r, c), expAt(wb, s.name, r, c), task.tol)) missing = E.addr(r, c);
        });
        const solSrc = exp.sheet(s.name).get(from.r1, from.c1);
        const loose = solSrc?.kind === 'formula' ? dollarCheck(E.formulaInfo(src.f), E.formulaInfo(solSrc.f), dir) : null;
        if (missing) bad('g.fillNeeded', { cell: missing, end: E.addr(to.r2, to.c2), dir }, E.rangeText(to));
        else if (loose) bad('g.dollarHabit', { ...loose.vars, dir }, E.rangeText(from));
        else ok('g.fillOk', { range: E.rangeText(to) });
      }
    }
  }

  for (const chk of task.checks || []) checkOne(chk, wb, R, vars, sheet0, ok, bad);
  return { pass: items.length > 0 && items.every((i) => i.ok), items };
}

function checkOne(chk, wb, R, vars, sheet0, ok, bad) {
  const s = wb.sheet(chk.sheet || sheet0.name);
  switch (chk.type) {
    case 'format': {
      let wrong = null; let wrongDec = null;
      eachCell(chk.range, (r, c) => {
        const f = s.get(r, c)?.fmt;
        if (!wrong && f?.type !== chk.format) wrong = E.addr(r, c);
        else if (!wrongDec && chk.decimals !== undefined && (f?.decimals ?? (chk.format === 'percent' ? 0 : 2)) !== chk.decimals) wrongDec = E.addr(r, c);
      });
      if (wrong) bad('g.format', { range: chk.range, format: formatName(chk.format), cell: wrong }, chk.range);
      else if (wrongDec) bad('g.formatDecimals', { range: chk.range, n: chk.decimals }, chk.range);
      else ok('g.formatOk', { range: chk.range, format: chk.format });
      break;
    }
    case 'sorted': {
      const g = E.parseRange(chk.range); const col = E.colIndex(chk.col);
      let sorted = true;
      for (let r = g.r1; r < g.r2; r++) {
        const a = wb.cellValue(s, r, col); const b = wb.cellValue(s, r + 1, col);
        const cmp = E.compareValues(a, b);
        if (chk.order === 'desc' ? cmp < 0 : cmp > 0) { sorted = false; break; }
      }
      if (sorted) ok('g.sortedOk', { col: chk.colName || chk.col }); else bad('g.sorted', { col: fillText(chk.colName || chk.col, R, vars), order: chk.order }, chk.range);
      break;
    }
    case 'filtered': {
      const g = E.parseRange(chk.range); const col = E.colIndex(chk.col);
      const want = chk.values.map((v) => fillText(v, R, vars).toLowerCase());
      let good = s.hidden.size > 0;
      for (let r = g.r1 + 1; r <= g.r2 && good; r++) {
        const show = want.includes(displayText(wb, s, r, col).toLowerCase());
        if (show === s.hidden.has(r)) good = false;
      }
      if (good) ok('g.filteredOk', {}); else bad('g.filtered', { col: fillText(chk.colName || chk.col, R, vars), value: chk.values.map((v) => fillText(v, R, vars)).join(', ') }, chk.range);
      break;
    }
    case 'frozen': if (s.frozen) ok('g.frozenOk', {}); else bad('g.frozen', {}); break;
    case 'expr': {
      // A condition written as a formula, worked out on the student's sheet: constraints, balances, targets.
      let v;
      try { const ast = E.parseFormula(fillText(chk.formula, R, vars), { checkArity: false }).ast; v = E.evaluate(ast, { wb, sheet: s, row: 0, col: 0, region: wb.region }); } catch { v = false; }
      if (v instanceof E.RangeRef) v = wb.cellValue(v.sheet, v.r1, v.c1);
      const cv = Object.fromEntries(Object.entries(chk.vars || {}).map(([k, x]) => [k, typeof x === 'string' ? fillText(x, R, vars) : x]));
      if (v === true) ok(chk.okKey || 'g.exprOk', cv); else bad(chk.key, cv, chk.cell);
      break;
    }
    case 'lambdaName': {
      // A name that holds a LAMBDA: a custom function made with Define Name.
      const nm = wb.names.get(chk.name.toUpperCase());
      if (nm?.formula && /LAMBDA\s*\(/i.test(nm.formula)) ok('g.lambdaNameOk', { name: chk.name });
      else bad(nm ? 'g.lambdaNameNot' : 'g.lambdaName', { name: chk.name });
      break;
    }
    case 'table': {
      const g = E.parseRange(chk.range);
      const tb = wb.tables.find((t) => t.sheet === s.name && t.r1 === g.r1 && t.c1 === g.c1 && t.c2 === g.c2 && t.r2 >= g.r2);
      if (tb) ok('g.tableOk', { name: tb.name }); else bad('g.table', { range: chk.range }, chk.range);
      break;
    }
    case 'name': {
      const nm = wb.names.get(chk.name.toUpperCase());
      const g = E.parseRange(chk.range.split('!').pop().replace(/\$/g, ''));
      if (nm && nm.r1 === g.r1 && nm.c1 === g.c1 && nm.r2 === g.r2 && nm.c2 === g.c2) ok('g.nameOk', { name: chk.name });
      else bad(nm ? 'g.nameWrongRange' : 'g.name', { name: chk.name, range: chk.range });
      break;
    }
    case 'chart': {
      const ch = wb.charts[0];
      if (!ch) { bad('g.chartMissing', {}); break; }
      if (!chk.types.includes(ch.type)) { bad(chk.why?.[ch.type] || 'g.chartType', { type: ch.type, want: chk.types[0] }); break; }
      const got = E.parseRange(ch.range); const want = E.parseRange(chk.range);
      const sameRg = (x, y) => x && y && x.r1 === y.r1 && x.c1 === y.c1 && x.r2 === y.r2 && x.c2 === y.c2;
      const noHeader = { ...want, r1: want.r1 + 1 };
      if (sameRg(got, want) || sameRg(got, noHeader)) ok('g.chartOk', { type: ch.type });
      else bad('g.chartRange', { got: ch.range, want: chk.range });
      break;
    }
    default: break;
  }
}

/** Stars for a task: 3 with no hints, 2 with one hint, 1 otherwise. */
export const starsFor = (hintsUsed) => (hintsUsed === 0 ? 3 : hintsUsed === 1 ? 2 : 1);

/** Content check used by tests.html: every task's reference solution must pass, in every region. */
export function selfCheck(task, R, vars = {}) {
  const wb = buildWorkbook(task.book, R, vars);
  for (const a of solutionActions(task)) applyAction(wb, a, R, vars);
  const res = grade(task, wb, R, vars);
  const blank = grade(task, buildWorkbook(task.book, R, vars), R, vars);
  return { pass: res.pass && !blank.pass, res, blank };
}

/* ---------- Real Excel labs ---------- */

/** Rows for the starter .xlsx, from the lab's workbook spec (answer cells highlighted and named). */
export function starterBook(lab, R, vars = {}) {
  const wb = buildWorkbook(lab.book, R, vars);
  const answers = new Set(Object.values(lab.names || {}).map((ref) => ref.replace(/\$/g, '').replace(/'/g, '').toUpperCase()));
  const sheets = wb.sheets.map((s, si) => {
    const ext = s.extent(); const rows = [];
    for (let r = 0; r < ext.rows; r++) {
      const row = [];
      for (let c = 0; c < ext.cols; c++) {
        const cl = s.get(r, c);
        const isAns = answers.has(`${s.name.toUpperCase()}!${E.addr(r, c)}`);
        if (!cl || cl.kind === 'empty') { row.push(isAns ? { v: null, answer: true } : null); continue; }
        const fmt = cl.fmt?.type && cl.fmt.type !== 'general' ? cl.fmt.type : undefined;
        if (cl.kind === 'formula') row.push({ f: cl.f, fmt, answer: isAns });
        else row.push(fmt || isAns || (r === 0 && si === 0) ? { v: cl.v, fmt, answer: isAns, bold: r === 0 } : cl.v);
      }
      rows.push(row);
    }
    const widths = {}; for (const [c, w] of Object.entries(s.colWidths)) widths[E.colName(Number(c))] = w;
    return { name: s.name, rows, widths, freeze: !!lab.freeze };
  });
  const names = {};
  for (const [n, ref] of Object.entries(lab.names || {})) { const [sh, a1] = ref.split('!'); const p = E.parseAddr(a1); names[n] = `'${sh.replace(/'/g, '')}'!$${E.colName(p.c)}$${p.r + 1}`; }
  return { sheets, names, region: R };
}

/** Expected values of the named answer cells, worked out by running the lab's reference formulas. */
function labExpected(lab, R, vars) {
  const wb = buildWorkbook(lab.book, R, vars);
  for (const a of lab.solve || []) applyAction(wb, a, R, vars);
  wb.recalc();
  const out = {};
  for (const [n, ref] of Object.entries(lab.names || {})) { const [sh, a1] = ref.split('!'); out[n.toLowerCase()] = wb.value(sh.replace(/'/g, ''), a1); }
  return out;
}
const covers = (sqref, range) => {
  const want = E.parseRange(range);
  return String(sqref).split(/\s+/).some((part) => { const g = E.parseRange(part.replace(/\$/g, '')); return g && g.r1 <= want.r1 && g.c1 <= want.c1 && g.r2 >= want.r2 && g.c2 >= want.c2; });
};
const overlaps = (sqref, range) => {
  const want = E.parseRange(range);
  return String(sqref).split(/\s+/).some((part) => { const g = E.parseRange(part.replace(/\$/g, '')); return g && g.r1 <= want.r2 && g.r2 >= want.r1 && g.c1 <= want.c2 && g.c2 >= want.c1; });
};

/** Rebuild an uploaded file in the engine, for files saved without calculated values (some tools don't store them). */
function uploadedWorkbook(book, R) {
  const wb = new E.Workbook({ region: R });
  for (const sh of book.sheets) {
    let rows = 12; let cols = 6;
    for (const a1 of sh.cells.keys()) { const p = E.parseAddr(a1); if (p) { rows = Math.max(rows, p.r + 2); cols = Math.max(cols, p.c + 2); } }
    const s = wb.addSheet(sh.name, Math.min(rows, E.MAX_ROWS), Math.min(cols, E.MAX_COLS));
    for (const [a1, cl] of sh.cells) {
      const p = E.parseAddr(a1); if (!p || p.r >= s.rows || p.c >= s.cols) continue;
      try { if (cl.f) s.setInput(p.r, p.c, '=' + String(cl.f).replace(/^=/, '')); else if (cl.v !== null && cl.v !== undefined) s.setValue(p.r, p.c, cl.v); } catch { /* a formula the engine can't read stays empty */ }
    }
  }
  for (const [n, ref] of book.names) {
    const m = /^(?:'?([^'!]+)'?!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/i.exec(String(ref).replace(/^=/, ''));
    if (m) { try { wb.defineName(n, m[1] || book.sheets[0].name, m[2].replace(/\$/g, '')); } catch { /* ignore */ } }
  }
  return wb.recalc();
}

/** Check an uploaded workbook (from xlsx.js readWorkbook) against a lab's checks. */
export function gradeLab(lab, book, R, vars = {}) {
  const items = [];
  const ok = (key, v = {}) => items.push({ ok: true, key, vars: v });
  const bad = (key, v = {}) => items.push({ ok: false, key, vars: v });
  const expected = labExpected(lab, R, vars);
  const named = (n) => {
    const ref = book.names.get(n.toLowerCase()); if (!ref) return null;
    const m = /^(?:'?([^'!]+)'?!)?\$?([A-Z]+)\$?(\d+)/i.exec(ref.replace(/^=/, '')); if (!m) return null;
    const sh = m[1] ? book.sheetByName(m[1]) : book.sheets[0];
    return sh ? { sheet: sh, cell: sh.cells.get(`${m[2].toUpperCase()}${m[3]}`) || null } : null;
  };
  const sheetOf = (chk) => (chk.sheet ? book.sheetByName(chk.sheet) : book.sheets[0]) || book.sheets[0];
  let uploaded = null;
  for (const chk of lab.checks) {
    const s = sheetOf(chk);
    const label = fillText(chk.label || '', R, vars);
    switch (chk.type) {
      case 'validation': {
        const dv = s?.validations.find((v) => v.type === 'list' && covers(v.sqref, chk.range));
        if (!dv) { bad('lab.validation', { range: chk.range, label }); break; }
        if (chk.list) {
          const raw = dv.formula.replace(/^"|"$/g, '');
          const items2 = raw.includes(',') && !/!|\$|^[A-Z]+\d/i.test(raw) ? raw.split(',').map((x) => x.trim().toLowerCase()) : null;
          if (items2 && !chk.list.every((x) => items2.includes(fillText(x, R, vars).toLowerCase()))) { bad('lab.validationList', { list: chk.list.join(', '), label }); break; }
        }
        ok('lab.validationOk', { range: chk.range, label });
        break;
      }
      case 'conditional': {
        const cf = s?.conditional.find((c) => overlaps(c.sqref, chk.range) && c.rules.length);
        if (cf) ok('lab.conditionalOk', { range: chk.range, label }); else bad('lab.conditional', { range: chk.range, label });
        break;
      }
      case 'named': {
        const hit = named(chk.name);
        const noValue = (x) => x === null || x === undefined || x === '';
        if (!hit || !hit.cell || (noValue(hit.cell.v) && !hit.cell.f)) { bad('lab.namedEmpty', { name: chk.name, label }); break; }
        const want = expected[chk.name.toLowerCase()];
        let got = hit.cell.v;
        if (noValue(got) && hit.cell.f) {
          const uw = (uploaded ||= uploadedWorkbook(book, R));
          const [a1] = [...hit.sheet.cells.entries()].find(([, c]) => c === hit.cell) || [];
          got = a1 ? uw.value(hit.sheet.name, a1) : null;
        }
        if (typeof want === 'number' && typeof got === 'string') { const n = Number(got.replace(/[^0-9.-]/g, '')); if (!Number.isNaN(n)) got = n; }
        if (!sameValue(got, want, chk.tol ?? 0.01)) { bad('lab.namedWrong', { name: chk.name, label, got: String(got), want: E.formatValue(want, chk.fmt ? { type: chk.fmt } : null, R) }); break; }
        if (chk.formula && !hit.cell.f) { bad('lab.namedFormula', { name: chk.name, label }); break; }
        if (chk.uses && hit.cell.f && !chk.uses.some((fn) => hit.cell.f.toUpperCase().includes(fn))) { bad('lab.namedUses', { name: chk.name, label, fn: chk.uses.join(' or ') }); break; }
        ok('lab.namedOk', { name: chk.name, label });
        break;
      }
      case 'pivot': {
        const pivots = book.sheets.flatMap((x) => x.pivots);
        if (!pivots.length) { bad('lab.pivotMissing', { label }); break; }
        const low = (a) => a.map((x) => String(x).toLowerCase());
        const pv = pivots.find((p) => (chk.rows || []).every((r) => low(p.rows).includes(fillText(r, R, vars).toLowerCase())) && (chk.values || []).every((v) => low(p.values.map((x) => x.field)).includes(fillText(v, R, vars).toLowerCase())));
        if (pv) ok('lab.pivotOk', { label }); else bad('lab.pivotFields', { rows: (chk.rows || []).join(', '), values: (chk.values || []).join(', '), label });
        break;
      }
      case 'pivotGrouped': if (book.sheets.some((x) => x.pivots.some((p) => p.grouped))) ok('lab.groupOk', { label }); else bad('lab.group', { label }); break;
      case 'pivotShowAs': if (book.sheets.some((x) => x.pivots.some((p) => p.values.some((v) => v.showAs !== 'normal')))) ok('lab.showAsOk', { label }); else bad('lab.showAs', { label }); break;
      case 'slicer': if (book.slicers > 0) ok('lab.slicerOk', { label }); else bad('lab.slicer', { label }); break;
      case 'combo': {
        const ch = book.sheets.flatMap((x) => x.charts).find((c) => c.kinds.includes('barChart') && c.kinds.includes('lineChart'));
        if (ch) ok('lab.comboOk', { label }); else bad('lab.combo', { label });
        break;
      }
      case 'secondaryAxis': if (book.sheets.some((x) => x.charts.some((c) => c.secondary))) ok('lab.secondaryOk', { label }); else bad('lab.secondary', { label }); break;
      case 'sparklines': {
        const n = book.sheets.reduce((k, x) => k + x.sparklines.length, 0);
        if (n >= (chk.min || 1)) ok('lab.sparkOk', { label, n }); else bad('lab.spark', { label, min: chk.min || 1 });
        break;
      }
      case 'unique': {
        const g = E.parseRange(chk.range); const seen = new Map(); let rows = 0; let dup = null;
        for (let r = g.r1; r <= g.r2 + 200; r++) {
          const key = []; let empty = true;
          for (let c = g.c1; c <= g.c2; c++) { const v = s.cells.get(E.addr(r, c))?.v; if (v !== null && v !== undefined && v !== '') empty = false; key.push(String(v ?? '').trim().toLowerCase()); }
          if (empty) { if (r > g.r2) break; continue; }
          rows++; const k = key.join('|'); if (seen.has(k) && !dup) dup = E.addr(r, g.c1); seen.set(k, true);
        }
        if (dup) bad('lab.duplicates', { cell: dup, label });
        else if (chk.rows && rows !== chk.rows) bad('lab.rowCount', { got: rows, want: chk.rows, label });
        else ok('lab.uniqueOk', { label, n: rows });
        break;
      }
      case 'column': {
        // Values typed or flash-filled into a column, compared with what a reference formula gives on the same row of the uploaded file.
        const uw = (uploaded ||= uploadedWorkbook(book, R)); const sh = uw.sheet(s.name);
        const g = E.parseRange(chk.range); let wrong = null;
        for (let r = g.r1; r <= g.r2 && !wrong; r++) {
          const got = s.cells.get(E.addr(r, g.c1))?.v;
          const keep = sh.get(r, g.c1);
          sh.setInput(r, g.c1, E.shiftFormula(fillText(chk.solution, R, vars), r - g.r1, 0)); uw.recalc();
          const want = uw.cellValue(sh, r, g.c1);
          if (!sameValue(got ?? '', want)) wrong = { cell: E.addr(r, g.c1), got: String(got ?? ''), want: E.isErr(want) ? want.code : String(want) };
          if (keep?.input !== undefined) sh.setInput(r, g.c1, keep.input); else sh.setValue(r, g.c1, null);
        }
        if (wrong) bad('lab.column', { ...wrong, label }); else ok('lab.columnOk', { range: chk.range, label });
        break;
      }
      case 'frozen': if (s?.frozen) ok('g.frozenOk', {}); else bad('g.frozen', {}); break;
      case 'dataTable': {
        const dts = book.sheets.flatMap((x) => x.dataTables);
        if (dts.length && (!chk.twoWay || dts.some((d) => d.twoWay))) ok('lab.dataTableOk', { label }); else bad('lab.dataTable', { label });
        break;
      }
      case 'scenarios': { const n = book.sheets.reduce((k, x) => k + x.scenarios.length, 0); if (n >= (chk.min || 2)) ok('lab.scenariosOk', { label, n }); else bad('lab.scenarios', { label, min: chk.min || 2 }); break; }
      case 'solver': if (book.names.has('solver_opt') || book.names.has('solver_adj')) ok('lab.solverOk', { label }); else bad('lab.solver', { label }); break;
      case 'query': { const n = book.connections.filter((c) => c.mashup).length; if (n >= (chk.min || 1)) ok('lab.queryOk', { label, n }); else bad('lab.query', { label, min: chk.min || 1 }); break; }
      case 'tableShape': {
        const tables = book.sheets.flatMap((x) => x.tables);
        const low = (a) => a.map((x) => String(x).trim().toLowerCase());
        const hit = tables.find((tb) => chk.headers.every((hd) => low(tb.columns || []).includes(hd.toLowerCase())));
        if (!hit) { bad('lab.tableShape', { label, headers: chk.headers.join(', ') }); break; }
        const g = E.parseRange(String(hit.ref || '').replace(/\$/g, ''));
        const rows = g ? g.r2 - g.r1 : 0;
        if (chk.rows && rows !== chk.rows) bad('lab.tableRows', { label, got: rows, want: chk.rows }); else ok('lab.tableShapeOk', { label, n: rows });
        break;
      }
      case 'relationships': if (book.relationships.length >= (chk.min || 1)) ok('lab.relationshipsOk', { label, n: book.relationships.length }); else bad('lab.relationships', { label, min: chk.min || 1, n: book.relationships.length }); break;
      case 'measure': if (book.measures.some((m) => !m.implicit)) ok('lab.measureOk', { label, name: book.measures.find((m) => !m.implicit).name }); else bad('lab.measure', { label }); break;
      case 'sortedCol': {
        // Numbers in one column of the uploaded file, in order (what a recorded sort macro leaves behind).
        const g = E.parseRange(chk.range); const col = E.colIndex(chk.col); let prev = null; let wrong = null; let n = 0;
        for (let r = g.r1; r <= g.r2 && !wrong; r++) {
          const v = s?.cells.get(E.addr(r, col))?.v; if (typeof v !== 'number') continue; n++;
          if (prev !== null && (chk.order === 'desc' ? v > prev : v < prev)) wrong = E.addr(r, col);
          prev = v;
        }
        if (!wrong && n > 1) ok('lab.sortedOk', { label, col: chk.colName || chk.col }); else bad('lab.sorted', { label, col: chk.colName || chk.col, order: chk.order || 'asc' });
        break;
      }
      case 'vba': if (book.vba && book.vba.length) ok('lab.vbaOk', { label, n: book.vba.length }); else bad(book.vba ? 'lab.vbaEmpty' : 'lab.vba', { label }); break;
      default: break;
    }
  }
  return { pass: items.length > 0 && items.every((i) => i.ok), items };
}

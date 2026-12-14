/* Practice grid (grid.js): the spreadsheet UI. Uses engine.js for all maths.
 * Keyboard: arrows, Enter/Shift+Enter, Tab/Shift+Tab, F2, Esc, Delete, F4, Ctrl/Cmd+C/V/Z/D/R, Alt+= (AutoSum).
 */
import * as E from './engine.js';
import { t } from './strings.js';
import { applyFilter, displayText } from './grader.js';

let uidSeq = 0;
const DEF_W = 104;
const HEAD_H = 28;
const RH_W = 46;
const coarse = () => matchMedia('(pointer: coarse)').matches;
const rowH = () => (coarse() ? 38 : 30);
const sleep = (ms, sig) => new Promise((res) => { if (sig?.instant) return res(); const id = setTimeout(res, ms); if (sig) sig.timers.push(() => { clearTimeout(id); res(); }); });
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

function h(tag, attrs = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v === null || v === undefined || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'text') el.textContent = v;
    else if (k === 'html') el.innerHTML = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const kid of kids.flat()) if (kid !== null && kid !== undefined && kid !== false) el.append(kid.nodeType ? kid : document.createTextNode(kid));
  return el;
}

const ICON = {
  undo: '<path d="M9 14 4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 0 12h-3"/>',
  sigma: '<path d="M18 7V4H6l6 8-6 8h12v-3"/>',
  dollar: '<path d="M12 2v20"/><path d="M17 6H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/>',
  down: '<rect x="4" y="3" width="16" height="6" rx="1.5"/><path d="M12 11v9"/><path d="m8 16 4 4 4-4"/>',
  right: '<rect x="3" y="4" width="6" height="16" rx="1.5"/><path d="M11 12h9"/><path d="m16 8 4 4-4 4"/>',
  fx: '<path d="M9 3c-2 0-3 1-3 3v15"/><path d="M3 9h7"/><path d="m13 11 7 8"/><path d="m20 11-7 8"/>',
  freeze: '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18"/><path d="M8 3v6M16 3v6"/>',
  chart: '<path d="M4 20V10"/><path d="M10 20V4"/><path d="M16 20v-7"/><path d="M22 20H2"/>',
  table: '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 9h18M3 14h18M9 9v11"/>',
  caret: '<path d="m6 9 6 6 6-6"/>',
  tag: '<path d="M3 12V4a1 1 0 0 1 1-1h8l9 9-9 9Z"/><circle cx="7.5" cy="7.5" r="1.5"/>',
  close: '<path d="M18 6 6 18M6 6l12 12"/>',
  check: '<path d="M20 6 9 17l-5-5"/>',
};
const icon = (name) => `<svg viewBox="0 0 24 24" aria-hidden="true" class="ic"><g fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${ICON[name]}</g></svg>`;

const POINTABLE = /[=(,+\-*/^&<>:%]\s*$/;
const DEFAULT_DEC = { number: 2, currency: 2, percent: 0 };

export class Grid {
  /**
   * opts: { wb, start, mode: 'task'|'demo', onChange, reduced: () => bool, os: 'win'|'mac', tools: { chart, freeze }, label, region }
   */
  constructor(host, opts) {
    this.host = host; this.o = opts; this.wb = opts.wb; this.sheetIdx = 0;
    this.uid = 'g' + (++uidSeq);
    this.edit = null; this.undo = []; this.clip = null; this.locked = opts.mode === 'demo';
    this.flags = []; this.evalState = null; this.chartObj = null; this.cleanup = [];
    this.build();
    this.renderSheet();
    const p = E.parseAddr(opts.start || 'A1') || { r: 0, c: 0 };
    this.select(p.r, p.c);
    // Once the grid has a size on screen, add filler columns and bring the starting cell into view.
    requestAnimationFrame(() => { if (!this.root.isConnected) return; const n = this.nCols; this.layout(); if (this.nCols !== n) { this.renderSheet(); this.afterSelect(); } else this.scrollTo(this.sel.r, this.sel.c); });
  }

  get sheet() { return this.wb.sheets[this.sheetIdx]; }
  get region() { return this.wb.region; }
  get reduced() { return this.o.reduced ? this.o.reduced() : false; }
  key(k) { return this.o.os === 'mac' ? k.replace('Ctrl', 'Cmd') : k; }

  /* ================================================================ DOM */
  build() {
    const tools = this.o.tools || {};
    const R = this.region;
    const btn = (name, label, fn, extra = {}) => h('button', { type: 'button', class: 'gt-btn', 'aria-label': label, title: label, onclick: fn, ...extra, html: icon(name) + `<span class="gt-btn-label">${esc(extra.short || label)}</span>` });
    this.fmtButtons = {};
    const fmtBtn = (type, glyph) => {
      const b = h('button', { type: 'button', class: 'gt-seg', 'aria-pressed': 'false', title: t(`grid.fmt.${type}`), 'aria-label': t(`grid.fmt.${type}`), onclick: () => this.applyFormat(type) }, glyph);
      this.fmtButtons[type] = b; return b;
    };
    this.toolbar = h('div', { class: 'gt-toolbar', role: 'toolbar', 'aria-label': t('grid.toolbar') },
      btn('undo', t('grid.undo'), () => this.doUndo(), { short: '' }),
      h('span', { class: 'gt-sep' }),
      btn('sigma', t('grid.autosum'), () => this.autoSum()),
      btn('dollar', t('grid.dollar'), () => this.toggleDollar(), { short: '$ F4' }),
      btn('down', t('grid.fillDown'), () => this.fillDown()),
      btn('right', t('grid.fillRight'), () => this.fillRight()),
      h('span', { class: 'gt-sep' }),
      h('div', { class: 'gt-segs', role: 'group', 'aria-label': t('grid.formats') },
        fmtBtn('general', 'Abc'), fmtBtn('number', '1,234'), fmtBtn('currency', R.currency), fmtBtn('percent', '%'), fmtBtn('date', 'Date')),
      h('button', { type: 'button', class: 'gt-btn gt-dec', title: t('grid.decLess'), 'aria-label': t('grid.decLess'), onclick: () => this.bumpDecimals(-1) }, '.0←'),
      h('button', { type: 'button', class: 'gt-btn gt-dec', title: t('grid.decMore'), 'aria-label': t('grid.decMore'), onclick: () => this.bumpDecimals(1) }, '.00→'),
      h('span', { class: 'gt-sep' }),
      (this.freezeBtn = btn('freeze', t('grid.freeze'), () => this.toggleFreeze(), { 'aria-pressed': 'false' })),
      tools.table ? btn('table', t('grid.table'), () => this.makeTable(), { short: t('grid.tableShort') }) : null,
      tools.names ? (this.nameBtn = btn('tag', t('grid.defineName'), () => this.openNamePanel(), { short: t('grid.defineNameShort') })) : null,
      tools.chart ? (this.chartBtn = btn('chart', t('grid.chart'), () => this.openChartPanel())) : null,
      btn('fx', t('grid.evaluate'), () => this.openEvaluate()),
    );
    if (this.locked) this.toolbar.classList.add('is-locked');

    this.nameBox = h('input', { class: 'gt-name', 'aria-label': t('grid.nameBox'), spellcheck: 'false', autocomplete: 'off' });
    this.nameBox.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { this.nameBoxEnter(this.nameBox.value.trim()); e.preventDefault(); }
      if (e.key === 'Escape') { this.updateBars(); this.focus(); }
    });
    this.barInput = h('input', { class: 'gt-input', 'aria-label': t('grid.formulaBar'), spellcheck: 'false', autocomplete: 'off', autocapitalize: 'off' });
    this.barMirror = h('div', { class: 'gt-mirror', 'aria-hidden': 'true' });
    this.fbar = h('div', { class: 'gt-fbar' }, this.nameBox, h('span', { class: 'gt-fx', 'aria-hidden': 'true' }, 'fx'), h('div', { class: 'gt-field' }, this.barMirror, this.barInput));

    this.table = h('div', { class: 'gt-table', role: 'grid', tabindex: '0', 'aria-label': this.o.label || t('grid.label'), 'aria-multiselectable': 'true' });
    this.layer = h('div', { class: 'gt-layer', 'aria-hidden': 'true' });
    this.selBox = h('div', { class: 'gt-sel' });
    this.activeBox = h('div', { class: 'gt-active' });
    this.handle = h('div', { class: 'gt-handle' });
    this.layer.append(this.selBox, this.activeBox, this.handle);
    this.cellInput = h('input', { class: 'gt-input', spellcheck: 'false', autocomplete: 'off', autocapitalize: 'off', 'aria-label': t('grid.formulaBar') });
    this.cellMirror = h('div', { class: 'gt-mirror', 'aria-hidden': 'true' });
    this.editor = h('div', { class: 'gt-editor', hidden: true }, this.cellMirror, this.cellInput);
    this.canvas = h('div', { class: 'gt-canvas' }, this.table, this.layer, this.editor);
    this.viewport = h('div', { class: 'gt-viewport' }, this.canvas);
    this.tabs = h('div', { class: 'gt-tabs', role: 'tablist', 'aria-label': t('grid.sheetTabs') });
    this.live = h('div', { class: 'visually-hidden', 'aria-live': 'polite' });
    this.toast = h('div', { class: 'gt-toast', role: 'status' });
    this.caption = h('div', { class: 'gt-caption', 'aria-live': 'polite', hidden: true });
    this.evalPanel = h('div', { class: 'gt-eval', hidden: true, role: 'region', 'aria-label': t('eval.title') });
    this.chartCard = h('div', { class: 'gt-chartcard', hidden: true });
    this.root = h('div', { class: 'gt' + (this.locked ? ' is-demo' : '') }, this.caption, this.toolbar, this.fbar, h('div', { class: 'gt-frame' }, this.viewport, this.toast), this.tabs, this.evalPanel, this.chartCard, this.live);
    this.host.append(this.root);
    this.bind();
  }

  /** Name box: a cell or range jumps there; a new name names the selection, as in Excel. */
  nameBoxEnter(text) {
    const g = /^\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?$/.test(text) ? E.parseRange(text.toUpperCase().replace(/\$/g, '')) : null;
    if (g) { this.selectRange(g); this.focus(); return; }
    const existing = this.wb.names.get(text.toUpperCase());
    if (existing) { const i = this.wb.sheets.findIndex((x) => x.name === existing.sheet); if (i >= 0 && i !== this.sheetIdx) { this.sheetIdx = i; this.renderSheet(); } this.selectRange(existing); this.focus(); return; }
    if (!/^[A-Za-z_\\][A-Za-z0-9_.]*$/.test(text) || /^(TRUE|FALSE)$/i.test(text) || this.locked) { this.say(t('grid.badName')); this.updateBars(); return; }
    const before = this.snapshot();
    const { r1, c1, r2, c2 } = this.sel;
    this.wb.defineName(text, this.sheet.name, { r1, c1, r2, c2 });
    this.wb.recalc(); this.pushUndo(before); this.refresh(); this.focus();
    this.say(t('grid.named', { name: text, range: E.rangeText(this.sel) }));
    this.changed();
  }

  /** Ctrl+T: turn the block of data around the selection into a Table with a header row. */
  makeTable() {
    if (this.locked) return;
    this.commitEdit();
    if (this.wb.tableAt(this.sheet, this.sel.r, this.sel.c)) { this.say(t('grid.tableExists')); return; }
    const keep = this.sel; this.selectRegion(); const g = { r1: this.sel.r1, c1: this.sel.c1, r2: this.sel.r2, c2: this.sel.c2 };
    if (g.r1 === g.r2) { this.selectRange(keep); this.say(t('grid.tableNeedsData')); return; }
    const before = this.snapshot();
    const tb = this.wb.addTable(this.sheet, g);
    this.sheet.filter = { ...g, criteria: {} };
    this.pushUndo(before); this.renderSheet(); this.selectRange(keep);
    this.say(t('grid.tableMade', { name: tb.name, range: E.rangeText(g) }));
    this.changed();
  }
  /** Tables grow when you type right below them or right beside their header, and fill calculated columns. */
  growTable(r, c) {
    const s = this.sheet;
    for (const tb of this.wb.tables) {
      if (tb.sheet !== s.name) continue;
      if (r === tb.r2 + 1 && c >= tb.c1 && c <= tb.c2) {
        tb.r2 = r;
        for (let cc = tb.c1; cc <= tb.c2; cc++) {
          const above = s.get(r - 1, cc);
          if (cc !== c && above?.kind === 'formula' && !s.get(r, cc)?.input) { s.setInput(r, cc, E.shiftFormula(above.f, 1, 0)); s.cell(r, cc).fmt = above.fmt ? { ...above.fmt } : null; }
        }
      } else if (r === tb.r1 && c === tb.c2 + 1) tb.c2 = c;
      else if (r > tb.r1 && r <= tb.r2 && c >= tb.c1 && c <= tb.c2) {
        // Calculated column: a formula typed into an empty table column fills the whole column.
        const cl = s.get(r, c);
        if (cl?.kind === 'formula') {
          let empty = true;
          for (let rr = tb.r1 + 1; rr <= tb.r2; rr++) if (rr !== r && s.get(rr, c)?.input) { empty = false; break; }
          if (empty) for (let rr = tb.r1 + 1; rr <= tb.r2; rr++) if (rr !== r) { s.setInput(rr, c, E.shiftFormula(cl.f, rr - r, 0)); s.cell(rr, c).fmt = cl.fmt ? { ...cl.fmt } : null; }
        }
      } else continue;
      if (s.filter && s.filter.r1 === tb.r1 && s.filter.c1 === tb.c1) Object.assign(s.filter, { r2: tb.r2, c2: tb.c2 });
      return true;
    }
    return false;
  }
  /** Structured reference text for a pointed range inside the edited cell's table. */
  structRefFor(g) {
    const e = this.edit; if (!e) return null;
    const tb = this.wb.tableAt(this.sheet, e.r, e.c);
    if (!tb || g.c1 !== g.c2 || g.c1 < tb.c1 || g.c1 > tb.c2) return null;
    const head = String(this.sheet.get(tb.r1, g.c1)?.v ?? '');
    if (!head) return null;
    const plain = /^[A-Za-z0-9_ ]+$/.test(head) && !/ /.test(head);
    if (g.r1 === g.r2 && g.r1 === e.r && e.r > tb.r1) return plain ? `[@${head}]` : `[@[${head}]]`;
    if (g.r1 === tb.r1 + 1 && g.r2 === tb.r2) return `${tb.name}[${head}]`;
    return null;
  }

  /* ================================================================ Layout */
  colW(c) { return this.sheet.colWidths[c] || DEF_W; }
  layout() {
    const s = this.sheet; const ext = s.extent();
    this.nRows = Math.max(s.rows, ext.rows); this.nCols = Math.max(s.cols, ext.cols);
    this.rh = rowH();
    this.colX = [RH_W];
    for (let c = 0; c < this.nCols; c++) this.colX.push(this.colX[c] + this.colW(c));
    // Show extra empty columns so the grid fills the frame, as a real sheet does.
    const want = this.viewport.clientWidth || this.host.clientWidth || 0;
    while (this.colX[this.nCols] < want && this.nCols < 26) { this.colX.push(this.colX[this.nCols] + this.colW(this.nCols)); this.nCols++; }
    this.rowY = [HEAD_H];
    for (let r = 0; r < this.nRows; r++) this.rowY.push(this.rowY[r] + (s.hidden.has(r) ? 0 : this.rh));
    this.canvas.style.width = this.colX[this.nCols] + 'px';
    this.canvas.style.height = this.rowY[this.nRows] + 'px';
    this.table.style.setProperty('--cols', `${RH_W}px ${Array.from({ length: this.nCols }, (_, c) => this.colW(c) + 'px').join(' ')}`);
    this.table.style.setProperty('--rh', this.rh + 'px');
  }
  rect(r1, c1, r2 = r1, c2 = c1) {
    return { x: this.colX[c1], y: this.rowY[r1], w: this.colX[c2 + 1] - this.colX[c1], h: this.rowY[r2 + 1] - this.rowY[r1] };
  }
  place(el, rc) { el.style.transform = `translate(${rc.x}px, ${rc.y}px)`; el.style.width = rc.w + 'px'; el.style.height = rc.h + 'px'; }
  cellAt(x, y) {
    const vr = this.canvas.getBoundingClientRect();
    const px = x - vr.left; const py = y - vr.top;
    let c = this.colX.findIndex((v, i) => i > 0 && px < v) - 1; if (c < 0) c = px < RH_W ? 0 : this.nCols - 1;
    let r = this.rowY.findIndex((v, i) => i > 0 && py < v && !this.sheet.hidden.has(i - 1)) - 1; if (r < 0) r = py < HEAD_H ? 0 : this.nRows - 1;
    return { r: Math.max(0, Math.min(this.nRows - 1, r)), c: Math.max(0, Math.min(this.nCols - 1, c)) };
  }

  /* ================================================================ Rendering */
  cellId(r, c) { return `${this.uid}-${r}-${c}`; }
  renderSheet() {
    this.layout();
    const s = this.sheet;
    const frag = document.createDocumentFragment();
    const head = h('div', { class: 'gt-row gt-head', role: 'row' }, h('div', { class: 'gt-corner', role: 'columnheader', 'aria-label': ' ' }));
    for (let c = 0; c < this.nCols; c++) head.append(h('div', { class: 'gt-ch', role: 'columnheader' }, E.colName(c)));
    frag.append(head);
    this.cells = [];
    for (let r = 0; r < this.nRows; r++) {
      const row = h('div', { class: 'gt-row' + (s.hidden.has(r) ? ' is-hidden' : '') + (s.frozen && r === 0 ? ' is-frozen' : ''), role: 'row', 'aria-rowindex': r + 2 });
      row.append(h('div', { class: 'gt-rh', role: 'rowheader' }, String(r + 1)));
      const line = [];
      for (let c = 0; c < this.nCols; c++) {
        const el = h('div', { class: 'gt-cell', role: 'gridcell', id: this.cellId(r, c), 'aria-colindex': c + 2 });
        el.append(h('span', { class: 'gt-v' }));
        line.push(el); row.append(el);
      }
      this.cells.push(line); frag.append(row);
    }
    this.table.replaceChildren(frag);
    this.prevSelEls = [];
    this.table.classList.toggle('is-frozen', !!s.frozen);
    this.freezeBtn.setAttribute('aria-pressed', String(!!s.frozen));
    this.freezeBtn.querySelector('.gt-btn-label').textContent = s.frozen ? t('grid.unfreeze') : t('grid.freeze');
    this.renderTabs();
    this.refresh(false);
    this.renderChart();
  }
  renderTabs() {
    this.tabs.hidden = this.wb.sheets.length < 2;
    this.tabs.replaceChildren(...this.wb.sheets.map((s, i) => h('button', {
      type: 'button', role: 'tab', class: 'gt-tab', 'aria-selected': String(i === this.sheetIdx),
      onclick: () => { this.commitEdit(); this.sheetIdx = i; this.renderSheet(); this.select(0, 0); },
    }, s.name)));
  }
  /** Update every cell's text and classes after a recalculation. */
  refresh(animate = true) {
    const s = this.sheet; const R = this.region;
    // A spill can reach past the drawn rows and columns: draw more.
    if (this.wb.dynamic) { const ext = s.extent(); if (ext.rows > this.nRows || ext.cols > this.nCols) { this.renderSheet(); return; } }
    const roll = animate && !this.reduced;
    const filterRow = s.filter ? s.filter.r1 : -1;
    const tables = this.wb.tables.filter((x) => x.sheet === s.name);
    for (let r = 0; r < this.nRows; r++) {
      for (let c = 0; c < this.nCols; c++) {
        const el = this.cells[r][c];
        const cl = s.get(r, c);
        const spilled = this.wb.dynamic && (!cl || cl.kind === 'empty') ? this.wb.spillAt(s, r, c) : null;
        const v = cl || spilled ? this.wb.cellValue(s, r, c) : null;
        const ownFmt = cl?.fmt && cl.fmt.type !== 'general' ? cl.fmt : null;
        const text = cl && cl.kind !== 'empty' ? E.formatValue(v, cl.fmt, R) : spilled ? E.formatValue(v, ownFmt || s.get(spilled.anchor.r, spilled.anchor.c)?.fmt, R) : '';
        const span = el.firstChild;
        const kind = v === null || text === '' ? '' : E.isErr(v) ? 'e' : typeof v === 'number' ? 'n' : typeof v === 'boolean' ? 'b' : 't';
        const tb = tables.find((x) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2);
        el.className = 'gt-cell' + (kind ? ' ' + kind : '') + (cl?.ro ? ' ro' : '') + (cl?.ans ? ' ans' : '') + (cl?.kind === 'formula' ? ' f' : '') + (spilled ? ' sp' : '') + (tb ? (r === tb.r1 ? ' tb-h' : (r - tb.r1) % 2 ? ' tb' : ' tb tb-alt') : '');
        if (kind === 't' && c + 1 < this.nCols) { const nx = s.get(r, c + 1); if ((!nx || nx.kind === 'empty') && !(this.wb.dynamic && this.wb.spillAt(s, r, c + 1))) el.classList.add('ov'); }
        if (span.textContent !== text) {
          span.textContent = text;
          if (roll && text) { span.classList.remove('roll'); void span.offsetWidth; span.classList.add('roll'); }
        }
        el.setAttribute('aria-readonly', String(!!cl?.ro || this.locked));
        if (r === filterRow && c >= s.filter.c1 && c <= s.filter.c2) this.addFilterButton(el, c);
        else { const fb = el.querySelector('.gt-fbtn'); if (fb) fb.remove(); }
      }
    }
    this.drawSpills(roll);
    this.updateBars();
    this.drawSelection();
    if (this.wb.circular.size) this.say(t('grid.circular', { cells: [...this.wb.circular].map((k) => k.split('!')[1]).join(', ') }), 'warn');
  }
  /** A thin outline around each spill range; a new spill unfolds from its formula cell. */
  drawSpills(roll) {
    this.layer.querySelectorAll('.gt-spill').forEach((n) => n.remove());
    const prev = this.spillSig || new Map(); const next = new Map();
    if (!this.wb.dynamic) { this.spillSig = next; return; }
    for (const [k, sp] of this.sheet.spills) {
      if (sp.r2 >= this.nRows || sp.c2 >= this.nCols) continue;
      const sig = `${this.sheet.name}:${k}:${sp.r2}:${sp.c2}`; next.set(sig, true);
      const box = h('div', { class: 'gt-spill', 'aria-hidden': 'true' });
      const rc = this.rect(sp.r1, sp.c1, sp.r2, sp.c2);
      this.place(box, rc); this.layer.append(box);
      if (roll && !prev.has(sig)) {
        const cw = this.colX[sp.c1 + 1] - this.colX[sp.c1]; const ch = this.rowY[sp.r1 + 1] - this.rowY[sp.r1];
        box.animate([{ clipPath: `inset(0 ${rc.w - cw}px ${rc.h - ch}px 0)` }, { clipPath: 'inset(0 0 0 0)' }], { duration: 420, easing: 'cubic-bezier(0.2, 0, 0, 1)' });
        for (let r = sp.r1; r <= sp.r2; r++) for (let c = sp.c1; c <= sp.c2; c++) {
          if (r === sp.r1 && c === sp.c1) continue;
          const span = this.cells[r]?.[c]?.firstChild; if (!span) continue;
          span.animate([{ opacity: 0, transform: 'translateY(-6px)' }, { opacity: 1, transform: 'none' }], { duration: 260, delay: Math.min(420, ((r - sp.r1) + (c - sp.c1)) * 32), easing: 'cubic-bezier(0.2, 0, 0, 1)', fill: 'backwards' });
        }
      }
    }
    this.spillSig = next;
  }
  addFilterButton(el, c) {
    let b = el.querySelector('.gt-fbtn');
    const active = this.sheet.filter.criteria[c];
    if (!b) {
      b = h('button', { type: 'button', class: 'gt-fbtn', tabindex: '-1', 'aria-haspopup': 'menu', html: icon('caret') });
      b.addEventListener('pointerdown', (e) => e.stopPropagation());
      b.addEventListener('click', (e) => { e.stopPropagation(); this.openFilterMenu(c, b); });
      el.append(b);
    }
    b.classList.toggle('is-on', !!active);
    b.setAttribute('aria-label', t('grid.filterBtn', { col: displayText(this.wb, this.sheet, this.sheet.filter.r1, c) || E.colName(c) }));
  }

  /* ================================================================ Selection */
  select(r, c, extend = false) {
    if (extend && this.sel) {
      const a = this.anchor || { r: this.sel.r, c: this.sel.c };
      this.sel = { ...this.sel, r1: Math.min(a.r, r), r2: Math.max(a.r, r), c1: Math.min(a.c, c), c2: Math.max(a.c, c), er: r, ec: c };
    } else {
      this.anchor = { r, c };
      this.sel = { r, c, r1: r, c1: c, r2: r, c2: c, er: r, ec: c };
    }
    this.afterSelect();
  }
  selectRange(g) {
    this.anchor = { r: g.r1, c: g.c1 };
    this.sel = { r: g.r1, c: g.c1, r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2, er: g.r2, ec: g.c2 };
    this.afterSelect();
  }
  afterSelect() {
    this.table.setAttribute('aria-activedescendant', this.cellId(this.sel.r, this.sel.c));
    this.drawSelection(); this.updateBars(); this.scrollTo(this.sel.er ?? this.sel.r, this.sel.ec ?? this.sel.c);
    clearTimeout(this.announceT);
    this.announceT = setTimeout(() => {
      const cl = this.sheet.get(this.sel.r, this.sel.c);
      const a1 = E.addr(this.sel.r, this.sel.c);
      const val = cl ? E.formatValue(this.wb.cellValue(this.sheet, this.sel.r, this.sel.c), cl.fmt, this.region) : '';
      this.live.textContent = cl?.kind === 'formula' ? t('grid.cellFormula', { cell: a1, value: val, formula: cl.f }) : t('grid.cellAnnounce', { cell: a1, value: val || '—' });
    }, 250);
    this.o.onSelect?.(this.sel);
  }
  drawSelection() {
    if (!this.sel) return;
    const { r1, c1, r2, c2, r, c } = this.sel;
    const multi = r1 !== r2 || c1 !== c2;
    this.selBox.hidden = !multi;
    if (multi) this.place(this.selBox, this.rect(r1, c1, r2, c2));
    this.place(this.activeBox, this.rect(r, c));
    const br = this.rect(r2, c2);
    this.handle.hidden = this.locked || !!this.edit;
    this.handle.style.transform = `translate(${br.x + br.w - 4}px, ${br.y + br.h - 4}px)`;
    (this.prevSelEls || []).forEach((el) => { el.classList.remove('is-sel'); el.setAttribute('aria-selected', 'false'); });
    const els = [];
    for (let i = r1; i <= r2; i++) for (let j = c1; j <= c2; j++) { const el = this.cells[i]?.[j]; if (el) { el.setAttribute('aria-selected', 'true'); els.push(el); } }
    const act = this.cells[r]?.[c]; if (act) { act.classList.add('is-sel'); if (!els.includes(act)) els.push(act); }
    this.prevSelEls = els;
  }
  scrollTo(r, c) {
    const rc = this.rect(r, c); const vp = this.viewport;
    const top = rc.y - HEAD_H - (this.sheet.frozen ? this.rh : 0);
    if (top < vp.scrollTop) vp.scrollTop = top;
    else if (rc.y + rc.h > vp.scrollTop + vp.clientHeight) vp.scrollTop = rc.y + rc.h - vp.clientHeight;
    if (rc.x - RH_W < vp.scrollLeft) vp.scrollLeft = rc.x - RH_W;
    else if (rc.x + rc.w > vp.scrollLeft + vp.clientWidth) vp.scrollLeft = rc.x + rc.w - vp.clientWidth;
  }
  move(dr, dc, extend = false) {
    const s = this.sheet;
    let r = extend ? this.sel.er : this.sel.r; let c = extend ? this.sel.ec : this.sel.c;
    r = Math.max(0, Math.min(this.nRows - 1, r + dr)); c = Math.max(0, Math.min(this.nCols - 1, c + dc));
    while (s.hidden.has(r) && r > 0 && r < this.nRows - 1) r += dr || 1;
    this.select(r, c, extend);
  }
  updateBars() {
    if (!this.sel) return;
    const { r1, c1, r2, c2, r, c } = this.sel;
    if (document.activeElement !== this.nameBox) this.nameBox.value = r1 === r2 && c1 === c2 ? E.addr(r, c) : `${E.addr(r1, c1)}:${E.addr(r2, c2)}`;
    if (!this.edit) {
      const cl = this.sheet.get(r, c);
      let text = cl?.input || '';
      if (cl && cl.kind === 'value' && typeof cl.v === 'number' && cl.fmt?.type === 'date') text = E.formatDate(cl.v, this.region);
      // A spilled cell shows its formula greyed out, as in Excel: it lives in the first cell.
      const sp = !text && this.wb.dynamic ? this.wb.spillAt(this.sheet, r, c) : null;
      if (sp && (sp.anchor.r !== r || sp.anchor.c !== c)) text = this.sheet.get(sp.anchor.r, sp.anchor.c)?.input || '';
      this.fbar.classList.toggle('is-ghost', !!(sp && (sp.anchor.r !== r || sp.anchor.c !== c)));
      this.barInput.value = text;
      this.paintMirror(this.barMirror, text);
      this.drawRefBoxes(null);
    }
    const fmt = this.sheet.get(r, c)?.fmt?.type || 'general';
    for (const [k, b] of Object.entries(this.fmtButtons)) b.setAttribute('aria-pressed', String(k === fmt));
  }

  /* ================================================================ Editing */
  canEdit(r, c, quiet = false) {
    if (this.locked) return false;
    const cl = this.sheet.get(r, c);
    if (cl?.ro) { if (!quiet) this.say(t('grid.readOnly')); return false; }
    return true;
  }
  beginEdit(mode, initial, origin = 'cell') {
    const { r, c } = this.sel;
    if (!this.canEdit(r, c)) return false;
    const cl = this.sheet.get(r, c);
    let text = initial !== undefined ? initial : cl?.input || '';
    if (initial === undefined && cl?.kind === 'value' && typeof cl.v === 'number' && cl.fmt?.type === 'date') text = E.formatDate(cl.v, this.region);
    this.edit = { r, c, mode, text, origin, point: null };
    this.editor.hidden = false;
    this.handle.hidden = true;
    const rc = this.rect(r, c);
    this.editor.style.transform = `translate(${rc.x}px, ${rc.y}px)`;
    this.editor.style.minWidth = rc.w + 'px'; this.editor.style.height = rc.h + 'px';
    this.setEditText(text, text.length);
    const target = origin === 'bar' ? this.barInput : this.cellInput;
    target.focus({ preventScroll: true });
    target.setSelectionRange(text.length, text.length);
    this.root.classList.add('is-editing');
    return true;
  }
  activeInput() { return document.activeElement === this.barInput ? this.barInput : this.cellInput; }
  setEditText(text, caret) {
    if (!this.edit) return;
    this.edit.text = text;
    this.cellInput.value = text; this.barInput.value = text;
    if (caret !== undefined) { const inp = this.activeInput(); try { inp.setSelectionRange(caret, caret); } catch { /* not focused */ } }
    this.paintMirror(this.cellMirror, text); this.paintMirror(this.barMirror, text);
    this.drawRefBoxes(text);
    this.sizeEditor();
  }
  sizeEditor() {
    const need = Math.max(this.cellMirror.scrollWidth + 18, parseFloat(this.editor.style.minWidth) || 0);
    const max = this.canvas.offsetWidth - this.colX[this.edit.c];
    this.editor.style.width = Math.min(need, Math.max(max, 160)) + 'px';
    this.cellMirror.scrollLeft = this.cellInput.scrollLeft;
    this.barMirror.scrollLeft = this.barInput.scrollLeft;
  }
  /** Colour each reference in the formula text, matching its border on the grid. */
  paintMirror(mirror, text) {
    if (!text || text[0] !== '=') { mirror.textContent = text || ''; mirror.classList.remove('is-formula'); return; }
    mirror.classList.add('is-formula');
    const toks = E.tokenize(text, { tolerant: true });
    const colors = this.refColors(toks);
    let html = ''; let last = 0;
    for (const tk of toks) {
      if (tk.type !== 'ref' && tk.type !== 'range' && tk.type !== 'func' && tk.type !== 'struct') continue;
      html += esc(text.slice(last, tk.start));
      const piece = esc(text.slice(tk.start, tk.end));
      html += tk.type === 'func' ? `<span class="mf">${piece}</span>` : `<span class="mr" style="--rc: var(--ref${colors.get(this.refKey(tk)) % 8})">${piece}</span>`;
      last = tk.end;
    }
    mirror.innerHTML = html + esc(text.slice(last));
  }
  refKey(tk) { if (tk.type === 'struct') return 'S!' + tk.raw.toUpperCase(); return (tk.sheet || '').toUpperCase() + '!' + E.refTokenText({ ...tk, sheetRaw: '' }).replace(/\$/g, ''); }
  refColors(toks) {
    const m = new Map();
    for (const tk of toks) if ((tk.type === 'ref' || tk.type === 'range' || tk.type === 'struct') && !m.has(this.refKey(tk))) m.set(this.refKey(tk), m.size);
    return m;
  }
  /** Coloured borders on the cells a formula points at. */
  drawRefBoxes(text, extra = []) {
    this.layer.querySelectorAll('.gt-ref').forEach((n) => n.remove());
    const boxes = [];
    if (text && text[0] === '=') {
      const toks = E.tokenize(text, { tolerant: true });
      const colors = this.refColors(toks);
      for (const tk of toks) {
        if (tk.type === 'struct') {
          const tb = tk.table ? this.wb.tableByName(tk.table) : this.edit && this.wb.tableAt(this.sheet, this.edit.r, this.edit.c);
          if (!tb || tb.sheet !== this.sheet.name) continue;
          const col = tk.col ? this.wb.tableColumn(tb, tk.col) : -1; if (tk.col && col < 0) continue;
          const row = tk.thisRow && this.edit ? this.edit.r : null;
          boxes.push({ g: { r1: row ?? tb.r1 + 1, r2: row ?? tb.r2, c1: col >= 0 ? col : tb.c1, c2: col >= 0 ? col : tb.c2 }, color: colors.get(this.refKey(tk)) % 8 });
          continue;
        }
        if (tk.type !== 'ref' && tk.type !== 'range') continue;
        if (tk.sheet && tk.sheet.toUpperCase() !== this.sheet.name.toUpperCase()) continue;
        let g = this.tokRange(tk); if (!g) continue;
        if (tk.spill) { const sp = this.sheet.spills.get(this.sheet.key(g.r1, g.c1)); if (sp && sp.r2 < this.nRows && sp.c2 < this.nCols) g = { r1: sp.r1, c1: sp.c1, r2: sp.r2, c2: sp.c2 }; }
        boxes.push({ g, color: colors.get(this.refKey(tk)) % 8, pointing: this.edit?.point && tk.start === this.edit.point.start });
      }
    }
    for (const b of [...boxes, ...extra]) {
      const el = h('div', { class: 'gt-ref' + (b.pointing ? ' is-pointing' : '') + (b.cls ? ' ' + b.cls : '') });
      el.style.setProperty('--rc', `var(--ref${b.color})`);
      this.place(el, this.rect(b.g.r1, b.g.c1, b.g.r2, b.g.c2));
      this.layer.append(el);
    }
  }
  tokRange(tk) {
    const last = { r: this.nRows - 1, c: this.nCols - 1 };
    if (tk.type === 'ref') return tk.a.row < this.nRows && tk.a.col < this.nCols ? { r1: tk.a.row, c1: tk.a.col, r2: tk.a.row, c2: tk.a.col } : null;
    if (tk.kind === 'col') return { r1: 0, r2: last.r, c1: Math.min(tk.a.col, tk.b.col), c2: Math.min(last.c, Math.max(tk.a.col, tk.b.col)) };
    if (tk.kind === 'row') return { c1: 0, c2: last.c, r1: Math.min(tk.a.row, tk.b.row), r2: Math.min(last.r, Math.max(tk.a.row, tk.b.row)) };
    return { r1: Math.min(tk.a.row, tk.b.row), r2: Math.min(last.r, Math.max(tk.a.row, tk.b.row)), c1: Math.min(tk.a.col, tk.b.col), c2: Math.min(last.c, Math.max(tk.a.col, tk.b.col)) };
  }
  canPoint() {
    if (!this.edit || this.edit.text[0] !== '=') return false;
    if (this.edit.point) return true;
    const caret = this.activeInput().selectionStart ?? this.edit.text.length;
    return POINTABLE.test(this.edit.text.slice(0, caret));
  }
  /** Insert or replace the pointed reference (point mode). */
  pointAt(g) {
    const e = this.edit;
    const ref = this.structRefFor(g) || (g.r1 === g.r2 && g.c1 === g.c2 ? E.addr(g.r1, g.c1) : `${E.addr(g.r1, g.c1)}:${E.addr(g.r2, g.c2)}`);
    let start; let end;
    if (e.point) { start = e.point.start; end = e.point.end; } else { start = this.activeInput().selectionStart ?? e.text.length; end = start; }
    const text = e.text.slice(0, start) + ref + e.text.slice(end);
    e.point = { start, end: start + ref.length, g };
    this.setEditText(text, start + ref.length);
  }
  commitEdit(dr = 0, dc = 0) {
    if (!this.edit) return true;
    const { r, c, text } = this.edit;
    const before = this.snapshot();
    try {
      this.sheet.setInput(r, c, text.trim() === '' ? '' : text);
    } catch (err) {
      if (err instanceof E.FormulaError) {
        const near = text.slice(Math.max(1, err.pos), err.pos + 8) || text.slice(-4);
        this.say(`${t('ferr.title')}: ${t('ferr.' + err.code, { near, name: err.detail })}`, 'bad');
        const inp = this.activeInput(); inp.focus(); try { inp.setSelectionRange(err.pos, err.pos); } catch { /* ignore */ }
        return false;
      }
      throw err;
    }
    this.pushUndo(before);
    this.endEdit();
    const grew = this.wb.tables.length && text.trim() !== '' && this.growTable(r, c);
    this.wb.recalc();
    if (grew) this.renderSheet(); else this.refresh();
    if (dr || dc) this.move(dr, dc); else this.afterSelect();
    this.changed();
    return true;
  }
  endEdit() {
    this.edit = null;
    this.editor.hidden = true;
    this.root.classList.remove('is-editing');
    this.drawRefBoxes(null);
    this.focus();
    this.drawSelection();
  }
  cancelEdit() { if (this.edit) { this.endEdit(); this.updateBars(); } }
  focus() { this.table.focus({ preventScroll: true }); }

  toggleDollar() {
    if (!this.edit) { if (!this.beginEdit('edit')) return; }
    const inp = this.activeInput();
    const caret = inp.selectionStart ?? this.edit.text.length;
    const res = E.cycleRefAt(this.edit.text, caret) || E.cycleRefAt(this.edit.text, Math.max(0, caret - 1));
    if (!res) return;
    this.edit.point = null;
    this.setEditText(res.text, res.end);
    inp.focus();
  }

  /* ================================================================ Mutations */
  snapshot() {
    const s = this.sheet;
    return { idx: this.sheetIdx, cells: [...s.cells.values()].map((cl) => ({ r: cl.r, c: cl.c, input: cl.input, fmt: cl.fmt ? { ...cl.fmt } : null })), frozen: s.frozen, filter: s.filter ? JSON.parse(JSON.stringify(s.filter)) : null, charts: this.wb.charts.map((x) => ({ ...x })), tables: this.wb.tables.map((x) => ({ ...x })), names: new Map(this.wb.names) };
  }
  pushUndo(snap) { this.undo.push(snap); if (this.undo.length > 60) this.undo.shift(); }
  doUndo() {
    if (this.locked) return;
    if (this.edit) { this.cancelEdit(); return; }
    const snap = this.undo.pop(); if (!snap) return;
    this.sheetIdx = snap.idx;
    const s = this.sheet;
    const keep = new Set(snap.cells.map((x) => s.key(x.r, x.c)));
    for (const cl of s.cells.values()) if (!keep.has(s.key(cl.r, cl.c))) { s.setInput(cl.r, cl.c, ''); cl.fmt = null; }
    for (const x of snap.cells) { try { s.setInput(x.r, x.c, x.input); } catch { s.setInput(x.r, x.c, ''); } s.cell(x.r, x.c).fmt = x.fmt; }
    s.frozen = snap.frozen; s.filter = snap.filter; this.wb.charts = snap.charts; this.wb.tables = snap.tables; this.wb.names = snap.names;
    this.wb.recalc(); applyFilter(this.wb, s);
    this.renderSheet(); this.afterSelect(); this.changed();
  }
  changed() { this.clearFlags(); this.o.onChange?.(this); }
  clearCells() {
    if (this.locked) return;
    const { r1, c1, r2, c2 } = this.sel; const before = this.snapshot(); let skipped = 0; let did = 0;
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const cl = this.sheet.get(r, c); if (!cl || cl.kind === 'empty') continue;
      if (cl.ro) { skipped++; continue; }
      this.sheet.setInput(r, c, ''); did++;
    }
    if (skipped && !did) { this.say(t('grid.readOnly')); return; }
    this.pushUndo(before); this.wb.recalc(); this.refresh(); this.changed();
  }
  applyFormat(type, decimals) {
    if (this.locked && !this.demoing) return;
    this.commitEdit();
    const { r1, c1, r2, c2 } = this.sel; const before = this.snapshot();
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const cl = this.sheet.cell(r, c);
      cl.fmt = type === 'general' ? null : { type, ...(decimals !== undefined ? { decimals } : cl.fmt?.type === type && cl.fmt.decimals !== undefined ? { decimals: cl.fmt.decimals } : {}) };
    }
    this.pushUndo(before); this.refresh(); this.changed();
  }
  bumpDecimals(d) {
    if (this.locked) return;
    const { r1, c1, r2, c2, r, c } = this.sel; const before = this.snapshot();
    const cur = this.sheet.get(r, c)?.fmt;
    let type = cur?.type || 'number';
    if (type === 'date') return;
    let base = cur?.decimals ?? DEFAULT_DEC[type];
    if (!cur) { const v = this.wb.cellValue(this.sheet, r, c); base = typeof v === 'number' ? (E.generalDisplay(v).split('.')[1] || '').length : 0; type = 'number'; }
    const next = Math.max(0, Math.min(10, base + d));
    for (let rr = r1; rr <= r2; rr++) for (let cc = c1; cc <= c2; cc++) this.sheet.cell(rr, cc).fmt = { type, decimals: next };
    this.pushUndo(before); this.refresh(); this.changed();
  }
  toggleFreeze(on) {
    if (this.locked && !this.demoing) return;
    const before = this.snapshot();
    this.sheet.frozen = on ?? !this.sheet.frozen;
    this.pushUndo(before); this.renderSheet(); this.afterSelect(); this.changed();
  }
  /** Fill handle, Fill down and Fill right all end up here. */
  doFill(src, dst, { animate = true } = {}) {
    const before = this.snapshot();
    const res = this.wb.fill(this.sheet, src, dst);
    if (!res.changed.length && res.skipped.length) { this.say(t('grid.readOnly')); return false; }
    this.pushUndo(before);
    applyFilter(this.wb, this.sheet);
    this.refresh(false);
    if (animate && !this.reduced) {
      res.changed.forEach((x, i) => {
        const span = this.cells[x.r]?.[x.c]?.firstChild; if (!span) return;
        const dist = Math.abs(x.r - src.r2) + Math.abs(x.c - src.c2);
        span.style.animationDelay = Math.min(dist - 1, 10) * 32 + 'ms';
        span.classList.remove('roll'); void span.offsetWidth; span.classList.add('roll');
        setTimeout(() => { span.style.animationDelay = ''; }, 800);
      });
    }
    if (res.skipped.length) this.say(t('grid.skipped', { n: res.skipped.length }));
    this.selectRange({ r1: Math.min(src.r1, dst.r1), c1: Math.min(src.c1, dst.c1), r2: Math.max(src.r2, dst.r2), c2: Math.max(src.c2, dst.c2) });
    this.changed();
    return true;
  }
  /** Last row of the data next to a column (what double-clicking the fill handle uses). */
  dataEnd(r, c) {
    const s = this.sheet;
    const filled = (rr, cc) => { const cl = s.get(rr, cc); return cl && cl.kind !== 'empty'; };
    for (const nc of [c - 1, c + 1, c - 2]) {
      if (nc < 0 || !filled(r, nc) && !filled(r + 1, nc)) continue;
      let end = r; while (end + 1 < this.nRows && filled(end + 1, nc)) end++;
      if (end > r) return end;
    }
    return r;
  }
  fillDown() {
    if (this.locked) return;
    this.commitEdit();
    const { r1, c1, r2, c2 } = this.sel;
    if (r2 > r1) return this.doFill({ r1, c1, r2: r1, c2 }, { r1, c1, r2, c2 });
    const end = this.dataEnd(r1, c1);
    if (end === r1) { this.say(t('grid.nothingToFill')); return false; }
    return this.doFill({ r1, c1, r2: r1, c2 }, { r1, c1, r2: end, c2 });
  }
  fillRight() {
    if (this.locked) return;
    this.commitEdit();
    const { r1, c1, r2, c2 } = this.sel;
    if (c2 > c1) return this.doFill({ r1, c1, r2, c2: c1 }, { r1, c1, r2, c2 });
    const s = this.sheet; let end = c1;
    for (const rr of [r1 - 1, r1 - 2, r1 + 1]) {
      if (rr < 0) continue;
      let e = c1; while (e + 1 < this.nCols && s.get(rr, e + 1) && s.get(rr, e + 1).kind !== 'empty') e++;
      if (e > c1) { end = e; break; }
    }
    if (end === c1) { this.say(t('grid.nothingToFill')); return false; }
    return this.doFill({ r1, c1, r2, c2: c1 }, { r1, c1, r2, c2: end });
  }
  /** AutoSum: guess the block of numbers above (or to the left) and point at it. */
  autoSumRange(r, c) {
    const s = this.sheet;
    const isNum = (rr, cc) => typeof this.wb.cellValue(s, rr, cc) === 'number';
    const filled = (rr, cc) => { const cl = s.get(rr, cc); return cl && cl.kind !== 'empty'; };
    let top = r - 1; while (top >= 0 && filled(top, c)) top--;
    let first = top + 1; while (first < r && !isNum(first, c)) first++;
    if (first < r) return { r1: first, c1: c, r2: r - 1, c2: c };
    let left = c - 1; while (left >= 0 && filled(r, left)) left--;
    let f2 = left + 1; while (f2 < c && !isNum(r, f2)) f2++;
    if (f2 < c) return { r1: r, c1: f2, r2: r, c2: c - 1 };
    return null;
  }
  autoSum() {
    if (this.locked && !this.demoing) return;
    this.commitEdit();
    const { r, c } = this.sel;
    if (!this.canEdit(r, c)) return;
    const g = this.autoSumRange(r, c);
    this.beginEdit('enter', '=SUM(');
    if (g) { this.edit.point = null; this.pointAt(g); }
    this.setEditText(this.edit.text + ')', this.edit.text.length);
    if (g) { this.edit.point = { start: 5, end: this.edit.text.length - 1, g }; this.drawRefBoxes(this.edit.text); }
  }

  /* Copy and paste (inside the grid; plain text also goes to the system clipboard). */
  copy() {
    const { r1, c1, r2, c2 } = this.sel;
    const cells = [];
    for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) { const cl = this.sheet.get(r, c); row.push(cl ? { input: cl.input, kind: cl.kind, f: cl.f, fmt: cl.fmt } : null); } cells.push(row); }
    this.clip = { r1, c1, r2, c2, cells };
    const tsv = cells.map((row, i) => row.map((_, j) => displayText(this.wb, this.sheet, r1 + i, c1 + j)).join('\t')).join('\n');
    navigator.clipboard?.writeText(tsv).catch(() => {});
    this.layer.querySelectorAll('.gt-copy').forEach((n) => n.remove());
    const box = h('div', { class: 'gt-copy' }); this.place(box, this.rect(r1, c1, r2, c2)); this.layer.append(box);
    this.say(t('grid.copied', { range: E.rangeText({ r1, c1, r2, c2 }), key: this.key('Ctrl+V') }));
  }
  paste() {
    if (!this.clip || this.locked) return;
    const { r1: tr, c1: tc } = this.sel;
    const before = this.snapshot(); let skipped = 0;
    const H = this.clip.cells.length; const W = this.clip.cells[0].length;
    const hgt = Math.max(H, this.sel.r2 - this.sel.r1 + 1); const wid = Math.max(W, this.sel.c2 - this.sel.c1 + 1);
    for (let i = 0; i < hgt; i++) for (let j = 0; j < wid; j++) {
      const src = this.clip.cells[i % H][j % W];
      const r = tr + i; const c = tc + j;
      const cl = this.sheet.get(r, c);
      if (cl?.ro) { skipped++; continue; }
      const input = src ? (src.kind === 'formula' ? E.shiftFormula(src.f, r - (this.clip.r1 + (i % H)), c - (this.clip.c1 + (j % W))) : src.input) : '';
      try { this.sheet.setInput(r, c, input); } catch { this.sheet.setInput(r, c, ''); }
      this.sheet.cell(r, c).fmt = src?.fmt ? { ...src.fmt } : null;
    }
    this.pushUndo(before); this.wb.recalc(); this.refresh();
    this.selectRange({ r1: tr, c1: tc, r2: tr + hgt - 1, c2: tc + wid - 1 });
    if (skipped) this.say(t('grid.skipped', { n: skipped }));
    this.changed();
  }

  /* ================================================================ Events */
  bind() {
    const on = (el, ev, fn, opt) => { el.addEventListener(ev, fn, opt); this.cleanup.push(() => el.removeEventListener(ev, fn, opt)); };
    on(this.table, 'keydown', (e) => this.onGridKey(e));
    for (const inp of [this.cellInput, this.barInput]) {
      on(inp, 'keydown', (e) => this.onEditKey(e));
      on(inp, 'input', () => {
        if (!this.edit) return;
        this.edit.point = null;
        this.setEditText(inp.value);
      });
      on(inp, 'scroll', () => { this.cellMirror.scrollLeft = this.cellInput.scrollLeft; this.barMirror.scrollLeft = this.barInput.scrollLeft; });
      on(inp, 'click', () => { if (this.edit) this.edit.point = null; });
    }
    on(this.barInput, 'focus', () => { if (!this.edit && !this.locked) { if (!this.beginEdit('edit', undefined, 'bar')) this.focus(); } });
    for (const inp of [this.cellInput, this.barInput]) {
      on(inp, 'blur', () => {
        // Leaving the editor for somewhere outside the grid commits, as in Excel.
        setTimeout(() => { if (this.edit && !this.root.contains(document.activeElement)) { if (!this.commitEdit()) this.cancelEdit(); } }, 0);
      });
    }
    on(this.viewport, 'mousedown', (e) => { if (this.edit && this.canPoint()) e.preventDefault(); });
    on(this.viewport, 'pointerdown', (e) => this.onPointerDown(e));
    on(this.viewport, 'dblclick', (e) => {
      if (e.target.closest('.gt-handle')) { this.fillDown(); return; }
      const cell = e.target.closest('.gt-cell'); if (!cell) return;
      this.beginEdit('edit');
    });
    on(this.handle, 'pointerdown', (e) => this.onHandleDown(e));
    on(this.table, 'paste', (e) => {
      if (this.clip || this.locked) return;
      const text = e.clipboardData?.getData('text'); if (!text) return;
      e.preventDefault();
      const rows = text.replace(/\r/g, '').split('\n').filter((x, i, a) => x !== '' || i < a.length - 1).map((l) => l.split('\t'));
      this.clip = { r1: 0, c1: 0, r2: rows.length - 1, c2: rows[0].length - 1, cells: rows.map((row) => row.map((v) => ({ input: v, kind: 'value' }))) };
      this.paste(); this.clip = null;
    });
    const ro = new ResizeObserver(() => { if (this.edit) this.sizeEditor(); });
    ro.observe(this.viewport); this.cleanup.push(() => ro.disconnect());
  }

  onGridKey(e) {
    if (this.edit) return;
    const mod = e.ctrlKey || e.metaKey;
    const k = e.key;
    const nav = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (nav[k]) { e.preventDefault(); if (mod) { this.jump(...nav[k], e.shiftKey); } else this.move(...nav[k], e.shiftKey); return; }
    if (k === 'Enter') { e.preventDefault(); this.move(e.shiftKey ? -1 : 1, 0); return; }
    if (k === 'Tab') { e.preventDefault(); this.move(0, e.shiftKey ? -1 : 1); return; }
    if (k === 'F2') { e.preventDefault(); this.beginEdit('edit'); return; }
    if (k === 'F4') { e.preventDefault(); this.toggleDollar(); return; }
    if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); this.clearCells(); return; }
    if (k === 'Escape') { this.layer.querySelectorAll('.gt-copy').forEach((n) => n.remove()); this.clip = null; return; }
    if (e.altKey && (e.code === 'Equal' || k === '=')) { e.preventDefault(); this.autoSum(); return; }
    if (mod && e.shiftKey && (k === 'T' || k === 't')) { e.preventDefault(); this.autoSum(); return; }
    if (mod && !e.altKey) {
      const lk = k.toLowerCase();
      if (lk === 'c') { e.preventDefault(); this.copy(); return; }
      if (lk === 'v' && this.clip) { e.preventDefault(); this.paste(); return; }
      if (lk === 'z') { e.preventDefault(); this.doUndo(); return; }
      if (lk === 'd') { e.preventDefault(); this.fillDown(); return; }
      if (lk === 'r') { e.preventDefault(); this.fillRight(); return; }
      if (lk === 'a') { e.preventDefault(); this.selectRegion(); return; }
      if (lk === 't' && !e.shiftKey && this.o.tools?.table) { e.preventDefault(); this.makeTable(); return; }
      if (lk === 'u' && this.o.os === 'mac') { e.preventDefault(); this.beginEdit('edit'); return; }
      return;
    }
    if (k.length === 1 && !e.altKey) {
      e.preventDefault();
      this.beginEdit('enter', k);
    }
  }
  /** Ctrl+arrow: jump to the edge of the data. */
  jump(dr, dc, extend) {
    const s = this.sheet; const filled = (r, c) => { const cl = s.get(r, c); return cl && cl.kind !== 'empty'; };
    let r = extend ? this.sel.er : this.sel.r; let c = extend ? this.sel.ec : this.sel.c;
    const inside = (rr, cc) => rr >= 0 && cc >= 0 && rr < this.nRows && cc < this.nCols;
    if (inside(r + dr, c + dc) && filled(r, c) && filled(r + dr, c + dc)) { while (inside(r + dr, c + dc) && filled(r + dr, c + dc)) { r += dr; c += dc; } }
    else { r += dr; c += dc; while (inside(r, c) && !filled(r, c) && inside(r + dr, c + dc)) { r += dr; c += dc; } }
    this.select(Math.max(0, Math.min(this.nRows - 1, r)), Math.max(0, Math.min(this.nCols - 1, c)), extend);
  }
  /** Ctrl+A: the block of data around the active cell. */
  selectRegion() {
    const s = this.sheet; const filled = (r, c) => { const cl = s.get(r, c); return cl && cl.kind !== 'empty'; };
    let { r: r1, c: c1 } = this.sel; let r2 = r1; let c2 = c1; let grew = true;
    while (grew) {
      grew = false;
      const any = (rr1, cc1, rr2, cc2) => { for (let r = rr1; r <= rr2; r++) for (let c = cc1; c <= cc2; c++) if (r >= 0 && c >= 0 && r < this.nRows && c < this.nCols && filled(r, c)) return true; return false; };
      if (r1 > 0 && any(r1 - 1, c1 - 1, r1 - 1, c2 + 1)) { r1--; grew = true; }
      if (r2 < this.nRows - 1 && any(r2 + 1, c1 - 1, r2 + 1, c2 + 1)) { r2++; grew = true; }
      if (c1 > 0 && any(r1 - 1, c1 - 1, r2 + 1, c1 - 1)) { c1--; grew = true; }
      if (c2 < this.nCols - 1 && any(r1 - 1, c2 + 1, r2 + 1, c2 + 1)) { c2++; grew = true; }
    }
    this.selectRange({ r1, c1, r2, c2 });
  }
  onEditKey(e) {
    const ed = this.edit; if (!ed) return;
    const k = e.key;
    if (k === 'Enter') { e.preventDefault(); this.commitEdit(e.shiftKey ? -1 : 1, 0); return; }
    if (k === 'Tab') { e.preventDefault(); this.commitEdit(0, e.shiftKey ? -1 : 1); return; }
    if (k === 'Escape') { e.preventDefault(); this.cancelEdit(); return; }
    if (k === 'F4' || ((e.metaKey) && (k === 't' || k === 'T') && !e.shiftKey)) { e.preventDefault(); this.toggleDollar(); return; }
    const nav = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (nav[k] && ed.mode === 'enter') {
      if (this.canPoint()) {
        e.preventDefault();
        const [dr, dc] = nav[k];
        const g = ed.point?.g || { r1: ed.r, c1: ed.c, r2: ed.r, c2: ed.c };
        const anchor = ed.point?.anchor || { r: g.r1, c: g.c1 };
        let cur = ed.point?.cur || { r: ed.r, c: ed.c };
        cur = { r: Math.max(0, Math.min(this.nRows - 1, cur.r + dr)), c: Math.max(0, Math.min(this.nCols - 1, cur.c + dc)) };
        const a = e.shiftKey && ed.point ? anchor : cur;
        this.pointAt({ r1: Math.min(a.r, cur.r), c1: Math.min(a.c, cur.c), r2: Math.max(a.r, cur.r), c2: Math.max(a.c, cur.c) });
        ed.point.anchor = a; ed.point.cur = cur;
        this.scrollTo(cur.r, cur.c);
        return;
      }
      if (ed.text[0] !== '=') { e.preventDefault(); this.commitEdit(...nav[k]); }
    }
  }

  onPointerDown(e) {
    if (e.button !== 0 || e.target.closest('.gt-handle') || e.target.closest('.gt-fbtn') || e.target.closest('.gt-editor')) return;
    const cellEl = e.target.closest('.gt-cell, .gt-ch, .gt-rh, .gt-corner'); if (!cellEl) return;
    const p = this.cellAt(e.clientX, e.clientY);
    const touch = e.pointerType === 'touch';
    if (this.edit && this.canPoint()) {
      e.preventDefault();
      this.pointAt({ r1: p.r, c1: p.c, r2: p.r, c2: p.c });
      this.edit.point.anchor = p; this.edit.point.cur = p;
      this.trackDrag(e, (q) => { const a = this.edit?.point?.anchor; if (!a) return; this.edit.point.cur = q; this.pointAt({ r1: Math.min(a.r, q.r), c1: Math.min(a.c, q.c), r2: Math.max(a.r, q.r), c2: Math.max(a.c, q.c) }); }, null, true);
      return;
    }
    if (this.edit) { if (!this.commitEdit()) return; }
    const wasActive = this.sel && this.sel.r === p.r && this.sel.c === p.c && this.sel.r1 === this.sel.r2 && this.sel.c1 === this.sel.c2;
    if (touch) {
      // Touch: a tap selects; dragging from the active cell selects a range; anything else scrolls.
      if (wasActive) {
        let moved = false;
        this.trackDrag(e, (q) => { moved = true; this.select(q.r, q.c, true); }, () => { if (!moved && !this.locked) this.beginEdit('edit'); }, true);
      } else {
        const sx = e.clientX; const sy = e.clientY;
        const up = (ev) => { window.removeEventListener('pointerup', up); if (Math.hypot(ev.clientX - sx, ev.clientY - sy) < 10) { this.select(p.r, p.c); this.focus(); } };
        window.addEventListener('pointerup', up);
      }
      return;
    }
    e.preventDefault();
    this.focus();
    this.select(p.r, p.c, e.shiftKey);
    this.trackDrag(e, (q) => this.select(q.r, q.c, true));
  }
  trackDrag(e, onMove, onUp, capture = false) {
    const target = e.target;
    if (capture) { try { target.setPointerCapture(e.pointerId); } catch { /* ignore */ } }
    let last = null;
    const move = (ev) => {
      const q = this.cellAt(ev.clientX, ev.clientY);
      if (last && q.r === last.r && q.c === last.c) return;
      last = q; onMove(q);
      this.autoScroll(ev);
    };
    const up = () => { window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up); onUp?.(); };
    window.addEventListener('pointermove', move); window.addEventListener('pointerup', up); window.addEventListener('pointercancel', up);
  }
  autoScroll(ev) {
    const vr = this.viewport.getBoundingClientRect(); const m = 24;
    if (ev.clientY > vr.bottom - m) this.viewport.scrollTop += 12; else if (ev.clientY < vr.top + m) this.viewport.scrollTop -= 12;
    if (ev.clientX > vr.right - m) this.viewport.scrollLeft += 12; else if (ev.clientX < vr.left + m) this.viewport.scrollLeft -= 12;
  }
  onHandleDown(e) {
    if (this.locked) return;
    e.preventDefault(); e.stopPropagation();
    const src = { r1: this.sel.r1, c1: this.sel.c1, r2: this.sel.r2, c2: this.sel.c2 };
    const prev = h('div', { class: 'gt-fillprev' }); this.layer.append(prev);
    let dst = null;
    try { this.handle.setPointerCapture(e.pointerId); } catch { /* ignore */ }
    this.handle.classList.add('is-drag');
    this.trackDrag(e, (q) => {
      const down = q.r - src.r2; const right = q.c - src.c2;
      if (down <= 0 && right <= 0) { dst = null; prev.hidden = true; return; }
      dst = down >= right ? { r1: src.r1, c1: src.c1, r2: q.r, c2: src.c2 } : { r1: src.r1, c1: src.c1, r2: src.r2, c2: q.c };
      prev.hidden = false; this.place(prev, this.rect(dst.r1, dst.c1, dst.r2, dst.c2));
    }, () => {
      prev.remove(); this.handle.classList.remove('is-drag');
      if (dst) this.doFill(src, dst);
    });
  }

  /* ================================================================ Messages and flags */
  say(msg, tone = '') {
    this.toast.textContent = msg;
    this.toast.className = 'gt-toast is-on' + (tone ? ' ' + tone : '');
    clearTimeout(this.toastT);
    this.toastT = setTimeout(() => { this.toast.className = 'gt-toast'; }, tone === 'bad' ? 6000 : 3800);
  }
  /** Outline cells the grader is talking about. */
  flag(rangeText, tone = 'bad') {
    this.clearFlags();
    if (!rangeText) return;
    for (const part of [].concat(rangeText)) {
      const g = E.parseRange(part); if (!g) continue;
      const el = h('div', { class: `gt-flag ${tone}` }); this.place(el, this.rect(g.r1, g.c1, g.r2, g.c2));
      this.layer.append(el); this.flags.push(el);
    }
  }
  clearFlags() { this.flags.forEach((f) => f.remove()); this.flags = []; }

  /* ================================================================ Sort and filter menu */
  openFilterMenu(c, btn) {
    this.closeMenu();
    const s = this.sheet; const f = s.filter;
    const values = []; const seen = new Set(); let kind = 'text';
    for (let r = f.r1 + 1; r <= f.r2; r++) {
      const v = this.wb.cellValue(s, r, c); const d = displayText(this.wb, s, r, c);
      if (typeof v === 'number') kind = s.get(r, c)?.fmt?.type === 'date' ? 'date' : 'num';
      if (!seen.has(d)) { seen.add(d); values.push({ d, v }); }
    }
    values.sort((a, b) => E.compareValues(a.v, b.v));
    const current = f.criteria[c];
    const checks = values.map((x) => h('label', { class: 'gt-check' }, h('input', { type: 'checkbox', value: x.d, checked: !current || current.includes(x.d) }), x.d || t('grid.blank')));
    const all = h('input', { type: 'checkbox', checked: !current });
    all.addEventListener('change', () => checks.forEach((l) => { l.firstChild.checked = all.checked; }));
    const sortBtn = (desc) => h('button', { type: 'button', role: 'menuitem', class: 'gt-mi', onclick: () => { this.closeMenu(); this.sortBy(c, desc); } }, t(`grid.sort${desc ? 'Desc' : 'Asc'}.${kind}`));
    const menu = h('div', { class: 'gt-menu', role: 'menu' },
      sortBtn(false), sortBtn(true), h('hr'),
      h('label', { class: 'gt-check' }, all, t('grid.selectAll')),
      h('div', { class: 'gt-checks' }, checks),
      h('div', { class: 'gt-menu-actions' },
        current ? h('button', { type: 'button', class: 'gt-mbtn', onclick: () => { this.closeMenu(); this.setFilter(c, null); } }, t('grid.clearFilter')) : null,
        h('button', { type: 'button', class: 'gt-mbtn primary', onclick: () => {
          const chosen = checks.filter((l) => l.firstChild.checked).map((l) => l.firstChild.value);
          this.closeMenu(); this.setFilter(c, chosen.length === values.length ? null : chosen);
        } }, t('btn.apply'))));
    // Origin-aware: grow from the button that opened it.
    const br = btn.getBoundingClientRect(); const rr = this.root.getBoundingClientRect();
    const left = Math.min(br.left - rr.left, rr.width - 248);
    menu.style.left = Math.max(4, left) + 'px'; menu.style.top = br.bottom - rr.top + 4 + 'px';
    menu.style.transformOrigin = `${br.left - rr.left - Math.max(4, left) + br.width / 2}px 0`;
    this.root.append(menu);
    this.menu = { el: menu, btn };
    requestAnimationFrame(() => menu.classList.add('is-open'));
    menu.querySelector('button')?.focus({ preventScroll: true });
    const close = (ev) => { if (ev.type === 'keydown' && ev.key !== 'Escape') return; if (ev.type === 'pointerdown' && menu.contains(ev.target)) return; this.closeMenu(); };
    setTimeout(() => { document.addEventListener('pointerdown', close); document.addEventListener('keydown', close); }, 0);
    this.menu.close = close;
  }
  closeMenu() {
    if (!this.menu) return;
    const { el, btn, close } = this.menu; this.menu = null;
    document.removeEventListener('pointerdown', close); document.removeEventListener('keydown', close);
    el.classList.remove('is-open'); el.classList.add('is-closing');
    setTimeout(() => el.remove(), this.reduced ? 0 : 140);
    btn?.focus?.();
  }
  /** Sort with a FLIP animation, so rows visibly travel to their new places. */
  sortBy(c, desc) {
    const s = this.sheet; const f = s.filter || { r1: 0, c1: 0, r2: this.nRows - 1, c2: this.nCols - 1 };
    const g = { r1: f.r1 + 1, c1: f.c1, r2: f.r2, c2: f.c2 };
    const keyOf = (r) => [...Array(g.c2 - g.c1 + 1)].map((_, j) => s.get(r, g.c1 + j)?.input ?? '').join('\u0001');
    const firstY = new Map();
    for (let r = g.r1; r <= g.r2; r++) firstY.set(keyOf(r) + '#' + r, this.rowY[r]);
    const before = this.snapshot();
    const oldKeys = []; for (let r = g.r1; r <= g.r2; r++) oldKeys.push({ k: keyOf(r), y: this.rowY[r], used: false });
    this.wb.sortRows(s, g, c, desc);
    applyFilter(this.wb, s);
    this.pushUndo(before);
    this.renderSheet(); this.afterSelect(); this.changed();
    if (this.reduced) return;
    for (let r = g.r1; r <= g.r2; r++) {
      const k = keyOf(r); const old = oldKeys.find((o) => !o.used && o.k === k); if (!old) continue;
      old.used = true;
      const dy = old.y - this.rowY[r]; if (!dy) continue;
      const row = this.cells[r][0].parentElement;
      row.animate([{ transform: `translateY(${dy}px)` }, { transform: 'none' }], { duration: 420, easing: getComputedStyle(document.documentElement).getPropertyValue('--spring-standard').trim() || 'cubic-bezier(0.2,0,0,1)', delay: Math.min(Math.abs(r - g.r1), 8) * 12 });
    }
  }
  setFilter(c, values) {
    const s = this.sheet; const before = this.snapshot();
    if (values) s.filter.criteria[c] = values; else delete s.filter.criteria[c];
    applyFilter(this.wb, s);
    this.pushUndo(before); this.renderSheet(); this.afterSelect(); this.changed();
  }

  /* ================================================================ Evaluate formula */
  openEvaluate(a1) {
    this.commitEdit();
    if (a1) { const p = E.parseAddr(a1); this.select(p.r, p.c); }
    const { r, c } = this.sel;
    const tr = E.traceFormula(this.wb, this.sheet, r, c);
    const p = this.evalPanel;
    p.hidden = false;
    p.classList.remove('is-open'); void p.offsetWidth; p.classList.add('is-open');
    const head = h('div', { class: 'ge-head' }, h('div', {}, h('strong', {}, t('eval.title')), ' ', h('span', { class: 'ge-cell' }, t('eval.cell', { cell: E.addr(r, c) }))),
      h('button', { type: 'button', class: 'gt-icon', 'aria-label': t('btn.close'), html: icon('close'), onclick: () => this.closeEvaluate() }));
    if (!tr || !tr.steps.length) {
      p.replaceChildren(head, h('p', { class: 'ge-caption' }, tr ? t('eval.result', { value: this.fmtCell(r, c) }) : t('eval.noFormula')));
      return null;
    }
    this.evalState = { tr, i: 0, r, c, prev: null };
    this.evalText = h('div', { class: 'ge-formula', 'aria-live': 'polite' });
    this.evalCaption = h('p', { class: 'ge-caption' });
    this.evalDots = h('div', { class: 'ge-dots', 'aria-hidden': 'true' }, tr.steps.map(() => h('span')));
    this.evalBtn = h('button', { type: 'button', class: 'btn btn-primary', onclick: () => this.stepEvaluate() }, t('eval.step'));
    const restart = h('button', { type: 'button', class: 'btn', onclick: () => this.openEvaluate() }, t('eval.restart'));
    p.replaceChildren(head, this.evalText, this.evalCaption, h('div', { class: 'ge-foot' }, this.evalDots, h('div', { class: 'ge-actions' }, restart, this.evalBtn)));
    this.renderEval();
    this.evalBtn.focus({ preventScroll: true });
    return this.evalState;
  }
  closeEvaluate() { this.evalPanel.hidden = true; this.evalState = null; this.drawRefBoxes(null); this.focus(); }
  fmtCell(r, c, sheet = this.sheet) { const cl = sheet.get(r, c); return E.formatValue(this.wb.cellValue(sheet, r, c), cl?.fmt, this.region) || '0'; }
  renderEval(justFrom) {
    const st = this.evalState; const { tr, i } = st;
    const done = i >= tr.steps.length;
    const text = done ? tr.final : tr.steps[i].text;
    // Mark the part about to be worked out (hl) and the part that just changed (just).
    const marks = new Array(text.length).fill('');
    if (!done) { const [a, b] = tr.steps[i].hl; for (let k = a; k < b; k++) marks[k] = 'hl'; }
    if (justFrom) {
      let pre = 0; while (pre < text.length && text[pre] === justFrom[pre]) pre++;
      let suf = 0; while (suf < text.length - pre && suf < justFrom.length - pre && text[text.length - 1 - suf] === justFrom[justFrom.length - 1 - suf]) suf++;
      for (let k = pre; k < text.length - suf; k++) marks[k] = marks[k] ? marks[k] + ' just' : 'just';
    }
    let html = ''; let k = 0;
    while (k < text.length) {
      let j = k; while (j < text.length && marks[j] === marks[k]) j++;
      const piece = esc(text.slice(k, j));
      html += marks[k] ? `<span class="${marks[k].split(' ').map((m) => 'ge-' + m).join(' ')}">${piece}</span>` : piece;
      k = j;
    }
    this.evalText.innerHTML = html;
    [...this.evalDots.children].forEach((d, n) => d.classList.toggle('on', n < i));
    if (done) {
      this.evalCaption.textContent = (st.lastCaption ? st.lastCaption + ' ' : '') + t('eval.result', { value: this.fmtCell(st.r, st.c) });
      this.evalBtn.textContent = t('btn.done');
      this.evalBtn.onclick = () => this.closeEvaluate();
      this.drawRefBoxes(null);
    } else {
      this.evalCaption.textContent = st.lastCaption || t('eval.next');
      const s = tr.steps[i];
      if (s.info.target && s.info.target.sheet === this.sheet.name) this.drawRefBoxes(null, [{ g: s.info.target, color: 0, cls: 'is-eval' }]);
      else this.drawRefBoxes(null);
    }
  }
  stepEvaluate() {
    const st = this.evalState; if (!st) return;
    const s = st.tr.steps[st.i]; if (!s) return;
    st.lastCaption = this.captionFor(s);
    const prevText = s.text;
    st.i++;
    this.renderEval(prevText);
  }
  captionFor(s) {
    const R = this.region; const inf = s.info; const v = s.value;
    if (E.isErr(v)) return t('eval.error', { result: v.code, why: t('error.' + v.code) });
    const lit = s.result;
    switch (inf.kind) {
      case 'ref': {
        const g = inf.target; if (!g) return t('eval.ref', { ref: inf.ref, value: lit });
        const sh = this.wb.sheet(g.sheet); const cl = sh.get(g.r1, g.c1);
        if (!cl || cl.kind === 'empty') return t('eval.refEmpty', { ref: inf.ref });
        return t('eval.ref', { ref: inf.ref, value: E.formatValue(this.wb.cellValue(sh, g.r1, g.c1), cl.fmt, R) });
      }
      case 'range': return t('eval.range', { ref: inf.ref, count: inf.count || 1 });
      case 'name': return t('eval.name', { name: inf.name });
      case 'bin': return ['=', '<>', '<', '>', '<=', '>='].includes(inf.op) ? t('eval.op.cmp', { result: lit }) : t('eval.op.' + inf.op, { result: lit });
      case 'postfix': return t('eval.percent', { result: lit });
      case 'neg': return t('eval.neg', { result: lit });
      case 'call': return t(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA'].includes(inf.name) ? 'eval.fn.' + inf.name : 'eval.fn', { name: inf.name, result: lit });
      default: return lit;
    }
  }

  /* ================================================================ Charts */
  openChartPanel() {
    if (this.locked && !this.demoing) return;
    this.commitEdit();
    this.closeChartPanel();
    const { r1, c1, r2, c2 } = this.sel;
    const current = this.wb.charts[0];
    const multi = r1 !== r2 || c1 !== c2;
    const rangeIn = h('input', { class: 'gc-range', value: multi ? E.rangeText(this.sel) : current?.range || '', 'aria-label': t('chart.range'), spellcheck: 'false' });
    let type = current?.type || 'column';
    const types = ['column', 'bar', 'line', 'pie'];
    const typeBtns = types.map((ty) => h('button', { type: 'button', class: 'gc-type', 'aria-pressed': String(ty === type), onclick: () => { type = ty; typeBtns.forEach((b, i) => b.setAttribute('aria-pressed', String(types[i] === ty))); } },
      h('span', { class: `gc-glyph gc-${ty}`, 'aria-hidden': 'true' }), t('chart.' + ty)));
    const msg = h('p', { class: 'gc-msg' }, t('chart.help'));
    const panel = h('div', { class: 'gc-panel', role: 'dialog', 'aria-label': t('chart.title') },
      h('div', { class: 'ge-head' }, h('strong', {}, t('chart.title')), h('button', { type: 'button', class: 'gt-icon', 'aria-label': t('btn.close'), html: icon('close'), onclick: () => this.closeChartPanel() })),
      h('div', { class: 'gc-types', role: 'group', 'aria-label': t('chart.type') }, typeBtns),
      h('div', { class: 'gc-row' }, h('label', {}, t('chart.range'), rangeIn), h('button', { type: 'button', class: 'btn', onclick: () => { rangeIn.value = E.rangeText(this.sel); } }, t('chart.useSelection'))),
      msg,
      h('div', { class: 'gc-actions' }, h('button', { type: 'button', class: 'btn btn-primary', onclick: () => {
        const g = E.parseRange(rangeIn.value.toUpperCase().replace(/\$/g, ''));
        if (!g || (g.r1 === g.r2 && g.c1 === g.c2)) { msg.textContent = t('chart.badRange'); return; }
        this.placeChart(type, E.rangeText(g)); this.closeChartPanel();
      } }, t('chart.place'))));
    const btn = this.chartBtn;
    const br = btn.getBoundingClientRect(); const rr = this.root.getBoundingClientRect();
    panel.style.transformOrigin = `${br.left - rr.left + br.width / 2}px 0`;
    this.root.append(panel); this.chartPanel = panel;
    requestAnimationFrame(() => panel.classList.add('is-open'));
    typeBtns.find((b) => b.getAttribute('aria-pressed') === 'true')?.focus();
    panel.addEventListener('keydown', (e) => { if (e.key === 'Escape') this.closeChartPanel(); });
  }
  /** Formulas → Define Name: a name for a range, a constant or a LAMBDA function. */
  openNamePanel(preset) {
    if (this.locked) return;
    this.commitEdit(); this.closeNamePanel();
    const { r1, c1, r2, c2 } = this.sel;
    const nameIn = h('input', { class: 'gc-range', value: preset?.name || '', 'aria-label': t('grid.nameLabel'), spellcheck: 'false', autocapitalize: 'off' });
    const refIn = h('input', { class: 'gc-range gc-formula', value: preset?.refers || `=${E.addr(r1, c1).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2')}${r1 !== r2 || c1 !== c2 ? ':' + E.addr(r2, c2).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2') : ''}`, 'aria-label': t('grid.refersTo'), spellcheck: 'false', autocapitalize: 'off' });
    const msg = h('p', { class: 'gc-msg' }, t('grid.nameHelp'));
    const list = h('ul', { class: 'gn-list' }, [...this.wb.names.values()].map((n) => h('li', {}, h('code', {}, n.name), ' ', h('span', {}, n.formula || `=${n.sheet}!${E.rangeText(n)}`))));
    const save = () => {
      const name = nameIn.value.trim(); const refers = refIn.value.trim();
      if (!/^[A-Za-z_\\][A-Za-z0-9_.]*$/.test(name) || /^(TRUE|FALSE)$/i.test(name) || E.parseRange(name.toUpperCase())) { msg.textContent = t('grid.badName'); return; }
      const before = this.snapshot();
      try { this.wb.defineName(name, this.sheet.name, refers[0] === '=' ? refers : '=' + refers); } catch { msg.textContent = t('grid.badRefers'); return; }
      this.wb.recalc(); this.pushUndo(before); this.refresh(); this.closeNamePanel();
      this.say(t('grid.named', { name, range: refers.replace(/^=/, '') })); this.changed();
    };
    const panel = h('div', { class: 'gc-panel gn-panel', role: 'dialog', 'aria-label': t('grid.defineName') },
      h('div', { class: 'ge-head' }, h('strong', {}, t('grid.defineName')), h('button', { type: 'button', class: 'gt-icon', 'aria-label': t('btn.close'), html: icon('close'), onclick: () => this.closeNamePanel() })),
      h('label', { class: 'gn-field' }, t('grid.nameLabel'), nameIn), h('label', { class: 'gn-field' }, t('grid.refersTo'), refIn), msg,
      this.wb.names.size ? list : null,
      h('div', { class: 'gc-actions' }, h('button', { type: 'button', class: 'btn btn-primary', onclick: save }, t('btn.save'))));
    panel.addEventListener('keydown', (e) => { if (e.key === 'Escape') this.closeNamePanel(); if (e.key === 'Enter') { e.preventDefault(); save(); } });
    const br = this.nameBtn.getBoundingClientRect(); const rr = this.root.getBoundingClientRect();
    panel.style.transformOrigin = `${br.left - rr.left + br.width / 2}px 0`;
    this.root.append(panel); this.namePanel = panel;
    requestAnimationFrame(() => panel.classList.add('is-open'));
    nameIn.focus();
  }
  closeNamePanel() { if (this.namePanel) { this.namePanel.remove(); this.namePanel = null; this.nameBtn?.focus(); } }
  closeChartPanel() { if (this.chartPanel) { this.chartPanel.remove(); this.chartPanel = null; this.chartBtn?.focus(); } }
  placeChart(type, range) {
    const before = this.snapshot();
    this.wb.charts = [{ sheet: this.sheet.name, type, range }];
    this.pushUndo(before); this.renderChart(true); this.changed();
  }
  async renderChart(scroll = false) {
    const ch = this.wb.charts[0];
    if (!ch) { this.chartCard.hidden = true; this.chartObj?.destroy(); this.chartObj = null; return; }
    this.chartCard.hidden = false;
    if (!this.chartCanvas) {
      this.chartTitle = h('div', { class: 'gc-title' });
      this.chartCanvas = h('canvas', { role: 'img' });
      this.chartCard.replaceChildren(this.chartTitle, h('div', { class: 'gc-canvas' }, this.chartCanvas));
    }
    this.chartTitle.textContent = `${t('chart.placed')} · ${t('chart.' + ch.type)} · ${ch.range}`;
    const Chart = await loadChartJs();
    if (!Chart) { this.chartTitle.textContent = t('chart.offline'); return; }
    const s = this.wb.sheet(ch.sheet); const g = E.parseRange(ch.range);
    const vals = (r, c) => this.wb.cellValue(s, r, c);
    const hasHeader = typeof vals(g.r1, g.c2) === 'string';
    const startR = hasHeader ? g.r1 + 1 : g.r1;
    const labels = []; const series = [];
    for (let r = startR; r <= g.r2; r++) labels.push(String(displayText(this.wb, s, r, g.c1)));
    for (let c = g.c1 + 1; c <= g.c2; c++) {
      const data = []; for (let r = startR; r <= g.r2; r++) { const v = vals(r, c); data.push(typeof v === 'number' ? v : 0); }
      series.push({ label: hasHeader ? String(vals(g.r1, c) ?? '') : E.colName(c), data });
    }
    if (!series.length) series.push({ label: '', data: labels.map(() => 0) });
    const css = getComputedStyle(this.root);
    const pal = [1, 2, 3, 4, 5, 6, 7, 8].map((i) => css.getPropertyValue(`--chart${i}`).trim());
    const ink = css.getPropertyValue('--ink-2').trim(); const line = css.getPropertyValue('--line').trim();
    const pie = ch.type === 'pie';
    this.chartCanvas.setAttribute('aria-label', `${t('chart.' + ch.type)}: ${labels.join(', ')}`);
    const config = {
      type: pie ? 'pie' : ch.type === 'line' ? 'line' : 'bar',
      data: { labels, datasets: series.map((sr, i) => ({ ...sr, backgroundColor: pie ? labels.map((_, k) => pal[k % 8]) : pal[i % 8], borderColor: pie ? css.getPropertyValue('--surface').trim() : pal[i % 8], borderWidth: pie ? 2 : ch.type === 'line' ? 2.5 : 0, borderRadius: pie ? 0 : 4, tension: 0.3, pointRadius: 3 })) },
      options: {
        indexAxis: ch.type === 'bar' ? 'y' : 'x', responsive: true, maintainAspectRatio: false,
        animation: this.reduced ? false : { duration: 600, easing: 'easeOutQuart' },
        plugins: { legend: { display: pie || series.length > 1, position: 'bottom', labels: { color: ink, boxWidth: 12 } }, tooltip: { callbacks: { label: (it) => `${it.label}: ${E.formatValue(it.raw, s.get(startR + it.dataIndex, g.c1 + 1 + it.datasetIndex)?.fmt, this.region)}` } } },
        scales: pie ? {} : { x: { ticks: { color: ink }, grid: { color: line } }, y: { ticks: { color: ink }, grid: { color: line }, beginAtZero: true } },
      },
    };
    this.chartObj?.destroy();
    this.chartObj = new Chart(this.chartCanvas, config);
    if (scroll) this.chartCard.scrollIntoView({ block: 'nearest', behavior: this.reduced ? 'auto' : 'smooth' });
  }

  /* ================================================================ Watch: demo player */
  /** Play a lesson's worked example. instant=true applies every step with no animation. */
  async demo(script, { fill = (s) => s, instant = false, stepper = null } = {}) {
    const sig = { instant, timers: [], stopped: false };
    this.demoSig = sig;
    this.demoing = true;
    const speedType = 55;
    for (const act of script) {
      if (sig.stopped) break;
      if (stepper && act.do !== 'select') await stepper(act);
      const g = act.cell ? E.parseRange(act.cell) : act.range ? E.parseRange(act.range) : null;
      switch (act.do) {
        case 'select': if (g) this.selectRange(g); await sleep(300, sig); break;
        case 'say': this.setCaption(fill(act.text)); await sleep(Math.max(1500, act.text.length * 42), sig); break;
        case 'pause': await sleep(act.ms || 600, sig); break;
        case 'type': {
          this.selectRange(g);
          const raw = fill(act.text);
          const parts = raw.split('|F4|');
          const cell = this.sheet.cell(g.r1, g.c1); const wasRo = cell.ro; cell.ro = false; const lock = this.locked; this.locked = false;
          this.beginEdit('enter', '');
          this.locked = lock;
          let text = '';
          for (let pi = 0; pi < parts.length; pi++) {
            for (const ch of parts[pi]) {
              text += ch; this.setEditText(text, text.length);
              await sleep(sig.instant ? 0 : speedType + (/[(),*]/.test(ch) ? 70 : 0), sig);
            }
            if (pi < parts.length - 1) {
              this.showKey('F4');
              const res = E.cycleRefAt(text, text.length); if (res) { text = res.text; this.setEditText(text, text.length); }
              await sleep(700, sig);
            }
          }
          await sleep(350, sig);
          this.locked = false; this.commitEdit(); this.locked = lock; cell.ro = wasRo;
          await sleep(700, sig);
          break;
        }
        case 'autosum': {
          this.selectRange(g); this.showKey(this.o.os === 'mac' ? 'Cmd+Shift+T' : 'Alt+=');
          const lock = this.locked; this.locked = false;
          this.autoSum();
          await sleep(1400, sig);
          this.commitEdit(); this.locked = lock;
          await sleep(600, sig);
          break;
        }
        case 'fill': {
          const src = E.parseRange(act.from); const dst = E.parseRange(act.to);
          this.selectRange(src);
          await sleep(300, sig);
          if (!sig.instant && !this.reduced) await this.ghostHandle(src, dst, sig);
          const lock = this.locked; this.locked = false;
          this.doFill(src, dst, { animate: !sig.instant });
          this.locked = lock;
          await sleep(900, sig);
          break;
        }
        case 'format': this.selectRange(g); this.pulseButton(this.fmtButtons[act.format]); await sleep(300, sig); this.applyFormat(act.format, act.decimals); await sleep(900, sig); break;
        case 'evaluate': {
          this.openEvaluate(act.cell);
          while (this.evalState && this.evalState.i < this.evalState.tr.steps.length) { await sleep(1300, sig); this.stepEvaluate(); }
          await sleep(1600, sig);
          if (!sig.instant) this.closeEvaluate(); else this.evalPanel.hidden = true;
          break;
        }
        case 'sort': {
          const fb = this.cells[this.sheet.filter?.r1 ?? 0]?.[E.colIndex(act.col)]?.querySelector('.gt-fbtn');
          this.pulseButton(fb); await sleep(400, sig);
          this.sortBy(E.colIndex(act.col), act.order === 'desc'); await sleep(900, sig);
          break;
        }
        case 'filter': {
          const c = E.colIndex(act.col);
          this.pulseButton(this.cells[this.sheet.filter.r1][c]?.querySelector('.gt-fbtn')); await sleep(400, sig);
          this.setFilter(c, act.values.map(fill)); await sleep(900, sig);
          break;
        }
        case 'freeze': this.pulseButton(this.freezeBtn); await sleep(300, sig); this.toggleFreeze(true); await sleep(800, sig); break;
        case 'table': { this.selectRange(E.parseRange(act.range)); this.showKey(this.o.os === 'mac' ? 'Cmd+T' : 'Ctrl+T'); await sleep(500, sig); const lock = this.locked; this.locked = false; this.makeTable(); this.locked = lock; await sleep(900, sig); break; }
        case 'name': {
          if (act.formula) {
            const formula = fill(act.formula);
            if (this.nameBtn && !sig.instant) {
              this.pulseButton(this.nameBtn); await sleep(300, sig);
              const lock = this.locked; this.locked = false;
              try { this.openNamePanel({ name: act.name, refers: formula }); } finally { this.locked = lock; }
              await sleep(1600, sig); this.closeNamePanel();
            }
            this.wb.defineName(act.name, this.sheet.name, formula); this.wb.recalc(); this.refresh();
            this.say(t('grid.named', { name: act.name, range: formula.replace(/^=/, '') }));
            await sleep(1000, sig); break;
          }
          this.selectRange(E.parseRange(act.range)); await sleep(300, sig); this.nameBox.value = act.name; this.pulseButton(this.nameBox); await sleep(700, sig); const lock = this.locked; this.locked = false; this.nameBoxEnter(act.name); this.locked = lock; await sleep(900, sig); break;
        }
        case 'chart': {
          if (this.chartBtn) this.pulseButton(this.chartBtn);
          await sleep(300, sig);
          this.wb.charts = [{ sheet: this.sheet.name, type: act.chart, range: act.range }];
          await this.renderChart(!sig.instant); await sleep(1200, sig);
          break;
        }
        default: break;
      }
    }
    this.demoing = false;
    this.demoSig = null;
    return !sig.stopped;
  }
  /** Skip: finish the rest of the demo instantly. */
  skipDemo() { const s = this.demoSig; if (!s) return; s.instant = true; s.timers.forEach((f) => f()); s.timers = []; }
  stopDemo() { const s = this.demoSig; if (!s) return; s.stopped = true; s.instant = true; s.timers.forEach((f) => f()); }
  setCaption(text) {
    this.caption.hidden = !text;
    this.caption.textContent = text;
    this.caption.classList.remove('is-in'); void this.caption.offsetWidth; this.caption.classList.add('is-in');
  }
  showKey(label) {
    const k = h('div', { class: 'gt-key' }, label); this.root.append(k);
    setTimeout(() => k.remove(), 1200);
  }
  pulseButton(b) { if (!b) return; b.classList.remove('is-pulse'); void b.offsetWidth; b.classList.add('is-pulse'); }
  async ghostHandle(src, dst, sig) {
    const ghost = h('div', { class: 'gt-ghost' });
    const prev = h('div', { class: 'gt-fillprev' });
    this.layer.append(ghost, prev);
    const from = this.rect(src.r2, src.c2);
    const steps = Math.max(dst.r2 - src.r2, dst.c2 - src.c2);
    for (let i = 0; i <= steps && !sig.instant; i++) {
      const rr = dst.r2 > src.r2 ? src.r2 + i : src.r2; const cc = dst.c2 > src.c2 ? src.c2 + i : src.c2;
      const to = this.rect(rr, cc);
      ghost.style.transform = `translate(${to.x + to.w - 6}px, ${to.y + to.h - 6}px)`;
      this.place(prev, this.rect(src.r1, src.c1, rr, cc));
      if (i === 0) ghost.style.transform = `translate(${from.x + from.w - 6}px, ${from.y + from.h - 6}px)`;
      await sleep(70, sig);
    }
    await sleep(200, sig);
    ghost.remove(); prev.remove();
  }

  /** Swap in a new workbook (Start over). */
  reset(wb, start) {
    this.cancelEdit(); this.closeEvaluate(); this.closeMenu(); this.closeChartPanel();
    this.wb = wb; this.sheetIdx = 0; this.undo = []; this.clip = null;
    this.chartObj?.destroy(); this.chartObj = null; this.chartCanvas = null;
    this.renderSheet();
    const p = E.parseAddr(start || 'A1'); this.select(p.r, p.c);
  }
  destroy() {
    this.stopDemo(); this.closeMenu(); this.chartObj?.destroy();
    this.cleanup.forEach((f) => f());
    this.root.remove();
  }
}

/* Chart.js loads only when a chart is first needed (MIT, pinned version). */
let chartPromise = null;
export function loadChartJs() {
  if (window.Chart) return Promise.resolve(window.Chart);
  if (!chartPromise) {
    chartPromise = new Promise((resolve) => {
      const s = document.createElement('script');
      s.src = 'https://cdn.jsdelivr.net/npm/chart.js@4.6.3/dist/chart.umd.min.js';
      s.crossOrigin = 'anonymous';
      s.onload = () => resolve(window.Chart || null);
      s.onerror = () => { chartPromise = null; resolve(null); };
      document.head.append(s);
    });
  }
  return chartPromise;
}

/* xlsx.js: a small .xlsx writer (starter files) and reader (lab uploads). No dependencies.
 * The reader uses the browser's DecompressionStream and DOMParser. It returns cells with values and formulas,
 * defined names, data validation, conditional formatting, tables, charts, sparklines, PivotTables and slicers.
 */

import { shiftFormula, parseAddr } from './engine.js';

/* ---------- ZIP ---------- */
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(bytes) { let c = 0xffffffff; for (let i = 0; i < bytes.length; i++) c = CRC[(c ^ bytes[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
const enc = new TextEncoder();

/** Build a ZIP (stored, no compression) from [{ name, text }]. */
export function zip(files) {
  const parts = []; const central = []; let offset = 0;
  for (const f of files) {
    const name = enc.encode(f.name); const data = typeof f.text === 'string' ? enc.encode(f.text) : f.text;
    const crc = crc32(data);
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true); local.setUint16(4, 20, true); local.setUint16(6, 0x0800, true); local.setUint16(8, 0, true);
    local.setUint32(14, crc, true); local.setUint32(18, data.length, true); local.setUint32(22, data.length, true); local.setUint16(26, name.length, true);
    parts.push(new Uint8Array(local.buffer), name, data);
    const cen = new DataView(new ArrayBuffer(46));
    cen.setUint32(0, 0x02014b50, true); cen.setUint16(4, 20, true); cen.setUint16(6, 20, true); cen.setUint16(8, 0x0800, true);
    cen.setUint32(16, crc, true); cen.setUint32(20, data.length, true); cen.setUint32(24, data.length, true); cen.setUint16(28, name.length, true); cen.setUint32(42, offset, true);
    central.push(new Uint8Array(cen.buffer), name);
    offset += 30 + name.length + data.length;
  }
  const size = central.reduce((s, p) => s + p.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true); end.setUint32(12, size, true); end.setUint32(16, offset, true);
  const all = [...parts, ...central, new Uint8Array(end.buffer)];
  const out = new Uint8Array(all.reduce((s, p) => s + p.length, 0)); let o = 0;
  for (const p of all) { out.set(p, o); o += p.length; }
  return out;
}

async function inflateRaw(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
/** Read a ZIP into Map(name -> Uint8Array). */
export async function unzip(buffer) {
  const u8 = new Uint8Array(buffer); const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 66000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('notZip');
  const count = dv.getUint16(eocd + 10, true); let p = dv.getUint32(eocd + 16, true);
  const dec = new TextDecoder();
  const files = new Map();
  for (let k = 0; k < count; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('badZip');
    const method = dv.getUint16(p + 10, true); const csize = dv.getUint32(p + 20, true);
    const nlen = dv.getUint16(p + 28, true); const xlen = dv.getUint16(p + 30, true); const clen = dv.getUint16(p + 32, true);
    const lho = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
    const dataStart = lho + 30 + dv.getUint16(lho + 26, true) + dv.getUint16(lho + 28, true);
    const raw = u8.subarray(dataStart, dataStart + csize);
    files.set(name, method === 8 ? await inflateRaw(raw) : raw.slice());
    p += 46 + nlen + xlen + clen;
  }
  return files;
}

/* ---------- Writer ---------- */
const xmlEsc = (s) => String(s).replace(/[<>&"']/g, (c) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;', "'": '&apos;' }[c]));
const colName = (c) => { let s = ''; let n = c + 1; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/**
 * Write a workbook. book: { sheets: [{ name, rows: [[cell]], widths: { A: 140 }, freeze }], names: { Answer_Total: "'Data'!$H$2" }, region }
 * cell: number | string | boolean | null | { v, f, fmt: 'currency'|'percent'|'date'|'number', bold, answer }
 */
export function writeWorkbook(book) {
  const R = book.region || { currency: '$', currencyAfter: false, dateOrder: 'MDY', dateSep: '/' };
  const cur = R.currencyAfter ? `#,##0.00 "${R.currency}"` : `"${R.currency}"#,##0.00`;
  const date = R.dateOrder === 'MDY' ? `mm${R.dateSep}dd${R.dateSep}yyyy` : `dd${R.dateSep === '-' ? '\\-' : R.dateSep}mm${R.dateSep === '-' ? '\\-' : R.dateSep}yyyy`;
  const fmtId = { general: 0, number: 4, percent: 9, currency: 164, date: 165 };
  const styles = [{ numFmtId: 0, bold: false, fill: false }];
  const styleFor = (cell) => {
    if (!cell || typeof cell !== 'object') return 0;
    const st = { numFmtId: fmtId[cell.fmt || 'general'] ?? 0, bold: !!cell.bold, fill: !!cell.answer };
    let i = styles.findIndex((x) => x.numFmtId === st.numFmtId && x.bold === st.bold && x.fill === st.fill);
    if (i < 0) { styles.push(st); i = styles.length - 1; }
    return i;
  };
  const sheetXml = book.sheets.map((sh) => {
    const rowsXml = sh.rows.map((row, r) => {
      const cells = row.map((cell, c) => {
        if (cell === null || cell === undefined || cell === '') return '';
        const ref = colName(c) + (r + 1);
        const obj = typeof cell === 'object' ? cell : { v: cell };
        const s = styleFor(typeof cell === 'object' ? cell : null);
        const sa = s ? ` s="${s}"` : '';
        if (obj.f) return `<c r="${ref}"${sa}><f>${xmlEsc(obj.f.replace(/^=/, ''))}</f></c>`;
        if (obj.v === null || obj.v === undefined || obj.v === '') return obj.answer ? `<c r="${ref}"${sa}/>` : '';
        if (typeof obj.v === 'number') return `<c r="${ref}"${sa}><v>${obj.v}</v></c>`;
        if (typeof obj.v === 'boolean') return `<c r="${ref}"${sa} t="b"><v>${obj.v ? 1 : 0}</v></c>`;
        return `<c r="${ref}"${sa} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(obj.v)}</t></is></c>`;
      }).join('');
      return cells ? `<row r="${r + 1}">${cells}</row>` : '';
    }).join('');
    const widths = Object.entries(sh.widths || {}).map(([col, px]) => { const i = col.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0); return `<col min="${i}" max="${i}" width="${Math.round(px / 7)}" customWidth="1"/>`; }).join('');
    const pane = sh.freeze ? '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' : '';
    return `${XML}<worksheet xmlns="${NS}" xmlns:r="${RNS}"><sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews>${widths ? `<cols>${widths}</cols>` : ''}<sheetData>${rowsXml}</sheetData></worksheet>`;
  });
  const names = Object.entries(book.names || {}).map(([n, ref]) => `<definedName name="${xmlEsc(n)}">${xmlEsc(ref)}</definedName>`).join('');
  const workbook = `${XML}<workbook xmlns="${NS}" xmlns:r="${RNS}"><sheets>${book.sheets.map((sh, i) => `<sheet name="${xmlEsc(sh.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>${names ? `<definedNames>${names}</definedNames>` : ''}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`;
  const rels = `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${book.sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${RNS}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${book.sheets.length + 1}" Type="${RNS}/styles" Target="styles.xml"/></Relationships>`;
  const stylesXml = `${XML}<styleSheet xmlns="${NS}"><numFmts count="2"><numFmt numFmtId="164" formatCode="${xmlEsc(cur)}"/><numFmt numFmtId="165" formatCode="${xmlEsc(date)}"/></numFmts>`
    + '<fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>'
    + '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill></fills>'
    + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    + `<cellXfs count="${styles.length}">${styles.map((st) => `<xf numFmtId="${st.numFmtId}" fontId="${st.bold ? 1 : 0}" fillId="${st.fill ? 2 : 0}" borderId="0" xfId="0"${st.numFmtId ? ' applyNumberFormat="1"' : ''}${st.bold ? ' applyFont="1"' : ''}${st.fill ? ' applyFill="1"' : ''}/>`).join('')}</cellXfs>`
    + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  const types = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${book.sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`;
  const root = `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RNS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`;
  return zip([
    { name: '[Content_Types].xml', text: types }, { name: '_rels/.rels', text: root }, { name: 'xl/workbook.xml', text: workbook },
    { name: 'xl/_rels/workbook.xml.rels', text: rels }, { name: 'xl/styles.xml', text: stylesXml },
    ...sheetXml.map((x, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, text: x })),
  ]);
}

/* ---------- Reader ---------- */
const parseXml = (bytes) => new DOMParser().parseFromString(new TextDecoder().decode(bytes), 'application/xml');
const all = (el, name) => (el ? [...el.getElementsByTagNameNS('*', name)] : []);
const one = (el, name) => all(el, name)[0] || null;
const attr = (el, name) => (el ? el.getAttribute(name) : null);
function resolve(base, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/'); parts.pop();
  for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
  return parts.join('/');
}
function relsFor(files, part) {
  const i = part.lastIndexOf('/');
  const path = `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`;
  const bytes = files.get(path); if (!bytes) return [];
  return all(parseXml(bytes), 'Relationship').map((r) => ({ id: attr(r, 'Id'), type: (attr(r, 'Type') || '').split('/').pop(), target: resolve(part, attr(r, 'Target')) }));
}
const DATE_BUILTIN = new Set([14, 15, 16, 17, 22]);
const PERCENT_BUILTIN = new Set([9, 10]);

/** Parse an uploaded .xlsx into a plain object the lab checker can read. */
export async function readWorkbook(buffer) {
  const files = await unzip(buffer);
  const wbPart = 'xl/workbook.xml';
  if (!files.has(wbPart)) throw new Error('notXlsx');
  const wb = parseXml(files.get(wbPart));
  const rels = relsFor(files, wbPart);
  const shared = files.has('xl/sharedStrings.xml') ? all(parseXml(files.get('xl/sharedStrings.xml')), 'si').map((si) => all(si, 't').filter((t) => t.parentNode.localName !== 'rPh').map((t) => t.textContent).join('')) : [];
  // Styles: which cells use date, percent or currency number formats
  const fmtOfStyle = [];
  if (files.has('xl/styles.xml')) {
    const st = parseXml(files.get('xl/styles.xml'));
    const custom = new Map(all(st, 'numFmt').map((n) => [Number(attr(n, 'numFmtId')), attr(n, 'formatCode') || '']));
    const xfs = one(st, 'cellXfs');
    for (const xf of xfs ? [...xfs.children] : []) {
      const id = Number(attr(xf, 'numFmtId') || 0); const code = custom.get(id) || '';
      const bare = code.replace(/"[^"]*"|\\./g, '');
      fmtOfStyle.push(PERCENT_BUILTIN.has(id) || /%/.test(bare) ? 'percent' : DATE_BUILTIN.has(id) || (/[dy]/i.test(bare) && !/[0#]/.test(bare)) ? 'date' : /[$€₹£]|\[\$/.test(code) || [5, 6, 7, 8, 42, 44].includes(id) ? 'currency' : id ? 'number' : 'general');
    }
  }
  const names = new Map(all(wb, 'definedName').map((d) => [attr(d, 'name').toLowerCase(), d.textContent]));
  const slicerFiles = [...files.keys()].filter((k) => /^xl\/slicers\/.+\.xml$/.test(k) || /^xl\/timelines\/.+\.xml$/.test(k));
  const sheets = all(wb, 'sheet').map((s) => {
    const rid = s.getAttributeNS(RNS, 'id') || attr(s, 'r:id');
    const target = rels.find((r) => r.id === rid)?.target;
    const out = { name: attr(s, 'name'), cells: new Map(), validations: [], conditional: [], sparklines: [], charts: [], pivots: [], tables: [], frozen: false, dataTables: [], scenarios: [] };
    if (!target || !files.has(target)) return out;
    const doc = parseXml(files.get(target));
    out.frozen = all(doc, 'pane').some((p) => attr(p, 'state') === 'frozen');
    const sharedF = new Map(); // si -> { text, r, c }: Excel stores a filled-down formula once and refers to it
    for (const c of all(doc, 'c')) {
      const ref = attr(c, 'r'); const t = attr(c, 't'); const sIdx = Number(attr(c, 's') || 0);
      const vEl = [...c.children].find((x) => x.localName === 'v'); let fEl = [...c.children].find((x) => x.localName === 'f');
      if (fEl && attr(fEl, 't') === 'dataTable') out.dataTables.push({ ref: attr(fEl, 'ref') || ref, twoWay: attr(fEl, 'dt2D') === '1' });
      if (fEl && attr(fEl, 't') === 'shared') {
        const si = attr(fEl, 'si'); const here = parseAddr(ref);
        if (fEl.textContent) sharedF.set(si, { text: fEl.textContent, r: here.r, c: here.c });
        else if (sharedF.has(si) && here) { const m = sharedF.get(si); fEl = { textContent: shiftFormula('=' + m.text, here.r - m.r, here.c - m.c).slice(1) }; }
      }
      let v = vEl && vEl.textContent !== '' ? vEl.textContent : null;
      if (t === 's') v = shared[Number(v)] ?? '';
      else if (t === 'inlineStr') v = all(c, 't').map((x) => x.textContent).join('');
      else if (t === 'b') v = v === '1';
      else if (t === 'e' || t === 'str') { /* keep text */ }
      else if (v !== null) v = Number(v);
      out.cells.set(ref, { v, f: fEl ? fEl.textContent : null, fmt: fmtOfStyle[sIdx] || 'general' });
    }
    for (const dv of all(doc, 'dataValidation')) {
      const sq = attr(dv, 'sqref') || one(dv, 'sqref')?.textContent || '';
      const f1 = one(dv, 'formula1'); const f = f1 ? (one(f1, 'f')?.textContent ?? f1.textContent) : '';
      out.validations.push({ type: attr(dv, 'type') || 'any', sqref: sq.trim(), formula: f.trim() });
    }
    for (const cf of all(doc, 'conditionalFormatting')) {
      const sq = attr(cf, 'sqref') || one(cf, 'sqref')?.textContent || '';
      out.conditional.push({ sqref: sq.trim(), rules: all(cf, 'cfRule').map((r) => ({ type: attr(r, 'type'), operator: attr(r, 'operator'), formula: all(r, 'formula').map((x) => x.textContent).concat(all(r, 'f').map((x) => x.textContent)) })) });
    }
    for (const sc of all(doc, 'scenario')) out.scenarios.push({ name: attr(sc, 'name'), cells: all(sc, 'inputCells').map((x) => attr(x, 'r')) });
    for (const sp of all(doc, 'sparkline')) out.sparklines.push({ data: one(sp, 'f')?.textContent || '', at: one(sp, 'sqref')?.textContent || '' });
    for (const rel of relsFor(files, target)) {
      if (rel.type === 'table' && files.has(rel.target)) {
        const tdoc = parseXml(files.get(rel.target)); const root = tdoc.documentElement;
        const queryTable = relsFor(files, rel.target).some((x) => x.type === 'queryTable');
        out.tables.push({ name: attr(root, 'displayName') || attr(root, 'name'), ref: attr(root, 'ref'), columns: all(tdoc, 'tableColumn').map((c2) => attr(c2, 'name')), query: queryTable || attr(root, 'tableType') === 'queryTable' });
      }
      if (rel.type === 'pivotTable' && files.has(rel.target)) out.pivots.push(readPivot(files, rel.target));
      if (rel.type === 'drawing') for (const dr of relsFor(files, rel.target)) if (dr.type === 'chart' && files.has(dr.target)) out.charts.push(readChart(files.get(dr.target)));
    }
    return out;
  });
  // Power Query, the Data Model and macros live outside the sheets.
  const connections = files.has('xl/connections.xml') ? all(parseXml(files.get('xl/connections.xml')), 'connection').map((c) => ({ name: attr(c, 'name') || '', mashup: /Mashup/i.test(attr(one(c, 'dbPr'), 'connection') || '') || /^Query - /i.test(attr(c, 'name') || ''), model: attr(c, 'model') === '1' || /ThisWorkbookDataModel/i.test(attr(c, 'name') || '') })) : [];
  const relationships = all(wb, 'modelRelationship').map((r) => ({ from: `${attr(r, 'fromTable')}[${attr(r, 'fromColumn')}]`, to: `${attr(r, 'toTable')}[${attr(r, 'toColumn')}]` }));
  const modelTables = all(wb, 'modelTable').map((t) => attr(t, 'name'));
  const measures = [];
  for (const [k, bytes] of files) if (/^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/.test(k)) {
    for (const h of all(parseXml(bytes), 'cacheHierarchy')) if (attr(h, 'measure') === '1') measures.push({ name: attr(h, 'caption') || attr(h, 'uniqueName'), implicit: [...h.getElementsByTagNameNS('*', 'cacheHierarchy')].some((x) => x !== h && x.hasAttribute('aggregatedColumn')) || /^\[Measures\]\.\[(Sum|Count|Average) of /i.test(attr(h, 'uniqueName') || '') });
  }
  let vbaModules = null;
  if (files.has('xl/vbaProject.bin')) {
    const text = new TextDecoder('latin1').decode(files.get('xl/vbaProject.bin'));
    vbaModules = [...new Set([...text.matchAll(/Module=([A-Za-z0-9_]+)/g)].map((m) => m[1]))];
  }
  return {
    sheets, names, slicers: slicerFiles.length, connections, relationships, modelTables, measures,
    dataModel: files.has('xl/model/item.data') || modelTables.length > 0, vba: vbaModules,
    sheetByName: (n) => sheets.find((s) => s.name.toLowerCase() === String(n).toLowerCase()),
  };
}
function readChart(bytes) {
  const doc = parseXml(bytes);
  const plot = one(doc, 'plotArea');
  const kinds = plot ? [...plot.children].map((e) => e.localName).filter((n) => /Chart$/.test(n)) : [];
  const valAxes = plot ? [...plot.children].filter((e) => e.localName === 'valAx').length : 0;
  const bar = one(doc, 'barDir');
  return { kinds, valAxes, secondary: valAxes > 1, barDir: attr(bar, 'val'), title: !!one(doc, 'title'), series: all(doc, 'ser').length };
}
function readPivot(files, part) {
  const doc = parseXml(files.get(part));
  const def = doc.documentElement;
  const cacheRel = relsFor(files, part).find((r) => r.type === 'pivotCacheDefinition');
  let fields = []; let grouped = false;
  if (cacheRel && files.has(cacheRel.target)) {
    const cdoc = parseXml(files.get(cacheRel.target));
    fields = all(cdoc, 'cacheField').map((f) => attr(f, 'name'));
    grouped = all(cdoc, 'fieldGroup').length > 0 || all(cdoc, 'rangePr').length > 0;
  }
  const idx = (el) => Number(attr(el, 'x') ?? attr(el, 'fld'));
  const nameOf = (i) => fields[i] ?? `Field ${i}`;
  return {
    name: attr(def, 'name'), location: attr(one(doc, 'location'), 'ref'), grouped,
    rows: all(one(doc, 'rowFields'), 'field').map(idx).filter((i) => i >= 0).map(nameOf),
    cols: all(one(doc, 'colFields'), 'field').map(idx).filter((i) => i >= 0).map(nameOf),
    values: all(one(doc, 'dataFields'), 'dataField').map((d) => ({ field: nameOf(Number(attr(d, 'fld'))), showAs: attr(d, 'showDataAs') || 'normal' })),
  };
}

/** Start a download of bytes as a file (starter workbooks, progress files). */
export function download(bytes, filename, type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet') {
  const blob = new Blob([bytes], { type });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = filename;
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

/* Practice data (practice.js): interview sets and the shortcut list. Pure data.
 * Interview tasks use the same shape as lesson tasks, but are played with no hints and a running clock.
 * All people and companies are fictional.
 */
import { PRODUCTS } from './datasets.js';
import { money } from './regions.js';

const cur = (R, v) => ({ v: money(R, v), fmt: 'currency' });
const sheet = (name, data, extra = {}) => ({ dynamic: true, sheets: [{ name, data, ...extra }] });

/* ---------------------------------------------------------------- data */
const PRICE = [[0, 39], [1, 45], [3, 32], [4, 14], [5, 19]];
const lookupData = (R) => [
  ['Order', 'Product', 'Units', 'Unit price', '', 'Product', 'Price'],
  ...[[0, 4], [3, 12], [1, 2], [4, 30], [5, 6], [0, 1], [3, 8], [4, 15]].map(([p, u], i) => [`SO-61${String(i + 1).padStart(2, '0')}`, PRODUCTS[p], u, '', '', ...(i < 5 ? [PRODUCTS[PRICE[i][0]], cur(R, PRICE[i][1])] : [])]),
];
const SALES = [[0, 0, 820], [1, 3, 450], [0, 3, 610], [2, 0, 300], [1, 0, 980], [0, 1, 540], [2, 3, 720], [1, 1, 390], [0, 0, 270], [2, 1, 660], [1, 3, 150], [0, 1, 480]];
const salesData = (R, extra = []) => [
  ['City', 'Product', 'Revenue', '', ...extra[0] || []],
  ...SALES.map(([c, p, v], i) => [R.cities[c], PRODUCTS[p], cur(R, v), '', ...(extra[i + 1] || [])]),
];
const repData = (R) => [
  ['Rep', 'Sales', 'Returns', 'Bonus', '', 'Bonus rule'],
  ...[[0, 12400, 1], [1, 9800, 0], [2, 15100, 3], [3, 10000, 2], [4, 22300, 1], [5, 7600, 4]].map(([p, s, r], i) => [R.people[p], cur(R, s), r, '', '', ...(i === 0 ? [`Sales of at least {money:10000} and 2 returns or fewer: 5% of sales`] : [])]),
];
const messyNames = () => [['Customer (raw)', 'Customer'], ['  jordan ellis'], ['MARIA SANTOS '], ['tyler  brooks'], [' aisha grant'], ['Daniel kim'], ['hannah   WRIGHT']];
const staffData = (R) => [
  ['Name', 'Team', 'Staff ID', '', 'Staff ID', 'Name'],
  ...[[0, 'Sales', 'E-1042'], [1, 'Finance', 'E-1107'], [2, 'Sales', 'E-1013'], [3, 'Ops', 'E-1150'], [4, 'Ops', 'E-1068'], [5, 'Finance', 'E-1121'], [6, 'Sales', 'E-1099']]
    .map(([p, tm, id], i) => [R.people[p], tm, id, '', ...(i < 3 ? [['E-1150', 'E-1013', 'E-1121'][i]] : [])]),
];
const unitsData = (R) => [
  ['City', 'Units', '', 'City', 'Orders over 10 units'],
  ...[[0, 12], [1, 4], [0, 25], [2, 9], [1, 18], [0, 7], [2, 30], [1, 11], [0, 15], [2, 3]].map(([c, u], i) => [R.cities[c], u, '', ...(i < 3 ? [R.cities[i]] : [])]),
];
const commissionData = (R) => [
  ['Rep', 'Sales', 'Rate', '', 'Rule'],
  ...[[0, 24500], [1, 8200], [2, 15000], [3, 19999], [4, 31000], [5, 9999]].map(([p, s], i) => [R.people[p], cur(R, s), '', '', ...([[`{money:20000} and over: 8%`], [`{money:10000} to {money:19999.99}: 5%`], ['Below that: 2%']][i] || [])]),
];
const dailyData = (R) => [
  ['Date', 'Customer', 'Amount', '', 'Month start', 'Total'],
  ...[['2026-01-04', 820], ['2026-01-17', 450], ['2026-01-29', 610], ['2026-02-02', 300], ['2026-02-14', 980], ['2026-02-27', 540], ['2026-03-03', 720], ['2026-03-19', 390], ['2026-03-31', 270]]
    .map(([d, v], i) => [d, R.people[i % 8], cur(R, v), '', ...(i < 3 ? [`2026-0${i + 1}-01`] : [])]),
];
const lastFirst = () => [['Name (Last, First)', 'First Last'], ['Ellis, Jordan'], ['Santos, Maria'], ['Brooks, Tyler'], ['Grant, Aisha'], ['Kim, Daniel'], ['Wright, Hannah']];

/* ---------------------------------------------------------------- interview sets */
export const INTERVIEW_SETS = [
  {
    id: 'classic', title: 'The classic five', minutes: 12,
    blurb: 'A lookup, SUMIFS, IF with AND, a PivotTable-style summary and text cleaning. Most Excel tests start with these.',
    tasks: [
      {
        id: 'iv-c1', topic: 'Lookup',
        prompt: 'In **D2**, look up each product\'s unit price from the price list in **F2:G6** (exact match). Fill down to D9.',
        book: sheet('Orders', lookupData, { widths: { B: 160, D: 100, F: 160 }, formats: { 'D2:D9': 'currency' }, answers: ['D2:D9'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=XLOOKUP(B2,$F$2:$F$6,$G$2:$G$6)', accept: [['XLOOKUP'], ['VLOOKUP'], ['INDEX', 'MATCH']] }],
        fill: { from: 'D2', to: 'D2:D9' },
      },
      {
        id: 'iv-c2', topic: 'SUMIFS',
        prompt: 'In **G2**, total the revenue for the city in **E2** and the product in **F2**. Fill down to G3.',
        book: sheet('Sales', (R) => salesData(R, [['City', 'Product', 'Revenue'], [R.cities[0], PRODUCTS[3]], [R.cities[1], PRODUCTS[0]]]), { widths: { A: 110, B: 160, E: 110, F: 160, G: 100 }, formats: { 'G2:G3': 'currency' }, answers: ['G2:G3'] }),
        start: 'G2',
        answers: [{ cell: 'G2', solution: '=SUMIFS($C$2:$C$13,$A$2:$A$13,E2,$B$2:$B$13,F2)', require: ['SUMIFS'] }],
        fill: { from: 'G2', to: 'G2:G3' },
      },
      {
        id: 'iv-c3', topic: 'IF logic',
        prompt: 'In **D2**, work out each rep\'s bonus using the rule in F2. Reps who miss either condition get 0. Fill down to D7.',
        book: sheet('Reps', repData, { widths: { A: 140, B: 100, D: 100, F: 460 }, formats: { 'D2:D7': 'currency' }, answers: ['D2:D7'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=IF(AND(B2>={m:10000},C2<=2),B2*5%,0)', require: ['IF'] }],
        fill: { from: 'D2', to: 'D2:D7' },
      },
      {
        id: 'iv-c4', topic: 'PivotTable-style summary',
        prompt: 'Build the summary a PivotTable would give: in **F2**, total revenue for the city in **E2** and the product in **F1**. Fill across and down to **H4**, with one formula.',
        book: sheet('Sales', (R) => salesData(R, [[' ', PRODUCTS[0], PRODUCTS[1], PRODUCTS[3]], [R.cities[0]], [R.cities[1]], [R.cities[2]]]), { widths: { A: 110, B: 160, E: 110, F: 130, G: 140, H: 130 }, formats: { 'F2:H4': 'currency' }, answers: ['F2:H4'] }),
        start: 'F2',
        answers: [{ cell: 'F2', solution: '=SUMIFS($C$2:$C$13,$A$2:$A$13,$E2,$B$2:$B$13,F$1)', require: ['SUMIFS'] }],
        fill: { from: 'F2', to: 'F2:H4' },
      },
      {
        id: 'iv-c5', topic: 'Text cleaning',
        prompt: 'In **B2**, clean the customer name: no extra spaces, and Proper Case. Fill down to B7.',
        book: sheet('Customers', messyNames, { widths: { A: 180, B: 160 }, answers: ['B2:B7'] }),
        start: 'B2',
        answers: [{ cell: 'B2', solution: '=PROPER(TRIM(A2))', require: ['TRIM'] }],
        fill: { from: 'B2', to: 'B2:B7' },
      },
    ],
  },
  {
    id: 'analyst', title: 'Analyst screen', minutes: 15,
    blurb: 'A left lookup, COUNTIFS, commission tiers, totals between dates and name reshaping. Harder than the first set.',
    tasks: [
      {
        id: 'iv-a1', topic: 'Lookup to the left',
        prompt: 'In **F2**, return the name for the staff ID in **E2**. The IDs are to the right of the names. Fill down to F4.',
        book: sheet('Staff', staffData, { widths: { A: 140, C: 90, E: 90, F: 140 }, answers: ['F2:F4'] }),
        start: 'F2',
        answers: [{ cell: 'F2', solution: '=INDEX($A$2:$A$8,MATCH(E2,$C$2:$C$8,0))', accept: [['INDEX', 'MATCH'], ['XLOOKUP']] }],
        fill: { from: 'F2', to: 'F2:F4' },
      },
      {
        id: 'iv-a2', topic: 'COUNTIFS',
        prompt: 'In **E2**, count the orders from the city in **D2** with **more than 10** units. Fill down to E4.',
        book: sheet('Orders', unitsData, { widths: { A: 110, D: 110, E: 170 }, answers: ['E2:E4'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=COUNTIFS($A$2:$A$11,D2,$B$2:$B$11,">10")', require: ['COUNTIFS'] }],
        fill: { from: 'E2', to: 'E2:E4' },
      },
      {
        id: 'iv-a3', topic: 'Tiered IF',
        prompt: 'In **C2**, give each rep\'s commission rate using the rule in E2:E4. Fill down to C7.',
        book: sheet('Commission', commissionData, { widths: { A: 140, B: 100, C: 80, E: 240 }, formats: { 'C2:C7': 'percent' }, answers: ['C2:C7'] }),
        start: 'C2',
        answers: [{ cell: 'C2', solution: '=IF(B2>={m:20000},8%,IF(B2>={m:10000},5%,2%))', accept: [['IF'], ['IFS'], ['XLOOKUP'], ['VLOOKUP']] }],
        fill: { from: 'C2', to: 'C2:C7' },
      },
      {
        id: 'iv-a4', topic: 'Totals between dates',
        prompt: 'In **F2**, total the amounts for the month that starts on the date in **E2** (from that date to the end of its month). Fill down to F4.',
        book: sheet('Payments', dailyData, { widths: { A: 110, B: 140, C: 100, E: 110, F: 110 }, formats: { 'F2:F4': 'currency' }, answers: ['F2:F4'] }),
        start: 'F2',
        answers: [{ cell: 'F2', solution: '=SUMIFS($C$2:$C$10,$A$2:$A$10,">="&E2,$A$2:$A$10,"<="&EOMONTH(E2,0))', accept: [['SUMIFS'], ['SUMPRODUCT']] }],
        fill: { from: 'F2', to: 'F2:F4' },
      },
      {
        id: 'iv-a5', topic: 'Reshaping text',
        prompt: 'Names are stored as **Last, First**. In **B2**, show them as **First Last**. Fill down to B7.',
        book: sheet('Names', lastFirst, { widths: { A: 180, B: 160 }, answers: ['B2:B7'] }),
        start: 'B2',
        answers: [{ cell: 'B2', solution: '=TRIM(MID(A2,FIND(",",A2)+1,99))&" "&LEFT(A2,FIND(",",A2)-1)' }],
        fill: { from: 'B2', to: 'B2:B7' },
      },
    ],
  },
];

/* ---------------------------------------------------------------- shortcuts
 * win/mac: [modifiers, key label, KeyboardEvent.code]. `reserved` marks combinations the browser keeps for itself
 * (new tab, close tab, new window, reload…): those are picked on an on-screen keyboard instead of pressed.
 */
export const SHORTCUTS = [
  { id: 'bold', what: 'Bold', win: [['Ctrl'], 'B', 'KeyB'], mac: [['Cmd'], 'B', 'KeyB'] },
  { id: 'undo', what: 'Undo', win: [['Ctrl'], 'Z', 'KeyZ'], mac: [['Cmd'], 'Z', 'KeyZ'] },
  { id: 'copy', what: 'Copy', win: [['Ctrl'], 'C', 'KeyC'], mac: [['Cmd'], 'C', 'KeyC'] },
  { id: 'fillDown', what: 'Fill down', win: [['Ctrl'], 'D', 'KeyD'], mac: [['Cmd'], 'D', 'KeyD'] },
  { id: 'fillRight', what: 'Fill right', win: [['Ctrl'], 'R', 'KeyR'], mac: [['Cmd'], 'R', 'KeyR'], reserved: { win: true, mac: true } },
  { id: 'abs', what: 'Cycle $ in a reference ($A$1, A$1, $A1)', win: [[], 'F4', 'F4'], mac: [['Cmd'], 'T', 'KeyT'], reserved: { mac: true } },
  { id: 'table', what: 'Make a Table', win: [['Ctrl'], 'T', 'KeyT'], mac: [['Cmd'], 'T', 'KeyT'], reserved: { win: true, mac: true } },
  { id: 'autosum', what: 'AutoSum', win: [['Alt'], '=', 'Equal'], mac: [['Cmd', 'Shift'], 'T', 'KeyT'], reserved: { mac: true } },
  { id: 'format', what: 'Format Cells', win: [['Ctrl'], '1', 'Digit1'], mac: [['Cmd'], '1', 'Digit1'] },
  { id: 'filter', what: 'Turn filters on or off', win: [['Ctrl', 'Shift'], 'L', 'KeyL'], mac: [['Cmd', 'Shift'], 'F', 'KeyF'] },
  { id: 'edge', what: 'Jump to the last filled cell below', win: [['Ctrl'], '↓', 'ArrowDown'], mac: [['Cmd'], '↓', 'ArrowDown'] },
  { id: 'selEdge', what: 'Select down to the last filled cell', win: [['Ctrl', 'Shift'], '↓', 'ArrowDown'], mac: [['Cmd', 'Shift'], '↓', 'ArrowDown'] },
  { id: 'selRow', what: 'Select the whole row', win: [['Shift'], 'Space', 'Space'], mac: [['Shift'], 'Space', 'Space'] },
  { id: 'today', what: 'Type today\'s date', win: [['Ctrl'], ';', 'Semicolon'], mac: [['Ctrl'], ';', 'Semicolon'] },
  { id: 'percent', what: 'Percent format', win: [['Ctrl', 'Shift'], '%', 'Digit5'], mac: [['Cmd', 'Shift'], '%', 'Digit5'] },
  { id: 'currency', what: 'Currency format', win: [['Ctrl', 'Shift'], '$', 'Digit4'], mac: [['Cmd', 'Shift'], '$', 'Digit4'] },
  { id: 'lineBreak', what: 'New line inside a cell', win: [['Alt'], 'Enter', 'Enter'], mac: [['Option'], 'Return', 'Enter'] },
  { id: 'insertFn', what: 'Insert Function', win: [['Shift'], 'F3', 'F3'], mac: [['Shift'], 'F3', 'F3'] },
  { id: 'newBook', what: 'New workbook', win: [['Ctrl'], 'N', 'KeyN'], mac: [['Cmd'], 'N', 'KeyN'], reserved: { win: true, mac: true } },
  { id: 'close', what: 'Close the workbook', win: [['Ctrl'], 'W', 'KeyW'], mac: [['Cmd'], 'W', 'KeyW'], reserved: { win: true, mac: true } },
  { id: 'vba', what: 'Open the Visual Basic editor', win: [['Alt'], 'F11', 'F11'], mac: [['Option'], 'F11', 'F11'] },
];
/** Keys offered on the on-screen keyboard (besides the right one) for browser-reserved shortcuts. */
export const PICK_KEYS = ['T', 'W', 'N', 'R', 'L', 'D', 'F4', '='];

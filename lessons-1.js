/* Level 1: Foundations (lessons-1.js). Pure data: lessons can be added, reordered or translated here.
 * Text may use region tokens from regions.js: {money:1200} {date:2026-01-15} {dateFmt} {city:0} {num:46023} ...
 * Every task's reference solution is checked in all three regions by tests.html.
 * Version tags: all functions and features here work in every Excel version (Microsoft support pages for
 * SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, sorting, filtering, Freeze Panes and charts list Excel 2016 and later,
 * Excel for the web and Microsoft 365).
 */
import { orderLog, poLines, stockList, priceList, shipments, rateCard, productReport, marginTable, purchaseOrders, monthlySales, categorySales, shopBudget, SUPPLIERS } from './datasets.js';

const sheet = (name, data, extra = {}) => ({ sheets: [{ name, data, ...extra }] });

export default {
  level: 1,
  title: 'Foundations',
  tier: 'Beginner',
  blurb: 'Cells, formulas, references, formats, sorting and your first chart.',
  /* Placement test: 4 questions per level. Getting 3 or more right skips the level. */
  placement: [
    { q: 'C2 holds =B2*$G$1. You copy it to C3. What does C3 hold?', options: ['=B3*$G$2', '=B3*$G$1', '=B2*$G$1', '=C3*$G$1'], answer: 1 },
    { q: 'Which function counts cells that hold names (text)?', options: ['COUNT', 'SUM', 'COUNTA', 'MAX'], answer: 2 },
  ],
  lessons: [
    /* ------------------------------------------------------------------ 1.1 */
    {
      id: '1.1', title: 'Cells, ranges and dates', version: 'all', minutes: 9,
      hook: {
        question: 'How many days did each order take to arrive?',
        context: 'Your first job is a purchase order log. Before any formulas, you need to know how a spreadsheet stores what you type, especially dates.',
      },
      concept: {
        title: 'Every cell has an address. Every date is a number.',
        points: [
          'Columns are letters and rows are numbers. Column C, row 7 is cell **C7**.',
          'A range is a block of cells written first:last. **A1:C3** is 9 cells.',
          'Text lines up on the left and numbers on the right. A number on the left was probably stored as text.',
          'A date is a count of days since 1 January 1900. {date:2026-01-01} is really **{num:46023}**, which is why you can subtract one date from another.',
        ],
        diagram: 'cells-dates',
      },
      watch: {
        book: sheet('Orders', orderLog, { widths: { A: 150, C: 108, D: 108 }, formats: { 'E2:E4': 'general' } }),
        script: [
          { do: 'select', cell: 'A3' }, { do: 'say', text: 'Text sits on the left of its cell.' },
          { do: 'select', cell: 'B3' }, { do: 'say', text: 'Numbers sit on the right.' },
          { do: 'select', cell: 'C2' }, { do: 'say', text: 'This looks like a date…' },
          { do: 'format', range: 'C2', format: 'general' },
          { do: 'say', text: '…but underneath, {date:2026-01-05} is the number {num:46027}.' },
          { do: 'format', range: 'C2', format: 'date' },
          { do: 'select', cell: 'E2' }, { do: 'say', text: 'So Days is a subtraction: =D2-C2 gives 14.' },
        ],
      },
      guided: {
        id: '1.1-g',
        prompt: 'A new order just came in. In row 5 type **Copper kettle**, the quantity **24**, and the order date **{date:2026-02-03}**.',
        book: sheet('Orders', orderLog, { widths: { A: 150, C: 108, D: 108 }, answers: ['A5', 'B5', 'C5'] }),
        start: 'A5',
        answers: [
          { cell: 'A5', solution: 'Copper kettle', kind: 'text' },
          { cell: 'B5', solution: '24', kind: 'number' },
          { cell: 'C5', solution: '{date:2026-02-03}', kind: 'date' },
        ],
        hints: [
          'Click A5 and just start typing. Press Tab to move one cell to the right.',
          'Type the date the way your region writes it: {dateFmt}.',
          'Copper kettle → Tab → 24 → Tab → {date:2026-02-03} → Enter',
        ],
      },
      challenge: {
        id: '1.1-c',
        prompt: 'The kettles arrived on **{date:2026-02-10}**. Record that in D5, then show in E5 how many days they took. The rows above show how.',
        book: sheet('Orders', (R) => [...orderLog(R), ['Copper kettle', 24, '2026-02-03']], { widths: { A: 150, C: 108, D: 108 }, answers: ['D5', 'E5'] }),
        start: 'D5',
        answers: [
          { cell: 'D5', solution: '{date:2026-02-10}', kind: 'date' },
          { cell: 'E5', solution: '=D5-C5' },
        ],
        hints: [
          'A date goes in like any other entry. Then look at the formula in E4.',
          'Days = received date minus ordered date, written as a formula that starts with =.',
          'D5: {date:2026-02-10}   E5: =D5-C5',
        ],
      },
      quiz: [
        { q: 'Which cell is in column D, row 12?', options: ['D12', '12D', 'R12C4', 'D:12'], answer: 0, why: 'Column letter first, then row number.' },
        { q: 'Why can a spreadsheet subtract one date from another?', options: ['There is a hidden date calculator', 'Dates are stored as numbers: days since 1900', 'Dates are text and get converted', 'It only works inside tables'], answer: 1, why: 'Underneath, {date:2026-01-01} is {num:46023}. Subtracting two dates subtracts two numbers.' },
        { spot: true, q: 'A teammate typed **{badDate}** into C6. It sits on the left, and =D6-C6 shows #VALUE!. What went wrong?', options: ['The column is too narrow', 'Dates can never be subtracted', 'Day and month are the wrong way round for {dateFmt}, so it was stored as text', 'C6 needs to be bold'], answer: 2, why: 'It doesn\'t match your region\'s date order, so the spreadsheet kept it as text, and you can\'t do maths with text.' },
      ],
      recap: {
        formula: '=D2-C2',
        formulaNote: 'Dates are numbers, so you can subtract them.',
        shortcut: { win: 'Ctrl+;', mac: 'Ctrl+;', what: 'Type today\'s date' },
        mistake: 'Typing a date in the wrong order for your region stores it as text.',
      },
    },

    /* ------------------------------------------------------------------ 1.2 */
    {
      id: '1.2', title: 'First formulas', version: 'all', minutes: 10,
      hook: { question: 'What does this purchase order cost, line by line?', context: 'Four lines, four quantities, four unit costs. A formula does the maths and updates when any number changes.' },
      concept: {
        title: 'A formula starts with = and does the maths for you',
        points: [
          'Start with **=**, then use **+ − * /** and **^** (to the power of).',
          'Point at cells instead of typing numbers: **=B2*C2** updates by itself when the data changes.',
          'Order of operations: brackets, then ^, then * and /, then + and − (BODMAS or PEMDAS).',
          '**=2+3*4** is 14, not 20. Want the addition first? Use brackets: **=(2+3)*4**.',
        ],
        diagram: 'precedence',
      },
      watch: {
        book: sheet('PO 1045', poLines, { widths: { A: 170 }, formats: { 'C2:D5': 'currency' } }),
        script: [
          { do: 'select', cell: 'D2' }, { do: 'say', text: 'Line total = quantity × unit cost.' },
          { do: 'type', cell: 'D2', text: '=B2*C2' },
          { do: 'say', text: 'Each reference gets its own colour, and a matching border on the grid.' },
          { do: 'select', cell: 'D2' }, { do: 'say', text: 'Change B2 and D2 updates by itself.' },
        ],
      },
      guided: {
        id: '1.2-g',
        prompt: 'Fill in the line totals for rows 3, 4 and 5. Write each formula yourself.',
        book: sheet('PO 1045', poLines, { widths: { A: 170 }, formats: { 'C2:D5': 'currency' }, formulas: { D2: '=B2*C2' }, answers: ['D3:D5'] }),
        start: 'D3',
        answers: [{ cell: 'D3', solution: '=B3*C3' }, { cell: 'D4', solution: '=B4*C4' }, { cell: 'D5', solution: '=B5*C5' }],
        hints: [
          'Each line total multiplies the quantity by the unit cost on the same row.',
          'Use * to multiply, and start with =. Click the cells to put them in.',
          'D3: =B3*__   D4: =__*C4   D5: =__*__',
        ],
      },
      challenge: {
        id: '1.2-c',
        prompt: 'The shop adds a **{pct:0.4} markup** (in G1) to the unit cost. In E2, work out the kettle\'s selling price: unit cost × (1 + markup).',
        book: sheet('PO 1045', (R) => poLines(R).map((row, i) => (i === 0 ? [...row, 'Selling price', 'Markup', { v: 0.4, fmt: 'percent' }] : row)),
          { widths: { A: 170, E: 110 }, formats: { 'C2:E5': 'currency' }, formulas: { D2: '=B2*C2', D3: '=B3*C3', D4: '=B4*C4', D5: '=B5*C5' }, answers: ['E2'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=C2*(1+G1)' }],
        hints: [
          'Selling price = unit cost × (1 + markup). Which part has to happen first?',
          'Wrap 1+G1 in brackets so it is worked out before the multiplication.',
          'E2: =C2*(1+__)',
        ],
      },
      quiz: [
        { q: 'What does =2+3*4 return?', options: ['20', '14', '24', '9'], answer: 1, why: 'Multiplication first: 3*4 = 12, then 2+12 = 14.' },
        { q: 'An item costs 200. Which formula gives its price after two years of 5% increases?', options: ['=200*1+5%^2', '=200*(1+5%)*2', '=200*(1+5%)^2', '=200+5%*2'], answer: 2, why: '(1+5%) is the yearly growth; ^2 applies it twice. The brackets make the growth happen before the power.' },
        { spot: true, q: 'To average three costs, someone wrote **=B2+B3+B4/3**. What is wrong?', options: ['Only B4 is divided by 3. It needs brackets: =(B2+B3+B4)/3', 'It should use ÷ instead of /', 'B2 should be $B$2', 'Nothing, it is correct'], answer: 0, why: 'Division happens before addition, so only B4 gets divided.' },
      ],
      recap: {
        formula: '=(B2+B3)/2', formulaNote: 'Brackets go first.',
        shortcut: { win: 'F2', mac: 'Ctrl+U', what: 'Edit the active cell' },
        mistake: 'Leaving out brackets: =B2+B3/2 divides only B3.',
      },
    },

    /* ------------------------------------------------------------------ 1.3 */
    {
      id: '1.3', title: 'SUM, AVERAGE, MIN, MAX and COUNT', version: 'all', minutes: 11,
      hook: { question: 'How much stock do we hold, and what is running low?', context: 'Eight products, eight counts, two of them not counted yet. One function per question answers all of it.' },
      concept: {
        title: 'A function is a named, built-in calculation',
        points: [
          'A function takes a range and returns one answer: **=SUM(C2:C9)**.',
          '**SUM** adds, **AVERAGE** finds the mean, **MIN** and **MAX** find the smallest and largest.',
          '**COUNT** counts cells that hold numbers. **COUNTA** counts cells that aren\'t empty, text included.',
          '**AutoSum** (Alt+= on Windows, Cmd+Shift+T on Mac) writes the SUM for you and guesses the range. Always check its guess.',
        ],
        diagram: 'function-funnel',
      },
      watch: {
        book: sheet('Stock', (R) => stockLayout(R), { widths: { B: 170, C: 110, F: 150 }, formats: { 'D2:D9': 'currency', 'G2': 'currency', 'G4': 'currency' } }),
        script: [
          { do: 'select', cell: 'C10' }, { do: 'say', text: 'AutoSum looks up the column for numbers…' },
          { do: 'autosum', cell: 'C10' },
          { do: 'say', text: '…and writes =SUM(C2:C9). The "not counted" text is skipped.' },
          { do: 'select', cell: 'G2' }, { do: 'say', text: 'Other functions work the same way: name, bracket, range.' },
          { do: 'type', cell: 'G2', text: '=AVERAGE(D2:D9)' },
        ],
      },
      guided: {
        id: '1.3-g',
        prompt: 'Fill in three answers: the **total units** in C10, the **average unit cost** in G2 and the **lowest stock level** in G3.',
        book: sheet('Stock', (R) => stockLayout(R), { widths: { B: 170, C: 110, F: 150 }, formats: { 'D2:D9': 'currency', 'G2': 'currency', 'G4': 'currency' }, answers: ['C10', 'G2', 'G3'] }),
        start: 'C10',
        answers: [
          { cell: 'C10', solution: '=SUM(C2:C9)', require: ['SUM'] },
          { cell: 'G2', solution: '=AVERAGE(D2:D9)', require: ['AVERAGE'] },
          { cell: 'G3', solution: '=MIN(C2:C9)', require: ['MIN'] },
        ],
        hints: [
          'Each answer is one function applied to one column of the table.',
          'Use SUM for the total, AVERAGE for the average and MIN for the lowest.',
          'C10: =SUM(C2:__)   G2: =AVERAGE(__:D9)   G3: =MIN(__)',
        ],
      },
      challenge: {
        id: '1.3-c',
        prompt: 'Finish the summary: the **highest unit cost** (G4), how many **products are listed** (G5) and how many **have been counted** (G6).',
        book: sheet('Stock', (R) => stockLayout(R), { widths: { B: 170, C: 110, F: 150 }, formats: { 'D2:D9': 'currency', 'G2': 'currency', 'G4': 'currency' }, formulas: { C10: '=SUM(C2:C9)', G2: '=AVERAGE(D2:D9)', G3: '=MIN(C2:C9)' }, answers: ['G4', 'G5', 'G6'] }),
        start: 'G4',
        answers: [
          { cell: 'G4', solution: '=MAX(D2:D9)', require: ['MAX'] },
          { cell: 'G5', solution: '=COUNTA(B2:B9)', require: ['COUNTA'] },
          { cell: 'G6', solution: '=COUNT(C2:C9)', require: ['COUNT'] },
        ],
        hints: [
          'Products listed means names, which are text. Counted means a number was entered.',
          'MAX for the highest. COUNTA counts text; COUNT only counts numbers.',
          'G4: =MAX(__)   G5: =COUNTA(B2:__)   G6: =COUNT(__:C9)',
        ],
      },
      quiz: [
        { q: 'B2:B6 holds 10, "n/a", 20, (blank), 30. What does =COUNT(B2:B6) return?', options: ['5', '4', '3', '60'], answer: 2, why: 'COUNT only counts the three numbers. "n/a" is text and the blank is empty.' },
        { q: 'Which keys insert AutoSum in Excel for Windows?', options: ['Ctrl+S', 'Alt+=', 'F4', 'Ctrl+Shift+S'], answer: 1, why: 'Alt+= on Windows. On a Mac it is Cmd+Shift+T.' },
        { spot: true, q: 'Row 10 holds the total. Someone writes **=AVERAGE(C2:C10)** for the average stock. What is wrong?', options: ['AVERAGE can\'t take a range', 'The range includes the total row, so the average comes out far too high', 'It should be =MEAN(C2:C10)', 'C2 needs a $'], answer: 1, why: 'Stop the range at the last data row: =AVERAGE(C2:C9).' },
      ],
      recap: {
        formula: '=SUM(C2:C9)', formulaNote: '=COUNTA(B2:B9) counts names; =COUNT(C2:C9) counts numbers.',
        shortcut: { win: 'Alt+=', mac: 'Cmd+Shift+T', what: 'AutoSum' },
        mistake: 'Including the total row in your range.',
      },
    },

    /* ------------------------------------------------------------------ 1.4 */
    {
      id: '1.4', title: 'Relative and absolute references', version: 'all', minutes: 14, star: true,
      hook: { question: 'Prices go up 8% next month. What will every product cost?', context: 'Eight products, one increase rate. You will write one formula, copy it down, and use $ to keep the rate in place.' },
      concept: {
        title: 'When you copy a formula, its references move unless you pin them',
        points: [
          '**Relative** (A1) moves with the copy: one row down, A1 becomes A2.',
          '**Absolute** ($A$1) is pinned. It always points at A1, which is what a rate or a total needs.',
          '**Mixed**: A$1 pins the row, $A1 pins the column. Use them for tables you fill both down and across.',
          'While editing a reference, press **F4** (Mac: Cmd+T) to cycle A1 → $A$1 → A$1 → $A1.',
        ],
        diagram: 'ref-playground',
      },
      watch: {
        book: sheet('Prices', priceList, { widths: { A: 170, B: 120, C: 110, F: 130 }, formats: { 'B2:C9': 'currency' } }),
        script: [
          { do: 'select', cell: 'C2' }, { do: 'say', text: 'New price = current price × (1 + increase).' },
          { do: 'type', cell: 'C2', text: '=B2*(1+G1)' },
          { do: 'say', text: 'Now drag the fill handle down to copy it.' },
          { do: 'fill', from: 'C2', to: 'C2:C9' },
          { do: 'say', text: 'Below C2, the prices did not go up.' },
          { do: 'evaluate', cell: 'C3' },
          { do: 'say', text: 'C3 points at G2, which is empty. The rate cell moved when we copied.' },
          { do: 'type', cell: 'C2', text: '=B2*(1+G1|F4|)' },
          { do: 'say', text: 'F4 pins it: $G$1. Fill down again…' },
          { do: 'fill', from: 'C2', to: 'C2:C9' },
          { do: 'say', text: '…and every row uses the same rate.' },
        ],
      },
      guided: {
        id: '1.4-g',
        prompt: 'Work out the **shipping cost** of every order: weight × the rate in G1. Write one formula in C2 and fill it down to C10.',
        book: sheet('Shipping', shipments, { widths: { B: 110, C: 120, F: 120 }, formats: { 'C2:C10': 'currency', G1: 'currency' }, answers: ['C2:C10'] }),
        start: 'C2',
        answers: [{ cell: 'C2', solution: '=B2*$G$1' }],
        fill: { from: 'C2', to: 'C2:C10' },
        hints: [
          'Every row needs the same rate, and the rate is in one cell, G1.',
          'Lock G1 with $ so it doesn\'t move when copied (press F4): $G$1.',
          'C2: =B2*$G$1, then drag the fill handle down to C10.',
        ],
      },
      challenge: {
        id: '1.4-c',
        prompt: 'Build the whole rate card with **one formula**: cost = weight (column A) × the zone\'s rate (row 2). Write it in B3 so it can be filled right and down to E8.',
        book: sheet('Rate card', (R) => [['Weight ({unit})', 'Zone 1', 'Zone 2', 'Zone 3', 'Zone 4'], ['Rate per {unit}', ...rateCard(R)[1].slice(1)], ...rateCard(R).slice(2)],
          { widths: { A: 130 }, formats: { 'B2:E8': 'currency' }, answers: ['B3:E8'] }),
        start: 'B3',
        answers: [{ cell: 'B3', solution: '=$A3*B$2' }],
        fill: { from: 'B3', to: 'B3:E8' },
        hints: [
          'Filling right, the weight must stay in column A. Filling down, the rate must stay in row 2.',
          'Use mixed references: pin the column of A3 ($A3) and the row of B2 (B$2).',
          'B3: =$A3*B$2. Fill right to E3, then select B3:E3 and fill down to row 8.',
        ],
      },
      quiz: [
        { q: 'C2 holds =B2*$G$1. You copy it to C5. What does C5 hold?', options: ['=B5*$G$4', '=B5*$G$1', '=B2*$G$1', '=E5*$G$1'], answer: 1, why: 'B2 is relative, so it moves down 3 rows. $G$1 is pinned.' },
        { q: 'Which reference keeps the row fixed but lets the column change?', options: ['$A1', '$A$1', 'A$1', 'A1'], answer: 2, why: 'The $ sits in front of whatever it pins. A$1 pins row 1.' },
        { spot: true, q: 'C2:C9 uses **=B2*(1+G1)** filled down. Only C2 shows the increase. Why?', options: ['The fill handle is broken', 'G1 moved to G2, G3… when filled. It needs $: $G$1', 'B2 should be $B$2', 'You can\'t multiply by a percentage'], answer: 1, why: 'The copies point at empty cells below G1, so they add 0%.' },
      ],
      recap: {
        formula: '=B2*(1+$G$1)', formulaNote: 'Mixed for two-way tables: =$A3*B$2',
        shortcut: { win: 'F4', mac: 'Cmd+T', what: 'Cycle the $ signs in a reference' },
        mistake: 'Forgetting $ on a rate or total, so the copies point at empty cells.',
      },
    },

    /* ------------------------------------------------------------------ 1.5 */
    {
      id: '1.5', title: 'Number formats', version: 'all', minutes: 9,
      hook: { question: 'The report says 0.312 and 48250.5. How do we make it readable without changing the numbers?', context: 'A number format changes how a value looks. The value itself stays the same.' },
      concept: {
        title: 'Formats change how a number looks, never what it is',
        points: [
          'The value stays the same; only the display changes. Watch the formula bar.',
          '**Currency** adds the symbol and two decimals. **Percent** shows 0.125 as 12.5%.',
          'Your region sets the separators: US 1,234,567.89 · India 12,34,567.89 (lakh and crore) · Europe 1.234.567,89.',
          'Dates are numbers in a date format: format {num:46023} as a date and it shows {date:2026-01-01}.',
        ],
        diagram: 'format-lens',
      },
      watch: {
        book: sheet('Report', productReport, { widths: { A: 150, B: 130 } }),
        script: [
          { do: 'select', range: 'B2:B7' }, { do: 'say', text: 'Revenue is money, so it gets the Currency format.' },
          { do: 'format', range: 'B2:B7', format: 'currency' },
          { do: 'select', cell: 'B2' }, { do: 'say', text: 'The cell shows the format; the formula bar still shows the real number.' },
          { do: 'format', range: 'B2:B7', format: 'currency', decimals: 0 },
          { do: 'say', text: 'Fewer decimals: rounder on screen, still exact underneath.' },
        ],
      },
      guided: {
        id: '1.5-g',
        prompt: 'Make the report readable: **Revenue** as currency, **Margin** as a percentage with **1 decimal**, and **Launched** as dates.',
        book: sheet('Report', productReport, { widths: { A: 150, B: 130 } }),
        start: 'B2',
        checks: [
          { type: 'format', range: 'B2:B7', format: 'currency' },
          { type: 'format', range: 'C2:C7', format: 'percent', decimals: 1 },
          { type: 'format', range: 'D2:D7', format: 'date' },
        ],
        solve: [
          { do: 'format', range: 'B2:B7', format: 'currency' },
          { do: 'format', range: 'C2:C7', format: 'percent', decimals: 1 },
          { do: 'format', range: 'D2:D7', format: 'date' },
        ],
        hints: [
          'Select a whole column of numbers first, then choose a format in the toolbar.',
          'Revenue → Currency. Margin → Percent, then More decimals once. Launched → Date.',
          'B2:B7 Currency · C2:C7 Percent + 1 decimal · D2:D7 Date',
        ],
      },
      challenge: {
        id: '1.5-c',
        prompt: 'Work out each product\'s **margin** (profit ÷ revenue) in D2:D7 with one formula filled down, then show it as a percentage with **1 decimal**.',
        book: sheet('Margins', marginTable, { widths: { A: 150, B: 120, C: 120 }, formats: { 'B2:C7': 'currency' }, answers: ['D2:D7'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=C2/B2' }],
        fill: { from: 'D2', to: 'D2:D7' },
        checks: [{ type: 'format', range: 'D2:D7', format: 'percent', decimals: 1 }],
        solve: [
          { do: 'type', cell: 'D2', text: '=C2/B2' }, { do: 'fill', from: 'D2', to: 'D2:D7' },
          { do: 'format', range: 'D2:D7', format: 'percent', decimals: 1 },
        ],
        hints: [
          'Margin is the part (profit) divided by the whole (revenue). Formatting comes after.',
          'Divide, fill down, then use Percent and More decimals. Don\'t multiply by 100.',
          'D2: =C2/__, fill to D7, then Percent with 1 decimal.',
        ],
      },
      quiz: [
        { q: 'A cell holds 0.07. You apply Percent format. What does it show?', options: ['0.07%', '7%', '700%', '0.07'], answer: 1, why: 'Percent shows the value × 100 with a % sign. The value is still 0.07.' },
        { q: 'In Indian number style, how does 1234567 look?', options: ['1,234,567', '1.234.567', '12,34,567', '123,4567'], answer: 2, why: 'Indian grouping: the last three digits, then groups of two (lakh, crore).' },
        { spot: true, q: 'Margin is **=C2/B2*100**, formatted as a percentage. It shows 3120.0%. What is wrong?', options: ['It should be =B2/C2', 'Don\'t multiply by 100. The % format already does that', 'Percentages can\'t have decimals', 'It needs $ signs'], answer: 1, why: 'Keep the value as 0.312 and let the format show 31.2%.' },
      ],
      recap: {
        formula: '0.125 → 12.5%', formulaNote: 'Format, not formula: the value doesn\'t change.',
        shortcut: { win: 'Ctrl+Shift+%', mac: 'Ctrl+Shift+%', what: 'Percent format' },
        mistake: 'Multiplying by 100 and then applying Percent.',
      },
    },

    /* ------------------------------------------------------------------ 1.6 */
    {
      id: '1.6', title: 'Sort, filter and freeze', version: 'all', minutes: 9,
      hook: { question: 'Which supplier keeps us waiting longest, and can we see one city\'s orders on their own?', context: 'Twelve purchase orders in no particular order. Sort, filter and freeze panes answer both questions.' },
      concept: {
        title: 'Reorder, narrow down, keep your headers',
        points: [
          '**Sort** reorders whole rows, so each order keeps its own supplier, date and value.',
          '**Filter** hides rows that don\'t match. Nothing is deleted: clear the filter and they come back.',
          '**Freeze the top row** so the headers stay put while you scroll.',
          'Use the ▾ button in a header cell to sort or filter that column.',
        ],
        diagram: 'sort-filter',
      },
      watch: {
        book: poBook(),
        script: [
          { do: 'say', text: 'Use the ▾ on Lead time to sort it.' },
          { do: 'sort', range: 'A2:F13', col: 'E', order: 'desc' },
          { do: 'say', text: 'Longest lead time first. Every row moved as one.' },
          { do: 'filter', range: 'A1:F13', col: 'C', values: ['{city:0}'] },
          { do: 'say', text: 'Now only {city:0} orders show. The others are hidden, not gone.' },
          { do: 'freeze' },
          { do: 'say', text: 'Top row frozen: the headers stay visible as you scroll.' },
        ],
      },
      guided: {
        id: '1.6-g',
        prompt: 'Sort the orders by **Value**, largest first.',
        book: poBook(),
        start: 'F1',
        checks: [{ type: 'sorted', range: 'A2:F13', col: 'F', colName: 'Value', order: 'desc' }],
        solve: [{ do: 'sort', range: 'A2:F13', col: 'F', order: 'desc' }],
        hints: ['Each header cell has a ▾ button.', 'Open ▾ on Value and choose the largest-first sort.', 'Value ▾ → Sort largest to smallest'],
      },
      challenge: {
        id: '1.6-c',
        prompt: '**' + SUPPLIERS[2] + '** is late again. Show only their orders, **oldest order first**, and freeze the header row.',
        book: poBook(),
        start: 'B1',
        checks: [
          { type: 'filtered', range: 'A1:F13', col: 'B', colName: 'Supplier', values: [SUPPLIERS[2]] },
          { type: 'sorted', range: 'A2:F13', col: 'D', colName: 'Ordered', order: 'asc' },
          { type: 'frozen' },
        ],
        solve: [
          { do: 'filter', range: 'A1:F13', col: 'B', values: [SUPPLIERS[2]] },
          { do: 'sort', range: 'A2:F13', col: 'D', order: 'asc' },
          { do: 'freeze' },
        ],
        hints: [
          'Three steps: filter the Supplier column, sort the Ordered column, freeze the top row.',
          'Supplier ▾ → tick only ' + SUPPLIERS[2] + '. Ordered ▾ → oldest first. Then Freeze top row.',
          'Filter B = ' + SUPPLIERS[2] + ' · Sort D oldest → newest · Freeze top row',
        ],
      },
      quiz: [
        { q: 'What happens to rows that a filter hides?', options: ['They are deleted', 'They move to a new sheet', 'They are hidden until you clear the filter', 'They are sorted to the bottom'], answer: 2, why: 'Filtering only hides. The data is untouched.' },
        { q: 'Why should a sort move whole rows?', options: ['It is faster', 'So each order keeps its own supplier, date and value', 'It isn\'t necessary', 'To keep the colours'], answer: 1, why: 'A row is one record. Splitting it scrambles the data.' },
        { spot: true, q: 'Someone sorted **only the Value column**, largest first. What is wrong now?', options: ['Nothing', 'The values no longer belong to the right orders', 'The header row disappears', 'Values turn into text'], answer: 1, why: 'Every other column stayed put, so each value now sits next to the wrong order.' },
      ],
      recap: {
        formula: 'Sort & Filter (▾)', formulaNote: 'Sort whole rows; filters hide, never delete.',
        shortcut: { win: 'Ctrl+Shift+L', mac: 'Cmd+Shift+F', what: 'Turn filters on or off' },
        mistake: 'Sorting one column on its own, which scrambles the rows.',
      },
    },

    /* ------------------------------------------------------------------ 1.7 */
    {
      id: '1.7', title: 'Your first chart', version: 'all', minutes: 9,
      hook: { question: 'Monday\'s meeting: which months were strongest?', context: 'A chart shows the answer faster than a table of numbers, if you choose the right type.' },
      concept: {
        title: 'Pick the chart from the question you\'re answering',
        points: [
          'Comparing categories? A **column** or **bar** chart.',
          'A trend over time? A **line** chart.',
          'Parts of a whole, with only a few parts? A **pie**. Use a pie only in that case.',
          'Skip the pie with more than about 5 slices, with values that don\'t add up to a whole, or for changes over time.',
        ],
        diagram: 'chart-chooser',
      },
      watch: {
        book: sheet('Sales', monthlySales, { widths: { B: 120 } }),
        script: [
          { do: 'select', range: 'A1:B13' }, { do: 'say', text: 'Select the data, headers included.' },
          { do: 'chart', chart: 'column', range: 'A1:B13' },
          { do: 'say', text: 'Columns compare the months one by one…' },
          { do: 'chart', chart: 'line', range: 'A1:B13' },
          { do: 'say', text: '…while a line shows the trend: sales rise toward the holidays.' },
        ],
      },
      guided: {
        id: '1.7-g',
        prompt: 'Show how sales moved through the year with the **best chart for a trend**. Use the whole table, headers included.',
        book: sheet('Sales', monthlySales, { widths: { B: 120 } }),
        start: 'A1',
        checks: [{ type: 'chart', types: ['line'], range: 'A1:B13', why: { column: 'g.chartTrend', bar: 'g.chartTrend', pie: 'g.chartPieTime' } }],
        solve: [{ do: 'chart', chart: 'line', range: 'A1:B13' }],
        hints: ['Ask: is this a comparison, a trend, or parts of a whole?', 'Twelve months in order is a trend over time: use a line chart.', 'Select A1:B13 → Chart → Line → Place chart'],
      },
      challenge: {
        id: '1.7-c',
        prompt: 'Compare sales across the **8 product categories**. Pick the chart that makes the comparison easiest.',
        book: sheet('Categories', categorySales, { widths: { A: 130, B: 120 } }),
        start: 'A1',
        checks: [{ type: 'chart', types: ['column', 'bar'], range: 'A1:B9', why: { pie: 'g.chartPieMany', line: 'g.chartLineCategories' } }],
        solve: [{ do: 'chart', chart: 'bar', range: 'A1:B9' }],
        hints: ['These are separate categories, not a timeline.', 'Comparing categories calls for a column or bar chart. Eight slices is too many for a pie.', 'Select A1:B9 → Chart → Column (or Bar) → Place chart'],
      },
      quiz: [
        { q: 'Store, online and wholesale sales make up 100% of revenue. Which chart can show that?', options: ['Line', 'Pie', 'Scatter', 'None of these'], answer: 1, why: 'Three parts of one whole is exactly what a pie is for.' },
        { q: 'Which chart shows 12 months of sales as a trend?', options: ['Pie', 'Line', 'Bar with 12 colours', 'Doughnut'], answer: 1, why: 'Lines connect points in time, so the eye follows the direction.' },
        { spot: true, q: 'A pie chart shows sales for each of the **12 months**. What is wrong?', options: ['Pies can\'t show money', 'Too many slices, and months are a trend. Use a line chart', 'It needs a legend', 'Nothing'], answer: 1, why: 'Twelve thin slices are hard to compare, and a pie hides the order of time.' },
      ],
      recap: {
        formula: 'compare → column · trend → line · parts → pie', formulaNote: 'Choose the chart from the question.',
        shortcut: { win: 'Ctrl+A', mac: 'Cmd+A', what: 'Select the whole table' },
        mistake: 'A pie chart with too many slices.',
      },
    },
  ],

  /* ------------------------------------------------------------------ Capstone */
  capstone: {
    id: '1.cap', title: 'Capstone: a monthly shop budget', minutes: 15, version: 'all',
    intro: 'Larkhill Home, a small homeware shop in {city:3}, needs its monthly budget finished before a meeting with the bank. Everything from Level 1 comes together here.',
    task: {
      id: '1.cap-t',
      prompt: 'Finish the budget. Work through the checklist in any order.',
      book: { sheets: [{ name: 'Budget', data: shopBudget, widths: { A: 170, B: 130, C: 130 }, answers: ['B7', 'B15', 'B17', 'C10:C14'] }] },
      start: 'B7',
      parts: [
        { label: 'Total income in B7', answers: [{ cell: 'B7', solution: '=SUM(B4:B6)', require: ['SUM'] }] },
        { label: 'Total expenses in B15', answers: [{ cell: 'B15', solution: '=SUM(B10:B14)', require: ['SUM'] }] },
        { label: 'Net profit in B17 (income − expenses)', answers: [{ cell: 'B17', solution: '=B7-B15' }] },
        { label: 'Each expense as % of total expenses, C10:C14, one formula filled down', answers: [{ cell: 'C10', solution: '=B10/$B$15' }], fill: { from: 'C10', to: 'C10:C14' } },
        {
          label: 'Money as currency; the % column as percentages',
          checks: [
            { type: 'format', range: 'B4:B7', format: 'currency' }, { type: 'format', range: 'B10:B15', format: 'currency' },
            { type: 'format', range: 'B17', format: 'currency' }, { type: 'format', range: 'C10:C14', format: 'percent' },
          ],
        },
        { label: 'A chart of the expenses (A9:B14)', checks: [{ type: 'chart', types: ['column', 'bar', 'pie'], range: 'A9:B14', why: { line: 'g.chartLineCategories' } }] },
      ],
      solve: [
        { do: 'type', cell: 'B7', text: '=SUM(B4:B6)' }, { do: 'type', cell: 'B15', text: '=SUM(B10:B14)' }, { do: 'type', cell: 'B17', text: '=B7-B15' },
        { do: 'type', cell: 'C10', text: '=B10/$B$15' }, { do: 'fill', from: 'C10', to: 'C10:C14' },
        { do: 'format', range: 'B4:B7', format: 'currency' }, { do: 'format', range: 'B10:B15', format: 'currency' },
        { do: 'format', range: 'B17', format: 'currency' }, { do: 'format', range: 'C10:C14', format: 'percent' },
        { do: 'chart', chart: 'column', range: 'A9:B14' },
      ],
      hints: [
        'Totals first (SUM), then net profit, then the % column. Formats and the chart come last.',
        'The % column divides each expense by the total. That total must be pinned with $ before you fill down.',
        'B7 =SUM(B4:B6) · B15 =SUM(B10:B14) · B17 =B7-B15 · C10 =B10/$B$15 → fill to C14 · formats · chart of A9:B14',
      ],
    },
  },
};

/* The Stock sheet with its summary labels. */
function stockLayout(R) {
  const rows = stockList(R).map((r) => [...r]);
  const labels = ['Average unit cost', 'Lowest stock', 'Highest unit cost', 'Products listed', 'Products counted'];
  labels.forEach((l, i) => { const row = rows[i + 1]; row[4] = ''; row[5] = l; });
  rows.push(['', 'Total']);
  return rows;
}

/* The purchase-order sheet, shuffled so that no column starts out sorted. */
function poBook() {
  return {
    sheets: [{
      name: 'Orders', filter: 'A1:F13', widths: { B: 190, C: 110, D: 110, E: 130, F: 110 },
      data: (R) => {
        const all = purchaseOrders(R);
        const order = [7, 2, 10, 4, 1, 9, 12, 5, 3, 8, 6, 11];
        return [all[0], ...order.map((i) => all[i])];
      },
    }],
  };
}

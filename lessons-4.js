/* Level 4: Modelling (lessons-4.js). Pure data, same shape as lessons-1.js.
 * Every task here uses dynamic arrays (spill), as Excel 2021 and later do.
 * Version tags, checked against Microsoft's function pages:
 *   FILTER, SORT, SORTBY, UNIQUE, SEQUENCE and LET: Excel 2021 and later.
 *   TAKE, DROP, CHOOSECOLS, VSTACK, HSTACK and TEXTSPLIT: Excel 2024 and Microsoft 365.
 *   PMT, IPMT, PPMT, FV, PV, NPV, IRR, XNPV, XIRR, TREND, FORECAST.LINEAR, SQRT, NORM.S.INV, Goal Seek, Data Tables,
 *   Scenario Manager and Solver: all versions covered by this course.
 * Real Excel labs: 4.5 (What-If Analysis) and 4.6 (Solver), both desktop Excel only.
 */
import { orderBook, twoMonths, freightMargins, loanSheet, projectFlows, profitModel, profitLab, productMix, monthlyUnits, inventoryMaths, inventoryPlan } from './datasets.js';

const sheet = (name, data, extra = {}) => ({ dynamic: true, sheets: [{ name, data, ...extra }] });
const fills = (col, from, to, f) => { const out = {}; for (let r = from; r <= to; r++) out[`${col}${r}`] = f(r); return out; };
const W41 = { A: 90, B: 130, C: 110, D: 170, E: 70, F: 110, H: 130, I: 130, J: 110, K: 170, L: 70, M: 110 };

export default {
  level: 4,
  title: 'Modelling',
  tier: 'Upper intermediate',
  blurb: 'Dynamic arrays, LET, finance, what-if analysis, Solver, forecasting and inventory maths.',
  placement: [
    { q: 'H2 holds =UNIQUE(C2:C13) and its results fill H2:H5. What does H2# refer to?', options: ['Only H2', 'H2:H5, the whole spilled list', 'Column H', 'The C2:C13 range'], answer: 1 },
    { q: 'A loan has a 6% yearly rate paid monthly for 3 years. Which PMT is right?', options: ['=PMT(6%,3,-B1)', '=PMT(6%/12,3*12,-B1)', '=PMT(6%*12,3/12,-B1)', '=PMT(6%,36,-B1)'], answer: 1 },
  ],
  lessons: [
    /* ------------------------------------------------------------------ 4.1 */
    {
      id: '4.1', title: 'Dynamic arrays and spill', version: '2021', minutes: 14, star: true,
      hook: { question: 'Can one formula return a whole list and keep it up to date?', context: 'Modern Excel formulas can return many values at once. They "spill" into the cells next to them, and the list grows or shrinks with the data.' },
      concept: {
        title: 'One formula, many cells: the result spills',
        points: [
          '**=UNIQUE(C2:C13)** lists each value once. **=SORT(…)** sorts it. **=SEQUENCE(5)** counts 1 to 5. The results fill the cells below: that is a spill.',
          '**=FILTER(A2:F13, C2:C13="{city:0}")** keeps the rows that pass a test. Join tests with * for AND, + for OR.',
          'The spilled cells get a thin outline. Only the first cell holds the formula; the others show it greyed out.',
          '**H2#** means "everything H2 spilled", however long it is. If something is in the way, you get **#SPILL!**. Clear the blocking cell.',
        ],
        diagram: 'spill',
      },
      watch: {
        book: sheet('Orders', orderBook, { widths: W41 }),
        script: [
          { do: 'select', cell: 'H2' }, { do: 'say', text: 'Which cities do we sell to? One formula, one answer per city.' },
          { do: 'type', cell: 'H2', text: '=UNIQUE(C2:C13)' },
          { do: 'say', text: 'It spilled down. Only H2 holds the formula.' },
          { do: 'type', cell: 'J2', text: '=SORT(FILTER(A2:F13,C2:C13="{city:0}"),6,-1)' },
          { do: 'say', text: 'FILTER keeps the {city:0} rows; SORT puts the biggest revenue first.' },
          { do: 'type', cell: 'J4', text: 'x' }, { do: 'say', text: 'If something is in the way, H2 shows #SPILL!.' },
          { do: 'type', cell: 'J4', text: '' }, { do: 'say', text: 'Clear it and the result spills again.' },
          { do: 'type', cell: 'H8', text: '=COUNTA(H2#)' }, { do: 'say', text: 'H2# is the whole spilled list, however long it gets.' },
        ],
      },
      guided: {
        id: '4.1-g',
        prompt: 'In **H2**, list each rep **once**, in A to Z order, with a single formula.',
        book: sheet('Orders', orderBook, { widths: W41, answers: ['H2'] }),
        start: 'H2',
        answers: [{ cell: 'H2', solution: '=SORT(UNIQUE(B2:B13))', require: ['UNIQUE'] }],
        hints: ['One function removes repeats; another sorts. Put one inside the other.', 'UNIQUE(B2:B13) gives each rep once. Wrap it in SORT for A to Z.', 'H2: =SORT(UNIQUE(B2:B13))'],
      },
      challenge: {
        id: '4.1-c',
        prompt: 'In **H2**, show every order from **{city:0}** worth more than **{money:500}**, largest revenue first: all six columns, with one formula.',
        book: sheet('Orders', orderBook, { widths: W41, answers: ['H2'] }),
        start: 'H2',
        answers: [{ cell: 'H2', solution: '=SORT(FILTER(A2:F13,(C2:C13="{city:0}")*(F2:F13>{m:500})),6,-1)', require: ['FILTER'] }],
        hints: [
          'FILTER the whole table, then SORT the result. Two tests at once are multiplied: (test1)*(test2).',
          'City test: C2:C13="{city:0}". Revenue test: F2:F13>{m:500}. Revenue is column 6 of the result; -1 sorts largest first.',
          'H2: =SORT(FILTER(A2:F13,(C2:C13="{city:0}")*(F2:F13>{m:500})),__,-1)',
        ],
      },
      quiz: [
        { q: 'What does =SEQUENCE(3) return?', options: ['3', '1, 2, 3 down a column', '1, 2, 3 across a row', '0, 1, 2'], answer: 1, why: 'SEQUENCE(rows) counts from 1, one number per row. SEQUENCE(1,3) would go across.' },
        { q: 'H2 holds =UNIQUE(C2:C13) and spills to H5. What does =COUNTA(H2#) return?', options: ['1', '4', '12', '#REF!'], answer: 1, why: 'H2# is the whole spill range, H2:H5: four values.' },
        { spot: true, q: '**=FILTER(A2:F13,C2:C13="{city:0}")** in H2 shows **#SPILL!**. What is wrong?', options: ['FILTER needs a third argument', 'Something is already typed in the cells the result needs. Clear them', 'The city must be in a cell', 'FILTER only works in tables'], answer: 1, why: 'A spill needs empty cells. Select the formula cell and Excel outlines where it wants to go.' },
      ],
      recap: {
        formula: '=SORT(FILTER(A2:F13,(C2:C13="{city:0}")*(F2:F13>{m:500})),6,-1)', formulaNote: 'Each value once: =UNIQUE(range) · whole spill: H2#',
        shortcut: { win: 'Ctrl+Shift+Enter', mac: 'Cmd+Shift+Enter', what: 'Not needed any more: dynamic arrays spill with plain Enter' },
        mistake: 'Leaving data in the way of a spill, which shows #SPILL!.',
      },
    },

    /* ------------------------------------------------------------------ 4.2 */
    {
      id: '4.2', title: 'Stack, trim and split arrays', version: '2024', minutes: 12,
      hook: { question: 'January and February are in two lists. Can one formula combine them and pick the top 3?', context: 'Array functions work on whole tables: they stack them, keep the columns you need and take the top rows.' },
      concept: {
        title: 'Array functions build tables out of tables',
        points: [
          '**VSTACK(a, b)** puts b under a. **HSTACK(a, b)** puts b beside a.',
          '**TAKE(array, 3)** keeps the first 3 rows; **TAKE(array, -3)** the last 3. **DROP** removes rows instead.',
          '**CHOOSECOLS(array, 1, 3)** keeps columns 1 and 3, in the order you list them.',
          '**TEXTSPLIT("CK-01|Copper kettle|39", "|")** splits text into cells, like Text to Columns but as a formula.',
        ],
        diagram: { type: 'transform', rows: [['Jan + Feb lists', '=VSTACK(A2:C6,E2:G5)', '9 rows'], ['9 rows', '=TAKE(SORT(…,3,-1),3)', 'top 3'], ['3 columns', '=CHOOSECOLS(…,1,3)', 'Order, Units'], ['"CK-01|Copper kettle|39"', '=TEXTSPLIT(A2,"|")', '3 cells']] },
      },
      watch: {
        book: sheet('Orders', twoMonths, { widths: { B: 170, F: 170, J: 170 } }),
        script: [
          { do: 'type', cell: 'I2', text: '=VSTACK(A2:C6,E2:G5)' }, { do: 'say', text: 'February goes under January: nine rows from one formula.' },
          { do: 'type', cell: 'M2', text: '=TAKE(SORT(I2#,3,-1),3)' }, { do: 'say', text: 'Sort by units, largest first, then take the top three.' },
          { do: 'type', cell: 'M2', text: '=CHOOSECOLS(TAKE(SORT(I2#,3,-1),3),1,3)' }, { do: 'say', text: 'CHOOSECOLS keeps just Order and Units.' },
          { do: 'type', cell: 'I13', text: '=TEXTSPLIT("CK-01|Copper kettle|39","|")' }, { do: 'say', text: 'TEXTSPLIT cuts text at every |.' },
        ],
      },
      guided: {
        id: '4.2-g',
        prompt: 'In **I2**, stack January (A2:C6) and February (E2:G5) into one list with a single formula.',
        book: sheet('Orders', twoMonths, { widths: { B: 170, F: 170, J: 170 }, answers: ['I2'] }),
        start: 'I2',
        answers: [{ cell: 'I2', solution: '=VSTACK(A2:C6,E2:G5)', require: ['VSTACK'] }],
        hints: ['Stacking one list under another is VSTACK.', 'Leave the header rows out: January is A2:C6, February is E2:G5.', 'I2: =VSTACK(A2:C6,E2:G5)'],
      },
      challenge: {
        id: '4.2-c',
        prompt: 'I2 already stacks both months. In **M2**, show the **top 3 lines by units**: only the **Order** and **Units** columns, largest first.',
        book: sheet('Orders', twoMonths, { widths: { B: 170, F: 170, J: 170 }, formulas: { I2: '=VSTACK(A2:C6,E2:G5)' }, answers: ['M2'] }),
        start: 'M2',
        answers: [{ cell: 'M2', solution: '=TAKE(SORT(CHOOSECOLS(I2#,1,3),2,-1),3)', require: ['TAKE'] }],
        hints: [
          'Work from the inside out: pick the columns, sort them, take the first three rows. I2# is the stacked list.',
          'CHOOSECOLS(I2#,1,3) keeps Order and Units. Units is then column 2: SORT(…,2,-1).',
          'M2: =TAKE(SORT(CHOOSECOLS(I2#,1,3),2,-1),__)',
        ],
      },
      quiz: [
        { q: 'A2:A10 holds 9 values. What does =TAKE(A2:A10,-2) return?', options: ['The first 2', 'The last 2', 'All but 2', '#VALUE!'], answer: 1, why: 'A negative count takes from the end.' },
        { q: 'Which formula removes the header row from a stacked table in I2#?', options: ['=TAKE(I2#,1)', '=DROP(I2#,1)', '=CHOOSECOLS(I2#,1)', '=VSTACK(I2#)'], answer: 1, why: 'DROP removes rows from the start (or the end with a negative number).' },
        { spot: true, q: '**=VSTACK(A2:C6,E2:F5)** shows #N/A in the last column of the February rows. Why?', options: ['VSTACK can\'t stack', 'February only has 2 columns here, so the third is filled with #N/A', 'The months must be sorted', 'It needs HSTACK'], answer: 1, why: 'Stacked arrays should have the same width. Wrap in IFERROR, or fix the range.' },
      ],
      recap: {
        formula: '=TAKE(SORT(CHOOSECOLS(I2#,1,3),2,-1),3)', formulaNote: 'Stack: =VSTACK(a,b) · split text: =TEXTSPLIT(A2,"|")',
        shortcut: { win: 'Ctrl+Shift+Down', mac: 'Cmd+Shift+Down', what: 'Select to the end of a spilled list' },
        mistake: 'Stacking ranges of different widths, which pads with #N/A.',
      },
    },

    /* ------------------------------------------------------------------ 4.3 */
    {
      id: '4.3', title: 'LET for readable formulas', version: '2021', minutes: 10,
      hook: { question: 'Why does this formula work out the landed cost three times?', context: 'Long formulas often repeat the same piece. LET gives that piece a name: easier to read, and Excel only calculates it once.' },
      concept: {
        title: 'LET names a piece of a formula, then uses the name',
        points: [
          '**=LET(name, value, calculation)**: the name only exists inside this formula.',
          'Several names in a row: **=LET(landed, B2*(1+$H$1), m, (C2-landed)/C2, IF(m<0,"Loss",m))**.',
          'Each name can use the names before it. The last argument is the answer.',
          'Names follow the same rules as defined names: no spaces, and they can\'t look like a cell (Q1 won\'t work).',
        ],
        diagram: { type: 'anatomy', formula: '=LET(landed,B2*(1+$H$1),(C2-landed)/C2)', parts: [['landed', 'The name'], ['B2*(1+$H$1)', 'What it means: cost plus freight'], ['(C2-landed)/C2', 'The answer, using the name']], result: 'margin after freight' },
      },
      watch: {
        book: sheet('Margins', freightMargins, { widths: { A: 170, D: 170, E: 110, G: 80 }, formats: { 'D2:D9': { type: 'percent', decimals: 1 } } }),
        script: [
          { do: 'type', cell: 'D2', text: '=(C2-B2*(1+$H$1))/C2' }, { do: 'say', text: 'It works, but what is B2*(1+$H$1)? You have to work it out.' },
          { do: 'type', cell: 'D2', text: '=LET(landed,B2*(1+$H$1),(C2-landed)/C2)' }, { do: 'say', text: 'Now it says what it means: the landed cost.' },
          { do: 'fill', from: 'D2', to: 'D2:D9' }, { do: 'evaluate', cell: 'D5' },
        ],
      },
      guided: {
        id: '4.3-g',
        prompt: 'In **D2**, work out the margin after freight with **LET**: name the landed cost (cost × (1 + freight in H1)), then (price − landed) ÷ price. Fill down to D9.',
        book: sheet('Margins', freightMargins, { widths: { A: 170, D: 170, E: 110, G: 80 }, formats: { 'D2:D9': { type: 'percent', decimals: 1 } }, answers: ['D2:D9'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=LET(landed,B2*(1+$H$1),(C2-landed)/C2)', require: ['LET'] }],
        fill: { from: 'D2', to: 'D2:D9' },
        hints: ['LET(name, what it means, the answer). Pick a name like landed.', 'landed is B2*(1+$H$1). The answer is (C2-landed)/C2. Pin H1.', 'D2: =LET(landed,B2*(1+$H$1),(C2-landed)/__)'],
      },
      challenge: {
        id: '4.3-c',
        prompt: 'In **E2**, give a verdict with one LET formula: **Loss** when the margin after freight is below 0, **Thin** below 30%, otherwise **Healthy**. Fill down to E9.',
        book: sheet('Margins', freightMargins, { widths: { A: 170, D: 170, E: 110, G: 80 }, formulas: fills('D', 2, 9, (r) => `=LET(landed,B${r}*(1+$H$1),(C${r}-landed)/C${r})`), formats: { 'D2:D9': { type: 'percent', decimals: 1 } }, answers: ['E2:E9'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=LET(landed,B2*(1+$H$1),m,(C2-landed)/C2,IF(m<0,"Loss",IF(m<0.3,"Thin","Healthy")))', require: ['LET'] }],
        fill: { from: 'E2', to: 'E2:E9' },
        hints: [
          'Two names this time: the landed cost, and the margin that uses it. The verdict is a nested IF on the margin.',
          'LET(landed, …, m, (C2-landed)/C2, IF(m<0,"Loss",IF(m<0.3,"Thin","Healthy")))',
          'E2: =LET(landed,B2*(1+$H$1),m,(C2-landed)/C2,IF(m<0,"Loss",IF(m<__,"Thin","Healthy")))',
        ],
      },
      quiz: [
        { q: 'What does =LET(x,4,y,x*2,x+y) return?', options: ['6', '8', '12', '#NAME?'], answer: 2, why: 'x is 4, y is 8, and the answer x+y is 12.' },
        { q: 'Why can =LET(q1,100,q1*2) fail?', options: ['LET needs three names', 'Q1 looks like a cell reference, so it can\'t be a name', 'Numbers aren\'t allowed', 'It needs a $'], answer: 1, why: 'Choose names that can\'t be mistaken for cells, like sales or rate.' },
        { spot: true, q: '**=LET(rate,$H$1,price*(1+rate))** shows #NAME?. What is missing?', options: ['A $ on rate', 'price was never named. It needs its own name/value pair or a cell reference', 'LET must be in a table', 'The last argument must be a number'], answer: 1, why: 'Every name in the calculation must be defined earlier in the same LET (or be a real defined name).' },
      ],
      recap: {
        formula: '=LET(landed,B2*(1+$H$1),(C2-landed)/C2)', formulaNote: 'Several names: =LET(a,…,b,…,answer)',
        shortcut: { win: 'Alt+Enter', mac: 'Option+Enter', what: 'New line inside a long formula (in the formula bar)' },
        mistake: 'Using a name that looks like a cell, such as Q1 or TAX2026.',
      },
    },

    /* ------------------------------------------------------------------ 4.4 */
    {
      id: '4.4', title: 'Loans and project appraisal', version: 'all', minutes: 14, star: true,
      hook: { question: 'What does a {money:24000} van loan cost per month, and is a new project worth doing?', context: 'Finance functions answer two common questions: what will it cost, and will it pay off?' },
      concept: {
        title: 'Match the rate to the period, and watch the signs',
        points: [
          '**=PMT(rate, periods, loan)**: monthly payments need a monthly rate (annual ÷ 12) and months (years × 12).',
          'Money you pay out is negative. =PMT(…, 24000) is −{money:743.25}; =PMT(…, -24000) shows a positive payment.',
          '**IPMT** and **PPMT** split each payment into interest and principal. **FV** and **PV** work out future and present values.',
          '**NPV(rate, year 1…year n)** discounts future cash; add year 0 yourself. **IRR** is the rate where NPV is zero. **XNPV**/**XIRR** use real dates.',
        ],
        diagram: { type: 'transform', rows: [['{money:24000}, 7.2%, 3 years', '=PMT(7.2%/12,3*12,-{m:24000})', '{money:743.25} a month'], ['Month 1', '=IPMT(…,1,36,-{m:24000})', '{money:144.00} interest'], ['−{money:50000} then inflows', '=NPV(8%,B3:B7)+B2', 'value today']] },
      },
      watch: {
        book: sheet('Loan', loanSheet, { widths: { A: 170, B: 130, C: 130 }, formats: { B5: 'currency', 'B9:C14': 'currency' } }),
        script: [
          { do: 'type', cell: 'B5', text: '=PMT(B2/12,B3*12,-B1)' }, { do: 'say', text: 'Monthly rate, number of months, and the loan as negative so the payment shows positive.' },
          { do: 'type', cell: 'B9', text: '=IPMT($B$2/12,A9,$B$3*12,-$B$1)' }, { do: 'fill', from: 'B9', to: 'B9:B14' },
          { do: 'type', cell: 'C9', text: '=PPMT($B$2/12,A9,$B$3*12,-$B$1)' }, { do: 'fill', from: 'C9', to: 'C9:C14' },
          { do: 'say', text: 'Interest falls and principal rises every month; together they always equal the payment.' },
        ],
      },
      guided: {
        id: '4.4-g',
        prompt: 'In **B5**, work out the **monthly** payment on the loan with **PMT**. Show it as a positive amount.',
        book: sheet('Loan', loanSheet, { widths: { A: 170, B: 130, C: 130 }, formats: { B5: 'currency', 'B9:C14': 'currency' }, answers: ['B5'] }),
        start: 'B5',
        answers: [{ cell: 'B5', solution: '=PMT(B2/12,B3*12,-B1)', require: ['PMT'] }],
        hints: ['PMT needs the rate per month and the number of months.', 'Monthly rate: B2/12. Months: B3*12. A minus before B1 makes the payment positive.', 'B5: =PMT(B2/12,B3*12,-B1)'],
      },
      challenge: {
        id: '4.4-c',
        prompt: 'A shelving project costs {money:50000} now (year 0) and pays back over 5 years. In **E2**, work out its **NPV** at the rate in E1. In **E3**, work out its **IRR**.',
        book: sheet('Project', projectFlows, { widths: { B: 130, D: 130, E: 120 }, formats: { E2: 'currency', E3: { type: 'percent', decimals: 1 } }, answers: ['E2:E3'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=NPV(E1,B3:B7)+B2', require: ['NPV'] }, { cell: 'E3', solution: '=IRR(B2:B7)', require: ['IRR'] }],
        hints: [
          'NPV discounts every value it is given, starting one year out. Year 0 is already today\'s money.',
          'So: NPV of years 1–5 (B3:B7), then add the year 0 amount in B2. IRR takes every year, B2:B7.',
          'E2: =NPV(E1,B3:B7)+B2   E3: =IRR(__)',
        ],
      },
      quiz: [
        { q: 'A loan is quoted at 9% a year, repaid monthly for 2 years. What rate and periods go into PMT?', options: ['9%, 2', '9%/12, 2*12', '9%*12, 2/12', '9%, 24'], answer: 1, why: 'Rate and periods must use the same unit: months.' },
        { q: 'NPV comes out positive at your required rate. What does that mean?', options: ['The project loses money', 'It earns more than the required rate', 'IRR is zero', 'The cash flows are wrong'], answer: 1, why: 'A positive NPV means the project beats your hurdle rate, in today\'s money.' },
        { spot: true, q: 'A student writes **=NPV(E1,B2:B7)** where B2 is the year-0 cost. What is wrong?', options: ['NPV can\'t take negatives', 'Year 0 gets discounted as if it were a year away; use =NPV(E1,B3:B7)+B2', 'It needs IRR', 'E1 must be absolute'], answer: 1, why: 'Excel\'s NPV assumes the first value is one period from now.' },
      ],
      recap: {
        formula: '=PMT(B2/12,B3*12,-B1)', formulaNote: 'Project value: =NPV(rate,B3:B7)+B2 · return: =IRR(B2:B7)',
        shortcut: { win: 'Shift+F3', mac: 'Shift+F3', what: 'Insert Function: see PMT\'s arguments one by one' },
        mistake: 'An annual rate with monthly periods (or the other way round).',
      },
    },

    /* ------------------------------------------------------------------ 4.5 */
    {
      id: '4.5', title: 'What-if analysis', version: 'all', minutes: 14,
      hook: { question: 'What price do we need to make {money:20000}? And what if units fall?', context: 'A model is only useful if you can ask it questions. Excel has three tools for that: Goal Seek, Data Tables and Scenario Manager.' },
      concept: {
        title: 'Change the inputs, watch the outputs',
        points: [
          'A good model keeps **inputs** (price, units) apart from **formulas** (profit). Then you can play with the inputs.',
          '**Goal Seek** works backwards: "set Profit to {money:20000} by changing Price".',
          'A **Data Table** shows the output for a list of inputs at once. It is also called a sensitivity table.',
          '**Scenario Manager** saves named sets of inputs (Best case, Worst case) to switch between. All three are under Data → What-If Analysis in desktop Excel.',
        ],
        diagram: { type: 'transform', rows: [['Profit = {money:20000}?', 'Goal Seek on Price', 'price found'], ['Prices {money:40}…{money:60}', 'Data Table', 'profit for each'], ['Best / Worst', 'Scenario Manager', 'switch in one click']] },
      },
      watch: {
        book: sheet('Model', profitModel, { widths: { A: 150, B: 130 }, formats: { B6: 'currency', B8: { type: 'number', decimals: 0 } } }),
        script: [
          { do: 'type', cell: 'B6', text: '=(B1-B3)*B2-B4' }, { do: 'say', text: 'Profit = (price − unit cost) × units − fixed costs.' },
          { do: 'type', cell: 'B1', text: '{m:50}' }, { do: 'say', text: 'Change an input and the profit follows. That is a what-if.' },
          { do: 'type', cell: 'B1', text: '{m:45}' },
          { do: 'type', cell: 'B8', text: '=B4/(B1-B3)' }, { do: 'say', text: 'Break-even: the units where profit is exactly zero.' },
        ],
      },
      guided: {
        id: '4.5-g',
        prompt: 'In **B6**, work out the profit: (price − unit cost) × units − fixed costs.',
        book: sheet('Model', profitModel, { widths: { A: 150, B: 130 }, formats: { B6: 'currency', B8: { type: 'number', decimals: 0 } }, answers: ['B6'] }),
        start: 'B6',
        answers: [{ cell: 'B6', solution: '=(B1-B3)*B2-B4' }],
        hints: ['Margin per unit first: price minus unit cost.', 'Brackets around B1-B3, times units, minus fixed costs.', 'B6: =(B1-B3)*B2-B4'],
      },
      challenge: {
        id: '4.5-c',
        prompt: 'In **B8**, work out the **break-even units**: how many units make profit exactly zero.',
        book: sheet('Model', profitModel, { widths: { A: 150, B: 130 }, formulas: { B6: '=(B1-B3)*B2-B4' }, formats: { B6: 'currency', B8: { type: 'number', decimals: 0 } }, answers: ['B8'] }),
        start: 'B8',
        answers: [{ cell: 'B8', solution: '=B4/(B1-B3)' }],
        hints: ['Each unit contributes (price − unit cost). How many contributions cover the fixed costs?', 'Fixed costs ÷ margin per unit.', 'B8: =B4/(B1-__)'],
      },
      lab: {
        id: '4.5-lab', where: 'desktop', title: 'Goal Seek, a Data Table and scenarios',
        intro: 'What-If Analysis is a desktop Excel tool. No desktop Excel? Watch the walkthrough and answer two questions instead.',
        steps: [
          'Download the starter file and open it in desktop Excel.',
          '**Goal Seek:** Data → What-If Analysis → Goal Seek. Set cell **B6** to **{m:20000}** by changing **B1**. Keep the result.',
          '**Data Table:** select **D2:E7**, then Data → What-If Analysis → Data Table. Leave Row input empty; Column input cell **B1**.',
          '**Scenarios:** Data → What-If Analysis → Scenario Manager. Add **Best case** and **Worst case**, each changing **B1:B2**.',
          'Save and upload the file here.',
        ],
        book: { sheets: [{ name: 'Model', data: profitLab, widths: { A: 130, B: 120, D: 110, E: 120 }, formats: { B6: 'currency', 'E2:E7': 'currency' } }] },
        names: { answer_price: 'Model!B1' },
        solve: [{ do: 'type', cell: 'B1', text: '=({m:20000}+B4)/B2+B3' }],
        checks: [
          { type: 'named', name: 'answer_price', tol: 0.05, label: 'Goal Seek price in B1' },
          { type: 'dataTable', label: 'A Data Table' },
          { type: 'scenarios', min: 2, label: 'Two scenarios' },
        ],
        rubric: ['The Data Table shows a different profit for each price.', 'Switching scenarios changes B1 and B2.'],
        walkthrough: [
          { tab: 'Data', button: 'What-If Analysis', say: 'Data → What-If Analysis holds all three tools.' },
          { dialog: { title: 'Goal Seek', fields: [['Set cell', 'B6'], ['To value', '{m:20000}'], ['By changing cell', '$B$1']] }, say: 'Goal Seek: make profit {money:20000} by changing the price.' },
          { dialog: { title: 'Data Table', fields: [['Row input cell', ''], ['Column input cell', '$B$1']] }, say: 'Select D2:E7 first. Each price in column D goes into B1 in turn.' },
          { dialog: { title: 'Add Scenario', fields: [['Scenario name', 'Worst case'], ['Changing cells', '$B$1:$B$2']] }, say: 'Scenario Manager saves sets of inputs you can switch between.' },
        ],
        check: [
          { q: 'Goal Seek changes which cell?', options: ['The formula cell', 'One input cell you choose', 'Every cell', 'None'], answer: 1 },
          { q: 'A one-way Data Table of prices needs which input cell?', options: ['The profit cell', 'The price cell, as the column input', 'Any empty cell', 'The units cell'], answer: 1 },
        ],
        docs: 'Microsoft Support: "Introduction to What-If Analysis", "Calculate multiple results by using a data table" and "Use Goal Seek to find the result you want by adjusting an input value".',
      },
      quiz: [
        { q: 'You want the price that gives exactly {money:20000} profit. Which tool?', options: ['Data Table', 'Goal Seek', 'Scenario Manager', 'Sort'], answer: 1, why: 'Goal Seek works backwards from a target to one input.' },
        { q: 'Which tool shows profit for ten different prices side by side?', options: ['Goal Seek', 'A Data Table', 'Freeze Panes', 'Flash Fill'], answer: 1, why: 'A Data Table runs the model once for each input in the list.' },
        { spot: true, q: 'A model has **=(45-27)*B2-24000** in the profit cell. Why is that a problem for what-if analysis?', options: ['It is too short', 'Price and costs are typed into the formula, so changing the input cells does nothing', 'It needs SUM', 'Nothing'], answer: 1, why: 'Keep inputs in cells and point at them. Then every what-if tool can change them.' },
      ],
      recap: {
        formula: '=(B1-B3)*B2-B4', formulaNote: 'Break-even units: =B4/(B1-B3) · Goal Seek, Data Table and Scenario Manager: Data → What-If Analysis',
        shortcut: { win: 'Alt, A, W, G', mac: 'Data → What-If Analysis', what: 'Open Goal Seek' },
        mistake: 'Typing inputs into formulas, so the model can\'t answer what-if questions.',
      },
    },

    /* ------------------------------------------------------------------ 4.6 */
    {
      id: '4.6', title: 'Solver: the best mix', version: 'all', minutes: 14,
      hook: { question: 'How many kettles and skillets should we make to earn the most?', context: 'Some questions have a best answer within limits: machine hours, labour, budget. Solver finds it; first you build the model it needs.' },
      concept: {
        title: 'Objective, decisions, constraints',
        points: [
          'The **objective** is the cell to maximise or minimise (total profit).',
          'The **decision cells** are what Solver may change (units of each product).',
          '**Constraints** are the limits: hours used ≤ hours available, units ≥ 0. Write "used" with **SUMPRODUCT**.',
          'Solver is an add-in for desktop Excel (File → Options → Add-ins → Solver). The same set-up solves transport problems: which warehouse ships where, cheapest.',
        ],
        diagram: { type: 'anatomy', formula: '=SUMPRODUCT(B3:C3,$B$6:$C$6)', parts: [['B3:C3', 'Hours each product needs'], ['$B$6:$C$6', 'Units of each (Solver changes these)'], ['=SUMPRODUCT', 'Hours used: must stay ≤ hours available']], result: 'a constraint Solver can check' },
      },
      watch: {
        book: sheet('Mix', productMix, { widths: { A: 200, B: 110, C: 110, D: 100 }, formats: { 'B8': 'currency' } }),
        script: [
          { do: 'type', cell: 'B8', text: '=SUMPRODUCT(B2:C2,B6:C6)' }, { do: 'say', text: 'Total profit: profit per unit × units, added up.' },
          { do: 'type', cell: 'B9', text: '=SUMPRODUCT(B3:C3,$B$6:$C$6)' }, { do: 'fill', from: 'B9', to: 'B9:B10' },
          { do: 'say', text: 'Hours used, for each resource. Solver keeps these within the Available column.' },
          { do: 'type', cell: 'B6', text: '60' }, { do: 'say', text: 'Try a mix by hand: more kettles means more profit, until the hours run out.' },
        ],
      },
      guided: {
        id: '4.6-g',
        prompt: 'In **B8**, work out the **total profit** of the mix in B6:C6 with SUMPRODUCT.',
        book: sheet('Mix', productMix, { widths: { A: 200, B: 110, C: 110, D: 100 }, formats: { 'B8': 'currency' }, answers: ['B8'] }),
        start: 'B8',
        answers: [{ cell: 'B8', solution: '=SUMPRODUCT(B2:C2,B6:C6)', require: ['SUMPRODUCT'] }],
        hints: ['Profit per unit (row 2) times units (row 6), for both products, added up.', 'SUMPRODUCT of two rows of the same size.', 'B8: =SUMPRODUCT(B2:C2,B6:C6)'],
      },
      challenge: {
        id: '4.6-c',
        prompt: 'In **B9**, work out machine hours used, and fill down to **B10** for labour hours. Then change the units in **B6:C6** to find a mix that earns at least **{money:1300}** without using more hours than are available.',
        book: sheet('Mix', productMix, { widths: { A: 200, B: 110, C: 110, D: 100 }, formulas: { B8: '=SUMPRODUCT(B2:C2,B6:C6)' }, formats: { 'B8': 'currency' }, editable: ['B6:C6'], answers: ['B9:B10', 'B6:C6'] }),
        start: 'B9',
        live: true,
        answers: [{ cell: 'B9', solution: '=SUMPRODUCT(B3:C3,$B$6:$C$6)', require: ['SUMPRODUCT'] }],
        fill: { from: 'B9', to: 'B9:B10' },
        checks: [
          { type: 'expr', formula: '=AND(B9<=D3,B10<=D4,B6>=0,C6>=0)', key: 'g.mixOver', cell: 'B6:C6' },
          { type: 'expr', formula: '=B8>={m:1300}', key: 'g.mixProfit', vars: { target: '{money:1300}' }, cell: 'B8' },
        ],
        solve: [{ do: 'type', cell: 'B9', text: '=SUMPRODUCT(B3:C3,$B$6:$C$6)' }, { do: 'fill', from: 'B9', to: 'B9:B10' }, { do: 'type', cell: 'B6', text: '84' }, { do: 'type', cell: 'C6', text: '24' }],
        hints: [
          'Hours used: hours per unit (row 3) times units (row 6). Pin the units with $ so the fill moves only the hours row.',
          'Skillets earn more each, but kettles use fewer machine hours. Push kettles up until labour runs out, then add skillets.',
          'B9: =SUMPRODUCT(B3:C3,$B$6:$C$6). Try about 80 kettles and 26 skillets.',
        ],
      },
      lab: {
        id: '4.6-lab', where: 'desktop', title: 'Let Solver find the best mix',
        intro: 'Solver is an add-in for desktop Excel. No desktop Excel? Watch the walkthrough and answer two questions instead.',
        steps: [
          'Download the starter file and open it in desktop Excel. Turn Solver on if needed: File → Options → Add-ins → Manage Excel Add-ins → Go → Solver Add-in.',
          'Data → **Solver**. Set Objective **B8**, **Max**, By Changing Variable Cells **B6:C6**.',
          'Add constraints **B9 <= D3** and **B10 <= D4**. Tick **Make Unconstrained Variables Non-Negative**. Method: **Simplex LP**.',
          'Click **Solve**, keep the Solver solution, then save and upload the file here.',
        ],
        book: { sheets: [{ name: 'Mix', data: (R) => productMix(R).map((r, i) => (i === 7 ? [...r, '=SUMPRODUCT(B2:C2,B6:C6)'] : i === 8 ? [...r, '=SUMPRODUCT(B3:C3,$B$6:$C$6)'] : i === 9 ? [...r, '=SUMPRODUCT(B4:C4,$B$6:$C$6)'] : r)), widths: { A: 200, B: 110, C: 110, D: 100 }, formats: { B8: 'currency' } }] },
        names: { answer_profit: 'Mix!B8' },
        solve: [{ do: 'type', cell: 'B6', text: '84' }, { do: 'type', cell: 'C6', text: '24' }],
        checks: [
          { type: 'solver', label: 'A Solver model' },
          { type: 'named', name: 'answer_profit', tol: 0.5, label: 'Best profit in B8' },
        ],
        rubric: ['Both constraints are in the Solver dialog.', 'The answer uses all the labour hours.'],
        walkthrough: [
          { tab: 'Data', button: 'Solver', say: 'Data → Solver (after turning the add-in on).' },
          { dialog: { title: 'Solver Parameters', fields: [['Set Objective', '$B$8'], ['To', 'Max'], ['By Changing Variable Cells', '$B$6:$C$6'], ['Subject to the Constraints', '$B$9 <= $D$3 · $B$10 <= $D$4'], ['Solving Method', 'Simplex LP']] }, say: 'Objective, decision cells, constraints. Simplex LP suits this kind of model.' },
          { dialog: { title: 'Solver Results', fields: [['Kettles (B6)', '84'], ['Skillets (C6)', '24'], ['Total profit (B8)', '{money:1368}']] }, say: 'Solver finds the best mix: 84 kettles and 24 skillets.' },
        ],
        check: [
          { q: 'In Solver, which cells go in "By Changing Variable Cells"?', options: ['The profit cell', 'The units to make, B6:C6', 'The hours available', 'Every cell'], answer: 1 },
          { q: 'Why add the constraint B9 <= D3?', options: ['To sort the data', 'So machine hours used never exceed hours available', 'To format B9', 'Solver needs at least one'], answer: 1 },
        ],
        docs: 'Microsoft Support: "Define and solve a problem by using Solver" and "Load the Solver Add-in in Excel".',
      },
      quiz: [
        { q: 'In a Solver model, what is the objective?', options: ['The cell Solver changes', 'The cell to maximise or minimise', 'A constraint', 'The add-in name'], answer: 1, why: 'Objective = the result you care about, such as profit or cost.' },
        { q: 'A transport problem asks which warehouse ships where. What are the decision cells?', options: ['The costs per route', 'The units shipped on each route', 'The demand in each city', 'The total cost'], answer: 1, why: 'Solver chooses the shipments; costs and demand are fixed inputs.' },
        { spot: true, q: 'Solver suggests making **−20 skillets**. What was forgotten?', options: ['A larger objective', 'A non-negative constraint (or the "Make Unconstrained Variables Non-Negative" box)', 'Sorting the data', 'SUMPRODUCT'], answer: 1, why: 'Without it, negative production can look profitable to Solver.' },
      ],
      recap: {
        formula: '=SUMPRODUCT(B3:C3,$B$6:$C$6)', formulaNote: 'Objective: =SUMPRODUCT(profit row, units) · constraints: used <= available',
        shortcut: { win: 'Alt, A, Y2', mac: 'Data → Solver', what: 'Open Solver' },
        mistake: 'Forgetting non-negative constraints, so Solver suggests negative production.',
      },
    },

    /* ------------------------------------------------------------------ 4.7 */
    {
      id: '4.7', title: 'Forecasting', version: 'all', minutes: 12,
      hook: { question: 'How many units will we sell next quarter?', context: 'Smooth the noise with moving averages, then project the trend. A forecast won\'t be exact, but it is better than a guess.' },
      concept: {
        title: 'Smooth the past, then extend the trend',
        points: [
          'A **3-month moving average** (=AVERAGE(B2:B4), filled down) smooths out bumps.',
          '**=FORECAST.LINEAR(x, known_y, known_x)** extends a straight-line trend to a new x, such as next month\'s date.',
          '**=TREND(known_y, known_x, new_x)** does the same for several new x values at once (it spills).',
          '**FORECAST.ETS** also learns seasonal patterns. It works in desktop Excel; this practice grid can\'t calculate it, so it appears in the quiz only.',
        ],
        diagram: 'forecast',
      },
      watch: {
        book: sheet('Units', monthlyUnits, { widths: { A: 110, B: 90, C: 140 }, formats: { 'C2:C13': { type: 'number', decimals: 0 }, 'B14:B16': { type: 'number', decimals: 0 } } }),
        script: [
          { do: 'type', cell: 'C4', text: '=AVERAGE(B2:B4)' }, { do: 'fill', from: 'C4', to: 'C4:C13' }, { do: 'say', text: 'Each month averages itself and the two before.' },
          { do: 'type', cell: 'B14', text: '=FORECAST.LINEAR(A14,$B$2:$B$13,$A$2:$A$13)' }, { do: 'say', text: 'Dates are numbers, so the trend line can use them as x.' },
          { do: 'fill', from: 'B14', to: 'B14:B16' },
        ],
      },
      guided: {
        id: '4.7-g',
        prompt: 'In **C4**, work out the 3-month moving average (March and the two months before). Fill down to C13.',
        book: sheet('Units', monthlyUnits, { widths: { A: 110, B: 90, C: 140 }, formats: { 'C2:C13': { type: 'number', decimals: 0 }, 'B14:B16': { type: 'number', decimals: 0 } }, answers: ['C4:C13'] }),
        start: 'C4',
        answers: [{ cell: 'C4', solution: '=AVERAGE(B2:B4)', require: ['AVERAGE'] }],
        fill: { from: 'C4', to: 'C4:C13' },
        hints: ['Three months: this one and the two above.', 'AVERAGE of a 3-cell range, left relative so it slides down.', 'C4: =AVERAGE(B2:B4)'],
      },
      challenge: {
        id: '4.7-c',
        prompt: 'In **B14**, forecast January 2026 with **FORECAST.LINEAR**, using the dates in column A as x. Fill down to B16.',
        book: sheet('Units', monthlyUnits, { widths: { A: 110, B: 90, C: 140 }, formulas: fills('C', 4, 13, (r) => `=AVERAGE(B${r - 2}:B${r})`), formats: { 'C2:C13': { type: 'number', decimals: 0 }, 'B14:B16': { type: 'number', decimals: 0 } }, answers: ['B14:B16'] }),
        start: 'B14',
        answers: [{ cell: 'B14', solution: '=FORECAST.LINEAR(A14,$B$2:$B$13,$A$2:$A$13)', require: ['FORECAST.LINEAR'], accept: [['FORECAST'], ['TREND']] }],
        fill: { from: 'B14', to: 'B14:B16' },
        hints: ['FORECAST.LINEAR(the new x, the known y values, the known x values).', 'New x is the date in A14. Known y: B2:B13. Known x: A2:A13. Pin both ranges.', 'B14: =FORECAST.LINEAR(A14,$B$2:$B$13,$A$__:$A$13)'],
      },
      quiz: [
        { q: 'What does a 3-month moving average do?', options: ['Predicts the future exactly', 'Smooths short-term bumps so the trend shows', 'Removes seasonality completely', 'Counts months'], answer: 1, why: 'It averages out month-to-month noise.' },
        { q: 'Sales jump every December. Which function is built to learn that pattern?', options: ['FORECAST.LINEAR', 'FORECAST.ETS', 'AVERAGE', 'SUM'], answer: 1, why: 'FORECAST.ETS uses exponential smoothing with seasonality. A straight line can\'t bend for December.' },
        { spot: true, q: '**=FORECAST.LINEAR(A14,B2:B13,A2:A13)** filled down gives odd results from B15. Why?', options: ['Dates can\'t be x values', 'The known ranges slide down when filled; pin them: $B$2:$B$13, $A$2:$A$13', 'It needs TREND', 'A14 should be absolute'], answer: 1, why: 'Only the new x should move. The history stays put.' },
      ],
      recap: {
        formula: '=FORECAST.LINEAR(A14,$B$2:$B$13,$A$2:$A$13)', formulaNote: 'Moving average: =AVERAGE(B2:B4) filled down · seasonality: FORECAST.ETS in desktop Excel',
        shortcut: { win: 'Alt, A, F, F', mac: 'Data → Forecast Sheet', what: 'Forecast Sheet (desktop Excel)' },
        mistake: 'Forgetting $ on the history ranges, so the trend uses the wrong months.',
      },
    },

    /* ------------------------------------------------------------------ 4.8 */
    {
      id: '4.8', title: 'Inventory maths', version: 'all', minutes: 13, star: true,
      hook: { question: 'When should we reorder mug sets, and how many?', context: 'Too little stock loses sales; too much ties up cash. Three formulas answer how much to order, how much buffer to keep, and when to order.' },
      concept: {
        title: 'How much (EOQ), how much buffer (safety stock), when (reorder point)',
        points: [
          '**EOQ** = √(2 × annual demand × order cost ÷ holding cost): the order size with the lowest total cost.',
          '**Safety stock** = z × daily std dev × √lead time. z comes from the service level: **NORM.S.INV(95%)** ≈ 1.645.',
          '**Reorder point** = daily demand × lead time + safety stock. When stock falls to it, order.',
          'Round order sizes up with ROUNDUP, because you can\'t order 0.4 of a kettle.',
        ],
        diagram: 'sawtooth',
      },
      watch: {
        book: sheet('Inventory', inventoryMaths, { widths: { A: 170, B: 110, F: 110, G: 130, H: 80, I: 110, J: 120, L: 110 }, formats: { 'H2:J7': { type: 'number', decimals: 0 } } }),
        script: [
          { do: 'type', cell: 'H2', text: '=SQRT(2*B2*C2/D2)' }, { do: 'say', text: 'EOQ balances ordering costs against holding costs.' },
          { do: 'type', cell: 'I2', text: '=NORM.S.INV($M$1)*F2*SQRT(G2)' }, { do: 'say', text: 'NORM.S.INV(95%) is about 1.645: cover 95% of lead-time demand swings.' },
          { do: 'type', cell: 'J2', text: '=E2*G2+I2' }, { do: 'say', text: 'Average demand during the lead time, plus the buffer.' },
        ],
      },
      guided: {
        id: '4.8-g',
        prompt: 'In **H2**, work out the **EOQ**: √(2 × annual demand × order cost ÷ holding cost). Fill down to H7.',
        book: sheet('Inventory', inventoryMaths, { widths: { A: 170, B: 110, F: 110, G: 130, H: 80, I: 110, J: 120, L: 110 }, formats: { 'H2:J7': { type: 'number', decimals: 0 } }, answers: ['H2:H7'] }),
        start: 'H2',
        answers: [{ cell: 'H2', solution: '=SQRT(2*B2*C2/D2)', require: ['SQRT'] }],
        fill: { from: 'H2', to: 'H2:H7' },
        hints: ['SQRT of one expression: 2 × demand × order cost ÷ holding cost.', 'Annual demand B2, order cost C2, holding cost D2.', 'H2: =SQRT(2*B2*C2/__)'],
      },
      challenge: {
        id: '4.8-c',
        prompt: 'In **I2**, work out the **safety stock** for the service level in M1: NORM.S.INV(M1) × daily std dev × √lead time. In **J2**, the **reorder point**: daily demand × lead time + safety stock. Fill both down to row 7.',
        book: sheet('Inventory', inventoryMaths, { widths: { A: 170, B: 110, F: 110, G: 130, H: 80, I: 110, J: 120, L: 110 }, formulas: fills('H', 2, 7, (r) => `=SQRT(2*B${r}*C${r}/D${r})`), formats: { 'H2:J7': { type: 'number', decimals: 0 } }, answers: ['I2:J7'] }),
        start: 'I2',
        answers: [{ cell: 'I2', solution: '=NORM.S.INV($M$1)*F2*SQRT(G2)', require: ['NORM.S.INV'] }, { cell: 'J2', solution: '=E2*G2+I2' }],
        fill: [{ from: 'I2', to: 'I2:I7' }, { from: 'J2', to: 'J2:J7' }],
        hints: [
          'The z value comes from NORM.S.INV of the service level. Pin M1.',
          'Safety stock: NORM.S.INV($M$1)*F2*SQRT(G2). Reorder point: daily demand × lead time, plus that safety stock.',
          'I2: =NORM.S.INV($M$1)*F2*SQRT(G2)   J2: =E2*G2+__',
        ],
      },
      quiz: [
        { q: 'Holding costs double. What happens to EOQ?', options: ['It doubles', 'It gets smaller (by about 30%)', 'It stays the same', 'It becomes zero'], answer: 1, why: 'Holding cost is under the square root on the bottom: EOQ falls by a factor of √2.' },
        { q: 'You raise the service level from 95% to 99%. Safety stock…', options: ['falls', 'rises', 'stays the same', 'becomes negative'], answer: 1, why: 'NORM.S.INV(99%) is about 2.33, up from 1.645.' },
        { spot: true, q: 'A reorder point of **daily demand × lead time** keeps running out of stock. What is missing?', options: ['The EOQ', 'Safety stock for days when demand is higher than average', 'A ROUND', 'Nothing'], answer: 1, why: 'Average demand covers half the time. The buffer covers the rest.' },
      ],
      recap: {
        formula: '=E2*G2+NORM.S.INV($M$1)*F2*SQRT(G2)', formulaNote: 'EOQ: =SQRT(2*demand*order cost/holding cost)',
        shortcut: { win: 'Ctrl+Shift+%', mac: 'Cmd+Shift+%', what: 'Percent format for the service level' },
        mistake: 'Leaving out safety stock, so the reorder point only covers an average day.',
      },
    },
  ],

  /* ------------------------------------------------------------------ Capstone */
  capstone: {
    id: '4.cap', title: 'Capstone: an inventory plan for the buyer', minutes: 15, version: '2024',
    intro: 'The buyer at Larkhill Home wants one sheet that says what to order today and how much. Use the service level in R1.',
    task: {
      id: '4.cap-t',
      prompt: 'Complete the plan. Then, in **O2**, list the products to order today with their order quantity, using one formula.',
      book: { dynamic: true, sheets: [{ name: 'Plan', data: inventoryPlan, widths: { A: 170, B: 80, C: 80, D: 100, E: 100, F: 120, G: 110, J: 100, K: 110, L: 130, M: 80, O: 170, P: 110, Q: 110 }, formats: { 'J2:K7': { type: 'number', decimals: 0 } }, answers: ['J2:M7', 'O2'] }] },
      start: 'J2',
      parts: [
        { label: 'Safety stock J2:J7: NORM.S.INV(service level) × daily std dev × √lead time', answers: [{ cell: 'J2', solution: '=NORM.S.INV($R$1)*E2*SQRT(F2)', require: ['NORM.S.INV'] }], fill: { from: 'J2', to: 'J2:J7' } },
        { label: 'Reorder point K2:K7: daily demand × lead time + safety stock', answers: [{ cell: 'K2', solution: '=D2*F2+J2' }], fill: { from: 'K2', to: 'K2:K7' } },
        { label: 'Order quantity L2:L7: the EOQ, rounded up', answers: [{ cell: 'L2', solution: '=ROUNDUP(SQRT(2*G2*H2/I2),0)', require: ['SQRT', 'ROUNDUP'] }], fill: { from: 'L2', to: 'L2:L7' } },
        { label: 'Status M2:M7: "Order" when on hand + on order is at or below the reorder point, else "OK"', answers: [{ cell: 'M2', solution: '=IF(B2+C2<=K2,"Order","OK")', require: ['IF'] }], fill: { from: 'M2', to: 'M2:M7' } },
        { label: 'Order list in O2: product and order quantity for every "Order" row', answers: [{ cell: 'O2', solution: '=FILTER(HSTACK(A2:A7,L2:L7),M2:M7="Order")', require: ['FILTER'] }] },
      ],
      solve: [
        { do: 'type', cell: 'J2', text: '=NORM.S.INV($R$1)*E2*SQRT(F2)' }, { do: 'fill', from: 'J2', to: 'J2:J7' },
        { do: 'type', cell: 'K2', text: '=D2*F2+J2' }, { do: 'fill', from: 'K2', to: 'K2:K7' },
        { do: 'type', cell: 'L2', text: '=ROUNDUP(SQRT(2*G2*H2/I2),0)' }, { do: 'fill', from: 'L2', to: 'L2:L7' },
        { do: 'type', cell: 'M2', text: '=IF(B2+C2<=K2,"Order","OK")' }, { do: 'fill', from: 'M2', to: 'M2:M7' },
        { do: 'type', cell: 'O2', text: '=FILTER(HSTACK(A2:A7,L2:L7),M2:M7="Order")' },
      ],
      hints: [
        'Work left to right: safety stock, reorder point, order quantity, status. The order list comes last.',
        'Stock position is on hand + on order. The list needs two columns side by side: HSTACK(A2:A7,L2:L7), filtered by the status.',
        'M2: =IF(B2+C2<=K2,"Order","OK") · O2: =FILTER(HSTACK(A2:A7,L2:L7),M2:M7="Order")',
      ],
    },
  },
};

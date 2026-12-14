/* Level 3: Lookups and analysis (lessons-3.js). Pure data, same shape as lessons-1.js.
 * Version tags, checked against Microsoft's pages:
 *   VLOOKUP, HLOOKUP, INDEX, MATCH, SUMPRODUCT, named ranges, PivotTables, combo charts, sparklines: all versions.
 *   XLOOKUP and XMATCH: Excel 2021 and later, Microsoft 365 and Excel for the web (not 2016 or 2019).
 * Real Excel labs:
 *   3.4 PivotTables: desktop only, because grouping dates in a PivotTable isn't available in Excel for the web.
 *   3.5 Combo chart, secondary axis and sparklines: desktop only (sparklines can't be added in Excel for the web).
 *   3.6 Flash Fill and Remove Duplicates: work in Excel for the web.
 */
import { orderLines, catalogue, repTiers, packPrices, priceLookups, discountBands, pivotSales, chartLabData, contactList, dupContacts, stockValue, bigSales, dashboard, PRODUCTS, SUPPLIERS } from './datasets.js';

const sheet = (name, data, extra = {}) => ({ sheets: [{ name, data, ...extra }] });
const fills = (col, from, to, f) => { const out = {}; for (let r = from; r <= to; r++) out[`${col}${r}`] = f(r); return out; };
const pad = (row, n) => [...row, ...Array(Math.max(0, n - row.length)).fill('')];
/** Orders on the left (A:F), the catalogue on the right (H:K). */
const ordersAndCatalogue = (extra = []) => (R) => {
  const o = [...orderLines(R), ...extra]; const c = catalogue(R);
  return Array.from({ length: Math.max(o.length, c.length) }, (_, i) => [...pad(o[i] || [], 6), '', ...(c[i] || [])]);
};
const W31 = { A: 90, B: 80, C: 60, D: 170, E: 100, F: 110, H: 80, I: 170, J: 100, K: 190 };

export default {
  level: 3,
  title: 'Lookups and analysis',
  tier: 'Intermediate',
  blurb: 'VLOOKUP, INDEX and MATCH, XLOOKUP, PivotTables, storytelling charts, cleaning and SUMPRODUCT.',
  placement: [
    { q: 'Which can return a value from a column to the left of the one you search?', options: ['VLOOKUP', 'HLOOKUP', 'INDEX with MATCH', 'COUNTIF'], answer: 2 },
    { q: 'In a PivotTable, where do you drag Revenue to total it for each city?', options: ['Filters', 'Rows', 'Columns', 'Values'], answer: 3 },
    { q: 'B2:B3 holds 2 and 3; C2:C3 holds 10 and 20. What is =SUMPRODUCT(B2:B3,C2:C3)?', options: ['35', '80', '50', '600'], answer: 1 },
  ],
  lessons: [
    /* ------------------------------------------------------------------ 3.1 */
    {
      id: '3.1', title: 'VLOOKUP: exact and approximate', version: 'all', minutes: 14, star: true,
      hook: { question: 'The order says MS-04. What is MS-04?', context: 'Orders list SKU codes; the catalogue knows the names and prices. A lookup brings the two together. It is one of the most used skills in business spreadsheets.' },
      concept: {
        title: 'VLOOKUP finds a row by its first column, then reads across',
        points: [
          '**=VLOOKUP(what, table, column number, FALSE)**. It looks down the **first** column of the table for "what".',
          'Column number counts from the table\'s left edge: 1 is the first column, 2 the next.',
          '**FALSE** means exact match, which is right for codes, names and IDs. Without it, VLOOKUP can return the wrong row without any error.',
          '**TRUE** means approximate: the largest value that isn\'t bigger. Right for brackets and tiers, with the first column sorted smallest first. **HLOOKUP** is the same idea, sideways.',
        ],
        diagram: { type: 'lookup', head: ['SKU', 'Product', 'Price'], rows: [['CK-01', 'Copper kettle', '39'], ['MS-04', 'Ceramic mug set', '32'], ['TT-05', 'Linen tea towels', '14']], find: 'MS-04', hitRow: 1, col: 1, formula: '=VLOOKUP("MS-04",H2:K9,2,FALSE)' },
      },
      watch: {
        book: sheet('Orders', ordersAndCatalogue(), { widths: W31, formats: { 'E2:F9': 'currency' } }),
        script: [
          { do: 'select', cell: 'D2' }, { do: 'say', text: 'Find MS-04 in the catalogue and bring back column 2, the product.' },
          { do: 'type', cell: 'D2', text: '=VLOOKUP(B2,H2:K9,2,FALSE)' },
          { do: 'say', text: 'Before filling down, pin the table so it doesn\'t slide.' },
          { do: 'type', cell: 'D2', text: '=VLOOKUP(B2,H2:K9|F4|,2,FALSE)' },
          { do: 'fill', from: 'D2', to: 'D2:D9' },
          { do: 'say', text: 'Now watch what happens without FALSE…' },
          { do: 'type', cell: 'D2', text: '=VLOOKUP(B2,$H$2:$K$9,2)' }, { do: 'fill', from: 'D2', to: 'D2:D9' },
          { do: 'say', text: 'Wrong products and #N/A. The SKUs aren\'t sorted, so approximate match guesses. Always use FALSE for codes.' },
        ],
      },
      guided: {
        id: '3.1-g',
        prompt: 'In **D2**, look up the product name for the SKU in B2 from the catalogue (H2:K9). Fill down to D9.',
        book: sheet('Orders', ordersAndCatalogue(), { widths: W31, formats: { 'E2:F9': 'currency' }, answers: ['D2:D9'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=VLOOKUP(B2,$H$2:$K$9,2,FALSE)', require: ['VLOOKUP'], accept: [['XLOOKUP'], ['INDEX', 'MATCH']] }],
        fill: { from: 'D2', to: 'D2:D9' },
        hints: [
          'What are you looking for (B2), where (the catalogue), which column (product is column 2), and exact match?',
          'Pin the catalogue with $ so it stays put when you fill down. End with FALSE.',
          'D2: =VLOOKUP(B2,$H$2:$K$9,__,FALSE)',
        ],
      },
      challenge: {
        id: '3.1-c',
        prompt: 'Reps earn commission by tier (E2:F5). In **C2**, look up each rep\'s commission rate from their sales. For example, sales of {money:52750} fall in the {money:50000} tier. Fill down to C7.',
        book: sheet('Commission', repTiers, { widths: { A: 130, B: 150, C: 140, E: 120 }, formats: { 'C2:C7': 'percent' }, answers: ['C2:C7'] }),
        start: 'C2',
        answers: [{ cell: 'C2', solution: '=VLOOKUP(B2,$E$2:$F$5,2,TRUE)', require: ['VLOOKUP'], accept: [['XLOOKUP'], ['LOOKUP'], ['INDEX', 'MATCH']] }],
        fill: { from: 'C2', to: 'C2:C7' },
        hints: [
          'No sale equals a tier exactly. You want the tier it falls into: approximate match.',
          'Approximate match is TRUE (or leave the last part out). The tiers are already sorted smallest first.',
          'C2: =VLOOKUP(B2,$E$2:$F$5,2,__)',
        ],
      },
      quiz: [
        { q: 'In =VLOOKUP(A2,D2:G50,3,FALSE), which column is returned?', options: ['C', 'F', 'G', 'The third row'], answer: 1, why: 'Count from the table\'s first column: D is 1, E is 2, F is 3.' },
        { q: 'When is approximate match (TRUE) the right choice?', options: ['Looking up product codes', 'Looking up tax brackets or commission tiers', 'Looking up names', 'Never'], answer: 1, why: 'Brackets have a "from" value, and the first column must be sorted smallest first.' },
        { spot: true, q: '**=VLOOKUP(B2,H2:K9,2,FALSE)** works in D2, but filled down, rows near the bottom show **#N/A**. Why?', options: ['FALSE should be TRUE', 'The table range slides down when filled; it needs $: $H$2:$K$9', 'VLOOKUP can\'t be filled', 'The SKUs are text'], answer: 1, why: 'Filled to D9, the table becomes H9:K16 and misses most of the catalogue.' },
      ],
      recap: {
        formula: '=VLOOKUP(B2,$H$2:$K$9,2,FALSE)', formulaNote: 'Tiers and brackets: =VLOOKUP(B2,$E$2:$F$5,2,TRUE)',
        shortcut: { win: 'F4', mac: 'Cmd+T', what: 'Pin the lookup table' },
        mistake: 'Leaving out FALSE when looking up codes, so wrong rows come back without an error.',
      },
    },

    /* ------------------------------------------------------------------ 3.2 */
    {
      id: '3.2', title: 'INDEX and MATCH', version: 'all', minutes: 13,
      hook: { question: 'We have the product name. What is its SKU, which is in the column to the left?', context: 'VLOOKUP only reads to the right. INDEX and MATCH look anywhere, and can find a row and a column at once.' },
      concept: {
        title: 'MATCH finds the position; INDEX fetches what is there',
        points: [
          '**=MATCH(what, list, 0)** returns the position: "4-pack" is item 3 of A2:A5. The 0 means exact.',
          '**=INDEX(list, n)** returns the n-th item of a list.',
          'Together: **=INDEX(return column, MATCH(what, lookup column, 0))**. The columns can be in any order.',
          'Two-way: **=INDEX(table, MATCH(row item…), MATCH(column item…))** finds a row and a column at once.',
        ],
        diagram: { type: 'lookup', head: ['Pack', 'Online', 'Store', 'Wholesale'], rows: [['Single', '12', '13.5', '9'], ['2-pack', '22', '24', '16.5'], ['4-pack', '40', '44', '30']], find: '4-pack', hitRow: 2, col: 2, twoWay: 'Store', formula: '=INDEX(B2:D5,MATCH("4-pack",A2:A5,0),MATCH("Store",B1:D1,0))' },
      },
      watch: {
        book: sheet('Prices', (R) => [...packPrices(R), [], ...priceLookups(R)], { widths: { A: 160, B: 100, C: 100, D: 110 }, formats: { 'D8:D11': 'currency' } }),
        script: [
          { do: 'type', cell: 'D8', text: '=MATCH(B8,A2:A5,0)' }, { do: 'say', text: '4-pack is the 3rd item in the pack list.' },
          { do: 'type', cell: 'D8', text: '=MATCH(C8,B1:D1,0)' }, { do: 'say', text: 'Store is the 2nd channel across the top.' },
          { do: 'type', cell: 'D8', text: '=INDEX(B2:D5,MATCH(B8,A2:A5,0),MATCH(C8,B1:D1,0))' },
          { do: 'say', text: 'INDEX goes to row 3, column 2 of the price table.' },
          { do: 'format', range: 'D8', format: 'currency' },
          { do: 'evaluate', cell: 'D8' },
        ],
      },
      guided: {
        id: '3.2-g',
        prompt: 'The SKU sits **left** of the product name, so VLOOKUP can\'t reach it. In **G2**, use INDEX and MATCH to find the SKU for the product in F2. Fill down to G5.',
        book: sheet('Catalogue', (R) => { const c = catalogue(R); const pick = [3, 0, 6, 4]; return c.map((row, i) => [...row, '', ...(i === 0 ? ['Product', 'SKU'] : i <= 4 ? [PRODUCTS[pick[i - 1]]] : [])]); }, { widths: { A: 80, B: 170, C: 100, D: 190, F: 170, G: 90 }, answers: ['G2:G5'] }),
        start: 'G2',
        answers: [{ cell: 'G2', solution: '=INDEX($A$2:$A$9,MATCH(F2,$B$2:$B$9,0))', require: ['INDEX', 'MATCH'], accept: [['XLOOKUP']] }],
        fill: { from: 'G2', to: 'G2:G5' },
        hints: [
          'MATCH finds which row of the Product column holds F2. INDEX then reads the SKU column at that row.',
          'Pin both columns with $. MATCH ends with 0 for an exact match.',
          'G2: =INDEX($A$2:$A$9,MATCH(F2,$__$2:$__$9,0))',
        ],
      },
      challenge: {
        id: '3.2-c',
        prompt: 'In **D8**, look up the price for the pack (B8) **and** channel (C8) from the price table. Fill down to D11.',
        book: sheet('Prices', (R) => [...packPrices(R), [], ...priceLookups(R)], { widths: { A: 160, B: 100, C: 100, D: 110 }, formats: { 'D8:D11': 'currency' }, answers: ['D8:D11'] }),
        start: 'D8',
        answers: [{ cell: 'D8', solution: '=INDEX($B$2:$D$5,MATCH(B8,$A$2:$A$5,0),MATCH(C8,$B$1:$D$1,0))', require: ['INDEX', 'MATCH'], accept: [['XLOOKUP']] }],
        fill: { from: 'D8', to: 'D8:D11' },
        hints: [
          'Two questions: which row (the pack) and which column (the channel). That is two MATCHes inside one INDEX.',
          'Row: MATCH(B8,$A$2:$A$5,0). Column: MATCH(C8,$B$1:$D$1,0). The table is $B$2:$D$5.',
          'D8: =INDEX($B$2:$D$5,MATCH(B8,$A$2:$A$5,0),MATCH(__,$B$1:$D$1,0))',
        ],
      },
      quiz: [
        { q: 'A2:A5 holds Single, 2-pack, 4-pack, 6-pack. What does =MATCH("4-pack",A2:A5,0) return?', options: ['A4', '3', '4', '"4-pack"'], answer: 1, why: 'MATCH returns a position in the list, not a cell or a value.' },
        { q: 'What can INDEX and MATCH do that VLOOKUP can\'t?', options: ['Exact match', 'Return a value from a column to the left of the lookup column', 'Use $ signs', 'Work with numbers'], answer: 1, why: 'The return column and the lookup column are separate, so either can be on either side.' },
        { spot: true, q: '**=INDEX(B2:B9,MATCH(F2,A2:A9))** returns the wrong row for product codes. What is missing?', options: ['A $ in F2', 'The 0 at the end of MATCH for an exact match', 'A third INDEX argument', 'Brackets around B2:B9'], answer: 1, why: 'Without 0, MATCH assumes a sorted list and finds an approximate position.' },
      ],
      recap: {
        formula: '=INDEX($A$2:$A$9,MATCH(F2,$B$2:$B$9,0))', formulaNote: 'Two-way: =INDEX(table,MATCH(row…,0),MATCH(col…,0))',
        shortcut: { win: 'Ctrl+Shift+Enter', mac: 'Cmd+Shift+Enter', what: 'Not needed here: INDEX/MATCH is a normal formula' },
        mistake: 'Leaving out the 0 in MATCH, so it does an approximate match.',
      },
    },

    /* ------------------------------------------------------------------ 3.3 */
    {
      id: '3.3', title: 'XLOOKUP and XMATCH', version: '2021', minutes: 11,
      hook: { question: 'Can one function do the lookup and show "Not found" for missing items?', context: 'XLOOKUP is the modern lookup: separate lookup and return columns, exact match by default, and a built-in answer for missing items.' },
      concept: {
        title: 'XLOOKUP: look here, return from there',
        points: [
          '**=XLOOKUP(what, lookup column, return column)**. Exact match is the default, so there is no FALSE to forget.',
          'Fourth argument: what to show if nothing matches, such as **"Not found"**.',
          'Fifth argument, match mode: **-1** finds the exact value or the next smaller one. Use it for bands and tiers, sorted or not.',
          '**XMATCH** is MATCH with the same defaults. Both need Excel 2021, Microsoft 365 or Excel for the web.',
        ],
        diagram: { type: 'lookup', head: ['SKU', 'Product', 'Price', 'Supplier'], rows: [['CK-01', 'Copper kettle', '39', 'Quillfield'], ['TT-05', 'Linen tea towels', '14', 'Orrin & Vale'], ['ZZ-99', '—', '—', '—']], find: 'TT-05', hitRow: 1, col: 3, formula: '=XLOOKUP(B2,H2:H9,K2:K9,"Not found")' },
      },
      watch: {
        book: sheet('Orders', ordersAndCatalogue([['SO-5009', 'ZZ-99', 3]]), { widths: W31, formats: { 'E2:F10': 'currency' } }),
        script: [
          { do: 'type', cell: 'D2', text: '=XLOOKUP(B2,$H$2:$H$9,$I$2:$I$9)' },
          { do: 'say', text: 'Look in the SKU column, return from the Product column. Exact by default.' },
          { do: 'fill', from: 'D2', to: 'D2:D10' },
          { do: 'say', text: 'ZZ-99 was discontinued, so the last row is #N/A.' },
          { do: 'type', cell: 'D2', text: '=XLOOKUP(B2,$H$2:$H$9,$I$2:$I$9,"Not found")' }, { do: 'fill', from: 'D2', to: 'D2:D10' },
          { do: 'say', text: 'The fourth argument handles it.' },
        ],
      },
      guided: {
        id: '3.3-g',
        prompt: 'In **D2**, use **XLOOKUP** to bring back the product for the SKU in B2, showing **Not found** for unknown codes. Fill down to D10.',
        book: sheet('Orders', ordersAndCatalogue([['SO-5009', 'ZZ-99', 3]]), { widths: W31, formats: { 'E2:F10': 'currency' }, answers: ['D2:D10'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=XLOOKUP(B2,$H$2:$H$9,$I$2:$I$9,"Not found")', require: ['XLOOKUP'] }],
        fill: { from: 'D2', to: 'D2:D10' },
        hints: ['XLOOKUP needs: what to find, where to look, what to return, and then the "not found" text.', 'Look in $H$2:$H$9, return from $I$2:$I$9.', 'D2: =XLOOKUP(B2,$H$2:$H$9,$I$2:$I$9,"__")'],
      },
      challenge: {
        id: '3.3-c',
        prompt: 'Order discounts depend on value bands (E2:F5). In **C2**, use **XLOOKUP** to find each order\'s discount: the band at or just below its value. Fill down to C7.',
        book: sheet('Discounts', discountBands, { widths: { B: 120, C: 110, E: 120 }, formats: { 'C2:C7': 'percent' }, answers: ['C2:C7'] }),
        start: 'C2',
        answers: [{ cell: 'C2', solution: '=XLOOKUP(B2,$E$2:$E$5,$F$2:$F$5,,-1)', require: ['XLOOKUP'] }],
        fill: { from: 'C2', to: 'C2:C7' },
        hints: [
          'No order value equals a band exactly, so exact match won\'t work. Use the match-mode argument.',
          'Match mode is the 5th argument. -1 means "exact, or the next smaller". Skip the 4th with two commas.',
          'C2: =XLOOKUP(B2,$E$2:$E$5,$F$2:$F$5,,__)',
        ],
      },
      quiz: [
        { q: 'What is XLOOKUP\'s default match type?', options: ['Approximate', 'Exact', 'Wildcard', 'Sorted'], answer: 1, why: 'XLOOKUP uses exact match by default. VLOOKUP does not.' },
        { q: 'A colleague uses Excel 2019. What happens to a file with XLOOKUP?', options: ['It works the same', 'The formulas show #NAME? or can\'t be recalculated', 'It converts to VLOOKUP', 'Excel 2019 refuses to open it'], answer: 1, why: 'XLOOKUP needs Excel 2021, Microsoft 365 or Excel for the web. Use INDEX/MATCH when sharing with older versions.' },
        { spot: true, q: '**=XLOOKUP(B2,E2:E5,F2:F5)** returns #N/A for an order of {money:760}, though the bands start at {money:500} and {money:1000}. Why?', options: ['XLOOKUP can\'t use money', 'It is doing an exact match; add match mode -1 for "next smaller"', 'E2:E5 needs sorting', 'It needs FALSE'], answer: 1, why: '{money:760} isn\'t in the list. Match mode -1 falls back to the {money:500} band.' },
      ],
      recap: {
        formula: '=XLOOKUP(B2,$H$2:$H$9,$I$2:$I$9,"Not found")', formulaNote: 'Bands: =XLOOKUP(B2,$E$2:$E$5,$F$2:$F$5,,-1)',
        shortcut: { win: 'Shift+F3', mac: 'Shift+F3', what: 'Insert Function: see each argument explained' },
        mistake: 'Sending XLOOKUP to someone on Excel 2016 or 2019.',
      },
    },

    /* ------------------------------------------------------------------ 3.4 */
    {
      id: '3.4', title: 'PivotTables', version: 'all', minutes: 15, star: true,
      hook: { question: 'Can we get revenue by city, by month and by category in under a minute?', context: 'A PivotTable summarises thousands of rows by dragging fields. First you\'ll build one summary by hand to see what it does; then you\'ll build the real thing in Excel.' },
      concept: {
        title: 'A PivotTable groups rows and adds them up without formulas',
        points: [
          'Drag a field to **Rows** (City), another to **Values** (Revenue) and Excel sums each group.',
          '**Columns** splits it the other way; **Filters** and **Slicers** narrow it to one category with a click.',
          'Group dates into months or quarters, and **Show Values As → % of Grand Total** for shares.',
          'A PivotTable doesn\'t update by itself: **Refresh** after the data changes. Grouping dates needs desktop Excel.',
        ],
        diagram: 'pivot',
      },
      watch: {
        book: sheet('Sales', (R) => pivotSales(R).map((r, i) => [...r, '', ...(i === 0 ? ['City', 'Revenue', '% of total'] : i <= 4 ? [R.cities[i - 1]] : [])]), { widths: { A: 110, B: 110, C: 110, D: 110, F: 110, G: 120, H: 110 }, formats: { 'G2:G5': 'currency', 'H2:H5': 'percent' } }),
        script: [
          { do: 'say', text: 'This is what a PivotTable does for you: one total per city.' },
          { do: 'type', cell: 'G2', text: '=SUMIF($B$2:$B$61,F2,$D$2:$D$61)' }, { do: 'fill', from: 'G2', to: 'G2:G5' },
          { do: 'type', cell: 'H2', text: '=G2/SUM($G$2:$G$5)' }, { do: 'fill', from: 'H2', to: 'H2:H5' },
          { do: 'say', text: 'A PivotTable builds this, or any other split, when you drag fields. You\'ll do that in the lab.' },
        ],
      },
      guided: {
        id: '3.4-g',
        prompt: 'Build the summary a PivotTable would make. In **G2**, total the revenue for the city in F2. Fill down to G5.',
        book: sheet('Sales', (R) => pivotSales(R).map((r, i) => [...r, '', ...(i === 0 ? ['City', 'Revenue', '% of total'] : i <= 4 ? [R.cities[i - 1]] : [])]), { widths: { A: 110, B: 110, C: 110, D: 110, F: 110, G: 120, H: 110 }, formats: { 'G2:G5': 'currency', 'H2:H5': 'percent' }, frozen: true, answers: ['G2:G5'] }),
        start: 'G2',
        answers: [{ cell: 'G2', solution: '=SUMIF($B$2:$B$61,F2,$D$2:$D$61)', require: ['SUMIF'], accept: [['SUMIFS']] }],
        fill: { from: 'G2', to: 'G2:G5' },
        hints: ['One total per city from 60 rows: SUMIF.', 'Look in City (B), match F2, add Revenue (D). Pin the ranges.', 'G2: =SUMIF($B$2:$B$61,F2,$D$2:$D$61)'],
      },
      challenge: {
        id: '3.4-c',
        prompt: 'PivotTables can "show values as % of grand total". Do it by hand: in **H2**, show each city\'s share of all revenue. Fill down to H5.',
        book: sheet('Sales', (R) => pivotSales(R).map((r, i) => [...r, '', ...(i === 0 ? ['City', 'Revenue', '% of total'] : i <= 4 ? [R.cities[i - 1]] : [])]), { widths: { A: 110, B: 110, C: 110, D: 110, F: 110, G: 120, H: 110 }, formulas: fills('G', 2, 5, (r) => `=SUMIF($B$2:$B$61,F${r},$D$2:$D$61)`), formats: { 'G2:G5': 'currency', 'H2:H5': 'percent' }, frozen: true, answers: ['H2:H5'] }),
        start: 'H2',
        answers: [{ cell: 'H2', solution: '=G2/SUM($G$2:$G$5)' }],
        fill: { from: 'H2', to: 'H2:H5' },
        hints: ['A share is the part divided by the whole.', 'The whole is the sum of G2:G5. Pin it with $ before filling down.', 'H2: =G2/SUM($G$2:$G$5)'],
      },
      lab: {
        id: '3.4-lab', where: 'desktop', title: 'Build a PivotTable with a slicer',
        intro: 'You\'ll build the real PivotTable in desktop Excel. No desktop Excel? Watch the walkthrough and answer two questions instead.',
        steps: [
          'Download the starter file and open it in desktop Excel (Windows or Mac).',
          'Click inside the data, then **Insert → PivotTable → OK** (new worksheet).',
          'Drag **City** to Rows and **Revenue** to Values. Drag **Date** to Columns, then right-click a date → **Group → Months**.',
          'Right-click a revenue number → **Show Values As → % of Grand Total**.',
          'With the PivotTable selected, **PivotTable Analyze → Insert Slicer → Category**.',
          'Save and upload the file here.',
        ],
        book: sheet('Sales', pivotSales, { widths: { A: 110, B: 110, C: 110, D: 110 } }),
        checks: [
          { type: 'pivot', rows: ['City'], values: ['Revenue'], label: 'City in Rows, Revenue in Values' },
          { type: 'pivotGrouped', label: 'Dates grouped' },
          { type: 'pivotShowAs', label: 'Shown as % of grand total' },
          { type: 'slicer', label: 'A slicer' },
        ],
        rubric: ['The pivot fits on one screen.', 'The slicer filters the numbers when you click a category.', 'Percentages add up to 100% in the Grand Total.'],
        walkthrough: [
          { tab: 'Insert', button: 'PivotTable', say: 'Click inside the data, then Insert → PivotTable. Excel picks the whole table.' },
          { pane: ['City', 'Rows'], say: 'Drag City into Rows: one row per city.' },
          { pane: ['Revenue', 'Values'], say: 'Drag Revenue into Values: Excel sums it for each city.' },
          { pane: ['Date', 'Columns'], say: 'Drag Date into Columns, then right-click a date → Group → Months.' },
          { menu: 'Show Values As → % of Grand Total', say: 'Right-click a number to show each cell as a share of the total.' },
          { tab: 'PivotTable Analyze', button: 'Insert Slicer', say: 'Insert a slicer for Category: one-click filter buttons.' },
        ],
        check: [
          { q: 'Where do you drag Revenue to get one total per city?', options: ['Filters', 'Values', 'Columns', 'Rows'], answer: 1 },
          { q: 'You add 200 new sales to the data. What must you do?', options: ['Nothing, it updates itself', 'Refresh the PivotTable', 'Rebuild it from scratch', 'Sort the data'], answer: 1 },
        ],
        docs: 'Microsoft Support: "Create a PivotTable to analyze worksheet data" and "Group or ungroup data in a PivotTable" (grouping is not available in Excel for the web).',
      },
      quiz: [
        { q: 'You want one row per category and the total units for each. Where do Category and Units go?', options: ['Category → Values, Units → Rows', 'Category → Rows, Units → Values', 'Both in Filters', 'Both in Columns'], answer: 1, why: 'Rows are the groups; Values are what gets added up.' },
        { q: 'What does a slicer do?', options: ['Cuts the table in half', 'Filters the PivotTable with clickable buttons', 'Sorts the data', 'Deletes rows'], answer: 1, why: 'Slicers are visual filters. One slicer can drive several PivotTables.' },
        { spot: true, q: 'A colleague updated last week\'s sales, but the PivotTable still shows the old totals. Why?', options: ['PivotTables can\'t be updated', 'It needs a Refresh (PivotTable Analyze → Refresh)', 'The data must be sorted', 'Excel for the web is needed'], answer: 1, why: 'PivotTables keep a snapshot of the data until you refresh.' },
      ],
      recap: {
        formula: 'Rows: City · Values: Sum of Revenue', formulaNote: 'By hand: =SUMIF($B$2:$B$61,F2,$D$2:$D$61)',
        shortcut: { win: 'Alt+F5', mac: 'Cmd+Option+P', what: 'Refresh the PivotTable (Mac: from PivotTable Analyze)' },
        mistake: 'Forgetting to refresh after the data changes.',
      },
    },

    /* ------------------------------------------------------------------ 3.5 */
    {
      id: '3.5', title: 'Charts that tell a story', version: 'all', minutes: 13,
      hook: { question: 'Units went up 120%, revenue went up 111%. How do you show both on one chart?', context: 'Units and revenue live on different scales. A combo chart with a second axis shows both on one chart; sparklines show a trend inside a single cell.' },
      concept: {
        title: 'Pick the chart from the question, then remove everything else',
        points: [
          'One message per chart, written as its title: "Holiday sales doubled".',
          '**Combo chart**: columns for one series, a line for another. Put the line on a **secondary axis** when the scales differ.',
          '**Sparklines** are small charts inside a cell: one trend per row, next to the numbers.',
          'Combo charts with a secondary axis and sparklines are made in desktop Excel; this lesson\'s lab uses it.',
        ],
        diagram: 'combo',
      },
      watch: {
        book: sheet('Sales', (R) => chartLabData(R).map((r, i) => (i === 0 ? [...r, 'Revenue growth'] : r)), { widths: { A: 160, B: 90, C: 120, D: 140 }, formats: { 'D3:D13': { type: 'percent', decimals: 1 } } }),
        script: [
          { do: 'type', cell: 'D3', text: '=C3/C2-1' }, { do: 'say', text: 'Growth = this month ÷ last month − 1.' },
          { do: 'fill', from: 'D3', to: 'D3:D13' },
          { do: 'say', text: 'November and December jump. That is the point the chart should make.' },
          { do: 'chart', chart: 'column', range: 'A15:E19' },
          { do: 'say', text: 'For four products over four quarters, clustered columns compare each quarter side by side.' },
        ],
      },
      guided: {
        id: '3.5-g',
        prompt: 'In **D3**, work out February\'s revenue growth over January (this month ÷ last month − 1). Fill down to D13.',
        book: sheet('Sales', (R) => chartLabData(R).map((r, i) => (i === 0 ? [...r, 'Revenue growth'] : r)), { widths: { A: 160, B: 90, C: 120, D: 140 }, formats: { 'D3:D13': { type: 'percent', decimals: 1 } }, answers: ['D3:D13'] }),
        start: 'D3',
        answers: [{ cell: 'D3', solution: '=C3/C2-1' }],
        fill: { from: 'D3', to: 'D3:D13' },
        hints: ['Growth compares two neighbouring months.', 'Divide this month by the month above, then take away 1.', 'D3: =C3/C2-1'],
      },
      challenge: {
        id: '3.5-c',
        prompt: 'Compare the four products **quarter by quarter** (A15:E19). Choose the chart that makes the comparison clearest.',
        book: sheet('Sales', (R) => chartLabData(R).map((r, i) => (i === 0 ? [...r, 'Revenue growth'] : r)), { widths: { A: 160, B: 90, C: 120, D: 140 }, formulas: fills('D', 3, 13, (r) => `=C${r}/C${r - 1}-1`), formats: { 'D3:D13': { type: 'percent', decimals: 1 } } }),
        start: 'A15',
        checks: [{ type: 'chart', types: ['column', 'bar'], range: 'A15:E19', why: { pie: 'g.chartPieSeries', line: 'g.chartLineQuarters' } }],
        solve: [{ do: 'chart', chart: 'column', range: 'A15:E19' }],
        hints: ['You\'re comparing products within each quarter: side-by-side bars.', 'A clustered column chart puts each quarter\'s four products next to each other.', 'Select A15:E19 → Chart → Column → Place chart'],
      },
      lab: {
        id: '3.5-lab', where: 'desktop', title: 'A combo chart and sparklines',
        intro: 'Combo charts with a secondary axis, and sparklines, are made in desktop Excel. No desktop Excel? Watch the walkthrough and answer two questions instead.',
        steps: [
          'Download the starter file and open it in desktop Excel.',
          'Select **A1:C13**, then **Insert → Combo Chart → Clustered Column – Line on Secondary Axis**.',
          'Check that Units are columns and Revenue is the line on the secondary (right) axis. Give the chart a title that tells the story.',
          'Select **F16:F19**, then **Insert → Sparklines → Line**, with the data range **B16:E19**.',
          'Save and upload the file here.',
        ],
        book: sheet('Sales', chartLabData, { widths: { A: 160, B: 90, C: 120, F: 120 } }),
        checks: [
          { type: 'combo', label: 'Columns and a line in one chart' },
          { type: 'secondaryAxis', label: 'A secondary axis' },
          { type: 'sparklines', min: 4, label: 'Sparklines in F16:F19' },
        ],
        rubric: ['The chart title says what happened, not just "Sales".', 'Both axes have readable labels.', 'Each product row has its own sparkline.'],
        walkthrough: [
          { tab: 'Insert', button: 'Combo Chart', say: 'Select A1:C13, then Insert → Combo Chart.' },
          { menu: 'Clustered Column – Line on Secondary Axis', say: 'Units become columns; Revenue becomes a line on its own axis.' },
          { chart: true, say: 'Two scales, one story: both climb into the holidays.' },
          { tab: 'Insert', button: 'Sparklines → Line', say: 'Select F16:F19, then Insert → Sparklines → Line, data B16:E19.' },
          { spark: true, say: 'A trend for each product, right next to its numbers.' },
        ],
        check: [
          { q: 'Units are in the hundreds, revenue in the tens of thousands. How do you chart both?', options: ['Two pie charts', 'A combo chart with revenue on a secondary axis', 'Divide revenue by 100', 'A single line chart'], answer: 1 },
          { q: 'Where does a sparkline live?', options: ['In its own chart sheet', 'Inside a single cell', 'In the header', 'Only in PivotTables'], answer: 1 },
        ],
        docs: 'Microsoft Support: "Create a combo chart with a secondary axis" and "Use sparklines to show data trends" (sparklines can\'t be added in Excel for the web).',
      },
      quiz: [
        { q: 'Revenue ({money:20000}–{money:45000}) and units (500–1,400) on one chart. What helps most?', options: ['A pie chart', 'A secondary axis for one of them', '3-D columns', 'Smaller fonts'], answer: 1, why: 'On one axis, units would be a flat line along the bottom.' },
        { q: 'Which title tells a story?', options: ['Chart 1', 'Sales by month', 'Holiday sales doubled', 'Data'], answer: 2, why: 'Say the message; the reader shouldn\'t have to find it.' },
        { spot: true, q: 'A chart shows units and revenue on **one axis**. The units line is flat at the bottom. What is the fix?', options: ['Delete the units', 'Move units to a secondary axis (combo chart)', 'Use a pie chart', 'Sort the data'], answer: 1, why: 'Different scales need their own axes.' },
      ],
      recap: {
        formula: '=C3/C2-1', formulaNote: 'Combo chart: columns + line on a secondary axis · sparklines: one trend per row',
        shortcut: { win: 'Alt+F1', mac: 'Fn+Option+F1', what: 'Insert a default chart of the selection' },
        mistake: 'Two series with very different scales on one axis.',
      },
    },

    /* ------------------------------------------------------------------ 3.6 */
    {
      id: '3.6', title: 'Cleaning data', version: 'all', minutes: 13,
      hook: { question: 'The supplier list came from three people. How do we make it usable?', context: 'Odd spacing, random capitals, duplicates and full names that need splitting. Formulas fix it reliably; Flash Fill and Remove Duplicates fix it fast.' },
      concept: {
        title: 'Clean with formulas when it must update; with tools when it\'s one-off',
        points: [
          '**TRIM** removes extra spaces; **CLEAN** removes invisible characters from pasted text; **PROPER** fixes capitals.',
          'Split text with formulas: **=LEFT(B2,FIND(" ",B2)-1)** is everything before the first space.',
          '**Flash Fill** (Ctrl+E) copies a pattern from one example you type. **Remove Duplicates** (Data tab) deletes repeated rows.',
          'Flash Fill and Remove Duplicates work in Excel for the web. **Text to Columns** is a desktop tool, but the formulas work everywhere.',
        ],
        diagram: { type: 'transform', rows: [['"  quillfield METALS "', '=PROPER(TRIM(A2))', 'Quillfield Metals'], ['"Rosa Delgado"', '=LEFT(B2,FIND(" ",B2)-1)', 'Rosa'], ['14 rows', 'Remove Duplicates', '6 rows']] },
      },
      watch: {
        book: sheet('Suppliers', contactList, { widths: { A: 230, B: 150, C: 200, D: 120 } }),
        script: [
          { do: 'type', cell: 'C2', text: '=PROPER(TRIM(A2))' }, { do: 'fill', from: 'C2', to: 'C2:C7' },
          { do: 'say', text: 'Spaces and capitals fixed, and it updates if the raw list changes.' },
          { do: 'type', cell: 'D2', text: '=FIND(" ",B2)' }, { do: 'say', text: 'FIND gives the position of the first space…' },
          { do: 'type', cell: 'D2', text: '=LEFT(B2,FIND(" ",B2)-1)' }, { do: 'say', text: '…so LEFT can take everything before it.' },
        ],
      },
      guided: {
        id: '3.6-g',
        prompt: 'In **C2**, clean the supplier name: no extra spaces, each word capitalised. Fill down to C7.',
        book: sheet('Suppliers', contactList, { widths: { A: 230, B: 150, C: 200, D: 120 }, answers: ['C2:C7'] }),
        start: 'C2',
        answers: [{ cell: 'C2', solution: '=PROPER(TRIM(A2))', require: ['TRIM', 'PROPER'] }],
        fill: { from: 'C2', to: 'C2:C7' },
        hints: ['Same two tools as Level 2: one for spaces, one for capitals.', 'Put TRIM inside PROPER.', 'C2: =PROPER(TRIM(A2))'],
      },
      challenge: {
        id: '3.6-c',
        prompt: 'In **D2**, take the contact\'s **first name** from B2 (everything before the first space). Fill down to D7.',
        book: sheet('Suppliers', contactList, { widths: { A: 230, B: 150, C: 200, D: 120 }, formulas: fills('C', 2, 7, (r) => `=PROPER(TRIM(A${r}))`), answers: ['D2:D7'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=LEFT(B2,FIND(" ",B2)-1)', require: ['LEFT'] }],
        fill: { from: 'D2', to: 'D2:D7' },
        hints: ['Where does the first name end? At the first space.', 'FIND(" ",B2) gives that position. Take one less character with LEFT.', 'D2: =LEFT(B2,FIND(" ",B2)-__)'],
      },
      lab: {
        id: '3.6-lab', where: 'web', title: 'Flash Fill and Remove Duplicates',
        intro: 'Two fast cleaning tools that work in the free Excel for the web.',
        steps: [
          'Download the starter file and open it in Excel (on the web: upload to OneDrive and open).',
          'Click in the data, then **Data → Remove Duplicates**. Keep Supplier, Contact and City ticked, and click OK. 14 rows become 6.',
          'In **E2**, type the first contact\'s first name. Then press **Ctrl+E** (or **Data → Flash Fill**) to fill the rest.',
          'Save the file (on the web: File → Save As → Download a copy) and upload it here.',
        ],
        book: sheet('Contacts', dupContacts, { widths: { A: 190, B: 150, C: 110, D: 150, E: 120 } }),
        checks: [
          { type: 'unique', range: 'A2:C15', rows: 6, label: 'Duplicates removed' },
          { type: 'column', range: 'E2:E7', solution: '=LEFT(D2,FIND(" ",D2)-1)', label: 'First names in E2:E7' },
        ],
        rubric: ['No supplier appears twice.', 'Every first name matches its full name.'],
        docs: 'Microsoft Support: "Using Flash Fill in Excel" and "Filter for unique values or remove duplicate values" (both list Excel for the web).',
      },
      quiz: [
        { q: 'Text pasted from a website has invisible characters that TRIM doesn\'t remove. What can help?', options: ['UPPER', 'CLEAN', 'LEN', 'PROPER'], answer: 1, why: 'CLEAN removes non-printing characters. =TRIM(CLEAN(A2)) handles both.' },
        { q: 'What does Flash Fill need from you?', options: ['A formula', 'One or two typed examples of the result', 'A PivotTable', 'A sorted list'], answer: 1, why: 'It spots the pattern in your example and fills the rest. It won\'t update if the source changes.' },
        { spot: true, q: 'After **Remove Duplicates** on the Contact column only, two different suppliers lost a row. Why?', options: ['Remove Duplicates is random', 'It compared only Contact, so two suppliers sharing a contact looked like duplicates', 'The data was sorted', 'It needs CLEAN first'], answer: 1, why: 'Choose every column that makes a row unique.' },
      ],
      recap: {
        formula: '=LEFT(B2,FIND(" ",B2)-1)', formulaNote: 'Clean names: =PROPER(TRIM(A2)) · invisible characters: CLEAN',
        shortcut: { win: 'Ctrl+E', mac: 'Ctrl+E', what: 'Flash Fill' },
        mistake: 'Removing duplicates on one column when a row is only a duplicate across several.',
      },
    },

    /* ------------------------------------------------------------------ 3.7 */
    {
      id: '3.7', title: 'Named ranges and SUMPRODUCT', version: 'all', minutes: 12,
      hook: { question: 'What is all our stock worth, in one formula?', context: 'Names make formulas easier to read: =D2*(1+FreightRate) is clearer than =D2*(1+$H$1). SUMPRODUCT multiplies and adds whole columns at once.' },
      concept: {
        title: 'Names explain formulas; SUMPRODUCT multiplies and adds in one go',
        points: [
          'Select a cell, type a name in the **Name Box** (left of the formula bar) and press Enter. Now **FreightRate** means $H$1 everywhere.',
          'A name is absolute, so it never slides when you fill.',
          '**=SUMPRODUCT(B2:B9,D2:D9)** multiplies row by row and adds the results: units × cost for every product.',
          'Conditions become 1s and 0s: **=SUMPRODUCT((C2:C9="Quillfield Metals")*B2:B9*D2:D9)** only counts that supplier.',
        ],
        diagram: { type: 'anatomy', formula: '=SUMPRODUCT((C2:C9="Quillfield")*B2:B9*D2:D9)', parts: [['(C2:C9="Quillfield")', '1 where the supplier matches, 0 elsewhere'], ['B2:B9', 'Units, row by row'], ['D2:D9', 'Unit cost, row by row']], result: 'one total, no helper column' },
      },
      watch: {
        book: sheet('Stock', stockValue, { widths: { A: 170, B: 70, C: 190, D: 100, E: 150, G: 190, H: 120 }, formats: { 'E2:E9': 'currency', 'H11:H12': 'currency' } }),
        script: [
          { do: 'name', name: 'FreightRate', range: 'H1' }, { do: 'say', text: 'H1 now has a name.' },
          { do: 'type', cell: 'E2', text: '=D2*(1+FreightRate)' }, { do: 'fill', from: 'E2', to: 'E2:E9' },
          { do: 'say', text: 'No $ needed: a name always points at the same cell.' },
          { do: 'type', cell: 'H11', text: '=SUMPRODUCT(B2:B9,D2:D9)' },
          { do: 'say', text: 'Units × cost for every row, added up.' },
        ],
      },
      guided: {
        id: '3.7-g',
        prompt: 'Click **H1**, type **FreightRate** in the Name Box and press Enter. Then in **E2**, work out cost with freight, unit cost × (1 + FreightRate), and fill down to E9.',
        book: sheet('Stock', stockValue, { widths: { A: 170, B: 70, C: 190, D: 100, E: 150, G: 190, H: 120 }, formats: { 'E2:E9': 'currency', 'H11:H12': 'currency' }, answers: ['E2:E9'] }),
        start: 'H1',
        checks: [{ type: 'name', name: 'FreightRate', range: 'H1' }],
        answers: [{ cell: 'E2', solution: '=D2*(1+FreightRate)', useName: 'FreightRate' }],
        fill: { from: 'E2', to: 'E2:E9' },
        solve: [{ do: 'name', name: 'FreightRate', range: 'H1' }, { do: 'type', cell: 'E2', text: '=D2*(1+FreightRate)' }, { do: 'fill', from: 'E2', to: 'E2:E9' }],
        hints: ['The Name Box is the box on the left that usually shows the cell address.', 'Select H1, click the Name Box, type FreightRate, press Enter. Then use the name in the formula.', 'E2: =D2*(1+FreightRate), fill down.'],
      },
      challenge: {
        id: '3.7-c',
        prompt: `In **H11**, work out the value of all stock (units × unit cost, added up) with **one SUMPRODUCT**. In **H12**, do the same for **${SUPPLIERS[0]}** only.`,
        book: sheet('Stock', stockValue, { widths: { A: 170, B: 70, C: 190, D: 100, E: 150, G: 190, H: 120 }, formats: { 'E2:E9': 'currency', 'H11:H12': 'currency' }, answers: ['H11:H12'] }),
        start: 'H11',
        answers: [
          { cell: 'H11', solution: '=SUMPRODUCT(B2:B9,D2:D9)', require: ['SUMPRODUCT'] },
          { cell: 'H12', solution: `=SUMPRODUCT((C2:C9="${SUPPLIERS[0]}")*B2:B9*D2:D9)`, require: ['SUMPRODUCT'] },
        ],
        hints: [
          'SUMPRODUCT multiplies two columns row by row and adds the results.',
          `For one supplier, multiply by a test that is 1 for that supplier and 0 otherwise: (C2:C9="${SUPPLIERS[0]}").`,
          `H11: =SUMPRODUCT(B2:B9,D2:D9)   H12: =SUMPRODUCT((C2:C9="${SUPPLIERS[0]}")*B2:B9*__)`,
        ],
      },
      quiz: [
        { q: 'H1 is named FreightRate. You fill =D2*(1+FreightRate) down. What does row 5 hold?', options: ['=D5*(1+FreightRate)', '=D5*(1+H4)', '=D2*(1+FreightRate)', '#NAME?'], answer: 0, why: 'D2 moves; the name always means H1.' },
        { q: 'B2:B3 is 2 and 3; C2:C3 is 10 and 20. What is =SUMPRODUCT(B2:B3,C2:C3)?', options: ['35', '80', '50', '6'], answer: 1, why: '2×10 + 3×20 = 20 + 60 = 80.' },
        { spot: true, q: '**=SUMPRODUCT(B2:B9,D2:D10)** shows #VALUE!. Why?', options: ['SUMPRODUCT needs a name', 'The ranges are different sizes', 'B2:B9 has text', 'It needs SUMIF'], answer: 1, why: 'Every array in SUMPRODUCT must be the same size: 8 rows and 9 rows don\'t pair up.' },
      ],
      recap: {
        formula: '=SUMPRODUCT(B2:B9,D2:D9)', formulaNote: 'With a condition: =SUMPRODUCT((C2:C9="…")*B2:B9*D2:D9) · names: =D2*(1+FreightRate)',
        shortcut: { win: 'Ctrl+F3', mac: 'Cmd+F3', what: 'Name Manager: see and edit every name' },
        mistake: 'SUMPRODUCT ranges of different sizes.',
      },
    },
  ],

  /* ------------------------------------------------------------------ Capstone */
  capstone: {
    id: '3.cap', title: 'Capstone: a sales dashboard from 2,000 rows', minutes: 15, version: 'all',
    intro: 'Six months of Larkhill Home sales: 2,000 orders on the Data tab, already a Table called Sales. The owner wants one screen: totals, a city breakdown, the best city and a chart.',
    task: {
      id: '3.cap-t',
      prompt: 'Build the **Dashboard** from the **Data** tab. Formulas can point at Data!B2:B2001 or use the table: Sales[City].',
      book: {
        sheets: [
          { name: 'Dashboard', data: dashboard, widths: { A: 190, B: 140, C: 100 }, formats: { B3: 'currency', B5: 'currency', 'B8:B13': 'currency', B16: 'currency' }, answers: ['B3:B5', 'B8:C13', 'B15:B16'] },
          { name: 'Data', data: bigSales, widths: { A: 100, B: 110, C: 130, D: 160, E: 60, F: 100 }, formats: { 'F2:F2001': 'currency' }, tables: [{ range: 'A1:F2001', name: 'Sales' }], frozen: true },
        ],
      },
      start: 'B3',
      tol: 0.05,
      parts: [
        { label: 'Total revenue (B3), number of orders (B4) and average order value (B5)', answers: [{ cell: 'B3', solution: '=SUM(Data!F2:F2001)', require: ['SUM'] }, { cell: 'B4', solution: '=COUNTA(Data!A2:A2001)' }, { cell: 'B5', solution: '=B3/B4' }] },
        { label: 'Revenue per city, B8:B13, filled down', answers: [{ cell: 'B8', solution: '=SUMIF(Data!$B$2:$B$2001,A8,Data!$F$2:$F$2001)', require: ['SUMIF'], accept: [['SUMIFS']] }], fill: { from: 'B8', to: 'B8:B13' } },
        { label: 'Orders per city, C8:C13, filled down', answers: [{ cell: 'C8', solution: '=COUNTIF(Data!$B$2:$B$2001,A8)', require: ['COUNTIF'], accept: [['COUNTIFS']] }], fill: { from: 'C8', to: 'C8:C13' } },
        { label: 'The best city (B15) and its revenue (B16), found by formula', answers: [{ cell: 'B15', solution: '=INDEX(A8:A13,MATCH(MAX(B8:B13),B8:B13,0))', require: ['MAX'], accept: [['XLOOKUP'], ['INDEX', 'MATCH'], ['VLOOKUP']] }, { cell: 'B16', solution: '=MAX(B8:B13)', require: ['MAX'] }] },
        { label: 'A chart comparing revenue by city (A7:B13)', checks: [{ type: 'chart', types: ['column', 'bar'], range: 'A7:B13', why: { pie: 'g.chartPieCompare', line: 'g.chartLineCategories' } }] },
      ],
      solve: [
        { do: 'type', cell: 'B3', text: '=SUM(Data!F2:F2001)' }, { do: 'type', cell: 'B4', text: '=COUNTA(Data!A2:A2001)' }, { do: 'type', cell: 'B5', text: '=B3/B4' },
        { do: 'type', cell: 'B8', text: '=SUMIF(Data!$B$2:$B$2001,A8,Data!$F$2:$F$2001)' }, { do: 'fill', from: 'B8', to: 'B8:B13' },
        { do: 'type', cell: 'C8', text: '=COUNTIF(Data!$B$2:$B$2001,A8)' }, { do: 'fill', from: 'C8', to: 'C8:C13' },
        { do: 'type', cell: 'B15', text: '=INDEX(A8:A13,MATCH(MAX(B8:B13),B8:B13,0))' }, { do: 'type', cell: 'B16', text: '=MAX(B8:B13)' },
        { do: 'chart', chart: 'column', range: 'A7:B13' },
      ],
      hints: [
        'Totals first, then the city table, then the best city. The chart comes last.',
        'Per city: SUMIF and COUNTIF on the Data columns, pinned with $. Or use the table columns, Sales[City] and Sales[Revenue], which never move.',
        'B8: =SUMIF(Sales[City],A8,Sales[Revenue]) · C8: =COUNTIF(Sales[City],A8) · B15: =INDEX(A8:A13,MATCH(MAX(B8:B13),B8:B13,0))',
      ],
    },
  },
};

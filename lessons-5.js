/* Level 5: Expert (lessons-5.js). Pure data, same shape as lessons-1.js.
 * Version tags, checked against Microsoft's function pages:
 *   LAMBDA, MAP, REDUCE and BYROW: Excel 2024 and Microsoft 365.
 *   GROUPBY, PIVOTBY, REGEXTEST, REGEXEXTRACT and REGEXREPLACE: Microsoft 365 only.
 *   Power Query: desktop Excel for Windows and Mac (Excel for the web has a smaller version).
 *   Power Pivot and the Data Model editor: Excel for Windows only.
 *   Office Scripts: work or school Microsoft 365 licences (web, Windows, Mac).
 * Real Excel labs: 5.3 (Power Query), 5.4 (Data Model, Windows) and 5.8 (record a macro).
 */
import { priceCost, quarterSales, twoStores, salesWide, factAndDim, modelTables, orderNotes, trustModel, dailySales, macroStock, macroReport, rawOrders } from './datasets.js';

const sheet = (name, data, extra = {}) => ({ dynamic: true, sheets: [{ name, data, ...extra }] });
const fills = (col, from, to, f) => { const out = {}; for (let r = from; r <= to; r++) out[`${col}${r}`] = f(r); return out; };
const MARGIN = '=LAMBDA(price,cost,(price-cost)/price)';
const W51 = { A: 170, B: 100, C: 100, D: 100, F: 110 };
const W53 = { B: 160, F: 160, I: 160, J: 110, M: 160, O: 110 };
const W54 = { B: 80, C: 70, D: 100, E: 110, G: 80, H: 110, J: 110, K: 110 };
const W55 = { A: 360, B: 90, C: 190, D: 300 };
const W57 = { A: 100, B: 90, C: 190, D: 200 };
const W58 = { A: 170, B: 70, C: 90, D: 110, E: 90, F: 90 };

export default {
  level: 5,
  title: 'Expert',
  tier: 'Advanced',
  blurb: 'Custom functions, GROUPBY, Power Query, the Data Model, regex, trustworthy models, speed and automation.',
  placement: [
    { q: 'A name MARGIN refers to =LAMBDA(p,c,(p-c)/p). What does =MARGIN(50,30) return?', options: ['20', '0.4', '0.6', '#NAME?'], answer: 1, why: '(50-30)/50 = 0.4.' },
    { q: 'Sales are in one table and product categories in another. In Power Query, which step adds the category to each sale?', options: ['Append', 'Merge', 'Unpivot', 'Group By'], answer: 1 },
  ],
  lessons: [
    /* ------------------------------------------------------------------ 5.1 */
    {
      id: '5.1', title: 'LAMBDA: your own functions', version: '2024', minutes: 14, star: true,
      hook: { question: 'Everyone in the team writes the margin formula a little differently. What if it were a function?', context: 'LAMBDA turns a formula into a named function the whole workbook can use. MAP, REDUCE and BYROW run a LAMBDA over every value.' },
      concept: {
        title: 'Write it once, name it, use it everywhere',
        points: [
          '**=LAMBDA(price, cost, (price-cost)/price)** describes a function. On its own in a cell it shows #CALC!; give it values to test it: **=LAMBDA(…)(B2,C2)**.',
          'Save it with a name: Formulas → **Define Name**, Name **MARGIN**, Refers to the LAMBDA. Now **=MARGIN(B2,C2)** works in every cell.',
          '**MAP(range, LAMBDA(x, …))** runs the function on each value and spills the results.',
          '**REDUCE(start, range, LAMBDA(total, x, …))** boils a range down to one value; **BYROW(range, LAMBDA(row, …))** gives one answer per row.',
        ],
        diagram: { type: 'anatomy', formula: '=LAMBDA(price,cost,(price-cost)/price)', parts: [['price,cost', 'The inputs, named'], ['(price-cost)/price', 'The calculation'], ['=LAMBDA', 'Save it as a name, MARGIN, to call it =MARGIN(B2,C2)']], result: 'a function of your own' },
      },
      watch: {
        book: sheet('Products', priceCost, { widths: W51, formats: { 'D2:D9': { type: 'percent', decimals: 1 } } }),
        tools: { names: true },
        script: [
          { do: 'type', cell: 'D2', text: '=LAMBDA(p,c,(p-c)/p)(B2,C2)' }, { do: 'say', text: 'Test the LAMBDA by giving it values in brackets right after it.' },
          { do: 'name', name: 'MARGIN', formula: MARGIN }, { do: 'say', text: 'Name button: MARGIN refers to the LAMBDA. It is now a function.' },
          { do: 'type', cell: 'D2', text: '=MARGIN(B2,C2)' }, { do: 'fill', from: 'D2', to: 'D2:D9' },
          { do: 'type', cell: 'F2', text: '=MAP(D2:D9,LAMBDA(m,IF(m>=0.6,"Premium","Standard")))' }, { do: 'say', text: 'MAP runs a small LAMBDA on each margin.' },
        ],
      },
      guided: {
        id: '5.1-g',
        prompt: 'With the **Name** button, define **MARGIN** as **=LAMBDA(price,cost,(price-cost)/price)**. Then in **D2**, use =MARGIN(…) for the first product and fill down to D9.',
        book: sheet('Products', priceCost, { widths: W51, formats: { 'D2:D9': { type: 'percent', decimals: 1 } }, answers: ['D2:D9'] }),
        tools: { names: true },
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=MARGIN(B2,C2)', useName: 'MARGIN' }],
        fill: { from: 'D2', to: 'D2:D9' },
        checks: [{ type: 'lambdaName', name: 'MARGIN' }],
        solve: [{ do: 'name', name: 'MARGIN', formula: MARGIN }, { do: 'type', cell: 'D2', text: '=MARGIN(B2,C2)' }, { do: 'fill', from: 'D2', to: 'D2:D9' }],
        hints: ['Click Name in the toolbar. Name: MARGIN. Refers to: the LAMBDA from the prompt.', 'Once the name exists, call it like any function, with the price and the cost.', 'D2: =MARGIN(B2,C2)'],
      },
      challenge: {
        id: '5.1-c',
        prompt: 'MARGIN is defined and column D uses it. In **F2**, label every product with **one MAP formula**: **Premium** when the margin is at least 60%, otherwise **Standard**.',
        book: { ...sheet('Products', priceCost, { widths: W51, formulas: fills('D', 2, 9, (r) => `=MARGIN(B${r},C${r})`), formats: { 'D2:D9': { type: 'percent', decimals: 1 } }, answers: ['F2'] }), names: { MARGIN } },
        start: 'F2',
        answers: [{ cell: 'F2', solution: '=MAP(D2:D9,LAMBDA(m,IF(m>=0.6,"Premium","Standard")))', require: ['MAP', 'LAMBDA'] }],
        hints: ['MAP takes the margins, D2:D9, and a LAMBDA with one input.', 'Inside the LAMBDA: IF(m>=0.6,"Premium","Standard").', 'F2: =MAP(D2:D9,LAMBDA(m,IF(m>=__,"Premium","Standard")))'],
      },
      quiz: [
        { q: 'What does =REDUCE(0,B2:B4,LAMBDA(total,x,total+x)) do with 5, 10 and 20?', options: ['Returns 35', 'Returns 5, 10, 20', 'Returns 0', 'Shows #CALC!'], answer: 0, why: 'It starts at 0 and adds each value in turn: a running total that ends at 35.' },
        { q: 'You want the largest value in each row of B2:D9, one answer per row. Which fits?', options: ['=MAX(B2:D9)', '=BYROW(B2:D9,LAMBDA(r,MAX(r)))', '=MAP(B2:D9,MAX)', '=REDUCE(B2:D9)'], answer: 1, why: 'BYROW hands each row to the LAMBDA and spills one result per row.' },
        { spot: true, q: 'A student types **=LAMBDA(p,c,(p-c)/p)** in D2 and gets **#CALC!**. Why?', options: ['LAMBDA is misspelled', 'A LAMBDA alone is a function, not a value: call it with values, or save it as a name', 'p and c must be cells', 'It needs a $'], answer: 1, why: 'Test it with =LAMBDA(…)(B2,C2), then save it in Define Name to reuse it.' },
      ],
      recap: {
        formula: '=MARGIN(B2,C2)', formulaNote: 'MARGIN refers to =LAMBDA(price,cost,(price-cost)/price) · each value: =MAP(range,LAMBDA(x,…))',
        shortcut: { win: 'Ctrl+F3', mac: 'Cmd+Fn+F3', what: 'Name Manager: see and edit your named functions' },
        mistake: 'Typing a bare LAMBDA into a cell, which shows #CALC!.',
      },
    },

    /* ------------------------------------------------------------------ 5.2 */
    {
      id: '5.2', title: 'GROUPBY and PIVOTBY', version: '365', minutes: 11,
      hook: { question: 'Can a summary table update itself, without a Refresh?', context: 'GROUPBY and PIVOTBY build summaries with one formula. Change the data and the summary changes with it.' },
      concept: {
        title: 'A summary table as a formula',
        points: [
          '**=GROUPBY(row_fields, values, SUM)**: one row per category, a total, sorted A to Z.',
          '**=PIVOTBY(row_fields, col_fields, values, SUM)**: categories down, quarters across, totals on both edges.',
          'The function is passed by name, without brackets: SUM, AVERAGE, COUNTA, MAX, or your own LAMBDA.',
          'Only in Microsoft 365. In Excel 2021 and 2024, build the same table with a PivotTable.',
        ],
        diagram: 'pivot',
      },
      watch: {
        book: sheet('Sales', quarterSales, { widths: { B: 110, C: 100, E: 110, F: 100, H: 110 }, formats: { 'C2:C17': 'currency', 'F2:F6': 'currency', 'I3:M7': 'currency' } }),
        script: [
          { do: 'type', cell: 'E2', text: '=GROUPBY(B2:B17,C2:C17,SUM)' }, { do: 'say', text: 'Category down, revenue summed, total at the bottom.' },
          { do: 'type', cell: 'E2', text: '=GROUPBY(B2:B17,C2:C17,AVERAGE)' }, { do: 'say', text: 'Swap SUM for AVERAGE: the function is just a name.' },
          { do: 'type', cell: 'E2', text: '' },
          { do: 'type', cell: 'H2', text: '=PIVOTBY(B2:B17,A2:A17,C2:C17,SUM)' }, { do: 'say', text: 'PIVOTBY adds a field across the top: quarters.' },
        ],
      },
      guided: {
        id: '5.2-g',
        prompt: 'In **E2**, total the revenue for each **category** with **GROUPBY**.',
        book: sheet('Sales', quarterSales, { widths: { B: 110, C: 100, E: 110, F: 100 }, formats: { 'C2:C17': 'currency', 'F2:F6': 'currency' }, answers: ['E2'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=GROUPBY(B2:B17,C2:C17,SUM)', require: ['GROUPBY'] }],
        hints: ['GROUPBY(what to group by, what to add up, how).', 'Group by the categories in B2:B17; add up revenue in C2:C17; the function is SUM.', 'E2: =GROUPBY(B2:B17,C2:C17,SUM)'],
      },
      challenge: {
        id: '5.2-c',
        prompt: 'In **E2**, build a table with **categories down** and **quarters across**, summing revenue, with one PIVOTBY formula.',
        book: sheet('Sales', quarterSales, { widths: { B: 110, C: 100, E: 110 }, formats: { 'C2:C17': 'currency', 'F3:J7': 'currency' }, answers: ['E2'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=PIVOTBY(B2:B17,A2:A17,C2:C17,SUM)', require: ['PIVOTBY'] }],
        hints: ['PIVOTBY(row fields, column fields, values, function).', 'Rows: categories (B). Columns: quarters (A). Values: revenue (C).', 'E2: =PIVOTBY(B2:B17,A2:A17,C2:C17,__)'],
      },
      quiz: [
        { q: 'What does the third argument of =GROUPBY(B2:B17,C2:C17,AVERAGE) do?', options: ['Sorts the table', 'Says how to combine each group\'s values', 'Filters the rows', 'Adds a header'], answer: 1, why: 'Any function that turns many values into one works: SUM, AVERAGE, MAX, COUNTA…' },
        { q: 'A colleague has Excel 2021. Your GROUPBY shows #NAME? for them. What should they use?', options: ['VLOOKUP', 'A PivotTable', 'FILTER', 'Nothing works'], answer: 1, why: 'GROUPBY and PIVOTBY are Microsoft 365 only; a PivotTable gives the same summary everywhere.' },
        { spot: true, q: '**=GROUPBY(B2:B17,C2:C17,SUM())** shows an error. Why?', options: ['B and C are swapped', 'Pass the function by name: SUM, not SUM()', 'GROUPBY needs headers', 'It needs a $'], answer: 1, why: 'Brackets would call SUM with nothing inside. GROUPBY wants the function itself.' },
      ],
      recap: {
        formula: '=GROUPBY(B2:B17,C2:C17,SUM)', formulaNote: 'Two directions: =PIVOTBY(rows,columns,values,SUM)',
        shortcut: { win: 'F9', mac: 'Fn+F9', what: 'Recalculate (formulas like GROUPBY never need a Refresh)' },
        mistake: 'Writing SUM() with brackets inside GROUPBY.',
      },
    },

    /* ------------------------------------------------------------------ 5.3 */
    {
      id: '5.3', title: 'Power Query: clean and combine', version: 'all', minutes: 15, star: true,
      hook: { question: 'Two stores send their sales as separate lists every month. Do you have to copy and paste them together each time?', context: 'Power Query records cleaning steps (append, merge, unpivot) once and repeats them when you click Refresh. First, the same ideas as formulas.' },
      concept: {
        title: 'Append, merge and unpivot, then Refresh',
        points: [
          '**Append** stacks tables with the same columns: like =VSTACK(North, South).',
          '**Merge** adds columns from another table by a shared key: like XLOOKUP for a whole column.',
          '**Unpivot** turns month columns into rows (Product, Month, Units), the shape PivotTables and charts like.',
          'Data → **Get Data / From Table/Range** opens the Power Query Editor. Every click becomes a step; next month, **Refresh** repeats them all.',
        ],
        diagram: { type: 'transform', rows: [['North + South lists', 'Append (=VSTACK)', 'one list'], ['Sales + Products', 'Merge on Product (=XLOOKUP)', 'Category added'], ['Product | Jan | Feb | Mar', 'Unpivot Other Columns', 'Product | Month | Units'], ['Next month', 'Refresh', 'all steps again']] },
      },
      watch: {
        book: sheet('Stores', twoStores, { widths: W53 }),
        script: [
          { do: 'type', cell: 'L2', text: '=VSTACK(A2:C5,E2:G5)' }, { do: 'say', text: 'Append: North on top, South below.' },
          { do: 'type', cell: 'O2', text: '=XLOOKUP(CHOOSECOLS(L2#,2),I2:I6,J2:J6)' }, { do: 'say', text: 'Merge: look up each product\'s category in the Products list.' },
          { do: 'say', text: 'Power Query does both with clicks and keeps the steps for next month.' },
        ],
      },
      guided: {
        id: '5.3-g',
        prompt: 'In **L2**, append the South orders (E2:G5) under the North orders (A2:C5) with one formula.',
        book: sheet('Stores', twoStores, { widths: W53, answers: ['L2'] }),
        start: 'L2',
        answers: [{ cell: 'L2', solution: '=VSTACK(A2:C5,E2:G5)', require: ['VSTACK'] }],
        hints: ['Appending is stacking one list under another.', 'VSTACK with the North range first, then South. No headers.', 'L2: =VSTACK(A2:C5,E2:G5)'],
      },
      challenge: {
        id: '5.3-c',
        prompt: 'L2 holds both stores. In **O2**, merge in each line\'s **category** from the Products list (I2:J6) with one formula that spills down.',
        book: sheet('Stores', twoStores, { widths: W53, formulas: { L2: '=VSTACK(A2:C5,E2:G5)' }, answers: ['O2'] }),
        start: 'O2',
        answers: [{ cell: 'O2', solution: '=XLOOKUP(CHOOSECOLS(L2#,2),I2:I6,J2:J6)', require: ['XLOOKUP'], accept: [['VLOOKUP'], ['INDEX', 'MATCH']] }],
        hints: ['Look up every product in the stacked list at once: its product column is column 2 of L2#.', 'XLOOKUP(the products, the Products list\'s names, its categories). M2:M9 also works.', 'O2: =XLOOKUP(CHOOSECOLS(L2#,2),I2:I6,__)'],
      },
      lab: {
        id: '5.3-lab', where: 'desktop', title: 'Unpivot and merge with Power Query',
        intro: 'Power Query is in desktop Excel for Windows and Mac; Excel for the web has a smaller version. No desktop Excel? Watch the walkthrough and answer two questions instead.',
        steps: [
          'Download the starter file and open it in desktop Excel.',
          'Click in **F1:G6**, then **Data → From Table/Range → OK**. In the editor: **Close & Load To… → Only Create Connection**. Rename the query **Products**.',
          'Click in **A1:D6**, then **Data → From Table/Range → OK**. Select the **Product** column, then **Transform → Unpivot Other Columns**.',
          'Rename **Attribute** to **Month** and **Value** to **Units** (double-click a header).',
          '**Home → Merge Queries**: pick **Products**, click **Product** in both tables, **OK**. Expand the new column and tick only **Category** (untick "Use original column name as prefix").',
          '**Close & Load**. You get a new table with 15 rows: Product, Month, Units, Category. Save and upload.',
        ],
        book: { sheets: [{ name: 'Sales', data: salesWide, widths: { A: 160, F: 160, G: 110 } }] },
        checks: [
          { type: 'query', min: 1, label: 'A Power Query query' },
          { type: 'tableShape', headers: ['Product', 'Month', 'Units', 'Category'], rows: 15, label: 'Loaded table: Product, Month, Units, Category' },
        ],
        rubric: ['Changing a number in the wide table and clicking Data → Refresh All updates the loaded table.', 'The Applied Steps list reads like a recipe you could explain.'],
        walkthrough: [
          { tab: 'Data', button: 'From Table/Range', say: 'Data → From Table/Range: Excel makes it a table and opens the Power Query Editor.' },
          { tab: 'Power Query Editor', dialog: { title: 'Sales - Power Query Editor', fields: [['Selected column', 'Product'], ['Command', 'Transform → Unpivot Other Columns']], list: ['Source', 'Changed Type', 'Unpivoted Other Columns'] }, say: 'Select Product, then Unpivot Other Columns: Jan, Feb and Mar become rows.' },
          { tab: 'Power Query Editor', dialog: { title: 'Merge', fields: [['First table', 'Sales (Product)'], ['Second table', 'Products (Product)'], ['Join kind', 'Left Outer (all from first, matching from second)']], ok: 'OK' }, say: 'Merge Queries matches on Product, like a lookup for the whole column.' },
          { tab: 'Power Query Editor', button: 'Close & Load', say: 'Close & Load writes the result to a new sheet. Next month: Data → Refresh All.' },
        ],
        check: [
          { q: 'Months are columns (Jan, Feb, Mar). Which step makes them rows?', options: ['Append', 'Unpivot Other Columns', 'Merge', 'Sort'], answer: 1 },
          { q: 'New data arrives next month. What do you do?', options: ['Repeat every step', 'Data → Refresh All', 'Delete the query', 'Copy and paste'], answer: 1 },
        ],
        docs: 'Microsoft Support: "About Power Query in Excel", "Unpivot columns (Power Query)" and "Merge queries (Power Query)".',
      },
      quiz: [
        { q: 'You receive a new file each month with the same layout. Why use Power Query?', options: ['It is faster to type', 'The cleaning steps are recorded and replay with Refresh', 'It makes charts', 'It removes formulas'], answer: 1, why: 'Build the steps once, then refresh: no repeated manual cleaning.' },
        { q: 'Which step adds a Category column from a Products table?', options: ['Append Queries', 'Merge Queries', 'Unpivot', 'Group By'], answer: 1, why: 'Merge joins two tables on a shared column. Append stacks them.' },
        { spot: true, q: 'A merge leaves **Category** empty for some rows. What is the likely cause?', options: ['Merge only works on numbers', 'The product names don\'t match exactly (spaces, spelling, case)', 'Too many rows', 'The query must be refreshed twice'], answer: 1, why: 'Merge needs exact matches. Trim and clean the key columns first.' },
      ],
      recap: {
        formula: '=VSTACK(A2:C5,E2:G5)', formulaNote: 'Append = VSTACK · Merge = XLOOKUP · Power Query: Data → From Table/Range → Close & Load → Refresh',
        shortcut: { win: 'Ctrl+Alt+F5', mac: 'Data → Refresh All', what: 'Refresh All queries' },
        mistake: 'Merging on keys with extra spaces, so some rows find no match.',
      },
    },

    /* ------------------------------------------------------------------ 5.4 */
    {
      id: '5.4', title: 'The Data Model and a first DAX measure', version: 'all', minutes: 14,
      hook: { question: 'Why copy the category into every sale when a relationship can find it?', context: 'The Data Model links tables like a database. One measure then works across every table, with no helper columns, even on millions of rows.' },
      concept: {
        title: 'Relationships instead of lookup columns',
        points: [
          'A **star schema**: one fact table (Sales) in the middle, lookup tables around it (Products, Stores, Calendar). Each lookup row describes one thing once.',
          'A **relationship** links Sales[SKU] to Products[SKU]: one product, many sales. No XLOOKUP column needed.',
          'A **measure** is a named calculation in DAX: **Total Revenue := SUM(Sales[Revenue])**. **CALCULATE** changes what it looks at: =CALCULATE([Total Revenue], Products[Category]="Cookware").',
          'Power Pivot (Data → Manage Data Model) is desktop Excel for **Windows**. First, the helper-column way you already know.',
        ],
        diagram: 'star',
      },
      watch: {
        book: sheet('Sales', factAndDim, { widths: W54, formats: { 'D2:D13': 'currency', 'K2:K5': 'currency' } }),
        script: [
          { do: 'type', cell: 'E2', text: '=XLOOKUP(B2,$G$2:$G$6,$H$2:$H$6)' }, { do: 'fill', from: 'E2', to: 'E2:E13' },
          { do: 'say', text: 'The old way: copy the category into every sale with a lookup.' },
          { do: 'type', cell: 'K2', text: '=SUMIFS($D$2:$D$13,$E$2:$E$13,J2)' }, { do: 'fill', from: 'K2', to: 'K2:K5' },
          { do: 'say', text: 'In the Data Model a relationship replaces column E, and a measure replaces column K.' },
        ],
      },
      guided: {
        id: '5.4-g',
        prompt: 'In **E2**, look up the sale\'s **category** from the SKU list (G2:H6). Fill down to E13.',
        book: sheet('Sales', factAndDim, { widths: W54, formats: { 'D2:D13': 'currency', 'K2:K5': 'currency' }, answers: ['E2:E13'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=XLOOKUP(B2,$G$2:$G$6,$H$2:$H$6)', require: ['XLOOKUP'], accept: [['VLOOKUP'], ['INDEX', 'MATCH']] }],
        fill: { from: 'E2', to: 'E2:E13' },
        hints: ['Look up the SKU in B2 in the SKU column G, and return the category from H.', 'Pin the lookup ranges with $ so they stay put when filled.', 'E2: =XLOOKUP(B2,$G$2:$G$6,$H$2:$H$__)'],
      },
      challenge: {
        id: '5.4-c',
        prompt: 'Column E holds each sale\'s category. In **K2**, total the revenue for the category in J2. This is what a measure would show in a PivotTable. Fill down to K5.',
        book: sheet('Sales', factAndDim, { widths: W54, formulas: fills('E', 2, 13, (r) => `=XLOOKUP(B${r},$G$2:$G$6,$H$2:$H$6)`), formats: { 'D2:D13': 'currency', 'K2:K5': 'currency' }, answers: ['K2:K5'] }),
        start: 'K2',
        answers: [{ cell: 'K2', solution: '=SUMIFS($D$2:$D$13,$E$2:$E$13,J2)', require: ['SUMIFS'], accept: [['SUMIF']] }],
        fill: { from: 'K2', to: 'K2:K5' },
        hints: ['Sum the revenue where the category matches J2.', 'SUMIFS(revenue, categories, J2), with the two ranges pinned.', 'K2: =SUMIFS($D$2:$D$13,$E$2:$E$13,__)'],
      },
      lab: {
        id: '5.4-lab', where: 'desktop', title: 'Relationships and a measure in the Data Model',
        intro: 'Power Pivot is in desktop Excel for Windows. On a Mac or the web? Watch the walkthrough and answer two questions instead.',
        steps: [
          'Download the starter file and open it in Excel for Windows. Click in each block and press **Ctrl+T** to make it a table; name them **Sales**, **Products** and **Stores** (Table Design → Table Name).',
          'For each table: **Power Pivot → Add to Data Model** (turn on Power Pivot first if needed: File → Options → Add-ins → COM Add-ins).',
          'In the Power Pivot window: **Diagram View**. Drag **Sales[SKU]** onto **Products[SKU]**, and **Sales[Store]** onto **Stores[Store]**.',
          'Back in Excel: **Power Pivot → Measures → New Measure**. Table **Sales**, name **Total Revenue**, formula **=SUM(Sales[Revenue])**.',
          'Insert a PivotTable from the Data Model: Products[Category] in Rows, Total Revenue in Values. Save and upload.',
        ],
        book: { sheets: [
          { name: 'Sales', data: (R) => modelTables(R).sales, widths: { A: 90, B: 80, C: 70, D: 100 } },
          { name: 'Products', data: (R) => modelTables(R).products, widths: { A: 80, B: 160, C: 110 } },
          { name: 'Stores', data: (R) => modelTables(R).stores, widths: { A: 70, B: 120, C: 90 } },
        ] },
        checks: [
          { type: 'relationships', min: 2, label: 'Two relationships' },
          { type: 'measure', label: 'A measure' },
        ],
        rubric: ['The PivotTable shows revenue by category with no lookup column in Sales.', 'Your measure name says what it is, such as Total Revenue.'],
        walkthrough: [
          { tab: 'Power Pivot', button: 'Add to Data Model', say: 'Each table goes into the Data Model, Excel\'s built-in database.' },
          { tab: 'Power Pivot', dialog: { title: 'Power Pivot for Excel - Diagram View', fields: [['Sales[SKU]', '→ Products[SKU] (many to one)'], ['Sales[Store]', '→ Stores[Store] (many to one)']] }, say: 'Drag the key from Sales onto its lookup table. That is a relationship.' },
          { tab: 'Power Pivot', button: 'Measures', dialog: { title: 'Measure', fields: [['Table name', 'Sales'], ['Measure name', 'Total Revenue'], ['Formula', '=SUM(Sales[Revenue])']] }, say: 'A measure: named, reusable, and it follows any filter the PivotTable applies.' },
          { tab: 'Insert', button: 'PivotTable', pane: ['Category', 'Rows'], say: 'From the Data Model: Category from Products, Total Revenue from Sales, linked by the relationship.' },
        ],
        check: [
          { q: 'What does a relationship between Sales[SKU] and Products[SKU] replace?', options: ['The PivotTable', 'A lookup column copied into Sales', 'The Revenue column', 'Nothing'], answer: 1 },
          { q: 'Which DAX function changes the filter a measure works under?', options: ['SUM', 'CALCULATE', 'VLOOKUP', 'FILTERXML'], answer: 1 },
        ],
        docs: 'Microsoft Support: "Start the Power Pivot add-in for Excel", "Create a Data Model in Excel" and "Measures in Power Pivot". Power Pivot is not available in Excel for Mac or Excel for the web.',
      },
      quiz: [
        { q: 'In a star schema, which table holds one row per sale?', options: ['Products', 'The fact table, Sales', 'Calendar', 'Stores'], answer: 1, why: 'Facts record what happened; lookup (dimension) tables describe things once.' },
        { q: 'What does =CALCULATE([Total Revenue], Products[Category]="Cookware") return?', options: ['All revenue', 'Revenue for Cookware only', 'The number of products', 'An error'], answer: 1, why: 'CALCULATE evaluates the measure under the filter you give it.' },
        { spot: true, q: 'A Data Model PivotTable shows the **same revenue for every category**. What is missing?', options: ['A measure', 'The relationship between Sales and Products', 'A slicer', 'Sorting'], answer: 1, why: 'Without the relationship, a category filter can\'t reach the Sales table, so every row shows the grand total.' },
      ],
      recap: {
        formula: '=SUMIFS($D$2:$D$13,$E$2:$E$13,J2)', formulaNote: 'In the Data Model: a relationship + Total Revenue := SUM(Sales[Revenue])',
        shortcut: { win: 'Alt, B, M', mac: 'Windows only', what: 'Open the Power Pivot window (Manage Data Model)' },
        mistake: 'Forgetting a relationship, so every category shows the same total.',
      },
    },

    /* ------------------------------------------------------------------ 5.5 */
    {
      id: '5.5', title: 'Regular expressions', version: '365', minutes: 12,
      hook: { question: 'Order numbers and emails are buried in free-text notes. Can a formula pull them out?', context: 'A regular expression describes a pattern of text. Excel\'s REGEX functions test for it, pull it out or replace it.' },
      concept: {
        title: 'Describe the pattern, not the position',
        points: [
          '**\\d** is any digit, **+** means "one or more", **[\\w.]** is a letter, digit, _ or dot. So **SO-\\d+** finds SO-5501.',
          '**REGEXTEST(text, pattern)** answers TRUE or FALSE. **REGEXEXTRACT(text, pattern)** returns the first match.',
          '**REGEXREPLACE(text, pattern, replacement)** replaces every match. You can use it to hide emails before sharing a file.',
          'Patterns are case-sensitive unless you ask otherwise. These functions are in Microsoft 365 only; in older versions, Flash Fill or MID with SEARCH handle the simple cases.',
        ],
        diagram: { type: 'transform', rows: [['Order SO-5501: 4 kettles…', '=REGEXEXTRACT(A2,"SO-\\d+")', 'SO-5501'], ['…contact maria.s@example.com', '=REGEXEXTRACT(A3,"[\\w.]+@[\\w.]+")', 'maria.s@example.com'], ['…for jordan@example.com', '=REGEXREPLACE(A2,"[\\w.]+@[\\w.]+","[email]")', '…for [email]'], ['SO-5505 (gift)…', '=REGEXTEST(A6,"gift")', 'TRUE']] },
      },
      watch: {
        book: sheet('Notes', orderNotes, { widths: W55 }),
        script: [
          { do: 'type', cell: 'B2', text: '=REGEXEXTRACT(A2,"SO-\\d+")' }, { do: 'say', text: 'SO-, then one or more digits.' },
          { do: 'fill', from: 'B2', to: 'B2:B9' }, { do: 'say', text: 'Wherever the number sits in the note, the pattern finds it.' },
          { do: 'type', cell: 'C2', text: '=REGEXEXTRACT(A2,"[\\w.]+@[\\w.]+")' }, { do: 'fill', from: 'C2', to: 'C2:C9' },
          { do: 'type', cell: 'D2', text: '=REGEXREPLACE(A2,"[\\w.]+@[\\w.]+","[email]")' }, { do: 'say', text: 'Replace each email with [email] so the note is safe to share.' },
        ],
      },
      guided: {
        id: '5.5-g',
        prompt: 'In **B2**, pull the order number (SO- followed by digits) out of the note with **REGEXEXTRACT**. Fill down to B9.',
        book: sheet('Notes', orderNotes, { widths: W55, answers: ['B2:B9'] }),
        start: 'B2',
        answers: [{ cell: 'B2', solution: '=REGEXEXTRACT(A2,"SO-\\d+")', require: ['REGEXEXTRACT'] }],
        fill: { from: 'B2', to: 'B2:B9' },
        hints: ['The pattern is the letters SO-, then digits. \\d means a digit and + means one or more.', 'REGEXEXTRACT(A2, "SO-\\d+")', 'B2: =REGEXEXTRACT(A2,"SO-\\d+")'],
      },
      challenge: {
        id: '5.5-c',
        prompt: 'In **C2**, extract the email address. In **D2**, make a shareable note: the same text with every email replaced by **[email]**. Fill both down to row 9.',
        book: sheet('Notes', orderNotes, { widths: W55, formulas: fills('B', 2, 9, (r) => `=REGEXEXTRACT(A${r},"SO-\\d+")`), answers: ['C2:D9'] }),
        start: 'C2',
        answers: [{ cell: 'C2', solution: '=REGEXEXTRACT(A2,"[\\w.]+@[\\w.]+")', require: ['REGEXEXTRACT'] }, { cell: 'D2', solution: '=REGEXREPLACE(A2,"[\\w.]+@[\\w.]+","[email]")', require: ['REGEXREPLACE'] }],
        fill: [{ from: 'C2', to: 'C2:C9' }, { from: 'D2', to: 'D2:D9' }],
        hints: [
          'An email is some letters, digits or dots, then @, then more letters and dots. [\\w.]+ covers each side.',
          'Pattern: "[\\w.]+@[\\w.]+". C2 extracts it; D2 replaces it with "[email]".',
          'C2: =REGEXEXTRACT(A2,"[\\w.]+@[\\w.]+")   D2: =REGEXREPLACE(A2,"[\\w.]+@[\\w.]+","__")',
        ],
      },
      quiz: [
        { q: 'Which text does the pattern "\\d{3}" match?', options: ['abc', 'Any three digits in a row, such as 550', 'Exactly the text \\d{3}', 'Three spaces'], answer: 1, why: '{3} repeats the digit class exactly three times.' },
        { q: 'You need TRUE when a note mentions a refund. Which function?', options: ['REGEXEXTRACT', 'REGEXTEST', 'REGEXREPLACE', 'TEXTSPLIT'], answer: 1, why: 'REGEXTEST answers yes or no.' },
        { spot: true, q: '**=REGEXEXTRACT(A2,"so-\\d+")** returns #N/A for "Order SO-5501". Why?', options: ['\\d is wrong', 'Patterns are case-sensitive by default: so- does not match SO-', 'REGEXEXTRACT needs a third argument', 'The note is too long'], answer: 1, why: 'Match the case, or set case_sensitivity to 1 (the fourth argument) to ignore it.' },
      ],
      recap: {
        formula: '=REGEXEXTRACT(A2,"SO-\\d+")', formulaNote: 'Yes/no: =REGEXTEST(A2,"refund") · hide: =REGEXREPLACE(A2,"[\\w.]+@[\\w.]+","[email]")',
        shortcut: { win: 'Ctrl+E', mac: 'Cmd+E', what: 'Flash Fill: the no-formula way for simple patterns' },
        mistake: 'Forgetting that patterns are case-sensitive.',
      },
    },

    /* ------------------------------------------------------------------ 5.6 */
    {
      id: '5.6', title: 'Models others can trust', version: 'all', minutes: 12,
      hook: { question: 'The six-month profit looks fine. Is it?', context: 'Someone typed over one formula with a number. It looks right today and will be wrong next month. Good models make that kind of error easy to spot.' },
      concept: {
        title: 'Layout, colour, checks and tracing',
        points: [
          'Keep **inputs**, **calculations** and **outputs** apart, in separate blocks or sheets, so readers know where to type.',
          'A common colour code: **blue** text for typed inputs, **black** for formulas, **green** for links to other sheets.',
          'A **check cell** compares two routes to the same number and shows OK or Check!. **=ISFORMULA(cell)** finds typed-over formulas.',
          'Formulas → **Trace Precedents** draws arrows to a formula\'s inputs; **Evaluate Formula** steps through it. (The Trace and Steps buttons here do the same.)',
        ],
        diagram: { type: 'transform', rows: [['Inputs (blue)', 'price, units, rates', 'one place to change'], ['Calculations (black)', '=B2-B3', 'never typed over'], ['Check cell', '=IF(ABS(H4-(H2-H3))<0.01,"OK","Check!")', 'OK'], ['Typed-over cell?', '=ISFORMULA(E4)', 'FALSE: found it']] },
      },
      watch: {
        book: sheet('Model', trustModel, { widths: { A: 100, H: 110 }, formats: { 'B4:H4': 'currency' } }),
        script: [
          { do: 'type', cell: 'B5', text: '=ISFORMULA(B4)' }, { do: 'fill', from: 'B5', to: 'B5:G5' },
          { do: 'say', text: 'E5 says FALSE: April\'s profit is a typed number, not a formula.' },
          { do: 'evaluate', cell: 'H4' },
          { do: 'type', cell: 'E4', text: '=E2-E3' }, { do: 'say', text: 'Put the formula back. The six-month profit changes.' },
        ],
      },
      guided: {
        id: '5.6-g',
        prompt: 'In **B5**, test whether B4 holds a formula with **ISFORMULA**. Fill right to G5 and find the typed-over month.',
        book: sheet('Model', trustModel, { widths: { A: 100, H: 110 }, formats: { 'B4:H4': 'currency' }, answers: ['B5:G5'] }),
        start: 'B5',
        answers: [{ cell: 'B5', solution: '=ISFORMULA(B4)', require: ['ISFORMULA'] }],
        fill: { from: 'B5', to: 'B5:G5' },
        hints: ['ISFORMULA takes one cell and answers TRUE or FALSE.', 'Point it at the profit cell above, B4, then fill right.', 'B5: =ISFORMULA(B4)'],
      },
      challenge: {
        id: '5.6-c',
        prompt: 'April\'s profit (**E4**) was typed over. Put the right formula back. Then in **B7**, add a check cell: **OK** when the total profit H4 equals total revenue minus total costs (within 0.01), otherwise **Check!**.',
        book: sheet('Model', trustModel, { widths: { A: 100, H: 110 }, formulas: Object.fromEntries([...'BCDEFG'].map((c) => [`${c}5`, `=ISFORMULA(${c}4)`])), formats: { 'B4:H4': 'currency' }, answers: ['E4', 'B7'] }),
        start: 'E4',
        answers: [{ cell: 'E4', solution: '=E2-E3' }, { cell: 'B7', solution: '=IF(ABS(H4-(H2-H3))<0.01,"OK","Check!")', require: ['IF'] }],
        hints: [
          'E4 needs the same formula as its neighbours. The check compares two ways of getting total profit.',
          'Check: IF(ABS(H4-(H2-H3))<0.01,"OK","Check!"). ABS ignores the sign of the difference.',
          'E4: =E2-E3   B7: =IF(ABS(H4-(H2-H3))<__,"OK","Check!")',
        ],
      },
      quiz: [
        { q: 'Why compare with ABS(…)<0.01 instead of H4=H2-H3?', options: ['It is shorter', 'Tiny rounding differences in decimals can make an exact = fail', 'ABS is faster', 'It ignores text'], answer: 1, why: 'Computers store some decimals with tiny errors; a small tolerance avoids false alarms.' },
        { q: 'Which tool draws arrows from a formula to the cells it uses?', options: ['Evaluate Formula', 'Trace Precedents', 'Flash Fill', 'Goal Seek'], answer: 1, why: 'Trace Precedents shows inputs; Trace Dependents shows what uses a cell.' },
        { spot: true, q: 'A model has the tax rate **typed inside 40 formulas** (=B2*0.18). What is the risk?', options: ['None', 'When the rate changes, someone must find and edit every formula, and will probably miss some', 'Formulas get slower', 'It breaks charts'], answer: 1, why: 'Put the rate in one input cell and point every formula at it.' },
      ],
      recap: {
        formula: '=IF(ABS(H4-(H2-H3))<0.01,"OK","Check!")', formulaNote: 'Typed-over formulas: =ISFORMULA(B4) · blue inputs, black formulas',
        shortcut: { win: 'Ctrl+`', mac: 'Ctrl+`', what: 'Show formulas instead of results, to spot typed numbers' },
        mistake: 'Typing a number over a formula to "fix" a total.',
      },
    },

    /* ------------------------------------------------------------------ 5.7 */
    {
      id: '5.7', title: 'Fast workbooks', version: 'all', minutes: 10,
      hook: { question: 'Why does the big workbook pause every time you type?', context: 'Some formulas recalculate after every single change, whether their inputs changed or not. A few habits keep large files quick.' },
      concept: {
        title: 'Avoid volatile functions and oversized ranges',
        points: [
          '**Volatile** functions recalculate on every change anywhere: **OFFSET**, **INDIRECT**, **TODAY**, **NOW**, **RAND**. Thousands of them slow everything down.',
          'A rolling 7-day total with OFFSET can usually be a plain **=SUM(B2:B8)** filled down. It gives the same answer and isn\'t volatile.',
          'Whole-column references like **A:A** look at about a million rows. Use the real range, or a Table column.',
          'Put **TODAY()** in one cell and point at it, rather than calling it in every row.',
        ],
        diagram: { type: 'transform', rows: [['Rolling 7 days', '=SUM(OFFSET(B8,-6,0,7,1))', 'volatile'], ['Same result', '=SUM(B2:B8), filled down', 'calculates only when needed'], ['=SUMIF(A:A,…)', '=SUMIF(Sales[City],…)', 'only real rows'], ['=TODAY() in 5,000 rows', 'one cell named Today', 'one call']] },
      },
      watch: {
        book: sheet('Daily', dailySales, { widths: W57, formats: { 'C2:D31': 'currency' } }),
        script: [
          { do: 'type', cell: 'C8', text: '=SUM(OFFSET(B8,-6,0,7,1))' }, { do: 'say', text: 'OFFSET: from B8, go up 6 rows and take 7 rows. It works, but it is volatile.' },
          { do: 'evaluate', cell: 'C8' },
          { do: 'type', cell: 'D8', text: '=SUM(B2:B8)' }, { do: 'fill', from: 'D8', to: 'D8:D31' }, { do: 'say', text: 'A plain SUM that slides down gives the same totals.' },
        ],
      },
      guided: {
        id: '5.7-g',
        prompt: 'In **C8**, work out the rolling 7-day total with **OFFSET**: start at B8, go up 6 rows, take 7 rows, 1 column. Fill down to C31.',
        book: sheet('Daily', dailySales, { widths: W57, formats: { 'C2:D31': 'currency' }, answers: ['C8:C31'] }),
        start: 'C8',
        answers: [{ cell: 'C8', solution: '=SUM(OFFSET(B8,-6,0,7,1))', require: ['OFFSET'] }],
        fill: { from: 'C8', to: 'C8:C31' },
        hints: ['OFFSET(start, rows to move, columns to move, height, width) returns a range. SUM it.', 'Start B8; move -6 rows and 0 columns; height 7, width 1.', 'C8: =SUM(OFFSET(B8,-6,0,7,1))'],
      },
      challenge: {
        id: '5.7-c',
        prompt: 'Now get the same rolling 7-day totals **without volatile functions**: in **D8**, a plain formula, filled down to D31.',
        book: sheet('Daily', dailySales, { widths: W57, formulas: fills('C', 8, 31, (r) => `=SUM(OFFSET(B${r},-6,0,7,1))`), formats: { 'C2:D31': 'currency' }, answers: ['D8:D31'] }),
        start: 'D8',
        answers: [{ cell: 'D8', solution: '=SUM(B2:B8)', require: ['SUM'], forbid: ['OFFSET', 'INDIRECT'] }],
        fill: { from: 'D8', to: 'D8:D31' },
        hints: ['Seven days ending today: this row and the six above.', 'A relative range of 7 cells slides down by itself when filled.', 'D8: =SUM(B2:B__)'],
      },
      quiz: [
        { q: 'Which of these is volatile?', options: ['SUM', 'INDIRECT', 'XLOOKUP', 'ROUND'], answer: 1, why: 'INDIRECT (like OFFSET, TODAY, NOW and RAND) recalculates on every change.' },
        { q: 'Why is =SUMIF(A:A,"x",B:B) slower than =SUMIF(A2:A500,"x",B2:B500)?', options: ['It isn\'t', 'Whole columns cover about a million rows to check', 'SUMIF can\'t use columns', 'It is volatile'], answer: 1, why: 'Modern Excel trims empty space well, but huge ranges still slow down big models. Use real ranges or Tables.' },
        { spot: true, q: '5,000 rows each contain **=TODAY()-B2** to show days open. How do you speed it up?', options: ['Use NOW() instead', 'Put =TODAY() in one cell (say H1) and use =$H$1-B2', 'Delete the column', 'Sort the rows'], answer: 1, why: 'One volatile call instead of 5,000.' },
      ],
      recap: {
        formula: '=SUM(B2:B8)', formulaNote: 'Filled down = rolling 7 days, no OFFSET · volatile: OFFSET, INDIRECT, TODAY, NOW, RAND',
        shortcut: { win: 'Ctrl+Alt+F9', mac: 'Cmd+Option+F9', what: 'Recalculate everything (for timing a slow workbook)' },
        mistake: 'Using OFFSET or INDIRECT in thousands of rows when a plain range does the job.',
      },
    },

    /* ------------------------------------------------------------------ 5.8 */
    {
      id: '5.8', title: 'Automation: macros and VBA', version: 'all', minutes: 14,
      hook: { question: 'Every Monday you bold the headers, format the money and sort the report. Could Excel do it for you?', context: 'The macro recorder turns your clicks into VBA code. If you can read that code (loops, ranges, message boxes), you can fix and reuse it.' },
      concept: {
        title: 'Record, read, then reuse',
        points: [
          '**View → Macros → Record Macro**, do the steps, then **Stop Recording**. Save as **.xlsm** (macro-enabled) or the code is lost.',
          'Developer → **Visual Basic** shows the code. **Range("D2:D9")** is a range; **Cells(r, 4)** is row r, column 4.',
          '**For r = 2 To 9 … Next r** repeats for each row. **If … Then … Else … End If** decides. **MsgBox "Done"** shows a message.',
          '**Office Scripts** (the Automate tab) do the same job in TypeScript, with a work or school Microsoft 365 licence, on the web, Windows and Mac. They can\'t touch the rest of your computer.',
        ],
        diagram: { type: 'anatomy', formula: 'For r = 2 To 9: Cells(r, 4).Value = Cells(r, 2).Value * Cells(r, 3).Value: Next r', parts: [['For r = 2 To 9', 'Repeat for rows 2 to 9'], ['Cells(r, 4).Value', 'Column D on row r gets…'], ['Cells(r, 2).Value * Cells(r, 3).Value', '…column B times column C'], ['Next r', 'Go to the next row']], result: 'the same as =B2*C2 filled down' },
      },
      watch: {
        book: sheet('Stock', macroStock, { widths: W58, formats: { 'D2:D9': 'currency' } }),
        script: [
          { do: 'say', text: 'This macro loops over rows 2 to 9: Cells(r, 4) = Cells(r, 2) * Cells(r, 3).' },
          { do: 'type', cell: 'D2', text: '=B2*C2' }, { do: 'fill', from: 'D2', to: 'D2:D9' }, { do: 'say', text: 'As a formula: column B times column C, row by row.' },
          { do: 'say', text: 'If Cells(r, 2) < Cells(r, 6) Then "Reorder" Else "OK": an IF in VBA.' },
          { do: 'type', cell: 'E2', text: '=IF(B2<F2,"Reorder","OK")' }, { do: 'fill', from: 'E2', to: 'E2:E9' },
        ],
      },
      guided: {
        id: '5.8-g',
        prompt: 'A macro runs **Cells(r, 4).Value = Cells(r, 2).Value * Cells(r, 3).Value** for r = 2 To 9. Write the formula that does the same in **D2** and fill down to D9.',
        book: sheet('Stock', macroStock, { widths: W58, formats: { 'D2:D9': 'currency' }, answers: ['D2:D9'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=B2*C2' }],
        fill: { from: 'D2', to: 'D2:D9' },
        hints: ['Cells(r, 2) is column B on row r; Cells(r, 3) is column C.', 'On row 2: B2 times C2.', 'D2: =B2*C2'],
      },
      challenge: {
        id: '5.8-c',
        prompt: 'The macro goes on: **If Cells(r, 2).Value < Cells(r, 6).Value Then Cells(r, 5).Value = "Reorder" Else Cells(r, 5).Value = "OK"**. Write the same as a formula in **E2** and fill down to E9.',
        book: sheet('Stock', macroStock, { widths: W58, formulas: fills('D', 2, 9, (r) => `=B${r}*C${r}`), formats: { 'D2:D9': 'currency' }, answers: ['E2:E9'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=IF(B2<F2,"Reorder","OK")', require: ['IF'] }],
        fill: { from: 'E2', to: 'E2:E9' },
        hints: ['Column 2 is B, column 5 is E, column 6 is F.', 'If units (B2) are below the reorder level (F2), "Reorder", otherwise "OK".', 'E2: =IF(B2<F2,"Reorder","__")'],
      },
      lab: {
        id: '5.8-lab', where: 'desktop', title: 'Record a report macro',
        intro: 'Recording macros needs desktop Excel. No desktop Excel? Watch the walkthrough and answer two questions instead.',
        steps: [
          'Download the starter file and open it in desktop Excel.',
          '**View → Macros → Record Macro**. Name **FormatReport**, store in **This Workbook**, **OK**.',
          'Make row 1 bold. Format **D2:D9** as Currency. Select **A1:D9**, then **Data → Sort** by **Revenue**, **Largest to Smallest**.',
          '**View → Macros → Stop Recording**. Optional: Developer → Visual Basic to read the code it wrote.',
          '**File → Save As → Excel Macro-Enabled Workbook (.xlsm)** and upload that file here.',
        ],
        book: { sheets: [{ name: 'Report', data: macroReport, widths: { A: 120, B: 140, C: 80, D: 110 } }] },
        checks: [
          { type: 'vba', label: 'A recorded macro' },
          { type: 'sortedCol', range: 'A2:D9', col: 'D', colName: 'Revenue', order: 'desc', label: 'Sorted by revenue, largest first' },
        ],
        rubric: ['Running the macro on an unsorted copy gives the same result.', 'You can point to the line in the code that sorts.'],
        walkthrough: [
          { tab: 'View', button: 'Macros', dialog: { title: 'Record Macro', fields: [['Macro name', 'FormatReport'], ['Store macro in', 'This Workbook']] }, say: 'Record Macro: from now on, Excel writes down your clicks.' },
          { tab: 'Home', button: 'Bold', say: 'Bold the header row and format Revenue as currency. Every click is recorded.' },
          { tab: 'Data', button: 'Sort', dialog: { title: 'Sort', fields: [['Sort by', 'Revenue'], ['Order', 'Largest to Smallest']] }, say: 'Sort by Revenue, largest first, then View → Macros → Stop Recording.' },
          { tab: 'Developer', button: 'Visual Basic', code: { title: 'Module1 (Code)', lines: ['Sub FormatReport()', '    Rows("1:1").Font.Bold = True', '    Range("D2:D9").NumberFormat = "$#,##0.00"', '    Range("A1:D9").Sort Key1:=Range("D1"), _', '        Order1:=xlDescending, Header:=xlYes', '    MsgBox "Report formatted"', 'End Sub'] }, say: 'The recorder wrote VBA. Range picks cells; Sort sorts; MsgBox shows a message.' },
        ],
        check: [
          { q: 'You save the macro workbook as .xlsx. What happens?', options: ['Nothing', 'The macro is removed. Save as .xlsm', 'It runs faster', 'It turns into an Office Script'], answer: 1 },
          { q: 'In VBA, what does Cells(3, 2) refer to?', options: ['C2', 'B3', 'Row 2, column C', 'A whole column'], answer: 1 },
        ],
        docs: 'Microsoft Support: "Automate tasks with the Macro Recorder" and "Introduction to Office Scripts in Excel". Office Scripts need a work or school Microsoft 365 licence.',
      },
      quiz: [
        { q: 'What does For r = 2 To 9 … Next r do?', options: ['Runs once', 'Repeats the lines inside for r = 2, 3, … 9', 'Sorts rows 2 to 9', 'Deletes rows'], answer: 1, why: 'A loop: the code between For and Next runs once for each value of r.' },
        { q: 'A colleague on Excel for the web, with a work account, wants to automate a report. What fits?', options: ['VBA macros', 'Office Scripts', 'Goal Seek', 'A PivotTable'], answer: 1, why: 'VBA macros don\'t run in Excel for the web; Office Scripts do.' },
        { spot: true, q: 'A recorded macro always formats **D2:D9**, but this month the report has 40 rows. What is wrong?', options: ['Macros can\'t format', 'The recorder stored fixed addresses; edit the code (or use a Table) so it covers every row', 'It needs .xlsx', 'MsgBox is missing'], answer: 1, why: 'Recorded macros replay exactly what you clicked. Reading the code lets you fix that.' },
      ],
      recap: {
        formula: 'For r = 2 To 9 … Next r', formulaNote: 'Cells(row, column) · Range("D2:D9") · If … Then … Else … End If · MsgBox "Done" · save as .xlsm',
        shortcut: { win: 'Alt+F11', mac: 'Option+F11', what: 'Open the Visual Basic editor' },
        mistake: 'Saving a macro workbook as .xlsx, which removes the code.',
      },
    },
  ],

  /* ------------------------------------------------------------------ Capstone */
  capstone: {
    id: '5.cap', title: 'Capstone: the 60-minute case interview', minutes: 60, version: '365', timer: 60,
    intro: 'Interview-style case. Raw order notes from three months, typed by hand, with messy names and product codes inside free text. The data is a Table called Raw. Turn it into a monthly report with a check cell. You have 60 minutes; the clock is only a guide.',
    task: {
      id: '5.cap-t',
      prompt: 'Clean the data in **E:G**, then build the report from **I2**, then the check in **J8**.',
      book: { dynamic: true, sheets: [{ name: 'Raw', data: rawOrders, widths: { A: 100, B: 140, C: 180, D: 90, E: 140, F: 80, G: 90, I: 100, J: 110 }, formats: { 'J2:J5': 'currency' }, tables: [{ range: 'A1:G17', name: 'Raw' }], answers: ['E2:G17', 'I2', 'J8'] }] },
      start: 'E2',
      parts: [
        { label: 'Customer names, E2:E17: no extra spaces, Proper Case', answers: [{ cell: 'E2', solution: '=PROPER(TRIM(B2))', require: ['TRIM'] }], fill: { from: 'E2', to: 'E2:E17' } },
        { label: 'Product code, F2:F17: the TB-number from the note, in capitals', answers: [{ cell: 'F2', solution: '=REGEXEXTRACT(UPPER(C2),"TB-\\d+")', require: ['REGEXEXTRACT'], accept: [['MID', 'SEARCH'], ['MID', 'FIND']] }], fill: { from: 'F2', to: 'F2:F17' } },
        { label: 'Month, G2:G17, as text like 2026-01', answers: [{ cell: 'G2', solution: '=TEXT(A2,"yyyy-mm")', require: ['TEXT'] }], fill: { from: 'G2', to: 'G2:G17' } },
        { label: 'Report in I2: revenue by month with a total, one formula', answers: [{ cell: 'I2', solution: '=GROUPBY(G2:G17,D2:D17,SUM)', require: ['GROUPBY'], accept: [['PIVOTBY']] }] },
        { label: 'Check in J8: "OK" when the report\'s total equals the sum of Amount, else "Check!"', answers: [{ cell: 'J8', solution: '=IF(ABS(J5-SUM(D2:D17))<0.01,"OK","Check!")', require: ['IF'] }] },
      ],
      solve: [
        { do: 'type', cell: 'E2', text: '=PROPER(TRIM(B2))' }, { do: 'fill', from: 'E2', to: 'E2:E17' },
        { do: 'type', cell: 'F2', text: '=REGEXEXTRACT(UPPER(C2),"TB-\\d+")' }, { do: 'fill', from: 'F2', to: 'F2:F17' },
        { do: 'type', cell: 'G2', text: '=TEXT(A2,"yyyy-mm")' }, { do: 'fill', from: 'G2', to: 'G2:G17' },
        { do: 'type', cell: 'I2', text: '=GROUPBY(G2:G17,D2:D17,SUM)' },
        { do: 'type', cell: 'J8', text: '=IF(ABS(J5-SUM(D2:D17))<0.01,"OK","Check!")' },
      ],
      hints: [
        'Clean first, report second, check last. Each cleaning column is one formula, filled down.',
        'Names: PROPER(TRIM(…)). Codes: REGEXEXTRACT on UPPER(C2) so tb-205 matches. Month: TEXT(date,"yyyy-mm"). Report: GROUPBY by month.',
        'F2: =REGEXEXTRACT(UPPER(C2),"TB-\\d+") · I2: =GROUPBY(G2:G17,D2:D17,SUM) · J8: =IF(ABS(J5-SUM(D2:D17))<0.01,"OK","Check!")',
      ],
    },
  },
};

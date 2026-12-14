/* Story chapter 5: The Board Meeting (story-5.js). Pure data, same shape as story-1.js.
 * December. Level 5 skills: cleaning with REGEX, combining lists (the Power Query idea, as formulas),
 * a reusable LAMBDA, a self-updating report and a check cell, then the board presentation.
 * Ferncastle Kitchen Co. and everyone in it are fictional.
 */
import { ch5Orders, ch5Catalog, ch5Sales } from './datasets.js';

const MARGIN = '=LAMBDA(price,cost,(price-cost)/price)';
const ORD_W = { A: 90, B: 80, C: 100, E: 80, F: 190, G: 90, H: 80, J: 90, K: 80, L: 100 };
const ORD_F = { 'C2:C7': 'currency', 'G2:G7': 'currency', 'L2:L13': 'currency' };
const skuFormulas = () => { const o = {}; for (let r = 2; r <= 7; r++) o[`H${r}`] = `=REGEXEXTRACT(UPPER(F${r}),"TB-\\d+")`; return o; };

export default {
  chapter: 5, level: 5, id: 'ch5',
  title: 'The Board Meeting', month: 'December',
  role: 'Lead Analyst', promotion: 'Operations Manager',
  blurb: 'Combine the records of a company you bought, build a margin function and a report that updates itself, and present to the board.',
  skills: ['REGEXEXTRACT', 'VSTACK and CHOOSECOLS', 'A LAMBDA function', 'PIVOTBY on a Table', 'A check cell', 'Presenting to a board'],
  startMeters: { cash: 58000, happy: 82, stock: 74 },
  scenes: [
    {
      id: 'deal', type: 'chat', channel: '#general · December',
      lines: [
        { who: 'maya', text: 'We have bought Ferncastle Kitchen Co., a small shop in Dayton with loyal customers and old systems.' },
        { who: 'rosa', text: 'Their order records are messy. Product codes are typed into free-text notes, in upper or lower case.' },
        { who: 'maya', text: 'The board meets on the 18th and wants one view of both businesses. {name}, please prepare it.' },
      ],
    },
    {
      id: 'clean', type: 'task', learn: '5.5', title: 'Rescue Ferncastle\'s product codes',
      task: {
        id: 'ch5-t1',
        prompt: 'Ferncastle\'s notes in **F2:F7** hide our product codes (TB- and digits), in any case. In **H2**, pull out the code in capitals. Fill down to H7.',
        book: { dynamic: true, sheets: [{ name: 'Orders', data: ch5Orders, widths: ORD_W, formats: ORD_F, answers: ['H2:H7'] }] },
        start: 'H2',
        answers: [{ cell: 'H2', solution: '=REGEXEXTRACT(UPPER(F2),"TB-\\d+")', require: ['REGEXEXTRACT'], accept: [['MID', 'SEARCH']] }],
        fill: { from: 'H2', to: 'H2:H7' },
        hints: [
          'Make the note upper case first, so tb-205 and TB-205 look the same. Then extract the pattern TB- followed by digits.',
          'REGEXEXTRACT(UPPER(F2), "TB-\\d+")',
          'H2: =REGEXEXTRACT(UPPER(F2),"TB-\\d+"), filled to H7',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: 'All six codes are clean now.' },
      ], meters: { stock: 2 } },
      fail: { lines: [{ who: 'rosa', text: 'Half of these came back #N/A. Patterns are case-sensitive.' }] },
    },
    {
      id: 'combine', type: 'task', learn: '5.3', title: 'One order list for both shops',
      intro: [{ who: 'rosa', text: 'Now put both shops in one list: Order, SKU, Revenue. Ferncastle\'s columns are in a different order, so pick them in ours.' }],
      task: {
        id: 'ch5-t2',
        prompt: 'In **J2**, stack Tinbrook\'s orders (**A2:C7**) on top of Ferncastle\'s, taking Ferncastle\'s **Ref**, **SKU** and **Amount** columns in that order from **E2:H7**, using one formula.',
        book: { dynamic: true, sheets: [{ name: 'Orders', data: ch5Orders, widths: ORD_W, formats: ORD_F, formulas: skuFormulas(), answers: ['J2'] }] },
        start: 'J2',
        answers: [{ cell: 'J2', solution: '=VSTACK(A2:C7,CHOOSECOLS(E2:H7,1,4,3))', require: ['VSTACK'] }],
        hints: [
          'VSTACK puts one list under another. CHOOSECOLS picks columns from E2:H7 in the order you list them.',
          'In E2:H7, Ref is column 1, Amount column 3, SKU column 4. You want Ref, SKU, Amount.',
          'J2: =VSTACK(A2:C7,CHOOSECOLS(E2:H7,1,4,__))',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: 'Twelve orders in one list. In desktop Excel I\'d save this as a Power Query, so next month only needs a Refresh.' },
        { who: 'glen', text: 'So Ferncastle sells our skillets too.' },
      ], meters: { happy: 1 } },
      fail: { lines: [{ who: 'rosa', text: 'Amounts landed in the SKU column. Check the order you picked the columns in.' }] },
    },
    {
      id: 'margins-intro', type: 'chat', channel: 'Finance',
      lines: [
        { who: 'rosa', text: 'The board will first ask whether Ferncastle\'s margins are as good as ours.' },
        { who: 'rosa', text: 'Everyone here writes the margin formula differently. Let\'s define it once as a function and use that everywhere.' },
      ],
    },
    {
      id: 'margin', type: 'task', learn: '5.1', title: 'A margin function everyone can use',
      task: {
        id: 'ch5-t3',
        prompt: 'With the **Name** button, define **MARGIN** as **=LAMBDA(price,cost,(price-cost)/price)**. In **F2**, use MARGIN for Tinbrook\'s margin and in **G2** for Ferncastle\'s. Fill both down to row 6.',
        book: { dynamic: true, sheets: [{ name: 'Catalog', data: ch5Catalog, widths: { A: 80, B: 160, C: 80, D: 110, E: 120, F: 130, G: 140 }, formats: { 'C2:E6': 'currency', 'F2:G8': { type: 'percent', decimals: 1 } }, answers: ['F2:G6'] }] },
        tools: { names: true },
        start: 'F2',
        answers: [
          { cell: 'F2', solution: '=MARGIN(C2,D2)', useName: 'MARGIN' },
          { cell: 'G2', solution: '=MARGIN(C2,E2)', useName: 'MARGIN' },
        ],
        fill: [{ from: 'F2', to: 'F2:F6' }, { from: 'G2', to: 'G2:G6' }],
        checks: [{ type: 'lambdaName', name: 'MARGIN' }],
        solve: [
          { do: 'name', name: 'MARGIN', formula: MARGIN },
          { do: 'type', cell: 'F2', text: '=MARGIN(C2,D2)' }, { do: 'fill', from: 'F2', to: 'F2:F6' },
          { do: 'type', cell: 'G2', text: '=MARGIN(C2,E2)' }, { do: 'fill', from: 'G2', to: 'G2:G6' },
        ],
        capture: { tbMargin: 'F8', fkMargin: 'G8' },
        hints: [
          'Name button → Name: MARGIN, Refers to: the LAMBDA. Then call it like any function, with a price and a cost.',
          'Tinbrook: MARGIN(C2,D2). Ferncastle: MARGIN(C2,E2).',
          'F2: =MARGIN(C2,D2) · G2: =MARGIN(C2,E2), both filled to row 6',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: 'Average margin: {%:tbMargin} for us, {%:fkMargin} for Ferncastle. The products and prices are the same, so they pay their suppliers more.' },
        { who: 'maya', text: 'So the difference is in what they pay suppliers. We can change that.', if: { value: 'fkMargin', lt: 0.6 } },
      ], meters: { cash: 500 } },
      fail: { lines: [{ who: 'rosa', text: 'Either MARGIN isn\'t defined yet, or the margins don\'t match. Define the name first, then use it.' }] },
    },
    {
      id: 'buying', type: 'decision',
      lines: [
        { who: 'rosa', text: 'Ferncastle\'s average margin is {%:fkMargin}; ours is {%:tbMargin}.' },
        { who: 'glen', text: 'We could move Ferncastle onto our suppliers next month. But their regular customers like some local brands.' },
        { who: 'maya', text: 'What do we tell the board, {name}?' },
      ],
      options: [
        {
          label: 'Move Ferncastle onto our suppliers now', detail: 'Lift their margin toward {%:tbMargin} from January.',
          lines: [{ who: 'rosa', text: 'That gives the board a clear, measurable plan.' }],
          meters: { cash: 6000, happy: -2 },
        },
        {
          label: 'Switch the overlapping products only', detail: 'Keep the local brands their regular customers buy; switch the rest.',
          lines: [{ who: 'glen', text: 'That changes less for their regular customers. I can manage two supplier lists.' }],
          meters: { cash: 3500, happy: 3 },
        },
      ],
    },
    {
      id: 'report-intro', type: 'chat', channel: 'Finance',
      lines: [
        { who: 'rosa', text: 'Last thing: a monthly sales report by shop that we don\'t have to rebuild by hand.' },
        { who: 'rosa', text: 'The sales are in a Table called Sales. If your report uses the table\'s columns, new rows are included automatically.' },
      ],
    },
    {
      id: 'report', type: 'task', learn: '5.2', title: 'A report that updates itself',
      task: {
        id: 'ch5-t4',
        prompt: 'In **E2**, build the report with **PIVOTBY**: months down, shops across, revenue summed, using the **Sales** table\'s columns. Then in **E8**, add a check cell: **OK** when the report\'s grand total (**H6**) equals the sum of Sales[Revenue] (within 0.01), otherwise **Check!**.',
        book: { dynamic: true, sheets: [{ name: 'Sales', data: ch5Sales, widths: { A: 90, B: 110, C: 100, E: 100, F: 110, G: 110, H: 110 }, formats: { 'C2:C11': 'currency', 'F3:H6': 'currency' }, tables: [{ range: 'A1:C11', name: 'Sales' }], answers: ['E2', 'E8'] }] },
        start: 'E2',
        answers: [
          { cell: 'E2', solution: '=PIVOTBY(Sales[Month],Sales[Store],Sales[Revenue],SUM)', require: ['PIVOTBY'], accept: [['GROUPBY']] },
          { cell: 'E8', solution: '=IF(ABS(H6-SUM(Sales[Revenue]))<0.01,"OK","Check!")', require: ['IF'] },
        ],
        capture: { grand: 'H6', decTin: 'G5' },
        hints: [
          'PIVOTBY(row fields, column fields, values, SUM). Click the table\'s columns or type Sales[Month] and so on.',
          'Rows: Sales[Month]. Columns: Sales[Store]. Values: Sales[Revenue]. The grand total lands in the bottom-right corner, H6.',
          'E2: =PIVOTBY(Sales[Month],Sales[Store],Sales[Revenue],SUM) · E8: =IF(ABS(H6-SUM(Sales[Revenue]))<0.01,"OK","Check!")',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: '{$:grand} for the quarter across both shops, and the check cell says OK.' },
        { who: 'kevin', text: 'November was our strongest month. Can we point that out to the board?' },
      ], meters: { happy: 2 } },
      fail: { lines: [{ who: 'rosa', text: 'The total doesn\'t match the sales. That is what the check cell is for: find the difference before the board meeting.' }] },
    },
    {
      id: 'board', type: 'chat', channel: 'Boardroom · December 18',
      lines: [
        { kind: 'note', text: 'The board meeting, with four directors.' },
        { who: 'maya', text: '{name} will walk you through the year and the Ferncastle numbers.' },
        { who: 'maya', text: 'Quarter revenue: {$:grand}. Ferncastle\'s margins: {%:fkMargin} today, rising as they move onto our suppliers.', if: { choice: 'buying', is: 0 } },
        { who: 'maya', text: 'Quarter revenue: {$:grand}. Ferncastle\'s margins: {%:fkMargin} today; overlapping products move to our suppliers, local favourites stay.', if: { choice: 'buying', is: 1 } },
        { kind: 'note', text: 'A director asks where a number comes from. You click the cell, show the formula, and point to the check cell.' },
        { who: 'rosa', text: 'Every report here updates from the data. Nothing needs to be copied by hand in January.' },
        { who: 'maya', text: 'The board approved next year\'s plan. They also asked who will run operations.' },
      ],
    },
    {
      id: 'promotion', type: 'chat', channel: 'After the meeting',
      lines: [
        { who: 'maya', text: '{name}, you started in January by fixing a budget sheet. Most of our planning now uses your models.' },
        { who: 'glen', text: 'The warehouse runs on your reorder sheet now.' },
        { who: 'kevin', text: 'Congratulations from the sales team.' },
        { who: 'maya', text: '{name}, from today you are our Operations Manager.' },
      ],
    },
    { id: 'review', type: 'review' },
  ],
  ending: {
    lines: [
      '**You have finished the year at {company}.** The story covered budgets, invoices, lookups, PivotTables, forecasts, reorder points, a warehouse decision and a merger.',
      'Everything you used here also works in Excel. The Practice tab has flashcards, timed interview sets and a shortcut trainer.',
    ],
  },
};

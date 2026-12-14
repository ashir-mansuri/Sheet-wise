/* Story chapter 1: The Intern (story-1.js). Pure data.
 * Text tokens: {name} the student, {company}, {$:key} money from values captured in tasks.
 * Line conditions: { if: { choice: 'q1plan', is: 0 } }.
 * All people and companies are fictional. Sales tax rates elsewhere in the story are simplified examples.
 */
const budgetData = [
  ['Category', 'January', '% of budget'],
  ['Inventory', 18400], ['Warehouse', 6150], ['Shipping', 4300], ['Wages', 9800],
  ['Marketing', 2250], ['Software', 620], ['Office', 480],
  ['Total', '=SUM(B2:B8)'],
];

export default {
  chapter: 1, level: 1, id: 'ch1',
  title: 'The Intern', month: 'January',
  role: 'Intern', promotion: 'Junior Analyst',
  blurb: 'Your first week. Fix the budget sheet and chart it before Monday\'s meeting.',
  skills: ['Absolute references ($)', 'Fill handle', 'Typing numbers and dates', 'SUM', 'Net profit formulas', 'Choosing a chart'],
  startMeters: { cash: 48200, happy: 72, stock: 64 },
  scenes: [
    {
      id: 'welcome', type: 'chat', channel: 'Direct message',
      lines: [
        { who: 'maya', text: 'Welcome to {company}, {name}. We sell kitchenware: kettles, skillets, mugs and so on.' },
        { who: 'maya', text: 'Our January budget meeting is on Monday at 9:00, and my budget spreadsheet has errors in it.' },
        { who: 'maya', text: 'Rosa runs finance and will show you around. I\'ll need a chart for the meeting.' },
        { who: 'rosa', text: 'Hi {name}, I\'m Rosa. Let\'s start with the budget sheet.' },
        { who: 'rosa', text: 'First thing: open the budget and look at the % column. Something\'s off.' },
      ],
    },
    {
      id: 'fix-percent', type: 'task', learn: '1.4', title: 'Fix the % of budget column',
      task: {
        id: 'ch1-t1',
        prompt: 'Every row below C2 shows #DIV/0!. Fix C2 so it divides by the total in a way that still works when copied, then fill it down to C8.',
        book: { sheets: [{ name: 'Jan budget', data: budgetData, widths: { A: 140, B: 120, C: 130 }, formats: { 'B2:B9': 'currency', 'C2:C8': { type: 'percent', decimals: 1 } }, answers: ['C2:C8'], prefill: { C2: '=B2/B9', C3: '=B3/B10', C4: '=B4/B11', C5: '=B5/B12', C6: '=B6/B13', C7: '=B7/B14', C8: '=B8/B15' } }] },
        start: 'C3',
        answers: [{ cell: 'C2', solution: '=B2/$B$9' }],
        fill: { from: 'C2', to: 'C2:C8' },
        hints: [
          'Click C3. Which cell is it dividing by? Is that where the total lives?',
          'The total sits in one cell, B9. Every row has to divide by that same cell, so pin it with $.',
          'C2: =B2/$B$9, then fill down to C8.',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: 'Right. With the $ signs in place, all seven rows are correct.' },
        { who: 'maya', text: 'Inventory is 44% of the budget? I thought it was 12%.' },
        { who: 'rosa', text: 'Maya has cancelled the shipping upgrade she was planning. That saves $800.' },
      ], meters: { cash: 800 } },
      fail: { lines: [
        { who: 'maya', text: 'Rosa, why does the % column still show #DIV/0!?' },
        { who: 'rosa', text: 'It means the formula divides by zero. {name}, please take another look at it.' },
      ], meters: { happy: -1 } },
    },
    {
      id: 'glen', type: 'chat', channel: 'Warehouse',
      lines: [
        { who: 'glen', text: 'You\'re the new analyst? I\'m Glen. I run the warehouse.' },
        { who: 'glen', text: 'I keep my numbers on paper. January\'s warehouse costs are on this sheet.' },
        { who: 'glen', kind: 'note', text: 'Forklift lease 1,250 · Pallets 480 · Packing supplies 615.40 · Overtime 1,980 · Counted on 01/30/2026' },
        { who: 'rosa', text: 'Glen\'s figures are reliable, but they aren\'t in the budget yet. Can you enter them?' },
      ],
    },
    {
      id: 'glen-task', type: 'task', learn: '1.3', title: 'Get the clipboard into the sheet',
      task: {
        id: 'ch1-t2',
        prompt: 'Type Glen\'s four costs into B2:B5, total them in B6 with a function, and put the count date (01/30/2026) in B8.',
        book: { sheets: [{ name: 'Warehouse', data: [['Cost', 'January'], ['Forklift lease'], ['Pallets'], ['Packing supplies'], ['Overtime'], ['Total'], [], ['Counted on']], widths: { A: 150, B: 120 }, formats: { 'B2:B6': 'currency' }, answers: ['B2:B6', 'B8'] }] },
        start: 'B2',
        answers: [
          { cell: 'B2', solution: '1250', kind: 'number' }, { cell: 'B3', solution: '480', kind: 'number' },
          { cell: 'B4', solution: '615.40', kind: 'number' }, { cell: 'B5', solution: '1980', kind: 'number' },
          { cell: 'B6', solution: '=SUM(B2:B5)', require: ['SUM'] }, { cell: 'B8', solution: '01/30/2026', kind: 'date' },
        ],
        hints: [
          'Type the numbers without $. The cells already show currency.',
          'Use SUM for the total. Dates go in as MM/DD/YYYY in the story.',
          'B2 1250 · B3 480 · B4 615.40 · B5 1980 · B6 =SUM(B2:B5) · B8 01/30/2026',
        ],
      },
      success: { lines: [
        { who: 'glen', text: 'The total matches my paper copy.' },
        { who: 'glen', text: 'I could keep my stock counts in a sheet too.' },
      ], meters: { stock: 6 } },
      fail: { lines: [{ who: 'glen', text: 'That doesn\'t match my paper copy. Please check the amounts and the date.' }], meters: { stock: -2 } },
    },
    {
      id: 'kevin', type: 'chat', channel: '#sales',
      lines: [
        { who: 'kevin', text: 'Hi {name}, I\'m Kevin from sales. I expect a strong first quarter.' },
        { who: 'kevin', text: 'My forecast for January, February and March is in the Q1 sheet.' },
        { who: 'rosa', text: 'Kevin\'s forecasts are usually on the high side. Can you finish the net profit row, so at least the maths is right?' },
      ],
    },
    {
      id: 'q1-task', type: 'task', learn: '1.4', title: 'Net profit for Q1',
      task: {
        id: 'ch1-t3',
        prompt: 'In B4, work out January\'s net profit (sales − costs) and fill it right to March. Then total the quarter in E4.',
        book: { sheets: [{ name: 'Q1', data: [
          ['', 'Jan', 'Feb', 'Mar', 'Q1 total'],
          ['Sales (Kevin\'s forecast)', 52000, 61000, 74000, '=SUM(B2:D2)'],
          ['Costs', 42000, 44500, 47000, '=SUM(B3:D3)'],
          ['Net profit'],
        ], widths: { A: 200, B: 110, C: 110, D: 110, E: 120 }, formats: { 'B2:E4': 'currency' }, answers: ['B4:E4'] }] },
        start: 'B4',
        answers: [{ cell: 'B4', solution: '=B2-B3' }, { cell: 'E4', solution: '=SUM(B4:D4)' }],
        fill: { from: 'B4', to: 'B4:D4' },
        capture: { netQ1: 'E4', salesQ1: 'E2', costsQ1: 'E3' },
        hints: [
          'Net profit is what\'s left: sales minus costs, for the same month.',
          'No $ is needed this time. When you fill right, both references should move to the next month.',
          'B4: =B2-B3, fill right to D4, then E4: =SUM(B4:D4)',
        ],
      },
      success: { lines: [
        { who: 'kevin', text: '{$:netQ1} of profit for the quarter. That\'s what I expected.' },
        { who: 'rosa', text: 'If the sales come in, Kevin.' },
      ] },
      fail: { lines: [{ who: 'kevin', text: 'March doesn\'t look right. Can you check that column?' }] },
    },
    {
      id: 'q1plan', type: 'decision',
      lines: [
        { who: 'rosa', text: '{name}, last January sales came in about 30% under Kevin\'s forecast.' },
        { who: 'rosa', text: 'With Kevin\'s numbers, your sheet shows {$:netQ1} of profit for Q1. If sales come in 30% lower, that becomes {$:netLow}.' },
        { who: 'maya', text: 'So which number goes in front of me on Monday? Your call, {name}.' },
      ],
      options: [
        {
          label: 'Plan on Kevin\'s forecast', detail: 'Order stock and spend for {$:netQ1} of profit.',
          lines: [
            { who: 'kevin', text: 'Good. I\'m confident in those numbers.' },
            { who: 'rosa', text: 'Then we order more stock to match, and we carry the risk if sales are lower.' },
          ],
          meters: { stock: 10, cash: -3500, happy: 4 },
        },
        {
          label: 'Plan on the cautious number', detail: 'Budget for {$:netLow} and treat anything above it as a bonus.',
          lines: [
            { who: 'rosa', text: 'Good. We can order more later if sales are strong. Cancelling orders is harder.' },
            { who: 'kevin', text: 'Fine. Let\'s review it at the end of the quarter.' },
          ],
          meters: { cash: 2500, stock: -4 },
        },
      ],
    },
    {
      id: 'chart-task', type: 'task', learn: '1.7', title: 'A chart for Monday',
      intro: [{ who: 'maya', text: 'One more thing: I need a chart for Monday that shows where the budget goes.' }],
      task: {
        id: 'ch1-t4',
        prompt: 'Chart January\'s budget by category (A1:B8) so Maya can see the biggest costs at a glance.',
        book: { sheets: [{ name: 'Jan budget', data: budgetData, widths: { A: 140, B: 120, C: 130 }, formats: { 'B2:B9': 'currency', 'C2:C8': { type: 'percent', decimals: 1 } }, formulas: { C2: '=B2/$B$9', C3: '=B3/$B$9', C4: '=B4/$B$9', C5: '=B5/$B$9', C6: '=B6/$B$9', C7: '=B7/$B$9', C8: '=B8/$B$9' } }] },
        start: 'A1',
        checks: [{ type: 'chart', types: ['column', 'bar'], range: 'A1:B8', why: { pie: 'story.pieMaya', line: 'g.chartLineCategories' } }],
        solve: [{ do: 'chart', chart: 'column', range: 'A1:B8' }],
        hints: [
          'Maya wants to compare categories at a glance.',
          'Comparing categories means columns or bars. Seven slices is a lot for a pie.',
          'Select A1:B8 → Chart → Column → Place chart',
        ],
      },
      success: { lines: [{ who: 'maya', text: 'Inventory is clearly the largest cost. This is what I need for Monday.' }], meters: { happy: 3 } },
      fail: { lines: [{ who: 'maya', text: 'This is hard to read. Can you try a different chart type?' }] },
    },
    {
      id: 'monday', type: 'chat', channel: 'Monday, 9:00',
      lines: [
        { who: 'maya', text: 'The meeting went well. Everyone understood the budget.' },
        { who: 'rosa', text: 'The % column added up to 100% for the first time this year.' },
        { who: 'glen', text: 'The warehouse costs were in the budget this time.' },
        { who: 'kevin', text: 'And we\'re ordering stock for a strong quarter.', if: { choice: 'q1plan', is: 0 } },
        { who: 'rosa', text: 'And we have cash in reserve if sales are lower than Kevin expects.', if: { choice: 'q1plan', is: 1 } },
        { who: 'maya', text: '{name}, from today you are our Junior Analyst.' },
      ],
    },
    { id: 'review', type: 'review' },
  ],
  /** Values computed from the student's own numbers, used in the decision text. */
  derive: (v) => ({ netLow: Math.round((v.salesQ1 ?? 187000) * 0.7 - (v.costsQ1 ?? 133500)) }),
};

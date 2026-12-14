/* Story chapter 2: Paperwork Panic (story-2.js). Pure data, same shape as story-1.js.
 * February to April. Level 2 skills: text cleaning, rounding, dates, IF, SUMIFS and sorting.
 * All people and companies are fictional. The sales tax rate is a labelled, simplified example.
 */
import { ch2Customers, ch2Invoice, ch2Register, ch2Balances } from './datasets.js';

const statusFormulas = {};
for (let r = 2; r <= 11; r++) { statusFormulas[`E${r}`] = `=B${r}+30`; statusFormulas[`F${r}`] = `=IF(D${r}="Yes","Paid",IF(E${r}<$I$1,"Overdue","Open"))`; }
const registerSheet = (extra = {}) => ({ name: 'Register', data: [...ch2Register, ['', '', '', '', '', '', '', 'Overdue total']], widths: { A: 210, B: 110, C: 110, D: 70, E: 120, F: 100, H: 120, I: 110 }, formats: { 'E2:E11': 'date', I3: 'currency' }, ...extra });

export default {
  chapter: 2, level: 2, id: 'ch2',
  title: 'Paperwork Panic', month: 'February–April',
  role: 'Junior Analyst', promotion: 'Analyst',
  blurb: 'Clean the customer list, add sales tax, work out due dates and find who owes the most.',
  skills: ['TRIM and PROPER', 'ROUND for money', 'Due dates', 'Nested IF', 'SUMIFS', 'Sorting by a formula'],
  startMeters: { cash: 50000, happy: 74, stock: 66 },
  scenes: [
    {
      id: 'inbox', type: 'chat', channel: 'Direct message',
      lines: [
        { who: 'rosa', text: 'Morning, {name}. Our old order system has stopped working, but it exported everything first.' },
        { who: 'rosa', text: 'The problem is how it stored the customer names. Have a look.' },
        { who: 'rosa', kind: 'note', text: '  BRINDLEWOOD kitchen supply · tansey & rook  GENERAL STORE · the pewter   ladle' },
        { who: 'maya', text: 'The names are a mix of capitals, lower case and extra spaces.' },
        { who: 'rosa', text: 'Can you make one clean list before the invoices go out?' },
      ],
    },
    {
      id: 'clean', type: 'task', learn: '2.3', title: 'Clean the customer list',
      task: {
        id: 'ch2-t1',
        prompt: 'In **B2**, turn the exported name into a clean one: single spaces, each word capitalised. Fill down to B7.',
        book: { sheets: [{ name: 'Customers', data: ch2Customers, widths: { A: 280, B: 240 }, answers: ['B2:B7'] }] },
        start: 'B2',
        answers: [{ cell: 'B2', solution: '=PROPER(TRIM(A2))', require: ['TRIM', 'PROPER'] }],
        fill: { from: 'B2', to: 'B2:B7' },
        hints: ['Two problems: spacing and capitals. One function for each.', 'TRIM removes the extra spaces. PROPER fixes the capitals. Put one inside the other.', 'B2: =PROPER(TRIM(A2)), fill down to B7.'],
      },
      success: { lines: [
        { who: 'rosa', text: 'Six customers, and every name is ready to print.' },
        { who: 'maya', text: 'Thank you. That looks right.' },
      ], meters: { happy: 3 } },
      fail: { lines: [{ who: 'maya', text: 'Some names still have odd spacing or capitals, {name}.' }], meters: { happy: -1 } },
    },
    {
      id: 'tax-intro', type: 'chat', channel: '#finance',
      lines: [
        { who: 'kevin', text: 'We have a large order from Quarrybend Home Goods. The invoice has to go out today.' },
        { who: 'rosa', text: 'With sales tax. We use an example rate of 7.25% in this sheet. Real rates depend on where the customer is.' },
        { who: 'rosa', text: 'Please round to cents. Last year one of our invoices showed $140.80125.' },
      ],
    },
    {
      id: 'tax', type: 'task', learn: '2.5', title: 'Sales tax, to the cent',
      task: {
        id: 'ch2-t2',
        prompt: 'In **C2**, work out the sales tax for each line: amount × the rate in F1, **rounded to 2 decimals**. Fill down to C6, then total both columns in **B7** and **C7**.',
        book: { sheets: [{ name: 'Invoice', data: ch2Invoice, widths: { A: 170, B: 120, C: 120, E: 190, F: 80 }, formats: { 'B2:C7': 'currency' }, answers: ['C2:C6', 'B7:C7'] }] },
        start: 'C2',
        answers: [
          { cell: 'C2', solution: '=ROUND(B2*$F$1,2)', require: ['ROUND'] },
          { cell: 'B7', solution: '=SUM(B2:B6)', require: ['SUM'] }, { cell: 'C7', solution: '=SUM(C2:C6)', require: ['SUM'] },
        ],
        fill: { from: 'C2', to: 'C2:C6' },
        capture: { taxTotal: 'C7', invoiceTotal: 'B7' },
        hints: ['Tax = amount × rate. The rate sits in one cell, so pin it.', 'Wrap the multiplication in ROUND(…, 2). Then SUM each column.', 'C2: =ROUND(B2*$F$1,2), fill to C6 · B7: =SUM(B2:B6) · C7: =SUM(C2:C6)'],
      },
      success: { lines: [
        { who: 'kevin', text: 'Sent. Their buyer has confirmed it.' },
        { who: 'rosa', text: 'Good. Correct invoices get paid faster.' },
      ], meters: { cash: 600, happy: 2 } },
      fail: { lines: [{ who: 'rosa', text: 'Check the cents, {name}. And the rate has to stay in F1 when you fill down.' }] },
    },
    {
      id: 'overdue-intro', type: 'chat', channel: 'April 15',
      lines: [
        { who: 'maya', text: 'We have $50,000 in the bank, but cash still feels tight. Why?' },
        { who: 'rosa', text: 'Because customers owe us money. Our terms are Net 30: pay within 30 days of the invoice.' },
        { who: 'rosa', text: '{name}, can you work out the due dates and flag what\'s overdue as of today, April 15?' },
      ],
    },
    {
      id: 'overdue', type: 'task', learn: '2.4', title: 'Flag the overdue invoices',
      task: {
        id: 'ch2-t3',
        prompt: 'In **E2**, work out the due date (Net 30: invoice date + 30). In **F2**, show **Paid** if D2 says Yes, otherwise **Overdue** if the due date is before the date in I1, otherwise **Open**. Fill both down to row 11, then total the overdue amounts in **I3**.',
        book: { sheets: [registerSheet({ answers: ['E2:F11', 'I3'] })] },
        start: 'E2',
        answers: [
          { cell: 'E2', solution: '=B2+30' },
          { cell: 'F2', solution: '=IF(D2="Yes","Paid",IF(E2<$I$1,"Overdue","Open"))', require: ['IF'] },
          { cell: 'I3', solution: '=SUMIF(F2:F11,"Overdue",C2:C11)', require: ['SUMIF'], accept: [['SUMIFS']] },
        ],
        fill: [{ from: 'E2', to: 'E2:E11' }, { from: 'F2', to: 'F2:F11' }],
        capture: { overdueTotal: 'I3' },
        hints: [
          'Due date first: a date plus 30 is 30 days later. Then the status asks two questions in order: paid? If not, past due?',
          'Put an IF inside an IF. Pin the "as of" date: $I$1. For I3, SUMIF adds the Amount where Status is "Overdue".',
          'E2: =B2+30 · F2: =IF(D2="Yes","Paid",IF(E2<$I$1,"Overdue","Open")) · I3: =SUMIF(F2:F11,"Overdue",C2:C11)',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: '{$:overdueTotal} is overdue. That\'s why cash feels tight, Maya.' },
        { who: 'maya', text: 'Then we need to collect it.' },
      ], meters: { happy: 2 } },
      fail: { lines: [
        { who: 'maya', text: 'This marks everyone as overdue, even customers who have paid.' },
        { who: 'rosa', text: 'Check the order of the questions, {name}. Paid comes first.' },
      ], meters: { happy: -1 } },
    },
    {
      id: 'debtors', type: 'task', learn: '2.2', title: 'Who owes us the most?',
      intro: [{ who: 'maya', text: 'Who should I call first? I need a list with the largest amount first.' }],
      task: {
        id: 'ch2-t4',
        prompt: 'In **B2**, add up each customer\'s **unpaid** amounts from the Register tab (Amount where Customer matches and Paid? is "No"). Fill down to B7, then **sort** the list by Unpaid, largest first.',
        book: { sheets: [
          { name: 'Balances', data: ch2Balances, widths: { A: 240, B: 130 }, formats: { 'B2:B7': 'currency' }, filter: 'A1:B7', answers: ['B2:B7'] },
          registerSheet({ formulas: { ...statusFormulas, I3: '=SUMIF(F2:F11,"Overdue",C2:C11)' } }),
        ] },
        start: 'B2',
        answers: [{ cell: 'B2', solution: '=SUMIFS(Register!$C$2:$C$11,Register!$A$2:$A$11,A2,Register!$D$2:$D$11,"No")', require: ['SUMIFS'] }],
        fill: { from: 'B2', to: 'B2:B7' },
        checks: [{ type: 'sorted', range: 'A2:B7', col: 'B', colName: 'Unpaid', order: 'desc' }],
        matchBy: 'A',
        solve: [
          { do: 'type', cell: 'B2', text: '=SUMIFS(Register!$C$2:$C$11,Register!$A$2:$A$11,A2,Register!$D$2:$D$11,"No")' },
          { do: 'fill', from: 'B2', to: 'B2:B7' }, { do: 'sort', range: 'A2:B7', col: 'B', order: 'desc' },
        ],
        capture: { topOwed: 'B2' },
        hints: [
          'Two conditions: the customer, and Paid? is "No". That is SUMIFS. The data lives on the Register tab, so start each range with Register!.',
          'SUMIFS(what to add, where to look, what to match, …). Pin the Register ranges with $ before filling down.',
          'B2: =SUMIFS(Register!$C$2:$C$11,Register!$A$2:$A$11,A2,Register!$D$2:$D$11,"No"), fill down, then sort Unpaid largest first.',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: 'Quarrybend Home Goods owes {$:topOwed}. Brindlewood\'s is younger and not overdue yet.' },
        { who: 'kevin', text: 'Quarrybend is our biggest customer. Please be careful how we ask.' },
      ] },
      fail: { lines: [{ who: 'maya', text: 'The Cedarwick Market paid everything. Why are they on my call list?' }] },
    },
    {
      id: 'collect', type: 'decision',
      lines: [
        { who: 'rosa', text: '{$:overdueTotal} is overdue, and Quarrybend alone owes {$:topOwed}.' },
        { who: 'rosa', text: 'We can send firm reminders to everyone today, or call Quarrybend and offer to split their bill over two months.' },
        { who: 'maya', text: '{name}, which matters more right now: the cash or the relationship?' },
      ],
      options: [
        {
          label: 'Firm reminders to everyone', detail: 'Ask for all {$:overdueTotal} within 10 days.',
          lines: [
            { who: 'rosa', text: 'Most of it came in within a week. A couple of customers didn\'t like the tone.' },
            { who: 'kevin', text: 'Quarrybend\'s buyer asked why we had become so formal.' },
          ],
          meters: { cash: 9000, happy: -5 },
        },
        {
          label: 'Offer Quarrybend a payment plan', detail: 'Half now, half next month. Reminders for the rest.',
          lines: [
            { who: 'kevin', text: 'They appreciated it, and they have already placed their summer order.' },
            { who: 'rosa', text: 'Slower cash, but a happier customer. I can live with that.' },
          ],
          meters: { cash: 5200, happy: 4, stock: -2 },
        },
      ],
    },
    {
      id: 'wrap', type: 'chat', channel: 'End of April',
      lines: [
        { who: 'rosa', text: 'We now have clean names, correct tax, and a register that shows who owes what.' },
        { who: 'glen', text: 'I can match customer names to orders now.' },
        { who: 'maya', text: '{name}, from today you are an Analyst.' },
      ],
    },
    { id: 'review', type: 'review' },
  ],
};

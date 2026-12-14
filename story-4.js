/* Story chapter 4: Black Friday (story-4.js). Pure data, same shape as story-1.js.
 * August to November. Level 4 skills: forecasting, safety stock and reorder points, re-running a model,
 * PMT and NPV, and a Solver-style shipment split.
 * Text tokens: {$:key} money, {#:key} a whole number, {%:key} a percentage, from values captured in tasks.
 * Line conditions: { if: { choice, is } } or { if: { value, gt / lt } } on the student's own numbers.
 * All people and companies are fictional.
 */
import { ch4Months, ch4Stock, ch4Loan, ch4Ship } from './datasets.js';

const stockFormulas = (lead) => {
  const out = {};
  for (let r = 2; r <= 6; r++) { out[`G${r}`] = `=NORM.S.INV($L$1)*E${r}*SQRT(F${r})`; out[`H${r}`] = `=D${r}*F${r}+G${r}`; }
  if (lead) { out.F2 = String(lead); out.F3 = String(lead); }
  return out;
};
const STOCK_W = { A: 150, B: 170, C: 80, D: 100, E: 100, F: 120, G: 100, H: 110, I: 100, K: 100 };
const STOCK_F = { 'G2:H6': { type: 'number', decimals: 0 } };

export default {
  chapter: 4, level: 4, id: 'ch4',
  title: 'Black Friday', month: 'August–November',
  role: 'Senior Analyst', promotion: 'Lead Analyst',
  blurb: 'Forecast Q4, set reorder points, handle a port delay and decide on a second warehouse.',
  skills: ['FORECAST.LINEAR', 'Safety stock and reorder points', 'Re-running a model', 'PMT and NPV', 'A Solver-style shipment split'],
  startMeters: { cash: 62000, happy: 78, stock: 68 },
  scenes: [
    {
      id: 'august', type: 'chat', channel: '#ops · August',
      lines: [
        { who: 'maya', text: 'Black Friday is in three months. Last year half our products sold out by lunchtime.' },
        { who: 'kevin', text: 'I expect this year to be our biggest yet.' },
        { who: 'rosa', text: 'We need numbers to plan stock. {name}, can you forecast November and December from this year\'s sales?' },
      ],
    },
    {
      id: 'forecast', type: 'task', learn: '4.7', title: 'Forecast Q4 demand',
      task: {
        id: 'ch4-t1',
        prompt: 'In **B12**, forecast November\'s units with **FORECAST.LINEAR**, using the dates in column A as x. Fill down to **B13** for December.',
        book: { dynamic: true, sheets: [{ name: 'Units', data: ch4Months, widths: { A: 110, B: 90 }, formats: { 'B12:B13': { type: 'number', decimals: 0 } }, answers: ['B12:B13'] }] },
        start: 'B12',
        answers: [{ cell: 'B12', solution: '=FORECAST.LINEAR(A12,$B$2:$B$11,$A$2:$A$11)', require: ['FORECAST.LINEAR'], accept: [['FORECAST'], ['TREND']] }],
        fill: { from: 'B12', to: 'B12:B13' },
        capture: { novFc: 'B12', decFc: 'B13' },
        hints: [
          'FORECAST.LINEAR(the new date, the known units, the known dates). Pin the history so it doesn\'t slide when you fill.',
          'New x: A12. Known y: $B$2:$B$11. Known x: $A$2:$A$11.',
          'B12: =FORECAST.LINEAR(A12,$B$2:$B$11,$A$2:$A$11), filled to B13',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: 'The trend says about {#:novFc} units in November and {#:decFc} in December.' },
        { who: 'kevin', text: 'Black Friday week will be higher than that.' },
        { who: 'rosa', text: 'Agreed. The trend is the base, and the safety stock covers the busy days.' },
      ], meters: { stock: 2 } },
      fail: { lines: [{ who: 'rosa', text: 'The forecast changes oddly from month to month. Check which ranges move when you fill down.' }] },
    },
    {
      id: 'stock-intro', type: 'chat', channel: 'Warehouse · September',
      lines: [
        { who: 'glen', text: 'Right now I order when a shelf looks low. There\'s no fixed number.' },
        { who: 'rosa', text: 'Let\'s set one: average demand over the lead time, plus a safety buffer for busy days.' },
        { who: 'maya', text: 'We want to be in stock 95 days out of 100. {name}, set the reorder points.' },
      ],
    },
    {
      id: 'reorder', type: 'task', learn: '4.8', title: 'Set safety stock and reorder points',
      task: {
        id: 'ch4-t2',
        prompt: 'In **G2**, work out the safety stock: NORM.S.INV(service level in **L1**) × daily std dev × √lead time. In **H2**, the reorder point: daily demand × lead time + safety stock. Fill both down to row 6.',
        book: { dynamic: true, sheets: [{ name: 'Stock', data: ch4Stock, widths: STOCK_W, formats: STOCK_F, answers: ['G2:H6'] }] },
        start: 'G2',
        answers: [
          { cell: 'G2', solution: '=NORM.S.INV($L$1)*E2*SQRT(F2)', require: ['NORM.S.INV'] },
          { cell: 'H2', solution: '=D2*F2+G2' },
        ],
        fill: [{ from: 'G2', to: 'G2:G6' }, { from: 'H2', to: 'H2:H6' }],
        capture: { mugRop: 'H4', kettleRop: 'H2' },
        hints: [
          'Safety stock grows with the service level (as a z value), the daily swings and the square root of the lead time. Pin L1.',
          'G2: NORM.S.INV($L$1)*E2*SQRT(F2). The reorder point adds the average demand during the lead time: D2*F2.',
          'G2: =NORM.S.INV($L$1)*E2*SQRT(F2) · H2: =D2*F2+G2, both filled to row 6',
        ],
      },
      success: { lines: [
        { who: 'glen', text: 'Mug sets: reorder at {#:mugRop}. Kettles: {#:kettleRop}. I\'ll put the numbers on the shelves.' },
        { who: 'rosa', text: 'Now everyone orders at the same point.' },
      ], meters: { stock: 5, happy: 1 } },
      fail: { lines: [
        { kind: 'note', text: 'What would happen: on Black Friday, with these reorder points, the mug sets sell out within the first hour. Forty-one customers see "Out of stock".' },
        { who: 'glen', text: 'We would order when stock reached the number, but the number is too low. The delivery would arrive after the shelf was empty.' },
        { who: 'rosa', text: 'It hasn\'t happened yet. Check the safety stock: service level, std dev and √lead time.' },
      ], meters: { happy: -4, stock: -5 } },
    },
    {
      id: 'port', type: 'chat', channel: '#ops · October',
      lines: [
        { who: 'glen', text: 'There\'s a backlog at the port. Quillfield Metals\' containers are stuck on the dock.' },
        { who: 'rosa', text: 'How long?' },
        { who: 'glen', text: 'Their lead time has doubled from 14 days to 28. That affects kettles and skillets.' },
        { who: 'maya', text: 'Black Friday won\'t move. {name}, please re-run the model. What do we need to order today?' },
      ],
    },
    {
      id: 'rerun', type: 'task', learn: '4.8', title: 'Re-run the model after the port delay',
      task: {
        id: 'ch4-t3',
        prompt: 'Change Quillfield\'s lead time to **28** days in **F2** and **F3**. The safety stock and reorder points update by themselves. Then in **I2**, show **Order now** when on-hand stock is at or below the reorder point, otherwise **OK**. Fill down to I6.',
        book: { dynamic: true, sheets: [{ name: 'Stock', data: ch4Stock, widths: STOCK_W, formats: STOCK_F, formulas: stockFormulas(), answers: ['F2:F3', 'I2:I6'] }] },
        start: 'F2',
        answers: [{ cell: 'I2', solution: '=IF(C2<=H2,"Order now","OK")', require: ['IF'] }],
        fill: { from: 'I2', to: 'I2:I6' },
        checks: [{ type: 'expr', formula: '=AND(F2=28,F3=28)', key: 'g.leadTime', cell: 'F2:F3' }],
        solve: [{ do: 'type', cell: 'F2', text: '28' }, { do: 'type', cell: 'F3', text: '28' }, { do: 'type', cell: 'I2', text: '=IF(C2<=H2,"Order now","OK")' }, { do: 'fill', from: 'I2', to: 'I2:I6' }],
        capture: { kettleRop2: 'H2', skilletRop2: 'H3' },
        hints: [
          'Type 28 over the two Quillfield lead times. Then compare on-hand stock (column C) with the new reorder point (column H).',
          'I2: IF(C2<=H2,"Order now","OK"), filled down.',
          'F2 and F3: 28 · I2: =IF(C2<=H2,"Order now","OK")',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: 'With 28-day lead times, the kettle reorder point rises to {#:kettleRop2}. We have 400. Skillets are in the same position.' },
        { who: 'glen', text: 'Then I\'ll order kettles and skillets today.' },
      ], meters: { stock: 4 } },
      fail: { lines: [{ who: 'glen', text: 'Everything shows OK, even with a month-long delay? Check that the lead times were changed.' }] },
    },
    {
      id: 'airfreight', type: 'decision',
      lines: [
        { who: 'glen', text: 'Even ordering today, the skillets land with almost no buffer before Black Friday.' },
        { who: 'rosa', text: 'Quillfield can air-freight half the order. It costs $4,800 extra.' },
        { who: 'maya', text: 'Your call, {name}.' },
      ],
      options: [
        {
          label: 'Air-freight half the order', detail: 'An extra $4,800 for skillets on the shelf a week early.',
          lines: [{ who: 'glen', text: 'The air-freighted skillets will arrive a week early.' }],
          meters: { cash: -4800, stock: 6 },
        },
        {
          label: 'Ship by sea and limit skillets to two per customer', detail: 'No extra cost; some customers will be disappointed.',
          lines: [{ who: 'kevin', text: 'Two per customer. I\'ll let our regular buyers know.' }],
          meters: { happy: -2, cash: 0 },
        },
      ],
    },
    {
      id: 'warehouse-intro', type: 'chat', channel: 'Finance · October',
      lines: [
        { who: 'maya', text: 'Half our web orders now go to the West Coast, and shipping from Ohio takes a week.' },
        { who: 'rosa', text: 'The bank offers $180,000 over five years at 7.5% for a second warehouse out west.' },
        { who: 'rosa', text: '{name}, what is the monthly payment, and does the warehouse earn back more than it costs at our 9% hurdle rate?' },
      ],
    },
    {
      id: 'loan', type: 'task', learn: '4.4', title: 'Does the second warehouse pay off?',
      task: {
        id: 'ch4-t4',
        prompt: 'In **B5**, work out the **monthly** loan payment with PMT (show it as a positive amount). In **H2**, work out the warehouse\'s **NPV** at the discount rate in H1: the year-0 cost is in E2, years 1–5 in E3:E7.',
        book: { dynamic: true, sheets: [{ name: 'Warehouse', data: ch4Loan, widths: { A: 150, B: 120, D: 60, E: 110, G: 110, H: 110 }, formats: { B5: 'currency', H2: 'currency' }, answers: ['B5', 'H2'] }] },
        start: 'B5',
        answers: [
          { cell: 'B5', solution: '=PMT(B2/12,B3*12,-B1)', require: ['PMT'] },
          { cell: 'H2', solution: '=NPV(H1,E3:E7)+E2', require: ['NPV'] },
        ],
        capture: { payment: 'B5', npv: 'H2' },
        hints: [
          'Monthly payment: monthly rate and number of months. NPV discounts years 1–5; the year-0 amount is already today\'s money.',
          'B5: PMT(B2/12,B3*12,-B1). H2: NPV of E3:E7, then add E2.',
          'B5: =PMT(B2/12,B3*12,-B1) · H2: =NPV(H1,E3:E7)+E2',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: '{$:payment} a month for five years. And at 9%, the warehouse is worth {$:npv} more than it costs, in today\'s money.', if: { value: 'npv', gt: 0 } },
        { who: 'rosa', text: '{$:payment} a month for five years, and at 9% the NPV is {$:npv}. It doesn\'t earn back its cost.', if: { value: 'npv', lt: 0 } },
      ], meters: { happy: 1 } },
      fail: { lines: [{ who: 'rosa', text: 'This payment can\'t be right. Check the signs and the periods.' }] },
    },
    {
      id: 'warehouse', type: 'decision',
      lines: [
        { who: 'rosa', text: 'Your numbers: {$:payment} a month, NPV {$:npv} at 9%.' },
        { who: 'maya', text: 'Do we sign?' },
      ],
      options: [
        {
          label: 'Take the loan and open the West Coast warehouse', detail: 'NPV {$:npv}; {$:payment} a month; West Coast orders arrive in two days.',
          lines: [
            { who: 'glen', text: 'Two warehouses. I\'ll need a second team lead.' },
            { who: 'rosa', text: 'Positive NPV and a payment we can carry. Signed.', if: { value: 'npv', gt: 0 } },
          ],
          meters: { cash: -12000, happy: 5, stock: 3 },
        },
        {
          label: 'Rent seasonal space out west instead', detail: 'No loan. Short-term space for the holidays at $9,000.',
          lines: [
            { who: 'rosa', text: 'That keeps the debt off the books. We can look at it again next year.' },
            { who: 'maya', text: 'Rented space it is.' },
          ],
          meters: { cash: -9000, happy: 2 },
        },
      ],
    },
    {
      id: 'split-intro', type: 'chat', channel: '#ops · November',
      lines: [
        { who: 'glen', text: 'East warehouse can ship 600 units this week, West 500. Customers want 400 in the Northeast, 300 in the Midwest, 350 on the West Coast.' },
        { who: 'rosa', text: 'Shipping costs differ by route. My first plan costs $2,875. Can you get it to $2,700 or less without going over any capacity?' },
        { who: 'rosa', text: 'In desktop Excel I\'d hand this to Solver. Here, build the model and try a few splits.' },
      ],
    },
    {
      id: 'split', type: 'task', learn: '4.6', title: 'Split Black Friday shipments',
      task: {
        id: 'ch4-t5',
        prompt: 'In **E6**, total what the East warehouse ships, and fill to **E7**. In **B11**, work out the total shipping cost with **SUMPRODUCT**. Then change the units in **B6:D7** so every region gets its demand, no warehouse ships more than its capacity, and the cost is **$2,700 or less**.',
        book: { dynamic: true, sheets: [{ name: 'Shipping', data: ch4Ship, widths: { A: 160, B: 100, C: 100, D: 100, E: 90 }, formats: { B11: 'currency' }, editable: ['B6:D7'], answers: ['E6:E7', 'B11', 'B6:D7'] }] },
        start: 'E6',
        live: true,
        answers: [
          { cell: 'E6', solution: '=SUM(B6:D6)', require: ['SUM'] },
          { cell: 'B11', solution: '=SUMPRODUCT(B2:D3,B6:D7)', require: ['SUMPRODUCT'] },
        ],
        fill: { from: 'E6', to: 'E6:E7' },
        checks: [
          { type: 'expr', formula: '=AND(E6<=E2,E7<=E3,MIN(B6:D7)>=0)', key: 'g.shipCap', cell: 'B6:D7' },
          { type: 'expr', formula: '=AND(B8>=B9,C8>=C9,D8>=D9)', key: 'g.shipDemand', cell: 'B8:D8' },
          { type: 'expr', formula: '=B11<=2700', key: 'g.shipCost', vars: { target: '$2,700' }, cell: 'B11' },
        ],
        solve: [
          { do: 'type', cell: 'E6', text: '=SUM(B6:D6)' }, { do: 'fill', from: 'E6', to: 'E6:E7' },
          { do: 'type', cell: 'B11', text: '=SUMPRODUCT(B2:D3,B6:D7)' },
          { do: 'type', cell: 'C6', text: '200' }, { do: 'type', cell: 'D6', text: '0' }, { do: 'type', cell: 'C7', text: '100' }, { do: 'type', cell: 'D7', text: '350' },
        ],
        capture: { shipCost: 'B11' },
        hints: [
          'Build the model first: shipped per warehouse, then cost = cost per unit × units, added up over all six routes.',
          'A West Coast unit costs $7 from East but $2.50 from West. Then the Midwest is a little cheaper from East ($3) than West ($3.50).',
          'E6: =SUM(B6:D6) · B11: =SUMPRODUCT(B2:D3,B6:D7) · try East: 400, 200, 0 and West: 0, 100, 350',
        ],
      },
      success: { lines: [
        { who: 'rosa', text: '{$:shipCost}. That is the cheapest possible split; Solver finds the same plan.', if: { value: 'shipCost', lt: 2625.5 } },
        { who: 'rosa', text: '{$:shipCost}, under budget. Solver in desktop Excel finds a plan for $2,625.', if: { value: 'shipCost', gt: 2625.5 } },
        { who: 'glen', text: 'Trucks are booked.' },
      ], meters: { cash: 600, happy: 2 } },
      fail: { lines: [{ who: 'glen', text: 'If I follow this sheet, a region is short or a warehouse ships too much. Check the totals.' }] },
    },
    {
      id: 'black-friday', type: 'chat', channel: 'Black Friday',
      lines: [
        { kind: 'note', text: 'Black Friday. The doors open at 7 a.m., and website traffic triples in the first few minutes.' },
        { who: 'glen', text: 'Mug sets are still in stock at 3 p.m. The kettles we reordered three weeks ago have all arrived.' },
        { who: 'glen', text: 'The air-freighted skillets are selling well.', if: { choice: 'airfreight', is: 0 } },
        { who: 'kevin', text: 'The two-per-customer limit on skillets worked. Only one customer complained.', if: { choice: 'airfreight', is: 1 } },
        { who: 'kevin', text: 'West Coast orders now arrive in two days, and customers have noticed.', if: { choice: 'warehouse', is: 0 } },
        { who: 'maya', text: 'This was our best Black Friday so far. {name}, from today you are our Lead Analyst.' },
      ],
    },
    { id: 'review', type: 'review' },
  ],
};

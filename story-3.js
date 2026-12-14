/* Story chapter 3: Follow the Money (story-3.js). Pure data, same shape as story-1.js.
 * May to July. Level 3 skills: lookups across sheets, COUNTIFS, INDEX/MATCH, SUMIF summaries and a chart.
 * All people and companies are fictional.
 */
import { ch3Catalog, ch3Orders, ch3Shipments, ch3States } from './datasets.js';

const shipments = () => [...ch3Shipments, [], ['', '', '', '', '', '', 'Most late']];

export default {
  chapter: 3, level: 3, id: 'ch3',
  title: 'Follow the Money', month: 'May–July',
  role: 'Analyst', promotion: 'Senior Analyst',
  blurb: 'Match orders to the catalogue and build an investor dashboard.',
  skills: ['Lookups across sheets', 'IF on dates', 'COUNTIFS', 'INDEX and MATCH', 'SUMIF summaries', 'A chart for investors'],
  startMeters: { cash: 55000, happy: 76, stock: 66 },
  scenes: [
    {
      id: 'web', type: 'chat', channel: '#sales',
      lines: [
        { who: 'kevin', text: '{name}, the new web shop is live. We had ten orders on the first day.' },
        { who: 'rosa', text: 'Ten orders with SKU codes and no prices. The web shop only knows codes.' },
        { who: 'rosa', text: 'The catalogue is on the second tab. Can you price the orders before we ship?' },
      ],
    },
    {
      id: 'price', type: 'task', learn: '3.1', title: 'Price the web orders',
      task: {
        id: 'ch3-t1',
        prompt: 'In **D2**, look up each SKU\'s unit price on the **Catalog** tab (exact match). In **E2**, work out the line total (qty × unit price). Fill both down to row 11.',
        book: { sheets: [
          { name: 'Orders', data: ch3Orders, widths: { A: 100, B: 90, C: 60, D: 110, E: 120 }, formats: { 'D2:E11': 'currency' }, answers: ['D2:E11'] },
          { name: 'Catalog', data: ch3Catalog, widths: { A: 80, B: 170, C: 100, D: 190 } },
        ] },
        start: 'D2',
        answers: [
          { cell: 'D2', solution: '=VLOOKUP(B2,Catalog!$A$2:$D$9,3,FALSE)', require: ['VLOOKUP'], accept: [['XLOOKUP'], ['INDEX', 'MATCH']] },
          { cell: 'E2', solution: '=C2*D2' },
        ],
        fill: [{ from: 'D2', to: 'D2:D11' }, { from: 'E2', to: 'E2:E11' }],
        hints: [
          'Look up B2 in the first column of the catalogue and bring back the price column. It lives on another tab, so the range starts with Catalog!.',
          'Price is the 3rd column of Catalog!$A$2:$D$9. End with FALSE for an exact match, and pin the range.',
          'D2: =VLOOKUP(B2,Catalog!$A$2:$D$9,3,FALSE) · E2: =C2*D2, both filled down.',
        ],
      },
      success: { lines: [
        { who: 'glen', text: 'The packing slips match the prices.' },
        { who: 'kevin', text: 'Good. Now I can report the first day\'s revenue.' },
      ], meters: { happy: 3, cash: 400 } },
      fail: { lines: [{ who: 'glen', text: 'A $39 kettle priced at $14? I\'m not shipping that.' }], meters: { stock: -1 } },
    },
    {
      id: 'late-intro', type: 'chat', channel: 'Warehouse',
      lines: [
        { who: 'glen', text: 'Deliveries keep arriving late, and the warehouse gets the blame.' },
        { who: 'glen', kind: 'note', text: 'Delivery log: twelve deliveries since May, with the promised and received date for each.' },
        { who: 'rosa', text: '{name}, can you find out which supplier is late most often?' },
      ],
    },
    {
      id: 'late', type: 'task', learn: '3.2', title: 'Who\'s late most often?',
      task: {
        id: 'ch3-t2',
        prompt: 'In **E2**, show **Late** if the delivery was received after the promised date, otherwise **On time**. Fill down to E13. In **H2**, count each supplier\'s late deliveries and fill down to H6. Finally, in **H8**, show the name of the supplier with the most.',
        book: { sheets: [{ name: 'Deliveries', data: shipments, widths: { A: 80, B: 190, C: 100, D: 100, E: 90, G: 190, H: 130 }, answers: ['E2:E13', 'H2:H6', 'H8'] }] },
        start: 'E2',
        answers: [
          { cell: 'E2', solution: '=IF(D2>C2,"Late","On time")', require: ['IF'] },
          { cell: 'H2', solution: '=COUNTIFS($B$2:$B$13,G2,$E$2:$E$13,"Late")', require: ['COUNTIFS'] },
          { cell: 'H8', solution: '=INDEX(G2:G6,MATCH(MAX(H2:H6),H2:H6,0))', require: ['MAX'], accept: [['XLOOKUP'], ['INDEX', 'MATCH'], ['VLOOKUP']] },
        ],
        fill: [{ from: 'E2', to: 'E2:E13' }, { from: 'H2', to: 'H2:H6' }],
        hints: [
          'Late means received after promised: D2>C2. Then count by two conditions, the supplier and "Late", with COUNTIFS.',
          'For H8: MAX finds the highest count, MATCH finds where it is, INDEX returns the supplier at that position.',
          'E2: =IF(D2>C2,"Late","On time") · H2: =COUNTIFS($B$2:$B$13,G2,$E$2:$E$13,"Late") · H8: =INDEX(G2:G6,MATCH(MAX(H2:H6),H2:H6,0))',
        ],
      },
      success: { lines: [
        { who: 'glen', text: 'Larkspur Ceramics: three late deliveries out of four.' },
        { who: 'rosa', text: 'Now we have numbers to show them.' },
      ], meters: { stock: 3 } },
      fail: { lines: [{ who: 'glen', text: 'This says nobody is ever late. My log shows otherwise.' }] },
    },
    {
      id: 'supplier', type: 'decision',
      lines: [
        { who: 'rosa', text: 'Larkspur supplies all our mug sets, our best seller in winter. They were late on three of four deliveries.' },
        { who: 'glen', text: 'Fennimore Glassworks says they can make mugs too. Costs more to switch.' },
        { who: 'maya', text: 'Black Friday is in November. {name}, what do we do?' },
      ],
      options: [
        {
          label: 'Switch to Fennimore Glassworks', detail: 'About $2,400 to set up, but reliable deliveries before the holidays.',
          lines: [
            { who: 'glen', text: 'The new supplier\'s mugs arrived on time.' },
            { who: 'rosa', text: 'It costs more now, but it lowers the risk for November.' },
          ],
          meters: { cash: -2400, stock: 8 },
        },
        {
          label: 'Give Larkspur a written warning', detail: 'Keep their prices; ask for on-time delivery or a discount.',
          lines: [
            { who: 'rosa', text: 'They promised to do better and offered 3% off the next order.' },
            { who: 'glen', text: 'They have promised that before. I\'ll keep tracking their deliveries.' },
          ],
          meters: { cash: 900, stock: -3 },
        },
      ],
    },
    {
      id: 'investor', type: 'chat', channel: 'July',
      lines: [
        { who: 'maya', text: 'An investor wants to meet on Friday. They asked for sales by state.' },
        { who: 'maya', text: 'I said yes, but I don\'t know if we have that.' },
        { who: 'rosa', text: 'We can get it from the web orders. {name}, please make one table and one chart.' },
      ],
    },
    {
      id: 'states', type: 'task', learn: '3.4', title: 'Sales by state, for an investor',
      task: {
        id: 'ch3-t3',
        prompt: 'In **F2**, total the revenue for the state in E2. Fill down to F6. Then chart **E1:F6** so the investor can compare states at a glance.',
        book: { sheets: [{ name: 'States', data: ch3States, widths: { A: 100, B: 70, C: 110, E: 80, F: 120 }, formats: { 'F2:F6': 'currency' }, answers: ['F2:F6'] }] },
        start: 'F2',
        answers: [{ cell: 'F2', solution: '=SUMIF($B$2:$B$13,E2,$C$2:$C$13)', require: ['SUMIF'], accept: [['SUMIFS']] }],
        fill: { from: 'F2', to: 'F2:F6' },
        checks: [{ type: 'chart', types: ['column', 'bar'], range: 'E1:F6', why: { pie: 'g.chartPieCompare', line: 'g.chartLineCategories' } }],
        solve: [
          { do: 'type', cell: 'F2', text: '=SUMIF($B$2:$B$13,E2,$C$2:$C$13)' }, { do: 'fill', from: 'F2', to: 'F2:F6' },
          { do: 'chart', chart: 'column', range: 'E1:F6' },
        ],
        capture: { ohRev: 'F2', caRev: 'F3' },
        hints: [
          'One total per state from many orders: SUMIF. Then a chart that compares separate categories.',
          'Pin the ranges before filling down. Comparing states calls for columns or bars.',
          'F2: =SUMIF($B$2:$B$13,E2,$C$2:$C$13), fill down · select E1:F6 → Chart → Column',
        ],
      },
      success: { lines: [
        { who: 'maya', text: 'California leads with {$:caRev}, and Ohio is close behind at {$:ohRev}. The chart makes that clear.' },
        { who: 'kevin', text: 'Can I present it on Friday?' },
      ], meters: { happy: 4 } },
      fail: { lines: [{ who: 'maya', text: 'This chart doesn\'t answer the question. The investor wants to compare states.' }] },
    },
    {
      id: 'friday', type: 'chat', channel: 'Friday',
      lines: [
        { who: 'maya', text: 'The investor said our numbers were well organised for a company our size.' },
        { who: 'rosa', text: 'Correct prices and a clear chart made the difference.' },
        { who: 'glen', text: 'Mugs are on time now.', if: { choice: 'supplier', is: 0 } },
        { who: 'glen', text: 'Larkspur was on time this week. I\'ll keep checking.', if: { choice: 'supplier', is: 1 } },
        { who: 'maya', text: '{name}, from today you are our Senior Analyst. Next, we plan for Black Friday.' },
      ],
    },
    { id: 'review', type: 'review' },
  ],
};

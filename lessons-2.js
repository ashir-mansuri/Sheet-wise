/* Level 2: Everyday business (lessons-2.js). Pure data, same shape as lessons-1.js.
 * Version tags, checked against Microsoft's function pages:
 *   IF, AND, OR, NOT, COUNTIF(S), SUMIF(S), AVERAGEIF(S), the text and date functions used here, ROUND family,
 *   IFERROR, IFNA, Tables, data validation and conditional formatting: all versions.
 *   IFS, CONCAT and TEXTJOIN: Excel 2019 and later (and Excel for the web), so those lessons are tagged 2019+.
 * Real Excel lab: 2.7 (data validation and conditional formatting), which work in Excel for the web.
 */
import { stockCheck, salesLedger, customerList, invoiceDates, taxPrices, cartons, ordersTable, statusOrders, errorReport, capInvoice, capRegister } from './datasets.js';

const sheet = (name, data, extra = {}) => ({ sheets: [{ name, data, ...extra }] });
const fills = (col, from, to, f) => { const out = {}; for (let r = from; r <= to; r++) out[`${col}${r}`] = f(r); return out; };

export default {
  level: 2,
  title: 'Everyday business',
  tier: 'Lower intermediate',
  blurb: 'Decisions, conditional totals, text, dates, rounding, Tables and error handling.',
  placement: [
    { q: 'Which formula shows "Reorder" when B2 is below C2, and "OK" otherwise?', options: ['=IF(B2<C2,"Reorder","OK")', '=IF("Reorder",B2<C2,"OK")', '=B2<C2,"Reorder","OK"', '=IF(B2<C2,Reorder,OK)'], answer: 0 },
    { q: 'Which formula adds up column F only for rows where column B is "{city:0}"?', options: ['=SUM(F:F,"{city:0}")', '=SUMIF(B:B,"{city:0}",F:F)', '=COUNTIF(B:B,"{city:0}")', '=SUMIF(F:F,B:B,"{city:0}")'], answer: 1 },
    { q: '50 items, 12 per carton. Which formula gives the number of cartons needed?', options: ['=ROUND(50/12,0)', '=INT(50/12)', '=ROUNDUP(50/12,0)', '=MOD(50,12)'], answer: 2 },
  ],
  lessons: [
    /* ------------------------------------------------------------------ 2.1 */
    {
      id: '2.1', title: 'Decisions with IF', version: '2019', minutes: 12, star: true,
      hook: { question: 'Which products need reordering, and which need it urgently?', context: 'Eight products, a reorder point for each, and suppliers who take weeks. An IF formula can make the call for each row.' },
      concept: {
        title: 'IF asks a yes-or-no question and gives one of two answers',
        points: [
          '**=IF(test, value if true, value if false)**. The test is a comparison: **B2<C2**, **D2>=14**, **A2="Paid"**.',
          'Text answers go in "quotes". Numbers and cell references don\'t.',
          '**AND(…)** is true only when every test is true. **OR(…)** when at least one is. **NOT(…)** flips true and false.',
          'More than two outcomes? Put an IF inside an IF, or use **IFS** (Excel 2019 and later): test, answer, test, answer…',
        ],
        diagram: { type: 'anatomy', formula: '=IF(B2<C2,"Reorder","OK")', parts: [['B2<C2', 'The test: is stock below the reorder point?'], ['"Reorder"', 'Shown when the test is TRUE'], ['"OK"', 'Shown when it is FALSE']], result: 'Reorder' },
      },
      watch: {
        book: sheet('Stock', stockCheck, { widths: { A: 170, D: 130, E: 100, F: 100 } }),
        script: [
          { do: 'select', cell: 'E2' }, { do: 'say', text: 'Is the kettle below its reorder point? 34 is below 40…' },
          { do: 'type', cell: 'E2', text: '=IF(B2<C2,"Reorder","OK")' },
          { do: 'say', text: '…so IF answers "Reorder". Fill it down for every product.' },
          { do: 'fill', from: 'E2', to: 'E2:E9' },
          { do: 'evaluate', cell: 'E4' },
          { do: 'say', text: 'For the cutting board, 58<30 is FALSE, so it shows "OK".' },
        ],
      },
      guided: {
        id: '2.1-g',
        prompt: 'In **E2**, show **Reorder** when units (B) are below the reorder point (C), otherwise **OK**. Fill it down to E9.',
        book: sheet('Stock', stockCheck, { widths: { A: 170, D: 130, E: 100, F: 100 }, answers: ['E2:E9'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=IF(B2<C2,"Reorder","OK")', require: ['IF'] }],
        fill: { from: 'E2', to: 'E2:E9' },
        hints: [
          'The question is "is B2 less than C2?". That is the test inside IF.',
          'Text answers need quotes: "Reorder" and "OK".',
          'E2: =IF(B2<C2,"Reorder","OK"), then fill down to E9.',
        ],
      },
      challenge: {
        id: '2.1-c',
        prompt: 'Some suppliers are slow. In **F2**, show **Rush** when stock is below the reorder point **and** the lead time (D) is over 14 days, **Reorder** when it is only below the reorder point, and **OK** otherwise. Fill down to F9.',
        book: sheet('Stock', stockCheck, { widths: { A: 170, D: 130, E: 100, F: 100 }, formulas: fills('E', 2, 9, (r) => `=IF(B${r}<C${r},"Reorder","OK")`), answers: ['F2:F9'] }),
        start: 'F2',
        answers: [{ cell: 'F2', solution: '=IF(AND(B2<C2,D2>14),"Rush",IF(B2<C2,"Reorder","OK"))', require: ['AND'] }],
        fill: { from: 'F2', to: 'F2:F9' },
        hints: [
          'Check the most urgent case first: both things true at once. That is a job for AND.',
          'If it isn\'t Rush, you still need a second question: is it below the reorder point at all? Put another IF in the "false" slot, or use IFS.',
          'F2: =IF(AND(B2<C2,D2>14),"Rush",IF(B2<C2,"__","__"))',
        ],
      },
      quiz: [
        { q: 'B2 is 12 and C2 is 25. What does =IF(B2>=C2,"Fine","Low") show?', options: ['Fine', 'Low', 'TRUE', '#VALUE!'], answer: 1, why: '12>=25 is FALSE, so IF returns the second answer.' },
        { q: 'Which test is TRUE only when both A2 is "Paid" and B2 is over 100?', options: ['OR(A2="Paid",B2>100)', 'AND(A2="Paid",B2>100)', 'NOT(A2="Paid")', 'A2="Paid"+B2>100'], answer: 1, why: 'AND needs every test to be TRUE. OR needs just one.' },
        { spot: true, q: 'A sheet shows **#NAME?** for =IF(B2<C2,Reorder,OK). What is wrong?', options: ['IF can\'t compare cells', 'The text answers need quotes: "Reorder" and "OK"', 'It needs AND', 'B2 needs a $'], answer: 1, why: 'Without quotes, the spreadsheet looks for something called Reorder and can\'t find it.' },
      ],
      recap: {
        formula: '=IF(B2<C2,"Reorder","OK")', formulaNote: 'Several outcomes: =IFS(test1,"A",test2,"B",TRUE,"C") in Excel 2019+.',
        shortcut: { win: 'Ctrl+D', mac: 'Cmd+D', what: 'Fill the selection down from the top cell' },
        mistake: 'Forgetting the quotes around text answers.',
      },
    },

    /* ------------------------------------------------------------------ 2.2 */
    {
      id: '2.2', title: 'Counting and summing with conditions', version: 'all', minutes: 13, star: true,
      hook: { question: 'How much did each city sell this month?', context: 'Sixteen sales in a ledger. A manager wants one number per city, without sorting, filtering or a calculator.' },
      concept: {
        title: 'COUNTIF, SUMIF and AVERAGEIF only look at the rows that match',
        points: [
          '**=COUNTIF(range, criteria)** counts matching cells. **=SUMIF(range, criteria, sum_range)** adds the matching rows of another column.',
          'Criteria can be a value, a cell, or a comparison in quotes: **">=10"**, **"<>Paid"**. Wildcards: **"*kettle*"**.',
          'Two or more conditions? Use **COUNTIFS**, **SUMIFS** or **AVERAGEIFS**. In SUMIFS the sum range comes first.',
          'Every range in one formula must be the same size, and pinned with $ before you fill down.',
        ],
        diagram: { type: 'anatomy', formula: '=SUMIF($B$2:$B$17,H2,$F$2:$F$17)', parts: [['$B$2:$B$17', 'Where to look: the City column'], ['H2', 'What to match: this row\'s city'], ['$F$2:$F$17', 'What to add up: Revenue']], result: 'one total per city' },
      },
      watch: {
        book: sheet('Ledger', salesLedger, { widths: { B: 110, C: 120, D: 160, F: 110, H: 110, J: 120, K: 160 } }),
        script: [
          { do: 'select', cell: 'I2' }, { do: 'say', text: 'How many sales came from {city:0}? COUNTIF counts the matches.' },
          { do: 'type', cell: 'I2', text: '=COUNTIF($B$2:$B$17,H2)' },
          { do: 'fill', from: 'I2', to: 'I2:I5' },
          { do: 'say', text: 'SUMIF adds up revenue, but only on the matching rows.' },
          { do: 'type', cell: 'J2', text: '=SUMIF($B$2:$B$17,H2,$F$2:$F$17)' },
          { do: 'format', range: 'J2', format: 'currency' },
          { do: 'evaluate', cell: 'J2' },
        ],
      },
      guided: {
        id: '2.2-g',
        prompt: 'In **J2**, add up the revenue for the city in H2 with **SUMIF**. Fill it down to J5.',
        book: sheet('Ledger', salesLedger, { widths: { B: 110, C: 120, D: 160, F: 110, H: 110, J: 120, K: 160 }, formulas: fills('I', 2, 5, (r) => `=COUNTIF($B$2:$B$17,H${r})`), formats: { 'J2:K5': 'currency' }, answers: ['J2:J5'] }),
        start: 'J2',
        answers: [{ cell: 'J2', solution: '=SUMIF($B$2:$B$17,H2,$F$2:$F$17)', require: ['SUMIF'], accept: [['SUMIFS']] }],
        fill: { from: 'J2', to: 'J2:J5' },
        hints: [
          'SUMIF needs three things: where to look (City), what to match (H2) and what to add (Revenue).',
          'Pin both column ranges with $ so they stay put when you fill down. Leave H2 relative.',
          'J2: =SUMIF($B$2:$B$17,H2,$__$2:$__$17)',
        ],
      },
      challenge: {
        id: '2.2-c',
        prompt: 'Big orders matter. In **K2**, add up the city\'s revenue from sales of **10 units or more** only. Fill down to K5.',
        book: sheet('Ledger', salesLedger, {
          widths: { B: 110, C: 120, D: 160, F: 110, H: 110, J: 120, K: 160 },
          formulas: { ...fills('I', 2, 5, (r) => `=COUNTIF($B$2:$B$17,H${r})`), ...fills('J', 2, 5, (r) => `=SUMIF($B$2:$B$17,H${r},$F$2:$F$17)`) },
          formats: { 'J2:K5': 'currency' }, answers: ['K2:K5'],
        }),
        start: 'K2',
        answers: [{ cell: 'K2', solution: '=SUMIFS($F$2:$F$17,$B$2:$B$17,H2,$E$2:$E$17,">=10")', require: ['SUMIFS'] }],
        fill: { from: 'K2', to: 'K2:K5' },
        hints: [
          'There are two conditions (the city, and units of 10 or more), so you need SUMIFS.',
          'In SUMIFS the column to add comes first, then pairs of range and criteria. Comparisons go in quotes: ">=10".',
          'K2: =SUMIFS($F$2:$F$17,$B$2:$B$17,H2,$E$2:$E$17,"__")',
        ],
      },
      quiz: [
        { q: 'Which formula counts the orders in B2:B20 with a value over 500?', options: ['=COUNT(B2:B20>500)', '=COUNTIF(B2:B20,">500")', '=COUNTIF(">500",B2:B20)', '=SUMIF(B2:B20,">500")'], answer: 1, why: 'Range first, then the criteria in quotes.' },
        { q: 'In =SUMIFS(D2:D50, B2:B50, "East", C2:C50, "Pending"), which range is added up?', options: ['B2:B50', 'C2:C50', 'D2:D50', 'All three'], answer: 2, why: 'SUMIFS always starts with the sum range. SUMIF puts it last, which is easy to mix up.' },
        { spot: true, q: '**=SUMIFS(F2:F17,B2:B16,"Austin")** shows #VALUE!. Why?', options: ['Austin needs no quotes', 'The ranges are different sizes: F2:F17 is 16 rows, B2:B16 is 15', 'SUMIFS needs two conditions', 'F2 must be absolute'], answer: 1, why: 'Every range in SUMIFS must have the same number of rows and columns.' },
      ],
      recap: {
        formula: '=SUMIFS($F$2:$F$17,$B$2:$B$17,H2,$E$2:$E$17,">=10")', formulaNote: 'One condition: =SUMIF(range,criteria,sum_range). Counting: COUNTIF / COUNTIFS.',
        shortcut: { win: 'F4', mac: 'Cmd+T', what: 'Pin each range with $ while you type it' },
        mistake: 'Ranges of different sizes in SUMIFS, or ranges that slide when filled down.',
      },
    },

    /* ------------------------------------------------------------------ 2.3 */
    {
      id: '2.3', title: 'Cleaning and joining text', version: '2019', minutes: 13,
      hook: { question: 'Two systems, two spellings of every customer. Can we make one clean list?', context: 'Extra spaces, all-capital names and codes joined to other text. Text functions fix these, and they also fix new rows as they arrive.' },
      concept: {
        title: 'Text functions cut, clean and join text',
        points: [
          '**TRIM** removes extra spaces. **UPPER**, **LOWER** and **PROPER** change capitals. **LEN** counts characters.',
          '**LEFT(text,n)**, **RIGHT(text,n)** and **MID(text,start,n)** cut pieces out. **FIND** and **SEARCH** tell you where something is.',
          '**SUBSTITUTE** swaps one piece of text for another. **&** joins: =A2&" "&B2. **CONCAT** and **TEXTJOIN** join ranges (Excel 2019 and later).',
          '**TEXT(value, format)** turns a number or date into text, e.g. =TEXT(E2,"mmm yyyy"). Use it only for labels, because text can\'t be added up.',
        ],
        diagram: { type: 'transform', rows: [['"  {person:0}  "', '=PROPER(TRIM(A2))', '{person:0}'], ['"nw-1042"', '=UPPER(LEFT(B2,2))', 'NW'], ['"Pending"', '="SO-"&"1042"', 'SO-1042']] },
      },
      watch: {
        book: sheet('Customers', customerList, { widths: { A: 210, B: 100, C: 170, D: 110, E: 110, F: 200 } }),
        script: [
          { do: 'select', cell: 'A2' }, { do: 'say', text: 'Spaces at both ends, two in the middle, all lower case.' },
          { do: 'type', cell: 'C2', text: '=TRIM(A2)' }, { do: 'say', text: 'TRIM keeps single spaces between words only.' },
          { do: 'type', cell: 'C2', text: '=PROPER(TRIM(A2))' }, { do: 'say', text: 'PROPER gives each word a capital. Functions can sit inside each other.' },
          { do: 'type', cell: 'D2', text: '=UPPER(LEFT(B2,2))' }, { do: 'say', text: 'LEFT takes the first two letters of the account; UPPER capitalises them.' },
          { do: 'type', cell: 'F2', text: '=C2&" ("&D2&")"' }, { do: 'say', text: '& joins text. Spaces and brackets go in quotes.' },
        ],
      },
      guided: {
        id: '2.3-g',
        prompt: 'In **C2**, clean the raw name: remove the extra spaces and give each word a capital. Fill down to C9.',
        book: sheet('Customers', customerList, { widths: { A: 210, B: 100, C: 170, D: 110, E: 110, F: 200 }, answers: ['C2:C9'] }),
        start: 'C2',
        answers: [{ cell: 'C2', solution: '=PROPER(TRIM(A2))', require: ['TRIM', 'PROPER'] }],
        fill: { from: 'C2', to: 'C2:C9' },
        hints: [
          'Two jobs: remove extra spaces, then fix the capitals. One function each.',
          'TRIM cleans spaces; PROPER capitalises each word. Put one inside the other.',
          'C2: =PROPER(TRIM(__))',
        ],
      },
      challenge: {
        id: '2.3-c',
        prompt: 'In **D2**, show the region code: the first two letters of the account, in capitals (nw-1042 → **NW**). In **F2**, build a label like **{person:0} (NW)** from C2 and D2. Fill both down to row 9.',
        book: sheet('Customers', customerList, { widths: { A: 210, B: 100, C: 170, D: 110, E: 110, F: 200 }, formulas: fills('C', 2, 9, (r) => `=PROPER(TRIM(A${r}))`), answers: ['D2:D9', 'F2:F9'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=UPPER(LEFT(B2,2))', require: ['LEFT'] }, { cell: 'F2', solution: '=C2&" ("&D2&")"' }],
        fill: [{ from: 'D2', to: 'D2:D9' }, { from: 'F2', to: 'F2:F9' }],
        hints: [
          'LEFT(text, how many) takes characters from the start. Wrap it in UPPER for capitals.',
          'For the label, join C2, a space and bracket, D2 and a closing bracket with &. Each piece of typed text goes in quotes.',
          'D2: =UPPER(LEFT(B2,2))   F2: =C2&" ("&__&")"',
        ],
      },
      quiz: [
        { q: 'What does =MID("SO-2026-117",4,4) return?', options: ['SO-2', '2026', '-202', '117'], answer: 1, why: 'Start at character 4 and take 4 characters: 2026.' },
        { q: 'A2 is "Ada" and B2 is "Lin". Which formula gives "Ada Lin"?', options: ['=A2+B2', '=A2&B2', '=A2&" "&B2', '=CONCAT(A2:B2)'], answer: 2, why: 'Join with &, and put the space in quotes. CONCAT(A2:B2) gives "AdaLin" with no space.' },
        { spot: true, q: 'Someone writes =TEXT(B2,"0.00") for every price, then **=SUM** of that column shows 0. Why?', options: ['SUM is broken', 'TEXT turns numbers into text, and SUM ignores text', 'The format should be "#,##0"', 'B2 needs a $'], answer: 1, why: 'Keep the numbers as numbers and change the format instead. Use TEXT only for labels.' },
      ],
      recap: {
        formula: '=PROPER(TRIM(A2))', formulaNote: 'Pieces: LEFT / RIGHT / MID. Joining: =C2&" ("&D2&")".',
        shortcut: { win: 'Ctrl+E', mac: 'Ctrl+E', what: 'Flash Fill (in Excel, from an example you type)' },
        mistake: 'Turning numbers into text with TEXT, so they can\'t be added up any more.',
      },
    },

    /* ------------------------------------------------------------------ 2.4 */
    {
      id: '2.4', title: 'Working with dates', version: 'all', minutes: 12,
      hook: { question: 'When is each invoice due, and how many working days is that?', context: 'Payment terms, due dates and month ends. Dates are stored as numbers, so a few functions cover all of it.' },
      concept: {
        title: 'Date functions take dates apart, move them and count between them',
        points: [
          '**TODAY()** is today\'s date and updates every day. **YEAR**, **MONTH** and **DAY** take a date apart.',
          'Add days with **+**: =B2+30 is 30 days later. Add months with **EDATE(date, months)**. **EOMONTH(date, 0)** is the last day of that month.',
          '**NETWORKDAYS(start, end)** counts Monday to Friday between two dates, both ends included. **WEEKDAY** gives the day of the week as a number.',
          '**DATEDIF(start, end, "m")** counts whole months ("y" years, "d" days). Excel doesn\'t suggest it as you type, but it works in every version.',
        ],
        diagram: { type: 'transform', rows: [['{date:2026-03-05}', '=B2+30', '{date:2026-04-04}'], ['{date:2026-03-05}', '=EDATE(B2,1)', '{date:2026-04-05}'], ['{date:2026-03-05}', '=EOMONTH(B2,0)', '{date:2026-03-31}']] },
      },
      watch: {
        book: sheet('Invoices', invoiceDates, { widths: { B: 110, C: 110, D: 110, E: 120, F: 110 }, formats: { 'D2:D9': 'date', 'F2:F9': 'date' } }),
        script: [
          { do: 'select', cell: 'D2' }, { do: 'say', text: 'Due date = issue date + payment terms.' },
          { do: 'type', cell: 'D2', text: '=B2+C2' },
          { do: 'say', text: 'EOMONTH finds the last day of a month, which is useful for month-end payment runs.' },
          { do: 'type', cell: 'F2', text: '=EOMONTH(B2,0)' },
          { do: 'type', cell: 'E2', text: '=NETWORKDAYS(B2,D2)' },
          { do: 'say', text: 'NETWORKDAYS skips weekends: 30 days, but only 22 working days.' },
        ],
      },
      guided: {
        id: '2.4-g',
        prompt: 'In **D2**, work out each invoice\'s due date: issue date + payment terms. Fill down to D9.',
        book: sheet('Invoices', invoiceDates, { widths: { B: 110, C: 110, D: 110, E: 120, F: 110 }, formats: { 'D2:D9': 'date', 'F2:F9': 'date' }, answers: ['D2:D9'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=B2+C2' }],
        fill: { from: 'D2', to: 'D2:D9' },
        hints: ['Dates are numbers of days, so you can add days to them.', 'Add the terms (C) to the issue date (B).', 'D2: =B2+C2, then fill down.'],
      },
      challenge: {
        id: '2.4-c',
        prompt: 'Finance pays on working days and in month-end batches. In **E2**, count the **working days** from issue to due date. In **F2**, show the **last day of the month the invoice is due**. Fill both down to row 9.',
        book: sheet('Invoices', invoiceDates, { widths: { B: 110, C: 110, D: 110, E: 120, F: 110 }, formulas: fills('D', 2, 9, (r) => `=B${r}+C${r}`), formats: { 'D2:D9': 'date', 'F2:F9': 'date' }, answers: ['E2:F9'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=NETWORKDAYS(B2,D2)', require: ['NETWORKDAYS'] }, { cell: 'F2', solution: '=EOMONTH(D2,0)', require: ['EOMONTH'] }],
        fill: [{ from: 'E2', to: 'E2:E9' }, { from: 'F2', to: 'F2:F9' }],
        hints: [
          'One function counts Monday-to-Friday days between two dates. Another jumps to a month end.',
          'NETWORKDAYS(start, end). In EOMONTH(date, 0), the 0 means "this month".',
          'E2: =NETWORKDAYS(B2,D2)   F2: =EOMONTH(__,0)',
        ],
      },
      quiz: [
        { q: 'What does =EDATE({date:2026-01-31},1) return?', options: ['{date:2026-03-03}', '{date:2026-02-28}', '{date:2026-03-02}', '#VALUE!'], answer: 1, why: 'EDATE moves by whole months and stops at the last day when the month is shorter.' },
        { q: 'Which function counts working days (Monday to Friday)?', options: ['DAYS', 'WORKDAY', 'NETWORKDAYS', 'WEEKDAY'], answer: 2, why: 'NETWORKDAYS counts them. WORKDAY goes the other way: a date so many working days later.' },
        { spot: true, q: 'The due date column shows **46118** instead of a date. What happened?', options: ['The formula is wrong', 'The result is right, but the cell has a number format. Give it a date format', 'You must use DATE()', 'Dates can\'t be added'], answer: 1, why: 'A date is a number underneath. Change the format and {num:46118} shows as a date.' },
      ],
      recap: {
        formula: '=EOMONTH(D2,0)', formulaNote: 'Due date: =B2+C2 · working days: =NETWORKDAYS(B2,D2)',
        shortcut: { win: 'Ctrl+;', mac: 'Ctrl+;', what: 'Type today\'s date (it stays fixed; TODAY() changes every day)' },
        mistake: 'Using TODAY() where you need a fixed date: it changes every day.',
      },
    },

    /* ------------------------------------------------------------------ 2.5 */
    {
      id: '2.5', title: 'Rounding and remainders', version: 'all', minutes: 10,
      hook: { question: 'Why doesn\'t the invoice total match the lines?', context: 'Tax makes prices with long decimals. A format only hides the extra decimals, so the totals don\'t add up. ROUND changes the number itself.' },
      concept: {
        title: 'ROUND changes the number; a format only changes the look',
        points: [
          '**ROUND(number, digits)** rounds normally. **ROUNDUP** always goes up, **ROUNDDOWN** always down.',
          'Digits: 2 for cents, 0 for whole numbers, −1 for tens, −3 for thousands.',
          '**INT** drops everything after the decimal point (for positive numbers).',
          '**MOD(a, b)** is the remainder of a ÷ b: =MOD(50,12) is 2. Great for cartons, shifts and "every 3rd row".',
        ],
        diagram: { type: 'transform', rows: [['41.7193', '=ROUND(A2,2)', '41.72'], ['41.7193', '=ROUNDDOWN(A2,0)', '41'], ['50 ÷ 12', '=ROUNDUP(50/12,0)', '5 cartons'], ['50 ÷ 12', '=MOD(50,12)', '2 left over']] },
      },
      watch: {
        book: sheet('Prices', taxPrices, { widths: { A: 170, B: 110, C: 150, F: 100 }, formats: { 'C2:C9': { type: 'currency', decimals: 4 } } }),
        script: [
          { do: 'type', cell: 'C2', text: '=B2*(1+$G$1)' },
          { do: 'say', text: 'Price with {taxl} has more decimals than money can have.' },
          { do: 'type', cell: 'C2', text: '=ROUND(B2*(1+$G$1),2)' },
          { do: 'say', text: 'ROUND to 2 places: now the number itself is a real price.' },
          { do: 'format', range: 'C2', format: 'currency' },
        ],
      },
      guided: {
        id: '2.5-g',
        prompt: 'In **C2**, work out the price with {taxl}, price × (1 + the rate in G1), **rounded to 2 decimal places**. Fill down to C9.',
        book: sheet('Prices', taxPrices, { widths: { A: 170, B: 110, C: 150, F: 100 }, formats: { 'C2:C9': 'currency' }, answers: ['C2:C9'] }),
        start: 'C2',
        answers: [{ cell: 'C2', solution: '=ROUND(B2*(1+$G$1),2)', require: ['ROUND'] }],
        fill: { from: 'C2', to: 'C2:C9' },
        hints: ['First build the price with tax, then wrap the whole thing in ROUND.', 'ROUND(number, 2). Pin the rate: $G$1.', 'C2: =ROUND(B2*(1+$G$1),__)'],
      },
      challenge: {
        id: '2.5-c',
        prompt: 'Products ship in cartons. In **D2**, how many cartons does each order need (a part-full carton still counts)? In **E2**, how many loose units go in that last carton? Fill both down to row 9.',
        book: sheet('Cartons', cartons, { widths: { A: 170, B: 120, C: 100, D: 130, E: 110 }, answers: ['D2:E9'] }),
        start: 'D2',
        answers: [{ cell: 'D2', solution: '=ROUNDUP(B2/C2,0)', require: ['ROUNDUP'] }, { cell: 'E2', solution: '=MOD(B2,C2)', require: ['MOD'] }],
        fill: [{ from: 'D2', to: 'D2:D9' }, { from: 'E2', to: 'E2:E9' }],
        hints: [
          '50 kettles at 12 per carton is 4.17 cartons. You can\'t ship 0.17 of a carton, so round up.',
          'ROUNDUP(B2/C2, 0) for whole cartons. The leftover units are the remainder: MOD.',
          'D2: =ROUNDUP(B2/C2,0)   E2: =MOD(__,__)',
        ],
      },
      quiz: [
        { q: 'What does =ROUND(1234.567,-2) return?', options: ['1234.57', '1200', '1235', '1230'], answer: 1, why: 'Negative digits round to the left of the decimal point: −2 means hundreds.' },
        { q: 'What does =MOD(17,5) return?', options: ['3.4', '3', '2', '5'], answer: 2, why: '17 ÷ 5 is 3 remainder 2. MOD returns the remainder.' },
        { spot: true, q: 'Line totals are formatted with 2 decimals and look right, but the invoice total is off by {money:0.01}. Why?', options: ['SUM can\'t add money', 'The format hides extra decimals; the real values still have them', 'The total needs ROUNDUP', 'Currency format is wrong'], answer: 1, why: 'Round the values themselves with ROUND, then the visible lines and the total agree.' },
      ],
      recap: {
        formula: '=ROUND(B2*(1+$G$1),2)', formulaNote: 'Cartons: =ROUNDUP(B2/C2,0) · leftovers: =MOD(B2,C2)',
        shortcut: { win: 'Ctrl+Shift+1', mac: 'Cmd+Shift+1', what: 'Number format with 2 decimals (looks only)' },
        mistake: 'Hiding decimals with a format and expecting the totals to change.',
      },
    },

    /* ------------------------------------------------------------------ 2.6 */
    {
      id: '2.6', title: 'Excel Tables and structured references', version: 'all', minutes: 11,
      hook: { question: 'What if the formulas knew about new rows by themselves?', context: 'A Table turns a block of data into one object, with banded rows, filters, and formulas that use column names.' },
      concept: {
        title: 'A Table grows with its data, and its formulas name columns',
        points: [
          'Click inside your data and press **Ctrl+T** (Mac: Cmd+T). The first row becomes the headers.',
          'Inside the table, **[@Qty]** means "Qty on this row". Type a formula once and the whole column fills: a calculated column.',
          'Outside it, **Table1[Total]** means the whole Total column, so =SUM(Table1[Total]) keeps working as rows are added.',
          'Type in the row just below the table and it grows to include it, formulas and all.',
        ],
        diagram: { type: 'anatomy', formula: '=[@Qty]*[@Price]', parts: [['[@Qty]', 'Qty, on this row of the table'], ['[@Price]', 'Price, on this row'], ['=', 'Typed once, filled down the whole column']], result: 'a calculated column' },
      },
      watch: {
        book: sheet('Orders', ordersTable, { widths: { B: 170, D: 110, E: 120, G: 110, H: 120 } }),
        script: [
          { do: 'select', cell: 'B4' }, { do: 'say', text: 'Click anywhere in the data, then Ctrl+T.' },
          { do: 'table', range: 'A1:E11' },
          { do: 'say', text: 'Headers, banded rows and filter buttons. It is now called Table1.' },
          { do: 'type', cell: 'E2', text: '=[@Qty]*[@Price]' },
          { do: 'say', text: 'One formula, and the whole column fills automatically.' },
          { do: 'format', range: 'E2:E11', format: 'currency' },
          { do: 'type', cell: 'H1', text: '=SUM(Table1[Total])' },
          { do: 'say', text: 'Outside the table, name the column. No ranges to update when rows are added.' },
        ],
      },
      guided: {
        id: '2.6-g',
        prompt: 'Turn the orders into a **Table**: click inside the data and press **Ctrl+T** (Mac: Cmd+T), or use the Table button.',
        book: sheet('Orders', ordersTable, { widths: { B: 170, D: 110, E: 120, G: 110, H: 120 } }),
        start: 'B3',
        checks: [{ type: 'table', range: 'A1:E11' }],
        solve: [{ do: 'table', range: 'A1:E11' }],
        hints: ['Click any cell inside the orders first.', 'Then press Ctrl+T (Cmd+T on a Mac), or the Table button in the toolbar.', 'Click B3 → Ctrl+T'],
      },
      challenge: {
        id: '2.6-c',
        prompt: 'In **E2**, write the line total as **[@Qty]*[@Price]**. If you click C2 and D2 while typing, the references are filled in for you. Then in **H1**, total the whole Total column with **SUM** and the table\'s column name.',
        book: { sheets: [{ name: 'Orders', data: (R) => [...ordersTable(R).map((r, i) => (i === 0 ? [...r, '', 'Total sales'] : r))], widths: { B: 170, D: 110, E: 120, G: 110, H: 120 }, tables: [{ range: 'A1:E11', name: 'Table1' }], formats: { 'E2:E11': 'currency', H1: 'currency' }, answers: ['E2:E11', 'H1'] }] },
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=[@Qty]*[@Price]', struct: true }, { cell: 'H1', solution: '=SUM(Table1[Total])', require: ['SUM'], struct: true }],
        fill: { from: 'E2', to: 'E2:E11' },
        hints: [
          'In a table, a formula refers to columns by name. [@Qty] means Qty on this row.',
          'Type =, tap C2, type *, tap D2 and press Enter. The whole column fills itself.',
          'E2: =[@Qty]*[@Price]   H1: =SUM(Table1[__])',
        ],
      },
      quiz: [
        { q: 'Inside a table, what does [@Price] mean?', options: ['The whole Price column', 'Price on the same row', 'The first price', 'The Price header'], answer: 1, why: '@ means "this row". Table1[Price] without @ is the whole column.' },
        { q: 'You type a new order in the row just below a table. What happens?', options: ['Nothing', 'The table grows to include it, calculated columns too', 'An error', 'The row is deleted'], answer: 1, why: 'Tables expand automatically, so totals using Table1[Total] include the new row.' },
        { spot: true, q: 'A summary uses **=SUM(E2:E11)** on a table. Next month, rows 12–20 are added, but the total doesn\'t change. What would have prevented this?', options: ['Using SUMIF', 'Using =SUM(Table1[Total]), which grows with the table', 'Sorting the table', 'Making E2 absolute'], answer: 1, why: 'A fixed range stays fixed. A structured reference follows the table.' },
      ],
      recap: {
        formula: '=SUM(Table1[Total])', formulaNote: 'Calculated column: =[@Qty]*[@Price]',
        shortcut: { win: 'Ctrl+T', mac: 'Cmd+T', what: 'Create a Table' },
        mistake: 'Fixed ranges like E2:E11 that miss rows added later.',
      },
    },

    /* ------------------------------------------------------------------ 2.7 */
    {
      id: '2.7', title: 'Drop-downs and highlight rules', version: 'all', minutes: 14,
      hook: { question: 'How do we stop people typing "pendng", and how do we highlight big orders?', context: 'Data validation limits what can be typed. Conditional formatting colours cells by rule. Both are set up in Excel itself, so this lesson ends with a lab.' },
      concept: {
        title: 'Validation guards the input; conditional formatting reacts to it',
        points: [
          '**Data validation** (Data → Data Validation → List) turns a cell into a drop-down: Pending, Shipped, Delivered. Anything else is refused.',
          '**Conditional formatting** (Home → Conditional Formatting) colours a cell when a rule is true, such as "greater than {money:1000}".',
          'Every highlight rule is a TRUE/FALSE test, the same kind of test you write inside IF.',
          'Both work in Excel for the web and desktop Excel. Your drop-down list can come from typed items or a range of cells.',
        ],
        diagram: 'dv-cf',
      },
      watch: {
        book: sheet('Orders', statusOrders, { widths: { B: 150, C: 100, D: 110, F: 190 } }),
        script: [
          { do: 'select', cell: 'E2' }, { do: 'say', text: 'A highlight rule is a TRUE/FALSE test. Here is the same test as a formula.' },
          { do: 'type', cell: 'E2', text: '=D2>{m:1000}' },
          { do: 'fill', from: 'E2', to: 'E2:E15' },
          { do: 'say', text: 'TRUE rows are the ones a "greater than" rule would colour.' },
          { do: 'type', cell: 'G1', text: '=COUNTIF(D2:D15,">{m:1000}")' },
          { do: 'say', text: 'COUNTIF uses the same test to count them.' },
        ],
      },
      guided: {
        id: '2.7-g',
        prompt: 'Write the highlight test as a formula. In **E2**, show TRUE when the order is **Pending** and worth **more than {money:1000}**. Fill down to E15.',
        book: sheet('Orders', (R) => statusOrders(R).map((r, i) => (i === 0 ? [...r.slice(0, 4), 'Urgent?', ...r.slice(5)] : r)), { widths: { B: 150, C: 100, D: 110, F: 190 }, answers: ['E2:E15'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=AND(C2="Pending",D2>{m:1000})', require: ['AND'] }],
        fill: { from: 'E2', to: 'E2:E15' },
        hints: ['Two tests that must both be true: that is AND.', 'Text tests need quotes: C2="Pending". Numbers don\'t: D2>{m:1000}.', 'E2: =AND(C2="Pending",D2>__)'],
      },
      challenge: {
        id: '2.7-c',
        prompt: 'In **G1**, count how many orders are worth **more than {money:1000}**.',
        book: sheet('Orders', statusOrders, { widths: { B: 150, C: 100, D: 110, F: 190 }, answers: ['G1'] }),
        start: 'G1',
        answers: [{ cell: 'G1', solution: '=COUNTIF(D2:D15,">{m:1000}")', require: ['COUNTIF'], accept: [['COUNTIFS']] }],
        hints: ['COUNTIF counts cells that pass a test.', 'The test goes in quotes: ">{m:1000}".', 'G1: =COUNTIF(D2:D15,"__")'],
      },
      lab: {
        id: '2.7-lab', where: 'web', title: 'Add a drop-down and a highlight rule',
        intro: 'Data validation and conditional formatting aren\'t in this practice grid, so you\'ll do them in real Excel. Both work in the free Excel for the web.',
        steps: [
          'Download the starter file and open it in Excel (Excel for the web: upload it to OneDrive, then open it).',
          'Select **C2:C15**. Go to **Data → Data Validation**, choose **List**, and type the source **Pending,Shipped,Delivered**.',
          'Select **D2:D15**. Go to **Home → Conditional Formatting → Highlight Cells Rules → Greater Than**, type **{m:1000}** and pick a fill.',
          'In the yellow cell **G1** (named answer_over), write the formula that counts orders over {money:1000}.',
          'Save the file (File → Save As → Download a copy, on the web) and upload it here.',
        ],
        book: sheet('Orders', statusOrders, { widths: { A: 90, B: 150, C: 100, D: 110, F: 190 } }),
        names: { answer_over: 'Orders!G1' },
        solve: [{ do: 'type', cell: 'G1', text: '=COUNTIF(D2:D15,">{m:1000}")' }],
        checks: [
          { type: 'validation', range: 'C2:C15', list: ['Pending', 'Shipped', 'Delivered'], label: 'Status drop-down' },
          { type: 'conditional', range: 'D2:D15', label: 'Highlight on Value' },
          { type: 'named', name: 'answer_over', formula: true, uses: ['COUNTIF'], label: 'Count in G1' },
        ],
        rubric: ['The drop-down refuses a typo like "pendng".', 'Only values over {money:1000} are coloured.', 'The headers are still readable.'],
        docs: 'Microsoft Support: "Apply data validation to cells" and "Use conditional formatting to highlight information" (both list Excel for the web).',
      },
      quiz: [
        { q: 'Which feature turns C2 into a drop-down of allowed values?', options: ['Conditional formatting', 'Data validation', 'Freeze panes', 'Flash Fill'], answer: 1, why: 'Data → Data Validation → List.' },
        { q: 'A rule should colour orders over {money:1000}. Which test is it?', options: ['D2<{m:1000}', 'D2>{m:1000}', 'D2={m:1000}', 'D2<>{m:1000}'], answer: 1, why: 'Conditional formatting colours the cell whenever the test is TRUE.' },
        { spot: true, q: 'A drop-down list is set up, but someone pasted **"pendng"** into C9 anyway. What happened?', options: ['Validation is broken', 'Pasting over a cell replaces its validation rule. Paste values only, or apply the rule again', 'The list needs a $', 'Lists only work with numbers'], answer: 1, why: 'A normal paste brings the source cell\'s settings with it. Use Data → Circle Invalid Data to find such entries.' },
      ],
      recap: {
        formula: '=AND(C2="Pending",D2>{m:1000})', formulaNote: 'Any highlight rule is a TRUE/FALSE test like this one.',
        shortcut: { win: 'Alt, A, V, V', mac: 'Data → Data Validation', what: 'Open Data Validation' },
        mistake: 'Pasting over validated cells, which removes the drop-down.',
      },
    },

    /* ------------------------------------------------------------------ 2.8 */
    {
      id: '2.8', title: 'Errors and IFERROR', version: 'all', minutes: 10,
      hook: { question: 'What do #DIV/0!, #N/A and #VALUE! actually mean?', context: 'Each error value tells you what went wrong. Read it, fix the cause, and only then decide what to show instead.' },
      concept: {
        title: 'Each error names a problem. IFERROR decides what to show instead.',
        points: [
          '**#DIV/0!** dividing by zero or an empty cell · **#N/A** a lookup found nothing · **#VALUE!** maths on text · **#REF!** a deleted cell · **#NAME?** a misspelt function or missing quotes.',
          '**=IFERROR(formula, value_if_error)** shows your value instead of any error.',
          '**=IFNA(formula, value)** only catches #N/A. That is safer for lookups, because other mistakes still show.',
          'Fix real mistakes first. IFERROR should handle expected gaps (no sales yet), not hide broken formulas.',
        ],
        diagram: { type: 'transform', rows: [['Revenue 0', '=C4/B4', '#DIV/0!'], ['Revenue 0', '=IFERROR(C4/B4,"n/a")', 'n/a'], ['"twelve"', '=A2*2', '#VALUE!'], ['SUMM(B2:B9)', 'misspelt', '#NAME?']] },
      },
      watch: {
        book: sheet('Margins', errorReport, { widths: { A: 170, B: 120, C: 120, D: 100, E: 100, F: 130 }, formats: { 'E2:E9': { type: 'percent', decimals: 1 }, 'F2:F9': 'currency' } }),
        script: [
          { do: 'type', cell: 'E2', text: '=C2/B2' }, { do: 'fill', from: 'E2', to: 'E2:E9' },
          { do: 'say', text: 'Two rows have no revenue yet, so they divide by zero.' },
          { do: 'evaluate', cell: 'E4' },
          { do: 'type', cell: 'E2', text: '=IFERROR(C2/B2,"n/a")' }, { do: 'fill', from: 'E2', to: 'E2:E9' },
          { do: 'say', text: 'IFERROR shows "n/a" for those rows and the margin everywhere else.' },
        ],
      },
      guided: {
        id: '2.8-g',
        prompt: 'In **E2**, show the margin (profit ÷ revenue), but show **n/a** instead of an error. Fill down to E9.',
        book: sheet('Margins', errorReport, { widths: { A: 170, B: 120, C: 120, D: 100, E: 100, F: 130 }, formats: { 'E2:E9': { type: 'percent', decimals: 1 }, 'F2:F9': 'currency' }, answers: ['E2:E9'] }),
        start: 'E2',
        answers: [{ cell: 'E2', solution: '=IFERROR(C2/B2,"n/a")', require: ['IFERROR'] }],
        fill: { from: 'E2', to: 'E2:E9' },
        hints: ['Write the margin first: =C2/B2. Two rows will show #DIV/0!.', 'Wrap it: IFERROR(your formula, what to show instead). Text goes in quotes.', 'E2: =IFERROR(C2/B2,"__")'],
      },
      challenge: {
        id: '2.8-c',
        prompt: 'In **F2**, show the profit per unit sold (profit ÷ units), with **n/a** where nothing has been sold. Fill down to F9.',
        book: sheet('Margins', errorReport, { widths: { A: 170, B: 120, C: 120, D: 100, E: 100, F: 130 }, formulas: fills('E', 2, 9, (r) => `=IFERROR(C${r}/B${r},"n/a")`), formats: { 'E2:E9': { type: 'percent', decimals: 1 }, 'F2:F9': 'currency' }, answers: ['F2:F9'] }),
        start: 'F2',
        answers: [{ cell: 'F2', solution: '=IFERROR(C2/D2,"n/a")', require: ['IFERROR'], accept: [['IF']] }],
        fill: { from: 'F2', to: 'F2:F9' },
        hints: ['Profit is column C, units are column D.', 'Same pattern as the margin: IFERROR around the division.', 'F2: =IFERROR(C2/__,"n/a")'],
      },
      quiz: [
        { q: 'A lookup can\'t find the product code. Which error appears?', options: ['#VALUE!', '#N/A', '#REF!', '#DIV/0!'], answer: 1, why: '#N/A means "not available": nothing matched.' },
        { q: 'Why can IFNA be safer than IFERROR for lookups?', options: ['It is faster', 'It only hides #N/A, so typos and other real mistakes still show', 'It works in more versions', 'It returns zero'], answer: 1, why: 'IFERROR hides every error, including the ones you need to see.' },
        { spot: true, q: 'A report uses **=IFERROR(SUMM(B2:B9),0)** and shows 0 sales. What is wrong?', options: ['IFERROR needs quotes', 'SUMM is misspelt; IFERROR hid the #NAME? error and showed 0', 'B2:B9 is empty', 'Nothing'], answer: 1, why: 'This is why IFERROR should wrap formulas you have already checked.' },
      ],
      recap: {
        formula: '=IFERROR(C2/B2,"n/a")', formulaNote: 'For lookups: =IFNA(lookup,"Not found")',
        shortcut: { win: 'Ctrl+[', mac: 'Cmd+[', what: 'Jump to the cells a formula uses (desktop Excel)' },
        mistake: 'Wrapping an untested formula in IFERROR, which hides real mistakes.',
      },
    },
  ],

  /* ------------------------------------------------------------------ Capstone */
  capstone: {
    id: '2.cap', title: 'Capstone: an invoice and a sales register', minutes: 15, version: 'all',
    intro: 'Larkhill Home has two jobs for you: finish invoice INV-3307 with {taxl}, then flag every overdue invoice in the sales register. Payment terms are 30 days.',
    task: {
      id: '2.cap-t',
      prompt: 'Two sheets: **Invoice** and **Register** (tabs below the grid). Work through the checklist in any order.',
      book: {
        sheets: [
          { name: 'Invoice', data: capInvoice, widths: { A: 170, B: 70, C: 120, D: 130 }, formats: { 'D4:D11': 'currency' }, answers: ['D4:D7', 'D9:D11'] },
          { name: 'Register', data: capRegister, widths: { B: 150, C: 110, D: 110, E: 80, F: 110, G: 100, I: 70, J: 110 }, formats: { 'F2:F9': 'date', D12: 'currency' }, answers: ['F2:G9', 'D11:D12'] },
        ],
      },
      start: 'D4',
      parts: [
        { label: 'Invoice: line totals D4:D7 (qty × unit price), filled down', answers: [{ cell: 'D4', solution: '=B4*C4' }], fill: { from: 'D4', to: 'D4:D7' } },
        { label: 'Invoice: subtotal in D9', answers: [{ cell: 'D9', solution: '=SUM(D4:D7)', require: ['SUM'] }] },
        { label: 'Invoice: {taxl} in D10 (subtotal × rate in B13), rounded to 2 decimals', answers: [{ cell: 'D10', solution: '=ROUND(D9*B13,2)', require: ['ROUND'] }] },
        { label: 'Invoice: total in D11', answers: [{ cell: 'D11', solution: '=D9+D10' }] },
        { label: 'Register: due dates F2:F9 (issued + 30 days)', answers: [{ cell: 'Register!F2', solution: '=C2+30' }], fill: { from: 'F2', to: 'F2:F9', sheet: 'Register' } },
        { label: 'Register: status G2:G9: Paid, Overdue (unpaid and due before J1) or Open', answers: [{ cell: 'Register!G2', solution: '=IF(E2="Yes","Paid",IF(F2<$J$1,"Overdue","Open"))', require: ['IF'] }], fill: { from: 'G2', to: 'G2:G9', sheet: 'Register' } },
        { label: 'Register: number of overdue invoices (D11) and their total amount (D12)', answers: [{ cell: 'Register!D11', solution: '=COUNTIF(G2:G9,"Overdue")', require: ['COUNTIF'], accept: [['COUNTIFS']] }, { cell: 'Register!D12', solution: '=SUMIF(G2:G9,"Overdue",D2:D9)', require: ['SUMIF'], accept: [['SUMIFS']] }] },
      ],
      solve: [
        { do: 'type', cell: 'D4', text: '=B4*C4' }, { do: 'fill', from: 'D4', to: 'D4:D7' },
        { do: 'type', cell: 'D9', text: '=SUM(D4:D7)' }, { do: 'type', cell: 'D10', text: '=ROUND(D9*B13,2)' }, { do: 'type', cell: 'D11', text: '=D9+D10' },
        { do: 'type', cell: 'Register!F2', text: '=C2+30' }, { do: 'fill', from: 'F2', to: 'F2:F9', sheet: 'Register' },
        { do: 'type', cell: 'Register!G2', text: '=IF(E2="Yes","Paid",IF(F2<$J$1,"Overdue","Open"))' }, { do: 'fill', from: 'G2', to: 'G2:G9', sheet: 'Register' },
        { do: 'type', cell: 'Register!D11', text: '=COUNTIF(G2:G9,"Overdue")' }, { do: 'type', cell: 'Register!D12', text: '=SUMIF(G2:G9,"Overdue",D2:D9)' },
      ],
      hints: [
        'Invoice first: line totals, then subtotal, {taxl} and total. Then switch to the Register tab.',
        'Status needs two questions: has it been paid? If not, is the due date before the "as of" date in J1? Pin $J$1 before filling down.',
        'Register G2: =IF(E2="Yes","Paid",IF(F2<$J$1,"Overdue","Open")) · D11: =COUNTIF(G2:G9,"Overdue") · D12: =SUMIF(G2:G9,"Overdue",D2:D9)',
      ],
    },
  },
};

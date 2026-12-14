/* Datasets (datasets.js): realistic business data with a supply-chain flavour.
 * Each dataset is written once in US dollars and converted with the region pack (money, names, cities).
 * Products, suppliers and shops are invented.
 */
import { money } from './regions.js';

export const PRODUCTS = ['Copper kettle', 'Cast-iron skillet', 'Bamboo cutting board', 'Ceramic mug set', 'Linen tea towels', 'Glass storage jars', "Chef's knife", 'Enamel saucepan', 'Wooden spoon set', 'Stoneware bowls'];
export const SUPPLIERS = ['Quillfield Metals', 'Brambleton Packaging', 'Larkspur Ceramics', 'Orrin & Vale Textiles', 'Tidewick Housewares', 'Fennimore Glassworks'];
const $ = money;

/* Lesson 1.1: purchase order log (text, numbers, dates) */
export const orderLog = () => [
  ['Product', 'Qty', 'Ordered', 'Received', 'Days'],
  ['Cast-iron skillet', 40, '2026-01-05', '2026-01-19', '=D2-C2'],
  ['Ceramic mug set', 120, '2026-01-08', '2026-01-15', '=D3-C3'],
  ['Linen tea towels', 200, '2026-01-12', '2026-01-30', '=D4-C4'],
];

/* Lesson 1.2: purchase order lines */
export const poLines = (R) => [
  ['Item', 'Qty', 'Unit cost', 'Line total'],
  ['Copper kettle', 24, $(R, 18.5)],
  ['Cast-iron skillet', 40, $(R, 22)],
  ['Ceramic mug set', 120, $(R, 6.25)],
  ['Bamboo cutting board', 60, $(R, 9.8)],
];

/* Lesson 1.3: stock list, with two items not counted yet */
export const stockList = (R) => [
  ['SKU', 'Product', 'Units in stock', 'Unit cost'],
  ['CK-01', 'Copper kettle', 34, $(R, 18.5)],
  ['CS-02', 'Cast-iron skillet', 12, $(R, 22)],
  ['BB-03', 'Bamboo cutting board', 58, $(R, 9.8)],
  ['MS-04', 'Ceramic mug set', 140, $(R, 6.25)],
  ['TT-05', 'Linen tea towels', 96, $(R, 3.4)],
  ['GJ-06', 'Glass storage jars', 'not counted', $(R, 4.1)],
  ['CF-07', "Chef's knife", 8, $(R, 27)],
  ['ES-08', 'Enamel saucepan', 'not counted', $(R, 15.5)],
];

/* Lesson 1.4: price list with an increase rate in G1 */
export const priceList = (R) => [
  ['Product', 'Current price', 'New price', '', '', 'Price increase', { v: 0.08, fmt: { type: 'percent' } }],
  ['Copper kettle', $(R, 39)],
  ['Cast-iron skillet', $(R, 45)],
  ['Bamboo cutting board', $(R, 24)],
  ['Ceramic mug set', $(R, 32)],
  ['Linen tea towels', $(R, 14)],
  ['Glass storage jars', $(R, 19)],
  ["Chef's knife", $(R, 58)],
  ['Enamel saucepan', $(R, 36)],
];

/* Lesson 1.4: outbound orders and a shipping rate per weight unit in G1 */
export const shipments = (R) => [
  ['Order', 'Weight ({unit})', 'Shipping cost', '', '', 'Rate per {unit}', $(R, 1.35)],
  ['SO-2101', 12],
  ['SO-2102', 4.5],
  ['SO-2103', 30],
  ['SO-2104', 8],
  ['SO-2105', 16.5],
  ['SO-2106', 2],
  ['SO-2107', 22],
  ['SO-2108', 9.5],
  ['SO-2109', 41],
];

/* Lesson 1.4: shipping rate card (weights down, zones across) */
export const rateCard = (R) => [
  ['Shipping cost by weight and zone'],
  ['Weight ({unit})', $(R, 0.9), $(R, 1.2), $(R, 1.6), $(R, 2.1)],
  [1], [2], [5], [10], [20], [50],
];

/* Lesson 1.5: quarterly report with raw numbers (dates still showing as serial numbers) */
export const productReport = (R) => [
  ['Product', 'Revenue', 'Margin', 'Launched'],
  ['Copper kettle', $(R, 48250.5), 0.312, 45306],
  ['Cast-iron skillet', $(R, 61400), 0.284, 45427],
  ['Ceramic mug set', $(R, 23975.25), 0.405, 45580],
  ['Linen tea towels', $(R, 12880), 0.226, 45689],
  ['Chef\'s knife', $(R, 35120.75), 0.351, 45811],
  ['Enamel saucepan', $(R, 18760), 0.198, 45930],
];

/* Lesson 1.5: revenue and profit, margin to calculate */
export const marginTable = (R) => [
  ['Product', 'Revenue', 'Profit', 'Margin'],
  ['Copper kettle', $(R, 48250), $(R, 15054)],
  ['Cast-iron skillet', $(R, 61400), $(R, 17437.6)],
  ['Ceramic mug set', $(R, 23975), $(R, 9709.88)],
  ['Linen tea towels', $(R, 12880), $(R, 2910.88)],
  ["Chef's knife", $(R, 35120), $(R, 12327.12)],
  ['Enamel saucepan', $(R, 18760), $(R, 3714.48)],
];

/* Lesson 1.6: purchase orders for sorting and filtering */
export const purchaseOrders = (R) => {
  const rows = [
    ['PO-1041', 0, 0, '2026-01-06', 12, 4250], ['PO-1042', 1, 2, '2026-01-07', 5, 1180], ['PO-1043', 2, 1, '2026-01-09', 21, 6890],
    ['PO-1044', 0, 0, '2026-01-12', 14, 3975], ['PO-1045', 3, 3, '2026-01-13', 9, 2240], ['PO-1046', 4, 4, '2026-01-15', 7, 1560],
    ['PO-1047', 2, 1, '2026-01-16', 25, 8120], ['PO-1048', 5, 5, '2026-01-20', 11, 2780], ['PO-1049', 0, 0, '2026-01-21', 16, 5310],
    ['PO-1050', 1, 2, '2026-01-23', 6, 990], ['PO-1051', 3, 3, '2026-01-26', 10, 3405], ['PO-1052', 2, 1, '2026-01-28', 19, 7240],
  ];
  return [
    ['PO', 'Supplier', 'City', 'Ordered', 'Lead time (days)', 'Value'],
    ...rows.map(([po, s, c, d, lead, v]) => [po, SUPPLIERS[s], R.cities[c], d, lead, { v: $(R, v), fmt: 'currency' }]),
  ];
};

/* Lesson 1.7: monthly sales and sales by category */
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_SALES = [21400, 19850, 23600, 24900, 26300, 25100, 31800, 28400, 27900, 30600, 38900, 45200];
export const monthlySales = (R) => [['Month', 'Sales'], ...MONTHS.map((m, i) => [m, { v: $(R, MONTH_SALES[i]), fmt: 'currency' }])];
const CATEGORIES = [['Cookware', 84200], ['Bakeware', 31500], ['Tableware', 52800], ['Linens', 23900], ['Storage', 18600], ['Knives', 41300], ['Utensils', 27400], ['Drinkware', 36100]];
export const categorySales = (R) => [['Category', 'Sales'], ...CATEGORIES.map(([c, v]) => [c, { v: $(R, v), fmt: 'currency' }])];

/* Level 1 capstone: a shop's monthly budget */
export const shopBudget = (R) => [
  ['Monthly budget: Larkhill Home, {city:3}'],
  [],
  ['Income', 'Amount'],
  ['Store sales', $(R, 18400)],
  ['Online sales', $(R, 6200)],
  ['Workshops', $(R, 1400)],
  ['Total income'],
  [],
  ['Expenses', 'Amount', '% of expenses'],
  ['Rent', $(R, 3200)],
  ['Stock purchases', $(R, 11800)],
  ['Wages', $(R, 5600)],
  ['Utilities', $(R, 640)],
  ['Marketing', $(R, 900)],
  ['Total expenses'],
  [],
  ['Net profit'],
];

/* ======================================================================= Level 2 */

/* 2.1: stock check for IF, AND, IFS */
export const stockCheck = () => [
  ['Product', 'Units', 'Reorder at', 'Lead time (days)', 'Status', 'Action'],
  ['Copper kettle', 34, 40, 12], ['Cast-iron skillet', 12, 25, 21], ['Bamboo cutting board', 58, 30, 9], ['Ceramic mug set', 140, 60, 7],
  ['Linen tea towels', 18, 50, 16], ['Glass storage jars', 75, 40, 5], ["Chef's knife", 8, 15, 28], ['Enamel saucepan', 22, 20, 14],
];

/* 2.2: a sales ledger with a summary block */
const LEDGER = [
  ['2026-02-02', 0, 0, 0, 12, 222], ['2026-02-03', 1, 1, 3, 30, 187.5], ['2026-02-05', 0, 2, 1, 6, 132], ['2026-02-06', 2, 3, 6, 4, 108],
  ['2026-02-09', 3, 0, 2, 25, 245], ['2026-02-10', 1, 1, 0, 8, 148], ['2026-02-12', 0, 2, 4, 40, 136], ['2026-02-13', 2, 3, 1, 15, 330],
  ['2026-02-16', 3, 0, 7, 9, 139.5], ['2026-02-17', 0, 1, 3, 18, 112.5], ['2026-02-19', 1, 2, 6, 2, 54], ['2026-02-20', 2, 3, 0, 11, 203.5],
  ['2026-02-23', 3, 0, 4, 60, 204], ['2026-02-24', 0, 1, 2, 14, 137.2], ['2026-02-26', 1, 2, 7, 5, 77.5], ['2026-02-27', 2, 3, 3, 22, 137.5],
];
export const salesLedger = (R) => [
  ['Date', 'City', 'Rep', 'Product', 'Units', 'Revenue', '', 'City', 'Orders', 'Revenue', 'Revenue (10+ units)'],
  ...LEDGER.map(([d, c, p, pr, u, v], i) => [d, R.cities[c], R.people[p], PRODUCTS[pr], u, { v: money(R, v), fmt: 'currency' }, '', i < 4 ? R.cities[i] : '']),
];

/* 2.3: customer names and codes from two systems */
const MESSY = [[0, '  {n}  ', 'nw-1042', '2026-01-08'], [1, '{N}', 'se-1043', '2026-01-19'], [2, '{n}   ', 'ne-1044', '2026-02-02'], [3, '  {N} ', 'sw-1045', '2026-02-11'],
  [4, '{n}', 'nw-1046', '2026-02-25'], [5, ' {n} ', 'se-1047', '2026-03-04'], [6, '{N}  ', 'ne-1048', '2026-03-16'], [7, '{n}', 'sw-1049', '2026-03-30']];
export const customerList = (R) => [
  ['Customer (raw)', 'Account', 'Clean name', 'Region code', 'Last order', 'Label'],
  ...MESSY.map(([p, shape, code, d]) => [shape.replace('{n}', R.people[p].toLowerCase().replace(' ', '  ')).replace('{N}', R.people[p].toUpperCase()), code, '', '', d]),
];

/* 2.4: invoice dates */
export const invoiceDates = () => [
  ['Invoice', 'Issued', 'Terms (days)', 'Due', 'Working days', 'Month end'],
  ['INV-2201', '2026-03-02', 30], ['INV-2202', '2026-03-05', 45], ['INV-2203', '2026-03-09', 15], ['INV-2204', '2026-03-13', 30],
  ['INV-2205', '2026-03-18', 30], ['INV-2206', '2026-03-24', 60], ['INV-2207', '2026-03-27', 15], ['INV-2208', '2026-03-31', 30],
];

/* 2.5: prices with tax, and cartons */
export const taxPrices = (R) => [
  ['Product', 'Price', 'Price with {taxl}', '', '', '{tax} rate', { v: R.tax.rate, fmt: 'percent' }],
  ...[[0, 38.99], [1, 44.95], [2, 23.49], [3, 31.75], [4, 13.99], [5, 18.6], [6, 57.25], [7, 35.8]].map(([i, v]) => [PRODUCTS[i], { v: money(R, v), fmt: 'currency' }]),
];
export const cartons = () => [
  ['Product', 'Units ordered', 'Per carton', 'Cartons needed', 'Loose units'],
  ['Copper kettle', 50, 12], ['Ceramic mug set', 130, 24], ['Linen tea towels', 400, 50], ['Glass storage jars', 75, 18],
  ["Chef's knife", 31, 10], ['Enamel saucepan', 64, 8], ['Wooden spoon set', 95, 20], ['Stoneware bowls', 220, 36],
];

/* 2.6: orders to turn into a Table */
export const ordersTable = (R) => [
  ['Order', 'Product', 'Qty', 'Price', 'Total'],
  ...[[1, 0, 4, 39], [2, 3, 10, 32], [3, 6, 2, 58], [4, 1, 6, 45], [5, 4, 24, 14], [6, 5, 12, 19], [7, 7, 3, 36], [8, 2, 8, 24], [9, 0, 5, 39], [10, 8, 15, 12]]
    .map(([n, p, q, v]) => [`SO-30${String(n).padStart(2, '0')}`, PRODUCTS[p], q, { v: money(R, v), fmt: 'currency' }]),
];

/* 2.7 lab: orders to add a drop-down and a highlight rule to */
export const statusOrders = (R) => [
  ['Order', 'Customer', 'Status', 'Value', '', 'Orders over {money:1000}'],
  ...Array.from({ length: 14 }, (_, i) => [`SO-41${String(i + 10)}`, R.people[i % 8], i % 3 === 0 ? 'Shipped' : 'Pending', { v: money(R, [420, 1280, 860, 1540, 310, 990, 2150, 760, 1120, 540, 1890, 670, 1010, 380][i]), fmt: 'currency' }]),
];

/* 2.8: margins with gaps that cause errors */
export const errorReport = (R) => [
  ['Product', 'Revenue', 'Profit', 'Units sold', 'Margin', 'Profit per unit'],
  ...[[0, 48250, 15054, 1240], [1, 61400, 17437.6, 1360], [8, 0, 0, 0], [3, 23975, 9709.88, 750], [9, 0, -120, 0], [6, 35120, 12327.12, 610], [7, 18760, 3714.48, 520], [5, 9400, 2632, 0]]
    .map(([p, rev, prof, u]) => [PRODUCTS[p], { v: money(R, rev), fmt: 'currency' }, { v: money(R, prof), fmt: 'currency' }, u]),
];

/* Level 2 capstone: an invoice and a sales register */
export const capInvoice = (R) => [
  ['Invoice INV-3307 · Larkhill Home, {city:3}'], [],
  ['Item', 'Qty', 'Unit price', 'Line total'],
  ['Copper kettle', 6, { v: money(R, 39), fmt: 'currency' }], ['Ceramic mug set', 12, { v: money(R, 32), fmt: 'currency' }],
  ['Linen tea towels', 30, { v: money(R, 14), fmt: 'currency' }], ['Enamel saucepan', 4, { v: money(R, 36), fmt: 'currency' }], [],
  ['', '', 'Subtotal'], ['', '', '{tax}'], ['', '', 'Total'], [], ['{tax} rate (example)', { v: R.tax.rate, fmt: 'percent' }],
];
export const capRegister = (R) => [
  ['Invoice', 'Customer', 'Issued', 'Amount', 'Paid?', 'Due', 'Status', '', 'As of', '2026-05-15'],
  ...[[0, '2026-03-02', 1240, 'Yes'], [1, '2026-03-20', 860, 'No'], [2, '2026-04-01', 2310, 'No'], [3, '2026-04-08', 540, 'Yes'], [4, '2026-04-12', 1780, 'No'],
    [5, '2026-04-21', 395, 'No'], [6, '2026-04-29', 1120, 'No'], [7, '2026-05-06', 680, 'No']]
    .map(([p, d, v, paid], i) => [`INV-33${String(i + 1).padStart(2, '0')}`, R.people[p], d, { v: money(R, v), fmt: 'currency' }, paid]),
  [], ['', '', 'Overdue invoices'], ['', '', 'Overdue amount'],
];

/* ======================================================================= Level 3 */

const CAT = [['CK-01', 0, 39, 0], ['CS-02', 1, 45, 0], ['BB-03', 2, 24, 4], ['MS-04', 3, 32, 2], ['TT-05', 4, 14, 3], ['GJ-06', 5, 19, 5], ['CF-07', 6, 58, 0], ['ES-08', 7, 36, 4]];
export const catalogue = (R) => [['SKU', 'Product', 'Unit price', 'Supplier'], ...CAT.map(([k, p, v, s]) => [k, PRODUCTS[p], { v: money(R, v), fmt: 'currency' }, SUPPLIERS[s]])];
export const orderLines = () => [
  ['Order', 'SKU', 'Qty', 'Product', 'Unit price', 'Line total'],
  ['SO-5001', 'MS-04', 12], ['SO-5002', 'CK-01', 4], ['SO-5003', 'TT-05', 30], ['SO-5004', 'CF-07', 2], ['SO-5005', 'BB-03', 9],
  ['SO-5006', 'ES-08', 6], ['SO-5007', 'CS-02', 5], ['SO-5008', 'GJ-06', 16],
];
export const repTiers = (R) => [
  ['Rep', 'Sales this quarter', 'Commission rate', '', 'Sales from', 'Rate'],
  ...[[0, 18400], [1, 52750], [2, 104300], [3, 31900], [4, 9800], [5, 76600]].map(([p, v], i) => {
    const tiers = [[0, 0.02], [20000, 0.03], [50000, 0.04], [100000, 0.05]];
    const row = [R.people[p], { v: money(R, v), fmt: 'currency' }, ''];
    if (i < 4) row.push('', { v: money(R, tiers[i][0]), fmt: 'currency' }, { v: tiers[i][1], fmt: 'percent' });
    return row;
  }),
];
export const packPrices = (R) => [
  ['Pack', 'Online', 'Store', 'Wholesale'],
  ...[['Single', 12, 13.5, 9], ['2-pack', 22, 24, 16.5], ['4-pack', 40, 44, 30], ['6-pack', 56, 62, 42]].map(([n, a, b, c]) => [n, ...[a, b, c].map((v) => ({ v: money(R, v), fmt: 'currency' }))]),
];
export const priceLookups = () => [
  ['Product', 'Pack', 'Channel', 'Price'],
  ['Ceramic mug set', '4-pack', 'Store'], ['Ceramic mug set', '2-pack', 'Wholesale'], ['Ceramic mug set', '6-pack', 'Online'], ['Ceramic mug set', 'Single', 'Store'],
];
export const discountBands = (R) => [
  ['Order', 'Value', 'Discount', '', 'Orders from', 'Discount'],
  ...[[1, 180], [2, 760], [3, 2400], [4, 1290], [5, 95], [6, 5200]].map(([n, v], i) => {
    const bands = [[0, 0], [500, 0.02], [1000, 0.05], [5000, 0.08]];
    const row = [`SO-60${n}`, { v: money(R, v), fmt: 'currency' }, ''];
    if (i < 4) row.push('', { v: money(R, bands[i][0]), fmt: 'currency' }, { v: bands[i][1], fmt: 'percent' });
    return row;
  }),
];

/* 3.4 and 3.5 labs */
export const pivotSales = (R) => {
  const rnd = seeded(7);
  const rows = [['Date', 'City', 'Category', 'Revenue']];
  const cats = ['Cookware', 'Tableware', 'Linens', 'Storage'];
  for (let i = 0; i < 60; i++) {
    const day = 1 + Math.floor(rnd() * 89);
    const d = new Date(Date.UTC(2026, 0, day)).toISOString().slice(0, 10);
    rows.push([d, R.cities[Math.floor(rnd() * 4)], cats[Math.floor(rnd() * 4)], { v: money(R, 80 + Math.round(rnd() * 900)), fmt: 'currency' }]);
  }
  rows.sort((a, b) => (a[0] < b[0] ? -1 : 1));
  return rows;
};
export const chartLabData = (R) => [
  ['Month', 'Units', 'Revenue'],
  ...['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'].map((m, i) => [m, [610, 580, 690, 720, 760, 740, 930, 840, 820, 900, 1150, 1340][i], { v: money(R, [21400, 19850, 23600, 24900, 26300, 25100, 31800, 28400, 27900, 30600, 38900, 45200][i]), fmt: 'currency' }]),
  [],
  ['Product', 'Q1', 'Q2', 'Q3', 'Q4', 'Trend'],
  ['Copper kettle', 210, 260, 240, 380], ['Ceramic mug set', 520, 480, 610, 890], ['Linen tea towels', 300, 340, 330, 410], ['Glass storage jars', 190, 150, 170, 220],
];

/* 3.6: supplier contacts to clean */
const CONTACTS = ['  quillfield METALS ', 'brambleton packaging', 'LARKSPUR   CERAMICS', ' orrin & vale textiles', 'tidewick  housewares ', 'Fennimore glassworks'];
export const contactList = (R) => [
  ['Supplier (raw)', 'Contact', 'Supplier', 'First name'],
  ...CONTACTS.map((c, i) => [c, R.people[i]]),
];
export const dupContacts = (R) => {
  const rows = [['Supplier', 'Contact', 'City', 'Full name', 'First name']];
  const base = SUPPLIERS.map((s, i) => [s, R.people[i], R.cities[i]]);
  const order = [0, 1, 2, 3, 1, 4, 5, 0, 2, 3, 5, 4, 1, 0];
  for (const i of order) rows.push([...base[i], base[i][1]]);
  return rows;
};

/* 3.7: stock value with a named rate */
export const stockValue = (R) => [
  ['Product', 'Units', 'Supplier', 'Unit cost', 'Cost with freight', '', 'Freight rate', { v: 0.06, fmt: 'percent' }],
  ...[[0, 34, 0, 18.5], [1, 12, 0, 22], [2, 58, 4, 9.8], [3, 140, 2, 6.25], [4, 96, 3, 3.4], [5, 75, 5, 4.1], [6, 8, 0, 27], [7, 22, 4, 15.5]]
    .map(([p, u, s, c]) => [PRODUCTS[p], u, SUPPLIERS[s], { v: money(R, c), fmt: 'currency' }]),
  [], ['', '', '', '', '', '', 'Stock value'], ['', '', '', '', '', '', SUPPLIERS[0] + ' stock'],
];

/* Level 3 capstone: 2,000 orders */
export function seeded(seed) { let a = seed >>> 0; return () => { a = (a + 0x6d2b79f5) >>> 0; let t = a; t = Math.imul(t ^ (t >>> 15), t | 1); t ^= t + Math.imul(t ^ (t >>> 7), t | 61); return ((t ^ (t >>> 14)) >>> 0) / 4294967296; }; }
export const bigSales = (R) => {
  const rnd = seeded(2026);
  const rows = [['Date', 'City', 'Rep', 'Product', 'Units', 'Revenue']];
  const price = [39, 45, 24, 32, 14, 19, 58, 36];
  for (let i = 0; i < 2000; i++) {
    const day = 1 + Math.floor(rnd() * 180); const p = Math.floor(rnd() * 8); const u = 1 + Math.floor(rnd() * 24);
    rows.push([new Date(Date.UTC(2026, 0, day)).toISOString().slice(0, 10), R.cities[Math.floor(rnd() * 6)], R.people[Math.floor(rnd() * 8)], PRODUCTS[p], u, money(R, price[p] * u)]);
  }
  return rows;
};
export const dashboard = (R) => [
  ['Sales dashboard · January to June 2026'], [],
  ['Total revenue'], ['Orders'], ['Average order value'], [],
  ['City', 'Revenue', 'Orders'],
  ...R.cities.slice(0, 6).map((c) => [c]),
  [], ['Best city'], ['Its revenue'],
];

/* ======================================================================= Story chapters 2 and 3 (US) */
export const ch2Customers = [
  ['Customer (from the old system)', 'Clean name'],
  ['  BRINDLEWOOD kitchen supply'], ['tansey & rook  GENERAL STORE'], [' quarrybend HOME goods  '], ['CEDARWICK market'], ['  the pewter   ladle'], ['lakemoor LIVING co.'],
];
export const ch2Invoice = [
  ['Item', 'Amount', 'Sales tax', '', 'Sales tax rate (example)', { v: 0.0725, fmt: 'percent' }],
  ['Kettles (24)', { v: 936, fmt: 'currency' }], ['Skillets (30)', { v: 1350, fmt: 'currency' }], ['Mug sets (60)', { v: 1920, fmt: 'currency' }],
  ['Tea towels (120)', { v: 1680, fmt: 'currency' }], ['Storage jars (48)', { v: 912, fmt: 'currency' }], ['Total'],
];
export const ch2Register = [
  ['Customer', 'Invoice date', 'Amount', 'Paid?', 'Due (Net 30)', 'Status', '', 'As of', '2026-04-15'],
  ['Brindlewood Kitchen Supply', '2026-02-02', { v: 4210, fmt: 'currency' }, 'Yes'], ['Tansey & Rook General Store', '2026-02-09', { v: 2860, fmt: 'currency' }, 'No'],
  ['Quarrybend Home Goods', '2026-02-16', { v: 5940, fmt: 'currency' }, 'No'], ['Cedarwick Market', '2026-02-23', { v: 1320, fmt: 'currency' }, 'Yes'],
  ['The Pewter Ladle', '2026-03-02', { v: 3480, fmt: 'currency' }, 'No'], ['Lakemoor Living Co.', '2026-03-09', { v: 2150, fmt: 'currency' }, 'No'],
  ['Brindlewood Kitchen Supply', '2026-03-16', { v: 3790, fmt: 'currency' }, 'No'], ['Quarrybend Home Goods', '2026-03-23', { v: 2610, fmt: 'currency' }, 'No'],
  ['Tansey & Rook General Store', '2026-03-30', { v: 1980, fmt: 'currency' }, 'No'], ['The Pewter Ladle', '2026-04-06', { v: 2240, fmt: 'currency' }, 'No'],
];
export const ch2Balances = [
  ['Customer', 'Unpaid'],
  ['Brindlewood Kitchen Supply'], ['Tansey & Rook General Store'], ['Quarrybend Home Goods'], ['Cedarwick Market'], ['The Pewter Ladle'], ['Lakemoor Living Co.'],
];
export const ch3Catalog = [
  ['SKU', 'Product', 'Unit price', 'Supplier'],
  ['TB-101', 'Copper kettle', { v: 39, fmt: 'currency' }, 'Quillfield Metals'], ['TB-102', 'Cast-iron skillet', { v: 45, fmt: 'currency' }, 'Quillfield Metals'],
  ['TB-205', 'Ceramic mug set', { v: 32, fmt: 'currency' }, 'Larkspur Ceramics'], ['TB-206', 'Stoneware bowls', { v: 28, fmt: 'currency' }, 'Larkspur Ceramics'],
  ['TB-310', 'Linen tea towels', { v: 14, fmt: 'currency' }, 'Orrin & Vale Textiles'], ['TB-412', 'Glass storage jars', { v: 19, fmt: 'currency' }, 'Fennimore Glassworks'],
  ['TB-415', 'Enamel saucepan', { v: 36, fmt: 'currency' }, 'Tidewick Housewares'], ['TB-520', 'Bamboo cutting board', { v: 24, fmt: 'currency' }, 'Tidewick Housewares'],
];
export const ch3Orders = [
  ['Order', 'SKU', 'Qty', 'Unit price', 'Line total'],
  ['WEB-7801', 'TB-205', 40], ['WEB-7802', 'TB-101', 18], ['WEB-7803', 'TB-412', 64], ['WEB-7804', 'TB-310', 150], ['WEB-7805', 'TB-102', 22],
  ['WEB-7806', 'TB-520', 35], ['WEB-7807', 'TB-206', 48], ['WEB-7808', 'TB-415', 26], ['WEB-7809', 'TB-205', 70], ['WEB-7810', 'TB-101', 30],
];
export const ch3Shipments = [
  ['PO', 'Supplier', 'Promised', 'Received', 'Late?', '', 'Supplier', 'Late deliveries'],
  ['PO-8801', 'Quillfield Metals', '2026-05-04', '2026-05-04', '', '', 'Quillfield Metals'], ['PO-8802', 'Larkspur Ceramics', '2026-05-06', '2026-05-12', '', '', 'Larkspur Ceramics'],
  ['PO-8803', 'Orrin & Vale Textiles', '2026-05-08', '2026-05-07', '', '', 'Orrin & Vale Textiles'], ['PO-8804', 'Larkspur Ceramics', '2026-05-13', '2026-05-19', '', '', 'Fennimore Glassworks'],
  ['PO-8805', 'Fennimore Glassworks', '2026-05-15', '2026-05-18', '', '', 'Tidewick Housewares'], ['PO-8806', 'Tidewick Housewares', '2026-05-20', '2026-05-20'],
  ['PO-8807', 'Quillfield Metals', '2026-05-27', '2026-05-29'], ['PO-8808', 'Larkspur Ceramics', '2026-06-03', '2026-06-10'],
  ['PO-8809', 'Orrin & Vale Textiles', '2026-06-05', '2026-06-05'], ['PO-8810', 'Larkspur Ceramics', '2026-06-12', '2026-06-12'],
  ['PO-8811', 'Tidewick Housewares', '2026-06-17', '2026-06-22'], ['PO-8812', 'Fennimore Glassworks', '2026-06-19', '2026-06-19'],
];
export const ch3States = [
  ['Order', 'State', 'Revenue', '', 'State', 'Revenue'],
  ...[['OH', 4820], ['TX', 3310], ['CA', 6120], ['NY', 2980], ['OH', 2240], ['IL', 1870], ['CA', 3560], ['TX', 2730], ['OH', 3150], ['NY', 1640], ['CA', 2290], ['IL', 2410]]
    .map(([st, v], i) => [`WEB-79${String(i + 1).padStart(2, '0')}`, st, { v, fmt: 'currency' }, '', ['OH', 'CA', 'TX', 'NY', 'IL'][i] || '']),
];

/* ======================================================================= Level 4 */

/* 4.1: orders for FILTER, SORT and UNIQUE */
const OB = [[1, 0, 0, 0, 12, 468], [2, 1, 1, 3, 30, 960], [3, 2, 0, 6, 8, 464], [4, 0, 2, 1, 5, 225], [5, 3, 0, 5, 40, 760], [6, 1, 3, 2, 15, 360],
  [7, 4, 1, 7, 9, 324], [8, 2, 0, 4, 60, 840], [9, 3, 2, 0, 6, 234], [10, 4, 0, 3, 10, 320], [11, 0, 1, 6, 11, 638], [12, 1, 0, 1, 14, 630]];
export const orderBook = (R) => [
  ['Order', 'Rep', 'City', 'Product', 'Units', 'Revenue'],
  ...OB.map(([n, p, c, pr, u, v]) => [`SO-71${String(n).padStart(2, '0')}`, R.people[p], R.cities[c], PRODUCTS[pr], u, { v: money(R, v), fmt: 'currency' }]),
];

/* 4.2: two months of order lines */
export const twoMonths = () => [
  ['Order', 'Product', 'Units', '', 'Order', 'Product', 'Units'],
  ['SO-8101', PRODUCTS[0], 24, '', 'SO-8201', PRODUCTS[2], 45], ['SO-8102', PRODUCTS[3], 60, '', 'SO-8202', PRODUCTS[6], 7],
  ['SO-8103', PRODUCTS[5], 18, '', 'SO-8203', PRODUCTS[3], 52], ['SO-8104', PRODUCTS[1], 9, '', 'SO-8204', PRODUCTS[4], 70],
  ['SO-8105', PRODUCTS[7], 33],
];

/* 4.3: margins after freight, for LET */
export const freightMargins = (R) => [
  ['Product', 'Cost', 'Price', 'Margin after freight', 'Verdict', '', 'Freight', { v: 0.12, fmt: 'percent' }],
  ...[[0, 18.5, 39], [1, 22, 45], [2, 9.8, 14], [3, 30, 32], [4, 3.4, 14], [5, 4.1, 19], [6, 27, 58], [7, 33, 36]]
    .map(([p, c, v]) => [PRODUCTS[p], { v: money(R, c), fmt: 'currency' }, { v: money(R, v), fmt: 'currency' }]),
];

/* 4.4: a loan and a project */
export const loanSheet = (R) => [
  ['Loan amount', { v: money(R, 24000), fmt: 'currency' }], ['Annual interest rate', { v: 0.072, fmt: { type: 'percent', decimals: 1 } }], ['Years', 3], [],
  ['Monthly payment'], [], [],
  ['Month', 'Interest', 'Principal'], ...[1, 2, 3, 4, 5, 6].map((m) => [m]),
];
export const projectFlows = (R) => [
  ['Year', 'Cash flow', '', 'Discount rate', { v: 0.08, fmt: 'percent' }],
  ...[[0, -50000], [1, 12000], [2, 15000], [3, 16000], [4, 14000], [5, 13000]].map(([y, v], i) => [y, { v: money(R, v), fmt: 'currency' }, '', ...(i === 0 ? ['NPV'] : i === 1 ? ['IRR'] : [])]),
];

/* 4.5: a profit model for what-if analysis */
export const profitModel = (R) => [
  ['Price', { v: money(R, 45), fmt: 'currency' }], ['Units', 1800], ['Unit cost', { v: money(R, 27), fmt: 'currency' }], ['Fixed costs', { v: money(R, 24000), fmt: 'currency' }], [],
  ['Profit'], [], ['Break-even units'],
];
export const profitLab = (R) => [
  ['Price', { v: money(R, 45), fmt: 'currency' }, '', 'Price', 'Profit'], ['Units', 1800, '', '', '=B6'],
  ['Unit cost', { v: money(R, 27), fmt: 'currency' }, '', { v: money(R, 40), fmt: 'currency' }], ['Fixed costs', { v: money(R, 24000), fmt: 'currency' }, '', { v: money(R, 45), fmt: 'currency' }],
  ['', '', '', { v: money(R, 50), fmt: 'currency' }], ['Profit', '=(B1-B3)*B2-B4', '', { v: money(R, 55), fmt: 'currency' }], ['', '', '', { v: money(R, 60), fmt: 'currency' }],
];

/* 4.6: a product mix for Solver */
export const productMix = (R) => [
  ['Product mix', 'Kettles', 'Skillets', 'Available'], ['Profit per unit', { v: money(R, 12), fmt: 'currency' }, { v: money(R, 15), fmt: 'currency' }],
  ['Machine hours per unit', 2, 3, 240], ['Labour hours per unit', 1.5, 1, 150], [],
  ['Units to make', 40, 40], [], ['Total profit'], ['Machine hours used'], ['Labour hours used'],
];

/* 4.7: twelve months of units, three to forecast */
export const monthlyUnits = () => [
  ['Month', 'Units', '3-month average'],
  ...[420, 445, 470, 455, 500, 520, 515, 560, 590, 610, 640, 700].map((u, i) => [`2025-${String(i + 1).padStart(2, '0')}-01`, u]),
  ['2026-01-01'], ['2026-02-01'], ['2026-03-01'],
];

/* 4.8: inventory maths */
const INV = [[0, 4800, 60, 4, 13, 4, 12], [1, 3000, 60, 5, 8, 3, 21], [3, 9000, 45, 2, 25, 7, 7], [4, 12000, 40, 1, 33, 9, 16], [5, 6000, 40, 1.5, 16, 5, 5], [6, 1500, 75, 6, 4, 2, 28]];
export const inventoryMaths = (R) => [
  ['Product', 'Annual demand', 'Order cost', 'Holding cost', 'Daily demand', 'Daily std dev', 'Lead time (days)', 'EOQ', 'Safety stock', 'Reorder point', '', 'Service level', { v: 0.95, fmt: 'percent' }],
  ...INV.map(([p, d, s, hc, avg, sd, lt]) => [PRODUCTS[p], d, { v: money(R, s), fmt: 'currency' }, { v: money(R, hc), fmt: 'currency' }, avg, sd, lt]),
];
export const inventoryPlan = (R) => [
  ['Product', 'On hand', 'On order', 'Daily demand', 'Daily std dev', 'Lead time (days)', 'Annual demand', 'Order cost', 'Holding cost', 'Safety stock', 'Reorder point', 'Order qty (EOQ)', 'Status', '', 'Order today', '', 'Service level', { v: 0.95, fmt: 'percent' }],
  ...INV.map(([p, d, s, hc, avg, sd, lt], i) => [PRODUCTS[p], [150, 400, 120, 300, 60, 200][i], [0, 0, 100, 200, 0, 0][i], avg, sd, lt, d, { v: money(R, s), fmt: 'currency' }, { v: money(R, hc), fmt: 'currency' }]),
];

/* ======================================================================= Level 5 */

export const priceCost = (R) => [
  ['Product', 'Price', 'Cost', 'Margin', '', 'Band'],
  ...[[0, 39, 18.5], [1, 45, 22], [2, 24, 9.8], [3, 32, 12.5], [4, 14, 3.4], [5, 19, 4.1], [6, 58, 27], [7, 36, 15.5]].map(([p, v, c]) => [PRODUCTS[p], { v: money(R, v), fmt: 'currency' }, { v: money(R, c), fmt: 'currency' }]),
];
const QS = [['Q1', 'Cookware', 1200], ['Q1', 'Tableware', 800], ['Q1', 'Linens', 450], ['Q2', 'Cookware', 1350], ['Q2', 'Storage', 300], ['Q2', 'Tableware', 950], ['Q3', 'Linens', 500], ['Q3', 'Cookware', 1100],
  ['Q3', 'Storage', 420], ['Q4', 'Cookware', 2100], ['Q4', 'Tableware', 1600], ['Q4', 'Linens', 900], ['Q4', 'Storage', 650], ['Q1', 'Storage', 280], ['Q2', 'Linens', 410], ['Q3', 'Tableware', 870]];
export const quarterSales = (R) => [['Quarter', 'Category', 'Revenue'], ...QS.map(([q, c, v]) => [q, c, { v: money(R, v), fmt: 'currency' }])];
export const twoStores = () => [
  ['Order', 'Product', 'Units', '', 'Order', 'Product', 'Units', '', 'Product', 'Category'],
  ['N-101', PRODUCTS[0], 6, '', 'S-201', PRODUCTS[3], 20, '', PRODUCTS[0], 'Cookware'], ['N-102', PRODUCTS[3], 12, '', 'S-202', PRODUCTS[5], 15, '', PRODUCTS[1], 'Cookware'],
  ['N-103', PRODUCTS[4], 30, '', 'S-203', PRODUCTS[1], 4, '', PRODUCTS[3], 'Tableware'], ['N-104', PRODUCTS[1], 3, '', 'S-204', PRODUCTS[4], 25, '', PRODUCTS[4], 'Linens'],
  ['', '', '', '', '', '', '', '', PRODUCTS[5], 'Storage'],
];
export const salesWide = () => [
  ['Product', 'Jan', 'Feb', 'Mar', '', 'Product', 'Category'],
  [PRODUCTS[0], 120, 135, 160, '', PRODUCTS[0], 'Cookware'], [PRODUCTS[1], 80, 72, 95, '', PRODUCTS[1], 'Cookware'], [PRODUCTS[3], 210, 190, 240, '', PRODUCTS[3], 'Tableware'],
  [PRODUCTS[4], 300, 280, 330, '', PRODUCTS[4], 'Linens'], [PRODUCTS[5], 150, 165, 140, '', PRODUCTS[5], 'Storage'],
];
const SKUS = [['TB-101', PRODUCTS[0], 'Cookware'], ['TB-102', PRODUCTS[1], 'Cookware'], ['TB-205', PRODUCTS[3], 'Tableware'], ['TB-310', PRODUCTS[4], 'Linens'], ['TB-412', PRODUCTS[5], 'Storage']];
export const factAndDim = (R) => [
  ['Order', 'SKU', 'Store', 'Revenue', 'Category', '', 'SKU', 'Category', '', 'Category', 'Revenue'],
  ...[[1, 0, 'North', 468], [2, 2, 'South', 960], [3, 1, 'North', 225], [4, 3, 'West', 420], [5, 4, 'South', 380], [6, 0, 'West', 702], [7, 2, 'North', 640], [8, 3, 'South', 560], [9, 1, 'West', 405], [10, 4, 'North', 152], [11, 2, 'West', 320], [12, 0, 'South', 390]]
    .map(([n, k, st, v], i) => [`SO-90${String(n).padStart(2, '0')}`, SKUS[k][0], st, { v: money(R, v), fmt: 'currency' }, '', '', ...(i < 5 ? [SKUS[i][0], SKUS[i][2]] : ['', '']), '', ...(i < 4 ? [['Cookware', 'Tableware', 'Linens', 'Storage'][i]] : [])]),
];
export const modelTables = (R) => ({
  sales: [['Order', 'SKU', 'Store', 'Revenue'], ...[[1, 0, 'S1', 468], [2, 2, 'S2', 960], [3, 1, 'S1', 225], [4, 3, 'S3', 420], [5, 4, 'S2', 380], [6, 0, 'S3', 702], [7, 2, 'S1', 640], [8, 3, 'S2', 560]].map(([n, k, st, v]) => [`SO-90${String(n).padStart(2, '0')}`, SKUS[k][0], st, { v: money(R, v), fmt: 'currency' }])],
  products: [['SKU', 'Product', 'Category'], ...SKUS],
  stores: [['Store', 'City', 'Region'], ['S1', R.cities[0], 'North'], ['S2', R.cities[1], 'South'], ['S3', R.cities[2], 'West']],
});
export const orderNotes = () => [
  ['Note', 'Order', 'Email', 'Shareable note'],
  ['Order SO-5501: 4 kettles for jordan@example.com'], ['SO-5502 shipped late, contact maria.s@example.com'], ['Refund for SO-5503 sent to aisha@example.com'],
  ['Customer daniel.k@example.com asked about SO-5504'], ['SO-5505 (gift) to hannah@example.com'], ['Duplicate of SO-5506, reply to marcus@example.com'],
  ['emily@example.com wants SO-5507 split in two'], ['SO-5508 paid by tyler@example.com'],
];
export const trustModel = (R) => [
  ['', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Total'],
  ['Revenue', ...[21400, 19850, 23600, 24900, 26300, 25100].map((v) => ({ v: money(R, v), fmt: 'currency' })), '=SUM(B2:G2)'],
  ['Costs', ...[15200, 14100, 16900, 17400, 18800, 17600].map((v) => ({ v: money(R, v), fmt: 'currency' })), '=SUM(B3:G3)'],
  ['Profit', '=B2-B3', '=C2-C3', '=D2-D3', { v: money(R, 5200), fmt: 'currency' }, '=F2-F3', '=G2-G3', '=SUM(B4:G4)'],
  ['Formula?'], [], ['Check'],
];
export const dailySales = (R) => [
  ['Date', 'Sales', 'Rolling 7 days (OFFSET)', 'Rolling 7 days (plain SUM)'],
  ...[310, 280, 295, 330, 410, 520, 480, 300, 290, 315, 340, 430, 545, 500, 320, 305, 300, 355, 445, 560, 515, 330, 310, 325, 360, 470, 590, 540, 345, 330]
    .map((v, i) => [new Date(Date.UTC(2026, 5, i + 1)).toISOString().slice(0, 10), { v: money(R, v), fmt: 'currency' }]),
];
export const macroStock = (R) => [
  ['Product', 'Units', 'Unit cost', 'Stock value', 'Flag', 'Reorder at'],
  ...[[0, 34, 18.5, 40], [1, 12, 22, 25], [2, 58, 9.8, 30], [3, 140, 6.25, 60], [4, 18, 3.4, 50], [5, 75, 4.1, 40], [6, 8, 27, 15], [7, 22, 15.5, 20]]
    .map(([p, u, c, ro]) => [PRODUCTS[p], u, { v: money(R, c), fmt: 'currency' }, '', '', ro]),
];
export const macroReport = (R) => [
  ['Region', 'Rep', 'Orders', 'Revenue'],
  ...[[0, 0, 42, 18400], [1, 1, 57, 26300], [2, 2, 33, 12900], [3, 3, 61, 31200], [0, 4, 48, 21700], [1, 5, 39, 15800], [2, 6, 52, 24100], [3, 7, 45, 19900]]
    .map(([c, p, o, v]) => [R.cities[c], R.people[p], o, money(R, v)]),
];
/* Level 5 capstone: messy raw data */
const RAW = [['2026-01-05', '  jordan ellis', 'Order TB-101 x4', 156], ['2026-01-09', 'MARIA SANTOS ', 'tb-205 mugs (12)', 384], ['2026-01-14', 'tyler  brooks', 'Gift wrap TB-310', 70],
  ['2026-01-22', 'Aisha grant', 'TB-412 jars', 228], ['2026-01-28', ' daniel kim', 'Reorder TB-102', 225], ['2026-02-03', 'hannah WRIGHT', 'TB-205 set', 160],
  ['2026-02-07', 'marcus lee', 'TB-101 and TB-310', 195], ['2026-02-12', 'EMILY CARTER', 'Return? no – TB-412', 95], ['2026-02-19', 'jordan ellis ', 'TB-310 towels x10', 140],
  ['2026-02-25', 'maria santos', 'TB-102 skillet', 45], ['2026-03-02', ' tyler brooks', 'TB-205 x20', 640], ['2026-03-06', 'aisha  grant', 'TB-101 kettle', 39],
  ['2026-03-11', 'Daniel Kim', 'TB-412 x6', 114], ['2026-03-17', 'HANNAH wright', 'TB-310', 14], ['2026-03-23', 'marcus LEE', 'Bulk TB-102 x8', 360], ['2026-03-30', 'emily carter', 'TB-205', 32]];
export const rawOrders = (R) => [['Date', 'Customer', 'Note', 'Amount', 'Customer (clean)', 'SKU', 'Month', '', 'Month', 'Revenue'],
  ...RAW.map(([d, c, n, v], i) => [d, c, n, { v: money(R, v), fmt: 'currency' }, ...(i === 6 ? ['', '', '', '', 'Check'] : [])])];

/* ======================================================================= Story chapter 4: Black Friday (US) */
const usd = (v) => ({ v, fmt: 'currency' });
export const ch4Months = [
  ['Month', 'Units'],
  ...[1800, 1760, 1890, 1940, 2060, 2090, 2120, 2230, 2290, 2380].map((u, i) => [`2026-${String(i + 1).padStart(2, '0')}-01`, u]),
  ['2026-11-01'], ['2026-12-01'],
];
export const ch4Stock = [
  ['Product', 'Supplier', 'On hand', 'Daily demand', 'Daily std dev', 'Lead time (days)', 'Safety stock', 'Reorder point', 'Status', '', 'Service level', { v: 0.95, fmt: 'percent' }],
  ['Copper kettle', 'Quillfield Metals', 400, 22, 6, 14], ['Cast-iron skillet', 'Quillfield Metals', 300, 15, 5, 14],
  ['Ceramic mug set', 'Larkspur Ceramics', 700, 40, 12, 10], ['Linen tea towels', 'Orrin & Vale Textiles', 600, 55, 15, 7],
  ['Glass storage jars', 'Fennimore Glassworks', 500, 30, 9, 12],
];
export const ch4Loan = [
  ['Loan amount', usd(180000), '', 'Year', 'Cash flow', '', 'Discount rate', { v: 0.09, fmt: 'percent' }],
  ['Annual interest rate', { v: 0.075, fmt: { type: 'percent', decimals: 1 } }, '', 0, usd(-180000), '', 'NPV'],
  ['Years', 5, '', 1, usd(46000)], ['', '', '', 2, usd(48000)], ['Monthly payment', '', '', 3, usd(50000)], ['', '', '', 4, usd(52000)], ['', '', '', 5, usd(54000)],
];
export const ch4Ship = [
  ['Cost per unit', 'Northeast', 'Midwest', 'West Coast', 'Capacity'],
  ['East warehouse', usd(2), usd(3), usd(7), 600], ['West warehouse', usd(6), usd(3.5), usd(2.5), 500], [],
  ['Units to ship', 'Northeast', 'Midwest', 'West Coast', 'Shipped'],
  ['East warehouse', 400, 150, 50], ['West warehouse', 0, 150, 300],
  ['Received', '=SUM(B6:B7)', '=SUM(C6:C7)', '=SUM(D6:D7)'], ['Demand', 400, 300, 350], [],
  ['Total shipping cost'],
];

/* ======================================================================= Story chapter 5: The Board Meeting (US) */
export const ch5Orders = [
  ['Order', 'SKU', 'Revenue', '', 'Ref', 'Note', 'Amount', 'SKU', '', 'Order', 'SKU', 'Revenue'],
  ['TB-9001', 'TB-101', usd(468), '', 'FK-301', '2x tb-205 mug set', usd(64)], ['TB-9002', 'TB-205', usd(640), '', 'FK-302', 'TB-101 copper kettle', usd(39)],
  ['TB-9003', 'TB-310', usd(280), '', 'FK-303', 'gift: TB-310 towels x5', usd(70)], ['TB-9004', 'TB-412', usd(380), '', 'FK-304', 'tb-412 jars (6)', usd(114)],
  ['TB-9005', 'TB-102', usd(450), '', 'FK-305', 'Skillet TB-102', usd(45)], ['TB-9006', 'TB-205', usd(512), '', 'FK-306', 'tb-205 x3', usd(96)],
];
export const ch5Catalog = [
  ['SKU', 'Product', 'Price', 'Tinbrook cost', 'Ferncastle cost', 'Tinbrook margin', 'Ferncastle margin'],
  ['TB-101', 'Copper kettle', usd(39), usd(18.5), usd(23)], ['TB-102', 'Cast-iron skillet', usd(45), usd(22), usd(27)], ['TB-205', 'Ceramic mug set', usd(32), usd(12.5), usd(16)],
  ['TB-310', 'Linen tea towels', usd(14), usd(3.4), usd(5.2)], ['TB-412', 'Glass storage jars', usd(19), usd(4.1), usd(6.5)], [],
  ['Average', '', '', '', '', '=AVERAGE(F2:F6)', '=AVERAGE(G2:G6)'],
];
export const ch5Sales = [
  ['Month', 'Store', 'Revenue'],
  ...[['2026-10', 'Tinbrook', 41800], ['2026-10', 'Ferncastle', 6200], ['2026-11', 'Tinbrook', 63500], ['2026-11', 'Ferncastle', 9100], ['2026-12', 'Tinbrook', 57900], ['2026-12', 'Ferncastle', 8700],
    ['2026-10', 'Tinbrook', 3900], ['2026-11', 'Tinbrook', 5200], ['2026-12', 'Ferncastle', 1400], ['2026-12', 'Tinbrook', 4600]].map(([m, s, v]) => [m, s, usd(v)]),
];

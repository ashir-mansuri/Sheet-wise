/* Region packs (regions.js): currency, number grouping, date style, tax, names and places.
 * Datasets are written once in US dollars; money() converts amounts for each region.
 * All people, places and companies in datasets are illustrative; company names are invented.
 */
import { formatValue, formatDate, dateToSerial } from './engine.js';

export const REGIONS = {
  US: {
    id: 'US', label: 'United States', short: 'US',
    intl: 'en-US', decimal: '.', group: ',', grouping: 'western',
    currency: '$', currencyCode: 'USD', currencyAfter: false,
    dateOrder: 'MDY', dateSep: '/', dateFmt: 'MM/DD/YYYY',
    moneyScale: 1, moneyDecimals: 2, weightUnit: 'lb',
    tax: { name: 'Sales tax', rate: 0.07, note: 'Example rate. Real US sales tax varies by state and city.' },
    people: ['Jordan Ellis', 'Maria Santos', 'Tyler Brooks', 'Aisha Grant', 'Daniel Kim', 'Hannah Wright', 'Marcus Lee', 'Emily Carter'],
    cities: ['Columbus', 'Austin', 'Denver', 'Atlanta', 'Phoenix', 'Seattle', 'Chicago', 'Boston'],
  },
  IN: {
    id: 'IN', label: 'India', short: 'India',
    intl: 'en-IN', decimal: '.', group: ',', grouping: 'indian',
    currency: '₹', currencyCode: 'INR', currencyAfter: false,
    dateOrder: 'DMY', dateSep: '-', dateFmt: 'DD-MM-YYYY',
    moneyScale: 20, moneyDecimals: 0, weightUnit: 'kg',
    tax: { name: 'GST', rate: 0.18, note: 'Example rate. GST slabs depend on the product.' },
    people: ['Aarav Mehta', 'Priya Nair', 'Rohan Iyer', 'Ananya Rao', 'Vikram Das', 'Meera Joshi', 'Arjun Pillai', 'Sneha Kulkarni'],
    cities: ['Pune', 'Mumbai', 'Chennai', 'Jaipur', 'Kochi', 'Ahmedabad', 'Indore', 'Lucknow'],
  },
  EU: {
    id: 'EU', label: 'Europe', short: 'Europe',
    intl: 'de-DE', decimal: ',', group: '.', grouping: 'western',
    currency: '€', currencyCode: 'EUR', currencyAfter: true,
    dateOrder: 'DMY', dateSep: '.', dateFmt: 'DD.MM.YYYY',
    moneyScale: 1, moneyDecimals: 2, weightUnit: 'kg',
    tax: { name: 'VAT', rate: 0.2, note: 'Example rate. VAT rates differ by country and product.' },
    people: ['Lena Fischer', 'Luca Romano', 'Sofia Novak', 'Jonas Berg', 'Emma Laurent', 'Mateo Garcia', 'Anna Kowalska', 'Pieter de Vries'],
    cities: ['Lyon', 'Munich', 'Milan', 'Rotterdam', 'Porto', 'Vienna', 'Krakow', 'Ghent'],
  },
};

export const DEFAULT_REGION_ID = 'US';
export const region = (id) => REGIONS[id] || REGIONS[DEFAULT_REGION_ID];

/** Convert a US-dollar amount from a dataset into the region's money. */
export function money(R, usd) {
  const v = usd * R.moneyScale;
  const f = 10 ** R.moneyDecimals;
  return Math.round(v * f) / f;
}

export const fmtMoney = (R, v, decimals = 2) => formatValue(v, { type: 'currency', decimals: R.moneyDecimals === 0 && Number.isInteger(v) ? 0 : decimals }, R);
export const fmtNumber = (R, v, decimals = 0) => formatValue(v, { type: 'number', decimals }, R);
export const fmtPercent = (R, v, decimals = 0) => formatValue(v, { type: 'percent', decimals }, R);
export function fmtDateISO(R, iso) {
  const [y, m, d] = iso.split('-').map(Number);
  return formatDate(dateToSerial(y, m, d), R);
}

/**
 * Fill region tokens in lesson and story text:
 * {cur} {money:1234.5} {num:123456} {pct:0.125} {date:2026-01-15} {dateFmt} {tax} {taxl} (mid-sentence) {taxRate}
 * {m:1000} (the raw amount, for formulas) {city:0} {person:0} {unit} {badDate} and {var} from the vars object.
 */
export function fillText(text, R, vars = {}) {
  if (typeof text !== 'string') return text;
  return text.replace(/\{([a-zA-Z]+)(?::([^}]+))?\}/g, (whole, key, arg) => {
    switch (key) {
      case 'cur': return R.currency;
      case 'money': return fmtMoney(R, money(R, Number(arg)));
      case 'm': return String(money(R, Number(arg)));
      case 'num': return fmtNumber(R, Number(arg), (String(arg).split('.')[1] || '').length);
      case 'pct': return fmtPercent(R, Number(arg), Math.max(0, (String(Number(arg) * 100).split('.')[1] || '').length));
      case 'date': return fmtDateISO(R, arg);
      case 'dateFmt': return R.dateFmt;
      case 'tax': return R.tax.name;
      case 'taxl': return /^[A-Z][a-z]/.test(R.tax.name) ? R.tax.name[0].toLowerCase() + R.tax.name.slice(1) : R.tax.name; // mid-sentence: "sales tax", "GST", "VAT"
      case 'taxRate': return fmtPercent(R, R.tax.rate, 0);
      case 'city': return R.cities[Number(arg) % R.cities.length];
      case 'person': return R.people[Number(arg) % R.people.length];
      case 'unit': return R.weightUnit;
      case 'dec': return R.decimal;
      case 'badDate': return R.dateOrder === 'MDY' ? '15/02/2026' : ['02', '15', '2026'].join(R.dateSep);
      default: return key in vars ? String(vars[key]) : whole;
    }
  });
}

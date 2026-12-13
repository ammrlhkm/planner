/**
 * Accounts panel in the app: month-end balances from the "Net Worth" tab, plus the Recurring tab's
 * posted amounts, so the app can keep each account up to date between month-ends:
 *     live balance = latest Net Worth figure + transactions, transfers and recurring items after it.
 *
 * Install (once):
 *   1. Paste this file into the planner's Apps Script project as a script file "netWorth".
 *   2. In getData(), add one property to the object it returns:
 *          netWorth: getNetWorth_(),
 *   3. Deploy → Manage deployments → edit the web app → Version: New version → Deploy
 *      (the URL stays the same, so the phone needs no change).
 *
 * "Latest" = the last month column where "Net Worth (RM)" has a value, so every figure
 * comes from the same month. Display text is sent as the sheet formats it (€, RM, g).
 */
function getNetWorth_() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName('Net Worth');
  if (!sh) return null;
  const n = Math.min(sh.getLastRow(), 80) - 3;            // from the header row (row 4)
  if (n < 2) return null;
  const rng = sh.getRange(4, 2, n, 14);                    // B: label, C..O: Dec (opening) .. Dec
  const v = rng.getValues(), d = rng.getDisplayValues();
  const nw = v.findIndex(r => String(r[0]).trim() === 'Net Worth (RM)');
  if (nw < 0) return null;
  let c = 0;
  for (let k = 13; k >= 1; k--) if (typeof v[nw][k] === 'number') { c = k; break; }
  if (!c) return null;

  const rateRow = v.findIndex(r => /^1 EUR to MYR$/i.test(String(r[0]).trim()));
  const out = {
    asOf: d[0][c], asOfKey: monthKey_(v[0][c], d[0][c], tz),
    rate: rateRow >= 0 && typeof v[rateRow][c] === 'number' ? v[rateRow][c] : null,
    groups: [], summary: [], recurring: readRecurringFlows_(ss, tz),
  };
  let g = null;
  for (let r = 1; r < n; r++) {
    const label = String(d[r][0]).trim();
    if (!label) continue;
    if (/^NET WORTH HISTORY/i.test(label)) break;
    const isSection = label === label.toUpperCase() && !d[r].slice(1).some(Boolean);
    if (isSection) { g = label === 'SUMMARY' ? null : {name: label, items: [], total: null}; if (g) out.groups.push(g); continue; }
    const cell = {name: label, value: typeof v[r][c] === 'number' ? v[r][c] : null, text: d[r][c]};
    if (!g) { if (/^Net Worth \((RM|EUR)\)$/.test(label)) out.summary.push(cell); continue; }
    if (/^Total/i.test(label)) g.total = cell; else g.items.push(cell);
  }
  return out;
}

/** Recurring tab: per item, the amounts entered in each month column. [{item, cat, account, flows:[{key, amount}]}] */
function readRecurringFlows_(ss, tz) {
  const sh = ss.getSheetByName('Recurring');
  if (!sh) return [];
  const rng = sh.getRange('B5:T40');                       // row 5 = header; B item, C category, D account, G.. months
  const v = rng.getValues(), d = rng.getDisplayValues();
  const keys = v[0].map((h, k) => (k >= 5 ? monthKey_(h, d[0][k], tz) : ''));
  const out = [];
  for (let r = 1; r < v.length; r++) {
    const item = String(d[r][0]).trim();
    if (/^Total/i.test(item)) break;
    if (!item || !String(d[r][2]).trim()) continue;
    const flows = [];
    for (let k = 5; k < keys.length; k++) if (keys[k] && typeof v[r][k] === 'number' && v[r][k]) flows.push({key: keys[k], amount: v[r][k]});
    if (flows.length) out.push({item: item, cat: String(d[r][1]).trim(), account: String(d[r][2]).trim(), flows: flows});
  }
  return out;
}

/** A month header (a date, or text like "Jan 27") → "2027-01"; '' if it isn't one. */
function monthKey_(val, txt, tz) {
  if (val instanceof Date) return Utilities.formatDate(val, tz, 'yyyy-MM');
  const m = String(txt).trim().match(/^([A-Za-z]{3})[a-z]*\.?\s+'?(\d{2}|\d{4})$/);
  if (!m) return '';
  const mi = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'].indexOf(m[1].toLowerCase());
  if (mi < 0) return '';
  const y = m[2].length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
  return y + '-' + ('0' + (mi + 1)).slice(-2);
}

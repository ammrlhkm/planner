/**
 * Accounts panel in the app: latest month-end balances from the "Net Worth" tab.
 *
 * Install (once):
 *   1. Paste this function into the planner's Apps Script project (Extensions → Apps Script).
 *   2. In getData(), add one property to the object it returns:
 *          netWorth: getNetWorth_(),
 *   3. Deploy → Manage deployments → edit the web app → Version: New version → Deploy
 *      (the URL stays the same, so the phone needs no change).
 *
 * "Latest" = the last month column where "Net Worth (RM)" has a value, so every figure
 * comes from the same month. Display text is sent as the sheet formats it (€, RM, g).
 */
function getNetWorth_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Net Worth');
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

  const out = {asOf: d[0][c], groups: [], summary: []};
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

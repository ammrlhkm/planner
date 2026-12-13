/**
 * Accounts panel in the app: the latest column of the "Net Worth" tab (its € rows come from
 * Cash Flow → BALANCE CHECK, which Code.gs keeps in step with every entry the app saves), this
 * month's Balance check Difference, and the Recurring tab's items (to spot the monthly transfer).
 * Script file "netWorth" next to Code.gs, whose getData() sends getNetWorth_().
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
    groups: [], summary: [], recurring: readRecurringFlows_(ss, tz), check: readBalanceCheck_(ss, tz),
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

/* ------------------------------------------------------------------ */
/* Net worth tab in the app: every account × month, and the history    */
/* ------------------------------------------------------------------ */

/** Simple typed arithmetic such as "=968.81+0.58" counts as an input, not a formula. */
function isInputFormula_(fx) { return !fx || /^=[\d\s.+\-*\/()]+$/.test(fx); }

/**
 * The Net Worth tab for the app's Net worth screen:
 *   months  [{key, label}] of the planner columns (C..O)
 *   groups  [{name, cur, rows:[{name, unit, vals[], input[]}], total:{name, vals[]}}]
 *           (€ rows are edited in Cash Flow → Balance check, so they count as inputs)
 *   totals  {rm[], eur[], rate[]} per month
 *   history [{key, label, rm}] from NET WORTH HISTORY (Aug 2024 onwards)
 */
function getNetWorthDetail() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName(BAL.NW);
  if (!sh) return null;
  const n = Math.min(sh.getLastRow(), 200) - 3;
  const rng = sh.getRange(4, 2, n, 14);
  const v = rng.getValues(), d = rng.getDisplayValues(), f = rng.getFormulas();
  const keys = v[0].slice(1).map((x, i) => monthKey_(x, d[0][i + 1], tz));
  const out = { months: keys.map((k, i) => ({ key: k, label: d[0][i + 1] })), current: currentCol_(keys, tz),
    groups: [], totals: {}, history: [] };
  let g = null, r;
  for (r = 1; r < n; r++) {
    const label = String(d[r][0]).trim();
    if (!label) continue;
    if (/^NET WORTH HISTORY/i.test(label)) break;
    if (label === label.toUpperCase() && !d[r].slice(1).some(Boolean)) {
      if (label === 'SUMMARY') { g = null; continue; }
      const m = label.match(/\b([A-Z]{3})\b/);
      g = { name: label, cur: m ? m[1] : null, rows: [], total: null };
      out.groups.push(g);
      continue;
    }
    const vals = v[r].slice(1).map(x => (typeof x === 'number' ? x : null));
    if (!g) {
      if (/^Net Worth \(RM\)$/i.test(label)) out.totals.rm = vals;
      if (/^Net Worth \(EUR\)$/i.test(label)) out.totals.eur = vals;
      if (/^1 EUR to MYR$/i.test(label)) out.totals.rate = vals;
      if (/^Planned path/i.test(label)) out.totals.plan = vals;
      continue;
    }
    if (/^Total/i.test(label)) { g.total = { name: label, vals: vals }; continue; }
    const unit = /\(g\)/i.test(label) ? 'g' : /price/i.test(label) ? 'RM/g' : g.cur || (/\(RM\)/.test(label) ? 'MYR' : '');
    g.rows.push({ name: label, unit: unit, vals: vals,
      input: g.cur === 'EUR' ? keys.map(() => true) : f[r].slice(1).map(isInputFormula_) });
  }
  for (; r < n; r++) if (String(d[r][0]).trim() === 'Month') break;
  if (r < n) {
    const col = d[r].findIndex(x => /^Net worth \(RM\)$/i.test(String(x).trim()));
    for (let i = r + 1; col > 0 && i < n; i++) {
      const lab = String(d[i][0]).trim();
      if (!lab) break;
      const k = monthKey_(v[i][0], lab, tz), x = v[i][col];
      if (k && typeof x === 'number') out.history.push({ key: k, label: lab, rm: x });
    }
  }
  return out;
}

/**
 * Save month-end figures. p = { key:'2027-01', values:[{group, cur, name, value}] } – value null clears.
 * € accounts go to Cash Flow → Balance check (Net Worth reads them); the rest to Net Worth itself.
 * Formula cells are left alone. Returns the refreshed getNetWorthDetail().
 */
function setMonthEnd(p) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  return withLock_(() => {
    const nb = nwBlock_(ss, tz), bb = balanceBlock_(ss, tz);
    if (!nb) throw new Error('Net Worth tab not found.');
    const ci = nb.keys.indexOf(p.key), bci = bb ? bb.keys.indexOf(p.key) : -1;
    if (ci < 0) throw new Error('That month is not in the Net Worth tab.');
    const write = (cell, value) => {
      if (!isInputFormula_(cell.getFormula())) return;
      if (value === null || value === '' || value === undefined) cell.clearContent(); else cell.setValue(Number(value));
    };
    (p.values || []).forEach(x => {
      if (x.cur === 'EUR') {
        const r = bb ? bb.labels.indexOf(String(x.name).replace(/\s*\(EUR\)$/i, '')) : -1;
        if (r >= 0 && bci >= 0) write(bb.sh.getRange(bb.firstRow + r, bb.firstCol + bci), x.value);
        return;
      }
      let group = '';
      for (let i = 1; i < nb.end; i++) {
        const label = String(nb.d[i][0]).trim();
        if (!label) continue;
        if (label === label.toUpperCase() && !nb.d[i].slice(1).some(Boolean)) { group = label; continue; }
        if (group === x.group && label === x.name) { write(nb.sh.getRange(nb.row0 + i, nb.col0 + ci), x.value); break; }
      }
    });
    SpreadsheetApp.flush();
    return getNetWorthDetail();
  });
}

/**
 * Transfers between your own accounts – "Transfers" tab, created on first use.
 * Script file "transfers" next to Code.gs (which lists the actions and sends the rows in getData).
 *
 * Each transfer moves the two accounts' balances (Balance check / Net Worth, see Code.gs). Modes:
 *   none     between accounts of one currency – Cash Flow unchanged, Difference unchanged.
 *   monthly  the Recurring "Transfer to MYR": fills that item's cell for the month in Recurring
 *            (if still empty), so Cash Flow counts the saving while the € leaves the account.
 *   saving   an extra one-off € → MYR: also posted to Transactions as "Transfer to MYR" (Saving),
 *            linked by ref, so deleting the transfer removes that line too.
 * Money leaving € accounts for another currency must be monthly or saving, or Difference would drift.
 */
const TR = {
  SHEET: 'Transfers',
  FIRST_ROW: 5,
  SAVING_CAT: 'Transfer to MYR',
  MONTHLY_TAG: 'Monthly transfer (Recurring)',          // start of Notes for a monthly transfer
  COL: { DATE: 2, FROM: 3, TO: 4, AMT: 5, CUR: 6, REC: 7, RCUR: 8, NOTES: 9, REF: 10 },   // B..J
};

/** p = { cid, date, from, to, amount, cur, received?, rcur (To's currency), notes?, mode: none|monthly|saving } */
function addTransfer(p) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const L = readLists_(ss);
  const from = String(p.from || '').trim();
  const to = String(p.to || '').trim();
  const cur = String(p.cur || 'EUR').trim().toUpperCase();
  const rcur = String(p.rcur || cur).trim().toUpperCase();
  const amt = round2_(p.amount);
  const rec = round2_(p.received || 0);
  const mode = p.mode === 'monthly' || p.mode === 'saving' ? p.mode : p.saving ? 'saving' : 'none';
  const saving = mode === 'saving';
  let notes = String(p.notes || '').trim();
  if (mode === 'monthly' && notes.indexOf(TR.MONTHLY_TAG) !== 0) notes = TR.MONTHLY_TAG + (notes ? ' · ' + notes : '');
  const recv = rec || (rcur === cur ? amt : 0);

  checkDate_(p.date);
  if (!from || !to) throw new Error('Pick both accounts.');
  if (from === to) throw new Error('Pick two different accounts.');
  if (!(amt > 0)) throw new Error('Enter the amount.');
  if (!/^[A-Z]{3}$/.test(cur) || !/^[A-Z]{3}$/.test(rcur)) throw new Error('Currency must be a 3-letter code.');
  if (rec < 0) throw new Error('The received amount cannot be negative.');
  if (rcur !== cur && !(rec > 0)) throw new Error('Enter the amount received.');
  const leavesEur = cur === 'EUR' && rcur !== 'EUR' && L.accounts.indexOf(from) >= 0;
  if (leavesEur && mode === 'none') throw new Error('Choose Monthly or Extra saving, so Cash Flow records the money leaving.');
  if (mode !== 'none') {
    if (!leavesEur) throw new Error('Only a € transfer from a payment account to another currency can be Monthly or a saving.');
    if (!L.cats.some(c => c.name === TR.SAVING_CAT)) throw new Error('Category "' + TR.SAVING_CAT + '" is missing in Settings.');
  }

  return withLock_(() => once_(p.cid, () => {
    const sh = ensureTransfers_(ss);
    const C = TR.COL;
    const ref = String(p.cid || Utilities.getUuid()).replace(/[^0-9a-z]/gi, '').slice(-8).toLowerCase();
    const row = readTransfers_(ss, tz).last + 1;
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
    sh.getRange(row, C.DATE).setValue(Utilities.parseDate(p.date, tz, 'yyyy-MM-dd'));
    sh.getRange(row, C.FROM, 1, 8).setValues([[from, to, amt, cur, rec || '', rec ? rcur : '', notes, ref]]);

    let tx = null;
    if (saving) {      // writeTx_ also takes the € from the account's balance
      tx = writeTx_(ss, tz, {
        date: p.date, cat: TR.SAVING_CAT, account: from, trip: '', item: 'Transfer → ' + to, amount: amt,
        notes: 'Transfer' + (rec ? ' · received ' + rec.toFixed(2) + ' ' + rcur : '') + ' · ref ' + ref,
      });
    } else {
      if (mode === 'monthly') postRecurringTransfer_(ss, tz, from, p.date.slice(0, 7), amt, 1);
      moveAccount_(ss, tz, from, cur, -amt);
    }
    moveAccount_(ss, tz, to, rcur, recv);
    SpreadsheetApp.flush();
    return { entry: { row: row, date: p.date, from: from, to: to, amount: amt, cur: cur, received: rec,
      rcur: rec ? rcur : '', notes: notes, ref: ref }, tx: tx };
  }));
}

/** Delete a transfer (rows below move up); its linked Transactions line goes too. expect = { from, amount } */
function deleteTransfer(row, expect) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  return withLock_(() => {
    const t = readTransfers_(ss, tz);
    const cur = t.rows.filter(r => r.row === row)[0];
    if (!cur || (expect && (cur.from !== expect.from || Math.abs(cur.amount - Number(expect.amount)) > 0.001))) {
      throw new Error('That row changed in the sheet – refresh and try again.');
    }
    let linked = null;
    if (cur.ref) {
      const tx = readTx_(ss, tz);
      linked = tx.rows.filter(r => /^Transfer\b/.test(r.notes) && r.notes.indexOf('ref ' + cur.ref) >= 0)[0];
      if (linked) deleteTxRow_(ss, linked.row, tx.last);    // gives the € back to the account
    }
    if (!linked) {
      if (cur.notes.indexOf(TR.MONTHLY_TAG) === 0) postRecurringTransfer_(ss, tz, cur.from, cur.date.slice(0, 7), cur.amount, -1);
      moveAccount_(ss, tz, cur.from, cur.cur, cur.amount);
    }
    const toCur = cur.rcur || cur.cur;
    moveAccount_(ss, tz, cur.to, toCur, -(cur.received || (toCur === cur.cur ? cur.amount : 0)));
    const sh = ensureTransfers_(ss);
    const C = TR.COL;
    const last = t.last;
    if (row < last) {
      const v = sh.getRange(row + 1, C.DATE, last - row, 9).getValues();
      sh.getRange(row, C.DATE, last - row, 9).setValues(v);
    }
    sh.getRange(last, C.DATE, 1, 9).clearContent();
    SpreadsheetApp.flush();
    return true;
  });
}

/** The Recurring "Transfer to MYR" row paid from this account: fill (dir 1, only if empty) or
 *  clear (dir −1, only if it still holds this amount) its cell for the month. */
function postRecurringTransfer_(ss, tz, from, key, amount, dir) {
  const sh = ss.getSheetByName(CFG.RECURRING_SHEET);
  if (!sh) return false;
  const rng = sh.getRange('B5:T40');                     // row 5 = header; B item, C category, D account, G.. months
  const v = rng.getValues(), d = rng.getDisplayValues();
  let k = -1;
  for (let j = 5; j < v[0].length; j++) if (monthKey_(v[0][j], d[0][j], tz) === key) { k = j; break; }
  if (k < 0) return false;
  for (let r = 1; r < v.length; r++) {
    if (/^Total/i.test(String(d[r][0]).trim())) break;
    if (String(d[r][1]).trim() !== TR.SAVING_CAT || String(d[r][2]).trim() !== from) continue;
    const cell = sh.getRange(5 + r, 2 + k);
    if (cell.getFormula() && !sumParts_(cell.getFormula())) return false;   // a typed sum "=a+b" counts as a value
    const cur = v[r][k];
    if (dir > 0) { if (cur === '' || cur === 0) { cell.setValue(amount); return true; } return false; }
    if (typeof cur === 'number' && Math.abs(cur - amount) < 0.005) { cell.clearContent(); return true; }
    return false;
  }
  return false;
}

function readTransfers_(ss, tz) {
  const sh = ss.getSheetByName(TR.SHEET);
  const first = TR.FIRST_ROW;
  if (!sh) return { rows: [], last: first - 1 };
  const n = Math.max(sh.getMaxRows() - first + 1, 1);
  const v = sh.getRange(first, TR.COL.DATE, n, 9).getValues();   // B..J
  const rows = [];
  let last = first - 1;
  for (let i = 0; i < v.length; i++) {
    const r = v[i];
    // B date, C from, D to, E amount, F cur, G received, H rcur, I notes, J ref
    if (r[0] === '' && r[1] === '' && r[2] === '' && r[3] === '') continue;
    last = first + i;
    rows.push({ row: first + i, date: toIso_(r[0], tz), from: String(r[1]), to: String(r[2]), amount: num_(r[3]),
      cur: String(r[4] || 'EUR').toUpperCase(), received: num_(r[5]), rcur: String(r[6]).toUpperCase(),
      notes: String(r[7]), ref: String(r[8]) });
  }
  return { rows: rows, last: last };
}

/** Creates the Transfers tab the first time it's needed. */
function ensureTransfers_(ss) {
  let sh = ss.getSheetByName(TR.SHEET);
  if (sh) return sh;
  const after = ss.getSheetByName(TL.SHEET) || ss.getSheetByName(CFG.TX_SHEET);
  sh = ss.insertSheet(TR.SHEET, after ? after.getIndex() : ss.getNumSheets());
  sh.setHiddenGridlines(true);
  sh.getRange('B1').setValue('Transfers').setFontSize(16).setFontWeight('bold');
  sh.getRange('B2').setValue('Money moved between your own accounts, filled by the Planner app. Not income or spending, so Cash Flow ignores it – except an extra € → MYR transfer marked as a saving, which also appears in Transactions as "Transfer to MYR".')
    .setFontColor('#6b7280');
  const head = ['Date', 'From', 'To', 'Amount', 'Currency', 'Received', 'Currency', 'Notes', 'Ref'];
  sh.getRange(4, 2, 1, head.length).setValues([head])
    .setFontWeight('bold').setBackground('#e6f4f2').setFontColor('#0f766e');
  sh.setFrozenRows(4);
  sh.getRange('B5:B').setNumberFormat('dd/mm/yyyy');
  sh.getRange('E5:E').setNumberFormat('#,##0.00');
  sh.getRange('G5:G').setNumberFormat('#,##0.00');
  const widths = { 1: 20, 2: 92, 3: 140, 4: 140, 5: 100, 6: 70, 7: 100, 8: 70, 9: 240, 10: 70 };
  Object.keys(widths).forEach(c => sh.setColumnWidth(Number(c), widths[c]));
  return sh;
}

/**
 * Transfers between your own accounts – "Transfers" tab, created on first use.
 *
 * Install (once):
 *   1. Paste this file into the planner's Apps Script project as a new script file "transfers".
 *   2. In Code.gs:
 *        ACTIONS – add:   addTransfer: addTransfer,
 *                         deleteTransfer: deleteTransfer,
 *        getData – add:   transfers: readTransfers_(ss, tz).rows,
 *   3. Deploy → Manage deployments → edit the web app → Version: New version → Deploy.
 *
 * A transfer only moves money between your accounts, so by default it is logged here and nowhere
 * else: Cash Flow is unchanged (the monthly Wise → MYR transfer already comes from Recurring).
 * With p.saving = true – an extra one-off € → MYR transfer – it is also posted to Transactions as
 * "Transfer to MYR" (Saving), linked by ref, so deleting the transfer removes that line too.
 */
const TR = {
  SHEET: 'Transfers',
  FIRST_ROW: 5,
  SAVING_CAT: 'Transfer to MYR',
  COL: { DATE: 2, FROM: 3, TO: 4, AMT: 5, CUR: 6, REC: 7, RCUR: 8, NOTES: 9, REF: 10 },   // B..J
};

/** p = { cid, date, from, to, amount, cur, received?, rcur?, notes?, saving? } */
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
  const notes = String(p.notes || '').trim();
  const saving = !!p.saving;

  checkDate_(p.date);
  if (!from || !to) throw new Error('Pick both accounts.');
  if (from === to) throw new Error('Pick two different accounts.');
  if (!(amt > 0)) throw new Error('Enter the amount.');
  if (!/^[A-Z]{3}$/.test(cur) || !/^[A-Z]{3}$/.test(rcur)) throw new Error('Currency must be a 3-letter code.');
  if (rec < 0) throw new Error('The received amount cannot be negative.');
  if (saving) {
    if (cur !== 'EUR' || L.accounts.indexOf(from) < 0) throw new Error('Only a € transfer from a payment account can count as a saving.');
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
    if (saving) {
      tx = writeTx_(ss, tz, {
        date: p.date, cat: TR.SAVING_CAT, account: from, trip: '', item: 'Transfer → ' + to, amount: amt,
        notes: 'Transfer' + (rec ? ' · received ' + rec.toFixed(2) + ' ' + rcur : '') + ' · ref ' + ref,
      });
    }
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
    if (cur.ref) {
      const tx = readTx_(ss, tz);
      const linked = tx.rows.filter(r => /^Transfer\b/.test(r.notes) && r.notes.indexOf('ref ' + cur.ref) >= 0)[0];
      if (linked) deleteTxRow_(ss, linked.row, tx.last);
    }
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

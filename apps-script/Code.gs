/**
 * Planner 2027 – Quick Expense API
 * ---------------------------------
 * Bound to the "Planner 2027" spreadsheet (Extensions → Apps Script).
 * Writes one-off entries to the Transactions tab and reads the totals the
 * sheet already calculates (Cash Flow, Travel, Settings) – the app never
 * does its own budget maths, so it always agrees with your Dashboard.
 *
 * Only the columns you normally type are written:
 *   B Date · D Category · E Item · F Amount · G Account · J Trip / Tag · K Notes
 * Formula columns (C Month, H Swile paid, I BP top-up) are never touched.
 *
 * Every entry written or deleted through the app also moves the matching account in
 * Cash Flow → BALANCE CHECK (current month) by the same amount the sheet balance moves,
 * so "Difference" stays where it was. See "Account balances" below.
 *
 * Other files in this project: netWorth.gs (Accounts panel), transfers.gs (Transfers tab).
 */

const CFG = {
  TX_SHEET: 'Transactions',
  TX_FIRST_ROW: 5,
  COL: { DATE: 2, CAT: 4, ITEM: 5, AMOUNT: 6, ACCOUNT: 7, SWILE: 8, TOPUP: 9, TRIP: 10, NOTES: 11 },

  SETTINGS_SHEET: 'Settings',
  CAT_RANGE: 'B21:E40',        // Category · Type · Group · Monthly budget
  ACCOUNT_RANGE: 'B50:B59',
  SWILE_LIMIT_CELL: 'C18',

  RECURRING_SHEET: 'Recurring',
  RECURRING_CAT_RANGE: 'C6:C30',

  TRAVEL_SHEET: 'Travel',
  TRIP_RANGE: 'B5:H19',         // Trip · Dates · Notes · Budget · Spent · Remaining · % used

  CASH_SHEET: 'Cash Flow',
};

/* ------------------------------------------------------------------ */
/* API entry – the installable app (hosted on GitHub Pages) talks here */
/* ------------------------------------------------------------------ */
/*
 * Deploy as Web app → Execute as: Me · Who has access: Anyone.
 * "Anyone" is needed so your phone app can reach it from github.io, but
 * nothing is readable or writable without your secret key: run setupKey()
 * once from the editor and copy the key from the log into the app.
 */

const ACTIONS = {
  getData: getData,
  addTx: addTx,
  deleteTx: deleteTx,
  addTripEntry: addTripEntry,
  deleteTripEntry: deleteTripEntry,
  setRecurring: setRecurring,
  convertSplitwise: convertSplitwise,
  addTransfer: addTransfer,
  deleteTransfer: deleteTransfer,
  getNetWorthDetail: getNetWorthDetail,
  setMonthEnd: setMonthEnd,
  saveShortcut: saveShortcut,
  deleteShortcut: deleteShortcut,
  setTheme: setTheme,
};

/** Per-request memo: Settings lists and the Balance check / Net Worth layout are read once per call. */
var MEMO_ = {};

function doPost(e) {
  let out;
  MEMO_ = {};
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    checkKey_(req.key);
    const fn = ACTIONS[req.action];
    if (!fn) throw new Error('Unknown action: ' + req.action);
    out = { ok: true, result: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Opening the URL in a browser just shows that the API is alive – no data. */
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'Planner 2027 API' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the editor (▶ Run). Creates your secret key and prints it in the log. */
function setupKey() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) {
    key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    props.setProperty('API_KEY', key);
  }
  Logger.log('Your secret key (paste it into the app):\n' + key);
  return key;
}

/** Run this if you ever need to lock out an old phone: makes a new key. */
function resetKey() {
  PropertiesService.getScriptProperties().deleteProperty('API_KEY');
  return setupKey();
}

function checkKey_(key) {
  const real = PropertiesService.getScriptProperties().getProperty('API_KEY');
  if (!real) throw new Error('No key set yet – run setupKey() in Apps Script.');
  if (typeof key !== 'string' || key.length !== real.length) throw new Error('Wrong key.');
  let diff = 0;
  for (let i = 0; i < real.length; i++) diff |= real.charCodeAt(i) ^ key.charCodeAt(i);
  if (diff) throw new Error('Wrong key.');
}

/* ------------------------------------------------------------------ */
/* Actions                                                             */
/* ------------------------------------------------------------------ */

/** Everything the app needs in one round trip. */
function getData() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  return {
    lists: readLists_(ss),
    tx: readTx_(ss, tz).rows,
    cash: readCash_(ss, tz),
    trips: readTrips_(ss, tz),
    tripLog: readTripLog_(ss, tz).rows,
    transfers: readTransfers_(ss, tz).rows,
    recurring: readRecurring_(ss, tz),
    netWorth: getNetWorth_(),
    shortcuts: getShortcuts_(),
    theme: PropertiesService.getUserProperties().getProperty('theme') || 'auto',
  };
}

/**
 * Add one transaction.
 * p = { date:'yyyy-MM-dd', cat, item, amount, account, trip?, notes?, cid? }
 */
function addTx(p) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const L = readLists_(ss);
  const amount = round2_(p.amount);
  const item = String(p.item || '').trim();
  const trip = String(p.trip || '').trim();

  checkDate_(p.date);
  // A refund (part of a payment coming back) is a negative line in the same category: it lowers the
  // cost there and puts the money back on the account.
  if (p.refund ? !(amount < 0) : !(amount > 0)) throw new Error(p.refund ? 'Enter the refund.' : 'Amount must be more than 0.');
  if (p.refund && p.account === 'Swile') throw new Error('Pick the account the refund came into (not Swile).');
  // Refund into a non-€ account (RM into CIMB …): that account moves in Net Worth; in Transactions the
  // category gets −€ and "Transfer to MYR" +€ on a € account, which cancel out there (like a settle-up).
  const into = p.refund && p.into ? String(p.into) : '';
  let icur = '';
  if (into) {
    icur = accountCur_(ss, L, into);
    if (!icur || icur === 'EUR') throw new Error('Pick the account the refund came into.');
    if (!(Number(p.received) > 0)) throw new Error('Enter the amount received in ' + icur + '.');
    if (!L.cats.some(c => c.name === TR.SAVING_CAT)) throw new Error('Category "' + TR.SAVING_CAT + '" is missing in Settings.');
  }
  if (!item) throw new Error('Item is empty.');
  if (!L.cats.some(c => c.name === p.cat)) throw new Error('Unknown category: ' + p.cat);
  if (L.accounts.indexOf(p.account) < 0) throw new Error('Unknown account: ' + p.account);
  if (trip && L.tripNames.indexOf(trip) < 0) throw new Error('Unknown trip: ' + trip);

  if (into) return withLock_(() => once_(p.cid, () => {
    const ref = Utilities.getUuid().replace(/-/g, '').slice(0, 8), rec = round2_(p.received), via = L.accounts[0];
    const t1 = writeTx_(ss, tz, { date: p.date, cat: p.cat, item: item, amount: amount, account: via, trip: trip,
      notes: String(p.notes || '').trim() + ' · received ' + icur + ' ' + rec.toFixed(2) + ' into ' + into + ' · ref ' + ref });
    writeTx_(ss, tz, { date: p.date, cat: TR.SAVING_CAT, item: 'Refund → ' + into, amount: -amount, account: via, trip: '',
      notes: 'Refund · into ' + into + ' · ref ' + ref });
    moveAccount_(ss, tz, into, icur, rec);
    return t1;
  }));
  return withLock_(() => once_(p.cid, () =>
    writeTx_(ss, tz, { date: p.date, cat: p.cat, item: item, amount: amount, account: p.account, trip: trip, notes: String(p.notes || '').trim() })));
}

/** Delete a transaction (rows below move up – formulas untouched). expect = { item, amount } */
function deleteTx(row, expect) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  return withLock_(() => {
    const t = readTx_(ss, tz);
    const cur = t.rows.filter(r => r.row === row)[0];
    if (!cur || (expect && (cur.item !== expect.item || Math.abs(cur.amount - Number(expect.amount)) > 0.001))) {
      throw new Error('That row changed in the sheet – refresh and try again.');
    }
    if (/\bref [0-9a-z]{4,}/i.test(cur.notes) && /Trip Log/.test(cur.notes)) {
      throw new Error('This is a trip exchange – delete it from the trip instead.');
    }
    if (/\bref [0-9a-z]{4,}/i.test(cur.notes) && /^Split:/.test(cur.notes)) {
      throw new Error('This is part of a split bill – delete it from the trip instead.');
    }
    if (/\bref [0-9a-z]{4,}/i.test(cur.notes) && /^Transfer\b/.test(cur.notes)) {
      throw new Error('This is part of a transfer – delete the transfer instead.');
    }
    if (/^Refund · into .* · ref \w+$/.test(cur.notes)) throw new Error('This is part of a refund – delete the refund line instead.');
    const m = cur.notes.match(/^Refund of .* · received ([A-Z]{3}) ([\d.]+) into (.+) · ref (\w+)$/);
    if (m) {   // refund into a non-€ account: remove its pair line and take the money back off the account
      const pair = t.rows.filter(r => r.notes === 'Refund · into ' + m[3] + ' · ref ' + m[4])[0];
      const rows = [row].concat(pair ? [pair.row] : []).sort((a, b) => b - a);
      let last = t.last;
      rows.forEach(r => { deleteTxRow_(ss, r, last); last--; });
      moveAccount_(ss, tz, m[3], m[1], -Number(m[2]));
      return true;
    }
    deleteTxRow_(ss, row, t.last);
    return true;
  });
}

/* ------------------------------------------------------------------ */
/* Trip wallets (Trip Log tab)                                         */
/* ------------------------------------------------------------------ */
/*
 * Exchange   € → foreign cash. Logged here AND in Transactions as Travel (+€),
 *            because that is when the euros leave your account.
 * Spend      paid from that cash. Logged here only (the € already left).
 * Reconvert  leftover cash → €. Logged here AND in Transactions as Travel (−€),
 *            so Cash Flow shows the exact net cost of the trip.
 * Adjust     cash count difference (+ missing / − extra) so the wallet closes at 0.00.
 *
 * Split bills (Splitwise, per trip and currency):
 * Spend + split, I paid   the whole bill leaves what I paid with (cash wallet, € card, MYR account);
 *                         my share = Spend (the cost), the others' part = Lent – friends owe it back.
 * Spend + split, other    my share = Spend with Account "Splitwise": a cost, nothing moves now,
 *                         I owe it until I settle up.
 * Settle from/into the cash wallet (Account empty): only the wallet moves – the € left at the exchange.
 * Paid from a non-€ account (e.g. RM from CIMB): Spend (+ Lent) with that account; the account moves
 *                         in Net Worth and Transactions gets Travel +€ / Transfer to MYR −€ (same € value):
 *                         the trip cost shows in Cash Flow, paid out of the money saved in Malaysia.
 * Settle                  friends pay back (amount > 0) or I pay (amount < 0), into/from any account:
 *                         € account → Travel −/+ € in Transactions; other currency (e.g. MYR) → that
 *                         account in Net Worth, plus Travel −€ / Transfer to MYR +€ (same € value, so
 *                         Cash Flow shows the trip cheaper and the money as saved to Malaysia).
 */

const TL = {
  SHEET: 'Trip Log',
  FIRST_ROW: 5,
  COL: { DATE: 2, TRIP: 3, TYPE: 4, ITEM: 5, CAT: 6, CUR: 7, AMT: 8, EUR: 9, VAL: 10, ACCT: 11, NOTES: 12, REF: 13 },
  TYPES: ['Spend', 'Exchange', 'Reconvert', 'Adjust', 'Lent', 'Settle'],
  SPLITWISE: 'Splitwise',
};

/**
 * p = { cid, date, trip, type, cur, amount (local), eur (Exchange/Reconvert; Settle to a non-€ account:
 *       its € value), account (Exchange/Reconvert/Settle; € card for a split I paid in €),
 *       received (Settle: amount in the account's currency), item, cat (Spend), notes,
 *       split: { total, by: 'me' | 'other' } (Spend) }
 * Returns { entry, entries, tx, txs } – entry/tx are the first of each (older app versions).
 */
function addTripEntry(p) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const L = readLists_(ss);
  const sh = ensureTripLog_(ss);
  upgradeTripLog_(sh);
  const type = String(p.type || '');
  const trip = String(p.trip || '').trim();
  const cur = String(p.cur || '').trim().toUpperCase();
  const amt = round2_(p.amount);
  const eur = round2_(p.eur || 0);
  const moves = type === 'Exchange' || type === 'Reconvert';
  const split = type === 'Spend' && p.split && (p.split.by === 'me' || p.split.by === 'other') ? p.split : null;
  const total = split ? round2_(p.split.total) : amt;
  const lent = split && split.by === 'me' ? round2_(total - amt) : 0;
  const received = round2_(p.received || 0);
  // Spend paid from a non-€ account (RM from CIMB, …)
  const payAcct = type === 'Spend' && !(split && split.by === 'other') && p.account && p.account !== TL.SPLITWISE ? String(p.account) : '';
  const pacur = payAcct ? accountCur_(ss, L, payAcct) : '';
  const fromAcct = !!pacur && pacur !== 'EUR';

  checkDate_(p.date);
  if (TL.TYPES.indexOf(type) < 0 || type === 'Lent') throw new Error('Unknown entry type.');
  if (L.tripNames.indexOf(trip) < 0) throw new Error('Pick a trip from the Travel tab.');
  if (!/^[A-Z]{3}$/.test(cur)) throw new Error('Currency must be a 3-letter code, e.g. SAR.');
  if (cur === 'EUR' && !(split || type === 'Settle')) throw new Error('Euro payments go to Transactions – choose "€ card / account".');
  if (type === 'Adjust' || type === 'Settle' ? amt === 0
      : split && split.by === 'me' ? !(amt >= 0 && total > 0) : !(amt > 0)) throw new Error('Enter the amount.');
  if (moves && !(eur > 0)) throw new Error('Enter the € amount.');
  if (moves && L.accounts.indexOf(p.account) < 0) throw new Error('Pick the € account.');
  if (type === 'Spend' && !L.cats.some(c => c.name === p.cat)) throw new Error('Pick a category.');
  if (split && total < amt) throw new Error('Your share can’t be more than the total bill.');
  if (payAcct && !pacur) throw new Error('Pick the account you paid with.');
  if (lent > 0 && cur === 'EUR' && L.accounts.indexOf(p.account) < 0) throw new Error('Pick the € account you paid with.');
  if (fromAcct && cur !== pacur) throw new Error(payAcct + ' is in ' + pacur + ' – enter the amount in ' + pacur + '.');
  if (fromAcct && !(eur > 0)) throw new Error('The € value of this payment is missing.');
  if (fromAcct && !L.cats.some(c => c.name === TR.SAVING_CAT)) throw new Error('Category "' + TR.SAVING_CAT + '" is missing in Settings.');
  let acur = '';
  const cash = type === 'Settle' && !String(p.account || '').trim();   // settle with the trip's cash wallet
  if (cash && cur === 'EUR') throw new Error('Pick the € account.');
  if (type === 'Settle' && !cash) {
    acur = accountCur_(ss, L, String(p.account || ''));
    if (!acur) throw new Error('Pick the account.');
    if (!(received > 0)) throw new Error('Enter the amount ' + (amt > 0 ? 'received' : 'paid') + '.');
    if (acur !== 'EUR' && !(eur > 0)) throw new Error('The € value of this settle-up is missing.');
    if (acur !== 'EUR' && !L.cats.some(c => c.name === TR.SAVING_CAT)) throw new Error('Category "' + TR.SAVING_CAT + '" is missing in Settings.');
  }

  let item = String(p.item || '').trim();
  if (type === 'Spend' && !item) throw new Error('Enter what it was.');
  if (type === 'Exchange') item = item || 'Exchange € → ' + cur;
  if (type === 'Reconvert') item = item || 'Reconvert ' + cur + ' → €';
  if (type === 'Adjust') item = item || 'Cash count difference';
  if (type === 'Settle') item = item || (amt > 0 ? 'Splitwise settle-up received' : 'Splitwise settle-up paid');
  const notes = String(p.notes || '').trim();
  const money = x => (cur === 'EUR' ? '€' + x.toFixed(2) : x.toFixed(2) + ' ' + cur);
  const splitNote = split ? 'Split: total ' + money(total) + ', my share ' + money(amt) + ', ' + (split.by === 'me' ? 'I paid' : 'paid by someone else') + (notes ? ' · ' + notes : '') : notes;

  return withLock_(() => once_(p.cid, () => {
    const log = readTripLog_(ss, tz);
    if (type === 'Reconvert') {
      const bal = walletBalance_(log.rows, trip, cur);
      if (amt > bal + 0.001) throw new Error('Only ' + bal.toFixed(2) + ' ' + cur + ' left in this wallet.');
    }
    if (cash && amt < 0) {
      const bal = walletBalance_(log.rows, trip, cur);
      if (-amt > bal + 0.001) throw new Error('Only ' + bal.toFixed(2) + ' ' + cur + ' left in this wallet.');
    }
    const ref = String(p.cid || Utilities.getUuid()).replace(/[^0-9a-z]/gi, '').slice(-8).toLowerCase();
    const C = TL.COL, date = Utilities.parseDate(p.date, tz, 'yyyy-MM-dd');
    const entries = [], txs = [];
    let row = log.last + 1;
    const put = r => {
      if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
      sh.getRange(row, C.DATE).setValue(date);
      sh.getRange(row, C.TRIP, 1, 7).setValues([[trip, r.type, r.item, r.cat || '', cur, r.amount, r.eur ? r.eur : '']]);
      sh.getRange(row, C.ACCT, 1, 3).setValues([[r.account || '', r.notes || '', ref]]);
      entries.push({ row: row, date: p.date, trip: trip, type: r.type, item: r.item, cat: r.cat || '', cur: cur,
        amount: r.amount, eur: r.eur || 0, account: r.account || '', notes: r.notes || '', ref: ref });
      row++;
    };
    const tx = t => txs.push(writeTx_(ss, tz, Object.assign({ date: p.date, trip: trip }, t)));
    const linkNote = 'Trip Log · Splitwise · ref ' + ref;

    if (moves) {
      put({ type: type, item: item, amount: amt, eur: eur, account: p.account, notes: notes });
      const rate = (amt / eur).toFixed(4);
      tx({ cat: 'Travel', account: p.account,
        item: type === 'Exchange' ? 'Exchange € → ' + amt.toFixed(2) + ' ' + cur : 'Reconvert ' + amt.toFixed(2) + ' ' + cur + ' → €',
        amount: type === 'Exchange' ? eur : -eur, notes: 'Trip Log · 1 € = ' + rate + ' ' + cur + ' · ref ' + ref });
    } else if (fromAcct) {
      // eur = € value of everything that left the account; split it pro rata between my share and the lent part
      const eShare = round2_(eur * amt / total), eLent = round2_(eur - eShare);
      put({ type: 'Spend', item: item, cat: p.cat, amount: amt, eur: eShare, account: payAcct, notes: splitNote });
      if (lent > 0) put({ type: 'Lent', item: 'Lent · ' + item, amount: lent, eur: eLent, account: payAcct, notes: 'Paid for others – owed back via Splitwise' });
      moveAccount_(ss, tz, payAcct, pacur, -total);
      const via = L.accounts[0], what = item + ' · ' + money(total) + ' from ' + payAcct, note = 'Trip Log · paid from ' + payAcct + ' · ref ' + ref;
      tx({ cat: 'Travel', item: what, amount: eur, account: via, notes: note });
      tx({ cat: TR.SAVING_CAT, item: what, amount: -eur, account: via, trip: '', notes: note });
    } else if (type === 'Spend' && split && split.by === 'other') {
      put({ type: 'Spend', item: item, cat: p.cat, amount: amt, account: TL.SPLITWISE, notes: splitNote });
    } else if (cash) {
      put({ type: 'Settle', item: item, amount: amt, account: '', notes: notes });
    } else if (type === 'Spend' && cur === 'EUR') {
      // € card, I paid the whole bill: my share is an ordinary trip expense; the rest is lent
      tx({ cat: p.cat, item: item, amount: amt, account: p.account, notes: splitNote + (lent > 0 ? ' · ref ' + ref : '') });
      if (lent > 0) {
        put({ type: 'Lent', item: 'Lent · ' + item, amount: lent, eur: lent, account: p.account, notes: 'Paid for others – owed back via Splitwise' });
        tx({ cat: 'Travel', item: 'Lent via Splitwise · ' + item, amount: lent, account: p.account, notes: linkNote });
      }
    } else if (type === 'Spend') {
      put({ type: 'Spend', item: item, cat: p.cat, amount: amt, notes: splitNote });
      if (lent > 0) put({ type: 'Lent', item: 'Lent · ' + item, amount: lent, notes: 'Paid for others – owed back via Splitwise' });
    } else if (type === 'Settle') {
      const back = amt > 0, what = (back ? 'Splitwise settle-up · ' : 'Splitwise payment · ') + money(Math.abs(amt));
      put({ type: 'Settle', item: item, amount: amt, eur: received, account: p.account, notes: notes });
      if (acur === 'EUR') {
        tx({ cat: 'Travel', item: what, amount: back ? -received : received, account: p.account, notes: linkNote });
      } else {
        moveAccount_(ss, tz, p.account, acur, back ? received : -received);
        const via = L.accounts[0];   // the two lines below cancel out on this account
        tx({ cat: 'Travel', item: what + ' → ' + p.account, amount: back ? -eur : eur, account: via, notes: linkNote });
        tx({ cat: TR.SAVING_CAT, item: what + ' → ' + p.account, amount: back ? eur : -eur, account: via, trip: '', notes: linkNote });
      }
    } else {
      put({ type: type, item: item, cat: p.refund ? p.cat || '' : '', amount: amt, notes: notes });   // Adjust (a refund into the cash: −)
    }
    SpreadsheetApp.flush();
    return { entry: entries[0] || null, entries: entries, tx: txs[0] || null, txs: txs };
  }));
}

/** Convert a Splitwise balance to another currency, like Splitwise's "convert currency": no money moves.
 *  Two Settle lines on the "Splitwise" account (same ref): one clears `amount` of the old currency,
 *  the other opens `received` in the new one, same direction (friends owe you / you owe).
 *  p = { date, trip, from:'SAR', to:'MYR', amount, received, notes } */
function convertSplitwise(p) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const L = readLists_(ss);
  const sh = ensureTripLog_(ss);
  upgradeTripLog_(sh);
  // p.items = [{from, amount, received}, …] converts several currencies into `to` at once ("convert all")
  const trip = String(p.trip || '').trim(), to = String(p.to || '').toUpperCase();
  const items = (Array.isArray(p.items) ? p.items : [{ from: p.from, amount: p.amount, received: p.received }])
    .map(x => ({ from: String(x.from || '').toUpperCase(), amt: round2_(x.amount), rec: round2_(x.received) }));
  if (L.tripNames.indexOf(trip) < 0) throw new Error('Pick a trip from the Travel tab.');
  if (!items.length) throw new Error('Nothing to convert.');
  items.forEach(x => {
    if (!/^[A-Z]{3}$/.test(x.from) || !/^[A-Z]{3}$/.test(to) || x.from === to) throw new Error('Pick two different currencies.');
    if (!(x.amt > 0) || !(x.rec > 0)) throw new Error('Enter both amounts for ' + x.from + '.');
  });
  checkDate_(p.date);
  return withLock_(() => once_(p.cid, () => {
    const log = readTripLog_(ss, tz), notes = String(p.notes || '').trim();
    items.forEach(x => {
      x.bal = splitBalance_(log.rows, trip, x.from);
      if (!x.bal) throw new Error('Nothing open in ' + x.from + ' on Splitwise.');
      if (x.amt > Math.abs(x.bal) + 0.001) throw new Error('Only ' + Math.abs(x.bal).toFixed(2) + ' ' + x.from + ' is open.');
    });
    const ref = String(p.cid || Utilities.getUuid()).replace(/[^0-9a-z]/gi, '').slice(-8).toLowerCase();
    const C = TL.COL, date = Utilities.parseDate(p.date, tz, 'yyyy-MM-dd');
    const entries = [];
    let row = log.last + 1, from = '', rate = '';
    const put = (cur, amount, item) => {
      if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
      const n = '1 ' + from + ' = ' + rate + ' ' + to + (notes ? ' · ' + notes : '');
      sh.getRange(row, C.DATE).setValue(date);
      sh.getRange(row, C.TRIP, 1, 7).setValues([[trip, 'Settle', item, '', cur, amount, '']]);
      sh.getRange(row, C.ACCT, 1, 3).setValues([[TL.SPLITWISE, n, ref]]);
      entries.push({ row: row, date: p.date, trip: trip, type: 'Settle', item: item, cat: '', cur: cur, amount: amount, eur: 0, account: TL.SPLITWISE, notes: n, ref: ref });
      row++;
    };
    items.forEach(x => {
      const sign = x.bal > 0 ? 1 : -1;
      from = x.from; rate = (x.rec / x.amt).toFixed(4);
      put(x.from, sign * x.amt, 'Converted to ' + to);      // clears it in the old currency
      put(to, -sign * x.rec, 'Converted from ' + x.from);   // opens it in the new one
    });
    SpreadsheetApp.flush();
    return { entries: entries };
  }));
}

/** Delete a Trip Log entry together with everything saved with it (same ref): the other line of a
 *  split bill, and linked Transactions lines (exchange, reconversion, split, settle-up). A settle-up
 *  into a non-€ account also moves that account back. */
function deleteTripEntry(row, expect) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const L = readLists_(ss);
  const sh = ensureTripLog_(ss);
  return withLock_(() => {
    const t = readTripLog_(ss, tz);
    const cur = t.rows.filter(r => r.row === row)[0];
    if (!cur || (expect && (cur.item !== expect.item || Math.abs(cur.amount - Number(expect.amount)) > 0.001))) {
      throw new Error('That row changed in the sheet – refresh and try again.');
    }
    const group = cur.ref ? t.rows.filter(r => r.ref === cur.ref) : [cur];
    if (cur.ref) {
      const tx = readTx_(ss, tz);
      tx.rows.filter(r => r.notes.indexOf('ref ' + cur.ref) >= 0).map(r => r.row).sort((a, b) => b - a)
        .forEach(r => { deleteTxRow_(ss, r, tx.last); tx.last--; });
    }
    group.forEach(r => {
      if (!r.account || r.account === TL.SPLITWISE) return;
      const acur = accountCur_(ss, L, r.account);
      if (!acur || acur === 'EUR') return;
      if (r.type === 'Settle') moveAccount_(ss, tz, r.account, acur, r.amount > 0 ? -r.eur : r.eur);
      if (r.type === 'Spend' || r.type === 'Lent') moveAccount_(ss, tz, r.account, acur, r.amount);   // paid from that account
    });
    let last = t.last;
    group.map(r => r.row).sort((a, b) => b - a).forEach(r => { deleteTlRow_(sh, r, last); last--; });
    SpreadsheetApp.flush();
    return true;
  });
}

function deleteTlRow_(sh, row, last) {
  const C = TL.COL;
  if (row < last) {
    const n = last - row;
    const a = sh.getRange(row + 1, C.DATE, n, 8).getValues();   // B..I
    const b = sh.getRange(row + 1, C.ACCT, n, 3).getValues();   // K..M
    sh.getRange(row, C.DATE, n, 8).setValues(a);
    sh.getRange(row, C.ACCT, n, 3).setValues(b);
  }
  sh.getRange(last, C.DATE, 1, 8).clearContent();
  sh.getRange(last, C.ACCT, 1, 3).clearContent();
}

/** Currency of an account: € payment accounts, "Name (CUR)", or the Net Worth group it sits in. */
function accountCur_(ss, L, name) {
  name = String(name || '').trim();
  if (!name) return '';
  const m = name.match(/\(([A-Z]{3})\)$/);
  if (m) return m[1];
  if (L.accounts.indexOf(name) >= 0) return 'EUR';
  const b = nwBlock_(ss, ss.getSpreadsheetTimeZone());
  if (!b) return '';
  let cur = '';
  for (let i = 1; i < b.end; i++) {
    const label = String(b.d[i][0]).trim();
    if (!label) continue;
    if (label === label.toUpperCase() && !b.d[i].slice(1).some(Boolean)) { const g = label.match(/\b([A-Z]{3})\b/); cur = g ? g[1] : ''; continue; }
    if (label === name && cur) return cur;
  }
  return '';
}

/** Wallet summary formulas that know about split bills (runs once on an older Trip Log tab). */
function upgradeTripLog_(sh) {
  // cash lines only: Spend / Lent with an empty Account (not Splitwise, not paid from an account)
  if (/"Settle"/.test(sh.getRange('X5').getFormula())) return;
  sh.getRange('T5').setFormula('=MAP(O5:O,P5:P,LAMBDA(t,c,IF(t="","",SUMIFS(H5:H,C5:C,t,G5:G,c,D5:D,"Spend",K5:K,"="))))');
  sh.getRange('X5').setFormula('=ARRAYFORMULA(IF(O5:O="",,ROUND(Q5:Q-T5:T-U5:U-V5:V-MAP(O5:O,P5:P,LAMBDA(t,c,IF(t="",0,SUMIFS(H5:H,C5:C,t,G5:G,c,D5:D,"Lent",K5:K,"=")-SUMIFS(H5:H,C5:C,t,G5:G,c,D5:D,"Settle",K5:K,"=")))),2)))');
  sh.getRange('D5:D').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TL.TYPES, true).build());
}

function readTripLog_(ss, tz) {
  const sh = ensureTripLog_(ss);
  const first = TL.FIRST_ROW;
  const n = Math.max(sh.getMaxRows() - first + 1, 1);
  const v = sh.getRange(first, TL.COL.DATE, n, 12).getValues(); // B..M
  const rows = [];
  let last = first - 1;
  for (let i = 0; i < v.length; i++) {
    const r = v[i];
    // B date, C trip, D type, E item, F cat, G cur, H amt, I eur, J value, K acct, L notes, M ref
    if (r[0] === '' && r[1] === '' && r[2] === '' && r[6] === '') continue;
    last = first + i;
    rows.push({ row: first + i, date: toIso_(r[0], tz), trip: String(r[1]), type: String(r[2]), item: String(r[3]),
      cat: String(r[4]), cur: String(r[5]).toUpperCase(), amount: num_(r[6]), eur: num_(r[7]),
      account: String(r[9]), notes: String(r[10]), ref: String(r[11]) });
  }
  return { rows: rows, last: last };
}

function walletBalance_(rows, trip, cur) {
  let c = 0;
  rows.forEach(r => {
    if (r.trip !== trip || r.cur !== cur) return;
    if ((r.type === 'Settle' || r.type === 'Spend' || r.type === 'Lent') && r.account) return;   // not the cash
    const x = Math.round(r.amount * 100);
    if (r.type === 'Exchange' || r.type === 'Settle') c += x; else c -= x;   // Settle: + received, − paid   // Spend, Adjust, Reconvert, Lent reduce the cash
  });
  return c / 100;
}

/** Splitwise balance of a trip in one currency: > 0 friends owe you, < 0 you owe. */
function splitBalance_(rows, trip, cur) {
  let c = 0;
  rows.forEach(r => {
    if (r.trip !== trip || r.cur !== cur) return;
    const x = Math.round(r.amount * 100);
    if (r.type === 'Lent') c += x;
    else if (r.type === 'Settle') c -= x;
    else if (r.type === 'Spend' && r.account === TL.SPLITWISE) c -= x;
  });
  return c / 100;
}

/** Creates the Trip Log tab the first time it's needed. */
function ensureTripLog_(ss) {
  let sh = ss.getSheetByName(TL.SHEET);
  if (sh) return sh;
  const travel = ss.getSheetByName(CFG.TRAVEL_SHEET);
  sh = ss.insertSheet(TL.SHEET, travel ? travel.getIndex() : ss.getNumSheets());
  sh.setHiddenGridlines(true);
  sh.getRange('B1').setValue('Trip Log').setFontSize(16).setFontWeight('bold');
  sh.getRange('B2').setValue('Foreign-cash wallets per trip, filled by the Planner app. Exchange and Reconvert are also posted to Transactions as Travel (+€ / −€), so Cash Flow shows the exact net cost. Adjust = cash-count difference (+ missing / − extra).')
    .setFontColor('#6b7280');
  const head = ['Date', 'Trip', 'Type', 'Item', 'Category', 'Currency', 'Amount (local)', '€ paid / received', '€ value', 'Account', 'Notes', 'Ref'];
  sh.getRange(4, 2, 1, head.length).setValues([head]);
  sh.getRange('O3').setValue('Wallets (automatic)').setFontWeight('bold');
  const sumHead = ['Trip', 'Currency', 'Bought', '€ paid', 'Rate (per €)', 'Spent', 'Adjust', 'Reconverted', '€ back', 'Balance', 'Net € cost'];
  sh.getRange(4, 15, 1, sumHead.length).setValues([sumHead]);
  [sh.getRange(4, 2, 1, head.length), sh.getRange(4, 15, 1, sumHead.length)].forEach(r =>
    r.setFontWeight('bold').setBackground('#e6f4f2').setFontColor('#0f766e'));
  sh.setFrozenRows(4);

  // € value of each spend at the wallet's average exchange rate
  sh.getRange('J5').setFormula('=MAP(C5:C,D5:D,G5:G,H5:H,LAMBDA(t,ty,cu,a,IF(OR(ty="Spend",ty="Adjust"),IFERROR(ROUND(a*SUMIFS(I5:I,C5:C,t,G5:G,cu,D5:D,"Exchange")/SUMIFS(H5:H,C5:C,t,G5:G,cu,D5:D,"Exchange"),2),""),"")))');
  // wallet summary
  const S = (col, type) => '=MAP(O5:O,P5:P,LAMBDA(t,c,IF(t="","",SUMIFS(' + col + '5:' + col + ',C5:C,t,G5:G,c,D5:D,"' + type + '"))))';
  sh.getRange('O5').setFormula('=IFERROR(SORT(UNIQUE(FILTER({C5:C,G5:G},D5:D="Exchange"))),)');
  sh.getRange('Q5').setFormula(S('H', 'Exchange'));
  sh.getRange('R5').setFormula(S('I', 'Exchange'));
  sh.getRange('S5').setFormula('=ARRAYFORMULA(IF(O5:O="",,IFERROR(Q5:Q/R5:R)))');
  sh.getRange('T5').setFormula(S('H', 'Spend'));
  sh.getRange('U5').setFormula(S('H', 'Adjust'));
  sh.getRange('V5').setFormula(S('H', 'Reconvert'));
  sh.getRange('W5').setFormula(S('I', 'Reconvert'));
  sh.getRange('X5').setFormula('=ARRAYFORMULA(IF(O5:O="",,ROUND(Q5:Q-T5:T-U5:U-V5:V,2)))');
  sh.getRange('Y5').setFormula('=ARRAYFORMULA(IF(O5:O="",,ROUND(R5:R-W5:W,2)))');

  // formats
  sh.getRange('B5:B').setNumberFormat('dd/mm/yyyy');
  sh.getRange('H5:H').setNumberFormat('#,##0.00');
  sh.getRange('I5:J').setNumberFormat('[$€]#,##0.00');
  ['Q5:Q', 'T5:V', 'X5:X'].forEach(a => sh.getRange(a).setNumberFormat('#,##0.00'));
  ['R5:R', 'W5:W', 'Y5:Y'].forEach(a => sh.getRange(a).setNumberFormat('[$€]#,##0.00'));
  sh.getRange('S5:S').setNumberFormat('0.0000');
  sh.getRange('J5:J').setFontColor('#6b7280');
  sh.getRange('O5:Y').setBackground('#f8fafc');

  // drop-downs
  const dv = SpreadsheetApp.newDataValidation;
  sh.getRange('B5:B').setDataValidation(dv().requireDate().setAllowInvalid(false).build());
  sh.getRange('C5:C').setDataValidation(dv().requireValueInRange(ss.getRange("'" + CFG.TRAVEL_SHEET + "'!$B$5:$B$19"), true).build());
  sh.getRange('D5:D').setDataValidation(dv().requireValueInList(TL.TYPES, true).build());
  sh.getRange('F5:F').setDataValidation(dv().requireValueInRange(ss.getRange("'" + CFG.SETTINGS_SHEET + "'!$B$21:$B$40"), true).setAllowInvalid(true).build());
  sh.getRange('K5:K').setDataValidation(dv().requireValueInRange(ss.getRange("'" + CFG.SETTINGS_SHEET + "'!$B$50:$B$59"), true).setAllowInvalid(true).build());

  const widths = { 1: 20, 2: 92, 3: 150, 4: 90, 5: 200, 6: 140, 7: 70, 8: 110, 9: 120, 10: 80, 11: 80, 12: 220, 13: 70, 14: 20, 15: 150, 16: 70 };
  Object.keys(widths).forEach(c => sh.setColumnWidth(Number(c), widths[c]));
  upgradeTripLog_(sh);
  return sh;
}

/* ------------------------------------------------------------------ */
/* Shared write helpers (caller holds the lock)                        */
/* ------------------------------------------------------------------ */

function writeTx_(ss, tz, t) {
  const C = CFG.COL;
  const sh = ss.getSheetByName(CFG.TX_SHEET);
  const all = readTx_(ss, tz), row = all.last + 1;
  ensureRow_(sh, row);
  if (t.amount < 0) allowNegativeAmounts_(sh);
  sh.getRange(row, C.DATE).setValue(Utilities.parseDate(t.date, tz, 'yyyy-MM-dd'));
  sh.getRange(row, C.CAT, 1, 4).setValues([[t.cat, t.item, t.amount, t.account]]);
  sh.getRange(row, C.TRIP, 1, 2).setValues([[t.trip || '', t.notes || '']]);
  // Swile split, worked out here exactly as columns H/I do (no recalculation wait):
  // Swile pays up to the daily limit minus what Swile already paid that day; BP tops up the rest.
  let swile = 0, topup = 0;
  if (t.account === 'Swile') {
    const used = all.rows.filter(r => r.date === t.date && r.account === 'Swile').reduce((a, r) => a + r.swile, 0);
    swile = round2_(Math.min(t.amount, Math.max(0, readLists_(ss).swileLimit - used)));
    topup = round2_(t.amount - swile);
  }
  const out = { row: row, date: t.date, cat: t.cat, item: t.item, amount: t.amount, account: t.account,
    swile: swile, topup: topup, trip: t.trip || '', notes: t.notes || '' };
  adjustForTx_(ss, tz, out, 1);
  return out;
}

/** Reconverted cash is money back, so Transactions → Amount must accept negatives (not 0). */
function allowNegativeAmounts_(sh) {
  const r = sh.getRange(CFG.TX_FIRST_ROW, CFG.COL.AMOUNT, sh.getMaxRows() - CFG.TX_FIRST_ROW + 1, 1);
  const cur = r.getCell(1, 1).getDataValidation();
  if (cur && cur.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.NUMBER_NOT_EQUAL_TO) return;
  r.setDataValidation(SpreadsheetApp.newDataValidation().requireNumberNotEqualTo(0)
    .setHelpText('Amount in € (negative = money back, e.g. reconverted trip cash)').setAllowInvalid(false).build());
}

function deleteTxRow_(ss, row, last) {
  const C = CFG.COL;
  const sh = ss.getSheetByName(CFG.TX_SHEET);
  const gone = sh.getRange(row, C.CAT, 1, 6).getValues()[0];   // D cat, E item, F amount, G account, H swile, I top-up
  if (row < last) {
    const n = last - row;
    const b = sh.getRange(row + 1, C.DATE, n, 1).getValues();
    const dg = sh.getRange(row + 1, C.CAT, n, 4).getValues();
    const jk = sh.getRange(row + 1, C.TRIP, n, 2).getValues();
    sh.getRange(row, C.DATE, n, 1).setValues(b);
    sh.getRange(row, C.CAT, n, 4).setValues(dg);
    sh.getRange(row, C.TRIP, n, 2).setValues(jk);
  }
  sh.getRange(last, C.DATE).clearContent();
  sh.getRange(last, C.CAT, 1, 4).clearContent();
  sh.getRange(last, C.TRIP, 1, 2).clearContent();
  adjustForTx_(ss, ss.getSpreadsheetTimeZone(),
    { cat: String(gone[0]), amount: num_(gone[2]), account: String(gone[3]), swile: num_(gone[4]), topup: num_(gone[5]) }, -1);
}

function withLock_(fn) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Runs fn once per client id – an entry re-sent after a lost connection is only written once. */
function once_(cid, fn) {
  const cache = CacheService.getScriptCache();
  if (cid) { const seen = cache.get('cid_' + cid); if (seen) return JSON.parse(seen); }
  const res = fn();
  if (cid) cache.put('cid_' + cid, JSON.stringify(res), 21600);
  return res;
}

function checkDate_(d) { if (!/^\d{4}-\d{2}-\d{2}$/.test(String(d))) throw new Error('Invalid date.'); }
function round2_(v) { return Math.round(Number(v) * 100) / 100; }

/* ------------------------------------------------------------------ */
/* Account balances – kept in step with what the app logs              */
/* ------------------------------------------------------------------ */
/*
 * Cash Flow → BALANCE CHECK holds each payment account's balance for the current month
 * (Net Worth's € rows read it); MYR and other accounts live in Net Worth itself.
 * Every entry the app writes or deletes moves the matching account by exactly what the sheet
 * balance moves (and a transfer moves money between two accounts), so "Difference" never changes
 * because of the app – if it was 0 it stays 0. Formula cells are never overwritten.
 * The first change in a new month first copies the previous month's balances into its column.
 */
const BAL = { CHECK: 'BALANCE CHECK', HEAD: 'Item', END: 'Total physical', DIFF: 'Difference', NW: 'Net Worth' };

/** A transaction written (dir 1) or deleted (dir −1): income adds to the account, the rest takes from it.
 *  A Swile payment over the daily limit takes the top-up part from BP, as the sheet does. */
function adjustForTx_(ss, tz, t, dir) {
  const cat = readLists_(ss).cats.filter(c => c.name === t.cat)[0];
  const s = (cat && cat.type === 'Income' ? 1 : -1) * dir;
  if (t.account === 'Swile' && (t.swile || t.topup)) {
    adjustBalance_(ss, tz, 'Swile', s * (t.swile || 0));
    adjustBalance_(ss, tz, 'BP', s * (t.topup || 0));
  } else {
    adjustBalance_(ss, tz, t.account, s * t.amount);
  }
}

/** Move any account: € payment accounts in Balance check, others (e.g. MYR) in Net Worth. */
function moveAccount_(ss, tz, name, cur, delta) {
  if (cur === 'EUR' && readLists_(ss).accounts.indexOf(name) >= 0) adjustBalance_(ss, tz, name, delta);
  else adjustNetWorth_(ss, tz, name, cur, delta);
}

function adjustBalance_(ss, tz, account, delta) {
  delta = round2_(delta);
  if (!delta || !account) return;
  const b = balanceBlock_(ss, tz);
  if (!b) return;
  const r = b.labels.indexOf(account);
  const ci = currentCol_(b.keys, tz);
  if (r < 0 || ci < 0) return;
  if (carryForward_(b.sh, b.firstRow, b.labels.length, b.firstCol, ci)) netWorthCarry_(ss, tz);
  bump_(b.sh.getRange(b.firstRow + r, b.firstCol + ci), delta);
}

function adjustNetWorth_(ss, tz, name, cur, delta) {
  delta = round2_(delta);
  if (!delta || !name) return;
  const b = nwBlock_(ss, tz);
  if (!b) return;
  const ci = currentCol_(b.keys, tz);
  if (ci < 0) return;
  const base = name.replace(new RegExp('\\s*\\(' + cur + '\\)$'), '');
  let inGroup = false, row = -1;
  for (let i = 1; i < b.end; i++) {
    const label = String(b.d[i][0]).trim();
    if (!label) continue;
    if (label === label.toUpperCase() && !b.d[i].slice(1).some(Boolean)) { inGroup = new RegExp('\\b' + cur + '\\b').test(label); continue; }
    if (inGroup && label === base) { row = i; break; }
  }
  if (row < 0) return;
  carryForward_(b.sh, b.row0 + 1, b.end - 1, b.col0, ci);
  bump_(b.sh.getRange(b.row0 + row, b.col0 + ci), delta);
}

function bump_(cell, delta) {
  if (cell.getFormula()) return;
  cell.setValue(round2_(num_(cell.getValue()) + delta));
}

/** Rows of Cash Flow → BALANCE CHECK: one per account, months from column D. */
function balanceBlock_(ss, tz) {
  if (MEMO_.bal !== undefined) return MEMO_.bal;
  return (MEMO_.bal = balanceBlockRead_(ss, tz));
}
function balanceBlockRead_(ss, tz) {
  const sh = ss.getSheetByName(CFG.CASH_SHEET);
  const n = Math.min(sh.getLastRow(), 150);
  const lab = sh.getRange(1, 2, n, 1).getDisplayValues().map(r => String(r[0]).trim());
  const top = lab.indexOf(BAL.CHECK);
  if (top < 0) return null;
  let head = -1;
  for (let i = top + 1; i < Math.min(n, top + 6); i++) if (lab[i] === BAL.HEAD) { head = i; break; }
  const end = head < 0 ? -1 : lab.indexOf(BAL.END, head);
  if (end < 0) return null;
  const diff = lab.indexOf(BAL.DIFF, end);
  return { sh: sh, firstRow: head + 2, firstCol: 4, labels: lab.slice(head + 1, end),
    keys: monthKeys_(sh.getRange(head + 1, 4, 1, 13), tz), diffRow: diff < 0 ? 0 : diff + 1 };
}

/** Net Worth tab: header row 4, labels in B, months in C..O; rows above SUMMARY hold the accounts. */
function nwBlock_(ss, tz) {
  if (MEMO_.nw !== undefined) return MEMO_.nw;
  return (MEMO_.nw = nwBlockRead_(ss, tz));
}
function nwBlockRead_(ss, tz) {
  const sh = ss.getSheetByName(BAL.NW);
  if (!sh) return null;
  const n = Math.min(sh.getLastRow(), 80) - 3;
  if (n < 2) return null;
  const d = sh.getRange(4, 2, n, 14).getDisplayValues();
  const sum = d.findIndex(r => String(r[0]).trim() === 'SUMMARY');
  return { sh: sh, d: d, row0: 4, col0: 3, keys: monthKeys_(sh.getRange(4, 3, 1, 13), tz), end: sum < 0 ? d.length : sum };
}

function netWorthCarry_(ss, tz) {
  const b = nwBlock_(ss, tz);
  if (!b) return;
  const ci = currentCol_(b.keys, tz);
  if (ci >= 0) carryForward_(b.sh, b.row0 + 1, b.end - 1, b.col0, ci);
}

/** Copy last month's figures into this month's empty input cells (never over formulas). True if any. */
function carryForward_(sh, row0, nRows, col0, ci) {
  if (ci <= 0 || nRows <= 0) return false;
  const prev = sh.getRange(row0, col0 + ci - 1, nRows, 1).getValues();
  const curR = sh.getRange(row0, col0 + ci, nRows, 1);
  const cur = curR.getValues(), f = curR.getFormulas();
  let changed = false;
  for (let i = 0; i < nRows; i++) {
    if (cur[i][0] === '' && !f[i][0] && typeof prev[i][0] === 'number') {
      sh.getRange(row0 + i, col0 + ci).setValue(prev[i][0]);
      changed = true;
    }
  }
  return changed;
}

function monthKeys_(range, tz) {
  const v = range.getValues()[0], d = range.getDisplayValues()[0];
  return v.map((x, i) => monthKey_(x, d[i], tz));
}

/** Column of this month (or the nearest month the sheet has). */
function currentCol_(keys, tz) {
  const k = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  const i = keys.indexOf(k);
  if (i >= 0) return i;
  const valid = keys.map((x, j) => (x ? j : -1)).filter(j => j >= 0);
  if (!valid.length) return -1;
  return k < keys[valid[0]] ? valid[0] : valid[valid.length - 1];
}

/** For the app: this month's Balance check difference. */
function readBalanceCheck_(ss, tz) {
  const b = balanceBlock_(ss, tz);
  if (!b || !b.diffRow) return null;
  const ci = currentCol_(b.keys, tz);
  if (ci < 0) return null;
  const c = b.sh.getRange(b.diffRow, b.firstCol + ci);
  const v = c.getValue();
  return { key: b.keys[ci], diff: typeof v === 'number' ? v : 0, text: c.getDisplayValue() };
}

/** Remember light / dark / auto. */
function setTheme(t) {
  if (['auto', 'light', 'dark'].indexOf(t) < 0) t = 'auto';
  PropertiesService.getUserProperties().setProperty('theme', t);
  return t;
}

/** Shortcuts are stored in your private user properties (not in the sheet). */
function saveShortcut(s) {
  const list = getShortcuts_();
  const clean = {
    id: s.id || Utilities.getUuid(),
    item: String(s.item || '').trim(),
    cat: String(s.cat || ''),
    amount: Math.round(Number(s.amount) * 100) / 100,
    account: String(s.account || ''),
    trip: String(s.trip || ''),
  };
  if (!clean.item || !clean.cat || !(clean.amount > 0) || !clean.account) throw new Error('Shortcut is incomplete.');
  const out = list.filter(x => x.id !== clean.id &&
    !(x.item === clean.item && x.cat === clean.cat && x.account === clean.account && x.amount === clean.amount));
  out.push(clean);
  PropertiesService.getUserProperties().setProperty('shortcuts', JSON.stringify(out.slice(-12)));
  return out.slice(-12);
}

function deleteShortcut(id) {
  const out = getShortcuts_().filter(x => x.id !== id);
  PropertiesService.getUserProperties().setProperty('shortcuts', JSON.stringify(out));
  return out;
}

/* ------------------------------------------------------------------ */
/* Readers                                                             */
/* ------------------------------------------------------------------ */

function readLists_(ss) {
  if (MEMO_.lists) return MEMO_.lists;
  const st = ss.getSheetByName(CFG.SETTINGS_SHEET);
  const cats = st.getRange(CFG.CAT_RANGE).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => ({ name: String(r[0]).trim(), type: String(r[1]).trim(), group: String(r[2]).trim(), budget: num_(r[3]) }));
  const names = cats.map(c => c.name);
  const accounts = st.getRange(CFG.ACCOUNT_RANGE).getValues()
    .map(r => String(r[0]).trim()).filter(String);
  const swileLimit = num_(st.getRange(CFG.SWILE_LIMIT_CELL).getValue()) || 25;
  const recurring = ss.getSheetByName(CFG.RECURRING_SHEET).getRange(CFG.RECURRING_CAT_RANGE).getValues()
    .map(r => String(r[0]).trim()).filter(c => c && names.indexOf(c) >= 0);
  const tripNames = ss.getSheetByName(CFG.TRAVEL_SHEET).getRange(CFG.TRIP_RANGE).getValues()
    .map(r => String(r[0]).trim()).filter(String);
  return (MEMO_.lists = { cats: cats, accounts: accounts, swileLimit: swileLimit, recurring: unique_(recurring), tripNames: tripNames });
}

function readTx_(ss, tz) {
  const sh = ss.getSheetByName(CFG.TX_SHEET);
  const first = CFG.TX_FIRST_ROW;
  const n = Math.max(sh.getMaxRows() - first + 1, 1);
  const v = sh.getRange(first, CFG.COL.DATE, n, 10).getValues(); // B..K
  const rows = [];
  let last = first - 1;
  for (let i = 0; i < v.length; i++) {
    const r = v[i];
    // B date, C month, D cat, E item, F amount, G account, H swile, I topup, J trip, K notes
    const used = r[0] !== '' || r[2] !== '' || r[3] !== '' || r[4] !== '' || r[5] !== '';
    if (!used) continue;
    last = first + i;
    rows.push({
      row: first + i, date: toIso_(r[0], tz), cat: String(r[2]), item: String(r[3]),
      amount: num_(r[4]), account: String(r[5]), swile: num_(r[6]), topup: num_(r[7]),
      trip: String(r[8]), notes: String(r[9]),
    });
  }
  return { rows: rows, last: last };
}

/**
 * Cash Flow, located by labels – never by fixed columns:
 *   header row  = the row (within the first 10) holding "MONTHLY BUDGET"
 *   month cols  = every header cell that is a date;  budget col = "MONTHLY BUDGET"
 *   rows        = found by their column-B label, below the header
 * Each month also gets closed: true once it has ended or its "Net salary" has arrived.
 */
function readCash_(ss, tz) {
  const sh = ss.getSheetByName(CFG.CASH_SHEET);
  if (!sh) throw new Error('Cash Flow tab "' + CFG.CASH_SHEET + '" not found.');
  const nr = Math.min(sh.getLastRow(), 200), nc = sh.getLastColumn();
  if (nr < 2 || nc < 3) throw new Error('Cash Flow tab looks empty.');
  const v = sh.getRange(1, 2, nr, nc - 1).getValues();   // index 0 = column B
  const isBudget = x => String(x).trim().toUpperCase() === 'MONTHLY BUDGET';
  let h = -1;
  for (let i = 0; i < Math.min(10, nr); i++) if (v[i].some(isBudget)) { h = i; break; }
  if (h < 0) throw new Error('Cash Flow: no "MONTHLY BUDGET" header in the first 10 rows.');
  const hdr = v[h], bcol = hdr.findIndex(isBudget);
  const months = [];
  hdr.forEach((d, c) => { if (d instanceof Date) months.push({ key: Utilities.formatDate(d, tz, 'yyyy-MM'), label: Utilities.formatDate(d, tz, 'MMM yy'), col: c }); });
  if (!months.length) throw new Error('Cash Flow: no month columns (dates) in header row ' + (h + 1) + '.');

  const idx = {};
  for (let i = h + 1; i < v.length; i++) { const k = String(v[i][0]).trim(); if (k && !(k in idx)) idx[k] = i; }
  const need = ['TOTAL INCOME', 'TOTAL EXPENSE', 'TOTAL SAVING'].filter(k => idx[k] == null);
  if (need.length) throw new Error('Cash Flow: row label' + (need.length > 1 ? 's' : '') + ' not found in column B: ' + need.join(', ') + '.');
  const series = label => months.map(m => (idx[label] == null ? 0 : num_(v[idx[label]][m.col])));
  const budgetOf = label => (idx[label] == null ? 0 : num_(v[idx[label]][bcol]));
  const section = (start, end) => {
    const a = idx[start], b = idx[end], out = [];
    if (a == null || b == null) return out;
    for (let i = a + 1; i < b; i++) {
      const name = String(v[i][0]).trim();
      if (!name) continue;
      out.push({ name: name, group: String(v[i][1]).trim(), budget: num_(v[i][bcol]), vals: months.map(m => num_(v[i][m.col])) });
    }
    return out;
  };
  const sal = recurringSalary_(ss);
  const salary = series(sal.cat);
  const nowKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  return {
    months: months.map((m, i) => ({ key: m.key, label: m.label, closed: m.key < nowKey || salary[i] > 0 })),
    income: section('INCOME', 'TOTAL INCOME'),
    expenses: section('EXPENSES', 'TOTAL EXPENSE'),
    savings: section('SAVINGS', 'TOTAL SAVING'),
    totals: {
      income: series('TOTAL INCOME'), expense: series('TOTAL EXPENSE'), saving: series('TOTAL SAVING'),
      start: series('START BALANCE'), end: series('END BALANCE'),
    },
    budget: { income: budgetOf('TOTAL INCOME'), expense: budgetOf('TOTAL EXPENSE'), saving: budgetOf('TOTAL SAVING') },
    expectedIncome: budgetOf('TOTAL INCOME'),
    salary: { cat: sal.cat, day: sal.day, vals: salary },
    targets: readTargets_(ss),
    check: {
      needs: [series('Needs - actual'), series('Needs - target')],
      wants: [series('Wants - actual'), series('Wants - target')],
      savings: [series('Savings - actual'), series('Savings - target')],
    },
  };
}

/** The salary line on Recurring (category "Net salary"): its category and usual day. */
function recurringSalary_(ss) {
  const out = { cat: 'Net salary', day: 30 };
  const sh = ss.getSheetByName(CFG.RECURRING_SHEET);
  if (!sh) return out;
  const v = sh.getRange(1, 2, Math.min(sh.getLastRow(), 60), 6).getDisplayValues();
  const h = v.findIndex(r => r.some(x => /^usual day$/i.test(String(x).trim())));
  if (h < 0) return out;
  const cc = v[h].findIndex(x => /^category$/i.test(String(x).trim())), dc = v[h].findIndex(x => /^usual day$/i.test(String(x).trim()));
  const row = v.slice(h + 1).find(r => /^net salary$/i.test(String(r[cc]).trim())) || v.slice(h + 1).find(r => /salary/i.test(String(r[0]) + ' ' + String(r[cc])));
  if (!row) return out;
  if (cc >= 0 && String(row[cc]).trim()) out.cat = String(row[cc]).trim();
  const d = parseInt(row[dc], 10);
  if (d >= 1 && d <= 31) out.day = d;
  return out;
}

/** Needs / Wants / Savings targets (fractions of income) from Settings' General block. */
function readTargets_(ss) {
  const out = { needs: 0.3, wants: 0.15, savings: 0.5 };
  const sh = ss.getSheetByName(CFG.SETTINGS_SHEET);
  if (!sh) return out;
  sh.getRange('B1:C20').getValues().forEach(r => {
    const m = String(r[0]).match(/^(Needs|Wants|Savings) target/i), x = Number(r[1]);
    if (m && x > 0) out[m[1].toLowerCase()] = x > 1 ? x / 100 : x;
  });
  return out;
}

function readTrips_(ss, tz) {
  return ss.getSheetByName(CFG.TRAVEL_SHEET).getRange(CFG.TRIP_RANGE).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => {
      const d = parseTripDates_(r[1], tz);
      return {
        name: String(r[0]).trim(),
        dates: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'dd/MM/yyyy') : String(r[1]),
        notes: String(r[2]), budget: num_(r[3]), spent: num_(r[4]), remaining: num_(r[5]), pct: num_(r[6]),
        start: d.start, end: d.end,
      };
    });
}

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

/** Make sure the target row exists and carries the Swile formulas + validation. */
function ensureRow_(sh, row) {
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
  const C = CFG.COL;
  if (row > CFG.TX_FIRST_ROW && !sh.getRange(row, C.SWILE).getFormula()) {
    const src = sh.getRange(row - 1, C.DATE, 1, 10);
    const dst = sh.getRange(row, C.DATE, 1, 10);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
    sh.getRange(row - 1, C.SWILE, 1, 2).copyTo(sh.getRange(row, C.SWILE, 1, 2));
  }
}

function getShortcuts_() {
  try { return JSON.parse(PropertiesService.getUserProperties().getProperty('shortcuts') || '[]'); }
  catch (e) { return []; }
}

/** "16/12 - 24/12/2026" → { start:'2026-12-16', end:'2026-12-24' } */
function parseTripDates_(raw, tz) {
  if (raw instanceof Date) { const d = Utilities.formatDate(raw, tz, 'yyyy-MM-dd'); return { start: d, end: d }; }
  const m = String(raw).match(/(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?\s*(?:-|–|—|to)\s*(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?/i);
  if (!m) return { start: '', end: '' };
  const yr = y => (y ? (y.length === 2 ? 2000 + Number(y) : Number(y)) : null);
  const sd = +m[1], sm = +m[2], ed = +m[4], em = +m[5];
  const ey = yr(m[6]) || yr(m[3]) || new Date().getFullYear();
  const sy = yr(m[3]) || (sm > em ? ey - 1 : ey);
  const iso = (y, mo, d) => y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
  return { start: iso(sy, sm, sd), end: iso(ey, em, ed) };
}

function toIso_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const m = String(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : '';
}

function num_(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v).replace(/[^\d.\-]/g, ''));
  return isNaN(n) ? 0 : n;
}

function unique_(a) { return a.filter((x, i) => a.indexOf(x) === i); }


/* ------------------------------------------------------------------ */
/* Recurring tab – one cell per item per month                         */
/* ------------------------------------------------------------------ */

/** The Recurring grid: month keys (G..) and every item with its expected amount and month values.
 *  { keys:['2026-12',…], items:[{row,item,cat,account,day,expected,vals:[n|null],fx:[bool]}] } */
function readRecurring_(ss, tz) {
  const sh = ss.getSheetByName(CFG.RECURRING_SHEET);
  if (!sh) return null;
  const rng = sh.getRange('B5:T40');                       // row 5 = header; B item, C cat, D account, E day, F expected, G.. months
  const v = rng.getValues(), d = rng.getDisplayValues(), f = rng.getFormulas();
  const cols = [];
  for (let k = 5; k < v[0].length; k++) { const key = monthKey_(v[0][k], d[0][k], tz); if (key) cols.push({k: k, key: key}); }
  const items = [];
  for (let r = 1; r < v.length; r++) {
    const item = String(d[r][0]).trim();
    if (/^Total/i.test(item)) break;
    if (!item || !String(d[r][1]).trim()) continue;
    items.push({ row: 5 + r, item: item, cat: String(d[r][1]).trim(), account: String(d[r][2]).trim(),
      day: Number(v[r][3]) || 0, expected: typeof v[r][4] === 'number' ? v[r][4] : 0,
      vals: cols.map(c => typeof v[r][c.k] === 'number' ? v[r][c.k] : null),   // 0 = logged, nothing this month
      parts: cols.map(c => sumParts_(f[r][c.k])),
      fx: cols.map(c => !!f[r][c.k] && !sumParts_(f[r][c.k])) });
  }
  return { keys: cols.map(c => c.key), items: items };
}

/** A cell typed as a plain sum ("=11+64.49") → [11, 64.49]; null for anything else (a real formula). */
function sumParts_(f) {
  const m = String(f || '').match(/^=\s*\d+(?:\.\d+)?(?:\s*\+\s*\d+(?:\.\d+)?)*\s*$/);
  return m ? f.slice(1).split('+').map(x => Number(x.trim())) : null;
}

/** Set (or clear, amount '') one Recurring cell. Cash Flow counts it, so the item's account moves by
 *  the change – like a transaction – and the Balance check Difference stays put.
 *  p = { row, item, key:'2027-01', amount } */
function setRecurring(p) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  return withLock_(() => {
    const sh = ss.getSheetByName(CFG.RECURRING_SHEET);
    if (!sh) throw new Error('No Recurring tab.');
    const row = Number(p.row);
    if (!(row > 5 && row <= 40)) throw new Error('Unknown row.');
    const name = String(sh.getRange(row, 2).getDisplayValue()).trim();
    if (name !== String(p.item || '').trim()) throw new Error('The Recurring tab changed – refresh and try again.');
    const head = sh.getRange('G5:T5'), hv = head.getValues()[0], hd = head.getDisplayValues()[0];
    let col = -1;
    for (let k = 0; k < hv.length; k++) if (monthKey_(hv[k], hd[k], tz) === p.key) { col = 7 + k; break; }
    if (col < 0) throw new Error('That month isn’t on the Recurring tab.');
    const cell = sh.getRange(row, col);
    if (cell.getFormula() && !sumParts_(cell.getFormula())) throw new Error('That cell is a formula in the sheet.');
    // several amounts (p.parts) are kept as a sum "=a+b+c", like typing them in the sheet
    let parts = Array.isArray(p.parts) ? p.parts.filter(x => x !== '' && x != null).map(x => round2_(x)) : null;
    if (parts && parts.some(x => !(x >= 0))) throw new Error('Amounts can’t be negative.');
    if (parts && parts.length > 1) { parts = parts.filter(x => x > 0); if (!parts.length) parts = [0]; }
    const clear = parts ? !parts.length : p.amount === '' || p.amount == null;
    const amt = clear ? 0 : parts ? round2_(parts.reduce((a, b) => a + b, 0)) : round2_(p.amount);
    if (!clear && !(amt >= 0)) throw new Error('Enter the amount.');
    const cat = String(sh.getRange(row, 3).getDisplayValue()).trim(), account = String(sh.getRange(row, 4).getDisplayValue()).trim();
    if (cat === TR.SAVING_CAT && readTransfers_(ss, tz).rows.some(t => t.from === account && t.date.slice(0, 7) === p.key && t.notes.indexOf(TR.MONTHLY_TAG) === 0))
      throw new Error('This month’s amount comes from the monthly transfer – edit that transfer under Accounts.');
    const old = typeof cell.getValue() === 'number' ? cell.getValue() : 0;
    if (clear) cell.clearContent();
    else if (parts && parts.length > 1) cell.setFormula('=' + parts.join('+'));
    else cell.setValue(amt);
    const c = readLists_(ss).cats.filter(x => x.name === cat)[0];
    const sign = c && c.type === 'Income' ? 1 : -1;
    if (account) moveAccount_(ss, tz, account, 'EUR', sign * round2_(amt - old));
    SpreadsheetApp.flush();
    MEMO_ = {};
    return { recurring: readRecurring_(ss, tz), old: old, amount: amt };
  });
}

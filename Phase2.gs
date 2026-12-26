/** Phase 2: imports. Nothing here touches the Ledger; only processPending()
 * (after you choose Approve) calls createTransaction(). */
const PENDING = ['Date', 'Amount', 'Direction', 'Merchant', 'Account', 'Method', 'Reference', 'Source', 'Type', 'Category',
  'Subcategory', 'Person', 'Split with', 'To account', 'Linked ID', 'Decision', 'Status', 'Key', 'Txn ID'];
const tz = () => Session.getScriptTimeZone();
const day = d => Utilities.formatDate(new Date(d), tz(), 'yyyy-MM-dd');

/** Pure. txns: [{ref, amount, day(ms), account}]. Returns '', 'DUPLICATE' or 'POSSIBLE DUPLICATE'. */
function dupStatus(it, seenKeys, txns, windowDays) {
  const refKey = it.ref ? 'R|' + it.ref + '|' + it.direction : '';
  const key = refKey || [it.day, it.amount, it.direction, it.account, String(it.merchant).toLowerCase()].join('|');
  if (seenKeys.indexOf(key) >= 0) return { key, status: 'DUPLICATE' };
  if (it.ref && txns.some(t => String(t.ref) === String(it.ref))) return { key, status: 'DUPLICATE' };
  const w = (windowDays || 1) * 864e5;
  const near = txns.some(t => !t.ref && Number(t.amount) === Number(it.amount) && t.account === it.account && Math.abs(t.day - it.dayMs) <= w);
  return { key, status: near ? 'POSSIBLE DUPLICATE' : 'PENDING' };
}

/** Pure. Keyword rules, longest keyword wins. */
function suggest(merchant, rules) {
  const m = String(merchant).toLowerCase();
  return rules.filter(r => r[0] && m.indexOf(String(r[0]).toLowerCase()) >= 0)
    .sort((a, b) => b[0].length - a[0].length)[0] || null;
}

/** items: [{date, amount, direction:'debit'|'credit', merchant, account, method, ref, source, type, category, subcategory, person, splitWith, toAccount, linked}] */
function addPending(items, windowDays) {
  const lock = LockService.getUserLock(); lock.waitLock(20000);
  try {
    const seen = rows('Pending Review').map(r => r[17]);
    const rules = rows('Merchant Rules');
    const txns = rows('Transactions').filter(r => r[17] === 'CONFIRMED')
      .map(r => ({ ref: r[14], amount: r[5], day: new Date(r[1]).getTime(), account: r[11] || r[12] }));
    const out = [];
    items.forEach(it => {
      it.day = day(it.date); it.dayMs = new Date(it.date).getTime();
      const d = dupStatus(it, seen, txns, windowDays);
      seen.push(d.key);
      const s = suggest(it.merchant, rules) || [];
      out.push([new Date(it.date), it.amount, it.direction, safe(it.merchant), it.account || '', it.method || '', safe(it.ref), it.source || '',
        it.type || (it.direction === 'debit' ? 'Expense' : 'Income'), it.category || s[1] || '', it.subcategory || s[2] || '',
        it.person || s[3] || '', it.splitWith || '', it.toAccount || '', it.linked || '', '', d.status, d.key, '']);
    });
    append('Pending Review', out);
    return out.length;
  } finally { lock.releaseLock(); }
}

/** Approve/Reject in column P of Pending Review, then run this (or let the hourly trigger do it). */
function processPending() {
  const lock = LockService.getUserLock(); lock.waitLock(20000);
  try {
    const s = ss().getSheetByName('Pending Review'), data = s.getDataRange().getValues();
    const payer = rows('People').filter(r => r[1] === 'Y').map(r => r[0])[0];
    let done = 0;
    for (let i = 1; i < data.length; i++) {
      const r = data[i], dec = r[15], st = String(r[16]);
      if (st === 'APPROVED' || st === 'REJECTED' || (dec !== 'Approve' && dec !== 'Reject')) continue;
      if (dec === 'Reject') { s.getRange(i + 1, 17).setValue('REJECTED'); audit('REJECT_IMPORT', '', r[17]); continue; }
      try {
        const id = createTransaction({
          type: r[8], date: day(r[0]), amount: r[1], description: r[3], category: r[9], subcategory: r[10], paidBy: payer,
          person: r[11], account: r[4], toAccount: r[13], method: r[5], merchant: r[3], ref: r[6], linked: r[14],
          splitMethod: 'Equal', participants: String(r[12]).split(',').map(x => x.trim()).filter(Boolean).map(n => ({ name: n, v: 0 })),
          notes: 'Imported: ' + r[7], source: r[7]
        });
        s.getRange(i + 1, 17).setValue('APPROVED'); s.getRange(i + 1, 19).setValue(id); done++;
        learnRule(r);
      } catch (e) { s.getRange(i + 1, 17).setValue('ERROR: ' + e.message); }
    }
    return done;
  } finally { lock.releaseLock(); }
}

/** Corrections update the mapping: the merchant keyword becomes the first word of the merchant. */
function learnRule(r) {
  const kw = String(r[3]).trim().split(/\s+/)[0];
  if (!kw || !r[9] || String(r[8]) !== 'Expense') return;
  const rules = rows('Merchant Rules'), hit = rules.findIndex(x => String(x[0]).toLowerCase() === kw.toLowerCase());
  const s = ss().getSheetByName('Merchant Rules');
  if (hit < 0) append('Merchant Rules', [[kw, r[9], r[10], r[11]]]);
  else if (rules[hit][1] !== r[9] || rules[hit][2] !== r[10]) s.getRange(hit + 2, 2, 1, 2).setValues([[r[9], r[10]]]);
}

/** Pure. Parses one bank alert email body. Unverified against real HDFC/Slice formats: check the first few by eye. */
function parseAlert(text, from) {
  const amt = /(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i.exec(text);
  const debit = /\b(debited|spent|paid|sent|withdrawn)\b/i.test(text), credit = /\b(credited|received|deposited)\b/i.test(text);
  if (!amt || debit === credit) return null;
  const ref = /(?:UPI|Ref|UTR|RRN|Txn)[^\d]{0,25}(\d{9,})/i.exec(text);
  const m = /(?:\bto|\bat|\bfrom|VPA)\s+([A-Za-z0-9 .&@_-]{3,40}?)(?:\s+on\b|\s+Ref|[.,;(]|$)/.exec(text);
  return { amount: Number(amt[1].replace(/,/g, '')), direction: debit ? 'debit' : 'credit', merchant: m ? m[1].trim() : '',
    ref: ref ? ref[1] : '', account: /hdfc/i.test(from + text) ? 'HDFC' : /slice/i.test(from + text) ? 'Slice Account 1' : '' };
}

/** Polls the Gmail label "bank-alerts" (create a filter that labels HDFC/Slice alert mails). Polling, not instant. */
function importBankNotifications() {
  const label = GmailApp.getUserLabelByName('bank-alerts');
  if (!label) return 0;
  const done = PropertiesService.getScriptProperties(), items = [];
  label.getThreads(0, 50).forEach(th => th.getMessages().forEach(m => {
    const id = 'Gmail:' + m.getId();
    if (done.getProperty(id)) return;
    const p = parseAlert(m.getPlainBody(), m.getFrom());
    if (p) { p.date = m.getDate(); p.source = id; p.method = 'Bank alert'; items.push(p); }
    done.setProperty(id, '1');
  }));
  return addPending(items);
}

/** Paste statement rows into 'Statement Import' (Date, Description, Debit, Credit, Reference, Account), then run. */
function importStatement() {
  const s = ss().getSheetByName('Statement Import'), data = s.getDataRange().getValues().slice(1), items = [], marks = [];
  data.forEach((r, i) => {
    if (!r[0] || r[6] === 'Imported') return;
    const debit = Number(r[2]) > 0;
    items.push({ date: r[0], amount: debit ? Number(r[2]) : Number(r[3]), direction: debit ? 'debit' : 'credit', merchant: r[1],
      ref: r[4], account: r[5], source: 'Statement', method: 'Statement' });
    marks.push(i + 2);
  });
  const n = addPending(items);
  marks.forEach(row => s.getRange(row, 7).setValue('Imported'));
  SpreadsheetApp.getActive().toast(n + ' rows sent to Pending Review');
}

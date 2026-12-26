/** Household Finance - Phase 1: ledger core.
 * Every balance is a SUMIFS over the append-only Ledger sheet.
 * Person balance: + they owe us, - we owe them.
 */
const HOUSE = ['Mohit', 'Rohit'];
const PEOPLE = HOUSE.concat(['Heramb', 'Aeran', 'Utkarsha', 'Zenab', 'Lokesh', 'Preet']);
const ACCOUNTS = ['HDFC', 'Slice Account 1', 'Slice Account 2', 'Cash'];
const TYPES = ['Expense', 'Income', 'Account transfer', 'Loan given', 'Loan received',
  'Repayment received', 'Repayment made', 'Reimbursement', 'Refund', 'Adjustment'];
const CATS = {
  Accommodation: ['Room', 'Room rent,Maintenance,Electricity,Water,Household supplies', 'Wi-Fi:Wi-Fi'],
  Transportation: ['Travel', 'Public transport,Cab,Vehicle maintenance,Parking', 'Petrol:Petrol'],
  Food: ['Food', 'Groceries,Restaurant,Snacks,Beverages,Food delivery'],
  College: ['College', 'Printing,Photocopy,Stationery,Projects,Examination fees,College fees,Books,Other academic'],
  Communication: ['Mobile recharge', 'Mobile recharge,Family mobile recharge,Internet recharge', 'Wi-Fi recharge:Wi-Fi'],
  Personal: ['Shopping', 'Shopping,Clothing,Personal care,Subscriptions', 'Entertainment:Entertainment'],
  Healthcare: ['Medical', 'Medicine,Doctor,Medical tests'],
  Financial: ['Miscellaneous', 'Bank charges,Interest,Other charges'],
  Miscellaneous: ['Miscellaneous', 'Other expenses']
};
const HEAD = {
  Transactions: ['ID', 'Date', 'Time', 'Type', 'Description', 'Amount', 'Category', 'Subcategory', 'Paid by', 'Received by', 'Method', 'Funding account', 'Destination account', 'Merchant', 'Reference', 'Participants', 'Split method', 'Status', 'Notes', 'Source', 'Created', 'Modified', 'Linked ID'],
  Ledger: ['Txn ID', 'Date', 'Bucket', 'Key', 'Amount', 'Sub'],
  'Expense Splits': ['Txn ID', 'Person', 'Share'],
  Accounts: ['Account', 'Opening balance', 'Current balance', 'Money in', 'Money out', 'Transfers in', 'Transfers out', 'Last transaction'],
  People: ['Name', 'Household?', 'Net (+ owes us)', 'Owes us', 'We owe'],
  Categories: ['Category', 'Subcategory', 'Budget head'],
  Budgets: ['Month (1st)', 'Budget head', 'Budget', 'Spent', 'Remaining', 'Used %', 'Status'],
  Loans: ['Loan ID', 'Date', 'Person', 'Direction', 'Principal', 'Repaid', 'Remaining', 'Due date', 'Description', 'Status'],
  'Audit Log': ['When', 'User', 'Action', 'Txn ID', 'Detail']
};

/* ---------- Pure accounting engine ---------- */
const paise = v => Math.round(Number(v) * 100);

/** Largest-remainder split; ties go to list order. */
function splitPaise(total, parts, method) {
  if (!parts.length) throw new Error('Add at least one participant');
  if (new Set(parts.map(p => p.name)).size !== parts.length) throw new Error('Duplicate participant');
  const w = parts.map(p => method === 'Equal' ? 1 : method === 'Custom' ? paise(p.v) : Number(p.v));
  if (w.some(x => !(x >= 0))) throw new Error('Invalid share value');
  const sum = w.reduce((a, b) => a + b, 0);
  if (method === 'Percent' && Math.abs(sum - 100) > 0.001) throw new Error('Percentages must total 100');
  if (method === 'Custom' && sum !== total) throw new Error('Custom shares must equal the amount');
  if (!sum) throw new Error('Shares cannot all be zero');
  const raw = w.map(x => total * x / sum);
  const out = raw.map(x => Math.floor(x + 1e-9));
  let left = total - out.reduce((a, b) => a + b, 0);
  raw.map((x, i) => [x - out[i], i]).sort((a, b) => b[0] - a[0] || a[1] - b[1])
    .forEach(r => { if (left > 0) { out[r[1]]++; left--; } });
  return out;
}

/** Returns {entries:[[bucket,key,rupees,sub]], splits:[[person,rupees]]} */
function buildEntries(t, household, orig) {
  const A = paise(t.amount), E = [], S = [];
  const add = (b, k, v, sub) => { if (v) E.push([b, k, v / 100, sub || '']); };
  const need = (v, label) => { if (!v) throw new Error(label + ' is required'); return v; };
  const home = n => household.indexOf(n) >= 0;
  if (!A || (A < 0 && t.type !== 'Adjustment')) throw new Error('Enter a valid amount');

  if (t.type === 'Expense') {
    need(t.category, 'Category');
    const payer = need(t.paidBy, 'Paid by');
    const parts = t.participants.length ? t.participants : [{ name: home(payer) ? payer : household[0], v: 0 }];
    const shares = splitPaise(A, parts, t.participants.length ? t.splitMethod : 'Equal');
    let ours = 0;
    parts.forEach((p, i) => {
      S.push([p.name, shares[i] / 100]);
      if (home(p.name)) { ours += shares[i]; add('NET', t.head, shares[i], t.subcategory); }
      else if (home(payer)) add('REC', p.name, shares[i]);
    });
    if (home(payer)) {
      add('ACC', need(t.account, 'Funding account'), -A, 'out');
      add('EXP', t.category, A, t.subcategory);
    } else {
      if (!ours) throw new Error('No household share, nothing to record');
      add('EXP', t.category, ours, t.subcategory);
      add('REC', payer, -ours);
    }
  } else if (t.type === 'Refund') {
    if (!orig) throw new Error('Linked ID must be a confirmed expense paid by the household');
    const prior = paise(orig.refunded);
    if (prior + A > paise(orig.amount)) throw new Error('Refund exceeds the original expense');
    const at = x => x ? splitPaise(x, orig.splits.map(s => ({ name: s[0], v: s[1] })), 'Ratio') : orig.splits.map(() => 0);
    const before = at(prior), after = at(prior + A);
    add('ACC', need(t.account, 'Account'), A, 'in');
    add('EXP', orig.category, -A, orig.subcategory);
    orig.splits.forEach((s, i) => {
      const d = after[i] - before[i];
      if (home(s[0])) add('NET', orig.head, -d, orig.subcategory); else add('REC', s[0], -d);
    });
  } else if (t.type === 'Account transfer') {
    need(t.account, 'From account'); need(t.toAccount, 'To account');
    if (t.account === t.toAccount) throw new Error('Choose two different accounts');
    add('ACC', t.account, -A, 'xout'); add('ACC', t.toAccount, A, 'xin');
  } else if (t.type === 'Income') {
    add('ACC', need(t.account, 'Account'), A, 'in');
    add('INC', need(t.person, 'Source'), A);
  } else if (t.type === 'Adjustment') {
    need(t.notes, 'Notes (reason)');
    add('ACC', need(t.account, 'Account'), A, 'adj');
  } else {
    if (TYPES.indexOf(t.type) < 0) throw new Error('Unknown type');
    const p = need(t.person, 'Person');
    const sign = ['Loan received', 'Repayment received', 'Reimbursement'].indexOf(t.type) >= 0 ? 1 : -1;
    add('ACC', need(t.account, 'Account'), sign * A, sign > 0 ? 'in' : 'out');
    add('REC', p, -sign * A);
  }
  return { entries: E, splits: S };
}

/* ---------- Sheets layer ---------- */
const ss = () => SpreadsheetApp.getActive();
const rows = n => ss().getSheetByName(n).getDataRange().getValues().slice(1).filter(r => r[0] !== '');
const append = (n, data) => {
  if (!data.length) return;
  const s = ss().getSheetByName(n);
  s.getRange(s.getLastRow() + 1, 1, data.length, data[0].length).setValues(data);
};
const audit = (action, id, detail) => append('Audit Log', [[new Date(), Session.getActiveUser().getEmail(), action, id, detail]]);
const safe = v => /^[=+\-@]/.test(String(v || '')) ? "'" + v : (v || '');

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Finance')
    .addItem('New transaction', 'showForm').addItem('Void a transaction', 'voidPrompt')
    .addItem('Run accounting tests', 'runTests').addItem('Setup sheets', 'setupSheets').addItem('Setup phase 2-3', 'setupPhase23').addItem('Process pending', 'processPending').addItem('Import statement', 'importStatement').addItem('Install triggers', 'installTriggers').addToUi();
}
function showForm() {
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutputFromFile('Form').setTitle('New transaction'));
}
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Form').setTitle('Finance entry')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
/** Fills Categories with the defaults when the sheet is empty. Safe to call any time. */
function seedCategories() {
  if (rows('Categories').length) return;
  Object.keys(CATS).forEach(c => {
    const [head, list, extra] = CATS[c], data = list.split(',').map(s => [c, s, head]);
    if (extra) { const [s, h] = extra.split(':'); data.push([c, s, h]); }
    append('Categories', data);
  });
}
function getLists() {
  seedCategories();
  const accts = rows('Accounts').map(r => r[0]);
  return { types: TYPES, accounts: accts.length ? accts : ACCOUNTS, people: rows('People').map(r => r[0]), house: rows('People').filter(r => r[1] === 'Y').map(r => r[0]), cats: rows('Categories') };
}

function createTransaction(t) {
  const lock = LockService.getDocumentLock() || LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const txns = rows('Transactions'), ledger = rows('Ledger');
    const live = id => txns.find(r => r[0] === id && r[17] === 'CONFIRMED');
    if (t.ref && txns.some(r => String(r[14]) === String(t.ref) && r[17] === 'CONFIRMED'))
      throw new Error('Duplicate: reference ' + t.ref + ' already recorded');
    if (!/^\d{4}-\d\d-\d\d$/.test(t.date)) throw new Error('Date is required');
    const d = t.date.split('-'), date = new Date(d[0], d[1] - 1, d[2]);
    const household = rows('People').filter(r => r[1] === 'Y').map(r => r[0]);
    const cat = rows('Categories').find(r => r[0] === t.category && r[1] === t.subcategory);
    t.head = cat ? cat[2] : 'Miscellaneous';
    if (t.type !== 'Expense') t.category = t.subcategory = t.paidBy = '';

    let orig = null;
    const o = t.type === 'Refund' && live(t.linked);
    if (o && o[3] === 'Expense' && household.indexOf(o[8]) >= 0) {
      const c = rows('Categories').find(r => r[0] === o[6] && r[1] === o[7]);
      orig = {
        amount: o[5], category: o[6], subcategory: o[7], head: c ? c[2] : 'Miscellaneous',
        splits: rows('Expense Splits').filter(r => r[0] === o[0]).map(r => [r[1], r[2]]),
        refunded: txns.filter(r => r[3] === 'Refund' && r[22] === o[0] && r[17] === 'CONFIRMED').reduce((a, r) => a + r[5], 0)
      };
    }
    const res = buildEntries(t, household, orig);

    if (t.linked && /^Repayment/.test(t.type)) {
      const loan = live(t.linked);
      const want = t.type === 'Repayment received' ? 'Loan given' : 'Loan received';
      if (!loan || loan[3] !== want || loan[9] !== t.person) throw new Error('Linked loan does not match this person and direction');
      const paid = ledger.filter(r => r[2] === 'LOANPAID' && r[3] === t.linked).reduce((a, r) => a + paise(r[4]), 0);
      if (paid + paise(t.amount) > paise(loan[5])) throw new Error('Repayment exceeds the loan remaining');
      res.entries.push(['LOANPAID', t.linked, Number(t.amount), '']);
    } else if (/^(Repayment|Reimbursement)/.test(t.type)) {
      const net = ledger.filter(r => r[2] === 'REC' && r[3] === t.person).reduce((a, r) => a + paise(r[4]), 0);
      const owed = t.type === 'Repayment made' ? -net : net;
      if (paise(t.amount) > owed) throw new Error('More than the outstanding balance (' + Math.max(owed, 0) / 100 + ')');
    }

    const id = 'TXN-' + t.date.replace(/-/g, '') + '-' + Utilities.getUuid().slice(0, 6);
    const isLoan = /^Loan/.test(t.type), now = new Date();
    if (isLoan) res.entries.push(['LOAN', id, Number(t.amount), '']);

    append('Ledger', res.entries.map(e => [id, date, e[0], e[1], e[2], e[3]]));
    append('Expense Splits', res.splits.map(s => [id, s[0], s[1]]));
    append('Transactions', [[id, date, now, t.type, safe(t.description), Number(t.amount), t.category || '', t.subcategory || '',
      t.paidBy || '', t.person || '', t.method || '', t.account || '', t.toAccount || '', safe(t.merchant), safe(t.ref),
      res.splits.map(s => s[0]).join(', '), res.splits.length ? t.splitMethod : '', 'CONFIRMED', safe(t.notes), t.source || 'Manual', now, now, t.linked || '']]);
    if (isLoan) {
      const s = ss().getSheetByName('Loans'), n = s.getLastRow() + 1;
      s.getRange(n, 1, 1, 10).setValues([[id, date, t.person, t.type,
        `=SUMIFS(Ledger!E:E,Ledger!C:C,"LOAN",Ledger!D:D,A${n})`,
        `=SUMIFS(Ledger!E:E,Ledger!C:C,"LOANPAID",Ledger!D:D,A${n})`,
        `=E${n}-F${n}`, t.due || '', safe(t.description),
        `=IF(E${n}=0,"VOID",IF(G${n}=0,"CLOSED",IF(F${n}>0,"PARTIAL","OPEN")))`]]);
    }
    audit('CREATE', id, JSON.stringify(t));
    return id;
  } finally { lock.releaseLock(); }
}

/** Never deletes: posts reversing entries. */
function voidTransaction(id) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    const txns = rows('Transactions'), i = txns.findIndex(r => r[0] === id && r[17] === 'CONFIRMED');
    if (i < 0) throw new Error('Confirmed transaction not found');
    if (txns.some(r => r[22] === id && r[17] === 'CONFIRMED')) throw new Error('Void its linked refunds or repayments first');
    append('Ledger', rows('Ledger').filter(r => r[0] === id).map(r => [id, r[1], r[2], r[3], -r[4], r[5]]));
    const s = ss().getSheetByName('Transactions');
    s.getRange(i + 2, 18).setValue('VOID');
    s.getRange(i + 2, 22).setValue(new Date());
    audit('VOID', id, '');
  } finally { lock.releaseLock(); }
}
function voidPrompt() {
  const ui = SpreadsheetApp.getUi(), r = ui.prompt('Transaction ID to void', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() === ui.Button.OK) voidTransaction(r.getResponseText().trim());
}

/* ---------- Setup (safe to re-run) ---------- */
function setupSheets() {
  const book = ss();
  book.setSpreadsheetLocale('en_IN');
  const make = n => book.getSheetByName(n) || book.insertSheet(n);
  Object.keys(HEAD).forEach(n => {
    const s = make(n);
    s.getRange(1, 1, 1, HEAD[n].length).setValues([HEAD[n]]).setFontWeight('bold').setBackground('#12343b').setFontColor('#ffffff');
    s.setFrozenRows(1);
  });
  const money = '₹#,##,##0.00;[Red]-₹#,##,##0.00';
  const fmt = (n, a, f) => book.getSheetByName(n).getRange(a).setNumberFormat(f);
  [['Transactions', 'F2:F'], ['Ledger', 'E2:E'], ['Expense Splits', 'C2:C'], ['Accounts', 'B2:G'], ['People', 'C2:E'], ['Budgets', 'C2:E'], ['Loans', 'E2:G']]
    .forEach(x => fmt(x[0], x[1], money));
  [['Transactions', 'B2:B'], ['Ledger', 'B2:B'], ['Accounts', 'H2:H'], ['Loans', 'B2:B'], ['Loans', 'H2:H'], ['Budgets', 'A2:A']]
    .forEach(x => fmt(x[0], x[1], 'dd-mm-yyyy'));
  fmt('Budgets', 'F2:F', '0%');

  const sum = (b, k, sub) => `SUMIFS(Ledger!E:E,Ledger!C:C,"${b}",Ledger!D:D,${k}${sub ? `,Ledger!F:F,"${sub}"` : ''})`;
  if (!rows('Accounts').length) append('Accounts', ACCOUNTS.map((a, i) => {
    const n = i + 2, k = 'A' + n;
    return [a, 0, `=B${n}+${sum('ACC', k)}`, '=' + sum('ACC', k, 'in'), '=-' + sum('ACC', k, 'out'),
      '=' + sum('ACC', k, 'xin'), '=-' + sum('ACC', k, 'xout'),
      `=IFERROR(1/(1/MAXIFS(Ledger!B:B,Ledger!C:C,"ACC",Ledger!D:D,${k})),"")`];
  }));
  if (!rows('People').length) {
    append('People', PEOPLE.map(p => [p, HOUSE.indexOf(p) >= 0 ? 'Y' : 'N', '', '', '']));
  }
  // Re-run setup after adding people: fills their formulas.
  rows('People').forEach((r, i) => {
    const n = i + 2;
    book.getSheetByName('People').getRange(n, 3, 1, 3).setFormulas([['=' + sum('REC', 'A' + n), `=MAX(C${n},0)`, `=MAX(-C${n},0)`]]);
  });
  seedCategories();
  if (!rows('Budgets').length) {
    const m = new Date(); m.setDate(1); m.setHours(0, 0, 0, 0);
    const heads = 'Room,Petrol,Food,Mobile recharge,Wi-Fi,College,Travel,Shopping,Entertainment,Medical,Miscellaneous'.split(',');
    append('Budgets', heads.map((h, i) => {
      const n = i + 2;
      return [m, h, 0, `=SUMIFS(Ledger!E:E,Ledger!C:C,"NET",Ledger!D:D,B${n},Ledger!B:B,">="&A${n},Ledger!B:B,"<"&EDATE(A${n},1))`,
        `=C${n}-D${n}`, `=IF(C${n}>0,D${n}/C${n},0)`, `=IF(F${n}>=1,"EXCEEDED",IF(F${n}>=0.9,"HIGH",IF(F${n}>=0.75,"WARNING","OK")))`];
    }));
    const s = book.getSheetByName('Budgets'), range = s.getRange('G2:G');
    s.setConditionalFormatRules([['EXCEEDED', '#f4a6a6'], ['HIGH', '#f9c58d'], ['WARNING', '#fdeaa0']].map(x =>
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(x[0]).setBackground(x[1]).setRanges([range]).build()));
  }
  buildViews(make, money);
  book.getSheetByName('Ledger').protect().setWarningOnly(true);
}

function buildViews(make, money) {
  const d = make('Dashboard');
  if (d.getLastRow()) return;
  const period = b => `=SUMIFS(Ledger!E:E,Ledger!C:C,"${b}",Ledger!B:B,">="&B2,Ledger!B:B,"<="&B3)`;
  d.getRange('A1:B14').setValues([
    ['HOUSEHOLD FINANCE', ''],
    ['From', '=EOMONTH(TODAY(),-1)+1'], ['To', '=TODAY()'],
    ['Income (period)', period('INC')], ['Gross spend (period)', period('EXP')], ['Our own cost (period)', period('NET')],
    ['Total account balance', '=SUM(Accounts!C2:C)'], ['To receive', '=SUM(People!D2:D)'], ['To pay', '=SUM(People!E2:E)'],
    ['Net receivable', '=B8-B9'], ['Budget remaining (this month)', '=SUMIFS(Budgets!E:E,Budgets!A:A,EOMONTH(TODAY(),-1)+1)'],
    ['Loans lent, outstanding', '=SUMIFS(Loans!G:G,Loans!D:D,"Loan given")'],
    ['Loans borrowed, outstanding', '=SUMIFS(Loans!G:G,Loans!D:D,"Loan received")'],
    ['Financial position', '=B7+B10']]);
  d.getRange('B2:B3').setNumberFormat('dd-mm-yyyy').setBackground('#fff3c4');
  d.getRange('B4:B14').setNumberFormat(money).setFontSize(14).setFontWeight('bold');
  d.getRange('A1').setFontSize(18).setFontWeight('bold');
  d.getRange('D1').setFormula('=QUERY({Accounts!A1:A,Accounts!C1:C},"select * where Col1 is not null",1)');
  d.getRange('D8').setFormula('=IFERROR(QUERY(Ledger!A:F,"select D, sum(E) where C=\'EXP\' group by D order by sum(E) desc label D \'Category\', sum(E) \'All-time spend\'",1),"No spend yet")');
  d.getRange('E2:E20').setNumberFormat(money);
  d.setColumnWidth(1, 220).setColumnWidth(2, 150).setColumnWidth(4, 150);
  d.insertChart(d.newChart().asPieChart().addRange(d.getRange('D8:E17')).setPosition(16, 1, 0, 0).setOption('title', 'Spend by category').build());

  const l = make('Individual Ledgers');
  l.getRange('A1:B1').setValues([['Person', 'Aeran']]);
  l.getRange('B1').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(ss().getRange('People!A2:A')).build());
  l.getRange('A3:C3').setValues([['Date', 'Txn ID', 'Change (+ owes us)']]).setFontWeight('bold');
  l.getRange('A4').setFormula('=IFERROR(SORT(FILTER({Ledger!B2:B,Ledger!A2:A,Ledger!E2:E},Ledger!C2:C="REC",Ledger!D2:D=B1),1,TRUE),"No entries")');
  l.getRange('A4:A').setNumberFormat('dd-mm-yyyy');
  l.getRange('C4:C').setNumberFormat(money);
}

/* ---------- Tests: in-memory, never touch your data ---------- */
function runTests() {
  const base = { account: 'HDFC', paidBy: 'Mohit', participants: [], category: 'Food', head: 'Food' };
  const run = (o, orig) => buildEntries(Object.assign({}, base, o), HOUSE, orig).entries;
  const total = (e, b, k) => e.filter(x => x[0] === b && (!k || x[1] === k)).reduce((a, x) => a + x[2], 0);
  let count = 0;
  const eq = (got, want, name) => { if (Math.abs(got - want) > 0.001) throw new Error(name + ': got ' + got + ', want ' + want); count++; };

  let e = run({ type: 'Income', amount: 10000, person: 'Parents' });
  eq(total(e, 'ACC'), 10000, 'T1 bank'); eq(total(e, 'INC'), 10000, 'T1 income');
  e = run({ type: 'Expense', amount: 1000 });
  eq(total(e, 'ACC'), -1000, 'T2 bank'); eq(total(e, 'EXP'), 1000, 'T2 spend');
  e = run({ type: 'Account transfer', amount: 2000, toAccount: 'Slice Account 1' });
  eq(total(e, 'ACC'), 0, 'T3 combined'); eq(total(e, 'EXP'), 0, 'T3 spend');
  e = run({ type: 'Expense', amount: 1000, splitMethod: 'Percent', participants: [{ name: 'Mohit', v: 50 }, { name: 'Aeran', v: 30 }, { name: 'Utkarsha', v: 20 }] });
  eq(total(e, 'REC', 'Aeran'), 300, 'T4 Aeran'); eq(total(e, 'REC', 'Utkarsha'), 200, 'T4 Utkarsha'); eq(total(e, 'NET'), 500, 'T4 ours');
  e = run({ type: 'Repayment received', amount: 200, person: 'Aeran' });
  eq(total(e, 'REC'), -200, 'T5 owed'); eq(total(e, 'INC'), 0, 'T5 income');
  e = run({ type: 'Loan given', amount: 2000, person: 'Lokesh' });
  eq(total(e, 'ACC'), -2000, 'T6 bank'); eq(total(e, 'REC'), 2000, 'T6 receivable'); eq(total(e, 'EXP'), 0, 'T6 spend');
  e = run({ type: 'Repayment received', amount: 500, person: 'Lokesh' });
  eq(2000 + total(e, 'REC'), 1500, 'T7 remaining');
  e = run({ type: 'Refund', amount: 200 }, { amount: 1000, category: 'Food', head: 'Food', refunded: 0, splits: [['Mohit', 1000]] });
  eq(1000 + total(e, 'EXP'), 800, 'T10 net'); eq(total(e, 'ACC'), 200, 'T10 bank');
  eq(splitPaise(10000, [{ name: 'a' }, { name: 'b' }, { name: 'c' }], 'Equal').join() === '3334,3333,3333' ? 1 : 0, 1, 'rounding');
  runTests2();
  console.log('All ' + count + ' checks passed');
  try { ss().toast('All ' + count + ' checks passed'); } catch (err) {}
}

/** For the entry form: open loans and recent expenses, so IDs never need typing. Dates are sent as text. */
function getLinkables() {
  const f = d => Utilities.formatDate(new Date(d), Session.getScriptTimeZone(), 'dd-MM-yyyy');
  return {
    loans: rows('Loans').filter(r => Number(r[6]) > 0.004).map(r => ({ id: r[0], person: r[2], type: r[3], left: Number(r[6]) })),
    exp: rows('Transactions').filter(r => r[3] === 'Expense' && r[17] === 'CONFIRMED').slice(-40).reverse()
      .map(r => ({ id: r[0], label: f(r[1]) + ' · ' + (r[4] || r[7] || r[6]) + ' · ₹' + r[5] }))
  };
}

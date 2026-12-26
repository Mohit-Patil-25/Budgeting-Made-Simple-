/** Phase 3: recurring, budget carry-forward, settlements, reconciliation, reports, search, triggers. */
const EXTRA = {
  'Pending Review': PENDING,
  'Merchant Rules': ['Keyword', 'Category', 'Subcategory', 'Person'],
  'Statement Import': ['Date', 'Description', 'Debit', 'Credit', 'Reference', 'Account', 'Imported?'],
  'Recurring Expenses': ['Recurring ID', 'Description', 'Amount', 'Category', 'Subcategory', 'Frequency', 'Next date', 'Funding account', 'Participants', 'Active', 'Anchor day'],
  Settlements: [], Reconciliation: [], 'Monthly Reports': [], Search: []
};
const LIST = (s, a) => SpreadsheetApp.newDataValidation().requireValueInList(a, true).setAllowInvalid(false).build();
const RANGE = a => SpreadsheetApp.newDataValidation().requireValueInRange(ss().getRange(a), true).build();

function setupPhase23() {
  const book = ss(), money = '₹#,##,##0.00;[Red]-₹#,##,##0.00', date = 'dd-mm-yyyy';
  Object.keys(EXTRA).forEach(n => {
    const s = book.getSheetByName(n) || book.insertSheet(n);
    if (EXTRA[n].length) s.getRange(1, 1, 1, EXTRA[n].length).setValues([EXTRA[n]]).setFontWeight('bold').setBackground('#12343b').setFontColor('#fff');
    s.setFrozenRows(EXTRA[n].length ? 1 : 0);
  });
  const sh = n => book.getSheetByName(n);
  const p = sh('Pending Review');
  p.getRange('A2:A').setNumberFormat(date); p.getRange('B2:B').setNumberFormat(money);
  p.getRange('P2:P').setDataValidation(LIST(0, ['Approve', 'Reject']));
  p.getRange('I2:I').setDataValidation(LIST(0, TYPES));
  p.getRange('E2:E').setDataValidation(RANGE('Accounts!A2:A')); p.getRange('N2:N').setDataValidation(RANGE('Accounts!A2:A'));
  p.setConditionalFormatRules([['POSSIBLE DUPLICATE', '#f9c58d'], ['DUPLICATE', '#f4a6a6'], ['PENDING', '#fdeaa0'], ['APPROVED', '#c8e6c9']].map(x =>
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(x[0]).setBackground(x[1]).setRanges([p.getRange('Q2:Q')]).build()));
  if (!rows('Merchant Rules').length) append('Merchant Rules', [['Jio', 'Communication', 'Mobile recharge', ''], ['Airtel', 'Communication', 'Mobile recharge', ''],
    ['Petrol', 'Transportation', 'Petrol', ''], ['Mahavitaran', 'Accommodation', 'Electricity', ''], ['Xerox', 'College', 'Photocopy', ''], ['Swiggy', 'Food', 'Food delivery', ''], ['Zomato', 'Food', 'Food delivery', '']]);
  const r = sh('Recurring Expenses');
  r.getRange('G2:G').setNumberFormat(date); r.getRange('C2:C').setNumberFormat(money);
  r.getRange('F2:F').setDataValidation(LIST(0, ['Monthly', 'Weekly', 'Yearly'])); r.getRange('J2:J').setDataValidation(LIST(0, ['Y', 'N']));

  // Budgets: Budget = Base + Carried in (unused budget of the previous month; overspend does not carry).
  const b = sh('Budgets');
  if (b.getRange('H1').getValue() !== 'Base') {
    b.getRange('H1:I1').setValues([['Base', 'Carried in']]).setFontWeight('bold').setBackground('#12343b').setFontColor('#fff');
    const n = rows('Budgets').length;
    if (n) {
      b.getRange(2, 8, n, 1).setValues(b.getRange(2, 3, n, 1).getValues());
      b.getRange(2, 9, n, 1).setValue(0);
      b.getRange(2, 3, n, 1).setFormulas(Array.from({ length: n }, (_, i) => ['=H' + (i + 2) + '+I' + (i + 2)]));
    }
    b.getRange('H2:I').setNumberFormat(money);
  }
  sh('Settlements').getRange('A1').setFormula(`=IFERROR(QUERY(People!A2:E,"select A,D,E where B='N' and (D>0.005 or E>0.005) label A 'Person', D 'Owes us', E 'We owe'",1),"All settled")`);
  sh('Settlements').getRange('B2:C').setNumberFormat(money);
  sh('Settlements').getRange('E1:E2').setValues([['Record a repayment with type Repayment received / Repayment made (Finance > New transaction).'], ['Household members are excluded: their money is one pool.']]);

  const rc = sh('Reconciliation');
  rc.getRange('A1:E1').setValues([['Account', 'Book balance', 'Statement balance (enter)', 'Difference', 'Status']]).setFontWeight('bold').setBackground('#12343b').setFontColor('#fff');
  rc.getRange('A2:E5').setFormulas([2, 3, 4, 5].map(n => [`=Accounts!A${n}`, `=Accounts!C${n}`, '', `=IF(C${n}="","",ROUND(B${n}-C${n},2))`,
    `=IF(C${n}="","Enter statement balance",IF(ABS(D${n})<0.005,"RECONCILED","DISCREPANCY"))`]));
  rc.getRange('B2:D5').setNumberFormat(money);
  rc.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('DISCREPANCY').setBackground('#f4a6a6').setRanges([rc.getRange('E2:E5')]).build()]);
  buildReports(money, date); buildSearch(money, date);
  rollBudgets();
}

function buildReports(money, date) {
  const m = ss().getSheetByName('Monthly Reports');
  if (m.getLastRow()) return;
  const inM = `Ledger!B:B,">="&$B$1,Ledger!B:B,"<"&EDATE($B$1,1)`, S = (b, extra) => `SUMIFS(Ledger!E:E,Ledger!C:C,"${b}",${extra || ''}${inM})`;
  m.getRange('A1:B6').setFormulas([['Month (1st of month)', '=EOMONTH(TODAY(),-1)+1'], ['Income', '=' + S('INC')], ['Gross spend', '=' + S('EXP')],
    ['Our own cost', '=' + S('NET')], ['Net saved (income - own cost)', '=B2-B4'], ['Closing balance (all accounts)', '=SUM(Accounts!C2:C)']]);
  m.getRange('B1').setNumberFormat(date); m.getRange('B2:B6').setNumberFormat(money);
  m.getRange('A9:B9').setValues([['Category', 'Spend']]);
  m.getRange('A10').setFormula('=UNIQUE(Categories!A2:A)');
  m.getRange('B10').setFormula(`=ARRAYFORMULA(IF(A10:A="","",SUMIFS(Ledger!E:E,Ledger!C:C,"EXP",Ledger!D:D,A10:A,${inM})))`);
  m.getRange('D9:E9').setValues([['Account', 'Spent from']]);
  m.getRange('D10').setFormula('=Accounts!A2:A');
  m.getRange('E10').setFormula(`=ARRAYFORMULA(IF(D10:D="","",-SUMIFS(Ledger!E:E,Ledger!C:C,"ACC",Ledger!D:D,D10:D,Ledger!F:F,"out",${inM})))`);
  m.getRange('G2:I2').setValues([['Month', 'Income', 'Spend']]);
  m.getRange('G3:I8').setFormulas([5, 4, 3, 2, 1, 0].map((k, i) => {
    const n = i + 3, mm = `Ledger!B:B,">="&G${n},Ledger!B:B,"<"&EDATE(G${n},1)`;
    return [`=EDATE($B$1,-${k})`, `=SUMIFS(Ledger!E:E,Ledger!C:C,"INC",${mm})`, `=SUMIFS(Ledger!E:E,Ledger!C:C,"EXP",${mm})`];
  }));
  m.getRange('K2:L2').setValues([['Week starting', 'Spend']]);
  m.getRange('K3:L10').setFormulas([7, 6, 5, 4, 3, 2, 1, 0].map((k, i) => {
    const n = i + 3;
    return [`=TODAY()-WEEKDAY(TODAY(),2)+1-${7 * k}`, `=SUMIFS(Ledger!E:E,Ledger!C:C,"EXP",Ledger!B:B,">="&K${n},Ledger!B:B,"<"&K${n}+7)`];
  }));
  m.getRange('N2').setFormula(`=IFERROR(QUERY(Budgets!A:F,"select B,C,D where A = date '"&TEXT($B$1,"yyyy-mm-dd")&"'",1),"No budgets")`);
  m.getRange('P2').setFormula('=IFERROR(QUERY(A10:B,"select A,B where B > 0 order by B desc limit 5 label A \'Top 5 categories\', B \'Spend\'",1),"")');
  m.getRange('G3:G8').setNumberFormat('mmm yyyy'); m.getRange('K3:K10').setNumberFormat(date);
  m.getRange('B10:B,E10:E,H3:I8,L3:L10,O3:P8'.split(',')[0]).setNumberFormat(money);
  ['E10:E', 'H3:I8', 'L3:L10', 'O3:O', 'Q3:Q'].forEach(a => m.getRange(a).setNumberFormat(money));
  const chart = (c, rng, pos, title) => m.insertChart(m.newChart().setChartType(c).addRange(m.getRange(rng)).setPosition(pos[0], pos[1], 0, 0).setOption('title', title).build());
  chart(Charts.ChartType.PIE, 'A9:B19', [22, 1], 'Spend by category');
  chart(Charts.ChartType.COLUMN, 'G2:I8', [22, 5], 'Income vs spend');
  chart(Charts.ChartType.LINE, 'K2:L10', [22, 9], 'Weekly spend');
  chart(Charts.ChartType.BAR, 'N2:P14', [40, 1], 'Budget vs actual');
}

function buildSearch(money, date) {
  const s = ss().getSheetByName('Search');
  if (s.getLastRow()) return;
  s.getRange('A1:B7').setValues([['From', ''], ['To', ''], ['Category', ''], ['Person', ''], ['Account', ''], ['Payment app', ''], ['Total of results', '']]);
  s.getRange('B1:B2').setNumberFormat(date).setBackground('#fff3c4');
  s.getRange('B1').setFormula('=EOMONTH(TODAY(),-1)+1'); s.getRange('B2').setFormula('=TODAY()');
  s.getRange('B3').setDataValidation(RANGE('Categories!A2:A')); s.getRange('B4').setDataValidation(RANGE('People!A2:A'));
  s.getRange('B5').setDataValidation(RANGE('Accounts!A2:A')); s.getRange('B6').setDataValidation(LIST(0, ['PhonePe', 'Google Pay', 'Slice', 'Cash', 'Other', 'Bank alert', 'Statement']));
  s.getRange('B7').setFormula('=SUM(E10:E)').setNumberFormat(money);
  s.getRange('A9:E9').setValues([['ID', 'Date', 'Type', 'Description', 'Amount']]).setFontWeight('bold');
  const T = c => `Transactions!${c}2:${c}`;
  s.getRange('A10').setFormula(`=IFERROR(FILTER({${T('A')},${T('B')},${T('D')},${T('E')},${T('F')}},${T('R')}="CONFIRMED",${T('B')}>=B1,${T('B')}<=B2,` +
    `(B3="")+(${T('G')}=B3)>0,(B4="")+(${T('I')}=B4)+(${T('J')}=B4)+ISNUMBER(SEARCH(B4,${T('P')}))>0,` +
    `(B5="")+(${T('L')}=B5)+(${T('M')}=B5)>0,(B6="")+(${T('K')}=B6)>0),"No matches")`);
  s.getRange('B10:B').setNumberFormat(date); s.getRange('E10:E').setNumberFormat(money);
}

/* ---- Budget carry-forward ---- */
function rollBudgets() {
  const s = ss().getSheetByName('Budgets'), data = s.getDataRange().getValues().slice(1).map((r, i) => ({ m: new Date(r[0]), head: r[1], row: i + 2 })).filter(x => x.head);
  if (!data.length) return;
  const cur = new Date(); cur.setDate(1); cur.setHours(0, 0, 0, 0);
  const latest = Math.max.apply(null, data.map(x => x.m.getTime()));
  let last = data.filter(x => x.m.getTime() === latest), next = s.getLastRow() + 1, m = new Date(latest), out = [];
  for (m.setMonth(m.getMonth() + 1); m <= cur; m.setMonth(m.getMonth() + 1)) {
    const mine = new Date(m), cell = [];
    last = last.map(x => {
      const n = next + out.length;
      out.push([mine, x.head, `=H${n}+I${n}`,
        `=SUMIFS(Ledger!E:E,Ledger!C:C,"NET",Ledger!D:D,B${n},Ledger!B:B,">="&A${n},Ledger!B:B,"<"&EDATE(A${n},1))`,
        `=C${n}-D${n}`, `=IF(C${n}>0,D${n}/C${n},0)`, `=IF(F${n}>=1,"EXCEEDED",IF(F${n}>=0.9,"HIGH",IF(F${n}>=0.75,"WARNING","OK")))`,
        `=H${x.row}`, `=MAX(0,E${x.row})`]);
      return { m: mine, head: x.head, row: n };
    });
  }
  if (out.length) { s.getRange(next, 1, out.length, 9).setValues(out); s.getRange(next, 1, out.length, 1).setNumberFormat('dd-mm-yyyy'); }
}

/* ---- Recurring: creates Pending Review suggestions only, never confirmed payments ---- */
function nextDate(d, freq, anchor) {
  const x = new Date(d);
  if (freq === 'Weekly') return new Date(x.getFullYear(), x.getMonth(), x.getDate() + 7);
  const months = freq === 'Yearly' ? 12 : 1, y = x.getFullYear(), mo = x.getMonth() + months;
  const last = new Date(y, mo + 1, 0).getDate();
  return new Date(y, mo, Math.min(anchor || x.getDate(), last));
}
function runRecurring() {
  const s = ss().getSheetByName('Recurring Expenses'), data = s.getDataRange().getValues(), horizon = new Date(Date.now() + 3 * 864e5), items = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0] || r[9] !== 'Y' || !r[6]) continue;
    let d = new Date(r[6]);
    while (d <= horizon) {
      items.push({ date: d, amount: r[2], direction: 'debit', merchant: r[1], account: r[7], category: r[3], subcategory: r[4], splitWith: r[8],
        source: 'Recurring:' + r[0], method: 'Recurring' });
      d = nextDate(d, r[5], r[10]);
    }
    s.getRange(i + 1, 7).setValue(d);
  }
  const n = addPending(items, 2);
  if (n) MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Finance: ' + n + ' recurring payment(s) to confirm', 'Open Pending Review and Approve or Reject them. Nothing is counted until you approve.');
  return n;
}

/* ---- Reconciliation + reports + triggers ---- */
function reconcileAccounts() {
  const bad = rows('Reconciliation').filter(r => r[4] === 'DISCREPANCY');
  bad.forEach(r => audit('RECONCILE_DIFF', '', r[0] + ': book ' + r[1] + ' vs statement ' + r[2]));
  return bad.length ? bad.length + ' account(s) differ. Check Pending Review, then post an Adjustment.' : 'All entered accounts reconcile.';
}
/** Freezes the Monthly Reports sheet (for the month in B1) into a values-only copy. */
function generateMonthlyReport() {
  const src = ss().getSheetByName('Monthly Reports'), month = Utilities.formatDate(new Date(src.getRange('B1').getValue()), tz(), 'yyyy-MM');
  const c = src.copyTo(ss()).setName('Report ' + month + ' ' + Utilities.getUuid().slice(0, 4));
  const r = c.getDataRange(); r.setValues(r.getValues());
}
function runHourly() { importBankNotifications(); processPending(); }
function runDaily() { rollBudgets(); runRecurring(); }
function installTriggers() {
  ScriptApp.getProjectTriggers().filter(t => ['runHourly', 'runDaily'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runHourly').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('runDaily').timeBased().everyDays(1).atHour(6).create();
}

/* ---- Tests (pure logic; run from the Finance menu or node) ---- */
function runTests2() {
  let n = 0;
  const ok = (c, name) => { if (!c) throw new Error('FAIL ' + name); n++; };
  const it = { day: '2026-12-01', dayMs: Date.UTC(2026, 11, 1), amount: 450, direction: 'debit', account: 'HDFC', merchant: 'Jio', ref: '612345678901' };
  const first = dupStatus(it, [], [], 1);
  ok(first.status === 'PENDING', 'T8 first import pending');
  ok(dupStatus(it, [first.key], [], 1).status === 'DUPLICATE', 'T8 second import flagged');
  ok(dupStatus(it, [], [{ ref: '612345678901', amount: 450, day: it.dayMs, account: 'HDFC' }], 1).status === 'DUPLICATE', 'T8 already confirmed');
  const noRef = Object.assign({}, it, { ref: '' });
  ok(dupStatus(noRef, [], [{ ref: '', amount: 450, day: it.dayMs + 864e5, account: 'HDFC' }], 1).status === 'POSSIBLE DUPLICATE', 'near match');
  ok(dupStatus(noRef, [], [{ ref: '', amount: 450, day: it.dayMs, account: 'Cash' }], 1).status === 'PENDING', 'other account is not a duplicate');
  const rules = [['Jio', 'Communication', 'Mobile recharge', ''], ['Jio Fiber', 'Communication', 'Internet recharge', '']];
  ok(suggest('JIO FIBER BILL', rules)[2] === 'Internet recharge', 'longest keyword wins');
  ok(suggest('Local shop', rules) === null, 'no rule');
  const a = parseAlert('Rs.450.00 debited from a/c XX1234 on 01-12-26 to VPA jio@upi (UPI Ref No 612345678901).', 'alerts@hdfcbank.net');
  ok(a && a.amount === 450 && a.direction === 'debit' && a.ref === '612345678901' && a.account === 'HDFC', 'parse debit');
  ok(parseAlert('Your OTP is 123456', 'x') === null, 'ignores non-transactions');
  const f = (d, fr, an) => { const x = nextDate(d, fr, an); return x.getFullYear() + '-' + (x.getMonth() + 1) + '-' + x.getDate(); };
  ok(f(new Date(2027, 0, 31), 'Monthly', 31) === '2027-2-28', 'month end clamp');
  ok(f(new Date(2027, 1, 28), 'Monthly', 31) === '2027-3-31', 'anchor recovers');
  ok(f(new Date(2027, 11, 15), 'Monthly', 15) === '2028-1-15', 'year rollover');
  ok(f(new Date(2027, 0, 1), 'Weekly') === '2027-1-8', 'weekly');
  ok(splitPaise(100000, [{ v: 33.33 }, { v: 33.33 }, { v: 33.34 }].map((p, i) => ({ name: 'p' + i, v: p.v })), 'Percent').reduce((x, y) => x + y) === 100000, 'rounding sums');
  let threw = false; try { splitPaise(1000, [{ name: 'a', v: 60 }, { name: 'b', v: 30 }], 'Percent'); } catch (e) { threw = true; }
  ok(threw, 'bad percent rejected');
  console.log('Phase 2-3: ' + n + ' checks passed');
  try { ss().toast('Phase 2-3: ' + n + ' checks passed'); } catch (e) {}
}

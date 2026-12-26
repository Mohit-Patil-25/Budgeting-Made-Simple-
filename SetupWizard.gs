/**
 * SetupWizard.gs — Simplified sheet visibility, demo data mode,
 * clean reset, and weekly digest trigger.
 */

const SYSTEM_TABS = ['Ledger', 'Expense Splits', 'Audit Log', 'Categories', 'Monthly Reports'];

/** Hides internal/system tabs to keep the spreadsheet clean and uncluttered. */
function setupSimpleView() {
  const book = ss();
  SYSTEM_TABS.forEach(name => {
    const sh = book.getSheetByName(name);
    if (sh) sh.hideSheet();
  });
}

/** Unhides all tabs for full auditing or debugging. */
function showAllTabs() {
  const book = ss();
  book.getSheets().forEach(sh => sh.showSheet());
}

/** Loads a realistic sample dataset so new users/recruiters can explore immediately. */
function loadDemoData() {
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const samples = [
    { type: 'Income', date: today, amount: 15000, description: 'Monthly allowance', account: 'HDFC', person: 'Parents', method: 'Other', participants: [], splitMethod: 'Equal' },
    { type: 'Account transfer', date: today, amount: 3000, description: 'Top up Slice', account: 'HDFC', toAccount: 'Slice Account 1', method: 'PhonePe', participants: [], splitMethod: 'Equal' },
    { type: 'Expense', date: today, amount: 1200, description: 'Dinner with friends', category: 'Food', subcategory: 'Restaurant', paidBy: 'Mohit', account: 'Slice Account 1', method: 'Google Pay', splitMethod: 'Equal', participants: [{ name: 'Mohit', v: 0 }, { name: 'Aeran', v: 0 }, { name: 'Utkarsha', v: 0 }] },
    { type: 'Loan given', date: today, amount: 2000, description: 'Emergency cash to Lokesh', account: 'HDFC', person: 'Lokesh', method: 'PhonePe', participants: [], splitMethod: 'Equal' },
    { type: 'Repayment received', date: today, amount: 500, description: 'Partial repayment from Lokesh', account: 'HDFC', person: 'Lokesh', method: 'Google Pay', participants: [], splitMethod: 'Equal' }
  ];
  samples.forEach(s => {
    try { createTransaction(s); } catch (e) { Logger.log('Demo skip: ' + e.message); }
  });
}

/** Clears all transactional data while keeping Accounts, People, Categories, and Budgets. */
function resetToCleanLedger() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.alert('Reset Ledger', 'Clear all Transactions, Ledger, Splits, Loans, and Audit Log?', ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;
  ['Transactions', 'Ledger', 'Expense Splits', 'Loans', 'Audit Log'].forEach(name => {
    const sh = ss().getSheetByName(name);
    if (sh && sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  });
}

/** Installs a weekly Sunday 9 AM digest email trigger. */
function installWeeklyDigestTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendWeeklyDigest')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendWeeklyDigest')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(9)
    .create();
}

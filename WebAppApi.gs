/**
 * WebAppApi.gs — Backend endpoints for the multi-view Web App UI,
 * PDF export, Drive receipt upload, and weekly email digest.
 */

function ok_(data) { return { ok: true, data: data }; }
function err_(e) { return { ok: false, error: e && e.message ? e.message : String(e) }; }

/**
 * Computes live Dashboard KPIs, account balances, and filtered transactions.
 * @param {{month?: string, category?: string, person?: string, query?: string}} filters
 */
function getDashboardData(filters) {
  try {
    filters = filters || {};
    const now = new Date();
    const targetMonth = filters.month || Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM');
    const [yr, mo] = targetMonth.split('-').map(Number);

    const accts = rows('Accounts');
    const people = rows('People');
    const txns = rows('Transactions').filter(r => r[17] === 'CONFIRMED');
    const budgets = rows('Budgets');

    // Account balances
    const accountBalances = accts.map(r => ({
      name: r[0],
      balance: Number(r[2]) || 0
    }));
    const totalBalance = accountBalances.reduce((s, a) => s + a.balance, 0);

    // Monthly expenditure (from confirmed Expense & Refund transactions in targetMonth)
    let monthlySpend = 0;
    let monthlyIncome = 0;
    const catSpend = {};
    txns.forEach(r => {
      const d = r[1] instanceof Date ? r[1] : new Date(r[1]);
      if (d.getFullYear() === yr && (d.getMonth() + 1) === mo) {
        const amt = Number(r[5]) || 0;
        if (r[3] === 'Expense') {
          monthlySpend += amt;
          const c = r[6] || 'Miscellaneous';
          catSpend[c] = (catSpend[c] || 0) + amt;
        } else if (r[3] === 'Refund') {
          monthlySpend -= amt;
          const c = r[6] || 'Miscellaneous';
          catSpend[c] = (catSpend[c] || 0) - amt;
        } else if (r[3] === 'Income') {
          monthlyIncome += amt;
        }
      }
    });

    // Monthly budget total
    let totalBudget = 0;
    budgets.forEach(r => {
      const bd = r[0] instanceof Date ? r[0] : new Date(r[0]);
      if (bd.getFullYear() === yr && (bd.getMonth() + 1) === mo) {
        totalBudget += Number(r[2]) || 0;
      }
    });
    const remainingBudget = totalBudget - monthlySpend;

    // People-wise receivables / payables (exclude household members)
    let totalToCollect = 0;
    let totalToGive = 0;
    people.forEach(r => {
      if (r[1] === 'Y') return;
      const net = Number(r[2]) || 0;
      if (net > 0) totalToCollect += net;
      else if (net < 0) totalToGive += Math.abs(net);
    });

    const netFinancialPosition = totalBalance + totalToCollect - totalToGive;

    // Filtered transactions list (latest 50)
    const q = (filters.query || '').toLowerCase().trim();
    const filtered = txns.filter(r => {
      const d = r[1] instanceof Date ? r[1] : new Date(r[1]);
      const ym = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
      if (filters.month && ym !== filters.month) return false;
      if (filters.category && r[6] !== filters.category) return false;
      if (filters.person && r[8] !== filters.person && r[9] !== filters.person &&
          String(r[15] || '').indexOf(filters.person) < 0) return false;
      if (q) {
        const hay = [r[0], r[3], r[4], r[6], r[7], r[8], r[9], r[11], r[13], r[18]].join(' ').toLowerCase();
        if (hay.indexOf(q) < 0) return false;
      }
      return true;
    }).slice(-50).reverse().map(r => ({
      id: r[0],
      date: r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'dd-MM-yyyy') : String(r[1]),
      type: r[3],
      description: r[4] || r[3],
      amount: Number(r[5]) || 0,
      category: r[6] || '',
      account: r[11] || '',
      person: r[9] || r[8] || '',
      notes: r[18] || ''
    }));

    const topCategories = Object.keys(catSpend)
      .map(k => ({ category: k, amount: catSpend[k] }))
      .filter(x => x.amount > 0)
      .sort((a, b) => b.amount - a.amount)
      .slice(0, 5);

    return ok_({
      month: targetMonth,
      kpis: {
        totalBalance,
        monthlySpend,
        monthlyIncome,
        totalBudget,
        remainingBudget,
        totalToCollect,
        totalToGive,
        netFinancialPosition
      },
      accountBalances,
      topCategories,
      transactions: filtered
    });
  } catch (e) {
    return err_(e);
  }
}

/**
 * Returns person-wise balances and minimum-transfer settlement plan.
 */
function getLedgersData() {
  try {
    const people = rows('People').filter(r => r[1] !== 'Y').map(r => ({
      name: r[0],
      net: Number(r[2]) || 0,
      owesUs: Number(r[3]) || 0,
      weOwe: Number(r[4]) || 0
    }));

    // Smart Settlement Optimizer (greedy min-cash-flow between Household & friends)
    const settlements = [];
    people.forEach(p => {
      if (Math.abs(p.net) >= 0.01) {
        if (p.net > 0) {
          settlements.push({ from: p.name, to: 'Household', amount: Math.round(p.net * 100) / 100 });
        } else {
          settlements.push({ from: 'Household', to: p.name, amount: Math.round(Math.abs(p.net) * 100) / 100 });
        }
      }
    });

    return ok_({ people, settlements });
  } catch (e) {
    return err_(e);
  }
}

/**
 * Returns pending imported transactions for in-app review.
 */
function getPendingItems() {
  try {
    const sh = ss().getSheetByName('Pending Review');
    if (!sh) return ok_([]);
    const data = sh.getDataRange().getValues();
    const items = [];
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (!r[0]) continue;
      if (String(r[10]).toUpperCase() === 'PENDING' || !r[10]) {
        items.push({
          row: i + 1,
          date: r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[0]),
          amount: Number(r[1]) || 0,
          type: r[2] || 'Expense',
          merchant: r[3] || '',
          method: r[4] || '',
          account: r[5] || '',
          ref: r[6] || '',
          source: r[7] || '',
          category: r[8] || '',
          subcategory: r[9] || '',
          dupStatus: r[11] || ''
        });
      }
    }
    return ok_(items);
  } catch (e) {
    return err_(e);
  }
}

/**
 * Approves or rejects a Pending Review row from the Web App.
 */
function resolvePendingItem(rowNum, action, overrides) {
  try {
    const sh = ss().getSheetByName('Pending Review');
    if (!sh) throw new Error('Pending Review sheet not found');
    const r = sh.getRange(rowNum, 1, 1, 12).getValues()[0];
    if (action === 'REJECT') {
      sh.getRange(rowNum, 11).setValue('REJECTED');
      audit('REJECT_PENDING', 'ROW-' + rowNum, r[3] || '');
      return ok_({ status: 'REJECTED' });
    }
    overrides = overrides || {};
    const dateStr = r[0] instanceof Date
      ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(r[0]).slice(0, 10);
    const txn = {
      type: overrides.type || r[2] || 'Expense',
      date: dateStr,
      amount: overrides.amount || r[1],
      description: overrides.description || r[3] || 'Imported transaction',
      category: overrides.category || r[8] || 'Miscellaneous',
      subcategory: overrides.subcategory || r[9] || 'Other expenses',
      paidBy: overrides.paidBy || HOUSE[0],
      account: overrides.account || r[5] || ACCOUNTS[0],
      method: r[4] || 'Other',
      merchant: r[3] || '',
      ref: r[6] || '',
      source: r[7] || 'Import',
      participants: [],
      splitMethod: 'Equal'
    };
    const id = createTransaction(txn);
    sh.getRange(rowNum, 11).setValue('APPROVED');
    return ok_({ status: 'APPROVED', id: id });
  } catch (e) {
    return err_(e);
  }
}

/**
 * Uploads a receipt photo to Google Drive ('Finance Receipts' folder) and returns its URL.
 */
function uploadReceipt(base64Data, fileName, mimeType) {
  try {
    const folderName = 'Finance Receipts';
    const folders = DriveApp.getFoldersByName(folderName);
    const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
    const bytes = Utilities.base64Decode(base64Data.split(',').pop());
    const blob = Utilities.newBlob(bytes, mimeType || 'image/jpeg', fileName || ('receipt_' + Date.now() + '.jpg'));
    const file = folder.createFile(blob);
    return ok_({ url: file.getUrl(), name: file.getName() });
  } catch (e) {
    return err_(e);
  }
}

/**
 * Generates a formatted Monthly Summary PDF and returns it as base64.
 */
function exportMonthlyPdf(monthStr) {
  try {
    const dash = getDashboardData({ month: monthStr });
    if (!dash.ok) throw new Error(dash.error);
    const d = dash.data;
    const ledgers = getLedgersData();
    const peopleRows = (ledgers.ok ? ledgers.data.people : [])
      .filter(p => Math.abs(p.net) >= 0.01)
      .map(p => `<tr><td>${p.name}</td><td style="text-align:right">${p.net > 0 ? 'Owes us ₹' + p.net.toFixed(2) : 'We owe ₹' + Math.abs(p.net).toFixed(2)}</td></tr>`)
      .join('');

    const acctRows = d.accountBalances
      .map(a => `<tr><td>${a.name}</td><td style="text-align:right">₹${a.balance.toFixed(2)}</td></tr>`)
      .join('');

    const catRows = d.topCategories
      .map(c => `<tr><td>${c.category}</td><td style="text-align:right">₹${c.amount.toFixed(2)}</td></tr>`)
      .join('');

    const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
      body{font-family:Arial,sans-serif;color:#12343b;padding:24px;font-size:13px}
      h1{color:#1f8a70;margin:0 0 4px} .sub{color:#6b7f84;margin-bottom:20px}
      .grid{display:table;width:100%;margin-bottom:18px}
      .kpi{display:table-cell;width:25%;padding:10px;background:#f3f6f6;border-radius:6px;text-align:center}
      .kpi b{display:block;font-size:16px;margin-top:4px}
      h2{font-size:14px;border-bottom:2px solid #1f8a70;padding-bottom:4px;margin-top:18px}
      table{width:100%;border-collapse:collapse;margin-top:6px}
      td,th{padding:6px 8px;border-bottom:1px solid #dbe4e6;text-align:left}
    </style></head><body>
      <h1>Household Finance Report — ${d.month}</h1>
      <div class="sub">Generated on ${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy HH:mm')}</div>
      <div class="grid">
        <div class="kpi">Total Balance<b>₹${d.kpis.totalBalance.toFixed(2)}</b></div>
        <div class="kpi">Monthly Spend<b>₹${d.kpis.monthlySpend.toFixed(2)}</b></div>
        <div class="kpi">To Collect<b>₹${d.kpis.totalToCollect.toFixed(2)}</b></div>
        <div class="kpi">To Give<b>₹${d.kpis.totalToGive.toFixed(2)}</b></div>
      </div>
      <h2>Account Balances</h2><table>${acctRows || '<tr><td colspan="2">No accounts</td></tr>'}</table>
      <h2>Top Expense Categories</h2><table>${catRows || '<tr><td colspan="2">No expenses this month</td></tr>'}</table>
      <h2>People Balances</h2><table>${peopleRows || '<tr><td colspan="2">All settled</td></tr>'}</table>
    </body></html>`;

    const pdf = Utilities.newBlob(html, 'text/html', 'report.html').getAs('application/pdf');
    return ok_({
      filename: 'Finance_Report_' + d.month + '.pdf',
      base64: Utilities.base64Encode(pdf.getBytes())
    });
  } catch (e) {
    return err_(e);
  }
}

/**
 * Sends a weekly financial digest email to the active user.
 */
function sendWeeklyDigest() {
  const email = Session.getActiveUser().getEmail();
  if (!email) return;
  const dash = getDashboardData({});
  if (!dash.ok) return;
  const d = dash.data;
  const html = `
    <h2>Weekly Finance Digest (${d.month})</h2>
    <p><b>Total Balance:</b> ₹${d.kpis.totalBalance.toFixed(2)}</p>
    <p><b>Monthly Spend:</b> ₹${d.kpis.monthlySpend.toFixed(2)} (Remaining Budget: ₹${d.kpis.remainingBudget.toFixed(2)})</p>
    <p><b>Left to Collect:</b> ₹${d.kpis.totalToCollect.toFixed(2)} | <b>Left to Give:</b> ₹${d.kpis.totalToGive.toFixed(2)}</p>
  `;
  MailApp.sendEmail({ to: email, subject: 'Weekly Finance Digest — ' + d.month, htmlBody: html });
}

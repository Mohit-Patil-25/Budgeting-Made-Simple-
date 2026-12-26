const assert = require('assert');
const fs = require('fs');
const vm = require('vm');

// Load pure accounting functions from Code.gs
const code = fs.readFileSync(__dirname + '/Code.gs', 'utf8');
const sandbox = { console };
vm.createContext(sandbox);
vm.runInContext(code.split('/* ---------- Sheets layer ---------- */')[0], sandbox);

const { splitPaise, buildEntries } = sandbox;
const HOUSE = ['Mohit', 'Rohit'];

const eq = (a, b) => assert.strictEqual(JSON.stringify(a), JSON.stringify(b));

// 1. Equal split with 1-paisa remainder
eq(splitPaise(10000, [{ name: 'Mohit' }, { name: 'Aeran' }, { name: 'Utkarsha' }], 'Equal'), [3334, 3333, 3333]);

// 2. Percent split
eq(splitPaise(100000, [{ name: 'Heramb', v: 50 }, { name: 'Aeran', v: 30 }, { name: 'Utkarsha', v: 20 }], 'Percent'), [50000, 30000, 20000]);

// 3. Income
const inc = buildEntries({ type: 'Income', amount: 10000, account: 'HDFC', person: 'Parents' }, HOUSE);
eq(inc.entries, [['ACC', 'HDFC', 10000, 'in'], ['INC', 'Parents', 10000, '']]);

// 4. Internal transfer (zero-sum)
const xfer = buildEntries({ type: 'Account transfer', amount: 2000, account: 'HDFC', toAccount: 'Slice Account 1' }, HOUSE);
eq(xfer.entries, [['ACC', 'HDFC', -2000, 'xout'], ['ACC', 'Slice Account 1', 2000, 'xin']]);

// 5. Shared expense
const exp = buildEntries({
  type: 'Expense', amount: 1000, category: 'Food', subcategory: 'Restaurant', head: 'Food',
  paidBy: 'Mohit', account: 'HDFC', splitMethod: 'Percent',
  participants: [{ name: 'Mohit', v: 50 }, { name: 'Aeran', v: 30 }, { name: 'Utkarsha', v: 20 }]
}, HOUSE);
eq(exp.splits, [['Mohit', 500], ['Aeran', 300], ['Utkarsha', 200]]);

// 6. Loan given & partial repayment
const loan = buildEntries({ type: 'Loan given', amount: 2000, account: 'HDFC', person: 'Lokesh' }, HOUSE);
eq(loan.entries, [['ACC', 'HDFC', -2000, 'out'], ['REC', 'Lokesh', 2000, '']]);

const repay = buildEntries({ type: 'Repayment received', amount: 500, account: 'HDFC', person: 'Lokesh' }, HOUSE);
eq(repay.entries, [['ACC', 'HDFC', 500, 'in'], ['REC', 'Lokesh', -500, '']]);

// 7. Refund against shared expense
const ref = buildEntries({ type: 'Refund', amount: 200, account: 'HDFC' }, HOUSE, {
  amount: 1000, category: 'Food', subcategory: 'Restaurant', head: 'Food',
  splits: [['Mohit', 500], ['Aeran', 500]], refunded: 0
});
eq(ref.entries, [['ACC', 'HDFC', 200, 'in'], ['EXP', 'Food', -200, 'Restaurant'], ['NET', 'Food', -100, 'Restaurant'], ['REC', 'Aeran', -100, '']]);

console.log('All 7 accounting unit tests passed!');

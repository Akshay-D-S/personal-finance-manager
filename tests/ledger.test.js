const test = require('node:test');
const assert = require('node:assert/strict');
const ledger = require('../src/ledger.js');

test('one savings account produces one account sheet', () => {
  const model = ledger.createLedger([{ name: 'Only Bank', type: 'savings', opening: 0 }]);
  const names = ledger.sheetNames(ledger.toZipFiles(model));
  assert.deepEqual(names, ['Accounts', 'Categories', 'Summary', 'Only Bank']);
});

test('savings and credit card sheets differ, and values round-trip', () => {
  let model = ledger.createLedger([
    { name: 'SBI', type: 'savings', opening: 1000 },
    { name: "John's Card", type: 'credit', opening: 200, creditLimit: 50000, statementDay: 18, dueDay: 7 }
  ]);
  const bank = model.accounts[0].id;
  const card = model.accounts[1].id;
  model = ledger.addTxn(model, { accountId: bank, date: '2026-12-01', type: 'Expense', amount: 120.5, category: 'Food', description: 'Rice & dal', posture: 'need' });
  model = ledger.addTransfer(model, { fromId: bank, toId: card, date: '2026-12-02', amount: 200, description: 'Card bill' });
  const files = ledger.toZipFiles(model);
  const names = ledger.sheetNames(files);
  assert.ok(names.indexOf('SBI') >= 0);
  assert.ok(names.indexOf("John's Card") >= 0);
  const cardXml = files['xl/worksheets/sheet5.xml'];
  const bankXml = files['xl/worksheets/sheet4.xml'];
  assert.match(cardXml, /Refund/);
  assert.match(cardXml, /credit/);
  assert.match(bankXml, /Income/);
  assert.match(bankXml, /savings/);
  assert.doesNotMatch(bankXml, /Refund/);

  const back = ledger.fromZipFiles(files);
  assert.equal(back.accounts.length, 2);
  assert.equal(back.accounts[1].type, 'credit');
  assert.equal(back.accounts[1].creditLimit, 50000);
  assert.equal(back.accounts[1].statementDay, 18);
  assert.equal(back.txns.length, 3);
  const rice = back.txns.find(t => t.description === 'Rice & dal');
  assert.equal(rice.amount, 120.5);
  assert.equal(rice.category, 'Food');
  assert.equal(rice.job, 'live');
  assert.equal(rice.posture, 'need');
  assert.equal(back.txns.filter(t => t.job === 'move').length, 2);
  assert.equal(ledger.balance(back, back.accounts[0].id), 1000 - 120.5 - 200);
  assert.equal(ledger.balance(back, back.accounts[1].id), 0);
});

test('a workbook from outside the app is rejected', () => {
  const files = {
    'xl/workbook.xml': '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Monthly Summary" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Hello</t></is></c></row></sheetData></worksheet>'
  };
  assert.throws(() => ledger.fromZipFiles(files), /not created by the expense manager/);
});

test('createLedger refuses an empty list and duplicate names', () => {
  assert.throws(() => ledger.createLedger([]), /at least one account/);
  assert.throws(() => ledger.createLedger([{ name: 'Cash', type: 'savings' }, { name: 'cash', type: 'current' }]), /own name/);
});

test('a live expense needs a category and a posture, and a SIP is not spending', () => {
  const model = ledger.createLedger([{ name: 'Bank', type: 'savings', opening: 5000 }]);
  const id = model.accounts[0].id;
  assert.throws(() => ledger.addTxn(model, { accountId: id, date: '2026-04-02', type: 'Expense', amount: 10, posture: 'want' }), /category/);
  assert.throws(() => ledger.addTxn(model, { accountId: id, date: '2026-04-02', type: 'Expense', amount: 10, category: 'Food' }), /need or a want/);
  let book = ledger.addTxn(model, { accountId: id, date: '2026-04-02', type: 'Income', amount: 80000, category: 'Salary' });
  book = ledger.addTxn(book, { accountId: id, date: '2026-04-03', type: 'Expense', amount: 2000, category: 'Food', posture: 'need' });
  book = ledger.addTxn(book, { accountId: id, date: '2026-04-04', type: 'Expense', amount: 500, category: 'Shopping', posture: 'want' });
  book = ledger.addTxn(book, { accountId: id, date: '2026-04-05', type: 'Expense', amount: 3000, category: 'SIP', job: 'commit' });
  const month = ledger.verdict(book, '2026-04-01', '2026-04-30');
  assert.equal(month.cameIn, 80000);
  assert.equal(month.need, 2000);
  assert.equal(month.want, 500);
  assert.equal(month.committed, 3000);
  assert.equal(month.kept, 80000 - 2500 - 3000);
  const fy = ledger.fyRange(2026);
  assert.equal(fy.from, '2026-04-01');
  assert.equal(fy.to, '2027-03-31');
  const back = ledger.fromZipFiles(ledger.toZipFiles(book));
  assert.equal(back.txns.find(t => t.category === 'SIP').job, 'commit');
  assert.equal(ledger.verdict(back, fy.from, fy.to).kept, month.kept);
});

test('a card cycle names the amount due before the due day', () => {
  let model = ledger.createLedger([{ name: 'Card', type: 'credit', opening: 0, creditLimit: 10000, statementDay: 18, dueDay: 7 }]);
  const id = model.accounts[0].id;
  model = ledger.addTxn(model, { accountId: id, date: '2026-11-20', type: 'Expense', amount: 1000, category: 'Shopping', posture: 'want' });
  model = ledger.addTxn(model, { accountId: id, date: '2026-12-01', type: 'Refund', amount: 100, category: 'Shopping', posture: 'want' });
  const cycle = ledger.cardCycle(model, id, '2026-12-11');
  assert.equal(cycle.from, '2026-11-19');
  assert.equal(cycle.amountDue, 900);
  assert.equal(cycle.dueDate, '2027-01-07');
  assert.equal(cycle.utilization, 9);
});

test('a statement checkpoint shows the gap, and holdings change net position', () => {
  let model = ledger.createLedger([{ name: 'Bank', type: 'savings', opening: 1000, openingDate: '2026-04-01' }, { name: 'Card', type: 'credit', opening: 200, creditLimit: 1000 }]);
  const bank = model.accounts[0].id;
  assert.equal(model.accounts[0].checkpointBalance, 1000);
  model = ledger.setCheckpoint(model, bank, { date: '2026-12-01', balance: 900, note: 'Passbook' });
  assert.equal(ledger.gap(model, bank), 100);
  model = ledger.addHolding(model, { name: 'EPF', kind: 'asset', amount: 5000, asOf: '2026-01-01' });
  model = ledger.addHolding(model, { name: 'Home loan', kind: 'loan', amount: 1000, asOf: '2026-12-01' });
  const pos = ledger.netPosition(model);
  assert.equal(pos.cash, 1000);
  assert.equal(pos.cards, 200);
  assert.equal(pos.net, 1000 - 200 + 5000 - 1000);
  assert.equal(ledger.holdingAge(model.holdings[0], '2026-12-11').stale, true);
  const back = ledger.fromZipFiles(ledger.toZipFiles(model));
  assert.equal(back.accounts[0].checkpointBalance, 900);
  assert.equal(back.holdings.length, 2);
});

test('reopening a file compares rows by id instead of replacing the book', () => {
  let local = ledger.createLedger([{ name: 'Bank', type: 'savings', opening: 0 }]);
  const id = local.accounts[0].id;
  local = ledger.addTxn(local, { id: 't1', accountId: id, date: '2026-05-01', type: 'Expense', amount: 10, category: 'Food', posture: 'need', description: 'Tea' });
  local = ledger.addTxn(local, { id: 't2', accountId: id, date: '2026-05-02', type: 'Expense', amount: 20, category: 'Food', posture: 'want', description: 'Cake' });
  let incoming = ledger.addTxn(local, { id: 't3', accountId: id, date: '2026-05-03', type: 'Income', amount: 100, category: 'Salary' });
  incoming = ledger.updateTxn(incoming, 't1', { amount: 15 });
  incoming = ledger.deleteTxn(incoming, 't2');
  const preview = ledger.mergePreview(local, incoming);
  assert.deepEqual(preview.lines.map(l => l.kind + ':' + l.id).sort(), ['changed:t1', 'device:t2', 'file:t3']);
  const merged = ledger.applyMerge(local, incoming, { lines: { t1: 'file', t2: 'device', t3: 'file' } });
  assert.equal(merged.txns.find(t => t.id === 't1').amount, 15);
  assert.ok(merged.txns.some(t => t.id === 't2'));
  assert.ok(merged.txns.some(t => t.id === 't3'));
});

test('a version-1 sheet with no job column still opens as live spending', () => {
  const model = ledger.createLedger([{ name: 'Bank', type: 'savings', opening: 0 }]);
  const files = ledger.toZipFiles(model);
  const xml = files['xl/worksheets/sheet4.xml'];
  const old = xml.replace('>Job<', '>IgnoreJob<').replace('>Posture<', '>IgnorePosture<')
    .replace('</sheetData>', '<row r="11"><c r="A11" t="inlineStr"><is><t>old1</t></is></c><c r="B11" s="2"><v>' + ledger.toSerial('2026-06-01') + '</v></c><c r="C11" t="inlineStr"><is><t>Expense</t></is></c><c r="D11" t="inlineStr"><is><t>Food</t></is></c><c r="F11" s="3"><v>40</v></c></row></sheetData>');
  files['xl/worksheets/sheet4.xml'] = old;
  const back = ledger.fromZipFiles(files);
  const row = back.txns.find(t => t.id === 'old1');
  assert.equal(row.job, 'live');
  assert.equal(row.amount, 40);
});

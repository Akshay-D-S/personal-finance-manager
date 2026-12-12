/* Builds and reads the per-user Excel ledger. No DOM and no zip library.
   The page zips these XML parts with JSZip. Node tests call toZipFiles / fromZipFiles. */
(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.PFMLedger = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  const DATA_ROW = 11;
  const SPARE_ROWS = 20;
  const FORMULA_LAST = 2000;
  const DEFAULT_EXPENSE = ['Food', 'Transport', 'Rent', 'Utilities', 'Shopping', 'Health', 'Education', 'Entertainment', 'Other'];
  const DEFAULT_INCOME = ['Salary', 'Interest', 'Other'];
  const DEFAULT_METHODS = ['UPI', 'Cash', 'Debit card', 'Net banking'];
  const COMMIT_CATS = ['EMI', 'SIP', 'Premium', 'Tax'];
  const STALE_DAYS = 45;

  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function unescapeXml(s) {
    return String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, function (_, d) { return String.fromCharCode(+d); }).replace(/&amp;/g, '&');
  }
  function toSerial(iso) {
    const parts = String(iso || '').split('-').map(Number);
    if (parts.length < 3 || !parts[0]) return null;
    return Math.round((Date.UTC(parts[0], parts[1] - 1, parts[2]) - Date.UTC(1899, 11, 30)) / 86400000);
  }
  function fromSerial(n) {
    return new Date(Date.UTC(1899, 11, 30) + Math.round(Number(n)) * 86400000).toISOString().slice(0, 10);
  }
  function roundMoney(n) { return Math.round(Number(n) * 100) / 100; }
  function uid(prefix) { return prefix + Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }
  function typesFor(accountType) {
    if (accountType === 'credit') return ['Expense', 'Refund', 'Payment', 'Transfer In', 'Transfer Out'];
    return ['Income', 'Expense', 'Transfer In', 'Transfer Out'];
  }
  function effect(accountType, type) {
    if (accountType === 'credit') {
      if (type === 'Expense' || type === 'Transfer Out') return 1;
      if (type === 'Refund' || type === 'Payment' || type === 'Transfer In') return -1;
      return 0;
    }
    if (type === 'Income' || type === 'Transfer In') return 1;
    if (type === 'Expense' || type === 'Transfer Out') return -1;
    return 0;
  }
  function balance(model, accountId) {
    const account = model.accounts.find(a => a.id === accountId);
    if (!account) return 0;
    return model.txns.filter(t => t.accountId === accountId).reduce((sum, t) => sum + effect(account.type, t.type) * t.amount, account.opening || 0);
  }
  function blankCategories() {
    return { expense: DEFAULT_EXPENSE.slice(), income: DEFAULT_INCOME.slice(), methods: DEFAULT_METHODS.slice() };
  }
  function normalizeAccount(a, n) {
    const type = a.type === 'credit' || a.type === 'current' ? a.type : 'savings';
    const name = String(a.name || '').trim();
    if (!name) throw new Error('Every account needs a name.');
    const num = v => (v === '' || v == null || Number.isNaN(Number(v)) ? null : roundMoney(v));
    const day = v => {
      if (v === '' || v == null) return null;
      const d = Math.round(Number(v));
      if (!(d >= 1 && d <= 31)) throw new Error('Statement day and due day must be from 1 to 31.');
      return d;
    };
    const account = {
      id: a.id || ('a' + n),
      name: name,
      type: type,
      opening: num(a.opening) || 0,
      creditLimit: type === 'credit' ? num(a.creditLimit) : null,
      statementDay: type === 'credit' ? day(a.statementDay) : null,
      dueDay: type === 'credit' ? day(a.dueDay) : null,
      checkpointDate: a.checkpointDate || '',
      checkpointBalance: a.checkpointBalance == null || a.checkpointBalance === '' ? null : roundMoney(a.checkpointBalance),
      checkpointNote: String(a.checkpointNote || '').trim()
    };
    if (!account.checkpointDate && a.openingDate) {
      account.checkpointDate = String(a.openingDate).slice(0, 10);
      account.checkpointBalance = account.opening;
      account.checkpointNote = account.checkpointNote || 'Opening balance';
    }
    return account;
  }
  function createLedger(accounts) {
    const list = (accounts || []).map((a, i) => normalizeAccount(a, i + 1));
    if (!list.length) throw new Error('Add at least one account.');
    const names = list.map(a => a.name.toLowerCase());
    if (new Set(names).size !== names.length) throw new Error('Each account needs its own name.');
    return { version: 2, accounts: list, categories: blankCategories(), txns: [], holdings: [], keepTarget: null };
  }
  function nextAccountNumber(model) {
    return model.accounts.reduce((m, a) => Math.max(m, parseInt(String(a.id).replace(/\D/g, ''), 10) || 0), 0) + 1;
  }
  function addAccount(model, input) {
    const n = nextAccountNumber(model);
    const account = normalizeAccount(Object.assign({}, input, { id: 'a' + n }), n);
    if (model.accounts.some(a => a.name.toLowerCase() === account.name.toLowerCase())) throw new Error('An account with that name is already in the file.');
    return Object.assign({}, model, { accounts: model.accounts.concat([account]) });
  }
  function removeAccount(model, id) {
    const groups = new Set(model.txns.filter(t => t.accountId === id && t.transferId).map(t => t.transferId));
    return Object.assign({}, model, {
      accounts: model.accounts.filter(a => a.id !== id),
      txns: model.txns.filter(t => t.accountId !== id && !groups.has(t.transferId))
    });
  }
  function jobOf(txn) {
    const stated = String(txn.job || '').toLowerCase();
    if (stated === 'live' || stated === 'commit' || stated === 'move') return stated;
    if (txn.transferId || String(txn.type || '').indexOf('Transfer') === 0 || txn.type === 'Payment') return 'move';
    return 'live';
  }
  function addTxn(model, txn) {
    const account = model.accounts.find(a => a.id === txn.accountId);
    if (!account) throw new Error('Choose an account.');
    const amount = roundMoney(txn.amount);
    if (!(amount > 0)) throw new Error('Enter an amount greater than 0.');
    if (!txn.date) throw new Error('Pick a date.');
    if (typesFor(account.type).indexOf(txn.type) < 0) throw new Error('That type does not belong on a ' + account.type + ' account.');
    const job = jobOf(txn);
    let category = String(txn.category || '').trim();
    let posture = String(txn.posture || '').toLowerCase();
    if (job === 'move') {
      posture = '';
      if (!category) category = 'Transfer';
    } else if (job === 'commit') {
      const found = COMMIT_CATS.find(c => c.toLowerCase() === category.toLowerCase());
      if (!found) throw new Error('A commitment is an EMI, SIP, premium, or tax.');
      if (txn.type !== 'Expense') throw new Error('A commitment is recorded as an expense. Paying a card stays a transfer.');
      category = found;
      posture = '';
    } else {
      if (!category) throw new Error('Choose a category.');
      if (txn.type === 'Expense' || txn.type === 'Refund') {
        if (posture !== 'need' && posture !== 'want') throw new Error('Say whether this was a need or a want.');
      } else posture = '';
    }
    const row = {
      id: txn.id || uid('t'),
      accountId: account.id,
      date: txn.date,
      type: txn.type,
      category: category,
      description: String(txn.description || '').trim(),
      amount: amount,
      method: String(txn.method || '').trim(),
      reference: String(txn.reference || '').trim(),
      notes: String(txn.notes || '').trim(),
      transferId: txn.transferId || '',
      job: job,
      posture: posture
    };
    return Object.assign({}, model, { txns: model.txns.concat([row]) });
  }
  function updateTxn(model, id, patch) {
    const cur = model.txns.find(t => t.id === id);
    if (!cur) throw new Error('That entry is no longer in the file.');
    const rest = Object.assign({}, model, { txns: model.txns.filter(t => t.id !== id) });
    return addTxn(rest, Object.assign({}, cur, patch, { id: id }));
  }
  function deleteTxn(model, id) {
    const cur = model.txns.find(t => t.id === id);
    if (!cur) return model;
    if (cur.transferId) return Object.assign({}, model, { txns: model.txns.filter(t => t.transferId !== cur.transferId) });
    return Object.assign({}, model, { txns: model.txns.filter(t => t.id !== id) });
  }
  function addTransfer(model, spec) {
    const from = model.accounts.find(a => a.id === spec.fromId);
    const to = model.accounts.find(a => a.id === spec.toId);
    if (!from || !to) throw new Error('Choose two accounts.');
    if (from.id === to.id) throw new Error('Choose two different accounts.');
    const tid = spec.transferId || ('TRF-' + String(spec.date || '').replace(/-/g, '') + '-' + Math.random().toString(36).slice(2, 6).toUpperCase());
    const desc = String(spec.description || '').trim();
    let next = addTxn(model, {
      accountId: from.id, date: spec.date, type: 'Transfer Out', amount: spec.amount, category: 'Transfer', job: 'move',
      description: desc || ('Transfer to ' + to.name), method: spec.method, reference: spec.reference, transferId: tid
    });
    next = addTxn(next, {
      accountId: to.id, date: spec.date, type: 'Transfer In', amount: spec.amount, category: 'Transfer', job: 'move',
      description: desc || ((to.type === 'credit' ? 'Card bill from ' : 'Transfer from ') + from.name), method: spec.method, reference: spec.reference, transferId: tid
    });
    return next;
  }

  function quoteSheet(name) { return "'" + String(name).replace(/'/g, "''") + "'"; }
  function sheetTitle(name, used) {
    let s = String(name || 'Account').replace(/[\\/?*[\]:]/g, ' ').replace(/\s+/g, ' ').trim();
    if (!s) s = 'Account';
    s = s.slice(0, 31);
    const base = s;
    let n = 2;
    while (used.has(s.toLowerCase())) {
      const suffix = ' ' + n;
      s = base.slice(0, 31 - suffix.length) + suffix;
      n += 1;
    }
    used.add(s.toLowerCase());
    return s;
  }
  function cellInline(ref, text, style) {
    return '<c r="' + ref + '"' + (style ? ' s="' + style + '"' : '') + ' t="inlineStr"><is><t xml:space="preserve">' + esc(text) + '</t></is></c>';
  }
  function cellNum(ref, num, style) {
    return '<c r="' + ref + '"' + (style ? ' s="' + style + '"' : '') + '><v>' + num + '</v></c>';
  }
  function cellFormula(ref, formula, style) {
    return '<c r="' + ref + '"' + (style ? ' s="' + style + '"' : '') + '><f>' + esc(formula) + '</f><v>0</v></c>';
  }
  function xmlRow(r, cells) { return '<row r="' + r + '">' + cells.join('') + '</row>'; }
  function worksheet(rows) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
      rows.join('') + '</sheetData></worksheet>';
  }
  function balanceFormula(accountType, row) {
    const end = '$C$' + DATA_ROW + ':C' + row;
    const amt = '$F$' + DATA_ROW + ':F' + row;
    const sum = label => 'SUMIF(' + end + ',"' + label + '",' + amt + ')';
    if (accountType === 'credit') {
      return '$B$5+' + sum('Expense') + '+' + sum('Transfer Out') + '-' + sum('Refund') + '-' + sum('Payment') + '-' + sum('Transfer In');
    }
    return '$B$5+' + sum('Income') + '+' + sum('Transfer In') + '-' + sum('Expense') + '-' + sum('Transfer Out');
  }
  function flowFormula(sheet, accountType, which) {
    const q = quoteSheet(sheet);
    const rangeC = q + '!$C$' + DATA_ROW + ':$C$' + FORMULA_LAST;
    const rangeF = q + '!$F$' + DATA_ROW + ':$F$' + FORMULA_LAST;
    const sum = label => 'SUMIF(' + rangeC + ',"' + label + '",' + rangeF + ')';
    if (accountType === 'credit') {
      return which === 'in' ? sum('Expense') + '+' + sum('Transfer Out') : sum('Refund') + '+' + sum('Payment') + '+' + sum('Transfer In');
    }
    return which === 'in' ? sum('Income') + '+' + sum('Transfer In') : sum('Expense') + '+' + sum('Transfer Out');
  }
  function metaRow(r, label, value, kind) {
    const cells = [cellInline('A' + r, label, 1)];
    if (kind === 'text') cells.push(cellInline('B' + r, value == null ? '' : String(value)));
    else if (value != null && value !== '') cells.push(cellNum('B' + r, value, kind === 'money' ? 3 : 0));
    return xmlRow(r, cells);
  }
  function accountSheet(account, txns) {
    const rows = [
      xmlRow(1, [cellInline('A1', 'PFM_ACCOUNT', 1), cellInline('B1', '1')]),
      metaRow(2, 'Id', account.id, 'text'),
      metaRow(3, 'Name', account.name, 'text'),
      metaRow(4, 'Type', account.type, 'text'),
      metaRow(5, 'Opening', account.opening || 0, 'money'),
      metaRow(6, 'CreditLimit', account.creditLimit, 'money'),
      metaRow(7, 'StatementDay', account.statementDay, 'num'),
      metaRow(8, 'DueDay', account.dueDay, 'num'),
      xmlRow(9, [cellInline('A9', 'Checkpoint', 1)].concat(account.checkpointDate ? [cellInline('B9', account.checkpointDate)] : []).concat(account.checkpointBalance != null ? [cellNum('C9', account.checkpointBalance, 3)] : []).concat(account.checkpointNote ? [cellInline('D9', account.checkpointNote)] : [])),
      xmlRow(10, ['TxnId', 'Date', 'Type', 'Category', 'Description', 'Amount', 'Method', 'Reference', 'Notes', 'TransferId', 'Balance', 'Job', 'Posture'].map((h, i) => cellInline(String.fromCharCode(65 + i) + '10', h, 1)))
    ];
    const sorted = txns.slice().sort((a, b) => String(a.date).localeCompare(String(b.date)) || String(a.id).localeCompare(String(b.id)));
    const total = Math.max(sorted.length + SPARE_ROWS, SPARE_ROWS);
    for (let i = 0; i < total; i++) {
      const r = DATA_ROW + i;
      const t = sorted[i];
      const cells = [];
      if (t) {
        cells.push(cellInline('A' + r, t.id));
        const serial = toSerial(t.date);
        if (serial != null) cells.push(cellNum('B' + r, serial, 2));
        cells.push(cellInline('C' + r, t.type));
        if (t.category) cells.push(cellInline('D' + r, t.category));
        if (t.description) cells.push(cellInline('E' + r, t.description));
        cells.push(cellNum('F' + r, t.amount, 3));
        if (t.method) cells.push(cellInline('G' + r, t.method));
        if (t.reference) cells.push(cellInline('H' + r, t.reference));
        if (t.notes) cells.push(cellInline('I' + r, t.notes));
        if (t.transferId) cells.push(cellInline('J' + r, t.transferId));
        if (t.job) cells.push(cellInline('L' + r, t.job));
        if (t.posture) cells.push(cellInline('M' + r, t.posture));
      }
      cells.push(cellFormula('K' + r, balanceFormula(account.type, r), 3));
      rows.push(xmlRow(r, cells));
    }
    return worksheet(rows);
  }
  function indexSheet(model, titles) {
    const rows = [xmlRow(1, [cellInline('A1', 'PFM_LEDGER', 1), cellInline('B1', '2')]),
      xmlRow(2, [cellInline('A2', 'KeepTarget', 1)].concat(model.keepTarget != null ? [cellNum('B2', model.keepTarget, 3)] : [])),
      xmlRow(3, ['Id', 'Name', 'Type', 'Opening', 'CreditLimit', 'StatementDay', 'DueDay', 'Sheet'].map((h, i) => cellInline(String.fromCharCode(65 + i) + '3', h, 1)))];
    model.accounts.forEach((a, i) => {
      const r = 4 + i;
      const cells = [cellInline('A' + r, a.id), cellInline('B' + r, a.name), cellInline('C' + r, a.type), cellNum('D' + r, a.opening || 0, 3)];
      if (a.creditLimit != null) cells.push(cellNum('E' + r, a.creditLimit, 3));
      if (a.statementDay != null) cells.push(cellNum('F' + r, a.statementDay));
      if (a.dueDay != null) cells.push(cellNum('G' + r, a.dueDay));
      cells.push(cellInline('H' + r, titles[i]));
      rows.push(xmlRow(r, cells));
    });
    const holdAt = 6 + model.accounts.length;
    rows.push(xmlRow(holdAt, ['HoldingId', 'Name', 'Kind', 'Amount', 'AsOf', 'Note'].map((h, i) => cellInline(String.fromCharCode(65 + i) + holdAt, h, 1))));
    (model.holdings || []).forEach((h, i) => {
      const r = holdAt + 1 + i;
      const cells = [cellInline('A' + r, h.id), cellInline('B' + r, h.name), cellInline('C' + r, h.kind || 'asset')];
      if (h.amount != null) cells.push(cellNum('D' + r, h.amount, 3));
      if (h.asOf) cells.push(cellInline('E' + r, h.asOf));
      if (h.note) cells.push(cellInline('F' + r, h.note));
      rows.push(xmlRow(r, cells));
    });
    return worksheet(rows);
  }
  function categorySheet(model) {
    const cats = model.categories || blankCategories();
    const rows = [xmlRow(1, [cellInline('A1', 'PFM_CATEGORIES', 1)]), xmlRow(3, [cellInline('A3', 'Kind', 1), cellInline('B3', 'Name', 1)])];
    let r = 4;
    function push(kind, names) { (names || []).forEach(name => { rows.push(xmlRow(r, [cellInline('A' + r, kind), cellInline('B' + r, name)])); r += 1; }); }
    push('Expense', cats.expense);
    push('Income', cats.income);
    push('Method', cats.methods);
    return worksheet(rows);
  }
  function jobSum(sheet, job, type, posture, fromExpr, toExpr) {
    const q = quoteSheet(sheet);
    const amt = q + '!$F$' + DATA_ROW + ':$F$' + FORMULA_LAST;
    const jobs = q + '!$L$' + DATA_ROW + ':$L$' + FORMULA_LAST;
    const types = q + '!$C$' + DATA_ROW + ':$C$' + FORMULA_LAST;
    const dates = q + '!$B$' + DATA_ROW + ':$B$' + FORMULA_LAST;
    let formula = 'SUMIFS(' + amt + ',' + jobs + ',"' + job + '",' + types + ',"' + type + '"';
    if (posture) formula += ',' + q + '!$M$' + DATA_ROW + ':$M$' + FORMULA_LAST + ',"' + posture + '"';
    formula += ',' + dates + ',">="&' + fromExpr + ',' + dates + ',"<="&' + toExpr + ')';
    return formula;
  }
  function across(titles, piece) {
    if (!titles.length) return '0';
    return titles.map(piece).join('+');
  }
  function summarySheet(model, titles) {
    const rows = [xmlRow(1, [cellInline('A1', 'PFM_SUMMARY', 1)]),
      xmlRow(3, ['Account', 'Type', 'Opening', 'In', 'Out', 'Balance'].map((h, i) => cellInline(String.fromCharCode(65 + i) + '3', h, 1)))];
    model.accounts.forEach((a, i) => {
      const r = 4 + i;
      const q = quoteSheet(titles[i]);
      rows.push(xmlRow(r, [
        cellInline('A' + r, a.name),
        cellInline('B' + r, a.type),
        cellFormula('C' + r, q + '!$B$5', 3),
        cellFormula('D' + r, flowFormula(titles[i], a.type, 'in'), 3),
        cellFormula('E' + r, flowFormula(titles[i], a.type, 'out'), 3),
        cellFormula('F' + r, 'C' + r + '+D' + r + '-E' + r, 3)
      ]));
    });
    const monthFrom = 'DATE(YEAR(TODAY()),MONTH(TODAY()),1)';
    const monthTo = 'EOMONTH(TODAY(),0)';
    const fyFrom = 'DATE(YEAR(TODAY())-IF(MONTH(TODAY())<4,1,0),4,1)';
    const fyTo = 'DATE(YEAR(TODAY())+IF(MONTH(TODAY())>=4,1,0),3,31)';
    const block = (labelRow, title, fromExpr, toExpr) => {
      const came = across(titles, s => jobSum(s, 'live', 'Income', '', fromExpr, toExpr));
      const need = across(titles, s => jobSum(s, 'live', 'Expense', 'need', fromExpr, toExpr)) + '-(' + across(titles, s => jobSum(s, 'live', 'Refund', 'need', fromExpr, toExpr)) + ')';
      const want = across(titles, s => jobSum(s, 'live', 'Expense', 'want', fromExpr, toExpr)) + '-(' + across(titles, s => jobSum(s, 'live', 'Refund', 'want', fromExpr, toExpr)) + ')';
      const committed = across(titles, s => jobSum(s, 'commit', 'Expense', '', fromExpr, toExpr));
      rows.push(xmlRow(labelRow, [cellInline('A' + labelRow, title, 1)]));
      rows.push(xmlRow(labelRow + 1, [cellInline('A' + (labelRow + 1), 'Came in'), cellFormula('B' + (labelRow + 1), came, 3)]));
      rows.push(xmlRow(labelRow + 2, [cellInline('A' + (labelRow + 2), 'Need'), cellFormula('B' + (labelRow + 2), need, 3)]));
      rows.push(xmlRow(labelRow + 3, [cellInline('A' + (labelRow + 3), 'Want'), cellFormula('B' + (labelRow + 3), want, 3)]));
      rows.push(xmlRow(labelRow + 4, [cellInline('A' + (labelRow + 4), 'Committed'), cellFormula('B' + (labelRow + 4), committed, 3)]));
      rows.push(xmlRow(labelRow + 5, [cellInline('A' + (labelRow + 5), 'Kept', 1), cellFormula('B' + (labelRow + 5), 'B' + (labelRow + 1) + '-B' + (labelRow + 2) + '-B' + (labelRow + 3) + '-B' + (labelRow + 4), 3)]));
    };
    const start = 4 + model.accounts.length + 2;
    block(start, 'This month', monthFrom, monthTo);
    block(start + 8, 'Financial year (April-March)', fyFrom, fyTo);
    const keepRow = start + 16;
    rows.push(xmlRow(keepRow, [cellInline('A' + keepRow, 'Intend to keep')].concat(model.keepTarget != null ? [cellNum('B' + keepRow, model.keepTarget, 3)] : [])));
    return worksheet(rows);
  }
  function stylesXml() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="4">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
      '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
      '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
      '</cellXfs></styleSheet>';
  }
  function toZipFiles(model) {
    const used = new Set(['accounts', 'categories', 'summary']);
    const titles = model.accounts.map(a => sheetTitle(a.name, used));
    const parts = [];
    parts.push({ name: 'Accounts', xml: indexSheet(model, titles) });
    parts.push({ name: 'Categories', xml: categorySheet(model) });
    parts.push({ name: 'Summary', xml: summarySheet(model, titles) });
    model.accounts.forEach((a, i) => {
      parts.push({ name: titles[i], xml: accountSheet(a, model.txns.filter(t => t.accountId === a.id)) });
    });
    const files = {};
    files['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      parts.map((_, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') +
      '</Types>';
    files['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';
    files['xl/styles.xml'] = stylesXml();
    files['xl/workbook.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets>' + parts.map((p, i) => '<sheet name="' + esc(p.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets>' +
      '<calcPr fullCalcOnLoad="1"/></workbook>';
    files['xl/_rels/workbook.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      parts.map((_, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') +
      '<Relationship Id="rIdStyle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';
    parts.forEach((p, i) => { files['xl/worksheets/sheet' + (i + 1) + '.xml'] = p.xml; });
    return files;
  }

  function parseSharedStrings(xml) {
    if (!xml) return [];
    const out = [];
    const sis = xml.match(/<si\b[\s\S]*?<\/si>|<si\/>/g) || [];
    sis.forEach(si => {
      let t = '';
      const re = /<t[^>]*>([\s\S]*?)<\/t>/g;
      let m;
      while ((m = re.exec(si))) t += unescapeXml(m[1]);
      out.push(t);
    });
    return out;
  }
  function parseSheet(xml, sst) {
    const cells = {};
    const re = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let m;
    while ((m = re.exec(xml || ''))) {
      const ref = m[1] + m[2];
      const attrs = m[3] || '';
      const inner = m[4] || '';
      if (/<f[\s>/]/.test(inner)) continue;
      const t = (attrs.match(/\bt="([^"]+)"/) || [])[1];
      if (t === 'inlineStr') {
        let s = '';
        const tre = /<t[^>]*>([\s\S]*?)<\/t>/g;
        let tm;
        while ((tm = tre.exec(inner))) s += unescapeXml(tm[1]);
        cells[ref] = s;
      } else {
        const vm = inner.match(/<v>([\s\S]*?)<\/v>/);
        if (!vm) continue;
        if (t === 's') cells[ref] = sst[+vm[1]] || '';
        else if (t === 'str') cells[ref] = unescapeXml(vm[1]);
        else if (t === 'b') cells[ref] = vm[1] === '1';
        else cells[ref] = Number(vm[1]);
      }
    }
    return cells;
  }
  function rowsOf(cells) {
    const rows = {};
    Object.keys(cells).forEach(ref => {
      const m = ref.match(/^([A-Z]+)(\d+)$/);
      if (!m) return;
      (rows[m[2]] = rows[m[2]] || {})[m[1]] = cells[ref];
    });
    return rows;
  }
  function labelValue(rows, label) {
    const keys = Object.keys(rows);
    for (let i = 0; i < keys.length; i++) {
      if (String(rows[keys[i]].A) === label) return rows[keys[i]].B;
    }
    return undefined;
  }
  function sheetList(workbookXml, relsXml) {
    const rels = {};
    (String(relsXml || '').match(/<Relationship\b[^>]*>/g) || []).forEach(t => {
      const id = (t.match(/\bId="([^"]+)"/) || [])[1];
      let target = unescapeXml((t.match(/\bTarget="([^"]+)"/) || [])[1] || '');
      target = target.replace(/^\//, '');
      if (target && target.indexOf('xl/') !== 0) target = 'xl/' + target.replace(/^xl\//, '');
      rels[id] = target;
    });
    const sheets = [];
    (String(workbookXml || '').match(/<sheet\b[^>]*>/g) || []).forEach(t => {
      const name = unescapeXml((t.match(/\bname="([^"]+)"/) || [])[1] || '');
      const rid = (t.match(/\br:id="([^"]+)"/) || [])[1];
      sheets.push({ name: name, path: rels[rid] });
    });
    return sheets;
  }
  function asNumber(v) {
    if (v == null || v === '') return null;
    const n = Number(v);
    return Number.isNaN(n) ? null : n;
  }
  function asDate(v) {
    if (typeof v === 'number') return fromSerial(v);
    const s = String(v || '');
    return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : '';
  }
  function headerMap(row) {
    const map = {};
    Object.keys(row || {}).forEach(col => { map[String(row[col]).toLowerCase()] = col; });
    return map;
  }
  function fromZipFiles(files) {
    const sst = parseSharedStrings(files['xl/sharedStrings.xml']);
    const sheets = sheetList(files['xl/workbook.xml'], files['xl/_rels/workbook.xml.rels']);
    if (!sheets.length) throw new Error('This Excel file has no sheets.');
    const parsed = sheets.map(s => {
      const xml = files[s.path] || files[s.path && s.path.replace(/^xl\//, '')];
      const cells = parseSheet(xml, sst);
      return { name: s.name, rows: rowsOf(cells), a1: cells.A1 };
    });
    const accounts = [];
    const txns = [];
    parsed.forEach(sheet => {
      if (String(sheet.a1) !== 'PFM_ACCOUNT' && labelValue(sheet.rows, 'PFM_ACCOUNT') == null && String(sheet.rows[1] && sheet.rows[1].A) !== 'PFM_ACCOUNT') return;
      const id = String(labelValue(sheet.rows, 'Id') || ('a' + (accounts.length + 1)));
      const typeRaw = String(labelValue(sheet.rows, 'Type') || 'savings');
      const type = typeRaw === 'credit' || typeRaw === 'current' ? typeRaw : 'savings';
      const account = {
        id: id,
        name: String(labelValue(sheet.rows, 'Name') || sheet.name),
        type: type,
        opening: asNumber(labelValue(sheet.rows, 'Opening')) || 0,
        creditLimit: type === 'credit' ? asNumber(labelValue(sheet.rows, 'CreditLimit')) : null,
        statementDay: type === 'credit' ? asNumber(labelValue(sheet.rows, 'StatementDay')) : null,
        dueDay: type === 'credit' ? asNumber(labelValue(sheet.rows, 'DueDay')) : null,
        checkpointDate: '',
        checkpointBalance: null,
        checkpointNote: ''
      };
      const mark = Object.keys(sheet.rows).map(Number).find(r => String(sheet.rows[r].A) === 'Checkpoint');
      if (mark) {
        account.checkpointDate = asDate(sheet.rows[mark].B);
        account.checkpointBalance = asNumber(sheet.rows[mark].C);
        account.checkpointNote = sheet.rows[mark].D ? String(sheet.rows[mark].D) : '';
      }
      accounts.push(account);
      let headerRow = null;
      Object.keys(sheet.rows).forEach(r => { if (String(sheet.rows[r].A) === 'TxnId') headerRow = +r; });
      if (!headerRow) return;
      const cols = headerMap(sheet.rows[headerRow]);
      Object.keys(sheet.rows).map(Number).filter(r => r > headerRow).sort((a, b) => a - b).forEach(r => {
        const row = sheet.rows[r];
        const get = key => row[cols[key]];
        const date = asDate(get('date'));
        const amount = asNumber(get('amount'));
        const description = get('description') ? String(get('description')) : '';
        const type = get('type') ? String(get('type')) : '';
        if (!date && !(amount > 0) && !description) return;
        let id = get('txnid') ? String(get('txnid')) : ('row-' + r);
        if (txns.some(t => t.id === id)) id = id + '-' + r;
        const stated = get('job') ? String(get('job')).toLowerCase() : '';
        const job = stated === 'live' || stated === 'commit' || stated === 'move' ? stated : ((get('transferid') || type.indexOf('Transfer') === 0 || type === 'Payment') ? 'move' : 'live');
        const postureRaw = get('posture') ? String(get('posture')).toLowerCase() : '';
        txns.push({
          id: id,
          accountId: account.id,
          date: date,
          type: type,
          category: get('category') ? String(get('category')) : '',
          description: description,
          amount: amount || 0,
          method: get('method') ? String(get('method')) : '',
          reference: get('reference') ? String(get('reference')) : '',
          notes: get('notes') ? String(get('notes')) : '',
          transferId: get('transferid') ? String(get('transferid')) : '',
          job: job,
          posture: postureRaw === 'need' || postureRaw === 'want' ? postureRaw : ''
        });
      });
    });
    if (!accounts.length) throw new Error('This Excel file was not created by the expense manager. Create one in the app, or open a file the app generated.');
    const categories = blankCategories();
    const catSheet = parsed.find(s => String(s.a1) === 'PFM_CATEGORIES');
    if (catSheet) {
      const found = { expense: [], income: [], methods: [] };
      Object.keys(catSheet.rows).map(Number).sort((a, b) => a - b).forEach(r => {
        const kind = String(catSheet.rows[r].A || '');
        const name = String(catSheet.rows[r].B || '').trim();
        if (!name || kind === 'Kind') return;
        if (kind === 'Expense') found.expense.push(name);
        else if (kind === 'Income') found.income.push(name);
        else if (kind === 'Method') found.methods.push(name);
      });
      if (found.expense.length) categories.expense = found.expense;
      if (found.income.length) categories.income = found.income;
      if (found.methods.length) categories.methods = found.methods;
    }
    txns.forEach(t => {
      if (!t.category || t.category === 'Transfer' || t.job === 'commit' || t.job === 'move') return;
      if (t.type === 'Income' && categories.income.indexOf(t.category) < 0) categories.income.push(t.category);
      if ((t.type === 'Expense' || t.type === 'Refund') && categories.expense.indexOf(t.category) < 0) categories.expense.push(t.category);
    });
    let keepTarget = null;
    const holdings = [];
    const ledgerSheet = parsed.find(s => String(s.a1) === 'PFM_LEDGER' || String(s.rows[1] && s.rows[1].A) === 'PFM_LEDGER');
    if (ledgerSheet) {
      if (ledgerSheet.rows[2] && String(ledgerSheet.rows[2].A) === 'KeepTarget') keepTarget = asNumber(ledgerSheet.rows[2].B);
      let holdHeader = null;
      Object.keys(ledgerSheet.rows).forEach(r => { if (String(ledgerSheet.rows[r].A) === 'HoldingId') holdHeader = +r; });
      if (holdHeader) {
        Object.keys(ledgerSheet.rows).map(Number).filter(r => r > holdHeader).sort((a, b) => a - b).forEach(r => {
          const row = ledgerSheet.rows[r];
          const name = row.B ? String(row.B).trim() : '';
          if (!name) return;
          const kind = String(row.C || 'asset') === 'loan' ? 'loan' : 'asset';
          holdings.push({ id: row.A ? String(row.A) : ('h' + r), name: name, kind: kind, amount: asNumber(row.D) || 0, asOf: asDate(row.E), note: row.F ? String(row.F) : '' });
        });
      }
    }
    return { version: 2, accounts: accounts, categories: categories, txns: txns, holdings: holdings, keepTarget: keepTarget };
  }
  function sheetNames(files) {
    return sheetList(files['xl/workbook.xml'], files['xl/_rels/workbook.xml.rels']).map(s => s.name);
  }

  function isoParts(iso) {
    const p = String(iso || '').split('-').map(Number);
    return { y: p[0], m: p[1], d: p[2] };
  }
  function daysInMonth(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
  function isoDate(y, m, d) { return y + '-' + String(m).padStart(2, '0') + '-' + String(d).padStart(2, '0'); }
  function addDays(iso, n) {
    const p = isoParts(iso);
    return new Date(Date.UTC(p.y, p.m - 1, p.d + n)).toISOString().slice(0, 10);
  }
  function monthRange(yearMonth) {
    const [y, m] = String(yearMonth || '').split('-').map(Number);
    if (!y || !m) throw new Error('Choose a month.');
    return { from: isoDate(y, m, 1), to: isoDate(y, m, daysInMonth(y, m)) };
  }
  function fyStartYear(iso) {
    const p = isoParts(iso);
    return p.m >= 4 ? p.y : p.y - 1;
  }
  function fyRange(startYear) {
    const y = Number(startYear);
    return { from: isoDate(y, 4, 1), to: isoDate(y + 1, 3, 31), label: y + '-' + String(y + 1).slice(2) };
  }
  function verdict(model, from, to) {
    let cameIn = 0, need = 0, want = 0, committed = 0, moved = 0;
    const commits = { EMI: 0, SIP: 0, Premium: 0, Tax: 0 };
    (model.txns || []).forEach(t => {
      if (!t.date || t.date < from || t.date > to) return;
      const job = jobOf(t);
      if (job === 'move') {
        if (t.type === 'Transfer Out') moved += t.amount;
        return;
      }
      if (job === 'commit') {
        if (t.type === 'Expense') {
          committed += t.amount;
          const key = COMMIT_CATS.find(c => c.toLowerCase() === String(t.category || '').toLowerCase());
          if (key) commits[key] += t.amount;
        }
        return;
      }
      if (t.type === 'Income') cameIn += t.amount;
      else if (t.type === 'Expense' || t.type === 'Refund') {
        const sign = t.type === 'Refund' ? -1 : 1;
        if (t.posture === 'want') want += sign * t.amount;
        else need += sign * t.amount;
      }
    });
    const lived = roundMoney(need + want);
    const kept = roundMoney(cameIn - lived - committed);
    return {
      from: from, to: to,
      cameIn: roundMoney(cameIn), need: roundMoney(need), want: roundMoney(want), lived: lived,
      committed: roundMoney(committed),
      commits: { EMI: roundMoney(commits.EMI), SIP: roundMoney(commits.SIP), Premium: roundMoney(commits.Premium), Tax: roundMoney(commits.Tax) },
      moved: roundMoney(moved), kept: kept,
      keepTarget: model.keepTarget == null ? null : roundMoney(model.keepTarget)
    };
  }
  function setKeepTarget(model, value) {
    const n = value === '' || value == null ? null : roundMoney(value);
    if (n != null && Number.isNaN(n)) throw new Error('Enter the amount you intend to keep.');
    return Object.assign({}, model, { keepTarget: n });
  }
  function openCycle(statementDay, today) {
    const p = isoParts(today);
    const day = statementDay || 1;
    let y = p.y, m = p.m;
    if (!(p.d > day)) { m -= 1; if (m < 1) { m = 12; y -= 1; } }
    const stmt = isoDate(y, m, Math.min(day, daysInMonth(y, m)));
    return { statementDate: stmt, from: addDays(stmt, 1), to: today };
  }
  function upcomingDue(dueDay, today) {
    const p = isoParts(today);
    const day = Math.min(dueDay || 1, daysInMonth(p.y, p.m));
    const thisDue = isoDate(p.y, p.m, day);
    if (thisDue >= today) return thisDue;
    let y = p.y, m = p.m + 1;
    if (m > 12) { m = 1; y += 1; }
    return isoDate(y, m, Math.min(dueDay || 1, daysInMonth(y, m)));
  }
  function cardCycle(model, accountId, today) {
    const account = model.accounts.find(a => a.id === accountId);
    if (!account || account.type !== 'credit') return null;
    const on = today || new Date().toISOString().slice(0, 10);
    const window = openCycle(account.statementDay || 1, on);
    let purchases = 0, refunds = 0, payments = 0;
    model.txns.filter(t => t.accountId === accountId && t.date >= window.from && t.date <= window.to).forEach(t => {
      if (t.type === 'Expense') purchases += t.amount;
      else if (t.type === 'Refund') refunds += t.amount;
      else if (t.type === 'Payment' || t.type === 'Transfer In') payments += t.amount;
    });
    const outstanding = balance(model, accountId);
    const limit = account.creditLimit || 0;
    const due = upcomingDue(account.dueDay || account.statementDay || 1, on);
    return {
      from: window.from, to: window.to, statementDate: window.statementDate,
      purchases: roundMoney(purchases), refunds: roundMoney(refunds), payments: roundMoney(payments),
      amountDue: roundMoney(Math.max(0, purchases - refunds - payments)),
      outstanding: roundMoney(outstanding), limit: limit,
      utilization: limit > 0 ? roundMoney(outstanding / limit * 100) : null,
      dueDate: due,
      daysUntilDue: Math.round((Date.parse(due + 'T00:00:00Z') - Date.parse(on + 'T00:00:00Z')) / 86400000)
    };
  }
  function setCheckpoint(model, accountId, input) {
    const date = String(input.date || '').slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Enter the date on the statement.');
    if (input.balance === '' || input.balance == null || Number.isNaN(Number(input.balance))) throw new Error('Enter the balance from the statement.');
    const accounts = model.accounts.map(a => a.id === accountId ? Object.assign({}, a, {
      checkpointDate: date,
      checkpointBalance: roundMoney(input.balance),
      checkpointNote: String(input.note || '').trim()
    }) : a);
    if (!accounts.some(a => a.id === accountId)) throw new Error('That account is not in the file.');
    return Object.assign({}, model, { accounts: accounts });
  }
  function gap(model, accountId) {
    const account = model.accounts.find(a => a.id === accountId);
    if (!account || account.checkpointBalance == null) return null;
    return roundMoney(balance(model, accountId) - account.checkpointBalance);
  }
  function addHolding(model, input) {
    const name = String(input.name || '').trim();
    if (!name) throw new Error('Name what you hold.');
    const asOf = String(input.asOf || '').slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(asOf)) throw new Error('Enter the date this amount was true.');
    if (input.amount === '' || input.amount == null || Number.isNaN(Number(input.amount))) throw new Error('Enter the amount.');
    const holding = { id: input.id || uid('h'), name: name, kind: input.kind === 'loan' ? 'loan' : 'asset', amount: roundMoney(input.amount), asOf: asOf, note: String(input.note || '').trim() };
    const holdings = (model.holdings || []).filter(h => h.id !== holding.id).concat([holding]);
    return Object.assign({}, model, { holdings: holdings });
  }
  function removeHolding(model, id) {
    return Object.assign({}, model, { holdings: (model.holdings || []).filter(h => h.id !== id) });
  }
  function holdingAge(holding, today) {
    const on = today || new Date().toISOString().slice(0, 10);
    if (!holding.asOf) return { days: null, stale: true };
    const days = Math.round((Date.parse(on + 'T00:00:00Z') - Date.parse(holding.asOf + 'T00:00:00Z')) / 86400000);
    return { days: days, stale: days > STALE_DAYS };
  }
  function netPosition(model) {
    let cash = 0, cards = 0;
    model.accounts.forEach(a => {
      const b = balance(model, a.id);
      if (a.type === 'credit') cards += b;
      else cash += b;
    });
    let assets = 0, loans = 0;
    (model.holdings || []).forEach(h => { if (h.kind === 'loan') loans += h.amount; else assets += h.amount; });
    return { cash: roundMoney(cash), cards: roundMoney(cards), assets: roundMoney(assets), loans: roundMoney(loans), net: roundMoney(cash - cards + assets - loans) };
  }
  function sameTxn(a, b) {
    return a.date === b.date && a.type === b.type && a.category === b.category && a.description === b.description && a.amount === b.amount && a.method === b.method && a.reference === b.reference && a.notes === b.notes && a.job === b.job && a.posture === b.posture && a.accountId === b.accountId;
  }
  function mergePreview(local, incoming) {
    const lmap = new Map((local.txns || []).map(t => [t.id, t]));
    const imap = new Map((incoming.txns || []).map(t => [t.id, t]));
    const lines = [];
    imap.forEach((row, id) => {
      const cur = lmap.get(id);
      if (!cur) lines.push({ id: id, kind: 'file', incoming: row });
      else if (!sameTxn(cur, row)) lines.push({ id: id, kind: 'changed', local: cur, incoming: row });
    });
    lmap.forEach((row, id) => { if (!imap.has(id)) lines.push({ id: id, kind: 'device', local: row }); });
    const fileIds = new Set(incoming.accounts.map(a => a.id));
    const deviceIds = new Set(local.accounts.map(a => a.id));
    return {
      lines: lines,
      onlyFileAccounts: incoming.accounts.filter(a => !deviceIds.has(a.id)),
      onlyDeviceAccounts: local.accounts.filter(a => !fileIds.has(a.id))
    };
  }
  function applyMerge(local, incoming, choices) {
    const lmap = new Map((local.txns || []).map(t => [t.id, t]));
    const imap = new Map((incoming.txns || []).map(t => [t.id, t]));
    const picked = choices && choices.lines || {};
    const txns = [];
    new Set([...lmap.keys(), ...imap.keys()]).forEach(id => {
      const choice = picked[id] || (imap.has(id) && !lmap.has(id) ? 'file' : 'device');
      if (choice === 'drop') return;
      const src = choice === 'file' ? imap.get(id) : lmap.get(id);
      if (src) txns.push(src);
    });
    let accounts = local.accounts.slice();
    if (choices && choices.takeFileAccounts) incoming.accounts.forEach(a => { if (!accounts.some(x => x.id === a.id)) accounts.push(a); });
    const ids = new Set(accounts.map(a => a.id));
    return Object.assign({}, local, { accounts: accounts, txns: txns.filter(t => ids.has(t.accountId)) });
  }

  return {
    createLedger: createLedger, addAccount: addAccount, removeAccount: removeAccount,
    addTxn: addTxn, updateTxn: updateTxn, deleteTxn: deleteTxn, addTransfer: addTransfer,
    balance: balance, typesFor: typesFor, effect: effect, toSerial: toSerial, fromSerial: fromSerial,
    toZipFiles: toZipFiles, fromZipFiles: fromZipFiles, sheetNames: sheetNames,
    jobOf: jobOf, monthRange: monthRange, fyRange: fyRange, fyStartYear: fyStartYear, verdict: verdict, setKeepTarget: setKeepTarget,
    cardCycle: cardCycle, setCheckpoint: setCheckpoint, gap: gap,
    addHolding: addHolding, removeHolding: removeHolding, holdingAge: holdingAge, netPosition: netPosition,
    mergePreview: mergePreview, applyMerge: applyMerge, COMMIT_CATS: COMMIT_CATS, STALE_DAYS: STALE_DAYS
  };
});

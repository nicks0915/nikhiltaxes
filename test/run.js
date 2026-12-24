// node test/run.js : checks the parser and rules against made-up data.
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const ctx = vm.createContext({});
vm.runInContext(fs.readFileSync(path.join(__dirname, '../Code.gs'), 'utf8'), ctx);
const build = tabs => JSON.parse(JSON.stringify(ctx.buildModel(tabs)));

const tab = (year, o) => ({ name: 'Tax ' + year, images: 0, grid: [
  ['Type of Expense', '', 'Amount', 'Proof'],
  ['ALEX', 'RRSP', '', 'Done'],
  ['Expenses(North)', 'Total ', 'one-third?', 'Total', 'Receipt', 'Date', 'Shop'],
  ['Paint', 90, 'Yes', 30, 'Yes', o.date, 'Store'],
  ['Heater', o.heater, 'No', o.heater, 'No', '', 'Store'],
  ['Total', '', '', 30 + o.heater],
  ['Rent Months', 'North', 'South', 'Upper', 'Cash', 'Notes'],
  [(year - 1) + '-01-01', 1000, 0, 700, '', 'Vacant: South'],
  [(year - 1) + '-02-01', o.feb, 800, 700, '', o.note],
  ['Home Office', ''],
  ['box14 of T4-Alex', o.box14],
  ['Rental-North', '', 'Notes'],
  ['Gross Rent', 3200 + (o.feb || 0)],
  ['Interest', -o.interest],
  ['Propert Tax', -100],
  ['Split/2', 5],
  ['Income Summary', 'Alex ', 'Sam'],
  ['Emp Income', 50000, 60000],
  ['Rental', 1, 1],
  ['Total', 50001, 60001],
  ['Refund Summary', '', 'Code'],
  ['Alex', -20, 'SECRET'],
] });
const clean = { date: '2024-03-01', heater: 10, feb: 1000, note: '', box14: 50000, interest: 500 };
const o2note = 'Showing as 0 rent- actual cost 1,200';
const m = build([
  tab(2025, clean),
  tab(2026, { date: '2026-03-01', heater: 900, feb: '', note: o2note, box14: 49000, interest: 900 }),
]);
const [now, before] = m.years;
assert.deepStrictEqual(now.checks, []); // filed tabs are not reviewed
now.checks = ctx.runChecks(now, before);
before.checks = JSON.parse(JSON.stringify(ctx.runChecks(before)));
assert.strictEqual(now.tab, 'Tax 2026');
assert.strictEqual(now.taxYear, 2025);
assert.deepStrictEqual(now.ledger.map(e => e.amount), [30, 900]);
assert.strictEqual(now.people[0].refund, -20);
assert.strictEqual(now.rentals[0].net, 5);
assert.strictEqual(now.rentals[0].propertyTax, -100);
const titles = now.checks.map(c => c.title).join('\n');
[/Rent noted/, /1 expenses are dated outside 2025/, /box 14 does not match/, /without a receipt/, /interest up 80%/, /RRSP amounts/]
  .forEach(re => assert.match(titles, re));
assert.deepStrictEqual([...before.checks.map(c => c.title)], ['Claimed without a receipt', 'RRSP amounts are not typed in']);
assert.strictEqual(ctx.tabYear('Tax 2027-ref'), 0);

// Preparing the next year, end to end
const { app, book } = require('./mock')([tab(2026, { ...clean, date: '2025-03-01' })]);
const cells = book.sheets[0].cells;
cells[3][3] = '=IF(C4="No",B4,IF(C4="Yes",B4/3,""))';
cells[5][3] = '=sum(D4:D5)';
const before2026 = JSON.stringify(cells);
const go = (name, ...a) => JSON.parse(app[name](...a)).years[0];
let y = go('startNextYear');
assert.strictEqual(y.tab, 'Tax 2027');
assert.ok(y.draft);
assert.strictEqual(y.ledger.length, 0);
const q = (re, c) => { const i = y.questions.flatMap(g => g.items).find(x => re.test(x.rowLabel) && (c === undefined || x.col === c)); assert.ok(i, String(re)); return i; };
assert.strictEqual(q(/^Jan$/, 1).last, 1000);
assert.strictEqual(y.questions.find(g => g.kind === 'questions').items.length, 2 * 5 + 14);
assert.ok(!y.sections.some(s => s.kind === 'childcare'));
assert.throws(() => go('saveAnswer', y.tab, q(/^Jan$/, 1).row, 1, 0, false), /cash included/);
assert.throws(() => go('saveAnswer', y.tab, 1, 0, 'x', false), /not one of the questions/);
assert.throws(() => go('saveAnswer', 'Tax 2026', q(/^Jan$/, 1).row, 1, 5, false), /newest unfiled/);
y = go('saveAnswer', y.tab, q(/^Jan$/, 1).row, 1, 0, true);
assert.ok(q(/^Jan$/, 1).vacant && !q(/^Jan$/, 2).vacant);
assert.ok(!y.checks.some(c => /zero/.test(c.title)));
y = go('saveAnswer', y.tab, q(/^Jan$/, 1).row, 1, '1,100', false);
assert.ok(!q(/^Jan$/, 1).vacant && q(/^Jan$/, 1).value === 1100);
y = go('saveAnswer', y.tab, q(/^box14/).row, 1, 52000, false);
assert.strictEqual(y.people[0].employment, 52000);
const exp = { section: 'Expenses(North)', item: 'Tap', total: '30', third: 'Yes', receipt: 'Yes', date: '2026-05-01', shop: 'Store' };
assert.throws(() => go('addExpense', y.tab, { ...exp, date: '2027-05-01' }), /This tab is for 2026/);
['Tap', 'Lamp', 'Rug', 'Key'].forEach(item => { y = go('addExpense', y.tab, { ...exp, item }); });
assert.throws(() => go('addExpense', y.tab, exp), /already listed/);
assert.deepStrictEqual(y.ledger.map(e => e.amount), [10, 10, 10, 10]);
const total = y.sections.find(s => s.kind === 'expenses').rows.find(r => r.c[0] === 'Total');
assert.strictEqual(total.c[3], 40);
assert.throws(() => go('startNextYear'), /in progress/);
assert.strictEqual(JSON.stringify(book.getSheetByName('Tax 2026').cells), before2026);

// File it, then roll forward again: questions are rewritten in place for the new year
const sheet27 = book.getSheetByName('Tax 2027');
sheet27.cells.find(r => r[0] === 'Alex' && r[2] !== 'x' && r === sheet27.cells[y.sections.find(s => s.kind === 'refund').rows[1].n - 1])[1] = 100;
y = go('startNextYear');
assert.strictEqual(y.tab, 'Tax 2028');
const asked = y.questions.find(g => g.kind === 'questions').items;
assert.strictEqual(asked.length, 24);
assert.ok(asked.every(i => i.value === ''));
assert.ok(asked.some(i => /first 60 days of 2028/.test(i.rowLabel)));
assert.strictEqual(q(/^Jan$/, 1).last, 1100);
console.log('ok');

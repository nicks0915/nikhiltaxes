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
  [(year - 1) + '-01-01', 1000, '', '', '', ''],
  [(year - 1) + '-02-01', o.feb, '', '', '', o.note],
  ['Home Office', ''],
  ['box14 of T4-Alex', o.box14],
  ['Rental-North', '', 'Notes'],
  ['Gross Rent', 1000 + (o.feb || 0)],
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
const m = build([
  tab(2025, clean),
  tab(2026, { date: '2026-03-01', heater: 900, feb: '', note: 'Showing as 0 rent- actual cost 1,200', box14: 49000, interest: 900 }),
]);
const [now, before] = m.years;
assert.strictEqual(now.tab, 'Tax 2026');
assert.strictEqual(now.taxYear, 2025);
assert.deepStrictEqual(now.ledger.map(e => e.amount), [30, 900]);
assert.strictEqual(now.people[0].refund, -20);
assert.strictEqual(now.rentals[0].net, 5);
assert.strictEqual(now.rentals[0].propertyTax, -100);
const titles = now.checks.map(c => c.title).join('\n');
[/Rent noted/, /1 expenses are dated outside 2025/, /Large items/, /box 14 does not match/, /without a receipt/, /interest up 80%/, /RRSP amounts/]
  .forEach(re => assert.match(titles, re));
assert.match(now.checks[0].detail, /\$1,200\.00/);
assert.deepStrictEqual(before.checks.map(c => c.title), ['Claimed without a receipt', 'RRSP amounts are not typed in']);
assert.strictEqual(ctx.tabYear('Tax 2027-ref'), 0);
console.log('ok');

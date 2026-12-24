/**
 * Tax viewer and yearly preparation app for a tax workbook, private to its owner.
 * Paste into Extensions > Apps Script of the spreadsheet.
 *
 * Tab "Tax N" is the return filed in year N, covering calendar year N-1.
 * The app only ever writes to the newest tab, and only until that tab has a refund result.
 */
const FIRST_TAB_YEAR = 2024;
const BIG_CHANGE = 0.3;    // flag year-over-year swings above 30%

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Tax viewer')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Called by the page. Returns JSON text because google.script.run cannot carry Dates. */
function getTaxData() {
  return JSON.stringify(buildModel(readTabs(SpreadsheetApp.getActiveSpreadsheet())));
}

function readTabs(ss) {
  const tz = ss.getSpreadsheetTimeZone();
  return ss.getSheets()
    .filter(s => tabYear(s.getName()) >= FIRST_TAB_YEAR)
    .map(s => {
      const range = s.getDataRange();
      return {
        name: s.getName(),
        images: s.getImages().length,
        formulas: range.getFormulas(),
        grid: range.getValues().map(row => row.map(v =>
          v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v)),
      };
    });
}

/** Runs one change at a time and returns the refreshed model. */
function change(work) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    work(ss, buildModel(readTabs(ss)));
    SpreadsheetApp.flush();
    return getTaxData();
  } finally {
    lock.releaseLock();
  }
}

function applyOps(ss, sheet, ops) {
  const tz = ss.getSpreadsheetTimeZone();
  ops.forEach(o => {
    const cell = sheet.getRange(o.row, o.col + 1);
    if (o.formula) cell.setFormula(o.formula);
    else if (o.date) cell.setValue(Utilities.parseDate(o.date, tz, 'yyyy-MM-dd'));
    else cell.setValue(o.value);
  });
}

/** Creates next year's tab from the latest filed one: same layout and formulas, empty amounts. */
function startNextYear() {
  return change((ss, model) => {
    const last = model.years[0];
    if (last.draft) throw new Error(last.tab + ' is still in progress.');
    const name = 'Tax ' + (last.filed + 1);
    if (ss.getSheetByName(name)) throw new Error(name + ' already exists.');
    const source = readTabs(ss).find(t => t.name === last.tab);
    const ops = planNextTab(source); // planned before anything is created, so an error leaves no half-made tab
    const sheet = ss.getSheetByName(last.tab).copyTo(ss);
    try {
      applyOps(ss, sheet, ops);
      sheet.setName(name);
    } catch (e) {
      ss.deleteSheet(sheet);
      throw e;
    }
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(1);
  });
}

function saveAnswer(tab, row, col, value, vacant) {
  return change((ss, model) => {
    applyOps(ss, ss.getSheetByName(tab), planAnswer(draftOf(model, tab), row, col, value, vacant));
  });
}

function addExpense(tab, e) {
  return change((ss, model) => {
    const plan = planExpense(draftOf(model, tab), e);
    const sheet = ss.getSheetByName(tab);
    // Inserting above the last line keeps the new row inside the total's formula
    if (plan.insertBefore) sheet.insertRowBefore(plan.insertBefore);
    applyOps(ss, sheet, plan.ops);
  });
}

function draftOf(model, tab) {
  const y = model.years[0];
  if (!y || y.tab !== tab || !y.draft) throw new Error('Only the newest unfiled tab can be changed here.');
  return y;
}

// ---------------------------------------------------------------- parsing

const SECTION_STARTS = [
  ['overview', /^primary residence/i],
  ['slips', /^type of expense/i],
  ['childcare', /^child care/i],
  ['house', /^house expenses/i],
  ['utilities', /^other utilities/i],
  ['expenses', /^expenses\s*(\(|$)/i],
  ['rent', /^rent months/i],
  ['hbp', /^hbp/i],
  ['charity', /^charity/i],
  ['homeoffice', /^home office/i],
  ['rentaltotal', /^total home expenses/i],
  ['rental', /^rental[\s-]+\S/i],
  ['income', /^income summary/i],
  ['refund', /^refund summary/i],
  ['questions', /^filing questions/i],
];
const SIDE_TABLE_COL = 9; // some tabs keep a second table from column J, beside utilities

function tabYear(name) {
  const m = /^Tax (20\d\d)$/.exec(String(name).trim());
  return m ? Number(m[1]) : 0;
}
function text(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function num(v) {
  if (typeof v === 'number') return v;
  const s = text(v).replace(/[$,\s]/g, '');
  return s !== '' && !isNaN(s) ? Number(s) : null;
}
function round2(n) { return Math.round(n * 100) / 100; }
function sum(list) { return list.reduce((a, b) => a + (num(b) || 0), 0); }
function money(n) {
  return '$' + Math.abs(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function buildModel(tabs) {
  const years = tabs.map(parseTab).sort((a, b) => b.filed - a.filed);
  years.forEach((y, i) => { y.checks = y.draft ? runChecks(y, years[i + 1]) : []; });
  if (years.length && years[0].draft) {
    const of = y => y && tabs.find(t => t.name === y.tab);
    years[0].questions = buildQuestions(of(years[0]), of(years[1]));
  }
  return { years: years };
}

function parseTab(tab) {
  const filed = tabYear(tab.name);
  const sections = splitSections(tab.grid);
  const y = { tab: tab.name, filed: filed, taxYear: filed - 1, images: tab.images || 0, sections: sections };
  y.ledger = parseLedger(sections);
  y.people = parsePeople(sections);
  y.draft = y.people.length > 0 && y.people.every(p => p.refund === null);
  y.rentals = sections.filter(s => s.kind === 'rental').map(parseRental);
  return y;
}

function splitSections(grid) {
  const out = [];
  let cur = null;
  grid.forEach((row, i) => {
    if (row.every(c => text(c) === '')) return;
    // Filing questions come last, and their wording can look like a heading ("Child care ...")
    const start = cur && cur.kind === 'questions' ? null : SECTION_STARTS.find(s => s[1].test(text(row[0])));
    if (start || !cur) {
      cur = { kind: start ? start[0] : 'other', title: start ? text(row[0]) : 'Other', rows: [] };
      out.push(cur);
    }
    cur.rows.push({ n: i + 1, c: row });
  });
  const result = [];
  out.forEach(s => {
    if (s.kind !== 'utilities') { result.push(s); return; }
    const side = s.rows.map(r => ({ n: r.n, c: r.c.slice(SIDE_TABLE_COL) }))
      .filter(r => r.c.some(c => text(c) !== ''));
    s.rows.forEach(r => { r.c = r.c.slice(0, SIDE_TABLE_COL); });
    result.push(s);
    if (side.length) result.push({ kind: 'side', title: 'Utilities side table', rows: side });
  });
  return result.map(trimSection);
}

/** Drops empty rows and trailing empty columns. */
function trimSection(s) {
  s.rows = s.rows.filter(r => r.c.some(c => text(c) !== ''));
  const width = Math.max.apply(null, s.rows.map(r => {
    let w = r.c.length;
    while (w && text(r.c[w - 1]) === '') w--;
    return w;
  }));
  s.rows.forEach(r => { r.c = r.c.slice(0, width); });
  return s;
}

/** Expense rows, whichever column order the tab uses. The last "Total" column is the claimed amount. */
function parseLedger(sections) {
  const items = [];
  sections.filter(s => s.kind === 'expenses').forEach(s => {
    const head = s.rows[0].c.map(c => text(c).toLowerCase());
    const col = re => head.findIndex(h => re.test(h));
    const claimed = head.lastIndexOf('total');
    const inTitle = /\((.+?)\)/.exec(s.title);
    s.rows.slice(1).forEach(r => {
      const item = text(r.c[0]);
      const amount = num(r.c[claimed]);
      if (!item || amount === null || /^(total|sum)$/i.test(item)) return;
      items.push({
        row: r.n, item: item, amount: amount,
        property: inTitle ? inTitle[1] : text(r.c[col(/^address/)]),
        receipt: text(r.c[col(/^receipt/)]),
        date: text(r.c[col(/^date/)]),
        shop: text(r.c[col(/^shop/)]),
      });
    });
  });
  return items;
}

function parsePeople(sections) {
  const inc = sections.find(s => s.kind === 'income');
  if (!inc) return [];
  const ref = sections.find(s => s.kind === 'refund');
  const office = sections.find(s => s.kind === 'homeoffice');
  const people = [];
  inc.rows[0].c.forEach((h, col) => {
    const name = text(h);
    if (!col || !name) return;
    const get = re => { const r = inc.rows.find(x => re.test(text(x.c[0]))); return r ? num(r.c[col]) : null; };
    const same = v => text(v).toLowerCase() === name.toLowerCase();
    const refRow = ref && ref.rows.find(r => same(r.c[0]));
    const boxRow = office && office.rows.find(r => {
      const m = /^box\s*14\b.*-\s*(.+)$/i.exec(text(r.c[0]));
      return m && same(m[1]);
    });
    people.push({
      name: name, employment: get(/^emp/i), dividends: get(/^divid/i), rental: get(/^rental/i),
      total: get(/^total/i), refund: refRow ? num(refRow.c[1]) : null,
      box14: boxRow ? num(boxRow.c[1]) : null,
    });
  });
  return people;
}

function parseRental(s) {
  const body = s.rows.slice(1);
  const pick = re => {
    const hits = body.filter(r => re.test(text(r.c[0])) && num(r.c[1]) !== null);
    return hits.length ? round2(sum(hits.map(r => r.c[1]))) : null;
  };
  return {
    property: /^rental[\s-]+([^\s(]+)/i.exec(s.title)[1],
    gross: pick(/^gross/i), interest: pick(/^interest/i), propertyTax: pick(/^propert\w* tax/i),
    insurance: pick(/^insurance/i), maintenance: pick(/^maintenance/i),
    utilities: pick(/^(utilit|sewer|water)/i), travel: pick(/^travel/i), licence: pick(/licen[cs]e$/i),
    net: pick(/^(total|split\/2)$/i), // one tab labels the net line "Split/2"
  };
}

// ---------------------------------------------------------------- checks

/** Automatic review of the tab being prepared. Filed tabs are reference only and are not reviewed. */
function runChecks(y, prev) {
  const out = [];
  const add = (level, title, detail) => out.push({ level: level, title: title, detail: detail });
  const of = kind => y.sections.filter(s => s.kind === kind);
  const cells = (list, fn) => list.forEach(s => s.rows.forEach(r => r.c.forEach(c => fn(text(c), r, s))));

  // Rent of zero needs a stated reason
  const noted = [], unexplained = [];
  of('rent').forEach(s => s.rows.slice(1).forEach(r => {
    if (/^total/i.test(text(r.c[0]))) return;
    if (r.c.some(c => /showing as 0|accept as empty/i.test(text(c)))) noted.push(r.n);
    else RENT_COLS.forEach(k => {
      if (!text(s.rows[0].c[k]) || num(r.c[k]) || isVacant(s, r, k) || (y.draft && text(r.c[k]) === '')) return;
      unexplained.push(monthName(r.c[0]) + ' ' + unitName(s.rows[0].c[k]) + ' (row ' + r.n + ')');
    });
  }));
  if (noted.length) {
    add('high', 'Rent noted as received but not fully counted', 'Rows ' + noted.join(', ') +
      '. Cash rent is taxable like any other rent. Enter what was received.');
  }
  if (unexplained.length) {
    add('high', 'Rent is zero with no reason given', unexplained.join('; ') +
      '. Enter the rent received, cash included. If the unit was empty, write "Vacant" in that row.');
  }

  // Gross rent against the month table
  if (of('rent').length && y.rentals.length) {
    const months = sum(of('rent')[0].rows.slice(1)
      .filter(r => !/^total/i.test(text(r.c[0]))).map(r => sum(r.c.slice(1, 4))));
    const gross = sum(y.rentals.map(r => r.gross));
    if (Math.abs(months - gross) > 1) {
      add('high', 'Gross rent does not match the monthly rent table', money(gross) + ' against ' + money(months) + '.');
    }
  }

  // Dates outside the tax year
  const wrongYear = y.ledger.filter(e => /^\d{4}-/.test(e.date) && Number(e.date.slice(0, 4)) !== y.taxYear);
  if (wrongYear.length) {
    add('high', wrongYear.length + ' expenses are dated outside ' + y.taxYear,
      'They total ' + money(sum(wrongYear.map(e => e.amount))) + '. Rows ' + wrongYear.map(e => e.row).join(', ') +
      '. Check each receipt: either the year is a typo or the expense belongs to another return.');
  }

  // T4 box 14 against the income summary, and against last year
  y.people.forEach(p => {
    if (p.box14 === null) return;
    if (p.employment !== null && Math.abs(p.box14 - p.employment) > 1) {
      add('medium', p.name + ': T4 box 14 does not match the income summary',
        money(p.box14) + ' in the home office block, ' + money(p.employment) + ' in the summary.');
    }
    const before = prev && prev.people.find(q => q.name === p.name);
    if (before && before.box14 === p.box14) {
      add('medium', p.name + ': box 14 is identical to the ' + prev.tab + ' tab', 'One of the two was probably copied over.');
    }
  });

  // Water and sewer already inside the property tax bill
  let bundled = false;
  y.sections.forEach(s => cells([s], t => { if (/utilit.*under property tax/i.test(t)) bundled = true; }));
  const water = [];
  cells(of('side'), (t, r) => {
    if (/^(water|sewer)/i.test(t)) water.push(num(r.c[r.c.findIndex(c => text(c) === t) + 1]) || 0);
  });
  if (bundled && sum(water) > 0) {
    add('medium', 'Water and sewer may be counted twice',
      money(sum(water)) + ' is in the utilities total, but a note says utilities are billed with property tax. ' +
      'Check that the property tax figure excludes it.');
  }

  const noReceipt = y.ledger.filter(e => /^no$/i.test(e.receipt));
  if (noReceipt.length) {
    add('medium', 'Claimed without a receipt', noReceipt.map(e => e.item + ' ' + money(e.amount)).join('; ') + '.');
  }

  if (prev) {
    y.rentals.forEach(r => {
      const b = prev.rentals.find(q => q.property.toLowerCase() === r.property.toLowerCase());
      if (!b) return;
      [['interest', 'mortgage interest'], ['propertyTax', 'property tax'], ['insurance', 'insurance']].forEach(k => {
        if (!r[k[0]] || !b[k[0]]) return;
        const change = r[k[0]] / b[k[0]] - 1;
        if (Math.abs(change) > BIG_CHANGE) {
          add('medium', r.property + ': ' + k[1] + (change > 0 ? ' up ' : ' down ') + Math.round(Math.abs(change) * 100) + '%',
            money(b[k[0]]) + ' to ' + money(r[k[0]]) + '. Confirm against the lender or issuer statement.');
        }
      });
    });
    const has = (yr, re) => yr.sections.some(s => s.rows.some(r => r.c.some(c => re.test(text(c)))));
    [['suite licence', /licen[cs]e/i], ['child care', /child care/i]].forEach(k => {
      if (has(prev, k[1]) && !has(y, k[1])) {
        add('low', 'No ' + k[0] + ' entry this year', 'It appears in ' + prev.tab + '. Confirm it was not forgotten.');
      }
    });
  }

  // RRSP amounts only in screenshots, or missing
  const rrsp = [];
  of('slips').forEach(s => s.rows.forEach(r => { if (/rrsp/i.test(text(r.c[1]))) rrsp.push(r); }));
  if (!of('questions').length && rrsp.length && !rrsp.some(r => r.c.slice(2).some(c => num(c) !== null && !(num(c) >= 2000 && num(c) <= 2100)))) {
    add('low', 'RRSP amounts are not typed in',
      y.images ? 'This tab has ' + y.images + ' picture(s), which this app cannot read. Type the amounts into cells.'
        : 'The slips are marked done, but no contribution amounts are recorded.');
  }

  // Stale labels
  const stale = [];
  of('rent').forEach(s => s.rows.forEach(r => {
    const t = text(r.c[0]);
    if (/^\d{4}-/.test(t) && Number(t.slice(0, 4)) !== y.taxYear) stale.push(r.n);
  }));
  cells(y.sections.filter(s => s.kind === 'slips' || s.kind === 'house'), (t, r) => {
    const m = /^year[\s-]*(20\d\d)/i.exec(t);
    if (m && Number(m[1]) !== y.taxYear && stale.indexOf(r.n) < 0) stale.push(r.n);
  });
  if (stale.length) {
    add('low', 'Labels show the wrong year', 'Rows ' + stale.sort((a, b) => a - b).join(', ') + ' should say ' + y.taxYear + '.');
  }
  return out;
}

// ---------------------------------------------------------------- preparing a new year

const RENT_COLS = [1, 2, 3], RENT_PAID = 4, RENT_NOTE = 5;
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const YES_NO = ['Yes', 'No', 'N/A'];

/** [question, type, where to find it] asked once for each person. N is the filing year, Y the tax year. */
const PERSON_QUESTIONS = [
  ['RRSP deduction limit on the latest notice of assessment', 'money', 'CRA My Account, or last year\'s notice of assessment'],
  ['RRSP contributed from March to December Y', 'money', 'Contribution receipts from each provider, added together'],
  ['RRSP contributed in the first 60 days of N', 'money', 'Separate receipts, usually sent in March'],
  ['Required Home Buyers\' Plan repayment on the notice of assessment', 'money', 'CRA My Account'],
  ['Signed T2200 received for home office?', 'yesno', 'Ask your employer\'s HR or payroll'],
];
const HOUSEHOLD_QUESTIONS = [
  ['Is all rent received in Y entered, including cash?', 'yesno', 'Bank deposits, e-transfers and cash records'],
  ['Did any address, ownership share, marital status or dependant change in Y?', 'text'],
  ['Was any property bought, sold or refinanced in Y? If you borrowed more, what was it used for?', 'text', 'Lender letters. Include penalties and fees'],
  ['Did either mortgage change lender in Y? If so, is interest from both lenders included?', 'text'],
  ['Any new appliance, furnace or equipment over $500 in Y? List each one', 'text', 'Give price, date and which rental. Do not also add it as an expense until its treatment is decided'],
  ['Does the property tax figure exclude water, sewer and garbage?', 'yesno', 'The property tax and utility bills'],
  ['Is there a mileage log for rental travel?', 'yesno', 'Date, purpose and distance of each trip'],
  ['Who contributed the money in joint accounts? Give the percentage for each person', 'text'],
  ['Child care or day camp costs in Y, with receipts', 'money', 'Enter 0 if none'],
  ['Medical and dental costs not covered by insurance in Y', 'money', 'Pharmacy, dental and insurer year-end statements'],
  ['Did either of you sell shares, funds or crypto in Y?', 'yesno', 'T5008 slips and trading statements'],
  ['Did foreign property cost more than $100,000 in total at any time in Y?', 'yesno'],
  ['FHSA, tuition or moving expenses to claim?', 'text'],
  ['Has the CRA reassessed, or have you adjusted, an earlier return?', 'text'],
];
const NOTES_HEAD = 'Where to find it';

function monthName(v) { const m = /^\d{4}-(\d\d)/.exec(text(v)); return m ? MONTHS[m[1] - 1] : text(v); }
function unitName(header) { return text(header).split('(')[0].replace(/\s+/g, ' ').trim(); }
function vacancy(header) { return 'Vacant: ' + unitName(header); }
/** A bare "Vacant" or "Empty" covers the row; "Vacant: unit" covers that unit only. */
function isVacant(s, r, col) {
  const mine = vacancy(s.rows[0].c[col]).toLowerCase();
  return r.c.some((c, k) => k > 0 && typeof c === 'string' && c.split(';').some(part => {
    const t = part.trim().toLowerCase();
    return t === mine || (/^(vacant|empty)\b/.test(t) && !/^vacant:/.test(t) && (k > RENT_COLS[2] || k === col));
  }));
}
function shiftYears(s, by) { return s.replace(/\b20\d\d\b/g, y => Number(y) + by); }
function isFormula(f) { return !!f && /\$?[A-Z]{1,2}\$?\d/.test(f); } // "=5+3" is typed data, "=A1+3" is not

/** Rows keyed by label so two years can be compared even after rows are inserted. */
function indexRows(tab) {
  const sections = splitSections(tab.grid), rows = {}, list = [];
  const count = {};
  sections.forEach(s => s.rows.forEach((r, i) => {
    const full = tab.grid[r.n - 1];
    const label = s.kind === 'slips' ? text(full[1]) || text(full[0])
      : s.kind === 'rent' || s.kind === 'utilities' ? monthName(full[0]) : text(full[0]);
    const base = s.kind + '|' + (s.kind === 'questions' && i === 0 ? '' : label.toLowerCase().replace(/20\d\d/g, ''));
    count[base] = (count[base] || 0) + 1;
    const entry = { s: s, i: i, n: r.n, label: label, full: full, formulas: (tab.formulas || [])[r.n - 1] || [], key: base + '|' + count[base] };
    rows[entry.key] = entry;
    list.push(entry);
  }));
  return { rows: rows, list: list, sections: sections };
}

/** Which cells of a row hold typed amounts rather than labels or formulas. */
function amountCols(e) {
  const typed = c => num(e.full[c]) !== null && !isFormula(e.formulas[c]);
  const span = { house: [1, 2, 3], utilities: [1, 2, 3, 4, 5, 6], hbp: [1, 2], charity: [1], homeoffice: [1], income: [1, 2] }[e.s.kind];
  if (!span || /^(total|grand total)$/i.test(e.label)) return [];
  if (e.i === 0 && e.s.kind !== 'questions') return [];
  return span.filter(typed);
}

/** Cell changes that turn a copy of last year's tab into an empty tab for the next year. */
function planNextTab(tab) {
  const ix = indexRows(tab), ops = [], filed = tabYear(tab.name) + 1;
  const set = (n, col, value) => ops.push({ row: n, col: col, value: value });
  const people = parsePeople(ix.sections);
  const box14 = {};
  ix.list.filter(e => e.s.kind === 'homeoffice').forEach(e => {
    const m = /^box\s*14\b.*-\s*(.+)$/i.exec(e.label);
    if (m) box14[m[1].trim().toLowerCase()] = e.n;
  });

  ix.list.forEach(e => {
    const kind = e.s.kind, at = c => text(e.full[c]);
    if (kind === 'questions' || kind === 'side') return;
    // Year labels in headers and the period line
    if (e.i === 0 || kind === 'overview') {
      e.full.forEach((v, c) => {
        if (typeof v === 'string' && !isFormula(e.formulas[c]) && shiftYears(v, 1) !== v) set(e.n, c, shiftYears(v, 1));
      });
    }
    if (e.i === 0) return;
    if (/^\d{4}-\d\d/.test(at(0))) ops.push({ row: e.n, col: 0, date: (filed - 1) + at(0).slice(4, 7) + '-01' });

    if (kind === 'slips') {
      if (num(e.full[2]) >= 2000) set(e.n, 2, num(e.full[2]) + 1);
      set(e.n, 3, '');
    } else if (kind === 'expenses') {
      if (/^(total|sum)$/i.test(e.label)) return;
      [0, 1, 2, 4, 5, 6, 7].forEach(c => set(e.n, c, ''));
      ops.push({ row: e.n, col: 3, formula: claimedFormula(e.n) });
    } else if (kind === 'rent') {
      if (/^total/i.test(e.label)) return;
      RENT_COLS.concat([RENT_PAID, RENT_NOTE]).forEach(c => set(e.n, c, ''));
    } else if (kind === 'refund') {
      [1, 2, 3, 4, 5].forEach(c => { if (at(c) && !isFormula(e.formulas[c])) set(e.n, c, ''); });
    } else if (kind === 'income' && /^emp/i.test(e.label)) {
      people.forEach((p, i) => {
        const row = box14[p.name.toLowerCase()];
        if (row) ops.push({ row: e.n, col: i + 1, formula: '=B' + row }); // one source for T4 income
      });
    } else {
      amountCols(e).forEach(c => {
        if (!/^(total area|number of rooms)/i.test(e.label)) set(e.n, c, '');
      });
      if (kind === 'house') e.full.forEach((v, c) => {
        if (c > 3 && typeof v === 'string' && /20\d\d|\$/.test(v) && !/^From /.test(v)) set(e.n, c, 'From ' + tab.name + ': ' + v);
      });
    }
  });

  // Filing questions, rewritten in place each year
  const old = ix.sections.find(s => s.kind === 'questions');
  let n = old ? old.rows[0].n : Math.max.apply(null, ix.list.map(e => e.n)) + 3;
  const line = (a, b, c, d) => { [a, b, c, d].forEach((v, i) => set(n, i, v)); n++; };
  const fill = q => q.replace(/\bN\b(?!\/)/g, filed).replace(/\bY\b/g, filed - 1);
  line('Filing questions', 'Answer', 'Type', NOTES_HEAD);
  people.forEach(p => PERSON_QUESTIONS.forEach(q => line(p.name + ': ' + fill(q[0]), '', q[1], q[2] || '')));
  HOUSEHOLD_QUESTIONS.forEach(q => line(fill(q[0]), '', q[1], q[2] || ''));
  if (old) for (const end = old.rows[old.rows.length - 1].n; n <= end;) line('', '', '', '');
  return ops;
}

function claimedFormula(n) {
  return '=IF(C' + n + '="No",B' + n + ',IF(C' + n + '="Yes",B' + n + '/3,""))';
}

/**
 * Every cell the owner must fill in for the draft tab, grouped by section.
 * A cell counts as an open question when last year had a value there; others are optional.
 */
function buildQuestions(cur, prev) {
  const now = indexRows(cur), before = prev ? indexRows(prev) : { rows: {} };
  const groups = [];
  now.sections.forEach(s => {
    const entries = now.list.filter(e => e.s === s && e.i > 0);
    const head = now.list.find(e => e.s === s && e.i === 0).full;
    const items = [];
    entries.forEach(e => {
      const old = before.rows[e.key];
      const ask = (col, type, label, required, hint) => {
        const value = e.full[col] === undefined ? '' : e.full[col];
        const last = old && old.full[col] !== undefined ? old.full[col] : '';
        items.push({
          row: e.n, col: col, type: type, rowLabel: e.label, colLabel: label, value: value, last: last,
          required: required, hint: hint || '', vacant: type === 'rent' && isVacant(s, { c: e.full }, col),
        });
      };
      if (s.kind === 'slips') {
        ask(3, 'slip', text(e.full[2]) ? 'Status, ' + text(e.full[2]) : 'Status', true);
      } else if (s.kind === 'rent') {
        if (/^total/i.test(e.label)) return;
        RENT_COLS.forEach(c => { if (text(head[c])) ask(c, 'rent', unitName(head[c]), true); });
        ask(RENT_PAID, 'paid', 'How paid', true);
      } else if (s.kind === 'questions') {
        ask(1, text(e.full[2]) || 'text', 'Answer', true, text(e.full[3]));
      } else {
        const oldCols = old ? amountCols(old) : [], cols = amountCols(e).concat(oldCols);
        if (s.kind === 'utilities' && /^[A-Z][a-z]{2}$/.test(e.label)) {
          // Any month can carry a bill, but only columns in use last year are offered
          before.list && before.list.filter(o => o.s.kind === 'utilities').forEach(o => amountCols(o).forEach(c => cols.push(c)));
        }
        if (s.kind === 'income' && /^divid/i.test(e.label)) head.forEach((h, c) => { if (c && text(h)) cols.push(c); });
        cols.filter((c, i) => cols.indexOf(c) === i && !isFormula(e.formulas[c])).sort()
          .forEach(c => ask(c, 'money', c === 1 && !text(head[c]) ? 'Amount' : unitlessHeader(head[c]), oldCols.indexOf(c) >= 0));
      }
    });
    if (items.length) groups.push({ kind: s.kind, title: s.title, items: items });
  });
  return groups;
}
function unitlessHeader(h) { return text(h).replace(/\s+/g, ' ').slice(0, 60); }

/** Validates one answer and returns the cell changes for it. */
function planAnswer(y, row, col, value, vacant) {
  let q = null;
  y.questions.forEach(g => g.items.forEach(i => { if (i.row === row && i.col === col) q = i; }));
  if (!q) throw new Error('That cell is not one of the questions. Reload the page.');
  let v = text(value);
  if (q.type === 'money' || q.type === 'rent') {
    if (v !== '') {
      if (num(v) === null) throw new Error('Enter a number, for example 1234.50.');
      v = num(v);
      if (v < 0) throw new Error('Enter a positive amount.');
    }
  } else {
    const allowed = { yesno: YES_NO, slip: ['Done', 'Waiting', 'N/A'], paid: ['e-transfer', 'Cash', 'Cheque', 'Mixed', 'N/A'] }[q.type];
    if (allowed && v !== '' && allowed.indexOf(v) < 0) throw new Error('Choose one of: ' + allowed.join(', ') + '.');
    if (/^[=+]/.test(v)) throw new Error('Text cannot start with = or +.');
  }
  if (q.type !== 'rent') return [{ row: row, col: col, value: v }];

  if (vacant) v = 0;
  if (v === 0 && !vacant) {
    throw new Error('Enter the rent received, cash included. If the unit was empty all month, use the Vacant button.');
  }
  const s = y.sections.find(x => x.kind === 'rent');
  const tag = vacancy(s.rows[0].c[col]);
  const note = text(s.rows.find(r => r.n === row).c[RENT_NOTE]);
  const parts = note.split(';').map(t => t.trim()).filter(t => t && t.toLowerCase() !== tag.toLowerCase());
  if (vacant) parts.push(tag);
  return [{ row: row, col: col, value: v }, { row: row, col: RENT_NOTE, value: parts.join('; ') }];
}

/** Finds or makes room for a new expense row. */
function planExpense(y, e) {
  const total = num(e.total);
  const item = text(e.item), date = text(e.date);
  if (!item) throw new Error('Say what the expense was.');
  if (/^[=+]/.test(item + '') || /^[=+]/.test(text(e.shop))) throw new Error('Text cannot start with = or +.');
  if (/^(total|sum)$/i.test(item)) throw new Error('Use a more specific name.');
  if (total === null || total <= 0) throw new Error('Enter the amount paid.');
  if (!/^\d{4}-\d\d-\d\d$/.test(date)) throw new Error('Enter the date on the receipt.');
  if (Number(date.slice(0, 4)) !== y.taxYear) throw new Error('This tab is for ' + y.taxYear + ', but the date is in ' + date.slice(0, 4) + '.');
  if (['Yes', 'No'].indexOf(e.third) < 0 || ['Yes', 'No'].indexOf(e.receipt) < 0) throw new Error('Answer the share and receipt questions.');
  const s = y.sections.find(x => x.kind === 'expenses' && x.title === e.section);
  if (!s) throw new Error('Expense section not found.');
  const claimed = e.third === 'Yes' ? total / 3 : total;
  const prop = /\((.+?)\)/.exec(s.title);
  if (y.ledger.some(x => prop && x.property === prop[1] && x.item.toLowerCase() === item.toLowerCase() && x.date === date && Math.abs(x.amount - claimed) < 0.01)) {
    throw new Error('This expense is already listed.');
  }
  const first = s.rows[0].n + 1;
  const end = s.rows.find(r => /^(total|sum)$/i.test(text(r.c[0])));
  if (!end) throw new Error('The ' + s.title + ' section has no Total row.');
  const used = {};
  s.rows.forEach(r => { if (text(r.c[0]) || text(r.c[1])) used[r.n] = true; });
  let row = 0;
  for (let n = first; n < end.n && !row; n++) if (!used[n]) row = n;
  const insertBefore = row ? 0 : end.n - 1;
  if (!row) row = insertBefore;
  return { insertBefore: insertBefore, ops: [
    { row: row, col: 0, value: item }, { row: row, col: 1, value: total }, { row: row, col: 2, value: e.third },
    { row: row, col: 3, formula: claimedFormula(row) }, { row: row, col: 4, value: e.receipt },
    { row: row, col: 5, date: date }, { row: row, col: 6, value: text(e.shop) },
  ] };
}

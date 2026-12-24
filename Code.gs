/**
 * Tax viewer: a private, read-only web app over a yearly tax workbook.
 * Paste into Extensions > Apps Script of the spreadsheet. It never writes to the sheet.
 *
 * Tab "Tax N" is the return filed in year N, covering calendar year N-1.
 * New tabs with the same naming ("Tax 2028", ...) are picked up automatically.
 */
const FIRST_TAB_YEAR = 2024;
const LARGE_EXPENSE = 500; // flag single expenses at or above this as possibly capital
const BIG_CHANGE = 0.3;    // flag year-over-year swings above 30%

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Tax viewer')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Called by the page. Returns JSON text because google.script.run cannot carry Dates. */
function getTaxData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();
  const tabs = ss.getSheets()
    .filter(s => tabYear(s.getName()) >= FIRST_TAB_YEAR)
    .map(s => ({
      name: s.getName(),
      images: s.getImages().length,
      grid: s.getDataRange().getValues().map(row => row.map(v =>
        v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v)),
    }));
  return JSON.stringify(buildModel(tabs));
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
  years.forEach((y, i) => { y.checks = runChecks(y, years[i + 1]); });
  return { years: years };
}

function parseTab(tab) {
  const filed = tabYear(tab.name);
  const sections = splitSections(tab.grid);
  const y = { tab: tab.name, filed: filed, taxYear: filed - 1, images: tab.images || 0, sections: sections };
  y.ledger = parseLedger(sections);
  y.people = parsePeople(sections);
  y.rentals = sections.filter(s => s.kind === 'rental').map(parseRental);
  return y;
}

function splitSections(grid) {
  const out = [];
  let cur = null;
  grid.forEach((row, i) => {
    if (row.every(c => text(c) === '')) return;
    const start = SECTION_STARTS.find(s => s[1].test(text(row[0])));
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

/** Automatic review of one tab; prev is the tab before it, if any. */
function runChecks(y, prev) {
  const out = [];
  const add = (level, title, detail) => out.push({ level: level, title: title, detail: detail });
  const of = kind => y.sections.filter(s => s.kind === kind);
  const cells = (list, fn) => list.forEach(s => s.rows.forEach(r => r.c.forEach(c => fn(text(c), r, s))));

  // Rent marked as received but left out
  const hidden = [];
  cells(of('rent'), (t, r) => {
    if (!/showing as 0|accept as empty/i.test(t)) return;
    const m = /(?:cost|rent)\D*(\d[\d,.]*)\s*$/i.exec(t);
    hidden.push({ row: r.n, amount: m ? num(m[1]) : null });
  });
  if (hidden.length) {
    const known = sum(hidden.map(h => h.amount));
    add('high', 'Rent noted as received but not fully counted',
      'Rows ' + hidden.map(h => h.row).join(', ') + (known ? ' (stated amounts total ' + money(known) + ')' : '') +
      '. Cash rent is taxable like any other rent. Correct the return for this year.');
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

  const large = y.ledger.filter(e => e.amount >= LARGE_EXPENSE);
  if (large.length) {
    add('medium', 'Large items deducted in full',
      large.map(e => e.item + ' ' + money(e.amount)).join('; ') +
      '. New equipment and appliances are usually capital (claimed over time through CCA), not repairs.');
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
  if (rrsp.length && !rrsp.some(r => r.c.slice(2).some(c => num(c) !== null && !(num(c) >= 2000 && num(c) <= 2100)))) {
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

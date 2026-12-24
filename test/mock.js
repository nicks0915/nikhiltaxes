// A tiny in-memory SpreadsheetApp: values, the few formulas the workbook uses, copy and row insertion.
const fs = require('fs'), path = require('path'), vm = require('vm');
const colOf = s => [...s].reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;
const REF = /(\$?)([A-Z]{1,2})(\$?)(\d+)/g;

class Sheet {
  constructor(book, t) { this.book = book; this.name = t.name; this.images = t.images || 0;
    this.cells = t.grid.map((r, i) => r.map((v, j) => (t.formulas && t.formulas[i] && t.formulas[i][j]) || v)); }
  getName() { return this.name; } setName(n) { this.name = n; return this; }
  getImages() { return Array(this.images); }
  copyTo(b) { const s = new Sheet(b, { name: 'Copy of ' + this.name, grid: this.cells, images: 0 }); b.sheets.push(s); return s; }
  at(r, c) { const v = (this.cells[r] || [])[c]; return typeof v === 'string' && v[0] === '=' ? this.calc(v) : v === undefined || v === null ? '' : v; }
  calc(f) {
    const cell = (r, c) => this.at(r - 1, c);
    const N = v => typeof v === 'number' ? v : 0;
    const js = f.slice(1).replace(/("[^"]*")|\b([A-Z]{1,2})(\d+):([A-Z]{1,2})(\d+)|\b([A-Z]{1,2})(\d+)\b|\b(sum|if)\b|(=)/gi,
      (m, str, a, b, c, d, e, g, fn, eq) => str ? str : a ? `R(${b},${colOf(a)},${d},${colOf(c)})` : e ? `C(${g},${colOf(e)})` : fn ? fn.toUpperCase() : eq && '===');
    const R = (r1, c1, r2, c2) => { const o = []; for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) o.push(cell(r, c)); return o; };
    const v = new Function('R', 'C', 'SUM', 'IF', 'return ' + js)(R, cell, (...a) => a.flat().reduce((x, y) => x + N(y), 0), (a, b, c) => a ? b : c);
    return v;
  }
  getDataRange() {
    const w = Math.max(...this.cells.map(r => r.length));
    const all = fn => this.cells.map((r, i) => Array.from({ length: w }, (_, j) => fn(i, j)));
    return { getValues: () => all((i, j) => this.at(i, j)), getFormulas: () => all((i, j) => { const v = this.cells[i][j]; return typeof v === 'string' && v[0] === '=' ? v : ''; }) };
  }
  getRange(r, c) {
    const put = v => { while (this.cells.length < r) this.cells.push([]); const row = this.cells[r - 1]; while (row.length < c) row.push(''); row[c - 1] = v; };
    return { setValue: put, setFormula: put };
  }
  insertRowBefore(n) {
    this.cells = this.cells.map(r => r.map(v => typeof v === 'string' && v[0] === '=' ? v.replace(REF, (m, a, c, b, d) => a + c + b + (Number(d) >= n ? Number(d) + 1 : d)) : v));
    this.cells.splice(n - 1, 0, []);
  }
}
module.exports = tabs => {
  const book = { sheets: [], getSheets() { return this.sheets; }, getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; },
    getSpreadsheetTimeZone: () => 'UTC', deleteSheet(s) { this.sheets = this.sheets.filter(x => x !== s); }, setActiveSheet(s) { this.active = s; }, moveActiveSheet() {} };
  tabs.forEach(t => book.sheets.push(new Sheet(book, t)));
  const app = vm.createContext({
    SpreadsheetApp: { getActiveSpreadsheet: () => book, flush() {} },
    Utilities: { parseDate: s => s, formatDate: d => d },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../Code.gs'), 'utf8'), app);
  return { app, book };
};

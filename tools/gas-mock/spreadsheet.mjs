/**
 * In-memory SpreadsheetApp: spreadsheets, sheets and ranges with values, formulas, formats,
 * notes, data validation, named ranges, protections, charts, plus the Ui (menus, alerts,
 * prompts, sidebars, dialogs).
 *
 * Error messages match what Apps Script throws for the same mistakes, so a test failure reads
 * like the error a user would see.
 */

import { createFormulaEngine } from './formula.mjs';

export const isDate = v => Object.prototype.toString.call(v) === '[object Date]';

/** Resolve a scripted UI response: a value, an array consumed in order, or a function of the prompt. */
export function scriptedResponse(option, promptText, counters, key) {
  if (typeof option === 'function') return option(promptText);
  if (Array.isArray(option)) {
    const i = counters[key] ?? 0;
    counters[key] = i + 1;
    const picked = option[Math.min(i, option.length - 1)];
    return typeof picked === 'function' ? picked(promptText) : picked;
  }
  return option;
}

export function colToLetters(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function lettersToCol(s) {
  let n = 0;
  for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function parseA1(a1) {
  let ref = String(a1).trim();
  let sheetName = null;
  const bang = ref.lastIndexOf('!');
  if (bang >= 0) {
    sheetName = ref.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
    ref = ref.slice(bang + 1);
  }
  const cell = p => {
    const m = /^\$?([A-Za-z]{0,3})\$?(\d*)$/.exec(p.trim());
    if (!m || (!m[1] && !m[2])) return null;
    return { col: m[1] ? lettersToCol(m[1]) : null, row: m[2] ? Number(m[2]) : null };
  };
  const parts = ref.split(':');
  if (parts.length > 2) return null;
  const a = cell(parts[0]);
  const b = parts.length === 2 ? cell(parts[1]) : a;
  if (!a || !b) return null;
  if (parts.length === 1 && (a.row === null || a.col === null)) return null; // 'Q' or '5' alone is not a range
  return { sheetName, a, b };
}

const NUMERIC_RE = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;
const ISO_DATE_RE = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/;
const US_DATE_RE = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?$/;

function typeName(v) {
  if (v === null) return 'null';
  if (Array.isArray(v)) return Array.isArray(v[0]) ? 'Object[][]' : `${v.length && typeof v[0] === 'number' ? 'number' : 'String'}[]`;
  if (isDate(v)) return 'Date';
  return typeof v === 'object' ? 'Object' : typeof v === 'string' ? 'String' : typeof v;
}

export function createSpreadsheetService(env) {
  const { realm, typed, enumObject, state } = env;
  const SheetsError = msg => env.gasError(msg);
  const spreadsheets = new Map(); // id -> MockSpreadsheet
  let idSeq = 0;
  let activeSpreadsheet = null;

  // Apps Script hands out a new wrapper object on every call, so `sheetA === sheetB` is false even
  // for the same sheet; code must compare getSheetId(). The mock does the same.
  const wrap = (obj, iface) => {
    if (!obj) return null;
    const p = typed(iface, obj);
    unwrapMap.set(p, obj);
    return p;
  };
  const unwrapMap = new WeakMap();
  const unwrap = p => unwrapMap.get(p) ?? p;

  // ---------------- formulas ----------------
  const findSheet = (ref, ctx) => {
    if (ref && typeof ref === 'object') return ref;
    const ss = ctx.sheet._ss;
    const s = ss._sheets.find(x => x._name === ref);
    if (!s) throw '#REF!';
    return s;
  };
  const evaluateFormula = createFormulaEngine({
    readCell(sheetRef, a1, ctx) {
      const sheet = findSheet(sheetRef, ctx);
      const p = parseA1(a1);
      if (!p) throw '#REF!';
      return sheet._cellValue(p.a.row, p.a.col, ctx.stack);
    },
    readRange(sheetRef, a1, ctx) {
      const sheet = findSheet(sheetRef, ctx);
      const p = parseA1(a1);
      if (!p) throw '#REF!';
      const { lastRow, lastCol } = sheet._contentExtent();
      const r1 = p.a.row ?? 1;
      const c1 = p.a.col ?? 1;
      const r2 = Math.min(p.b.row ?? lastRow, Math.max(lastRow, p.a.row ?? 1));
      const c2 = Math.min(p.b.col ?? lastCol, Math.max(lastCol, p.a.col ?? 1));
      const rows = [];
      for (let r = r1; r <= r2; r++) {
        const row = [];
        for (let c = c1; c <= c2; c++) row.push(sheet._cellValue(r, c, ctx.stack));
        rows.push(row);
      }
      return rows;
    },
    now: () => new Date(),
    today: () => {
      const p = env.formatDate(new Date(), env.timeZone, 'yyyy-M-d').split('-').map(Number);
      return localDate(p[0], p[1], p[2]);
    },
  });
  env.evaluateFormula = (formula, sheet, r, c) => evaluateFormula(formula, { sheet, stack: new Set([sheet._key(r, c) + sheet._name]) });

  // ---------------- value conversion ----------------

  const localDate = (y, m, d, h = 0, mi = 0, s = 0) => env.zonedDate(y, m, d, h, mi, s);

  function coerceIn(v) {
    if (v === undefined || v === null) return '';
    if (isDate(v)) return new Date(v.getTime());
    if (typeof v === 'number' || typeof v === 'boolean') return v;
    if (typeof v === 'string') {
      if (v.startsWith("'")) return { __text: v.slice(1) };
      const t = v.trim();
      if (t !== '' && t === v && NUMERIC_RE.test(t)) return Number(t);
      if (/^(true|false)$/i.test(t) && t === v) return t.toLowerCase() === 'true';
      const pct = /^([+-]?\d+(?:\.\d+)?)%$/.exec(t);
      if (pct && t === v) return Number(pct[1]) / 100;
      const validDate = (y, mo, d, h = 0, mi = 0, sec = 0) =>
        mo >= 1 && mo <= 12 && d >= 1 && d <= new Date(Date.UTC(y, mo, 0)).getUTCDate() && h <= 23 && mi <= 59 && sec <= 59;
      let m = ISO_DATE_RE.exec(t);
      if (m && t === v && validDate(+m[1], +m[2], +m[3], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0))) return localDate(+m[1], +m[2], +m[3], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0));
      m = US_DATE_RE.exec(t);
      if (m && t === v && validDate(+m[3], +m[1], +m[2], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0))) return localDate(+m[3], +m[1], +m[2], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0));
      return v;
    }
    if (Array.isArray(v)) throw SheetsError(`The parameters (${typeName(v)}) don't match the method signature for SpreadsheetApp.Range.setValue.`);
    return String(v);
  }
  const plainValue = v => (v && typeof v === 'object' && '__text' in v ? v.__text : v);
  const outValue = v => {
    v = plainValue(v);
    if (isDate(v)) return new realm.Date(v.getTime());
    return v;
  };

  function displayValue(v, fmt) {
    v = plainValue(v);
    if (v === '' || v === null || v === undefined) return '';
    if (isDate(v)) {
      const hasTime = env.formatDate(v, env.timeZone, 'HH:mm:ss') !== '00:00:00';
      const pattern = fmt ? sheetsFormatToJava(fmt) : hasTime ? 'M/d/yyyy H:mm:ss' : 'M/d/yyyy';
      try {
        return env.formatDate(v, env.timeZone, pattern);
      } catch {
        return env.formatDate(v, env.timeZone, 'M/d/yyyy');
      }
    }
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') {
      if (fmt) {
        const decimals = (/\.(0+)/.exec(fmt)?.[1] ?? '').length;
        if (fmt.includes('%')) return `${(v * 100).toFixed(decimals)}%`;
        const grouped = fmt.includes(',');
        let s = decimals || /0/.test(fmt) ? v.toFixed(decimals) : String(v);
        if (grouped) {
          const [i, d] = s.split('.');
          s = i.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (d ? `.${d}` : '');
        }
        const cur = /[$€£¥₦]/.exec(fmt)?.[0];
        if (cur) s = s.startsWith('-') ? `-${cur}${s.slice(1)}` : `${cur}${s}`;
        return s;
      }
      return String(v);
    }
    return String(v);
  }

  function sheetsFormatToJava(fmt) {
    // Sheets date format (yyyy-mm-dd hh:mm:ss) -> Java SimpleDateFormat. "m" after an hour or
    // before seconds means minutes; elsewhere it means month.
    const hasAmPm = /AM\/PM|am\/pm|A\/P/i.test(fmt);
    return fmt
      .replace(/"([^"]*)"/g, "'$1'")
      .replace(/AM\/PM|am\/pm/g, 'a')
      .replace(/dddd/g, 'EEEE')
      .replace(/ddd/g, 'EEE')
      .replace(/(h+)(:)(m+)/gi, (_, h, c, m) => `${hasAmPm ? h.toLowerCase() : h.replace(/h/gi, 'H')}${c}${'\u0001'.repeat(m.length)}`)
      .replace(/(m+)(:)(s+)/g, (_, m, c, sec) => `${'\u0001'.repeat(m.length)}${c}${sec}`)
      .replace(/(y+|d+|E+|'[^']*')|m+/g, (tok, keep) => (keep ? tok : tok.replace(/m/g, 'M')))
      .replace(/\u0001/g, 'm');
  }

  // ---------------- Spreadsheet ----------------

  class MockSpreadsheet {
    constructor({ id, name, timeZone, locale }) {
      this._id = id;
      this._name = name;
      this._tz = timeZone ?? env.timeZone;
      this._locale = locale ?? 'en_US';
      this._sheets = [];
      this._named = new Map();
      this._activeSheet = null;
      this._sheetSeq = 0;
      this._editors = [];
      this._viewers = [];
    }
    _sheetObj(s) {
      return unwrap(s);
    }
    getId() {
      return this._id;
    }
    getUrl() {
      return `https://docs.google.com/spreadsheets/d/${this._id}/edit`;
    }
    getName() {
      return this._name;
    }
    rename(n) {
      this._name = String(n);
    }
    getSheets() {
      return realm.Array.from(this._sheets.map(s => wrap(s, 'Spreadsheet.Sheet')));
    }
    getNumSheets() {
      return this._sheets.length;
    }
    getSheetByName(name) {
      const s = this._sheets.find(x => x._name === String(name));
      return s ? wrap(s, 'Spreadsheet.Sheet') : null;
    }
    getSheetById(id) {
      const s = this._sheets.find(x => x._sheetId === Number(id));
      return s ? wrap(s, 'Spreadsheet.Sheet') : null;
    }
    insertSheet(...args) {
      let name = null;
      let index = null;
      for (const a of args) {
        if (typeof a === 'string') name = a;
        else if (typeof a === 'number') index = a;
      }
      if (name !== null && this._sheets.some(s => s._name === name)) {
        throw SheetsError(`A sheet with the name "${name}" already exists. Please enter another name.`);
      }
      if (name === null) {
        let n = this._sheets.length + 1;
        while (this._sheets.some(s => s._name === `Sheet${n}`)) n++;
        name = `Sheet${n}`;
      }
      if (name.trim() === '') throw SheetsError('Invalid argument: sheetName');
      const sheet = new MockSheet(this, name);
      if (index === null || index > this._sheets.length) this._sheets.push(sheet);
      else this._sheets.splice(Math.max(0, index), 0, sheet);
      this._activeSheet = sheet;
      return wrap(sheet, 'Spreadsheet.Sheet');
    }
    deleteSheet(s) {
      const sheet = unwrap(s);
      if (this._sheets.length <= 1) throw SheetsError("You can't remove all the sheets in a document.");
      this._sheets = this._sheets.filter(x => x !== sheet);
      if (this._activeSheet === sheet) this._activeSheet = this._sheets[0];
    }
    deleteActiveSheet() {
      this.deleteSheet(this._activeSheet);
      return wrap(this._activeSheet, 'Spreadsheet.Sheet');
    }
    duplicateActiveSheet() {
      const copy = this._activeSheet._clone(this, `Copy of ${this._activeSheet._name}`);
      this._sheets.splice(this._sheets.indexOf(this._activeSheet) + 1, 0, copy);
      this._activeSheet = copy;
      return wrap(copy, 'Spreadsheet.Sheet');
    }
    moveActiveSheet(pos) {
      const s = this._activeSheet;
      this._sheets = this._sheets.filter(x => x !== s);
      this._sheets.splice(Math.max(0, pos - 1), 0, s);
    }
    getActiveSheet() {
      return wrap(this._activeSheet, 'Spreadsheet.Sheet');
    }
    setActiveSheet(s) {
      this._activeSheet = unwrap(s);
      return s;
    }
    getActiveRange() {
      return this._activeSheet._getActiveRange();
    }
    getActiveRangeList() {
      const r = this.getActiveRange();
      return typed('Spreadsheet.RangeList', { getRanges: () => realm.Array.from([r]) });
    }
    getActiveCell() {
      const r = unwrap(this.getActiveRange());
      return wrap(new MockRange(r._sheet, r._row, r._col, 1, 1), 'Spreadsheet.Range');
    }
    getCurrentCell() {
      return this.getActiveCell();
    }
    getSelection() {
      return typed('Spreadsheet.Selection', {
        getActiveRange: () => this.getActiveRange(),
        getActiveSheet: () => this.getActiveSheet(),
        getCurrentCell: () => this.getActiveCell(),
        getActiveRangeList: () => this.getActiveRangeList(),
      });
    }
    setActiveRange(range) {
      const r = unwrap(range);
      this._activeSheet = r._sheet;
      r._sheet._active = { row: r._row, col: r._col, numRows: r._numRows, numCols: r._numCols };
      return range;
    }
    setActiveSelection(rangeOrA1) {
      const range = typeof rangeOrA1 === 'string' ? this.getRange(rangeOrA1) : rangeOrA1;
      return this.setActiveRange(range);
    }
    setCurrentCell(cell) {
      return this.setActiveRange(cell);
    }
    getRange(a1) {
      const p = parseA1(a1);
      if (!p) throw SheetsError('Range not found');
      const sheet = p.sheetName ? this._sheets.find(s => s._name === p.sheetName) : this._activeSheet;
      if (!sheet) throw SheetsError('Range not found');
      return sheet._rangeFromParsed(p, a1);
    }
    getRangeList(a1s) {
      const ranges = a1s.map(a => this.getRange(a));
      return typed('Spreadsheet.RangeList', { getRanges: () => realm.Array.from(ranges) });
    }
    getRangeByName(name) {
      const n = this._named.get(String(name));
      return n ? wrap(new MockRange(n.sheet, n.row, n.col, n.numRows, n.numCols), 'Spreadsheet.Range') : null;
    }
    setNamedRange(name, range) {
      const r = unwrap(range);
      this._named.set(String(name), { sheet: r._sheet, row: r._row, col: r._col, numRows: r._numRows, numCols: r._numCols });
    }
    removeNamedRange(name) {
      this._named.delete(String(name));
    }
    getNamedRanges() {
      return realm.Array.from([...this._named.keys()].map(name => namedRange(this, name)));
    }
    getSpreadsheetTimeZone() {
      return this._tz;
    }
    setSpreadsheetTimeZone(tz) {
      this._tz = String(tz);
    }
    getSpreadsheetLocale() {
      return this._locale;
    }
    setSpreadsheetLocale(l) {
      this._locale = String(l);
    }
    toast(msg, title = '', timeoutSeconds = 5) {
      state.toasts.push({ message: String(msg), title: String(title ?? ''), timeoutSeconds });
    }
    getOwner() {
      return env.makeUser(env.user.email);
    }
    getEditors() {
      return realm.Array.from([env.user.email, ...this._editors].map(e => env.makeUser(e)));
    }
    getViewers() {
      return realm.Array.from(this._viewers.map(e => env.makeUser(e)));
    }
    addEditor(e) {
      this._editors.push(typeof e === 'string' ? e : e.getEmail());
      state.sharing.push({ spreadsheet: this._id, role: 'editor', user: String(e) });
      return wrap(this, 'Spreadsheet.Spreadsheet');
    }
    addEditors(list) {
      list.forEach(e => this.addEditor(e));
      return wrap(this, 'Spreadsheet.Spreadsheet');
    }
    addViewer(e) {
      this._viewers.push(typeof e === 'string' ? e : e.getEmail());
      state.sharing.push({ spreadsheet: this._id, role: 'viewer', user: String(e) });
      return wrap(this, 'Spreadsheet.Spreadsheet');
    }
    addViewers(list) {
      list.forEach(e => this.addViewer(e));
      return wrap(this, 'Spreadsheet.Spreadsheet');
    }
    removeEditor(e) {
      const email = typeof e === 'string' ? e : e.getEmail();
      this._editors = this._editors.filter(x => x !== email);
      return wrap(this, 'Spreadsheet.Spreadsheet');
    }
    removeViewer(e) {
      const email = typeof e === 'string' ? e : e.getEmail();
      this._viewers = this._viewers.filter(x => x !== email);
      return wrap(this, 'Spreadsheet.Spreadsheet');
    }
    getLastRow() {
      return this._activeSheet.getLastRow();
    }
    getLastColumn() {
      return this._activeSheet.getLastColumn();
    }
    getDataRange() {
      return this._activeSheet.getDataRange();
    }
    appendRow(row) {
      this._activeSheet.appendRow(row);
      return wrap(this._activeSheet, 'Spreadsheet.Sheet');
    }
    getSheetValues(r, c, nr, nc) {
      return this._activeSheet.getSheetValues(r, c, nr, nc);
    }
    insertRowAfter(r) {
      return this._activeSheet.insertRowAfter(r);
    }
    insertRowBefore(r) {
      return this._activeSheet.insertRowBefore(r);
    }
    deleteRow(r) {
      return this._activeSheet.deleteRow(r);
    }
    getFrozenRows() {
      return this._activeSheet.getFrozenRows();
    }
    setFrozenRows(n) {
      this._activeSheet.setFrozenRows(n);
    }
    getProtections(type) {
      return realm.Array.from(this._sheets.flatMap(s => s._protections.filter(p => !type || String(p._type) === String(type)).map(p => p._proxy)));
    }
    copy(name) {
      const ss = createSpreadsheetObj(name);
      ss._sheets = this._sheets.map(s => s._clone(ss, s._name));
      ss._activeSheet = ss._sheets[0];
      return wrap(ss, 'Spreadsheet.Spreadsheet');
    }
    getFormUrl() {
      return null;
    }
    getBlob() {
      return env.newBlob('', 'application/pdf', `${this._name}.pdf`);
    }
    getAs(contentType) {
      return env.newBlob('', String(contentType), `${this._name}`);
    }
    addMenu(name, entries) {
      state.menus.push({ caption: name, isAddon: false, legacy: true, items: (entries ?? []).map(e => (e ? { caption: e.name, functionName: e.functionName } : { separator: true })) });
    }
    removeMenu() {}
    updateMenu(name, entries) {
      this.addMenu(name, entries);
    }
  }

  function namedRange(ss, name) {
    return typed('Spreadsheet.NamedRange', {
      getName: () => name,
      getRange: () => ss.getRangeByName(name),
      remove: () => ss._named.delete(name),
      setName: n => {
        const v = ss._named.get(name);
        ss._named.delete(name);
        ss._named.set(String(n), v);
        name = String(n);
      },
      setRange: r => ss.setNamedRange(name, r),
    });
  }

  function createSpreadsheetObj(name, opts = {}) {
    idSeq += 1;
    const id = opts.id ?? `mock-spreadsheet-${idSeq}`;
    const ss = new MockSpreadsheet({ id, name: name ?? 'Untitled spreadsheet', timeZone: opts.timeZone });
    spreadsheets.set(id, ss);
    env.registerDriveFile?.({ id, name: ss._name, mimeType: 'application/vnd.google-apps.spreadsheet', url: ss.getUrl() });
    return ss;
  }

  // ---------------- Sheet ----------------

  class MockSheet {
    constructor(ss, name, { rows = 1000, cols = 26 } = {}) {
      this._ss = ss;
      this._name = name;
      ss._sheetSeq += 1;
      this._sheetId = ss._sheetSeq === 1 ? 0 : 100000 + ss._sheetSeq;
      this._values = new Map();
      this._formulas = new Map();
      this._formats = new Map();
      this._maxRows = rows;
      this._maxCols = cols;
      this._frozenRows = 0;
      this._frozenCols = 0;
      this._hidden = false;
      this._tabColor = null;
      this._colWidths = new Map();
      this._rowHeights = new Map();
      this._hiddenCols = new Set();
      this._hiddenRows = new Set();
      this._charts = [];
      this._cfRules = [];
      this._protections = [];
      this._filter = null;
      this._active = null;
      this._images = [];
    }
    _key(r, c) {
      return r * 100000 + c;
    }
    /** Stored value of a cell, evaluating its formula if it has one (host-realm value). */
    _cellValue(r, c, stack = new Set()) {
      const k = this._key(r, c);
      const f = this._formulas.get(k);
      if (f === undefined) {
        const v = this._values.get(k);
        return v === undefined ? '' : plainValue(v);
      }
      const id = k + this._name;
      if (stack.has(id)) return '#REF!';
      const next = new Set(stack);
      next.add(id);
      return evaluateFormula(f, { sheet: this, stack: next });
    }
    _clone(ss, name) {
      const s = new MockSheet(ss, name, { rows: this._maxRows, cols: this._maxCols });
      s._values = new Map(this._values);
      s._formulas = new Map(this._formulas);
      s._formats = new Map([...this._formats].map(([k, v]) => [k, { ...v }]));
      s._frozenRows = this._frozenRows;
      s._frozenCols = this._frozenCols;
      return s;
    }
    _fmt(r, c, create = false) {
      const k = this._key(r, c);
      let f = this._formats.get(k);
      if (!f && create) {
        f = {};
        this._formats.set(k, f);
      }
      return f;
    }
    _getActiveRange() {
      const a = this._active ?? { row: 1, col: 1, numRows: 1, numCols: 1 };
      return wrap(new MockRange(this, a.row, a.col, a.numRows, a.numCols), 'Spreadsheet.Range');
    }
    _rangeFromParsed(p, a1) {
      const { a, b } = p;
      const r1 = a.row ?? 1;
      const c1 = a.col ?? 1;
      const r2 = b.row ?? this._maxRows;
      const c2 = b.col ?? this._maxCols;
      if (a.row === null && b.row !== null && a.col !== null) throw SheetsError('Range not found');
      const row = Math.min(r1, r2);
      const col = Math.min(c1, c2);
      const range = new MockRange(this, row, col, Math.abs(r2 - r1) + 1, Math.abs(c2 - c1) + 1);
      range._a1 = a1;
      if (range.getLastRow() > this._maxRows || range.getLastColumn() > this._maxCols) {
        throw SheetsError('The coordinates of the range are outside the dimensions of the sheet.');
      }
      return wrap(range, 'Spreadsheet.Range');
    }
    _grow(row, col) {
      if (row > this._maxRows) this._maxRows = row;
      if (col > this._maxCols) this._maxCols = col;
    }
    _shift(dim, at, delta) {
      // dim: 'row' | 'col'; move cells at index >= at by delta (delete when they fall below at)
      for (const map of [this._values, this._formulas, this._formats]) {
        const entries = [...map.entries()];
        map.clear();
        for (const [k, v] of entries) {
          let r = Math.floor(k / 100000);
          let c = k % 100000;
          const idx = dim === 'row' ? r : c;
          if (delta < 0 && idx >= at && idx < at - delta) continue; // deleted
          if (idx >= at) {
            if (dim === 'row') r += delta;
            else c += delta;
          }
          map.set(this._key(r, c), v);
        }
      }
    }
    getName() {
      return this._name;
    }
    getSheetName() {
      return this._name;
    }
    setName(n) {
      n = String(n);
      if (this._ss._sheets.some(s => s !== this && s._name === n)) throw SheetsError(`A sheet with the name "${n}" already exists. Please enter another name.`);
      if (!n.trim()) throw SheetsError('Invalid argument: name');
      this._name = n;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    getSheetId() {
      return this._sheetId;
    }
    getIndex() {
      return this._ss._sheets.indexOf(this) + 1;
    }
    getParent() {
      return wrap(this._ss, 'Spreadsheet.Spreadsheet');
    }
    getType() {
      return enumObject('Spreadsheet.SheetType').GRID;
    }
    getRange(...args) {
      if (args.length === 1 && typeof args[0] === 'string') {
        const p = parseA1(args[0]);
        if (!p) throw SheetsError('Range not found');
        if (p.sheetName && p.sheetName !== this._name) {
          const other = this._ss._sheets.find(s => s._name === p.sheetName);
          if (!other) throw SheetsError('Range not found');
          return other._rangeFromParsed(p, args[0]);
        }
        return this._rangeFromParsed(p, args[0]);
      }
      const bad = args.length === 0 || args.length > 4 || args.some(a => typeof a !== 'number' || !Number.isFinite(a));
      if (bad) {
        const types = args.map(a => (a === null ? 'null' : a === undefined ? 'null' : typeof a === 'number' ? 'number' : typeName(a))).join(',');
        throw SheetsError(`The parameters (${types}) don't match the method signature for SpreadsheetApp.Sheet.getRange.`);
      }
      const [row, col, numRows = 1, numCols = 1] = args.map(Math.trunc);
      if (row < 1) throw SheetsError('The starting row of the range is too small.');
      if (col < 1) throw SheetsError('The starting column of the range is too small.');
      if (numRows < 1) throw SheetsError('The number of rows in the range must be at least 1.');
      if (numCols < 1) throw SheetsError('The number of columns in the range must be at least 1.');
      if (row + numRows - 1 > this._maxRows || col + numCols - 1 > this._maxCols) {
        throw SheetsError('The coordinates of the range are outside the dimensions of the sheet.');
      }
      return wrap(new MockRange(this, row, col, numRows, numCols), 'Spreadsheet.Range');
    }
    getRangeList(a1s) {
      const ranges = a1s.map(a => this.getRange(a));
      return typed('Spreadsheet.RangeList', {
        getRanges: () => realm.Array.from(ranges),
        setValue: v => (ranges.forEach(r => r.setValue(v)), undefined),
        clear: () => ranges.forEach(r => r.clear()),
        clearContent: () => ranges.forEach(r => r.clearContent()),
        setBackground: c => ranges.forEach(r => r.setBackground(c)),
        setFontWeight: w => ranges.forEach(r => r.setFontWeight(w)),
      });
    }
    _contentExtent() {
      let lastRow = 0;
      let lastCol = 0;
      for (const map of [this._values, this._formulas]) {
        for (const [k, v] of map) {
          if (v === '' || v === null || v === undefined) continue;
          const r = Math.floor(k / 100000);
          const c = k % 100000;
          if (r > lastRow) lastRow = r;
          if (c > lastCol) lastCol = c;
        }
      }
      return { lastRow, lastCol };
    }
    getLastRow() {
      return this._contentExtent().lastRow;
    }
    getLastColumn() {
      return this._contentExtent().lastCol;
    }
    getMaxRows() {
      return this._maxRows;
    }
    getMaxColumns() {
      return this._maxCols;
    }
    getDataRange() {
      const { lastRow, lastCol } = this._contentExtent();
      return wrap(new MockRange(this, 1, 1, Math.max(1, lastRow), Math.max(1, lastCol)), 'Spreadsheet.Range');
    }
    getSheetValues(r, c, nr, nc) {
      const { lastRow, lastCol } = this._contentExtent();
      if (nr === -1) nr = lastRow - r + 1;
      if (nc === -1) nc = lastCol - c + 1;
      return this.getRange(r, c, nr, nc).getValues();
    }
    appendRow(row) {
      if (!Array.isArray(row)) throw SheetsError(`The parameters (${typeName(row)}) don't match the method signature for SpreadsheetApp.Sheet.appendRow.`);
      if (row.length === 0) throw SheetsError('The number of columns in the range must be at least 1.');
      const r = this.getLastRow() + 1;
      this._grow(r, row.length);
      unwrap(this.getRange(r, 1, 1, row.length)).setValues([Array.from(row)]);
      return wrap(this, 'Spreadsheet.Sheet');
    }
    insertRowBefore(r) {
      return this.insertRowsBefore(r, 1);
    }
    insertRowAfter(r) {
      return this.insertRowsAfter(r, 1);
    }
    insertRows(r, n = 1) {
      this.insertRowsBefore(r, n);
    }
    insertRowsBefore(r, n) {
      this._checkIndex(r, 'row');
      this._shift('row', r, n);
      this._maxRows += n;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    insertRowsAfter(r, n) {
      this._checkIndex(r, 'row');
      this._shift('row', r + 1, n);
      this._maxRows += n;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    deleteRow(r) {
      return this.deleteRows(r, 1);
    }
    deleteRows(r, n = 1) {
      if (r < 1 || r + n - 1 > this._maxRows) throw SheetsError('Those rows are out of bounds.');
      if (this._maxRows - n < 1) throw SheetsError('Sorry, it is not possible to delete all non-frozen rows.');
      this._shift('row', r, -n);
      this._maxRows -= n;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    insertColumnBefore(c) {
      return this.insertColumnsBefore(c, 1);
    }
    insertColumnAfter(c) {
      return this.insertColumnsAfter(c, 1);
    }
    insertColumns(c, n = 1) {
      this.insertColumnsBefore(c, n);
    }
    insertColumnsBefore(c, n) {
      this._checkIndex(c, 'col');
      this._shift('col', c, n);
      this._maxCols += n;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    insertColumnsAfter(c, n) {
      this._checkIndex(c, 'col');
      this._shift('col', c + 1, n);
      this._maxCols += n;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    deleteColumn(c) {
      return this.deleteColumns(c, 1);
    }
    deleteColumns(c, n = 1) {
      if (c < 1 || c + n - 1 > this._maxCols) throw SheetsError('Those columns are out of bounds.');
      if (this._maxCols - n < 1) throw SheetsError('Sorry, it is not possible to delete all non-frozen columns.');
      this._shift('col', c, -n);
      this._maxCols -= n;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    _checkIndex(i, dim) {
      if (typeof i !== 'number' || !Number.isFinite(i) || i < 1) {
        throw SheetsError(`The parameters (${typeName(i)}) don't match the method signature for SpreadsheetApp.Sheet.insert${dim === 'row' ? 'Rows' : 'Columns'}Before.`);
      }
    }
    clear(options) {
      if (!options || options.contentsOnly || (!options.formatOnly && !options.contentsOnly)) {
        if (!options?.formatOnly) {
          this._values.clear();
          this._formulas.clear();
        }
      }
      if (!options || options.formatOnly || (!options.contentsOnly && !options.formatOnly)) {
        if (!options?.contentsOnly) this._formats.clear();
      }
      return wrap(this, 'Spreadsheet.Sheet');
    }
    clearContents() {
      this._values.clear();
      this._formulas.clear();
      return wrap(this, 'Spreadsheet.Sheet');
    }
    clearFormats() {
      this._formats.clear();
      return wrap(this, 'Spreadsheet.Sheet');
    }
    clearNotes() {
      for (const f of this._formats.values()) delete f.note;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    clearConditionalFormatRules() {
      this._cfRules = [];
    }
    setFrozenRows(n) {
      this._frozenRows = n;
    }
    getFrozenRows() {
      return this._frozenRows;
    }
    setFrozenColumns(n) {
      this._frozenCols = n;
    }
    getFrozenColumns() {
      return this._frozenCols;
    }
    hideSheet() {
      if (this._ss._sheets.filter(s => !s._hidden && s !== this).length === 0) throw SheetsError("You can't hide all the sheets in a document.");
      this._hidden = true;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    showSheet() {
      this._hidden = false;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    isSheetHidden() {
      return this._hidden;
    }
    setTabColor(c) {
      this._tabColor = c;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    getTabColor() {
      return this._tabColor;
    }
    activate() {
      this._ss._activeSheet = this;
      return wrap(this, 'Spreadsheet.Sheet');
    }
    autoResizeColumn() {
      return wrap(this, 'Spreadsheet.Sheet');
    }
    autoResizeColumns() {
      return wrap(this, 'Spreadsheet.Sheet');
    }
    autoResizeRows() {
      return wrap(this, 'Spreadsheet.Sheet');
    }
    setColumnWidth(c, w) {
      if (typeof w !== 'number' || !Number.isFinite(w)) throw SheetsError(`The parameters (number,${typeName(w)}) don't match the method signature for SpreadsheetApp.Sheet.setColumnWidth.`);
      this._colWidths.set(c, w);
      return wrap(this, 'Spreadsheet.Sheet');
    }
    setColumnWidths(c, n, w) {
      for (let i = 0; i < n; i++) this._colWidths.set(c + i, w);
      return wrap(this, 'Spreadsheet.Sheet');
    }
    getColumnWidth(c) {
      return this._colWidths.get(c) ?? 100;
    }
    setRowHeight(r, h) {
      if (typeof h !== 'number' || !Number.isFinite(h)) throw SheetsError(`The parameters (number,${typeName(h)}) don't match the method signature for SpreadsheetApp.Sheet.setRowHeight.`);
      this._rowHeights.set(r, h);
      return wrap(this, 'Spreadsheet.Sheet');
    }
    setRowHeights(r, n, h) {
      for (let i = 0; i < n; i++) this._rowHeights.set(r + i, h);
      return wrap(this, 'Spreadsheet.Sheet');
    }
    getRowHeight(r) {
      return this._rowHeights.get(r) ?? 21;
    }
    hideColumns(c, n = 1) {
      if (typeof c === 'object') {
        const r = unwrap(c);
        for (let i = 0; i < r._numCols; i++) this._hiddenCols.add(r._col + i);
        return;
      }
      for (let i = 0; i < n; i++) this._hiddenCols.add(c + i);
    }
    showColumns(c, n = 1) {
      for (let i = 0; i < n; i++) this._hiddenCols.delete(c + i);
    }
    hideRows(r, n = 1) {
      if (typeof r === 'object') {
        const rr = unwrap(r);
        for (let i = 0; i < rr._numRows; i++) this._hiddenRows.add(rr._row + i);
        return;
      }
      for (let i = 0; i < n; i++) this._hiddenRows.add(r + i);
    }
    showRows(r, n = 1) {
      for (let i = 0; i < n; i++) this._hiddenRows.delete(r + i);
    }
    hideColumn(range) {
      this.hideColumns(range);
    }
    hideRow(range) {
      this.hideRows(range);
    }
    isColumnHiddenByUser(c) {
      return this._hiddenCols.has(c);
    }
    isRowHiddenByUser(r) {
      return this._hiddenRows.has(r);
    }
    isRowHiddenByFilter() {
      return false;
    }
    newChart() {
      const sheet = this;
      const opts = { ranges: [], options: {}, position: null, type: null };
      const builder = typed('Spreadsheet.EmbeddedChartBuilder', {
        addRange(r) {
          opts.ranges.push(r);
          return builder;
        },
        setOption(k, v) {
          opts.options[k] = v;
          return builder;
        },
        setPosition(row, col, ox, oy) {
          opts.position = { row, col, ox, oy };
          return builder;
        },
        setChartType(t) {
          opts.type = String(t);
          return builder;
        },
        build() {
          return makeChart(sheet, opts);
        },
      });
      return builder;
    }
    insertChart(chart) {
      this._charts.push(chart);
    }
    removeChart(chart) {
      this._charts = this._charts.filter(c => c !== chart);
    }
    updateChart(chart) {
      const i = this._charts.findIndex(c => c.getChartId?.() === chart.getChartId?.());
      if (i >= 0) this._charts[i] = chart;
    }
    getCharts() {
      return realm.Array.from(this._charts);
    }
    getConditionalFormatRules() {
      return realm.Array.from(this._cfRules);
    }
    setConditionalFormatRules(rules) {
      if (!Array.isArray(rules)) throw SheetsError(`The parameters (${typeName(rules)}) don't match the method signature for SpreadsheetApp.Sheet.setConditionalFormatRules.`);
      this._cfRules = Array.from(rules);
    }
    protect() {
      return makeProtection(this, null, 'SHEET');
    }
    getProtections(type) {
      return realm.Array.from(this._protections.filter(p => !type || String(p._type) === String(type)).map(p => p._proxy));
    }
    getFilter() {
      return this._filter;
    }
    sort(columnPosition, ascending = true) {
      const start = this._frozenRows + 1;
      const { lastRow, lastCol } = this._contentExtent();
      if (lastRow < start) return wrap(this, 'Spreadsheet.Sheet');
      unwrap(this.getRange(start, 1, lastRow - start + 1, Math.max(lastCol, columnPosition))).sort({ column: columnPosition, ascending });
      return wrap(this, 'Spreadsheet.Sheet');
    }
    getNamedRanges() {
      return realm.Array.from([...this._ss._named.entries()].filter(([, v]) => v.sheet === this).map(([name]) => namedRange(this._ss, name)));
    }
    copyTo(target) {
      const ss = unwrap(target);
      let name = `Copy of ${this._name}`;
      let i = 2;
      while (ss._sheets.some(s => s._name === name)) name = `Copy of ${this._name} ${i++}`;
      const copy = this._clone(ss, name);
      ss._sheets.push(copy);
      return wrap(copy, 'Spreadsheet.Sheet');
    }
    getActiveRange() {
      return this._getActiveRange();
    }
    getActiveCell() {
      const r = unwrap(this._getActiveRange());
      return wrap(new MockRange(this, r._row, r._col, 1, 1), 'Spreadsheet.Range');
    }
    setActiveRange(range) {
      return this._ss.setActiveRange(range);
    }
    setActiveSelection(rangeOrA1) {
      const range = typeof rangeOrA1 === 'string' ? this.getRange(rangeOrA1) : rangeOrA1;
      return this._ss.setActiveRange(range);
    }
    setCurrentCell(cell) {
      return this._ss.setActiveRange(cell);
    }
    getSelection() {
      return this._ss.getSelection();
    }
    getImages() {
      return realm.Array.from(this._images);
    }
    insertImage(blobOrUrl, column, row) {
      const img = typed('Spreadsheet.OverGridImage', { getAnchorCell: () => this.getRange(row, column), remove: () => (this._images = this._images.filter(i => i !== img)) });
      this._images.push(img);
      state.images.push({ sheet: this._name, column, row, source: typeof blobOrUrl === 'string' ? blobOrUrl : 'blob' });
      return img;
    }
    getBandings() {
      return new realm.Array();
    }
    getDeveloperMetadata() {
      return new realm.Array();
    }
    getDataSourceTables() {
      return new realm.Array();
    }
  }

  function makeChart(sheet, opts) {
    const id = `chart-${state.charts.length + 1}`;
    state.charts.push({ sheet: sheet._name, ...opts, id });
    const chart = typed('Spreadsheet.EmbeddedChart', {
      getChartId: () => id,
      getId: () => id,
      getOptions: () => typed('Spreadsheet.ChartOptions', { get: k => opts.options[k] ?? null }),
      getRanges: () => realm.Array.from(opts.ranges),
      modify: () => sheet.newChart(),
      getContainerInfo: () => typed('Spreadsheet.ContainerInfo', {
        getAnchorRow: () => opts.position?.row ?? 1,
        getAnchorColumn: () => opts.position?.col ?? 1,
      }),
    });
    return chart;
  }

  function makeProtection(sheet, range, type) {
    const p = {
      _type: type,
      _description: '',
      _warningOnly: false,
      _editors: [env.user.email],
      _unprotected: [],
    };
    p._proxy = typed('Spreadsheet.Protection', {
      setDescription: d => ((p._description = String(d)), p._proxy),
      getDescription: () => p._description,
      setWarningOnly: w => ((p._warningOnly = !!w), p._proxy),
      isWarningOnly: () => p._warningOnly,
      addEditor: e => (p._editors.push(String(e?.getEmail?.() ?? e)), p._proxy),
      addEditors: list => (list.forEach(e => p._editors.push(String(e?.getEmail?.() ?? e))), p._proxy),
      removeEditor: e => ((p._editors = p._editors.filter(x => x !== String(e?.getEmail?.() ?? e))), p._proxy),
      removeEditors: list => {
        const set = new Set(list.map(e => String(e?.getEmail?.() ?? e)));
        p._editors = p._editors.filter(x => !set.has(x));
        return p._proxy;
      },
      getEditors: () => realm.Array.from(p._editors.map(e => env.makeUser(e))),
      canEdit: () => true,
      canDomainEdit: () => false,
      setDomainEdit: () => p._proxy,
      remove: () => {
        sheet._protections = sheet._protections.filter(x => x !== p);
      },
      getRange: () => (range ? wrap(range, 'Spreadsheet.Range') : sheet.getDataRange()),
      getProtectionType: () => enumObject('Spreadsheet.ProtectionType')[type],
      setUnprotectedRanges: ranges => ((p._unprotected = Array.from(ranges)), p._proxy),
      getUnprotectedRanges: () => realm.Array.from(p._unprotected),
      setRange: r => ((range = unwrap(r)), p._proxy),
      setNamedRange: () => p._proxy,
    });
    sheet._protections.push(p);
    return p._proxy;
  }

  // ---------------- Range ----------------

  class MockRange {
    constructor(sheet, row, col, numRows, numCols) {
      this._sheet = sheet;
      this._row = row;
      this._col = col;
      this._numRows = numRows;
      this._numCols = numCols;
    }
    _self() {
      return wrap(this, 'Spreadsheet.Range');
    }
    _each(fn) {
      for (let i = 0; i < this._numRows; i++) for (let j = 0; j < this._numCols; j++) fn(this._row + i, this._col + j, i, j);
    }
    _grid(fn) {
      const rows = [];
      for (let i = 0; i < this._numRows; i++) {
        const row = [];
        for (let j = 0; j < this._numCols; j++) row.push(fn(this._row + i, this._col + j));
        rows.push(realm.Array.from(row));
      }
      return realm.Array.from(rows);
    }
    _checkGrid(values, method) {
      if (!Array.isArray(values) || values.some(r => !Array.isArray(r))) {
        throw SheetsError(`The parameters (${typeName(values)}) don't match the method signature for SpreadsheetApp.Range.${method}.`);
      }
      if (values.length !== this._numRows) {
        throw SheetsError(`The number of rows in the data does not match the number of rows in the range. The data has ${values.length} but the range has ${this._numRows}.`);
      }
      for (const r of values) {
        if (r.length !== this._numCols) {
          throw SheetsError(`The number of columns in the data does not match the number of columns in the range. The data has ${r.length} but the range has ${this._numCols}.`);
        }
      }
    }
    _setFmt(key, grid, single) {
      this._each((r, c, i, j) => {
        this._sheet._fmt(r, c, true)[key] = grid ? grid[i][j] : single;
      });
      return this._self();
    }
    _getFmt(key, dflt) {
      return this._grid((r, c) => this._sheet._fmt(r, c)?.[key] ?? dflt);
    }
    getRow() {
      return this._row;
    }
    getRowIndex() {
      return this._row;
    }
    getColumn() {
      return this._col;
    }
    getNumRows() {
      return this._numRows;
    }
    getNumColumns() {
      return this._numCols;
    }
    getLastRow() {
      return this._row + this._numRows - 1;
    }
    getLastColumn() {
      return this._col + this._numCols - 1;
    }
    getHeight() {
      return this._numRows;
    }
    getWidth() {
      return this._numCols;
    }
    getSheet() {
      return wrap(this._sheet, 'Spreadsheet.Sheet');
    }
    getGridId() {
      return this._sheet._sheetId;
    }
    getA1Notation() {
      const tl = `${colToLetters(this._col)}${this._row}`;
      if (this._numRows === 1 && this._numCols === 1) return tl;
      return `${tl}:${colToLetters(this.getLastColumn())}${this.getLastRow()}`;
    }
    getValues() {
      return this._grid((r, c) => outValue(this._sheet._cellValue(r, c)));
    }
    getValue() {
      return outValue(this._sheet._cellValue(this._row, this._col));
    }
    setValues(values) {
      this._checkGrid(values, 'setValues');
      this._each((r, c, i, j) => this._writeCell(r, c, values[i][j]));
      return this._self();
    }
    setValue(value) {
      this._each((r, c) => this._writeCell(r, c, value));
      return this._self();
    }
    _writeCell(r, c, value) {
      const k = this._sheet._key(r, c);
      if (typeof value === 'string' && value.startsWith('=') && value.length > 1) {
        this._sheet._formulas.set(k, value);
        this._sheet._values.delete(k);
        return;
      }
      this._sheet._formulas.delete(k);
      const v = coerceIn(value);
      if (v === '') this._sheet._values.delete(k);
      else this._sheet._values.set(k, v);
    }
    getDisplayValues() {
      return this._grid((r, c) => displayValue(this._sheet._cellValue(r, c), this._sheet._fmt(r, c)?.numberFormat));
    }
    getDisplayValue() {
      return displayValue(this._sheet._cellValue(this._row, this._col), this._sheet._fmt(this._row, this._col)?.numberFormat);
    }
    getFormulas() {
      return this._grid((r, c) => this._sheet._formulas.get(this._sheet._key(r, c)) ?? '');
    }
    getFormula() {
      return this._sheet._formulas.get(this._sheet._key(this._row, this._col)) ?? '';
    }
    setFormulas(formulas) {
      this._checkGrid(formulas, 'setFormulas');
      this._each((r, c, i, j) => this._writeCell(r, c, formulas[i][j] === '' ? '' : String(formulas[i][j]).startsWith('=') ? formulas[i][j] : `=${formulas[i][j]}`));
      return this._self();
    }
    setFormula(f) {
      const formula = String(f);
      this._each((r, c) => this._writeCell(r, c, formula.startsWith('=') ? formula : `=${formula}`));
      return this._self();
    }
    getFormulasR1C1() {
      return this.getFormulas();
    }
    getFormulaR1C1() {
      return this.getFormula();
    }
    setFormulaR1C1(f) {
      return this.setFormula(f);
    }
    setFormulasR1C1(f) {
      return this.setFormulas(f);
    }
    getBackgrounds() {
      return this._getFmt('background', '#ffffff');
    }
    getBackground() {
      return this._sheet._fmt(this._row, this._col)?.background ?? '#ffffff';
    }
    setBackgrounds(g) {
      this._checkGrid(g, 'setBackgrounds');
      return this._setFmt('background', g);
    }
    setBackground(c) {
      return this._setFmt('background', null, c ?? '#ffffff');
    }
    setBackgroundRGB(r, g, b) {
      return this.setBackground(`#${[r, g, b].map(x => Number(x).toString(16).padStart(2, '0')).join('')}`);
    }
    getFontColors() {
      return this._getFmt('fontColor', '#000000');
    }
    getFontColor() {
      return this._sheet._fmt(this._row, this._col)?.fontColor ?? '#000000';
    }
    setFontColors(g) {
      this._checkGrid(g, 'setFontColors');
      return this._setFmt('fontColor', g);
    }
    setFontColor(c) {
      return this._setFmt('fontColor', null, c ?? '#000000');
    }
    getFontWeights() {
      return this._getFmt('fontWeight', 'normal');
    }
    getFontWeight() {
      return this._sheet._fmt(this._row, this._col)?.fontWeight ?? 'normal';
    }
    setFontWeights(g) {
      this._checkGrid(g, 'setFontWeights');
      return this._setFmt('fontWeight', g);
    }
    setFontWeight(w) {
      return this._setFmt('fontWeight', null, w ?? 'normal');
    }
    getFontStyles() {
      return this._getFmt('fontStyle', 'normal');
    }
    getFontStyle() {
      return this._sheet._fmt(this._row, this._col)?.fontStyle ?? 'normal';
    }
    setFontStyles(g) {
      this._checkGrid(g, 'setFontStyles');
      return this._setFmt('fontStyle', g);
    }
    setFontStyle(s) {
      return this._setFmt('fontStyle', null, s ?? 'normal');
    }
    getFontSizes() {
      return this._getFmt('fontSize', 10);
    }
    getFontSize() {
      return this._sheet._fmt(this._row, this._col)?.fontSize ?? 10;
    }
    setFontSizes(g) {
      this._checkGrid(g, 'setFontSizes');
      return this._setFmt('fontSize', g);
    }
    setFontSize(s) {
      return this._setFmt('fontSize', null, s);
    }
    getFontFamilies() {
      return this._getFmt('fontFamily', 'Arial');
    }
    getFontFamily() {
      return this._sheet._fmt(this._row, this._col)?.fontFamily ?? 'Arial';
    }
    setFontFamilies(g) {
      this._checkGrid(g, 'setFontFamilies');
      return this._setFmt('fontFamily', g);
    }
    setFontFamily(f) {
      return this._setFmt('fontFamily', null, f);
    }
    getFontLines() {
      return this._getFmt('fontLine', 'none');
    }
    getFontLine() {
      return this._sheet._fmt(this._row, this._col)?.fontLine ?? 'none';
    }
    setFontLine(l) {
      return this._setFmt('fontLine', null, l);
    }
    setFontLines(g) {
      return this._setFmt('fontLine', g);
    }
    getNumberFormats() {
      return this._getFmt('numberFormat', 'General');
    }
    getNumberFormat() {
      return this._sheet._fmt(this._row, this._col)?.numberFormat ?? 'General';
    }
    setNumberFormats(g) {
      this._checkGrid(g, 'setNumberFormats');
      return this._setFmt('numberFormat', g);
    }
    setNumberFormat(f) {
      return this._setFmt('numberFormat', null, f);
    }
    getHorizontalAlignments() {
      return this._getFmt('hAlign', 'general');
    }
    getHorizontalAlignment() {
      return this._sheet._fmt(this._row, this._col)?.hAlign ?? 'general';
    }
    setHorizontalAlignment(a) {
      return this._setFmt('hAlign', null, a);
    }
    setHorizontalAlignments(g) {
      return this._setFmt('hAlign', g);
    }
    getVerticalAlignments() {
      return this._getFmt('vAlign', 'bottom');
    }
    getVerticalAlignment() {
      return this._sheet._fmt(this._row, this._col)?.vAlign ?? 'bottom';
    }
    setVerticalAlignment(a) {
      return this._setFmt('vAlign', null, a);
    }
    setVerticalAlignments(g) {
      return this._setFmt('vAlign', g);
    }
    getWraps() {
      return this._getFmt('wrap', false);
    }
    getWrap() {
      return this._sheet._fmt(this._row, this._col)?.wrap ?? false;
    }
    setWrap(w) {
      return this._setFmt('wrap', null, !!w);
    }
    setWraps(g) {
      return this._setFmt('wrap', g);
    }
    setWrapStrategy(s) {
      return this._setFmt('wrapStrategy', null, s);
    }
    setWrapStrategies(g) {
      return this._setFmt('wrapStrategy', g);
    }
    setTextRotation() {
      return this._self();
    }
    setTextDirection() {
      return this._self();
    }
    getNotes() {
      return this._getFmt('note', '');
    }
    getNote() {
      return this._sheet._fmt(this._row, this._col)?.note ?? '';
    }
    setNote(n) {
      return this._setFmt('note', null, n === null || n === undefined ? '' : String(n));
    }
    setNotes(g) {
      this._checkGrid(g, 'setNotes');
      return this._setFmt('note', g);
    }
    clearNote() {
      return this._setFmt('note', null, '');
    }
    getDataValidations() {
      return this._getFmt('validation', null);
    }
    getDataValidation() {
      return this._sheet._fmt(this._row, this._col)?.validation ?? null;
    }
    setDataValidation(rule) {
      return this._setFmt('validation', null, rule ?? null);
    }
    setDataValidations(g) {
      this._checkGrid(g, 'setDataValidations');
      return this._setFmt('validation', g);
    }
    clearDataValidations() {
      return this._setFmt('validation', null, null);
    }
    clear(options) {
      const contents = !options || options.contentsOnly || (!options.formatOnly && !options.validationsOnly && !options.commentsOnly);
      const formats = !options || options.formatOnly || (!options.contentsOnly && !options.validationsOnly && !options.commentsOnly);
      this._each((r, c) => {
        const k = this._sheet._key(r, c);
        if (contents) {
          this._sheet._values.delete(k);
          this._sheet._formulas.delete(k);
        }
        if (formats) this._sheet._formats.delete(k);
        if (options?.validationsOnly) delete this._sheet._fmt(r, c)?.validation;
        if (options?.commentsOnly) delete this._sheet._fmt(r, c)?.note;
      });
      return this._self();
    }
    clearContent() {
      return this.clear({ contentsOnly: true });
    }
    clearFormat() {
      return this.clear({ formatOnly: true });
    }
    offset(rowOffset, colOffset, numRows, numCols) {
      return this._sheet.getRange(this._row + rowOffset, this._col + colOffset, numRows ?? this._numRows, numCols ?? this._numCols);
    }
    getCell(r, c) {
      if (r < 1 || c < 1 || r > this._numRows || c > this._numCols) throw SheetsError('Cell reference out of range');
      return this._sheet.getRange(this._row + r - 1, this._col + c - 1);
    }
    activate() {
      this._sheet._ss.setActiveRange(this._self());
      return this._self();
    }
    activateAsCurrentCell() {
      return this.activate();
    }
    merge() {
      state.merges.push({ sheet: this._sheet._name, a1: this.getA1Notation() });
      return this._self();
    }
    mergeAcross() {
      return this.merge();
    }
    mergeVertically() {
      return this.merge();
    }
    breakApart() {
      return this._self();
    }
    isPartOfMerge() {
      return false;
    }
    getMergedRanges() {
      return new realm.Array();
    }
    setBorder() {
      return this._self();
    }
    sort(spec) {
      const specs = (Array.isArray(spec) ? Array.from(spec) : [spec]).map(s => (typeof s === 'number' ? { column: s, ascending: true } : { column: s.column, ascending: s.ascending !== false }));
      for (const s of specs) {
        if (s.column < this._col || s.column > this.getLastColumn()) throw SheetsError(`The sort column must be within the range ${this.getA1Notation()}.`);
      }
      const rows = [];
      for (let i = 0; i < this._numRows; i++) {
        const r = this._row + i;
        const cells = [];
        for (let j = 0; j < this._numCols; j++) {
          const k = this._sheet._key(r, this._col + j);
          cells.push({ v: this._sheet._values.get(k), f: this._sheet._formulas.get(k), fmt: this._sheet._formats.get(k), shown: this._sheet._cellValue(r, this._col + j) });
        }
        rows.push(cells);
      }
      const cmp = (a, b) => {
        for (const s of specs) {
          const va = a[s.column - this._col].shown;
          const vb = b[s.column - this._col].shown;
          const ea = va === undefined || va === '';
          const eb = vb === undefined || vb === '';
          if (ea && eb) continue;
          if (ea) return 1; // empties last
          if (eb) return -1;
          let d;
          const na = isDate(va) ? va.getTime() : va;
          const nb = isDate(vb) ? vb.getTime() : vb;
          if (typeof na === 'number' && typeof nb === 'number') d = na - nb;
          else if (typeof na === 'number') d = -1;
          else if (typeof nb === 'number') d = 1;
          else d = String(na).localeCompare(String(nb), 'en', { sensitivity: 'base' });
          if (d !== 0) return s.ascending ? d : -d;
        }
        return 0;
      };
      rows.sort(cmp);
      rows.forEach((cells, i) => {
        cells.forEach((cell, j) => {
          const k = this._sheet._key(this._row + i, this._col + j);
          for (const [map, val] of [[this._sheet._values, cell.v], [this._sheet._formulas, cell.f], [this._sheet._formats, cell.fmt]]) {
            if (val === undefined) map.delete(k);
            else map.set(k, val);
          }
        });
      });
      return this._self();
    }
    removeDuplicates(columns) {
      const cols = columns ? Array.from(columns) : null;
      const values = this.getValues();
      const seen = new Set();
      const kept = [];
      for (const row of values) {
        const keyCells = cols ? cols.map(c => row[c - this._col]) : row;
        const key = JSON.stringify(keyCells.map(v => (isDate(v) ? v.getTime() : typeof v === 'string' ? v.toLowerCase() : v)));
        if (seen.has(key)) continue;
        seen.add(key);
        kept.push(row);
      }
      this.clearContent();
      kept.forEach((row, i) => row.forEach((v, j) => this._writeCell(this._row + i, this._col + j, v)));
      return this._sheet.getRange(this._row, this._col, Math.max(1, kept.length), this._numCols);
    }
    trimWhitespace() {
      this._each((r, c) => {
        const k = this._sheet._key(r, c);
        const v = this._sheet._values.get(k);
        if (typeof v === 'string') this._sheet._values.set(k, v.replace(/\s+/g, ' ').trim());
      });
      return this._self();
    }
    isBlank() {
      let blank = true;
      this._each((r, c) => {
        const k = this._sheet._key(r, c);
        if (this._sheet._values.has(k) || this._sheet._formulas.has(k)) blank = false;
      });
      return blank;
    }
    getDataRegion() {
      return this._sheet.getDataRange();
    }
    createFilter() {
      if (this._sheet._filter) throw SheetsError('You can\'t create a filter in a sheet that already has a filter.');
      const sheet = this._sheet;
      const range = this._self();
      const filter = typed('Spreadsheet.Filter', {
        getRange: () => range,
        remove: () => {
          sheet._filter = null;
        },
        setColumnFilterCriteria: () => filter,
        removeColumnFilterCriteria: () => filter,
        getColumnFilterCriteria: () => null,
        sort: (col, asc) => (unwrap(range).sort({ column: col, ascending: asc }), filter),
      });
      sheet._filter = filter;
      return filter;
    }
    copyTo(destination, optionsOrType) {
      const dest = unwrap(destination);
      const valuesOnly = optionsOrType && typeof optionsOrType === 'object' && optionsOrType.contentsOnly;
      const formatOnly = optionsOrType && typeof optionsOrType === 'object' && optionsOrType.formatOnly;
      for (let i = 0; i < this._numRows; i++) {
        for (let j = 0; j < this._numCols; j++) {
          const sk = this._sheet._key(this._row + i, this._col + j);
          const dk = dest._sheet._key(dest._row + i, dest._col + j);
          if (!formatOnly) {
            const v = this._sheet._values.get(sk);
            if (v === undefined) dest._sheet._values.delete(dk);
            else dest._sheet._values.set(dk, v);
            const f = this._sheet._formulas.get(sk);
            if (f === undefined) dest._sheet._formulas.delete(dk);
            else dest._sheet._formulas.set(dk, f);
          }
          if (!valuesOnly) {
            const fmt = this._sheet._formats.get(sk);
            if (fmt) dest._sheet._formats.set(dk, { ...fmt });
          }
        }
      }
      dest._sheet._grow(dest._row + this._numRows - 1, dest._col + this._numCols - 1);
    }
    copyValuesToRange(sheetOrGridId, column, columnEnd, row) {
      const sheet = typeof sheetOrGridId === 'number' ? this._sheet._ss._sheets.find(s => s._sheetId === sheetOrGridId) : unwrap(sheetOrGridId);
      this.copyTo(sheet.getRange(row, column), { contentsOnly: true });
    }
    moveTo(target) {
      this.copyTo(target);
      this.clear();
    }
    insertCheckboxes(checked, unchecked) {
      const rule = env.newDataValidation().requireCheckbox(checked, unchecked).build();
      this._each((r, c) => {
        this._sheet._fmt(r, c, true).validation = rule;
        const k = this._sheet._key(r, c);
        if (!this._sheet._values.has(k)) this._sheet._values.set(k, unchecked ?? false);
      });
      return this._self();
    }
    removeCheckboxes() {
      return this.clearDataValidations();
    }
    check() {
      return this.setValue(true);
    }
    uncheck() {
      return this.setValue(false);
    }
    isChecked() {
      const values = this.getValues().flat();
      if (values.every(v => v === true)) return true;
      if (values.every(v => v === false)) return false;
      return null;
    }
    protect() {
      return makeProtection(this._sheet, this, 'RANGE');
    }
    getRichTextValue() {
      const text = String(this.getDisplayValue());
      return richText(text);
    }
    getRichTextValues() {
      return this._grid((r, c) => richText(displayValue(this._sheet._values.get(this._sheet._key(r, c)))));
    }
    setRichTextValue(v) {
      return this.setValue(v?.getText?.() ?? '');
    }
    setRichTextValues(g) {
      return this.setValues(g.map(row => row.map(v => v?.getText?.() ?? '')));
    }
    setShowHyperlink() {
      return this._self();
    }
    autoFill() {}
    autoFillToNeighbor() {}
    getNextDataCell() {
      return this._sheet.getRange(this._sheet.getLastRow() || 1, this._col);
    }
  }

  function richText(text) {
    return typed('Spreadsheet.RichTextValue', {
      getText: () => text,
      getLinkUrl: () => null,
      getRuns: () => new realm.Array(),
      copy: () => typed('Spreadsheet.RichTextValueBuilder'),
    });
  }

  // ---------------- Data validation ----------------

  function newDataValidation(initial) {
    const c = initial ?? { type: null, values: [], allowInvalid: true, helpText: '' };
    const Criteria = enumObject('Spreadsheet.DataValidationCriteria');
    const builder = typed('Spreadsheet.DataValidationBuilder', {
      _c: c,
      requireValueInList: (values, show = true) => set('VALUE_IN_LIST', [Array.from(values ?? []), show]),
      requireValueInRange: (range, show = true) => set('VALUE_IN_RANGE', [range, show]),
      requireCheckbox: (...v) => set('CHECKBOX', v.filter(x => x !== undefined)),
      requireNumberBetween: (a, b) => set('NUMBER_BETWEEN', [a, b]),
      requireNumberNotBetween: (a, b) => set('NUMBER_NOT_BETWEEN', [a, b]),
      requireNumberGreaterThan: a => set('NUMBER_GREATER_THAN', [a]),
      requireNumberGreaterThanOrEqualTo: a => set('NUMBER_GREATER_THAN_OR_EQUAL_TO', [a]),
      requireNumberLessThan: a => set('NUMBER_LESS_THAN', [a]),
      requireNumberLessThanOrEqualTo: a => set('NUMBER_LESS_THAN_OR_EQUAL_TO', [a]),
      requireNumberEqualTo: a => set('NUMBER_EQUAL_TO', [a]),
      requireNumberNotEqualTo: a => set('NUMBER_NOT_EQUAL_TO', [a]),
      requireDate: () => set('DATE_IS_VALID_DATE', []),
      requireDateAfter: d => set('DATE_AFTER', [d]),
      requireDateBefore: d => set('DATE_BEFORE', [d]),
      requireDateBetween: (a, b) => set('DATE_BETWEEN', [a, b]),
      requireDateEqualTo: d => set('DATE_EQUAL_TO', [d]),
      requireDateNotBetween: (a, b) => set('DATE_NOT_BETWEEN', [a, b]),
      requireDateOnOrAfter: d => set('DATE_ON_OR_AFTER', [d]),
      requireDateOnOrBefore: d => set('DATE_ON_OR_BEFORE', [d]),
      requireTextContains: t => set('TEXT_CONTAINS', [t]),
      requireTextDoesNotContain: t => set('TEXT_DOES_NOT_CONTAIN', [t]),
      requireTextEqualTo: t => set('TEXT_EQUAL_TO', [t]),
      requireTextIsEmail: () => set('TEXT_IS_VALID_EMAIL', []),
      requireTextIsUrl: () => set('TEXT_IS_VALID_URL', []),
      requireFormulaSatisfied: f => set('CUSTOM_FORMULA', [f]),
      withCriteria: (criteria, args) => set(String(criteria), Array.from(args ?? [])),
      setAllowInvalid: b => ((c.allowInvalid = !!b), builder),
      setHelpText: t => ((c.helpText = String(t)), builder),
      getCriteriaType: () => (c.type ? Criteria[c.type] : null),
      getCriteriaValues: () => realm.Array.from(c.values),
      getAllowInvalid: () => c.allowInvalid,
      getHelpText: () => c.helpText,
      build: () => {
        if (!c.type) throw SheetsError('You must specify a criteria type in the data validation rule.');
        const snapshot = { ...c, values: [...c.values] };
        return typed('Spreadsheet.DataValidation', {
          getCriteriaType: () => Criteria[snapshot.type] ?? snapshot.type,
          getCriteriaValues: () => realm.Array.from(snapshot.values),
          getAllowInvalid: () => snapshot.allowInvalid,
          getHelpText: () => snapshot.helpText,
          copy: () => newDataValidation({ ...snapshot, values: [...snapshot.values] }),
        });
      },
    });
    function set(type, values) {
      c.type = type;
      c.values = values;
      return builder;
    }
    return builder;
  }
  env.newDataValidation = newDataValidation;

  function newConditionalFormatRule(initial) {
    let ranges = initial ? [...initial.ranges] : [];
    const spec = initial ? { ...initial.spec, values: [...(initial.spec.values ?? [])] } : { criteria: null, values: [] };
    const Criteria = enumObject('Spreadsheet.BooleanCriteria');
    const criteriaName = method => (method === 'whenFormulaSatisfied' ? 'CUSTOM_FORMULA' : method.slice(4).replace(/([a-z])([A-Z])/g, '$1_$2').toUpperCase());
    const impl = {
      setRanges: r => ((ranges = Array.from(r)), builder),
      getRanges: () => realm.Array.from(ranges),
      setBackground: c => ((spec.background = c), builder),
      setFontColor: c => ((spec.fontColor = c), builder),
      setBold: b => ((spec.bold = b), builder),
      setItalic: b => ((spec.italic = b), builder),
      setStrikethrough: b => ((spec.strikethrough = b), builder),
      setUnderline: b => ((spec.underline = b), builder),
      getBooleanCondition: () => condition(spec),
      build: () => {
        if (!spec.criteria && !spec.gradient) throw SheetsError('A conditional format rule must have a condition or a gradient.');
        const snap = { ranges: [...ranges], spec: { ...spec, values: [...spec.values] } };
        return typed('Spreadsheet.ConditionalFormatRule', {
          getRanges: () => realm.Array.from(snap.ranges),
          getBooleanCondition: () => (snap.spec.criteria ? condition(snap.spec) : null),
          getGradientCondition: () => null,
          copy: () => newConditionalFormatRule(snap),
          _spec: snap.spec,
        });
      },
    };
    for (const m of ['whenCellEmpty', 'whenCellNotEmpty', 'whenDateAfter', 'whenDateBefore', 'whenDateEqualTo', 'whenFormulaSatisfied', 'whenNumberBetween', 'whenNumberEqualTo', 'whenNumberGreaterThan', 'whenNumberGreaterThanOrEqualTo', 'whenNumberLessThan', 'whenNumberLessThanOrEqualTo', 'whenNumberNotBetween', 'whenNumberNotEqualTo', 'whenTextContains', 'whenTextDoesNotContain', 'whenTextEndsWith', 'whenTextEqualTo', 'whenTextStartsWith']) {
      impl[m] = (...args) => {
        spec.criteria = criteriaName(m);
        spec.values = args;
        return builder;
      };
    }
    impl.setGradientMaxpoint = c => ((spec.gradient = true), (spec.max = c), builder);
    impl.setGradientMinpoint = c => ((spec.gradient = true), (spec.min = c), builder);
    const condition = sp =>
      typed('Spreadsheet.BooleanCondition', {
        getCriteriaType: () => Criteria[sp.criteria] ?? null,
        getCriteriaValues: () => realm.Array.from(sp.values ?? []),
        getBackground: () => sp.background ?? null,
        getFontColor: () => sp.fontColor ?? null,
        getBold: () => sp.bold ?? null,
        getItalic: () => sp.italic ?? null,
        getStrikethrough: () => sp.strikethrough ?? null,
        getUnderline: () => sp.underline ?? null,
      });
    const builder = typed('Spreadsheet.ConditionalFormatRuleBuilder', impl);
    return builder;
  }

  // ---------------- Ui ----------------

  const Button = () => enumObject('Base.Button');
  const ButtonSet = () => enumObject('Base.ButtonSet');

  function makeMenu(caption, isAddon) {
    const items = [];
    const menu = typed('Base.Menu', {
      _items: items,
      _caption: caption,
      addItem(label, functionName) {
        if (typeof functionName !== 'string') throw SheetsError(`The parameters (${typeName(label)},${typeName(functionName)}) don't match the method signature for Ui.Menu.addItem.`);
        items.push({ caption: String(label), functionName });
        return menu;
      },
      addSeparator() {
        items.push({ separator: true });
        return menu;
      },
      addSubMenu(sub) {
        items.push({ submenu: sub._caption, items: sub._items });
        return menu;
      },
      addToUi() {
        state.menus.push({ caption, isAddon, items: items.map(i => ({ ...i })) });
      },
    });
    return menu;
  }

  const ui = typed('Base.Ui', {
    createMenu: caption => makeMenu(String(caption), false),
    createAddonMenu: () => makeMenu(env.addonName ?? 'Add-on', true),
    alert(...args) {
      let title = '';
      let prompt;
      let buttons = ButtonSet().OK;
      if (args.length === 1) [prompt] = args;
      else if (args.length === 2) [prompt, buttons] = args;
      else [title, prompt, buttons] = args;
      state.alerts.push({ title: String(title ?? ''), prompt: String(prompt ?? ''), buttons: String(buttons) });
      const configured = scriptedResponse(env.uiResponses.alert, String(prompt ?? ''), env.responseCounters, 'alert');
      if (configured) return Button()[configured];
      const b = String(buttons);
      return b.startsWith('YES') ? Button().YES : Button().OK;
    },
    prompt(...args) {
      let title = '';
      let prompt;
      let buttons = ButtonSet().OK;
      if (args.length === 1) [prompt] = args;
      else if (args.length === 2) [prompt, buttons] = args;
      else [title, prompt, buttons] = args;
      state.prompts.push({ title: String(title ?? ''), prompt: String(prompt ?? ''), buttons: String(buttons) });
      const text = scriptedResponse(env.uiResponses.promptText, String(prompt ?? ''), env.responseCounters, 'promptText') ?? 'Test input';
      const scriptedButton = scriptedResponse(env.uiResponses.promptButton, String(prompt ?? ''), env.responseCounters, 'promptButton');
      const button = scriptedButton ? Button()[scriptedButton] : String(buttons).startsWith('YES') ? Button().YES : Button().OK;
      return typed('Base.PromptResponse', { getResponseText: () => text, getSelectedButton: () => button });
    },
    showSidebar(output) {
      env.recordUi('sidebar', output, null);
    },
    showModalDialog(output, title) {
      env.recordUi('modal', output, title);
    },
    showModelessDialog(output, title) {
      env.recordUi('modeless', output, title);
    },
    showDialog(output) {
      env.recordUi('dialog', output, null);
    },
  });

  // ---------------- SpreadsheetApp ----------------

  const activeSs = () => {
    if (!activeSpreadsheet) throw SheetsError('No active spreadsheet.');
    return activeSpreadsheet;
  };

  const SpreadsheetApp = typed('Spreadsheet.SpreadsheetApp', {
    getActive: () => wrap(activeSs(), 'Spreadsheet.Spreadsheet'),
    getActiveSpreadsheet: () => wrap(activeSs(), 'Spreadsheet.Spreadsheet'),
    getActiveSheet: () => activeSs().getActiveSheet(),
    getActiveRange: () => activeSs().getActiveRange(),
    getActiveRangeList: () => activeSs().getActiveRangeList(),
    getCurrentCell: () => activeSs().getCurrentCell(),
    getSelection: () => activeSs().getSelection(),
    setActiveSheet: s => activeSs().setActiveSheet(s),
    setActiveRange: r => activeSs().setActiveRange(r),
    setActiveSpreadsheet: ss => {
      activeSpreadsheet = unwrap(ss);
    },
    setCurrentCell: c => activeSs().setActiveRange(c),
    getUi: () => ui,
    flush: () => undefined,
    openById: id => {
      const ss = spreadsheets.get(String(id));
      if (!ss) throw env.gasError(`Unexpected error while getting the method or property openById on object SpreadsheetApp.`, { misuse: false });
      return wrap(ss, 'Spreadsheet.Spreadsheet');
    },
    openByUrl: url => {
      const m = /\/d\/([^/]+)/.exec(String(url));
      const ss = m && spreadsheets.get(m[1]);
      if (!ss) throw env.gasError('Unexpected error while getting the method or property openByUrl on object SpreadsheetApp.', { misuse: false });
      return wrap(ss, 'Spreadsheet.Spreadsheet');
    },
    open: file => SpreadsheetApp.openById(file.getId()),
    create: (name, rows, cols) => {
      const ss = createSpreadsheetObj(String(name));
      const sheet = new MockSheet(ss, 'Sheet1', { rows: rows ?? 1000, cols: cols ?? 26 });
      ss._sheets.push(sheet);
      ss._activeSheet = sheet;
      state.created.push({ type: 'spreadsheet', id: ss._id, name: ss._name });
      return wrap(ss, 'Spreadsheet.Spreadsheet');
    },
    newDataValidation: () => newDataValidation(),
    newConditionalFormatRule: () => newConditionalFormatRule(),
  });

  /** Load a fixture: { name, sheets: { SheetName: [[row], ...] | { values, frozenRows } }, active } */
  function loadFixture(fixture = {}) {
    const ss = createSpreadsheetObj(fixture.name ?? 'Test Spreadsheet', { id: fixture.id ?? 'mock-active-spreadsheet' });
    const sheets = fixture.sheets ?? { Sheet1: [] };
    for (const [name, spec] of Object.entries(sheets)) {
      const values = Array.isArray(spec) ? spec : spec.values ?? [];
      const sheet = new MockSheet(ss, name, { rows: Math.max(1000, values.length), cols: Math.max(26, ...values.map(r => r.length)) });
      ss._sheets.push(sheet);
      values.forEach((row, i) => row.forEach((v, j) => new MockRange(sheet, i + 1, j + 1, 1, 1)._writeCell(i + 1, j + 1, v)));
      if (!Array.isArray(spec) && spec.frozenRows) sheet._frozenRows = spec.frozenRows;
    }
    ss._activeSheet = ss._sheets.find(s => s._name === fixture.active) ?? ss._sheets[0];
    activeSpreadsheet = ss;
    return ss;
  }

  return {
    SpreadsheetApp,
    ui,
    loadFixture,
    unwrap,
    wrap,
    spreadsheets,
    get active() {
      return activeSpreadsheet;
    },
    createSpreadsheetObj,
    MockRange,
    plainValue,
  };
}

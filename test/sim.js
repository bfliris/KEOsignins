/**
 * A small stand-in for Google Sheets and Apps Script, enough to run Code.gs in Node.
 * It is not Google's behavior in every detail: confirm in a real copy of the spreadsheet too.
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const TZ = 'Pacific/Honolulu';
let NOW = Date.now();

class FakeDate extends Date {
  constructor(...a) { if (a.length === 0) super(NOW); else super(...a); }
  static now() { return NOW; }
}

function parts(d) {
  const f = new Intl.DateTimeFormat('en-US', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', weekday: 'short', hourCycle: 'h23' });
  const o = {};
  f.formatToParts(d).forEach((p) => { o[p.type] = p.value; });
  o.monthShort = new Intl.DateTimeFormat('en-US', { timeZone: TZ, month: 'short' }).format(d);
  return o;
}

function formatDate(d, tz, pat) {
  const p = parts(d);
  return pat.replace(/yyyy|MMM|MM|dd|HH|mm|EEE|d/g, (t) => ({
    yyyy: p.year, MMM: p.monthShort, MM: p.month, dd: p.day, HH: p.hour, mm: p.minute, EEE: p.weekday, d: String(Number(p.day))
  })[t]);
}

function timeText(min) { return (Math.floor(min / 60) % 12 || 12) + ':' + ('0' + (min % 60)).slice(-2) + (min < 720 ? ' am' : ' pm'); }
function parseTime(s) {
  const m = /^(\d{1,2}):(\d{2})\s*([ap]m?)?$/i.exec(String(s).trim());
  if (!m) return null;
  const h = m[3] ? (Number(m[1]) % 12) + (/p/i.test(m[3]) ? 12 : 0) : Number(m[1]);
  return h * 60 + Number(m[2]);
}

class Sheet {
  constructor(ss, name) { this.ss = ss; this.name = name; this.rows = []; this.fmt = {}; this.notes = {}; this.maxRows = 1000; }
  getName() { return this.name; }
  getMaxRows() { return this.maxRows; }
  getLastRow() { for (let r = this.rows.length; r > 0; r--) if ((this.rows[r - 1] || []).some((v) => v !== '' && v != null)) return r; return 0; }
  getLastColumn() { return this.rows.reduce((n, r) => Math.max(n, (r || []).reduce((m, v, i) => (v !== '' && v != null ? i + 1 : m), 0)), 0); }
  getRange(r, c, nr, nc) { return new Range(this, r, c, nr || 1, nc || 1); }
  cell(r, c) { return ((this.rows[r - 1] || [])[c - 1]); }
  put(r, c, v) {
    while (this.rows.length < r) this.rows.push([]);
    const fmt = this.fmt[r + ',' + c] || this.fmt['*,' + c];
    if (typeof v === 'string' && fmt === 'h:mm am/pm' && parseTime(v) !== null) v = { time: parseTime(v) }; // Sheets turns typed times into time values
    this.rows[r - 1][c - 1] = v;
  }
  display(r, c) {
    const v = this.cell(r, c);
    if (v == null || v === '') return '';
    if (v && v.time !== undefined) return timeText(v.time);
    if (v instanceof Date) {
      const fmt = this.fmt[r + ',' + c] || this.fmt['*,' + c];
      return fmt === 'ddd m/d/yyyy' ? formatDate(v, TZ, 'EEE ') + Number(formatDate(v, TZ, 'MM')) + '/' + formatDate(v, TZ, 'd') + '/' + formatDate(v, TZ, 'yyyy') : formatDate(v, TZ, 'MM/dd/yyyy');
    }
    return String(v);
  }
  appendRow(vals) { const r = this.getLastRow() + 1; vals.forEach((v, i) => this.put(r, i + 1, v)); return this; }
  deleteRow(r) { this.rows.splice(r - 1, 1); return this; }
  setFrozenRows() { return this; }
  setColumnWidth() { return this; }
  setConditionalFormatRules() { return this; }
  protect() { const o = { setDescription: (d) => { this.protection = { description: d }; return o; }, setWarningOnly: (w) => { this.protection.warningOnly = w; return o; } }; return o; }
}

class Range {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
  each(fn) { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) fn(this.r + i, this.c + j, i, j); return this; }
  grid(fn) { const out = []; for (let i = 0; i < this.nr; i++) { out.push([]); for (let j = 0; j < this.nc; j++) out[i].push(fn(this.r + i, this.c + j)); } return out; }
  getSheet() { return this.sh; }
  getRow() { return this.r; }
  getColumn() { return this.c; }
  getNumRows() { return this.nr; }
  getNumColumns() { return this.nc; }
  getValues() { return this.grid((r, c) => { const v = this.sh.cell(r, c); return v == null ? '' : v && v.time !== undefined ? new Date(Date.UTC(1899, 11, 30, 10, 31) + v.time * 60000) : v; }); }
  getDisplayValues() { return this.grid((r, c) => this.sh.display(r, c)); }
  setValue(v) { return this.each((r, c) => this.sh.put(r, c, v)); }
  setValues(vs) { return this.each((r, c, i, j) => this.sh.put(r, c, vs[i][j])); }
  getNote() { return this.sh.notes[this.r + ',' + this.c] || ''; }
  setNote(n) { return this.each((r, c) => { this.sh.notes[r + ',' + c] = n; }); }
  clearNote() { return this.setNote(''); }
  clearContent() { return this.each((r, c) => { if (this.sh.rows[r - 1]) this.sh.rows[r - 1][c - 1] = ''; }); }
  setNumberFormat(f) {
    if (this.nr > 100) { for (let j = 0; j < this.nc; j++) this.sh.fmt['*,' + (this.c + j)] = f; return this; }
    return this.each((r, c) => { this.sh.fmt[r + ',' + c] = f; });
  }
  setBackground() { return this; }
  setFontWeight() { return this; }
  setFontColor() { return this; }
  setWrap() { return this; }
  setDataValidation() { return this; }
}

class Spreadsheet {
  constructor() { this.sheets = []; this.tz = 'America/New_York'; }
  getSheetByName(n) { return this.sheets.find((s) => s.name === n) || null; }
  getSheets() { return this.sheets.slice(); }
  insertSheet(n, i) { const s = new Sheet(this, n); this.sheets.splice(i == null ? this.sheets.length : i, 0, s); return s; }
  setSpreadsheetTimeZone(tz) { this.tz = tz; }
  getSpreadsheetTimeZone() { return this.tz; }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/TEST'; }
}

function builder() {
  const b = new Proxy({}, { get: (t, k) => (k === 'build' ? () => ({}) : () => b) });
  return b;
}

/** Loads Code.gs into a fresh simulated project. */
function load(directoryRows) {
  const ss = new Spreadsheet();
  const env = { mode: 'sheet', props: {}, triggers: [], mail: [], alerts: [], dialogs: [], menus: [] };
  const dir = ss.insertSheet('Staff_Directory');
  directoryRows.forEach((r) => dir.appendRow(r));

  const ui = {
    createMenu: (name) => { const m = { name, items: [] }; env.menus.push(m); const o = { addItem: (l, f) => { m.items.push(f); return o; }, addSeparator: () => o, addToUi: () => o }; return o; },
    alert: (msg) => { env.alerts.push(msg); },
    showModalDialog: (html, title) => { env.dialogs.push({ html: html.html, title }); }
  };
  const g = {
    Date: FakeDate, console,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getUi: () => { if (env.mode !== 'sheet') throw new Error('Cannot call SpreadsheetApp.getUi() from this context.'); return ui; },
      newDataValidation: builder, newConditionalFormatRule: builder, flush: () => {}
    },
    Utilities: {
      formatDate,
      parseDate: (s) => new Date(s + 'T00:00:00-10:00')
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => (k in env.props ? env.props[k] : null), setProperty: (k, v) => { env.props[k] = String(v); } }) },
    ScriptApp: {
      getProjectTriggers: () => env.triggers.slice(),
      deleteTrigger: (t) => { env.triggers.splice(env.triggers.indexOf(t), 1); },
      newTrigger: (fn) => { const t = { fn }; const b = { timeBased: () => b, everyMinutes: (n) => { t.every = n; return b; }, create: () => { env.triggers.push(t); return t; } }; return b; }
    },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'office@example.org' }) },
    MailApp: { sendEmail: (o) => { env.mail.push(o); } },
    HtmlService: {
      createHtmlOutput: (html) => { const o = { html, setWidth: () => o, setHeight: () => o }; return o; },
      createHtmlOutputFromFile: (f) => { const o = { file: f, setTitle: () => o, addMetaTag: () => o, setXFrameOptionsMode: () => o }; return o; },
      XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' }
    }
  };
  const ctx = vm.createContext(g);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), ctx, { filename: 'Code.gs' });
  return { ss, env, gs: ctx };
}

/** Sets the clock, in Honolulu time. at('2027-01-05', '8:00 AM') */
function at(day, time) {
  const m = parseTime(time);
  NOW = new Date(day + 'T' + ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2) + ':00-10:00').getTime();
}

module.exports = { load, at, formatDate };

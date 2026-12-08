/**
 * gas-mock: run a Google Apps Script add-on in Node with an in-memory Google Sheets.
 *
 *   import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
 *   const rt = createAddonRuntime(new URL('../src/', import.meta.url).pathname);
 *   rt.call('onOpen', rt.openEvent());
 *   rt.menuItems();            // [{ caption, functionName }]
 *   rt.call('showSidebar');
 *   rt.lastUi().html;          // rendered sidebar HTML
 *   rt.values('Sheet1');       // 2-D array of cell values
 *
 * Each runtime has its own V8 context, spreadsheet, properties, triggers and recorded
 * side effects (rt.state.emails, rt.state.fetches, rt.state.toasts, ...).
 */
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { createTypedFactory } from './typed.mjs';
import { createSpreadsheetService, isDate } from './spreadsheet.mjs';
import { createServices, formatDate, zonedTime } from './services.mjs';
import { loadApiModel } from './api-model.mjs';

export { isDate };

const MIME_TYPES = {
  GOOGLE_APPS_SCRIPT: 'application/vnd.google-apps.script',
  GOOGLE_DRAWINGS: 'application/vnd.google-apps.drawing',
  GOOGLE_DOCS: 'application/vnd.google-apps.document',
  GOOGLE_FORMS: 'application/vnd.google-apps.form',
  GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet',
  GOOGLE_SITES: 'application/vnd.google-apps.site',
  GOOGLE_SLIDES: 'application/vnd.google-apps.presentation',
  FOLDER: 'application/vnd.google-apps.folder',
  SHORTCUT: 'application/vnd.google-apps.shortcut',
  BMP: 'image/bmp',
  GIF: 'image/gif',
  JPEG: 'image/jpeg',
  PNG: 'image/png',
  SVG: 'image/svg+xml',
  PDF: 'application/pdf',
  CSS: 'text/css',
  CSV: 'text/csv',
  HTML: 'text/html',
  JAVASCRIPT: 'application/javascript',
  PLAIN_TEXT: 'text/plain',
  RTF: 'application/rtf',
  OPENDOCUMENT_GRAPHICS: 'application/vnd.oasis.opendocument.graphics',
  OPENDOCUMENT_PRESENTATION: 'application/vnd.oasis.opendocument.presentation',
  OPENDOCUMENT_SPREADSHEET: 'application/vnd.oasis.opendocument.spreadsheet',
  OPENDOCUMENT_TEXT: 'application/vnd.oasis.opendocument.text',
  MICROSOFT_EXCEL: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  MICROSOFT_EXCEL_LEGACY: 'application/vnd.ms-excel',
  MICROSOFT_POWERPOINT: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  MICROSOFT_POWERPOINT_LEGACY: 'application/vnd.ms-powerpoint',
  MICROSOFT_WORD: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  MICROSOFT_WORD_LEGACY: 'application/msword',
  ZIP: 'application/zip',
};

/** Services that may be used in AuthMode.NONE (add-on installed, not yet used in this file). */
const ALLOWED_IN_NONE = {
  SpreadsheetApp: ['getUi'],
  HtmlService: '*',
  Logger: '*',
  console: '*',
  Utilities: '*',
  Session: ['getActiveUserLocale', 'getScriptTimeZone', 'getTemporaryActiveUserKey'],
  ScriptApp: [],
  MimeType: '*',
};
/** Services simple triggers (AuthMode.LIMITED) cannot use because they need authorization. */
const BLOCKED_IN_LIMITED = {
  MailApp: '*',
  GmailApp: '*',
  UrlFetchApp: '*',
  DriveApp: '*',
  CalendarApp: '*',
  DocumentApp: '*',
  FormApp: '*',
  SlidesApp: '*',
  ScriptApp: ['newTrigger', 'getProjectTriggers', 'getUserTriggers', 'deleteTrigger'],
  SpreadsheetApp: ['openById', 'openByUrl', 'open', 'create'],
};

/** A generic sample spreadsheet used by smoke tests. */
export function sampleSpreadsheet() {
  const d = (y, m, day) => new Date(Date.UTC(y, m - 1, day, 5)); // midnight New York
  return {
    name: 'Sample Data',
    sheets: {
      Sheet1: [
        ['Name', 'Email', 'Date', 'Amount', 'Status', 'Category', 'Notes'],
        ['Alice Johnson', 'alice@example.com', d(2024, 1, 15), 1250.5, 'Active', 'Sales', 'First client'],
        ['Bob Smith', 'bob@example.com', d(2024, 2, 3), 980, 'Pending', 'Marketing', ''],
        ['Carol White', 'carol@example.com', d(2024, 2, 20), 3100.75, 'Active', 'Sales', 'Renewal due'],
        ['David Brown', 'david@example.com', d(2024, 3, 8), 450, 'Inactive', 'Support', 'Follow up'],
        ['Eve Davis', 'eve@example.com', d(2024, 3, 22), 2200, 'Active', 'Engineering', ''],
        ['Frank Miller', 'frank@example.com', d(2024, 4, 5), 1575.25, 'Pending', 'Sales', 'Needs quote'],
        ['Grace Lee', 'grace@example.com', d(2024, 4, 18), 760, 'Active', 'Marketing', ''],
        ['Henry Wilson', 'henry@example.com', d(2024, 5, 2), 4120, 'Active', 'Engineering', 'VIP'],
        ['Ivy Clark', 'ivy@example.com', d(2024, 5, 27), 330.4, 'Inactive', 'Support', ''],
        ['Jack Hall', 'jack@example.com', d(2024, 6, 10), 1890, 'Pending', 'Sales', 'Call back'],
      ],
    },
  };
}

export function isProgrammingError(e) {
  if (!e) return false;
  if (e.gasMisuse) return true;
  if (['TypeError', 'ReferenceError', 'SyntaxError', 'RangeError', 'URIError'].includes(e.name)) return true;
  return /No HTML file named|is not a function|is not defined|Cannot read properties of (undefined|null)/.test(String(e.message ?? ''));
}

/** Problems that make google.script.run hand the sidebar `null` instead of the value. */
export function findClientSerializationProblems(value, where = 'return value', seen = new Set(), out = []) {
  if (value === null || value === undefined) return out;
  const t = typeof value;
  if (t === 'string' || t === 'number' || t === 'boolean') return out;
  if (t === 'function') {
    out.push(`${where} is a function`);
    return out;
  }
  if (isDate(value)) {
    out.push(`${where} is a Date (google.script.run cannot return Date objects; the sidebar receives null). Convert it with .toISOString() or Utilities.formatDate().`);
    return out;
  }
  if (t !== 'object' || seen.has(value)) return out;
  seen.add(value);
  if (value && (value._isHtmlOutput || value._isBlob || value._sheet || value._ss || value._row !== undefined)) {
    out.push(`${where} is an Apps Script object, which cannot be sent to the sidebar`);
    return out;
  }
  if (Array.isArray(value)) value.forEach((v, i) => findClientSerializationProblems(v, `${where}[${i}]`, seen, out));
  else for (const [k, v] of Object.entries(value)) findClientSerializationProblems(v, `${where}.${k}`, seen, out);
  return out.slice(0, 5);
}

export function createAddonRuntime(srcDir, options = {}) {
  const {
    authMode = 'FULL',
    user = { email: 'tester@example.com' },
    timeZone = 'America/New_York',
    spreadsheet = sampleSpreadsheet(),
    selection = 'data',
    fetch = null,
    translate = null,
    uiResponses = {},
    mailQuota = 100,
    load = true,
    addonName = null,
  } = options;

  srcDir = path.resolve(srcDir);
  const manifestPath = path.join(srcDir, 'appsscript.json');
  const manifest = fs.existsSync(manifestPath) ? JSON.parse(fs.readFileSync(manifestPath, 'utf8')) : null;

  const sandbox = {};
  const context = vm.createContext(sandbox, { name: path.basename(path.dirname(srcDir)) });
  const realm = {
    Date: vm.runInContext('Date', context),
    Array: vm.runInContext('Array', context),
    Object: vm.runInContext('Object', context),
    Error: vm.runInContext('Error', context),
    JSON: vm.runInContext('JSON', context),
  };

  const state = {
    menus: [],
    ui: [],
    alerts: [],
    prompts: [],
    toasts: [],
    emails: [],
    drafts: [],
    triggers: [],
    fetches: [],
    logs: [],
    sleeps: [],
    created: [],
    sharing: [],
    removedSharing: [],
    charts: [],
    images: [],
    merges: [],
    translations: [],
    calendarEvents: [],
    apiCalls: [],
    clientProblems: [],
    properties: { script: new Map(), user: new Map(), document: new Map() },
  };

  const env = {
    realm,
    state,
    context,
    srcDir,
    manifest,
    authMode,
    user,
    timeZone,
    uiResponses,
    responseCounters: {},
    mailQuota,
    fetchHandler: fetch,
    translateHandler: translate,
    addonName,
    gasError(message, { misuse = true } = {}) {
      const e = new realm.Error(message);
      e.name = 'Exception';
      if (misuse) e.gasMisuse = true;
      return e;
    },
    formatDate: (d, tz, p) => formatDate(d, tz, p, env.gasError),
    zonedDate: (y, mo, d, h, mi, s) => zonedTime(y, mo, d, h, mi, s, env.timeZone),
    recordUi(type, output, title) {
      if (!output || !output._isHtmlOutput) {
        const kind = output && typeof output.evaluate === 'function' ? 'HtmlTemplate' : typeof output;
        throw env.gasError(`The parameters (${kind}) don't match the method signature for Ui.show${type === 'sidebar' ? 'Sidebar' : type === 'modal' ? 'ModalDialog' : 'ModelessDialog'}.${kind === 'HtmlTemplate' ? ' (call .evaluate() on the template first)' : ''}`);
      }
      state.ui.push({ type, title: title ?? output.getTitle(), html: output.getContent(), file: output._file, width: output.getWidth(), height: output.getHeight() });
    },
  };

  const { typed, enumObject } = createTypedFactory({
    realm,
    onCall: (iface, method, args) => {
      if (state.apiCalls.length < 5000) state.apiCalls.push({ iface, method, args: args.length });
    },
  });
  env.typed = typed;
  env.enumObject = enumObject;

  const services = createServices(env);
  const sheets = createSpreadsheetService(env);
  const ss = sheets.loadFixture(spreadsheet);
  env.activeSpreadsheetId = () => ss.getId();
  if (selection === 'data') {
    const sheet = ss._activeSheet;
    const { lastRow, lastCol } = sheet._contentExtent();
    sheet._active = { row: 1, col: 1, numRows: Math.max(1, lastRow), numCols: Math.max(1, lastCol) };
  } else if (typeof selection === 'string') {
    ss.setActiveSelection(selection);
  }

  // Typed stand-ins for every other documented global service.
  const model = loadApiModel();
  const globals = {};
  for (const [name, iface] of Object.entries(model.globals)) {
    if (name === 'console' || name === 'Date2') continue;
    globals[name] = typed(iface);
  }
  globals.MimeType = typed('Base.MimeType', { ...MIME_TYPES });
  Object.assign(globals, {
    SpreadsheetApp: sheets.SpreadsheetApp,
    PropertiesService: services.PropertiesService,
    CacheService: services.CacheService,
    LockService: services.LockService,
    Session: services.Session,
    Utilities: services.Utilities,
    Logger: services.Logger,
    console: services.console,
    ScriptApp: services.ScriptApp,
    MailApp: services.MailApp,
    GmailApp: services.GmailApp,
    DriveApp: services.DriveApp,
    UrlFetchApp: services.UrlFetchApp,
    LanguageApp: services.LanguageApp,
    Browser: services.Browser,
    HtmlService: services.HtmlService,
    DocumentApp: services.DocumentApp,
    FormApp: services.FormApp,
    CalendarApp: services.CalendarApp,
  });

  // Advanced services exist only when enabled in the manifest.
  for (const svc of manifest?.dependencies?.enabledAdvancedServices ?? []) {
    globals[svc.userSymbol] = deepRecorder(svc.userSymbol, state, realm);
  }

  // Authorization gates.
  for (const [name, svc] of Object.entries(globals)) {
    if (!svc || (typeof svc !== 'object' && typeof svc !== 'function')) continue;
    globals[name] = new Proxy(svc, {
      get(t, key, receiver) {
        const v = Reflect.get(t, key, receiver);
        if (typeof key === 'symbol' || typeof v !== 'function') return v;
        const mode = env.authMode;
        if (mode === 'NONE') {
          const allowed = ALLOWED_IN_NONE[name];
          if (allowed !== '*' && !(allowed ?? []).includes(key)) {
            return () => {
              throw env.gasError(`You do not have permission to call ${name}.${key}. onOpen ran in AuthMode.NONE (the add-on is installed but has not been used in this file yet), where only menus can be created.`);
            };
          }
        } else if (mode === 'LIMITED') {
          const blocked = BLOCKED_IN_LIMITED[name];
          if (blocked === '*' || (blocked ?? []).includes(key)) {
            return () => {
              throw env.gasError(`You do not have permission to call ${name}.${key}. Simple triggers run in AuthMode.LIMITED and cannot use services that require authorization; use an installable trigger instead.`);
            };
          }
        }
        return v;
      },
    });
  }
  // Ui dialogs are not available in AuthMode.NONE either.
  const rawUi = sheets.ui;
  const gatedUi = new Proxy(rawUi, {
    get(t, key, receiver) {
      const v = Reflect.get(t, key, receiver);
      if (env.authMode === 'NONE' && typeof v === 'function' && ['alert', 'prompt', 'showSidebar', 'showModalDialog', 'showModelessDialog', 'showDialog'].includes(key)) {
        return () => {
          throw env.gasError(`You do not have permission to call Ui.${key} in AuthMode.NONE.`);
        };
      }
      return v;
    },
  });
  const rawGetUi = sheets.SpreadsheetApp.getUi;
  void rawGetUi;
  Object.defineProperty(sheets.SpreadsheetApp, 'getUi', { value: () => gatedUi, configurable: true, writable: true });

  Object.assign(sandbox, globals);

  const serverFiles = fs.existsSync(srcDir) ? fs.readdirSync(srcDir).filter(f => /\.(gs|js)$/.test(f)).sort() : [];
  const rt = {
    srcDir,
    context,
    env,
    state,
    manifest,
    spreadsheet: ss,
    sheetsService: sheets,
    loadError: null,
    load() {
      for (const f of serverFiles) {
        vm.runInContext(fs.readFileSync(path.join(srcDir, f), 'utf8'), context, { filename: path.join(srcDir, f), timeout: 10000 });
      }
      return rt;
    },
    hasFunction: name => typeof sandbox[name] === 'function',
    isPublicFunction: name => typeof sandbox[name] === 'function' && !String(name).endsWith('_'),
    functionNames: () => Object.keys(sandbox).filter(k => typeof sandbox[k] === 'function' && !(k in globals)),
    setAuthMode(mode) {
      env.authMode = mode;
    },
    /** Call a server function with a 20 s timeout. */
    call(name, ...args) {
      if (typeof sandbox[name] !== 'function') {
        const e = new realm.Error(`Script function not found: ${name}`);
        e.name = 'ReferenceError';
        throw e;
      }
      sandbox.__rtArgs = args;
      try {
        return vm.runInContext(`${name}.apply(undefined, __rtArgs)`, context, { timeout: 20000 });
      } finally {
        delete sandbox.__rtArgs;
      }
    },
    /** Call like google.script.run does: JSON arguments in, serializable value out (null if it contains a Date). */
    callFromClient(name, ...args) {
      if (!rt.isPublicFunction(name)) {
        const e = new Error(`google.script.run.${name} is not a function (no public server function named ${name})`);
        e.name = 'TypeError';
        throw e;
      }
      const cloned = realm.JSON.parse(JSON.stringify(args));
      const result = rt.call(name, ...cloned);
      const problems = findClientSerializationProblems(result);
      if (problems.length) {
        state.clientProblems.push({ fn: name, problems });
        return null;
      }
      return result === undefined ? undefined : JSON.parse(JSON.stringify(result));
    },
    eval: code => vm.runInContext(code, context, { timeout: 20000 }),
    openEvent(mode = env.authMode) {
      const e = { authMode: enumObject('Script.AuthMode')[mode] };
      if (mode !== 'NONE') {
        e.source = sheets.SpreadsheetApp.getActiveSpreadsheet();
        e.user = services.makeUser(user.email);
      }
      return e;
    },
    installEvent(mode = 'FULL') {
      return { authMode: enumObject('Script.AuthMode')[mode] };
    },
    /** Run onOpen in a given auth mode, then restore the previous mode. */
    open(mode = 'FULL') {
      const prev = env.authMode;
      env.authMode = mode;
      try {
        if (rt.hasFunction('onOpen')) rt.call('onOpen', rt.openEvent(mode));
      } finally {
        env.authMode = prev;
      }
      return rt.menuItems();
    },
    /** Simulate a user edit: writes the value, then runs onEdit (simple trigger, LIMITED). */
    edit(a1, value, { oldValue } = {}) {
      const range = sheets.SpreadsheetApp.getActiveSpreadsheet().getRange(a1);
      const previous = oldValue ?? range.getValue();
      range.setValue(value);
      const e = { authMode: enumObject('Script.AuthMode').LIMITED, range, source: sheets.SpreadsheetApp.getActiveSpreadsheet(), value: range.getValue(), oldValue: previous, user: services.makeUser(user.email) };
      if (rt.hasFunction('onEdit')) {
        const prev = env.authMode;
        env.authMode = 'LIMITED';
        try {
          rt.call('onEdit', e);
        } finally {
          env.authMode = prev;
        }
      }
      for (const t of state.triggers) {
        if (String(t.getEventType()) === 'ON_EDIT' && rt.hasFunction(t.getHandlerFunction())) rt.call(t.getHandlerFunction(), { ...e, authMode: enumObject('Script.AuthMode').FULL, triggerUid: t.getUniqueId() });
      }
      return e;
    },
    menuItems() {
      const menu = [...state.menus].reverse().find(m => m.isAddon) ?? state.menus[state.menus.length - 1];
      if (!menu) return [];
      const flat = [];
      const visit = items => items.forEach(i => (i.submenu ? visit(i.items) : i.functionName && flat.push({ caption: i.caption, functionName: i.functionName })));
      visit(menu.items);
      return flat;
    },
    lastUi: () => state.ui[state.ui.length - 1] ?? null,
    sheet: name => {
      const s = ss._sheets.find(x => x._name === name);
      if (!s) throw new Error(`No sheet named ${name}`);
      return s;
    },
    sheetNames: () => ss._sheets.map(s => s._name),
    /** Host-side 2-D values of a sheet's data range (Dates stay Dates). */
    values(name) {
      const s = rt.sheet(name);
      const { lastRow, lastCol } = s._contentExtent();
      const out = [];
      for (let r = 1; r <= lastRow; r++) {
        const row = [];
        for (let c = 1; c <= lastCol; c++) row.push(s._cellValue(r, c));
        out.push(row);
      }
      return out;
    },
    formulas(name) {
      const s = rt.sheet(name);
      return [...s._formulas.entries()].map(([k, f]) => ({ row: Math.floor(k / 100000), col: k % 100000, formula: f }));
    },
    setValues(name, rows) {
      let s = ss._sheets.find(x => x._name === name);
      if (!s) {
        sheets.SpreadsheetApp.getActiveSpreadsheet().insertSheet(name);
        s = ss._sheets.find(x => x._name === name);
      }
      rows.forEach((row, i) => row.forEach((v, j) => new sheets.MockRange(s, i + 1, j + 1, 1, 1)._writeCell(i + 1, j + 1, v)));
    },
    select(a1) {
      sheets.SpreadsheetApp.getActiveSpreadsheet().setActiveSelection(a1);
    },
  };

  if (load) {
    try {
      rt.load();
    } catch (e) {
      rt.loadError = e;
    }
  }
  return rt;
}

/** A permissive recorder for advanced services (Drive, Sheets, Gmail...): any call chain works. */
function deepRecorder(name, state, realm) {
  const make = pathParts =>
    new Proxy(function () {}, {
      get(_t, key) {
        if (typeof key === 'symbol' || key === 'then') return undefined;
        return make([...pathParts, key]);
      },
      apply(_t, _this, args) {
        state.apiCalls.push({ iface: `${name}(advanced)`, method: pathParts.join('.'), args: args.length });
        return Object.assign(new realm.Object(), { items: new realm.Array(), files: new realm.Array(), id: 'mock-id' });
      },
    });
  return make([]);
}

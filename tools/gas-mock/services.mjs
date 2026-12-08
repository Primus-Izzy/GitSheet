/**
 * Mock Apps Script services other than SpreadsheetApp.
 */
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import zlib from 'node:zlib';
import vm from 'node:vm';
import { isDate, scriptedResponse } from './spreadsheet.mjs';

// ---------------------------------------------------------------------------
// Dates
// ---------------------------------------------------------------------------

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

function safeTz(tz) {
  try {
    new Intl.DateTimeFormat('en-US', { timeZone: tz });
    return tz;
  } catch {
    return 'UTC';
  }
}

export function zonedParts(date, tz) {
  const fmt = new Intl.DateTimeFormat('en-US', {
    timeZone: safeTz(tz),
    year: 'numeric',
    month: 'numeric',
    day: 'numeric',
    hour: 'numeric',
    minute: 'numeric',
    second: 'numeric',
    hourCycle: 'h23',
    weekday: 'short',
  });
  const parts = Object.fromEntries(fmt.formatToParts(date).map(p => [p.type, p.value]));
  const y = Number(parts.year);
  const mo = Number(parts.month);
  const d = Number(parts.day);
  const h = Number(parts.hour) % 24;
  const mi = Number(parts.minute);
  const s = Number(parts.second);
  const ms = date.getUTCMilliseconds();
  const asUtc = Date.UTC(y, mo - 1, d, h, mi, s, ms);
  const offsetMin = Math.round((asUtc - date.getTime()) / 60000);
  const wd = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'].indexOf(parts.weekday);
  return { y, mo, d, h, mi, s, ms, offsetMin, wd };
}

/** Date for a wall-clock time in a time zone. */
export function zonedTime(y, mo, d, h, mi, s, tz) {
  let guess = Date.UTC(y, mo - 1, d, h, mi, s);
  for (let i = 0; i < 3; i++) {
    const off = zonedParts(new Date(guess), tz).offsetMin;
    guess = Date.UTC(y, mo - 1, d, h, mi, s) - off * 60000;
  }
  return new Date(guess);
}

/** Java SimpleDateFormat subset, as used by Utilities.formatDate. */
export function formatDate(date, tz, pattern, gasError = m => new Error(m)) {
  if (!isDate(date) || Number.isNaN(date.getTime())) throw gasError('Invalid argument: date');
  if (typeof pattern !== 'string') throw gasError('Invalid argument: format');
  const p = zonedParts(new Date(date.getTime()), tz);
  const pad = (n, w) => String(Math.abs(n)).padStart(w, '0');
  const offset = (sep, short) => {
    const sign = p.offsetMin >= 0 ? '+' : '-';
    const a = Math.abs(p.offsetMin);
    return short ? `${sign}${pad(Math.floor(a / 60), 2)}` : `${sign}${pad(Math.floor(a / 60), 2)}${sep}${pad(a % 60, 2)}`;
  };
  let out = '';
  for (let i = 0; i < pattern.length; ) {
    const ch = pattern[i];
    if (ch === "'") {
      const end = pattern.indexOf("'", i + 1);
      if (end === i + 1) {
        out += "'";
        i += 2;
        continue;
      }
      out += pattern.slice(i + 1, end < 0 ? pattern.length : end);
      i = end < 0 ? pattern.length : end + 1;
      continue;
    }
    if (!/[A-Za-z]/.test(ch)) {
      out += ch;
      i++;
      continue;
    }
    let n = 1;
    while (pattern[i + n] === ch) n++;
    i += n;
    switch (ch) {
      case 'y':
      case 'Y':
        out += n === 2 ? pad(p.y % 100, 2) : pad(p.y, n);
        break;
      case 'M':
      case 'L':
        out += n >= 4 ? MONTHS[p.mo - 1] : n === 3 ? MONTHS[p.mo - 1].slice(0, 3) : pad(p.mo, n);
        break;
      case 'd':
        out += pad(p.d, n);
        break;
      case 'D': {
        const doy = Math.floor((Date.UTC(p.y, p.mo - 1, p.d) - Date.UTC(p.y, 0, 1)) / 86400000) + 1;
        out += pad(doy, n);
        break;
      }
      case 'E':
        out += n >= 4 ? DAYS[p.wd] : DAYS[p.wd].slice(0, 3);
        break;
      case 'u':
        out += String(p.wd === 0 ? 7 : p.wd);
        break;
      case 'a':
        out += p.h < 12 ? 'AM' : 'PM';
        break;
      case 'H':
        out += pad(p.h, n);
        break;
      case 'k':
        out += pad(p.h === 0 ? 24 : p.h, n);
        break;
      case 'K':
        out += pad(p.h % 12, n);
        break;
      case 'h':
        out += pad(p.h % 12 === 0 ? 12 : p.h % 12, n);
        break;
      case 'm':
        out += pad(p.mi, n);
        break;
      case 's':
        out += pad(p.s, n);
        break;
      case 'S':
        out += pad(p.ms, 3).slice(0, Math.max(n, 3)).padEnd(n, '0');
        break;
      case 'w': {
        const jan1 = new Date(Date.UTC(p.y, 0, 1));
        const doy = Math.floor((Date.UTC(p.y, p.mo - 1, p.d) - jan1.getTime()) / 86400000);
        out += pad(Math.floor((doy + jan1.getUTCDay()) / 7) + 1, n);
        break;
      }
      case 'z': {
        const name = new Intl.DateTimeFormat('en-US', { timeZone: safeTz(tz), timeZoneName: 'short' }).formatToParts(date).find(x => x.type === 'timeZoneName')?.value ?? 'GMT';
        out += name;
        break;
      }
      case 'Z':
        out += offset('', false);
        break;
      case 'X':
        out += p.offsetMin === 0 ? 'Z' : n === 1 ? offset('', true) : n === 2 ? offset('', false) : offset(':', false);
        break;
      default:
        throw gasError('Invalid argument: format');
    }
  }
  return out;
}

/** Parse with a SimpleDateFormat-like pattern (common patterns only). */
export function parseDate(text, tz, pattern) {
  const tokens = [];
  let re = '';
  for (let i = 0; i < pattern.length; ) {
    const ch = pattern[i];
    if (ch === "'") {
      const end = pattern.indexOf("'", i + 1);
      const lit = end === i + 1 ? "'" : pattern.slice(i + 1, end < 0 ? pattern.length : end);
      re += lit.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      i = end < 0 ? pattern.length : end + 1;
      continue;
    }
    if (/[A-Za-z]/.test(ch)) {
      let n = 1;
      while (pattern[i + n] === ch) n++;
      i += n;
      tokens.push({ ch, n });
      if (ch === 'M' && n >= 3) re += '([A-Za-z]+)';
      else if (ch === 'a') re += '([AaPp][Mm])';
      else if (ch === 'E') re += '[A-Za-z]+';
      else re += '(\\d+)';
      if (ch === 'E') tokens.pop();
    } else {
      re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      i++;
    }
  }
  const m = new RegExp(`^${re}$`).exec(String(text).trim());
  if (!m) return null;
  const v = { y: 1970, mo: 1, d: 1, h: 0, mi: 0, s: 0, pm: null };
  tokens.forEach((t, idx) => {
    const raw = m[idx + 1];
    if (t.ch === 'y') v.y = raw.length === 2 ? 2000 + Number(raw) : Number(raw);
    else if (t.ch === 'M') v.mo = t.n >= 3 ? MONTHS.findIndex(x => x.toLowerCase().startsWith(raw.toLowerCase().slice(0, 3))) + 1 : Number(raw);
    else if (t.ch === 'd') v.d = Number(raw);
    else if (t.ch === 'H' || t.ch === 'k') v.h = Number(raw) % 24;
    else if (t.ch === 'h' || t.ch === 'K') v.h = Number(raw) % 12;
    else if (t.ch === 'm') v.mi = Number(raw);
    else if (t.ch === 's') v.s = Number(raw);
    else if (t.ch === 'a') v.pm = raw.toLowerCase() === 'pm';
  });
  if (v.pm === true) v.h += 12;
  return zonedTime(v.y, v.mo, v.d, v.h, v.mi, v.s, tz);
}

// ---------------------------------------------------------------------------
// Services
// ---------------------------------------------------------------------------

export function createServices(env) {
  const { realm, typed, enumObject, state } = env;
  const gasError = env.gasError;

  // ---------- Properties ----------
  const MAX_VALUE = 9 * 1024;
  const MAX_TOTAL = 500 * 1024;
  function makeProperties(store, label) {
    const props = typed('Properties.Properties', {
      getProperty: k => (store.has(String(k)) ? store.get(String(k)) : null),
      setProperty: (k, v) => {
        const value = String(v);
        if (Buffer.byteLength(value) > MAX_VALUE) throw gasError(`Argument too large: value`);
        store.set(String(k), value);
        checkTotal();
        return props;
      },
      getProperties: () => Object.assign(new realm.Object(), Object.fromEntries(store)),
      setProperties: (obj, deleteAllOthers = false) => {
        if (deleteAllOthers) store.clear();
        for (const [k, v] of Object.entries(obj ?? {})) {
          const value = String(v);
          if (Buffer.byteLength(value) > MAX_VALUE) throw gasError(`Argument too large: value`);
          store.set(k, value);
        }
        checkTotal();
        return props;
      },
      deleteProperty: k => (store.delete(String(k)), props),
      deleteAllProperties: () => (store.clear(), props),
      getKeys: () => realm.Array.from([...store.keys()]),
    });
    function checkTotal() {
      let total = 0;
      for (const [k, v] of store) total += k.length + v.length;
      if (total > MAX_TOTAL) throw gasError(`You have exceeded the property storage quota. Please remove some properties and try again.`);
    }
    props._label = label;
    return props;
  }
  const scriptProps = makeProperties(state.properties.script, 'script');
  const userProps = makeProperties(state.properties.user, 'user');
  const docProps = makeProperties(state.properties.document, 'document');
  const PropertiesService = typed('Properties.PropertiesService', {
    getScriptProperties: () => scriptProps,
    getUserProperties: () => userProps,
    getDocumentProperties: () => docProps,
  });

  // ---------- Cache ----------
  function makeCache(store) {
    const now = () => Date.now();
    const live = k => {
      const e = store.get(k);
      if (!e) return null;
      if (e.expires < now()) {
        store.delete(k);
        return null;
      }
      return e.value;
    };
    const cache = typed('Cache.Cache', {
      get: k => live(String(k)),
      getAll: keys => Object.assign(new realm.Object(), Object.fromEntries(keys.map(k => [k, live(String(k))]).filter(([, v]) => v !== null))),
      put: (k, v, ttl = 600) => {
        const value = String(v);
        if (Buffer.byteLength(value) > 100 * 1024) throw gasError('Argument too large: value');
        store.set(String(k), { value, expires: now() + Math.min(ttl, 21600) * 1000 });
      },
      putAll: (obj, ttl = 600) => Object.entries(obj).forEach(([k, v]) => cache.put(k, v, ttl)),
      remove: k => store.delete(String(k)),
      removeAll: keys => keys.forEach(k => store.delete(String(k))),
    });
    return cache;
  }
  const caches = { script: makeCache(new Map()), user: makeCache(new Map()), document: makeCache(new Map()) };
  const CacheService = typed('Cache.CacheService', {
    getScriptCache: () => caches.script,
    getUserCache: () => caches.user,
    getDocumentCache: () => caches.document,
  });

  // ---------- Lock ----------
  function makeLock() {
    let held = false;
    return typed('Lock.Lock', {
      tryLock: () => ((held = true), true),
      waitLock: () => {
        held = true;
      },
      releaseLock: () => {
        held = false;
      },
      hasLock: () => held,
    });
  }
  const LockService = typed('Lock.LockService', {
    getScriptLock: () => makeLock(),
    getUserLock: () => makeLock(),
    getDocumentLock: () => makeLock(),
  });

  // ---------- Session ----------
  const makeUser = email => typed('Base.User', { getEmail: () => email, getUserLoginId: () => email, getUsername: () => email.split('@')[0] });
  env.makeUser = makeUser;
  const Session = typed('Base.Session', {
    getActiveUser: () => makeUser(env.user.email),
    getEffectiveUser: () => makeUser(env.user.effectiveEmail ?? env.user.email),
    getScriptTimeZone: () => env.timeZone,
    getActiveUserLocale: () => env.user.locale ?? 'en',
    getTemporaryActiveUserKey: () => 'temporary-user-key',
    getTimeZone: () => env.timeZone,
  });

  // ---------- Blob ----------
  function toBytes(data, charset) {
    if (data === null || data === undefined) return Buffer.alloc(0);
    if (typeof data === 'string') return Buffer.from(data, charset === 'US_ASCII' ? 'ascii' : 'utf8');
    if (Array.isArray(data) || ArrayBuffer.isView(data)) return Buffer.from(Array.from(data, b => b & 0xff));
    if (data && typeof data.getBytes === 'function') return toBytes(data.getBytes());
    return Buffer.from(String(data));
  }
  const signedBytes = buf => realm.Array.from(Array.from(buf, b => (b > 127 ? b - 256 : b)));
  function newBlob(data, contentType = null, name = null) {
    let bytes = toBytes(data);
    let type = contentType;
    let blobName = name;
    const blob = typed('Base.Blob', {
      _isBlob: true,
      getBytes: () => signedBytes(bytes),
      getDataAsString: charset => bytes.toString(charset && /ascii/i.test(String(charset)) ? 'ascii' : 'utf8'),
      setDataFromString: (s, charset) => ((bytes = toBytes(String(s), charset)), blob),
      setBytes: b => ((bytes = toBytes(b)), blob),
      getContentType: () => type,
      setContentType: t => ((type = t), blob),
      getName: () => blobName,
      setName: n => ((blobName = n), blob),
      getAs: t => newBlob(bytes, String(t), blobName),
      copyBlob: () => newBlob(bytes, type, blobName),
      isGoogleType: () => false,
      getBlob: () => blob,
      _buffer: () => bytes,
    });
    return blob;
  }
  env.newBlob = newBlob;

  // ---------- Utilities ----------
  const DigestAlgorithm = enumObject('Utilities.DigestAlgorithm');
  const digestName = alg => {
    const s = String(alg);
    return { MD2: 'md5', MD5: 'md5', SHA_1: 'sha1', SHA_256: 'sha256', SHA_384: 'sha384', SHA_512: 'sha512' }[s] ?? 'sha256';
  };
  const Utilities = typed('Utilities.Utilities', {
    formatDate: (date, tz, fmt) => formatDate(date, tz, fmt, gasError),
    parseDate: (text, tz, fmt) => {
      const d = parseDate(text, tz, fmt);
      if (!d) throw gasError(`Unparseable date: "${text}"`);
      return new realm.Date(d.getTime());
    },
    formatString: (template, ...args) => {
      let i = 0;
      return String(template).replace(/%([-0]?)(\d*)(?:\.(\d+))?([sdfi%])/g, (m, flag, width, prec, conv) => {
        if (conv === '%') return '%';
        const a = args[i++];
        let s;
        if (conv === 'd' || conv === 'i') s = String(Math.trunc(Number(a)));
        else if (conv === 'f') s = Number(a).toFixed(prec ? Number(prec) : 6);
        else s = String(a);
        const w = Number(width || 0);
        if (flag === '-') return s.padEnd(w);
        if (flag === '0' && conv !== 's') return s.startsWith('-') ? `-${s.slice(1).padStart(w - 1, '0')}` : s.padStart(w, '0');
        return s.padStart(w);
      });
    },
    getUuid: () => crypto.randomUUID(),
    sleep: ms => {
      state.sleeps.push(ms);
      if (ms > 300000) throw gasError('Invalid argument: milliseconds');
    },
    base64Encode: (data, charset) => toBytes(data, charset).toString('base64'),
    base64EncodeWebSafe: (data, charset) => toBytes(data, charset).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
    base64Decode: s => signedBytes(Buffer.from(String(s), 'base64')),
    base64DecodeWebSafe: s => signedBytes(Buffer.from(String(s).replace(/-/g, '+').replace(/_/g, '/'), 'base64')),
    computeDigest: (alg, value, charset) => signedBytes(crypto.createHash(digestName(alg)).update(toBytes(value, charset)).digest()),
    computeHmacSha256Signature: (value, key, charset) => signedBytes(crypto.createHmac('sha256', toBytes(key, charset)).update(toBytes(value, charset)).digest()),
    computeHmacSignature: (alg, value, key, charset) => {
      const name = { HMAC_MD5: 'md5', HMAC_SHA_1: 'sha1', HMAC_SHA_256: 'sha256', HMAC_SHA_384: 'sha384', HMAC_SHA_512: 'sha512' }[String(alg)] ?? 'sha256';
      return signedBytes(crypto.createHmac(name, toBytes(key, charset)).update(toBytes(value, charset)).digest());
    },
    newBlob: (data, contentType, name) => newBlob(data, contentType ?? null, name ?? null),
    parseCsv: (csv, delimiter = ',') => realm.Array.from(parseCsv(String(csv), delimiter).map(r => realm.Array.from(r))),
    jsonStringify: o => JSON.stringify(o),
    jsonParse: s => realm.JSON.parse(String(s)),
    gzip: (blob, name) => newBlob(zlib.gzipSync(blob._buffer ? blob._buffer() : toBytes(blob)), 'application/x-gzip', name ?? null),
    ungzip: blob => newBlob(zlib.gunzipSync(blob._buffer ? blob._buffer() : toBytes(blob))),
    zip: (blobs, name) => newBlob(Buffer.from(blobs.map(b => b.getName()).join('\n')), 'application/zip', name ?? 'archive.zip'),
    unzip: () => new realm.Array(),
  });
  void DigestAlgorithm;

  // ---------- Logger / console ----------
  const fmtArgs = args => args.map(a => (typeof a === 'string' ? a : (() => { try { return JSON.stringify(a); } catch { return String(a); } })())).join(' ');
  const Logger = typed('Base.Logger', {
    log: (...args) => {
      let msg = args[0];
      if (typeof msg === 'string' && args.length > 1 && /%s/.test(msg)) {
        let i = 1;
        msg = msg.replace(/%s/g, () => String(args[i++]));
      } else msg = fmtArgs(args);
      state.logs.push({ level: 'log', message: String(msg) });
      return Logger;
    },
    getLog: () => state.logs.map(l => l.message).join('\n'),
    clear: () => {
      state.logs.length = 0;
    },
  });
  const consoleMock = {};
  for (const level of ['log', 'info', 'warn', 'error', 'debug']) {
    consoleMock[level] = (...args) => state.logs.push({ level, message: fmtArgs(args) });
  }
  consoleMock.time = () => {};
  consoleMock.timeEnd = () => {};
  consoleMock.assert = () => {};
  consoleMock.table = (...args) => state.logs.push({ level: 'log', message: fmtArgs(args) });

  // ---------- ScriptApp ----------
  const EventType = enumObject('Script.EventType');
  const TriggerSource = enumObject('Script.TriggerSource');
  const AuthMode = enumObject('Script.AuthMode');
  let triggerSeq = 0;
  function createTrigger(handler, source, eventType, spec) {
    if (state.triggers.length >= 20) throw gasError('This script has too many triggers. Triggers must be deleted from the script before more can be added.');
    // Editor add-on restrictions: at most hourly, and one trigger of each type per user per document.
    if (spec.everyMinutes) throw gasError('Add-on time-driven triggers can run at most once an hour; use everyHours(1) or less often.');
    if (!spec.sourceId && typeof env.activeSpreadsheetId === 'function') {
      try {
        const docId = env.activeSpreadsheetId();
        Object.defineProperty(spec, 'docId', { value: docId, enumerable: false, writable: true, configurable: true });
      } catch {}
    }
    const docKey = spec.sourceId ?? spec.docId ?? null;
    const sameType = state.triggers.find(t => String(t.getEventType()) === eventType && (t._spec.sourceId ?? t._spec.docId ?? null) === docKey);
    if (sameType) {
      throw gasError(eventType === 'CLOCK' ? 'This add-on has created too many time-based triggers in this document for this Google user account.' : `This add-on has created too many ${eventType.toLowerCase().replace(/_/g, ' ')} triggers in this document for this Google user account.`);
    }
    triggerSeq += 1;
    const id = `trigger-${triggerSeq}`;
    const t = typed('Script.Trigger', {
      _spec: spec,
      getHandlerFunction: () => handler,
      getUniqueId: () => id,
      getEventType: () => EventType[eventType],
      getTriggerSource: () => TriggerSource[source],
      getTriggerSourceId: () => spec.sourceId ?? null,
    });
    state.triggers.push(t);
    return t;
  }
  function triggerBuilder(handler) {
    if (typeof handler !== 'string' && typeof handler !== 'function') throw gasError(`The parameters (${typeof handler}) don't match the method signature for ScriptApp.newTrigger.`);
    const name = typeof handler === 'function' ? handler.name : handler;
    const spec = { handler: name };
    const clock = typed('Script.ClockTriggerBuilder', {
      after: ms => ((spec.after = ms), clock),
      at: d => ((spec.at = d), clock),
      atDate: (y, m, d) => ((spec.atDate = [y, m, d]), clock),
      atHour: h => {
        if (h < 0 || h > 23) throw gasError('Invalid argument: hour');
        spec.atHour = h;
        return clock;
      },
      nearMinute: m => ((spec.nearMinute = m), clock),
      everyMinutes: n => {
        if (![1, 5, 10, 15, 30].includes(n)) throw gasError('The value you passed to everyMinutes() is invalid. It must be one of 1, 5, 10, 15 or 30.');
        spec.everyMinutes = n;
        return clock;
      },
      everyHours: n => {
        if (![1, 2, 4, 6, 8, 12].includes(n)) throw gasError('The value you passed to everyHours() is invalid. It must be one of 1, 2, 4, 6, 8 or 12.');
        spec.everyHours = n;
        return clock;
      },
      everyDays: n => ((spec.everyDays = n), clock),
      everyWeeks: n => ((spec.everyWeeks = n), clock),
      onWeekDay: d => ((spec.onWeekDay = String(d)), clock),
      onMonthDay: d => ((spec.onMonthDay = d), clock),
      inTimezone: tz => ((spec.tz = tz), clock),
      create: () => createTrigger(name, 'CLOCK', 'CLOCK', spec),
    });
    const ssBuilder = typed('Script.SpreadsheetTriggerBuilder', {
      onOpen: () => ((spec.event = 'ON_OPEN'), ssBuilder),
      onEdit: () => ((spec.event = 'ON_EDIT'), ssBuilder),
      onChange: () => ((spec.event = 'ON_CHANGE'), ssBuilder),
      onFormSubmit: () => ((spec.event = 'ON_FORM_SUBMIT'), ssBuilder),
      create: () => {
        if (!spec.event) throw gasError('The trigger is missing an event type: call onOpen(), onEdit(), onChange() or onFormSubmit() before create().');
        return createTrigger(name, 'SPREADSHEETS', spec.event, spec);
      },
    });
    const formBuilder = typed('Script.FormTriggerBuilder', {
      onFormSubmit: () => ((spec.event = 'ON_FORM_SUBMIT'), formBuilder),
      onOpen: () => ((spec.event = 'ON_OPEN'), formBuilder),
      create: () => createTrigger(name, 'FORMS', spec.event ?? 'ON_FORM_SUBMIT', spec),
    });
    const docBuilder = typed('Script.DocumentTriggerBuilder', {
      onOpen: () => ((spec.event = 'ON_OPEN'), docBuilder),
      create: () => createTrigger(name, 'DOCUMENTS', 'ON_OPEN', spec),
    });
    const calBuilder = typed('Script.CalendarTriggerBuilder', {
      onEventUpdated: () => ((spec.event = 'ON_EVENT_UPDATED'), calBuilder),
      create: () => createTrigger(name, 'CALENDAR', 'ON_EVENT_UPDATED', spec),
    });
    return typed('Script.TriggerBuilder', {
      timeBased: () => clock,
      forSpreadsheet: ss => ((spec.sourceId = typeof ss === 'string' ? ss : ss?.getId?.()), ssBuilder),
      forForm: f => ((spec.sourceId = typeof f === 'string' ? f : f?.getId?.()), formBuilder),
      forDocument: d => ((spec.sourceId = typeof d === 'string' ? d : d?.getId?.()), docBuilder),
      forUserCalendar: email => ((spec.sourceId = email), calBuilder),
    });
  }
  const ScriptApp = typed('Script.ScriptApp', {
    AuthMode,
    newTrigger: handler => triggerBuilder(handler),
    getProjectTriggers: () => realm.Array.from(state.triggers),
    getUserTriggers: doc => {
      if (!doc || typeof doc.getId !== 'function') return realm.Array.from(state.triggers);
      const id = doc.getId();
      return realm.Array.from(state.triggers.filter(t => {
        const key = t._spec.sourceId ?? t._spec.docId;
        return key === undefined || key === null || key === id;
      }));
    },
    getScriptTriggers: () => realm.Array.from(state.triggers),
    deleteTrigger: t => {
      const i = state.triggers.indexOf(t);
      if (i >= 0) state.triggers.splice(i, 1);
    },
    getScriptId: () => 'mock-script-id',
    getOAuthToken: () => 'mock-oauth-token',
    getIdentityToken: () => 'mock-identity-token',
    getService: () => typed('Script.Service', { getUrl: () => 'https://script.google.com/macros/s/mock-deployment/exec', isEnabled: () => true }),
    getAuthorizationInfo: () =>
      typed('Script.AuthorizationInfo', {
        getAuthorizationStatus: () => enumObject('Script.AuthorizationStatus').NOT_REQUIRED,
        getAuthorizationUrl: () => null,
        getAuthorizedScopes: () => new realm.Array(),
      }),
    requireScopes: () => undefined,
    requireAllScopes: () => undefined,
    invalidateAuth: () => undefined,
  });

  // ---------- Mail ----------
  const EMAIL_RE = /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/;
  function validateRecipients(list, field = 'to') {
    const raw = String(list ?? '');
    if (field === 'to' && !raw.trim()) throw gasError('Failed to send email: no recipient');
    for (const part of raw.split(',').map(s => s.trim()).filter(Boolean)) {
      const addr = /<([^>]+)>/.exec(part)?.[1] ?? part;
      if (!EMAIL_RE.test(addr)) throw gasError(`Invalid email: ${addr}`);
    }
  }
  function recordEmail(service, args) {
    let msg;
    if (args.length === 1 && typeof args[0] === 'object') msg = { ...args[0] };
    else {
      const [to, subject, body, options = {}] = args;
      msg = { to, subject, body, ...options };
    }
    validateRecipients(msg.to, 'to');
    if (msg.cc) validateRecipients(msg.cc, 'cc');
    if (msg.bcc) validateRecipients(msg.bcc, 'bcc');
    if (msg.subject === undefined || msg.subject === null) msg.subject = '';
    if (env.mailQuota <= 0) throw gasError('Service invoked too many times for one day: email.', { misuse: false });
    env.mailQuota -= 1;
    state.emails.push({ service, to: String(msg.to), subject: String(msg.subject), body: msg.body === undefined ? '' : String(msg.body), htmlBody: msg.htmlBody, cc: msg.cc, bcc: msg.bcc, name: msg.name, replyTo: msg.replyTo, attachments: msg.attachments ? msg.attachments.length : 0 });
  }
  const MailApp = typed('Mail.MailApp', {
    sendEmail: (...args) => recordEmail('MailApp', args),
    getRemainingDailyQuota: () => env.mailQuota,
  });
  const GmailApp = typed('Gmail.GmailApp', {
    sendEmail: (...args) => {
      recordEmail('GmailApp', args);
      return GmailApp;
    },
    createDraft: (to, subject, body, options = {}) => {
      validateRecipients(to);
      const draft = { to, subject, body, ...options };
      state.drafts.push(draft);
      return typed('Gmail.GmailDraft', {
        getId: () => `draft-${state.drafts.length}`,
        send: () => (recordEmail('GmailApp', [to, subject, body, options]), typed('Gmail.GmailMessage')),
        deleteDraft: () => undefined,
      });
    },
    getAliases: () => new realm.Array(),
    search: () => new realm.Array(),
    getInboxThreads: () => new realm.Array(),
    getUserLabelByName: () => null,
    getRemainingDailyQuota: () => env.mailQuota,
  });

  // ---------- Drive ----------
  const driveFiles = new Map();
  let driveSeq = 0;
  const rootFolder = { id: 'root-folder', name: 'My Drive', mimeType: 'application/vnd.google-apps.folder', parents: [], isFolder: true };
  driveFiles.set(rootFolder.id, rootFolder);
  function registerDriveFile(spec) {
    const f = { parents: [rootFolder.id], created: new Date(), updated: new Date(), description: '', starred: false, trashed: false, sharing: null, editors: [], viewers: [], ...spec };
    driveFiles.set(f.id, f);
    return f;
  }
  env.registerDriveFile = registerDriveFile;
  const fileIterator = list => {
    let i = 0;
    return typed('Drive.FileIterator', {
      hasNext: () => i < list.length,
      next: () => {
        if (i >= list.length) throw gasError('Cannot retrieve the next object: iterator has reached the end.');
        return list[i++];
      },
      getContinuationToken: () => null,
    });
  };
  const folderIterator = list => {
    let i = 0;
    return typed('Drive.FolderIterator', {
      hasNext: () => i < list.length,
      next: () => {
        if (i >= list.length) throw gasError('Cannot retrieve the next object: iterator has reached the end.');
        return list[i++];
      },
      getContinuationToken: () => null,
    });
  };
  function driveObj(f) {
    if (f._proxy) return f._proxy;
    const emailOf = e => String(e?.getEmail?.() ?? e).trim();
    const impl = {
      getId: () => f.id,
      getName: () => f.name,
      setName: n => ((f.name = String(n)), f._proxy),
      getUrl: () => f.url ?? (f.isFolder ? `https://drive.google.com/drive/folders/${f.id}` : `https://drive.google.com/file/d/${f.id}/view`),
      getMimeType: () => f.mimeType,
      getDescription: () => f.description,
      setDescription: d => ((f.description = String(d)), f._proxy),
      getDateCreated: () => new realm.Date(f.created.getTime()),
      getLastUpdated: () => new realm.Date(f.updated.getTime()),
      getSize: () => (f.blob ? f.blob._buffer().length : 0),
      getOwner: () => {
        if (f.owner === null) return null;
        if (typeof f.owner === 'string' && f.owner) return makeUser(f.owner);
        return makeUser(env.user.email);
      },
      getEditors: () => realm.Array.from(f.editors.map(makeUser)),
      getViewers: () => realm.Array.from(f.viewers.map(makeUser)),
      addEditor: e => {
        const email = emailOf(e);
        if (!f.editors.includes(email)) f.editors.push(email);
        f.viewers = f.viewers.filter(v => v !== email);
        state.sharing.push({ file: f.id, role: 'editor', user: email });
        return f._proxy;
      },
      addViewer: e => {
        const email = emailOf(e);
        if (f.editors.includes(email) || f.viewers.includes(email)) return f._proxy;
        f.viewers.push(email);
        state.sharing.push({ file: f.id, role: 'viewer', user: email });
        return f._proxy;
      },
      addEditors: list => (list.forEach(e => impl.addEditor(e)), f._proxy),
      addViewers: list => (list.forEach(e => impl.addViewer(e)), f._proxy),
      removeEditor: e => {
        const email = emailOf(e);
        const wasEditor = f.editors.includes(email);
        const wasViewer = f.viewers.includes(email);
        f.editors = f.editors.filter(x => x !== email);
        f.viewers = f.viewers.filter(x => x !== email);
        if (wasEditor || wasViewer) state.removedSharing.push({ file: f.id, role: 'editor', user: email });
        return f._proxy;
      },
      removeViewer: e => {
        const email = emailOf(e);
        if (f.editors.includes(email)) return f._proxy;
        if (!f.viewers.includes(email)) return f._proxy;
        f.viewers = f.viewers.filter(x => x !== email);
        state.removedSharing.push({ file: f.id, role: 'viewer', user: email });
        return f._proxy;
      },
      setSharing: (access, permission) => {
        f.sharing = { access: String(access), permission: String(permission) };
        state.sharing.push({ file: f.id, access: String(access), permission: String(permission) });
        return f._proxy;
      },
      getSharingAccess: () => enumObject('Drive.Access')[f.sharing?.access ?? 'PRIVATE'],
      getSharingPermission: () => enumObject('Drive.Permission')[f.sharing?.permission ?? 'NONE'],
      isTrashed: () => f.trashed,
      setTrashed: t => ((f.trashed = !!t), f._proxy),
      isStarred: () => f.starred,
      setStarred: s => ((f.starred = !!s), f._proxy),
      getParents: () => folderIterator(f.parents.map(id => driveObj(driveFiles.get(id))).filter(Boolean)),
      moveTo: folder => ((f.parents = [folder.getId()]), f._proxy),
      makeCopy: (nameOrFolder, maybeFolder) => {
        const name = typeof nameOrFolder === 'string' ? nameOrFolder : `Copy of ${f.name}`;
        const folder = typeof nameOrFolder === 'object' ? nameOrFolder : maybeFolder;
        driveSeq += 1;
        const copy = registerDriveFile({ ...f, _proxy: undefined, id: `drive-file-${driveSeq}`, name, parents: [folder?.getId?.() ?? rootFolder.id] });
        state.created.push({ type: 'driveCopy', id: copy.id, name });
        return driveObj(copy);
      },
      getBlob: () => f.blob ?? newBlob('', f.mimeType, f.name),
      getAs: t => (f.blob ?? newBlob('', f.mimeType, f.name)).getAs(t),
      getDownloadUrl: () => `https://drive.google.com/uc?id=${f.id}&export=download`,
      getThumbnail: () => newBlob('', 'image/png', 'thumbnail.png'),
    };
    if (f.isFolder) {
      Object.assign(impl, {
        createFile: (...args) => createFile(args, f.id),
        createFolder: name => createFolder(name, f.id),
        getFiles: () => fileIterator(children(f.id, false)),
        getFolders: () => folderIterator(children(f.id, true)),
        getFilesByName: name => fileIterator(children(f.id, false).filter(x => x.getName() === name)),
        getFoldersByName: name => folderIterator(children(f.id, true).filter(x => x.getName() === name)),
        getFilesByType: type => fileIterator(children(f.id, false).filter(x => x.getMimeType() === String(type))),
        searchFiles: () => fileIterator(children(f.id, false)),
        searchFolders: () => folderIterator(children(f.id, true)),
        addFile: file => (driveFiles.get(file.getId())?.parents.push(f.id), f._proxy),
        removeFile: () => f._proxy,
      });
    }
    f._proxy = typed(f.isFolder ? 'Drive.Folder' : 'Drive.File', impl);
    return f._proxy;
  }
  const children = (parentId, folders) => [...driveFiles.values()].filter(x => x.parents.includes(parentId) && !!x.isFolder === folders && !x.trashed).map(driveObj);
  function createFile(args, parentId = rootFolder.id) {
    let name;
    let blob;
    let mime;
    if (args.length === 1 && args[0] && typeof args[0].getBytes === 'function') {
      blob = args[0];
      name = blob.getName() ?? 'Untitled';
      mime = blob.getContentType() ?? 'application/octet-stream';
    } else {
      [name, blob, mime] = args;
      mime = mime ?? 'text/plain';
      blob = newBlob(blob ?? '', mime, name);
    }
    driveSeq += 1;
    const f = registerDriveFile({ id: `drive-file-${driveSeq}`, name: String(name), mimeType: String(mime), blob, parents: [parentId] });
    state.created.push({ type: 'driveFile', id: f.id, name: f.name, mimeType: f.mimeType });
    return driveObj(f);
  }
  function createFolder(name, parentId = rootFolder.id) {
    driveSeq += 1;
    const f = registerDriveFile({ id: `drive-folder-${driveSeq}`, name: String(name), mimeType: 'application/vnd.google-apps.folder', isFolder: true, parents: [parentId] });
    state.created.push({ type: 'driveFolder', id: f.id, name: f.name });
    return driveObj(f);
  }
  const allFiles = folders => [...driveFiles.values()].filter(x => !!x.isFolder === folders && x.id !== rootFolder.id && !x.trashed).map(driveObj);
  const DriveApp = typed('Drive.DriveApp', {
    getRootFolder: () => driveObj(rootFolder),
    createFile: (...args) => createFile(args),
    createFolder: name => createFolder(name),
    getFileById: id => {
      const f = driveFiles.get(String(id));
      if (!f || f.isFolder) throw gasError('No item with the given ID could be found. Or perhaps you do not have permission to access it.', { misuse: false });
      return driveObj(f);
    },
    getFolderById: id => {
      const f = driveFiles.get(String(id));
      if (!f || !f.isFolder) throw gasError('No item with the given ID could be found. Or perhaps you do not have permission to access it.', { misuse: false });
      return driveObj(f);
    },
    getFiles: () => fileIterator(allFiles(false)),
    getFolders: () => folderIterator(allFiles(true)),
    getFilesByName: name => fileIterator(allFiles(false).filter(x => x.getName() === name)),
    getFoldersByName: name => folderIterator(allFiles(true).filter(x => x.getName() === name)),
    getFilesByType: type => fileIterator(allFiles(false).filter(x => x.getMimeType() === String(type))),
    searchFiles: () => fileIterator(allFiles(false)),
    searchFolders: () => folderIterator(allFiles(true)),
    getTrashedFiles: () => fileIterator([]),
    getStorageUsed: () => 1024 * 1024,
    getStorageLimit: () => 15 * 1024 * 1024 * 1024,
    continueFileIterator: () => fileIterator([]),
  });

  // ---------- UrlFetch ----------
  function httpResponse({ code = 200, body = '', headers = {} }) {
    const text = typeof body === 'string' ? body : JSON.stringify(body);
    return typed('URL_Fetch.HTTPResponse', {
      getResponseCode: () => code,
      getContentText: () => text,
      getContent: () => signedBytes(Buffer.from(text)),
      getBlob: () => newBlob(text, headers['Content-Type'] ?? 'text/plain'),
      getAs: t => newBlob(text, t),
      getHeaders: () => Object.assign(new realm.Object(), headers),
      getAllHeaders: () => Object.assign(new realm.Object(), headers),
    });
  }
  function doFetch(url, params = {}) {
    if (typeof url !== 'string' || !/^https?:\/\//.test(url)) throw gasError(`Invalid argument: ${url}`);
    state.fetches.push({ url, method: (params.method ?? 'get').toLowerCase(), payload: params.payload, headers: params.headers });
    const spec = env.fetchHandler ? env.fetchHandler(url, params) : { code: 200, body: '{}' };
    const res = httpResponse(spec ?? { code: 200, body: '{}' });
    const code = res.getResponseCode();
    if (code >= 400 && !params.muteHttpExceptions) {
      throw gasError(`Request failed for ${new URL(url).origin} returned code ${code}. Truncated server response: ${res.getContentText().slice(0, 100)} (use muteHttpExceptions option to examine full response)`, { misuse: false });
    }
    return res;
  }
  const UrlFetchApp = typed('URL_Fetch.UrlFetchApp', {
    fetch: (url, params) => doFetch(url, params),
    fetchAll: requests => realm.Array.from(requests.map(r => (typeof r === 'string' ? doFetch(r) : doFetch(r.url, r)))),
    getRequest: (url, params = {}) => Object.assign(new realm.Object(), { url, method: params.method ?? 'get', ...params }),
  });

  // ---------- Language ----------
  const LanguageApp = typed('Language.LanguageApp', {
    translate: (text, source, target) => {
      state.translations.push({ text, source, target });
      return env.translateHandler ? env.translateHandler(text, source, target) : `[${target}] ${text}`;
    },
  });

  // ---------- Browser (legacy dialogs) ----------
  const Browser = typed('Base.Browser', {
    msgBox: (...args) => {
      state.alerts.push({ title: args.length > 1 ? String(args[0]) : '', prompt: String(args.length > 1 ? args[1] : args[0]), legacy: true });
      return 'ok';
    },
    inputBox: (...args) => {
      state.prompts.push({ prompt: String(args.length > 1 ? args[1] : args[0]), legacy: true });
      return scriptedResponse(env.uiResponses.promptText, String(args.length > 1 ? args[1] : args[0]), env.responseCounters, 'promptText') ?? 'Test input';
    },
  });

  // ---------- Html ----------
  const SandboxMode = enumObject('HTML.SandboxMode');
  function htmlOutput(content = '', meta = {}) {
    let html = String(content);
    let title = meta.title ?? '';
    let width = meta.width ?? null;
    let height = meta.height ?? null;
    const out = typed('HTML.HtmlOutput', {
      _isHtmlOutput: true,
      _file: meta.file ?? null,
      getContent: () => html,
      setContent: c => ((html = String(c)), out),
      append: c => ((html += String(c)), out),
      appendUntrusted: c => ((html += escapeHtml(String(c))), out),
      clear: () => ((html = ''), out),
      getTitle: () => title,
      setTitle: t => ((title = String(t)), out),
      getWidth: () => width,
      setWidth: w => ((width = w), out),
      getHeight: () => height,
      setHeight: h => ((height = h), out),
      setSandboxMode: () => out,
      getSandboxMode: () => SandboxMode.IFRAME,
      setXFrameOptionsMode: () => out,
      addMetaTag: () => out,
      setFaviconUrl: () => out,
      getFaviconUrl: () => null,
      getBlob: () => newBlob(html, 'text/html', title),
      getAs: t => newBlob(html, t, title),
      asTemplate: () => htmlTemplate(html, meta.file),
    });
    return out;
  }
  const escapeHtml = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  function readHtmlFile(name) {
    const file = path.join(env.srcDir, `${name}.html`);
    let exists = false;
    try {
      exists = fs.readdirSync(env.srcDir).includes(`${name}.html`); // case-sensitive like Apps Script
    } catch {
      exists = false;
    }
    if (!exists) throw gasError(`No HTML file named ${name} was found.`);
    return fs.readFileSync(file, 'utf8');
  }
  function compileTemplate(source) {
    let code = 'var __o = [];\n';
    let last = 0;
    const re = /<\?(!=|=)?([\s\S]*?)\?>/g;
    let m;
    while ((m = re.exec(source))) {
      code += `__o.push(${JSON.stringify(source.slice(last, m.index))});\n`;
      const expr = m[2].trim().replace(/;+\s*$/, '');
      if (m[1] === '=') code += `__o.push(__esc(${expr}));\n`;
      else if (m[1] === '!=') code += `__o.push(__raw(${expr}));\n`;
      else code += `${m[2]}\n`;
      last = re.lastIndex;
    }
    code += `__o.push(${JSON.stringify(source.slice(last))});\nreturn __o.join('');`;
    return code;
  }
  function htmlTemplate(source, file = null) {
    const tpl = {};
    const methods = {
      evaluate() {
        const vars = {};
        for (const [k, v] of Object.entries(tpl)) if (!(k in methods)) vars[k] = v;
        const fn = vm.runInContext(`(function(__vars, __esc, __raw){ with (__vars) { ${compileTemplate(source)} } })`, env.context, { filename: `${file ?? 'template'}.html (template)` });
        const esc = v => (v === null || v === undefined ? '' : escapeHtml(String(v)));
        const raw = v => (v === null || v === undefined ? '' : String(v));
        return htmlOutput(fn(vars, esc, raw), { file });
      },
      getCode: () => compileTemplate(source),
      getCodeWithComments: () => compileTemplate(source),
      getRawContent: () => source,
    };
    Object.assign(tpl, methods);
    return typed('HTML.HtmlTemplate', tpl);
  }
  const HtmlService = typed('HTML.HtmlService', {
    createHtmlOutputFromFile: name => htmlOutput(readHtmlFile(String(name)), { file: String(name) }),
    createTemplateFromFile: name => htmlTemplate(readHtmlFile(String(name)), String(name)),
    createTemplate: html => htmlTemplate(String(html?.getContent?.() ?? html)),
    createHtmlOutput: html => htmlOutput(html === undefined ? '' : String(html?.getContent?.() ?? html)),
    getUserAgent: () => 'Mozilla/5.0 (mock)',
  });

  // ---------- Light concrete helpers for document/form/calendar ----------
  let docSeq = 0;
  const DocumentApp = typed('Document.DocumentApp', {
    create: name => {
      docSeq += 1;
      const id = `mock-doc-${docSeq}`;
      state.created.push({ type: 'document', id, name: String(name) });
      registerDriveFile({ id, name: String(name), mimeType: 'application/vnd.google-apps.document' });
      return mockDocument(id, String(name));
    },
    openById: id => mockDocument(String(id), 'Document'),
    openByUrl: url => mockDocument(String(url), 'Document'),
  });
  function mockDocument(id, name) {
    const body = typed('Document.Body', {});
    return typed('Document.Document', {
      getId: () => id,
      getName: () => name,
      getUrl: () => `https://docs.google.com/document/d/${id}/edit`,
      getBody: () => body,
      saveAndClose: () => undefined,
      getAs: t => newBlob('', t, name),
      getBlob: () => newBlob('', 'application/pdf', name),
    });
  }
  let formSeq = 0;
  const FormApp = typed('Forms.FormApp', {
    create: title => {
      formSeq += 1;
      const id = `mock-form-${formSeq}`;
      state.created.push({ type: 'form', id, name: String(title) });
      return mockForm(id, String(title));
    },
    openById: id => mockForm(String(id), 'Form'),
    openByUrl: url => mockForm(String(url), 'Form'),
    getActiveForm: () => null,
  });
  function mockForm(id, title) {
    return typed('Forms.Form', {
      getId: () => id,
      getTitle: () => title,
      getPublishedUrl: () => `https://docs.google.com/forms/d/e/${id}/viewform`,
      getEditUrl: () => `https://docs.google.com/forms/d/${id}/edit`,
      getItems: () => new realm.Array(),
      getResponses: () => new realm.Array(),
    });
  }
  const CalendarApp = typed('Calendar.CalendarApp', {
    getDefaultCalendar: () => mockCalendar('primary'),
    getCalendarById: id => mockCalendar(String(id)),
    getCalendarsByName: name => realm.Array.from([mockCalendar(String(name))]),
  });
  function mockCalendar(id) {
    return typed('Calendar.Calendar', {
      getId: () => id,
      getName: () => id,
      createEvent: (title, start, end, options) => {
        state.calendarEvents.push({ calendar: id, title, start, end, options });
        return typed('Calendar.CalendarEvent', { getId: () => `event-${state.calendarEvents.length}`, getTitle: () => title });
      },
      createAllDayEvent: (title, date, options) => {
        state.calendarEvents.push({ calendar: id, title, date, options, allDay: true });
        return typed('Calendar.CalendarEvent', { getId: () => `event-${state.calendarEvents.length}`, getTitle: () => title });
      },
      getEvents: () => new realm.Array(),
      getEventsForDay: () => new realm.Array(),
    });
  }

  return {
    PropertiesService,
    CacheService,
    LockService,
    Session,
    Utilities,
    Logger,
    console: consoleMock,
    ScriptApp,
    MailApp,
    GmailApp,
    DriveApp,
    UrlFetchApp,
    LanguageApp,
    Browser,
    HtmlService,
    DocumentApp,
    FormApp,
    CalendarApp,
    newBlob,
    makeUser,
    htmlOutput,
  };
}

export function parseCsv(text, delimiter = ',') {
  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else quoted = false;
      } else field += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === delimiter) {
      row.push(field);
      field = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else field += ch;
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

#!/usr/bin/env node
/**
 * Static checks for a Google Sheets editor add-on written in Google Apps Script.
 *
 *   node tools/check-addon.mjs [srcDir] [--json] [--no-types]
 *
 * srcDir defaults to ./src. Exits with code 1 when any error-level finding exists.
 *
 * What it checks (finding codes in brackets):
 *  - server code parses, and HTML <script> blocks parse            [SERVER_SYNTAX, CLIENT_SYNTAX]
 *  - every google.script.run target exists as a public server fn   [RUN_TARGET_*]
 *  - HtmlService file references match real files, case-sensitive  [HTML_FILE_*]
 *  - menu items and installable triggers point at real functions   [MENU_HANDLER_*, TRIGGER_HANDLER_MISSING]
 *  - calls to undefined functions, and browser/Node APIs on server [*_UNDEFINED_CALL, SERVER_ABSENT_API]
 *  - inline onclick="..." handlers reference global functions      [CLIENT_HANDLER_*]
 *  - Apps Script API calls exist (typechecked against the official
 *    @types/google-apps-script definitions)                        [API_*]
 *  - editor add-on structure: onOpen/onInstall/createAddonMenu,
 *    AuthMode.NONE-safe onOpen                                     [ADDON_*]
 *  - appsscript.json manifest, OAuth scopes vs. code usage          [MANIFEST_*, SCOPE_*]
 *  - hard-coded secrets                                            [SECRET]
 *  - innerHTML built from unescaped data                           [XSS_RISK]
 */
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';
import * as acorn from 'acorn';
import * as walk from 'acorn-walk';
import globals from 'globals';

const require = createRequire(import.meta.url);

// ----------------------------------------------------------------------------
// Known globals
// ----------------------------------------------------------------------------

const ES_GLOBALS = new Set([
  ...Object.keys(globals.es2021),
  'undefined',
  'NaN',
  'Infinity',
  'arguments',
  'globalThis',
]);

export const GAS_SERVICES = new Set([
  'SpreadsheetApp', 'DocumentApp', 'SlidesApp', 'FormApp', 'DriveApp', 'GmailApp', 'MailApp',
  'CalendarApp', 'ContactsApp', 'GroupsApp', 'LanguageApp', 'Maps', 'SitesApp', 'UrlFetchApp',
  'HtmlService', 'ContentService', 'PropertiesService', 'CacheService', 'LockService', 'ScriptApp',
  'Session', 'Utilities', 'Logger', 'XmlService', 'Charts', 'CardService', 'ConferenceDataService',
  'DataStudioApp', 'Jdbc', 'Browser', 'console', 'LinearOptimizationService',
]);

export const GAS_ADVANCED = new Set([
  'AdminDirectory', 'AdminReports', 'AdminLicenseManager', 'AdminGroupsSettings', 'Analytics',
  'AnalyticsAdmin', 'AnalyticsData', 'AnalyticsReporting', 'BigQuery', 'Calendar', 'Classroom', 'Docs',
  'Drive', 'DriveActivity', 'DriveLabels', 'Forms', 'Gmail', 'People', 'Sheets', 'Slides', 'Tasks',
  'YouTube', 'YouTubeAnalytics', 'YouTubeContentId', 'Chat', 'TagManager', 'Vault',
]);

const DEPRECATED_SERVICES = {
  ContactsApp: 'ContactsApp was shut down by Google; use the People advanced service.',
  SitesApp: 'SitesApp only works with classic Sites, which Google has shut down.',
  UiApp: 'UiApp was shut down; use HtmlService.',
  DocsList: 'DocsList was shut down; use DriveApp.',
};

/** APIs that do not exist in the Apps Script server runtime. */
const SERVER_ABSENT_ERRORS = new Set([
  'window', 'document', 'localStorage', 'sessionStorage', 'navigator', 'alert', 'confirm', 'prompt',
  'fetch', 'setTimeout', 'setInterval', 'clearTimeout', 'clearInterval', 'requestAnimationFrame',
  'XMLHttpRequest', 'require', 'process', 'module', 'exports', 'Buffer', 'google',
  // Web platform APIs: V8 itself does not provide these and Apps Script does not add them.
  'URL', 'URLSearchParams', 'TextEncoder', 'TextDecoder', 'structuredClone', 'atob', 'btoa',
  'queueMicrotask',
]);
const SERVER_ABSENT_WARNINGS = new Set([]);

const BROWSER_GLOBALS = new Set([...Object.keys(globals.browser), ...ES_GLOBALS, 'google']);

/** Globals defined by common CDN libraries, keyed by a substring of the script URL. */
const CDN_LIBRARY_GLOBALS = [
  [/chart(\.min)?\.js|chart\.js|chartjs/i, ['Chart']],
  [/jquery/i, ['$', 'jQuery']],
  [/sortable/i, ['Sortable']],
  [/qrcode/i, ['QRCode', 'qrcode']],
  [/papaparse/i, ['Papa']],
  [/xlsx|sheetjs/i, ['XLSX']],
  [/moment/i, ['moment']],
  [/lodash/i, ['_']],
  [/d3(\.v\d)?(\.min)?\.js|\/d3@/i, ['d3']],
  [/marked/i, ['marked']],
  [/purify/i, ['DOMPurify']],
  [/tesseract/i, ['Tesseract']],
  [/materialize/i, ['M']],
  [/bootstrap/i, ['bootstrap']],
  [/jspdf/i, ['jspdf', 'jsPDF']],
  [/html2canvas/i, ['html2canvas']],
  [/mermaid/i, ['mermaid']],
  [/vue/i, ['Vue']],
  [/react-dom/i, ['ReactDOM']],
  [/react/i, ['React']],
  [/axios/i, ['axios']],
  [/fuse/i, ['Fuse']],
  [/dayjs/i, ['dayjs']],
  [/gstatic\.com\/charts\/loader/i, ['google']],
];

// ----------------------------------------------------------------------------
// OAuth scopes
// ----------------------------------------------------------------------------

export const SCOPES = {
  currentonly: 'https://www.googleapis.com/auth/spreadsheets.currentonly',
  spreadsheets: 'https://www.googleapis.com/auth/spreadsheets',
  ui: 'https://www.googleapis.com/auth/script.container.ui',
  sendMail: 'https://www.googleapis.com/auth/script.send_mail',
  gmail: 'https://mail.google.com/',
  drive: 'https://www.googleapis.com/auth/drive',
  driveFile: 'https://www.googleapis.com/auth/drive.file',
  external: 'https://www.googleapis.com/auth/script.external_request',
  scriptapp: 'https://www.googleapis.com/auth/script.scriptapp',
  calendar: 'https://www.googleapis.com/auth/calendar',
  documents: 'https://www.googleapis.com/auth/documents',
  forms: 'https://www.googleapis.com/auth/forms',
  presentations: 'https://www.googleapis.com/auth/presentations',
  email: 'https://www.googleapis.com/auth/userinfo.email',
  contacts: 'https://www.googleapis.com/auth/contacts',
  tasks: 'https://www.googleapis.com/auth/tasks',
  analyticsReadonly: 'https://www.googleapis.com/auth/analytics.readonly',
  analytics: 'https://www.googleapis.com/auth/analytics',
  webmastersReadonly: 'https://www.googleapis.com/auth/webmasters.readonly',
  webmasters: 'https://www.googleapis.com/auth/webmasters',
};

const CLASSROOM_SCOPES = [
  'courses', 'courses.readonly', 'rosters', 'rosters.readonly', 'profile.emails', 'profile.photos',
  'coursework.students', 'coursework.students.readonly', 'coursework.me', 'coursework.me.readonly',
  'courseworkmaterials', 'courseworkmaterials.readonly', 'announcements', 'announcements.readonly',
  'topics', 'topics.readonly', 'guardianlinks.students.readonly', 'student-submissions.students.readonly',
].map(x => `https://www.googleapis.com/auth/classroom.${x}`);

/** Google REST hosts called directly with ScriptApp.getOAuthToken(), and the scopes they accept. */
const GOOGLE_API_HOSTS = [
  [/searchconsole\.googleapis\.com|googleapis\.com\/webmasters/, 'Search Console API', [SCOPES.webmastersReadonly, SCOPES.webmasters]],
  [/analyticsdata\.googleapis\.com|analyticsadmin\.googleapis\.com/, 'Google Analytics APIs', [SCOPES.analyticsReadonly, SCOPES.analytics]],
  [/classroom\.googleapis\.com/, 'Classroom API', CLASSROOM_SCOPES],
  [/sheets\.googleapis\.com/, 'Sheets API', [SCOPES.spreadsheets]],
  [/forms\.googleapis\.com/, 'Forms API', [SCOPES.forms, 'https://www.googleapis.com/auth/forms.body', 'https://www.googleapis.com/auth/forms.responses.readonly']],
  [/people\.googleapis\.com/, 'People API', [SCOPES.contacts, 'https://www.googleapis.com/auth/contacts.readonly']],
];

/** Scopes Google classes as "restricted": public apps need a yearly third-party security assessment. */
export const RESTRICTED_SCOPES = new Set([
  'https://mail.google.com/',
  'https://www.googleapis.com/auth/gmail.readonly',
  'https://www.googleapis.com/auth/gmail.modify',
  'https://www.googleapis.com/auth/gmail.metadata',
  'https://www.googleapis.com/auth/drive',
  'https://www.googleapis.com/auth/drive.readonly',
]);

/** Scopes that are always acceptable for any editor add-on (narrower ones may replace broader ones). */
const SCOPE_SUBSUMES = {
  [SCOPES.spreadsheets]: [SCOPES.currentonly],
  [SCOPES.drive]: [SCOPES.driveFile],
  [SCOPES.gmail]: [SCOPES.sendMail],
};

// ----------------------------------------------------------------------------
// Secrets
// ----------------------------------------------------------------------------

const SECRET_PATTERNS = [
  [/AIza[0-9A-Za-z\-_]{35}/, 'Google API key'],
  [/sk-(?:proj-)?[A-Za-z0-9_-]{20,}/, 'OpenAI-style secret key'],
  [/sk-ant-[A-Za-z0-9_-]{20,}/, 'Anthropic API key'],
  [/gh[pousr]_[A-Za-z0-9]{36,}/, 'GitHub token'],
  [/xox[baprs]-[A-Za-z0-9-]{10,}/, 'Slack token'],
  [/-----BEGIN (?:RSA |EC )?PRIVATE KEY-----/, 'private key'],
  [/AKIA[0-9A-Z]{16}/, 'AWS access key'],
  [/ya29\.[0-9A-Za-z\-_]{20,}/, 'Google OAuth access token'],
  [
    /(?:api[_-]?key|apikey|secret|token|password)\s*[:=]\s*['"](?!YOUR|your|<|\$\{|xxx|XXX|\s*['"])[A-Za-z0-9_\-]{16,}['"]/,
    'hard-coded credential',
  ],
];

// ----------------------------------------------------------------------------
// AST helpers
// ----------------------------------------------------------------------------

function parseJs(code, { module = false, comments = null } = {}) {
  return acorn.parse(code, {
    ecmaVersion: 'latest',
    sourceType: module ? 'module' : 'script',
    locations: true,
    allowHashBang: true,
    allowReturnOutsideFunction: false,
    onComment: comments ?? undefined,
  });
}

function insideRanges(ranges, offset) {
  return ranges.some(r => offset >= r.start && offset < r.end);
}

function patternNames(pattern, out = []) {
  if (!pattern) return out;
  switch (pattern.type) {
    case 'Identifier':
      out.push(pattern.name);
      break;
    case 'AssignmentPattern':
      patternNames(pattern.left, out);
      break;
    case 'RestElement':
      patternNames(pattern.argument, out);
      break;
    case 'ArrayPattern':
      pattern.elements.forEach(e => patternNames(e, out));
      break;
    case 'ObjectPattern':
      pattern.properties.forEach(p => patternNames(p.type === 'RestElement' ? p : p.value, out));
      break;
    default:
      break;
  }
  return out;
}

function memberName(node) {
  if (!node) return null;
  if (node.type === 'MemberExpression') {
    if (!node.computed && node.property.type === 'Identifier') return node.property.name;
    if (node.computed && node.property.type === 'Literal') return String(node.property.value);
  }
  return null;
}

function isIdent(node, name) {
  return node && node.type === 'Identifier' && (name === undefined || node.name === name);
}

/** Collect declarations, calls and other facts from a parsed program. */
function collectFacts(ast) {
  const facts = {
    topLevel: new Map(), // name -> { kind, isFunction, line }
    declared: new Set(),
    bareCalls: [], // { name, line }
    identRefs: [], // { name, line } for every Identifier in expression position
    windowAssigned: new Set(),
    memberCalls: [], // { object, method, line, node }
    stringLiterals: [], // { value, line }
    functionsByName: new Map(), // name -> node (any scope)
  };

  for (const stmt of ast.body) {
    if (stmt.type === 'FunctionDeclaration' && stmt.id) {
      facts.topLevel.set(stmt.id.name, { kind: 'function', isFunction: true, line: stmt.loc.start.line });
    } else if (stmt.type === 'ClassDeclaration' && stmt.id) {
      facts.topLevel.set(stmt.id.name, { kind: 'class', isFunction: false, line: stmt.loc.start.line });
    } else if (stmt.type === 'VariableDeclaration') {
      for (const d of stmt.declarations) {
        const isFn = d.init && /Function/.test(d.init.type);
        for (const n of patternNames(d.id)) {
          facts.topLevel.set(n, { kind: stmt.kind, isFunction: !!isFn, line: d.loc.start.line });
        }
      }
    } else if (
      stmt.type === 'ExpressionStatement' &&
      stmt.expression.type === 'AssignmentExpression' &&
      isIdent(stmt.expression.left)
    ) {
      const n = stmt.expression.left.name;
      if (!facts.topLevel.has(n)) {
        facts.topLevel.set(n, {
          kind: 'implicit',
          isFunction: /Function/.test(stmt.expression.right.type),
          line: stmt.loc.start.line,
        });
      }
    }
  }

  walk.fullAncestor(ast, (node, _state, ancestors) => {
    switch (node.type) {
      case 'FunctionDeclaration':
      case 'FunctionExpression':
      case 'ArrowFunctionExpression':
        if (node.id) {
          facts.declared.add(node.id.name);
          facts.functionsByName.set(node.id.name, node);
        }
        node.params.forEach(p => patternNames(p).forEach(n => facts.declared.add(n)));
        break;
      case 'VariableDeclarator':
        patternNames(node.id).forEach(n => facts.declared.add(n));
        if (isIdent(node.id) && node.init && /Function/.test(node.init.type)) {
          facts.functionsByName.set(node.id.name, node.init);
        }
        break;
      case 'ClassDeclaration':
      case 'ClassExpression':
        if (node.id) facts.declared.add(node.id.name);
        break;
      case 'CatchClause':
        patternNames(node.param).forEach(n => facts.declared.add(n));
        break;
      case 'AssignmentExpression': {
        const l = node.left;
        if (isIdent(l)) facts.declared.add(l.name);
        if (
          l.type === 'MemberExpression' &&
          (isIdent(l.object, 'window') || isIdent(l.object, 'globalThis') || isIdent(l.object, 'self'))
        ) {
          const n = memberName(l);
          if (n) facts.windowAssigned.add(n);
        }
        if (isIdent(l) && node.right && /Function/.test(node.right.type)) {
          facts.functionsByName.set(l.name, node.right);
        }
        break;
      }
      case 'CallExpression':
      case 'NewExpression':
        if (isIdent(node.callee)) {
          facts.bareCalls.push({ name: node.callee.name, line: node.loc.start.line });
        } else if (node.callee.type === 'MemberExpression') {
          const method = memberName(node.callee);
          const obj = node.callee.object;
          facts.memberCalls.push({
            object: isIdent(obj) ? obj.name : null,
            method,
            line: node.loc.start.line,
            node,
          });
        }
        break;
      case 'Literal':
        if (typeof node.value === 'string') facts.stringLiterals.push({ value: node.value, line: node.loc.start.line });
        break;
      case 'TemplateLiteral':
        for (const q of node.quasis) {
          facts.stringLiterals.push({ value: q.value.cooked ?? q.value.raw, line: q.loc.start.line });
        }
        break;
      case 'Identifier': {
        const parent = ancestors[ancestors.length - 2];
        if (!parent) break;
        // Skip identifiers that are not references (property keys, member properties, labels).
        if (parent.type === 'MemberExpression' && parent.property === node && !parent.computed) break;
        if ((parent.type === 'Property' || parent.type === 'MethodDefinition' || parent.type === 'PropertyDefinition') && parent.key === node && !parent.computed) {
          if (parent.type !== 'Property' || !parent.shorthand) break;
        }
        if (parent.type === 'LabeledStatement' || parent.type === 'BreakStatement' || parent.type === 'ContinueStatement') break;
        facts.identRefs.push({ name: node.name, line: node.loc.start.line });
        break;
      }
      default:
        break;
    }
  });
  return facts;
}

// ----------------------------------------------------------------------------
// HTML helpers
// ----------------------------------------------------------------------------

function lineOf(text, index) {
  let line = 1;
  for (let i = 0; i < index && i < text.length; i++) if (text.charCodeAt(i) === 10) line++;
  return line;
}

function extractScripts(html) {
  const scripts = [];
  const re = /<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi;
  let m;
  while ((m = re.exec(html))) {
    const attrs = m[1];
    const src = /\bsrc\s*=\s*["']([^"']+)["']/i.exec(attrs)?.[1] ?? null;
    const type = /\btype\s*=\s*["']([^"']+)["']/i.exec(attrs)?.[1]?.toLowerCase() ?? null;
    const contentStart = m.index + m[0].indexOf('>') + 1;
    scripts.push({ src, type, code: m[2], startLine: lineOf(html, contentStart), index: m.index, length: m[0].length });
  }
  return scripts;
}

const JS_TYPES = new Set([null, '', 'text/javascript', 'application/javascript', 'module', 'text/ecmascript']);

/** Replace Apps Script template scriptlets so the remaining JS can be parsed. Keeps line numbers. */
function stripScriptlets(code) {
  return code
    .replace(/<\?!?=([\s\S]*?)\?>/g, m => 'null' + m.replace(/[^\n]/g, '').padEnd(0))
    .replace(/<\?([\s\S]*?)\?>/g, m => m.replace(/[^\n]/g, ''));
}

const HANDLER_NAME_RE = /(?<![\w$.])([A-Za-z_$][\w$]*)\s*\(/g;
const JS_KEYWORDS = new Set([
  'if', 'for', 'while', 'switch', 'return', 'function', 'typeof', 'new', 'catch', 'with', 'do', 'void',
  'delete', 'in', 'of', 'instanceof', 'await', 'yield', 'else', 'case', 'throw', 'super', 'this',
]);

function handlerCallNames(code) {
  const names = new Set();
  let parsed = null;
  try {
    parsed = parseJs(`(function(event){${code}\n})`);
  } catch {
    parsed = null;
  }
  if (parsed) {
    walk.simple(parsed, {
      CallExpression(n) {
        if (isIdent(n.callee)) names.add(n.callee.name);
      },
    });
  } else {
    let m;
    HANDLER_NAME_RE.lastIndex = 0;
    while ((m = HANDLER_NAME_RE.exec(code))) if (!JS_KEYWORDS.has(m[1])) names.add(m[1]);
  }
  return names;
}

// ----------------------------------------------------------------------------
// google.script.run target extraction
// ----------------------------------------------------------------------------

const RUN_MODIFIERS = new Set(['withSuccessHandler', 'withFailureHandler', 'withUserObject']);

function findRunTargets(ast, lineOffset) {
  const aliases = new Set();
  const targets = [];
  const dynamic = [];

  const isRunRoot = node =>
    node &&
    node.type === 'MemberExpression' &&
    memberName(node) === 'run' &&
    node.object.type === 'MemberExpression' &&
    memberName(node.object) === 'script' &&
    isIdent(node.object.object, 'google');

  const isRunChain = node => {
    if (!node) return false;
    if (isRunRoot(node)) return true;
    if (isIdent(node) && aliases.has(node.name)) return true;
    if (node.type === 'CallExpression' && node.callee.type === 'MemberExpression') {
      const m = memberName(node.callee);
      return RUN_MODIFIERS.has(m) && isRunChain(node.callee.object);
    }
    return false;
  };

  // Pass 1: aliases like `const run = google.script.run.withFailureHandler(onError);`
  walk.simple(ast, {
    VariableDeclarator(n) {
      if (isIdent(n.id) && isRunChain(n.init)) aliases.add(n.id.name);
    },
    AssignmentExpression(n) {
      if (isIdent(n.left) && isRunChain(n.right)) aliases.add(n.left.name);
    },
  });

  // Pass 2: calls `<runChain>.fnName(...)`
  walk.fullAncestor(ast, (node, _s, ancestors) => {
    if (node.type !== 'CallExpression' || node.callee.type !== 'MemberExpression') return;
    if (!isRunChain(node.callee.object)) return;
    const name = memberName(node.callee);
    if (name && RUN_MODIFIERS.has(name)) return;
    if (name) {
      targets.push({ name, line: node.loc.start.line + lineOffset });
      return;
    }
    // Dynamic: google.script.run...[fn](...). Resolve the wrapper function's callers.
    const prop = node.callee.property;
    let resolved = false;
    if (isIdent(prop)) {
      for (let i = ancestors.length - 1; i >= 0; i--) {
        const a = ancestors[i];
        if (/Function/.test(a.type)) {
          const idx = a.params.findIndex(p => isIdent(p, prop.name));
          if (idx >= 0) {
            let wrapperName = a.id?.name;
            const parent = ancestors[i - 1];
            if (!wrapperName && parent?.type === 'VariableDeclarator' && isIdent(parent.id)) wrapperName = parent.id.name;
            if (!wrapperName && parent?.type === 'Property' && parent.key) wrapperName = parent.key.name ?? parent.key.value;
            if (!wrapperName && parent?.type === 'AssignmentExpression') wrapperName = memberName(parent.left) ?? parent.left?.name;
            if (wrapperName) {
              dynamic.push({ wrapper: wrapperName, argIndex: idx, line: node.loc.start.line + lineOffset });
              resolved = true;
            }
          }
          break;
        }
      }
    }
    if (!resolved) dynamic.push({ wrapper: null, argIndex: -1, line: node.loc.start.line + lineOffset });
  });

  // Pass 3: calls to wrapper functions with a literal function name.
  for (const d of dynamic) {
    if (!d.wrapper) continue;
    walk.simple(ast, {
      CallExpression(n) {
        const callee = n.callee;
        const calleeName = isIdent(callee) ? callee.name : memberName(callee);
        if (calleeName !== d.wrapper) return;
        const arg = n.arguments[d.argIndex];
        if (arg && arg.type === 'Literal' && typeof arg.value === 'string') {
          targets.push({ name: arg.value, line: n.loc.start.line + lineOffset, viaWrapper: d.wrapper });
          d.resolvedCount = (d.resolvedCount ?? 0) + 1;
        }
      },
    });
  }
  return { targets, dynamic };
}

// ----------------------------------------------------------------------------
// TypeScript-based API check
// ----------------------------------------------------------------------------

let tsCache = null;

function loadTypeScript() {
  if (tsCache) return tsCache;
  let ts;
  try {
    ts = require('typescript');
  } catch {
    return null;
  }
  let typesDir;
  try {
    typesDir = path.dirname(require.resolve('@types/google-apps-script/package.json'));
  } catch {
    return null;
  }
  const gasTypeNames = new Set();
  for (const f of fs.readdirSync(typesDir)) {
    if (!f.endsWith('.d.ts')) continue;
    const text = fs.readFileSync(path.join(typesDir, f), 'utf8');
    for (const m of text.matchAll(/\b(?:interface|class|enum|type)\s+([A-Z]\w*)/g)) gasTypeNames.add(m[1]);
    for (const m of text.matchAll(/declare\s+var\s+(\w+)\s*:/g)) gasTypeNames.add(m[1]);
  }
  tsCache = { ts, typesDir, gasTypeNames, sourceFileCache: new Map() };
  return tsCache;
}

/** Is the call at this diagnostic a call to an Apps Script API (declared in @types/google-apps-script)? */
function isGasCall(program, d) {
  const ts = tsCache.ts;
  const node = findCall(ts, d.file, d.start ?? 0);
  if (!node) return false;
  const sig = program.getTypeChecker().getResolvedSignature(node);
  const decl = sig?.getDeclaration?.() ?? sig?.declaration;
  return !!decl && /google-apps-script/.test(decl.getSourceFile().fileName);
}
function findCall(ts, sf, pos) {
  let found = null;
  const visit = n => {
    if (pos < n.getFullStart() || pos > n.getEnd()) return;
    if (ts.isCallExpression(n)) found = n;
    ts.forEachChild(n, visit);
  };
  visit(sf);
  return found;
}
function calleeText(d) {
  const node = findCall(tsCache.ts, d.file, d.start ?? 0);
  return node ? node.expression.getText(d.file).replace(/\s+/g, '').slice(-60) : 'call';
}

function typeCheckServer(serverFiles, commentRanges = new Map()) {
  const env = loadTypeScript();
  if (!env) return { skipped: 'typescript or @types/google-apps-script not installed', findings: [] };
  const { ts, typesDir, gasTypeNames, sourceFileCache } = env;

  const virtual = new Map();
  for (const f of serverFiles) virtual.set(path.resolve('/__addon__', f.name.replace(/\.gs$/, '.js')), f);

  const options = {
    allowJs: true,
    checkJs: true,
    noEmit: true,
    target: ts.ScriptTarget.ES2020,
    lib: ['lib.es2020.d.ts'],
    types: ['google-apps-script'],
    typeRoots: [path.dirname(typesDir)],
    skipLibCheck: true,
    strict: false,
    noImplicitAny: false,
    maxNodeModuleJsDepth: 0,
  };
  const host = ts.createCompilerHost(options, true);
  const origGetSourceFile = host.getSourceFile.bind(host);
  host.getSourceFile = (fileName, languageVersion, onError, shouldCreate) => {
    const v = virtual.get(path.resolve(fileName));
    if (v) return ts.createSourceFile(fileName, v.text, languageVersion, true, ts.ScriptKind.JS);
    if (sourceFileCache.has(fileName)) return sourceFileCache.get(fileName);
    const sf = origGetSourceFile(fileName, languageVersion, onError, shouldCreate);
    if (sf) sourceFileCache.set(fileName, sf);
    return sf;
  };
  const origFileExists = host.fileExists.bind(host);
  host.fileExists = f => virtual.has(path.resolve(f)) || origFileExists(f);
  const origReadFile = host.readFile.bind(host);
  host.readFile = f => virtual.get(path.resolve(f))?.text ?? origReadFile(f);

  const program = ts.createProgram([...virtual.keys()], options, host);
  const diags = [...program.getSemanticDiagnostics(), ...program.getSyntacticDiagnostics()];
  const findings = [];
  for (const d of diags) {
    if (!d.file) continue;
    const v = virtual.get(path.resolve(d.file.fileName));
    if (!v) continue;
    if (insideRanges(commentRanges.get(v.name) ?? [], d.start ?? 0)) continue; // JSDoc types never fail at runtime
    const { line } = d.file.getLineAndCharacterOfPosition(d.start ?? 0);
    const msg = ts.flattenDiagnosticMessageText(d.messageText, ' ');
    const unknownName = /Cannot find name '([\w$]+)'/.exec(msg)?.[1];
    if (unknownName && (GAS_ADVANCED.has(unknownName) || SERVER_ABSENT_ERRORS.has(unknownName))) continue; // reported by other checks
    const onType = /does not exist on type '(?:typeof )?([\w.]+)'/.exec(msg)?.[1];
    const typeShort = onType?.split('.').pop();
    if ((d.code === 2339 || d.code === 2551) && typeShort && (gasTypeNames.has(typeShort) || onType.startsWith('GoogleAppsScript.'))) {
      findings.push({ severity: 'error', code: 'API_NOT_FOUND', file: v.name, line: line + 1, message: msg });
    } else if ((d.code === 2554 || d.code === 2555) && isGasCall(program, d)) {
      findings.push({ severity: 'warning', code: 'API_ARG_COUNT', file: v.name, line: line + 1, message: `${msg} (${calleeText(d)})` });
    } else if (d.code === 2304 || d.code === 2552) {
      findings.push({ severity: 'error', code: 'API_UNKNOWN_NAME', file: v.name, line: line + 1, message: msg });
    } else if (d.code === 2349 || d.code === 2348) {
      findings.push({ severity: 'warning', code: 'API_NOT_CALLABLE', file: v.name, line: line + 1, message: msg });
    } else if (d.code === 2345 && typeShort === undefined && /GoogleAppsScript|ScriptApp|AuthMode|Interval|Format|Enum/.test(msg)) {
      findings.push({ severity: 'warning', code: 'API_ARG_TYPE', file: v.name, line: line + 1, message: msg });
    }
  }
  return { skipped: null, findings };
}

// ----------------------------------------------------------------------------
// Scope derivation
// ----------------------------------------------------------------------------

/**
 * Work out the OAuth scopes the code needs. Each requirement lists acceptable scopes (narrowest
 * first); the manifest must contain at least one of them, or a broader scope that covers it.
 */
function deriveScopes(usage) {
  const reqs = [];
  const notes = [];
  const need = (because, ...any) => {
    if (!reqs.some(r => r.any[0] === any[0])) reqs.push({ because, any });
  };
  const used = svc => usage.services.has(svc);
  const usedMethod = (svc, ...methods) => methods.some(m => usage.methods.has(`${svc}.${m}`));

  if (used('SpreadsheetApp')) {
    if (usedMethod('SpreadsheetApp', 'openById', 'openByUrl', 'open', 'create')) need('SpreadsheetApp.openById/openByUrl/create', SCOPES.spreadsheets);
    else need('SpreadsheetApp (current file only)', SCOPES.currentonly, SCOPES.spreadsheets);
  }
  if (usage.showsUi || usedMethod('SpreadsheetApp', 'getUi') || used('Browser')) need('menus, sidebars and dialogs', SCOPES.ui);
  if (used('MailApp')) need('MailApp', SCOPES.sendMail, SCOPES.gmail);
  if (used('GmailApp')) {
    need('GmailApp', SCOPES.gmail);
    const onlySend = [...usage.methods].filter(m => m.startsWith('GmailApp.')).every(m => m === 'GmailApp.sendEmail');
    if (onlySend) notes.push('GmailApp is only used to send mail: MailApp.sendEmail needs the narrower script.send_mail scope.');
  }
  if (used('DriveApp')) {
    need('DriveApp', SCOPES.driveFile, SCOPES.drive);
    notes.push('DriveApp: drive.file is enough when the add-on only touches files it created or the user picked; anything else needs full drive (restricted).');
  }
  if (used('Drive')) need('Drive advanced service', SCOPES.driveFile, SCOPES.drive);
  if (used('UrlFetchApp')) need('UrlFetchApp', SCOPES.external);
  if (used('Jdbc')) need('Jdbc (external database connections)', SCOPES.external);
  if (usedMethod('ScriptApp', 'newTrigger', 'getProjectTriggers', 'deleteTrigger', 'getUserTriggers')) need('installable triggers', SCOPES.scriptapp);
  if (used('CalendarApp') || used('Calendar')) need('CalendarApp', SCOPES.calendar);
  if (used('DocumentApp') || used('Docs')) need('DocumentApp', SCOPES.documents);
  if (used('FormApp') || used('Forms')) need('FormApp', SCOPES.forms);
  if (used('SlidesApp') || used('Slides')) need('SlidesApp', SCOPES.presentations);
  if (usedMethod('Session', 'getActiveUser', 'getEffectiveUser')) need('Session.getActiveUser/getEffectiveUser', SCOPES.email);
  if (used('Sheets')) need('Sheets advanced service', SCOPES.spreadsheets);
  if (used('Gmail')) need('Gmail advanced service', SCOPES.gmail);
  if (used('People')) need('People advanced service', SCOPES.contacts);
  if (used('Tasks')) need('Tasks advanced service', SCOPES.tasks);
  if (used('Analytics') || used('AnalyticsAdmin') || used('AnalyticsData') || used('AnalyticsReporting')) {
    need('Google Analytics advanced services', SCOPES.analyticsReadonly, SCOPES.analytics);
  }
  if (used('Classroom')) need('Classroom advanced service', ...CLASSROOM_SCOPES);
  // Direct REST calls to Google APIs authorised with the user's token.
  if (usedMethod('ScriptApp', 'getOAuthToken')) {
    const text = [...(usage.strings ?? [])].join('\n');
    for (const [re, label, scopes] of GOOGLE_API_HOSTS) if (re.test(text)) need(`${label} (REST with ScriptApp.getOAuthToken)`, ...scopes);
  }
  // full spreadsheets access makes the current-only requirement redundant
  if (reqs.some(r => r.any.length === 1 && r.any[0] === SCOPES.spreadsheets)) {
    const i = reqs.findIndex(r => r.any[0] === SCOPES.currentonly);
    if (i >= 0) reqs.splice(i, 1);
  }
  return { requirements: reqs, scopes: new Set(reqs.map(r => r.any[0])), notes };
}

// ----------------------------------------------------------------------------
// Main analysis
// ----------------------------------------------------------------------------

export function analyzeAddon(srcDir, { types = true } = {}) {
  const findings = [];
  const add = (severity, code, file, line, message) => findings.push({ severity, code, file, line, message });

  if (!fs.existsSync(srcDir)) {
    add('error', 'NO_SOURCE', null, null, `Source directory not found: ${srcDir}`);
    return { findings, info: {} };
  }
  const allFiles = fs.readdirSync(srcDir).filter(f => fs.statSync(path.join(srcDir, f)).isFile());
  const read = f => fs.readFileSync(path.join(srcDir, f), 'utf8');
  const serverFiles = allFiles.filter(f => /\.(gs|js)$/.test(f)).map(name => ({ name, text: read(name) }));
  const htmlFiles = allFiles.filter(f => f.endsWith('.html')).map(name => ({ name, text: read(name) }));
  const htmlNames = new Set(htmlFiles.map(f => f.name.replace(/\.html$/, '')));

  if (serverFiles.length === 0) add('error', 'NO_SERVER_CODE', null, null, 'No .gs/.js server files found.');

  // --- secrets (all files) ---
  for (const f of [...serverFiles, ...htmlFiles]) {
    f.text.split('\n').forEach((lineText, i) => {
      for (const [re, label] of SECRET_PATTERNS) {
        if (re.test(lineText)) add('error', 'SECRET', f.name, i + 1, `Possible ${label} committed in source.`);
      }
    });
  }

  // --- server analysis ---
  const server = {
    topLevel: new Map(),
    declared: new Set(),
    services: new Set(),
    methods: new Set(),
    htmlRefs: [],
    menuItems: [],
    triggers: [],
    usesCreateMenu: false,
    usesCreateAddonMenu: false,
    showsUi: false,
    onlyCurrentDoc: false,
    notOnlyCurrentDoc: false,
    externalHosts: new Set(),
    strings: new Set(),
    lines: 0,
  };
  const serverFacts = [];
  const commentRanges = new Map();
  for (const f of serverFiles) {
    server.lines += f.text.split('\n').length;
    if (/@OnlyCurrentDoc/.test(f.text)) server.onlyCurrentDoc = true;
    if (/@NotOnlyCurrentDoc/.test(f.text)) server.notOnlyCurrentDoc = true;
    let ast;
    const comments = [];
    try {
      ast = parseJs(f.text, { comments });
    } catch (e) {
      const hint = /await|Unexpected token/.test(e.message) && /\bawait\b/.test(f.text.split('\n')[(e.loc?.line ?? 1) - 1] ?? '')
        ? ' (await used outside an async function)'
        : '';
      add('error', 'SERVER_SYNTAX', f.name, e.loc?.line ?? null, `Syntax error: ${e.message}${hint}. The whole add-on fails to load.`);
      continue;
    }
    commentRanges.set(f.name, comments.map(c => ({ start: c.start, end: c.end })));
    const facts = collectFacts(ast);
    serverFacts.push({ file: f, ast, facts });
    walk.simple(ast, {
      Function(n) {
        if (n.async) add('warning', 'SERVER_ASYNC', f.name, n.loc.start.line, 'async function on the server: Apps Script services are synchronous, and a Promise is not a value google.script.run can return to the sidebar.');
      },
    });
    for (const [n, v] of facts.topLevel) {
      if (server.topLevel.has(n) && v.kind === 'function' && server.topLevel.get(n).kind === 'function') {
        add('error', 'SERVER_DUPLICATE_FUNCTION', f.name, v.line, `Function ${n}() is declared more than once; only the last one is used.`);
      }
      server.topLevel.set(n, { ...v, file: f.name });
    }
    facts.declared.forEach(n => server.declared.add(n));
  }

  // duplicate top-level function declarations inside one file
  for (const { file, ast } of serverFacts) {
    const seen = new Map();
    for (const stmt of ast.body) {
      if (stmt.type !== 'FunctionDeclaration' || !stmt.id) continue;
      if (seen.has(stmt.id.name)) {
        add('error', 'SERVER_DUPLICATE_FUNCTION', file.name, stmt.loc.start.line, `Function ${stmt.id.name}() is also declared on line ${seen.get(stmt.id.name)}; the later one silently replaces it.`);
      } else seen.set(stmt.id.name, stmt.loc.start.line);
    }
  }

  for (const { file, ast, facts } of serverFacts) {
    const shadowed = n => facts.declared.has(n);
    for (const c of facts.memberCalls) {
      if (c.object && (GAS_SERVICES.has(c.object) || GAS_ADVANCED.has(c.object)) && !shadowed(c.object)) {
        server.services.add(c.object);
        if (c.method) server.methods.add(`${c.object}.${c.method}`);
      }
      if (c.method === 'createMenu') server.usesCreateMenu = true;
      if (c.method === 'createAddonMenu') server.usesCreateAddonMenu = true;
      if (c.method === 'showSidebar' || c.method === 'showModalDialog' || c.method === 'showModelessDialog' || c.method === 'alert' || c.method === 'prompt') {
        if (c.method.startsWith('show')) server.showsUi = true;
      }
      if ((c.method === 'createHtmlOutputFromFile' || c.method === 'createTemplateFromFile') && c.object === 'HtmlService') {
        const arg = c.node.arguments[0];
        const literal = arg && arg.type === 'Literal' && typeof arg.value === 'string' ? arg.value : null;
        let helper = null;
        if (!literal && isIdent(arg)) {
          // Is the argument a parameter of the enclosing top-level function? Then resolve its callers.
          const enclosing = ast.body.find(s => s.type === 'FunctionDeclaration' && s.start <= c.node.start && s.end >= c.node.end);
          const idx = enclosing ? enclosing.params.findIndex(p => isIdent(p, arg.name)) : -1;
          if (idx >= 0) helper = { name: enclosing.id.name, idx };
        }
        server.htmlRefs.push({ fn: c.method, name: literal, helper, file: file.name, line: c.line });
      }
      if (c.method === 'addItem') {
        const [label, handler] = c.node.arguments;
        server.menuItems.push({
          label: label?.type === 'Literal' ? label.value : null,
          handler: handler?.type === 'Literal' && typeof handler.value === 'string' ? handler.value : null,
          file: file.name,
          line: c.line,
        });
      }
      if (c.method === 'newTrigger' && c.object === 'ScriptApp') {
        const arg = c.node.arguments[0];
        server.triggers.push({ handler: arg?.type === 'Literal' ? arg.value : null, file: file.name, line: c.line });
      }
    }
    // Identifier-level service usage (e.g. `const ss = SpreadsheetApp;`)
    for (const r of facts.identRefs) {
      if ((GAS_SERVICES.has(r.name) || GAS_ADVANCED.has(r.name)) && !shadowed(r.name)) server.services.add(r.name);
      if (DEPRECATED_SERVICES[r.name] && !shadowed(r.name)) add('error', 'DEPRECATED_SERVICE', file.name, r.line, DEPRECATED_SERVICES[r.name]);
      if (!shadowed(r.name) && !server.topLevel.has(r.name)) {
        if (SERVER_ABSENT_ERRORS.has(r.name)) add('error', 'SERVER_ABSENT_API', file.name, r.line, `${r.name} does not exist in the Apps Script server runtime.`);
        else if (SERVER_ABSENT_WARNINGS.has(r.name)) add('warning', 'SERVER_ABSENT_API', file.name, r.line, `${r.name} is not available in the Apps Script server runtime.`);
      }
    }
    // Undefined bare calls
    for (const c of facts.bareCalls) {
      const n = c.name;
      if (server.declared.has(n) || server.topLevel.has(n) || ES_GLOBALS.has(n) || GAS_SERVICES.has(n) || GAS_ADVANCED.has(n)) continue;
      if (SERVER_ABSENT_ERRORS.has(n) || SERVER_ABSENT_WARNINGS.has(n)) continue; // reported above
      add('error', 'SERVER_UNDEFINED_CALL', file.name, c.line, `Calls ${n}() but no function with that name exists.`);
    }
    // External hosts
    for (const s of facts.stringLiterals) server.strings.add(s.value);
    for (const s of facts.stringLiterals) {
      for (const m of s.value.matchAll(/https?:\/\/([a-z0-9.-]+\.[a-z]{2,})/gi)) server.externalHosts.add(m[1].toLowerCase());
    }
    // onOpen AuthMode safety
    const onOpen = ast.body.find(s => s.type === 'FunctionDeclaration' && s.id?.name === 'onOpen');
    if (onOpen) {
      const src = file.text.slice(onOpen.start, onOpen.end);
      const mentionsAuthMode = /authMode|AuthMode/.test(src);
      const risky = [];
      walk.simple(onOpen.body, {
        CallExpression(n) {
          const m = memberName(n.callee);
          const objName = n.callee.type === 'MemberExpression' && isIdent(n.callee.object) ? n.callee.object.name : null;
          if (objName && GAS_SERVICES.has(objName) && !['getUi', 'createAddonMenu', 'createMenu'].includes(m) && objName !== 'Logger' && objName !== 'console') {
            risky.push(`${objName}.${m}`);
          }
          if (isIdent(n.callee) && server.topLevel.has(n.callee.name)) risky.push(`${n.callee.name}()`);
        },
      });
      if (risky.length && !mentionsAuthMode) {
        add('warning', 'ADDON_ONOPEN_AUTHMODE', file.name, onOpen.loc.start.line,
          `onOpen calls ${[...new Set(risky)].slice(0, 4).join(', ')} without checking e.authMode. In AuthMode.NONE (add-on installed but not yet used in this file) these calls throw and the menu never appears.`);
      }
    }
  }

  // Expand helper-based HtmlService refs: showDialog_('Settings', ...) -> 'Settings'
  for (const ref of [...server.htmlRefs]) {
    if (!ref.helper) continue;
    let callers = 0;
    for (const { file, ast } of serverFacts) {
      walk.simple(ast, {
        CallExpression(n) {
          if (!isIdent(n.callee, ref.helper.name)) return;
          const a = n.arguments[ref.helper.idx];
          if (a && a.type === 'Literal' && typeof a.value === 'string') {
            callers++;
            server.htmlRefs.push({ fn: ref.fn, name: a.value, helper: null, file: file.name, line: n.loc.start.line, via: ref.helper.name });
          }
        },
      });
    }
    ref.resolvedCallers = callers;
  }

  // --- client analysis ---
  const client = { runTargets: [], dynamicRuns: [], pages: new Map(), externalScripts: new Set() };
  const htmlIncludes = new Map(); // page -> [included names]

  for (const f of htmlFiles) {
    const page = {
      name: f.name,
      hasScriptlets: /<\?[\s\S]*?\?>/.test(f.text),
      topLevel: new Set(),
      declared: new Set(),
      windowAssigned: new Set(),
      bareCalls: [],
      handlerNames: [],
      externalLibs: [],
      xss: [],
      escapeFns: new Set(),
      lines: f.text.split('\n').length,
    };
    client.pages.set(f.name.replace(/\.html$/, ''), page);
    const includes = [...f.text.matchAll(/<\?!?=\s*include\s*\(\s*['"]([^'"]+)['"]\s*\)\s*;?\s*\?>/g)].map(m => m[1]);
    htmlIncludes.set(f.name.replace(/\.html$/, ''), includes);

    const scripts = extractScripts(f.text);
    let htmlWithoutScripts = f.text;
    for (const s of [...scripts].reverse()) {
      htmlWithoutScripts = htmlWithoutScripts.slice(0, s.index) + ' '.repeat(0) + htmlWithoutScripts.slice(s.index + s.length);
    }
    for (const s of scripts) {
      if (s.src) {
        page.externalLibs.push(s.src);
        client.externalScripts.add(s.src);
        continue;
      }
      if (!JS_TYPES.has(s.type)) continue;
      const code = stripScriptlets(s.code);
      let ast;
      try {
        ast = parseJs(code, { module: s.type === 'module' });
      } catch (e) {
        add('error', 'CLIENT_SYNTAX', f.name, e.loc ? s.startLine + e.loc.line - 1 : s.startLine, `Syntax error in <script>: ${e.message}`);
        continue;
      }
      const facts = collectFacts(ast);
      if (s.type !== 'module') facts.topLevel.forEach((_v, n) => page.topLevel.add(n));
      facts.declared.forEach(n => page.declared.add(n));
      facts.windowAssigned.forEach(n => page.windowAssigned.add(n));
      facts.bareCalls.forEach(c => page.bareCalls.push({ ...c, line: c.line + s.startLine - 1 }));
      for (const [n] of facts.functionsByName) if (/escape|sanitiz|encodeHtml|htmlEncode|safeHtml|textToHtml/i.test(n)) page.escapeFns.add(n);
      // handlers embedded in HTML strings built by scripts
      for (const lit of facts.stringLiterals) {
        for (const m of lit.value.matchAll(/\son[a-z]+\s*=\s*["']([^"']*)/gi)) {
          handlerCallNames(m[1]).forEach(n => page.handlerNames.push({ name: n, line: lit.line + s.startLine - 1 }));
        }
      }
      // run targets
      const { targets, dynamic } = findRunTargets(ast, s.startLine - 1);
      targets.forEach(t => client.runTargets.push({ ...t, file: f.name }));
      dynamic.forEach(d => client.dynamicRuns.push({ ...d, file: f.name }));
      // XSS heuristics
      walk.simple(ast, {
        AssignmentExpression(n) {
          if (n.left.type === 'MemberExpression' && ['innerHTML', 'outerHTML'].includes(memberName(n.left))) {
            const r = n.right;
            const interpolated = (r.type === 'TemplateLiteral' && r.expressions.length > 0) || (r.type === 'BinaryExpression' && r.operator === '+') || r.type === 'Identifier' || r.type === 'CallExpression';
            if (interpolated && n.operator !== '=' ? true : interpolated) page.xss.push(n.loc.start.line + s.startLine - 1);
          }
        },
        CallExpression(n) {
          if (memberName(n.callee) === 'insertAdjacentHTML') page.xss.push(n.loc.start.line + s.startLine - 1);
        },
      });
    }
    // static inline handlers
    for (const m of htmlWithoutScripts.matchAll(/\son([a-z]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/gi)) {
      const code = m[2] ?? m[3] ?? '';
      const line = lineOf(htmlWithoutScripts, m.index);
      handlerCallNames(code).forEach(n => page.handlerNames.push({ name: n, line }));
    }
  }

  // merge included pages' declarations into the including page
  const pageScope = name => {
    const seen = new Set();
    const scope = { topLevel: new Set(), declared: new Set(), windowAssigned: new Set(), externalLibs: [] };
    const visit = n => {
      if (seen.has(n)) return;
      seen.add(n);
      const p = client.pages.get(n);
      if (!p) return;
      p.topLevel.forEach(x => scope.topLevel.add(x));
      p.declared.forEach(x => scope.declared.add(x));
      p.windowAssigned.forEach(x => scope.windowAssigned.add(x));
      scope.externalLibs.push(...p.externalLibs);
      (htmlIncludes.get(n) ?? []).forEach(visit);
    };
    visit(name);
    return scope;
  };
  const includedSomewhere = new Set([...htmlIncludes.values()].flat());

  for (const [name, page] of client.pages) {
    if (includedSomewhere.has(name) && !server.htmlRefs.some(r => r.name === name)) continue; // fragments are checked via their host page
    const scope = pageScope(name);
    const libGlobals = new Set();
    let unknownLib = false;
    for (const src of scope.externalLibs) {
      const hit = CDN_LIBRARY_GLOBALS.find(([re]) => re.test(src));
      if (hit) hit[1].forEach(g => libGlobals.add(g));
      else unknownLib = true;
    }
    const known = n => scope.declared.has(n) || scope.topLevel.has(n) || scope.windowAssigned.has(n) || BROWSER_GLOBALS.has(n) || libGlobals.has(n);
    const reported = new Set();
    for (const c of page.bareCalls) {
      if (known(c.name) || reported.has(c.name)) continue;
      reported.add(c.name);
      add(unknownLib ? 'warning' : 'error', 'CLIENT_UNDEFINED_CALL', page.name, c.line, `Calls ${c.name}() but no function with that name exists in this page.`);
    }
    const reportedH = new Set();
    for (const h of page.handlerNames) {
      if (reportedH.has(h.name) || JS_KEYWORDS.has(h.name)) continue;
      const isGlobal = scope.topLevel.has(h.name) || scope.windowAssigned.has(h.name) || BROWSER_GLOBALS.has(h.name) || libGlobals.has(h.name);
      if (isGlobal) continue;
      reportedH.add(h.name);
      if (scope.declared.has(h.name)) {
        add('error', 'CLIENT_HANDLER_NOT_GLOBAL', page.name, h.line, `Inline handler calls ${h.name}(), which is defined inside another function, so the click does nothing (ReferenceError).`);
      } else {
        add(unknownLib ? 'warning' : 'error', 'CLIENT_HANDLER_UNDEFINED', page.name, h.line, `Inline handler calls ${h.name}(), which is not defined anywhere in this page.`);
      }
    }
    if (page.xss.length && page.escapeFns.size === 0) {
      add('warning', 'XSS_RISK', page.name, page.xss[0], `innerHTML is built from dynamic data in ${page.xss.length} place(s) and the page has no HTML-escaping helper; sheet data containing < or & will break the layout or inject markup.`);
    }
  }

  // --- cross checks ---
  for (const ref of server.htmlRefs) {
    if (ref.name === null) {
      const isIncludeHelper = ref.helper && ref.helper.name === 'include';
      if (!isIncludeHelper && !ref.resolvedCallers) {
        add('warning', 'HTML_FILE_DYNAMIC', ref.file, ref.line, `HtmlService.${ref.fn} is called with a computed file name; cannot verify it exists.`);
      }
      continue;
    }
    if (htmlNames.has(ref.name)) {
      const page = client.pages.get(ref.name);
      if (ref.fn === 'createHtmlOutputFromFile' && page?.hasScriptlets) {
        add('error', 'HTML_SCRIPTLETS_NOT_EVALUATED', ref.file, ref.line, `${ref.name}.html contains <? ?> scriptlets but is loaded with createHtmlOutputFromFile, so they are shown as raw text. Use createTemplateFromFile(...).evaluate().`);
      }
      continue;
    }
    const ci = [...htmlNames].find(n => n.toLowerCase() === ref.name.toLowerCase());
    if (ci) add('error', 'HTML_FILE_CASE', ref.file, ref.line, `HtmlService loads '${ref.name}' but the file is '${ci}.html'. Apps Script file names are case-sensitive, so this throws "No HTML file named ${ref.name} was found".`);
    else add('error', 'HTML_FILE_MISSING', ref.file, ref.line, `HtmlService loads '${ref.name}' but there is no ${ref.name}.html.`);
  }
  for (const [page, incs] of htmlIncludes) {
    for (const inc of incs) {
      if (!htmlNames.has(inc)) add('error', 'HTML_INCLUDE_MISSING', `${page}.html`, null, `include('${inc}') but there is no ${inc}.html.`);
    }
    if (incs.length && !server.topLevel.has('include')) add('error', 'HTML_INCLUDE_MISSING', `${page}.html`, null, 'Page calls include(...) but the server has no include() function.');
  }
  for (const name of htmlNames) {
    const referenced = server.htmlRefs.some(r => r.name === name || (r.name === null && !r.helper)) || includedSomewhere.has(name);
    if (!referenced) add('warning', 'HTML_FILE_UNUSED', `${name}.html`, null, `${name}.html is never loaded by the server code.`);
  }

  const isPublicFn = n => {
    const t = server.topLevel.get(n);
    return t && t.isFunction;
  };
  for (const m of server.menuItems) {
    if (!m.handler) {
      add('warning', 'MENU_HANDLER_DYNAMIC', m.file, m.line, 'Menu item handler is not a string literal; cannot verify it.');
      continue;
    }
    if (!server.topLevel.has(m.handler)) add('error', 'MENU_HANDLER_MISSING', m.file, m.line, `Menu item "${m.label}" calls ${m.handler}(), which does not exist.`);
    else if (m.handler.endsWith('_')) add('error', 'MENU_HANDLER_PRIVATE', m.file, m.line, `Menu item "${m.label}" calls private function ${m.handler}() (names ending in _ cannot be called from menus).`);
  }
  for (const t of server.triggers) {
    if (t.handler && !server.topLevel.has(t.handler)) add('error', 'TRIGGER_HANDLER_MISSING', t.file, t.line, `Trigger handler ${t.handler}() does not exist.`);
  }
  const seenTargets = new Set();
  for (const t of client.runTargets) {
    const key = `${t.file}:${t.name}`;
    if (seenTargets.has(key)) continue;
    seenTargets.add(key);
    if (!server.topLevel.has(t.name)) {
      add('error', 'RUN_TARGET_MISSING', t.file, t.line, `google.script.run.${t.name}() has no matching server function, so this action always fails.`);
    } else if (t.name.endsWith('_')) {
      add('error', 'RUN_TARGET_PRIVATE', t.file, t.line, `google.script.run.${t.name}() targets a private function (names ending in _ are hidden from the client).`);
    } else if (!isPublicFn(t.name)) {
      add('warning', 'RUN_TARGET_NOT_FUNCTION', t.file, t.line, `google.script.run.${t.name}() targets a ${server.topLevel.get(t.name).kind} binding, not a function declaration.`);
    }
  }
  for (const d of client.dynamicRuns) {
    if (!d.resolvedCount) add('warning', 'RUN_TARGET_DYNAMIC', d.file, d.line, 'google.script.run is called with a computed function name that could not be resolved.');
  }

  // --- add-on structure ---
  const hasOnOpen = server.topLevel.has('onOpen');
  if (!hasOnOpen) add('error', 'ADDON_NO_ONOPEN', serverFiles[0]?.name ?? null, null, 'No onOpen(e) function, so the add-on adds no menu.');
  if (hasOnOpen && !server.usesCreateAddonMenu) {
    add('warning', 'ADDON_MENU', server.topLevel.get('onOpen').file, server.topLevel.get('onOpen').line,
      'Uses createMenu(); a published editor add-on must use createAddonMenu() so its menu appears under Extensions.');
  }
  if (!server.topLevel.has('onInstall')) add('warning', 'ADDON_NO_ONINSTALL', serverFiles[0]?.name ?? null, null, 'No onInstall(e); after installing from the Marketplace the menu only appears once the file is reloaded.');

  // --- manifest & scopes ---
  const { scopes: derivedScopes, requirements, notes: scopeNotes } = deriveScopes({ services: server.services, methods: server.methods, showsUi: server.showsUi, strings: server.strings });
  let manifest = null;
  if (!allFiles.includes('appsscript.json')) {
    add('error', 'MANIFEST_MISSING', null, null, 'No appsscript.json manifest (required to set the runtime, OAuth scopes and publish).');
  } else {
    try {
      manifest = JSON.parse(read('appsscript.json'));
    } catch (e) {
      add('error', 'MANIFEST_INVALID', 'appsscript.json', null, `Manifest is not valid JSON: ${e.message}`);
    }
  }
  if (manifest) {
    if (manifest.runtimeVersion !== 'V8') add('error', 'MANIFEST_RUNTIME', 'appsscript.json', null, 'runtimeVersion must be "V8" (the legacy Rhino runtime is deprecated).');
    const declared = new Set(manifest.oauthScopes ?? []);
    if (!manifest.oauthScopes) {
      add('warning', 'MANIFEST_NO_SCOPES', 'appsscript.json', null, 'oauthScopes not set; Apps Script will request every scope it detects, often broader than needed.');
    } else {
      const covers = s => new Set([s, ...(SCOPE_SUBSUMES[s] ?? [])]);
      const declaredCover = new Set([...declared].flatMap(s => [...covers(s)]));
      for (const r of requirements) {
        if (!r.any.some(s => declaredCover.has(s))) add('error', 'MANIFEST_SCOPE_MISSING', 'appsscript.json', null, `Code needs ${r.any[0]} (for ${r.because}) but the manifest does not request it, so those calls fail with an authorization error.`);
      }
      for (const s of declared) {
        const usedBy = requirements.filter(r => r.any.includes(s));
        const coversNeeded = requirements.filter(r => !r.any.includes(s) && r.any.some(x => covers(s).has(x)));
        if (!usedBy.length && !coversNeeded.length) add('warning', 'MANIFEST_SCOPE_EXTRA', 'appsscript.json', null, `Manifest requests ${s} but no code needs it (over-asking slows Google's review).`);
        else if (!usedBy.length && coversNeeded.length) add('warning', 'MANIFEST_SCOPE_BROAD', 'appsscript.json', null, `Manifest requests ${s}; the code only needs ${coversNeeded.map(r => r.any[0]).join(', ')}.`);
      }
    }
    const enabled = new Set((manifest.dependencies?.enabledAdvancedServices ?? []).map(s => s.userSymbol));
    for (const svc of server.services) {
      if (GAS_ADVANCED.has(svc) && !enabled.has(svc)) add('error', 'MANIFEST_ADVANCED_SERVICE', 'appsscript.json', null, `Code uses the ${svc} advanced service but the manifest does not enable it.`);
    }
  }
  const needsFullSheets = derivedScopes.has(SCOPES.spreadsheets);
  if (!needsFullSheets && server.services.has('SpreadsheetApp') && !server.onlyCurrentDoc && !(manifest?.oauthScopes ?? []).includes(SCOPES.currentonly)) {
    add('warning', 'SCOPE_ONLY_CURRENT_DOC', serverFiles[0]?.name ?? null, 1, 'Only the current spreadsheet is used: add /** @OnlyCurrentDoc */ (or the spreadsheets.currentonly scope) so users grant access to this file only.');
  }
  for (const s of derivedScopes) {
    if (RESTRICTED_SCOPES.has(s)) add('warning', 'SCOPE_RESTRICTED', null, null, `Needs restricted scope ${s}: a public Marketplace listing requires Google verification plus an annual third-party security assessment.`);
  }

  // --- TypeScript API check ---
  let typeInfo = { skipped: 'disabled', findings: [] };
  if (types && serverFacts.length === serverFiles.length && serverFiles.length) {
    typeInfo = typeCheckServer(serverFiles, commentRanges);
    findings.push(...typeInfo.findings);
  }

  // de-duplicate identical findings
  const uniq = new Map();
  for (const f of findings) uniq.set(`${f.severity}|${f.code}|${f.file}|${f.line}|${f.message}`, f);
  const finalFindings = [...uniq.values()].sort((a, b) => (a.severity === b.severity ? 0 : a.severity === 'error' ? -1 : 1));

  return {
    findings: finalFindings,
    info: {
      serverLines: server.lines,
      clientLines: [...client.pages.values()].reduce((s, p) => s + p.lines, 0),
      serverFunctions: [...server.topLevel.entries()].filter(([, v]) => v.isFunction).map(([n]) => n),
      runTargets: [...new Set(client.runTargets.map(t => t.name))],
      menuItems: server.menuItems.map(m => ({ label: m.label, handler: m.handler })),
      htmlRefs: server.htmlRefs.map(r => r.name),
      services: [...server.services].sort(),
      requiredScopes: [...derivedScopes].sort(),
      scopeRequirements: requirements,
      manifestScopes: manifest?.oauthScopes ?? null,
      scopeNotes,
      externalHosts: [...server.externalHosts].sort(),
      externalScripts: [...client.externalScripts].sort(),
      onlyCurrentDoc: server.onlyCurrentDoc,
      usesCreateAddonMenu: server.usesCreateAddonMenu,
      typeCheck: typeInfo.skipped ? `skipped: ${typeInfo.skipped}` : 'ran',
    },
  };
}

// ----------------------------------------------------------------------------
// CLI
// ----------------------------------------------------------------------------

export function formatReport(name, result) {
  const lines = [];
  const errors = result.findings.filter(f => f.severity === 'error');
  const warnings = result.findings.filter(f => f.severity === 'warning');
  lines.push(`${name}: ${errors.length} error(s), ${warnings.length} warning(s)`);
  for (const f of result.findings) {
    const where = f.file ? `${f.file}${f.line ? `:${f.line}` : ''}` : '';
    lines.push(`  ${f.severity === 'error' ? 'ERROR' : 'warn '} ${f.code.padEnd(28)} ${where.padEnd(22)} ${f.message}`);
  }
  return lines.join('\n');
}

const isMain = process.argv[1] && pathToFileURL(path.resolve(process.argv[1])).href === import.meta.url;
if (isMain) {
  const args = process.argv.slice(2);
  const json = args.includes('--json');
  const types = !args.includes('--no-types');
  const srcDir = path.resolve(args.find(a => !a.startsWith('--')) ?? 'src');
  const name = path.basename(path.dirname(srcDir)) || 'add-on';
  const result = analyzeAddon(srcDir, { types });
  if (json) console.log(JSON.stringify(result, null, 2));
  else console.log(formatReport(name, result));
  process.exitCode = result.findings.some(f => f.severity === 'error') ? 1 : 0;
}

export const __dirnameOfChecker = path.dirname(fileURLToPath(import.meta.url));

/**
 * Builds a machine-readable model of the Apps Script API (services, interfaces, methods,
 * return types, enums) from the official @types/google-apps-script definitions.
 *
 * The mock runtime uses it so that:
 *  - calling a method that does not exist throws "TypeError: x is not a function", exactly
 *    like Apps Script does, and
 *  - methods the mock does not implement still return a value of the right shape
 *    (chainable builders return themselves, getters return typed stand-ins).
 *
 * The model is cached in node_modules/.cache/gas-mock/.
 */
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
let memo = null;

export function loadApiModel() {
  if (memo) return memo;
  const typesDir = path.dirname(require.resolve('@types/google-apps-script/package.json'));
  const version = JSON.parse(fs.readFileSync(path.join(typesDir, 'package.json'), 'utf8')).version;
  const cacheDir = path.resolve(typesDir, '..', '..', '.cache', 'gas-mock');
  const cacheFile = path.join(cacheDir, `api-model-${version}-v2.json`);
  if (fs.existsSync(cacheFile)) {
    memo = JSON.parse(fs.readFileSync(cacheFile, 'utf8'));
    return memo;
  }
  memo = buildApiModel(typesDir, version);
  try {
    fs.mkdirSync(cacheDir, { recursive: true });
    fs.writeFileSync(cacheFile, JSON.stringify(memo));
  } catch {
    // cache is optional
  }
  return memo;
}

const PRIMITIVES = {
  void: 'void',
  undefined: 'void',
  never: 'void',
  string: 'string',
  String: 'string',
  number: 'number',
  Number: 'number',
  Integer: 'number',
  Byte: 'number',
  boolean: 'boolean',
  Boolean: 'boolean',
  any: 'any',
  unknown: 'any',
  object: 'object',
  Object: 'object',
  '{}': 'object',
  Date: 'Date',
  Function: 'any',
  null: 'any',
};

function splitTopLevel(text, sep) {
  const out = [];
  let depth = 0;
  let cur = '';
  for (const ch of text) {
    if ('<([{'.includes(ch)) depth++;
    if ('>)]}'.includes(ch)) depth--;
    if (ch === sep && depth === 0) {
      out.push(cur);
      cur = '';
    } else cur += ch;
  }
  out.push(cur);
  return out;
}

function buildApiModel(typesDir, version) {
  const ts = require('typescript');
  const rawInterfaces = Object.create(null); // qualified -> { ns, methods: {name: [typeText]}, props: {name: {typeText, enumRef}}, extends: [text] }
  const enums = Object.create(null);
  const globals = Object.create(null);
  const aliases = Object.create(null);

  const qual = (ns, name) => (ns.length ? `${ns.join('.')}.${name}` : name);

  for (const file of fs.readdirSync(typesDir).filter(f => f.endsWith('.d.ts'))) {
    const text = fs.readFileSync(path.join(typesDir, file), 'utf8');
    const sf = ts.createSourceFile(file, text, ts.ScriptTarget.Latest, true);
    const visit = (node, ns) => {
      if (ts.isModuleDeclaration(node)) {
        const name = node.name.text;
        const next = name === 'GoogleAppsScript' ? ns : [...ns, name];
        let body = node.body;
        while (body && ts.isModuleDeclaration(body)) {
          next.push(body.name.text);
          body = body.body;
        }
        if (body && ts.isModuleBlock(body)) body.statements.forEach(s => visit(s, next));
        return;
      }
      if (ts.isInterfaceDeclaration(node) || ts.isClassDeclaration(node)) {
        const q = qual(ns, node.name.text);
        const entry = rawInterfaces[q] ?? { ns, methods: Object.create(null), props: Object.create(null), extends: [] };
        for (const h of node.heritageClauses ?? []) for (const t of h.types) entry.extends.push(t.expression.getText(sf));
        for (const m of node.members) {
          const name = m.name && (m.name.text ?? m.name.getText(sf));
          if (!name) continue;
          if (ts.isMethodSignature(m) || ts.isMethodDeclaration(m)) {
            (entry.methods[name] ??= []).push(m.type ? m.type.getText(sf) : 'any');
          } else if (ts.isPropertySignature(m) || ts.isPropertyDeclaration(m)) {
            if (m.type && ts.isTypeQueryNode(m.type)) entry.props[name] = { enumRef: m.type.exprName.getText(sf) };
            else entry.props[name] = { typeText: m.type ? m.type.getText(sf) : 'any' };
          }
        }
        rawInterfaces[q] = entry;
        return;
      }
      if (ts.isEnumDeclaration(node)) {
        enums[qual(ns, node.name.text)] = node.members.map(m => m.name.getText(sf));
        return;
      }
      if (ts.isTypeAliasDeclaration(node)) {
        aliases[qual(ns, node.name.text)] = { ns, text: node.type.getText(sf) };
        return;
      }
      if (ts.isVariableStatement(node) && ns.length === 0) {
        for (const d of node.declarationList.declarations) {
          if (d.type) globals[d.name.getText(sf)] = d.type.getText(sf).replace(/^GoogleAppsScript\./, '');
        }
      }
    };
    sf.statements.forEach(s => visit(s, []));
  }

  const known = new Set([...Object.keys(rawInterfaces), ...Object.keys(enums)]);
  const byShort = new Map();
  for (const q of known) {
    const short = q.split('.').pop();
    if (!byShort.has(short)) byShort.set(short, []);
    byShort.get(short).push(q);
  }

  const resolveName = (name, ns) => {
    name = name.replace(/^GoogleAppsScript\./, '');
    if (known.has(name)) return name;
    for (let i = ns.length; i >= 0; i--) {
      const cand = [...ns.slice(0, i), name].join('.');
      if (known.has(cand)) return cand;
    }
    if (known.has(`Base.${name}`)) return `Base.${name}`;
    const short = name.split('.').pop();
    const hits = byShort.get(short) ?? [];
    if (hits.length === 1) return hits[0];
    return null;
  };

  const normType = (text, ns, depth = 0) => {
    if (depth > 6) return 'any';
    text = text.trim();
    if (!text) return 'any';
    const union = splitTopLevel(text, '|').map(s => s.trim()).filter(Boolean);
    if (union.length > 1) {
      const nonNull = union.filter(u => !['null', 'undefined'].includes(u));
      return normType(nonNull[0] ?? 'any', ns, depth + 1);
    }
    if (text.startsWith('(') && text.endsWith(')')) return normType(text.slice(1, -1), ns, depth + 1);
    if (text.endsWith('[]')) return { array: normType(text.slice(0, -2), ns, depth + 1) };
    const arr = /^(?:Array|ReadonlyArray)<(.+)>$/.exec(text);
    if (arr) return { array: normType(arr[1], ns, depth + 1) };
    if (/^['"]/.test(text)) return 'string';
    if (/^\d/.test(text)) return 'number';
    if (text.startsWith('{') || text.includes('=>') || text.startsWith('Record<')) return 'object';
    const generic = /^(\w[\w.]*)<.+>$/.exec(text);
    if (generic) text = generic[1];
    if (PRIMITIVES[text]) return PRIMITIVES[text];
    const resolved = resolveName(text, ns);
    if (resolved) return resolved;
    const aliasKey = resolveAlias(text, ns);
    if (aliasKey) return normType(aliases[aliasKey].text, aliases[aliasKey].ns, depth + 1);
    return 'any';
  };

  const resolveAlias = (text, ns) => {
    const name = text.replace(/^GoogleAppsScript\./, '');
    if (aliases[name]) return name;
    for (let i = ns.length; i >= 0; i--) {
      const cand = [...ns.slice(0, i), name].join('.');
      if (aliases[cand]) return cand;
    }
    return null;
  };

  const interfaces = Object.create(null);
  for (const [q, raw] of Object.entries(rawInterfaces)) {
    const methods = Object.create(null);
    for (const [m, types] of Object.entries(raw.methods)) {
      const norm = types.map(t => normType(t, raw.ns));
      const uniq = [];
      for (const t of norm) if (!uniq.some(u => JSON.stringify(u) === JSON.stringify(t))) uniq.push(t);
      methods[m] = uniq;
    }
    const props = Object.create(null);
    for (const [p, info] of Object.entries(raw.props)) {
      if (info.enumRef) {
        const target = resolveName(info.enumRef, raw.ns);
        props[p] = target && enums[target] ? { enum: target } : { type: target ?? 'any' };
      } else {
        props[p] = { type: normType(info.typeText, raw.ns) };
      }
    }
    interfaces[q] = {
      methods,
      props,
      extends: raw.extends.map(e => resolveName(e, raw.ns)).filter(Boolean),
    };
  }

  const resolvedGlobals = {};
  for (const [g, t] of Object.entries(globals)) {
    const r = resolveName(t, []);
    if (r) resolvedGlobals[g] = r;
  }
  return { version, globals: resolvedGlobals, interfaces, enums };
}

/**
 * A small spreadsheet formula engine for the mock, so formula cells read back as values like
 * they do in Google Sheets (=NOW() reads as a Date, =SUM(B2:B5) as a number, =1/0 as "#DIV/0!").
 *
 * Supported: numbers, strings, TRUE/FALSE, cell and range references (A1, $B$2, Sheet1!A1:B9,
 * 'My Sheet'!C3), + - * / ^ & = <> < > <= >=, parentheses, and the functions listed in FUNCTIONS.
 * Anything else (GOOGLEFINANCE, VLOOKUP, ...) evaluates to '' as before: unknown, not an error.
 */

const ERRORS = new Set(['#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#N/A', '#NUM!', '#ERROR!']);
const isErr = v => typeof v === 'string' && ERRORS.has(v);
const isDate = v => Object.prototype.toString.call(v) === '[object Date]';
class Unsupported extends Error {}

function tokenize(src) {
  const t = [];
  let i = 0;
  while (i < src.length) {
    const c = src[i];
    if (/\s/.test(c)) {
      i++;
      continue;
    }
    if (c === '"') {
      let j = i + 1;
      let s = '';
      while (j < src.length) {
        if (src[j] === '"' && src[j + 1] === '"') {
          s += '"';
          j += 2;
        } else if (src[j] === '"') break;
        else s += src[j++];
      }
      t.push({ k: 'str', v: s });
      i = j + 1;
      continue;
    }
    const ref = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3})(?![\w(])/.exec(src.slice(i));
    if (ref) {
      t.push({ k: 'ref', sheet: ref[1] ? ref[1].replace(/''/g, "'") : ref[2] ?? null, a1: ref[3].replace(/\$/g, '') });
      i += ref[0].length;
      continue;
    }
    const num = /^\d+(?:\.\d+)?(?:[eE][+-]?\d+)?%?/.exec(src.slice(i)) ?? /^\.\d+%?/.exec(src.slice(i));
    if (num) {
      const raw = num[0];
      t.push({ k: 'num', v: raw.endsWith('%') ? Number(raw.slice(0, -1)) / 100 : Number(raw) });
      i += raw.length;
      continue;
    }
    const id = /^[A-Za-z_][\w.]*/.exec(src.slice(i));
    if (id) {
      t.push({ k: 'id', v: id[0].toUpperCase() });
      i += id[0].length;
      continue;
    }
    const op = /^(<>|<=|>=|[-+*/^&=<>(),;:])/.exec(src.slice(i));
    if (op) {
      t.push({ k: 'op', v: op[0] === ';' ? ',' : op[0] });
      i += op[0].length;
      continue;
    }
    throw new Unsupported(`unexpected ${c}`);
  }
  return t;
}

function parse(tokens) {
  let p = 0;
  const peek = () => tokens[p];
  const eat = v => {
    if (peek()?.v !== v) throw new Unsupported(`expected ${v}`);
    p++;
  };
  const binary = (next, ops) => () => {
    let left = next();
    while (peek()?.k === 'op' && ops.includes(peek().v)) {
      const op = tokens[p++].v;
      left = { t: 'bin', op, left, right: next() };
    }
    return left;
  };
  const primary = () => {
    const tok = tokens[p++];
    if (!tok) throw new Unsupported('unexpected end');
    if (tok.k === 'num') return { t: 'lit', v: tok.v };
    if (tok.k === 'str') return { t: 'lit', v: tok.v };
    if (tok.k === 'ref') return { t: 'ref', sheet: tok.sheet, a1: tok.a1 };
    if (tok.k === 'op' && tok.v === '(') {
      const e = comparison();
      eat(')');
      return e;
    }
    if (tok.k === 'op' && (tok.v === '-' || tok.v === '+')) return { t: 'neg', sign: tok.v, e: power() };
    if (tok.k === 'id') {
      if (tok.v === 'TRUE' || tok.v === 'FALSE') {
        if (peek()?.v === '(') {
          p++;
          eat(')');
        }
        return { t: 'lit', v: tok.v === 'TRUE' };
      }
      if (peek()?.v !== '(') throw new Unsupported(`named range ${tok.v}`);
      p++;
      const args = [];
      if (peek()?.v !== ')') {
        args.push(comparison());
        while (peek()?.v === ',') {
          p++;
          args.push(comparison());
        }
      }
      eat(')');
      return { t: 'fn', name: tok.v, args };
    }
    throw new Unsupported(`unexpected ${tok.v}`);
  };
  const power = binary(primary, ['^']);
  const unary = () => power();
  const mult = binary(unary, ['*', '/']);
  const add = binary(mult, ['+', '-']);
  const concat = binary(add, ['&']);
  const comparison = binary(concat, ['=', '<>', '<', '>', '<=', '>=']);
  const tree = comparison();
  if (p !== tokens.length) throw new Unsupported('trailing tokens');
  return tree;
}

const SERIAL_EPOCH = Date.UTC(1899, 11, 30);

export function createFormulaEngine({ readCell, readRange, now = () => new Date(), today }) {
  const num = v => {
    if (isErr(v)) throw v;
    if (v === '' || v === null || v === undefined) return 0;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (isDate(v)) return (v.getTime() - SERIAL_EPOCH) / 86400000;
    if (typeof v === 'number') return v;
    const n = Number(String(v).trim());
    if (String(v).trim() === '' || Number.isNaN(n)) throw '#VALUE!';
    return n;
  };
  const str = v => {
    if (isErr(v)) throw v;
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (isDate(v)) return v.toISOString().slice(0, 10);
    return String(v);
  };
  const bool = v => {
    if (isErr(v)) throw v;
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    if (v === '') return false;
    if (/^(true|false)$/i.test(String(v))) return /^true$/i.test(String(v));
    throw '#VALUE!';
  };
  const flat = args => args.flatMap(a => (Array.isArray(a) ? a.flat() : [a]));
  const numbersIn = args => flat(args).filter(v => typeof v === 'number' || isDate(v)).map(num);

  const FUNCTIONS = {
    SUM: args => numbersIn(args).reduce((s, x) => s + x, 0),
    AVERAGE: args => {
      const n = numbersIn(args);
      if (!n.length) throw '#DIV/0!';
      return n.reduce((s, x) => s + x, 0) / n.length;
    },
    MIN: args => (numbersIn(args).length ? Math.min(...numbersIn(args)) : 0),
    MAX: args => (numbersIn(args).length ? Math.max(...numbersIn(args)) : 0),
    COUNT: args => numbersIn(args).length,
    COUNTA: args => flat(args).filter(v => v !== '' && v !== null && v !== undefined).length,
    COUNTBLANK: args => flat(args).filter(v => v === '' || v === null || v === undefined).length,
    ROUND: ([v, d = 0]) => {
      const f = 10 ** num(d);
      return Math.round(num(v) * f + Number.EPSILON * Math.sign(num(v))) / f;
    },
    ROUNDUP: ([v, d = 0]) => Math.ceil(num(v) * 10 ** num(d)) / 10 ** num(d),
    ROUNDDOWN: ([v, d = 0]) => Math.trunc(num(v) * 10 ** num(d)) / 10 ** num(d),
    ABS: ([v]) => Math.abs(num(v)),
    INT: ([v]) => Math.floor(num(v)),
    MOD: ([a, b]) => {
      if (num(b) === 0) throw '#DIV/0!';
      return num(a) - num(b) * Math.floor(num(a) / num(b));
    },
    POWER: ([a, b]) => num(a) ** num(b),
    SQRT: ([v]) => {
      if (num(v) < 0) throw '#NUM!';
      return Math.sqrt(num(v));
    },
    IF: ([c, a = true, b = false]) => (bool(c) ? a : b),
    IFERROR: ([v, alt = '']) => (isErr(v) ? alt : v),
    AND: args => flat(args).every(bool),
    OR: args => flat(args).some(bool),
    NOT: ([v]) => !bool(v),
    CONCATENATE: args => flat(args).map(str).join(''),
    CONCAT: ([a, b]) => str(a) + str(b),
    LEN: ([v]) => str(v).length,
    UPPER: ([v]) => str(v).toUpperCase(),
    LOWER: ([v]) => str(v).toLowerCase(),
    TRIM: ([v]) => str(v).replace(/\s+/g, ' ').trim(),
    LEFT: ([v, n = 1]) => str(v).slice(0, num(n)),
    RIGHT: ([v, n = 1]) => (num(n) ? str(v).slice(-num(n)) : ''),
    TODAY: () => today(),
    NOW: () => now(),
    DATE: ([y, m, d]) => new Date(Date.UTC(num(y), num(m) - 1, num(d))),
    ISBLANK: ([v]) => v === '' || v === null || v === undefined,
    ISNUMBER: ([v]) => typeof v === 'number',
    ISERROR: ([v]) => isErr(v),
    NA: () => {
      throw '#N/A';
    },
  };

  const evaluate = (node, ctx) => {
    switch (node.t) {
      case 'lit':
        return node.v;
      case 'ref': {
        if (node.a1.includes(':')) return readRange(node.sheet ?? ctx.sheet, node.a1, ctx);
        const v = readCell(node.sheet ?? ctx.sheet, node.a1, ctx);
        return v;
      }
      case 'neg': {
        const v = num(evaluate(node.e, ctx));
        return node.sign === '-' ? -v : v;
      }
      case 'bin': {
        const l = evaluate(node.left, ctx);
        const r = evaluate(node.right, ctx);
        const single = v => (Array.isArray(v) ? v[0]?.[0] ?? '' : v);
        const a = single(l);
        const b = single(r);
        switch (node.op) {
          case '+':
            return num(a) + num(b);
          case '-':
            return num(a) - num(b);
          case '*':
            return num(a) * num(b);
          case '/':
            if (num(b) === 0) throw '#DIV/0!';
            return num(a) / num(b);
          case '^':
            return num(a) ** num(b);
          case '&':
            return str(a) + str(b);
          default: {
            if (isErr(a)) throw a;
            if (isErr(b)) throw b;
            const cmp = typeof a === 'string' || typeof b === 'string' ? str(a).toLowerCase().localeCompare(str(b).toLowerCase()) : num(a) - num(b);
            return { '=': cmp === 0, '<>': cmp !== 0, '<': cmp < 0, '>': cmp > 0, '<=': cmp <= 0, '>=': cmp >= 0 }[node.op];
          }
        }
      }
      case 'fn': {
        const fn = FUNCTIONS[node.name];
        if (!fn) throw new Unsupported(node.name);
        if (node.name === 'IF') {
          const c = evaluate(node.args[0], ctx);
          const pick = bool(Array.isArray(c) ? c[0]?.[0] : c) ? node.args[1] : node.args[2];
          return pick ? evaluate(pick, ctx) : bool(c) ? true : false;
        }
        if (node.name === 'IFERROR') {
          try {
            const v = evaluate(node.args[0], ctx);
            return isErr(v) ? (node.args[1] ? evaluate(node.args[1], ctx) : '') : v;
          } catch (e) {
            if (e instanceof Unsupported) throw e;
            return node.args[1] ? evaluate(node.args[1], ctx) : '';
          }
        }
        return fn(node.args.map(a => evaluate(a, ctx)));
      }
      default:
        throw new Unsupported(node.t);
    }
  };

  const cache = new Map();
  /** Evaluate a formula string ("=..."). Returns a value, an error string, or '' if unsupported. */
  return function evaluateFormula(formula, ctx) {
    let tree = cache.get(formula);
    if (tree === undefined) {
      try {
        tree = parse(tokenize(formula.replace(/^=/, '')));
      } catch {
        tree = null;
      }
      cache.set(formula, tree);
    }
    if (!tree) return '';
    try {
      const v = evaluate(tree, ctx);
      if (Array.isArray(v)) return v[0]?.[0] ?? '';
      if (typeof v === 'number' && !Number.isFinite(v)) return '#NUM!';
      return v;
    } catch (e) {
      if (e instanceof Unsupported) return '';
      if (isErr(e)) return e;
      if (e && e.message === 'circular') return '#REF!';
      throw e;
    }
  };
}

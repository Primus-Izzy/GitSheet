/**
 * Typed stand-ins for Apps Script objects, driven by the API model.
 *
 * typed(iface, impl) returns a Proxy that:
 *  - forwards to `impl` for anything it implements (the concrete mock behaviour),
 *  - for other methods that exist in the real API, returns a value of the declared type
 *    (builders return themselves so chains keep working),
 *  - returns undefined for names that do not exist in the real API, so calling them throws
 *    "TypeError: x is not a function" just like Apps Script.
 */
import { loadApiModel } from './api-model.mjs';

export function createTypedFactory({ realm, onCall } = {}) {
  const model = loadApiModel();
  const enumCache = new Map();
  const methodCache = new Map();
  const propCache = new Map();

  const collect = (iface, kind, cache) => {
    if (cache.has(iface)) return cache.get(iface);
    const out = Object.create(null);
    const visit = (name, seen = new Set()) => {
      if (!name || seen.has(name)) return;
      seen.add(name);
      const def = model.interfaces[name];
      if (!def) return;
      for (const e of def.extends ?? []) visit(e, seen);
      for (const [k, v] of Object.entries(def[kind])) out[k] = v;
    };
    visit(iface);
    cache.set(iface, out);
    return out;
  };
  const methodsOf = iface => collect(iface, 'methods', methodCache);
  const propsOf = iface => collect(iface, 'props', propCache);

  function enumObject(name) {
    if (enumCache.has(name)) return enumCache.get(name);
    const members = model.enums[name] ?? [];
    const obj = {};
    members.forEach((m, i) => {
      obj[m] = Object.freeze({
        toString: () => m,
        toJSON: () => m,
        name: () => m,
        ordinal: () => i,
        [Symbol.toPrimitive]: () => m,
      });
    });
    Object.freeze(obj);
    enumCache.set(name, obj);
    return obj;
  }

  function defaultValue(type, self, selfIface) {
    if (type === selfIface) return self;
    switch (type) {
      case 'void':
        return undefined;
      case 'string':
        return '';
      case 'number':
        return 0;
      case 'boolean':
        return false;
      case 'any':
        return null;
      case 'object':
        return realm ? new realm.Object() : {};
      case 'Date':
        return realm ? new realm.Date() : new Date();
      default:
        break;
    }
    if (type && typeof type === 'object' && type.array) return realm ? new realm.Array() : [];
    if (model.enums[type]) {
      const e = enumObject(type);
      return e[Object.keys(e)[0]];
    }
    if (model.interfaces[type]) return typed(type);
    return null;
  }

  function typed(iface, impl = null) {
    const target = impl ?? {};
    return new Proxy(target, {
      get(t, key, receiver) {
        if (typeof key === 'symbol') return Reflect.get(t, key, receiver);
        if (key in t) return Reflect.get(t, key, receiver);
        if (key === 'then') return undefined;
        const props = propsOf(iface);
        if (Object.hasOwn(props, key)) {
          const p = props[key];
          return p.enum ? enumObject(p.enum) : defaultValue(p.type, receiver, iface);
        }
        const methods = methodsOf(iface);
        if (Object.hasOwn(methods, key)) {
          const ret = methods[key][0];
          return (...args) => {
            onCall?.(iface, key, args);
            return defaultValue(ret, receiver, iface);
          };
        }
        return undefined;
      },
      has(t, key) {
        if (key in t) return true;
        return typeof key === 'string' && (Object.hasOwn(methodsOf(iface), key) || Object.hasOwn(propsOf(iface), key));
      },
    });
  }

  const hasMethod = (iface, name) => Object.hasOwn(methodsOf(iface), name);
  return { typed, enumObject, defaultValue, hasMethod, model };
}

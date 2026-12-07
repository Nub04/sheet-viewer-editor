// The size of a message the extension posts to a webview, counted before it is built.
// No Node.js imports: any part of the extension can use it.

/**
 * The length JSON.stringify would give `value`, as VS Code turns a message into JSON to post
 * it, counted without building it; or Infinity once it passes `limit`, where the count stops.
 * A typed array or ArrayBuffer counts as 64: VS Code sends their bytes apart from the JSON.
 * Strings are counted with their escapes: a quote, backslash or control character, and a
 * surrogate without its pair, take more than one character.
 */
export function jsonChars(value: unknown, limit: number): number {
  let total = 0;
  const add = (n: number) => {
    total += n;
    if (total > limit) throw OVER;
  };
  const walk = (v: unknown, inArray: boolean): void => {
    switch (typeof v) {
      case "string":
        add(stringChars(v));
        return;
      case "number":
        add(Number.isFinite(v) ? String(v).length : 4);
        return;
      case "boolean":
        add(v ? 4 : 5);
        return;
      case "undefined":
      case "function":
      case "symbol":
        // Left out of an object (the caller does not count its key); null in an array.
        if (inArray) add(4);
        return;
      case "bigint":
        throw new TypeError("a BigInt cannot be posted");
    }
    if (v === null) return add(4);
    if (ArrayBuffer.isView(v) || v instanceof ArrayBuffer) return add(64);
    if (typeof (v as { toJSON?: unknown }).toJSON === "function") return walk((v as { toJSON(): unknown }).toJSON(), inArray);
    if (Array.isArray(v)) {
      add(2 + Math.max(0, v.length - 1));
      for (let i = 0; i < v.length; i++) walk(v[i], true);
      return;
    }
    // A Map or Set has no own enumerable keys: "{}", as JSON.stringify gives.
    add(2);
    let first = true;
    for (const key of Object.keys(v as object)) {
      const item = (v as Record<string, unknown>)[key];
      if (item === undefined || typeof item === "function" || typeof item === "symbol") continue;
      add(stringChars(key) + 1 + (first ? 0 : 1));
      first = false;
      walk(item, false);
    }
  };
  try {
    walk(value, false);
  } catch (err) {
    if (err === OVER) return Infinity;
    throw err;
  }
  return total;
}

const OVER = new Error("over the limit");

/** Characters that need more than themselves in JSON: quote, backslash, controls, surrogates. */
const SPECIAL = /["\\\u0000-\u001f\ud800-\udfff]/;

/** The length of `s` as a JSON string, quotes included. */
function stringChars(s: string): number {
  if (!SPECIAL.test(s)) return s.length + 2;
  let n = 2;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c === 0x22 || c === 0x5c || c === 0x08 || c === 0x0c || c === 0x0a || c === 0x0d || c === 0x09) n += 2;
    else if (c < 0x20) n += 6;
    else if (c >= 0xd800 && c <= 0xdbff && i + 1 < s.length && s.charCodeAt(i + 1) >= 0xdc00 && s.charCodeAt(i + 1) <= 0xdfff) {
      n += 2;
      i++;
    } else if (c >= 0xd800 && c <= 0xdfff) n += 6;
    else n += 1;
  }
  return n;
}

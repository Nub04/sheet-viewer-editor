// The size of a message the extension posts to a webview, counted before it is built.
// No Node.js imports: any part of the extension can use it.

/**
 * The length JSON.stringify would give `value`, as VS Code turns a message into JSON to post
 * it, counted without building it; or Infinity once it passes `limit`, where the count stops.
 * A standard typed array (a Uint8Array, a Float64Array, ...) or an ArrayBuffer counts as
 * REFERENCE_CHARS: VS Code sends their bytes apart from the JSON, and puts a reference in their
 * place. Any other view goes into the JSON as JSON.stringify gives it, and is counted so: a
 * Node Buffer through its toJSON, about 3.6 characters a byte.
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
        add(numberChars(v));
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
    if ((ArrayBuffer.isView(v) && SENT_AS_BYTES.has(v.constructor as TypedArrayKind)) || v instanceof ArrayBuffer) return add(REFERENCE_CHARS);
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

/**
 * What a typed array or ArrayBuffer is counted as. VS Code writes a reference in its place,
 * {"$$vscode_array_buffer_reference$$":true,"index":0,"view":{"type":2,"byteLength":1000,
 * "byteOffset":0}}: 100 characters for that one, at most 146 with the largest numbers.
 */
const REFERENCE_CHARS = 160;

/** Characters that need more than themselves in JSON: quote, backslash, controls, surrogates. */
const SPECIAL = /["\\\u0000-\u001f\ud800-\udfff]/;

/** The length of `s` as a JSON string, quotes included. */
/** The characters of `v` in JSON ("null" for NaN and the infinities), with no string made for a whole number. */
function numberChars(v: number): number {
  if (!Number.isFinite(v)) return 4;
  if (!Number.isInteger(v) || Math.abs(v) >= 1e21) return String(v).length;
  let n = v < 0 ? 2 : 1;
  for (let a = Math.abs(v); a >= 10; a = Math.floor(a / 10)) n++;
  return n;
}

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

/** A webview's post, as VS Code gives it: async, rejecting when it cannot send a message. */
interface Postable {
  postMessage(message: unknown): Thenable<boolean>;
}

type TypedArrayKind =
  | Int8ArrayConstructor
  | Uint8ArrayConstructor
  | Uint8ClampedArrayConstructor
  | Int16ArrayConstructor
  | Uint16ArrayConstructor
  | Int32ArrayConstructor
  | Uint32ArrayConstructor
  | Float32ArrayConstructor
  | Float64ArrayConstructor
  | BigInt64ArrayConstructor
  | BigUint64ArrayConstructor;

/**
 * The typed arrays VS Code sends as bytes, apart from the JSON. It knows a view by its
 * constructor: a Node Buffer, a subclass of Uint8Array, is not one of them and goes into the
 * JSON through its toJSON, as a list of numbers.
 */
const SENT_AS_BYTES = new Set<TypedArrayKind>([
  Int8Array,
  Uint8Array,
  Uint8ClampedArray,
  Int16Array,
  Uint16Array,
  Int32Array,
  Uint32Array,
  Float32Array,
  Float64Array,
  BigInt64Array,
  BigUint64Array,
]);

const OVER_BYTES = new Error("over the byte bound");

/**
 * `view` as VS Code sends it as bytes: a standard typed array (a Buffer or a DataView becomes a
 * Uint8Array, any other view the standard typed array it is) whose buffer holds only its bytes.
 * VS Code sends a typed array's whole buffer, not the view: an entry cut from a tar archive held
 * in memory would send the archive. A view that already fills its buffer is wrapped again
 * without a copy; only a part of a larger buffer is copied.
 */
function ownView(view: ArrayBufferView): ArrayBufferView {
  let kind: TypedArrayKind = Uint8Array;
  for (const k of SENT_AS_BYTES) {
    if (view instanceof k) {
      kind = k;
      break;
    }
  }
  const whole = view.buffer instanceof ArrayBuffer && view.byteOffset === 0 && view.byteLength === view.buffer.byteLength;
  if (whole && view.constructor === kind) return view;
  if (whole) return new kind(view.buffer as ArrayBuffer);
  const copy = new Uint8Array(view.byteLength);
  copy.set(new Uint8Array(view.buffer, view.byteOffset, view.byteLength));
  return new kind(copy.buffer);
}

/**
 * `value` with each byte view replaced as ownView gives it, and the bytes all the views and
 * ArrayBuffers hold; or undefined when they come to more than `maxBytes`, found before any copy
 * past it is made. The rest is kept as it is: a list or object is copied only when something in
 * it changed, so a message of no views (an archive's listing) is walked and not built again. An
 * object that is not a plain one is taken as JSON takes it (its toJSON, or its own keys), so
 * nothing in it is left out of the walk.
 */
export function withOwnBuffers(value: unknown, maxBytes = Infinity): { value: unknown; bytes: number } | undefined {
  let bytes = 0;
  const count = (n: number) => {
    bytes += n;
    if (bytes > maxBytes) throw OVER_BYTES;
  };
  const walk = (v: unknown): unknown => {
    if (typeof v !== "object" || v === null) return v;
    if (ArrayBuffer.isView(v)) {
      count(v.byteLength);
      return ownView(v);
    }
    if (v instanceof ArrayBuffer) {
      count(v.byteLength);
      return v;
    }
    if (typeof (v as { toJSON?: unknown }).toJSON === "function") {
      const json = (v as { toJSON(): unknown }).toJSON();
      const out = walk(json);
      return out === json ? v : out;
    }
    if (Array.isArray(v)) {
      let out: unknown[] | undefined;
      for (let i = 0; i < v.length; i++) {
        const x = walk(v[i]);
        if (x !== v[i]) (out ??= v.slice())[i] = x;
      }
      return out ?? v;
    }
    let out: Record<string, unknown> | undefined;
    const keys = Object.keys(v);
    for (const k of keys) {
      const item = (v as Record<string, unknown>)[k];
      const x = walk(item);
      if (x !== item) {
        if (!out) {
          out = {};
          for (const key of keys) out[key] = (v as Record<string, unknown>)[key];
        }
        out[k] = x;
      }
    }
    return out ?? v;
  };
  try {
    return { value: walk(value), bytes };
  } catch (err) {
    if (err === OVER_BYTES) return undefined;
    throw err;
  }
}

/**
 * Posts `msg` to a preview's webview within a bound: at most `maxBytes` bytes of typed arrays,
 * each sent as a standard typed array of its own bytes (see withOwnBuffers), and at most `limit`
 * characters of JSON, counted on that message before VS Code builds it. A message past either, or whose post fails (VS Code
 * rejects; a throw is caught too), is replaced by what `instead` makes of the reason, posted
 * once: a failure of that post is not reported again. Resolves to whether `msg` was sent.
 */
export async function postWithin(
  webview: Postable,
  msg: unknown,
  instead: (why: string) => unknown,
  limit: number,
  maxBytes: number,
): Promise<boolean> {
  const sayInstead = async (why: string) => {
    try {
      await webview.postMessage(instead(why));
    } catch {
      // Said once: the reason's own post failing is not reported again.
    }
    return false;
  };
  let sent: unknown;
  try {
    const own = withOwnBuffers(msg, maxBytes);
    if (!own) return sayInstead(`it would take more than ${mbOf(maxBytes)} MB of data to send to the preview`);
    if (jsonChars(own.value, limit) > limit) return sayInstead(`it would take more than ${mbOf(limit)} MB of text to send to the preview`);
    sent = own.value;
  } catch (err) {
    return sayInstead(`it could not be measured (${err instanceof Error ? err.message : String(err)})`);
  }
  try {
    return await webview.postMessage(sent);
  } catch (err) {
    return sayInstead(`sending it to the preview failed (${err instanceof Error ? err.message : String(err)})`);
  }
}

/** MB as a whole number with thousands separators. */
function mbOf(bytes: number): string {
  return Math.round(bytes / (1024 * 1024)).toLocaleString("en-US");
}

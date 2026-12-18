/* Spreadsheet formula engine for Sheet Viewer & Editor.
 * Loaded by the webview (as a global, SheetFormula) and by the extension host
 * (require('./formula.js')). Cells are strings; a string that starts with "="
 * is a formula. No dependencies. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.SheetFormula = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  class XlErr { constructor(code) { this.code = code; } }
  const DIV0 = '#DIV/0!', VALUE = '#VALUE!', REF = '#REF!', NAME = '#NAME?', NUM = '#NUM!', NA = '#N/A', CIRC = '#CIRC!';
  // A #CIRC! is one object: a walk through a circle can meet millions of them (an error is never
  // changed once made, and none is told from another by more than its code).
  const CIRCERR = Object.freeze(new XlErr('#CIRC!'));
  const E = (c) => (c === '#CIRC!' ? CIRCERR : new XlErr(c));
  class ParseError extends Error {}
  // Something the engine cannot work out: a defined name, a function it does not have, text it
  // cannot parse. Not an Excel error, so IFERROR, ISERROR and the like never see it: it reaches the
  // cell, which then shows the result the file stores, or #NAME? (an Unworked) when it stores none.
  // One shared object, not an Error: an Error records a stack trace each time it is made, which made
  // a sheet of such formulas take about three times as long.
  class Unsupported {}
  const UNSUPPORTED = new Unsupported();
  // A formula too large to work out here (see MAXREADS and CYCLEREADS): as Unsupported, it shows the
  // result the file stores, marked so, or #NAME? when the file stores none.
  class TooLarge extends Unsupported {}
  const TOOLARGE = new TooLarge();
  class Unworked extends XlErr { constructor() { super(NAME); } }
  // The longest text a formula makes, as in Excel: a longer result is #VALUE!. Each function that makes
  // a text longer than its arguments checks the length before it builds the text, where it can.
  const MAXTEXT = 32767;
  const fits = (n) => { if (n > MAXTEXT) throw E(VALUE); };
  const capped = (t) => { fits(t.length); return t; };
  // A run of n empty cells past the used area, in a TEXTJOIN.
  class Blanks { constructor(n) { this.n = n; } }

  const colToNum = (s) => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; };
  const numToCol = (n) => { let s = ''; for (n++; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };

  // ---------------------------------------------------------------- tokenizer
  const NUMRE = /(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/y;
  const ERRRE = /#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!)/iy;
  const REFRE = /(?:(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!)?(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?(?![A-Za-z0-9_(])/y;
  const COLRE = /(?:(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!)?\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_(])/y;
  const IDRE = /[A-Za-z_\\][A-Za-z0-9_.]*/y;

  function parseAddr(a) {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(a);
    return { c: colToNum(m[1]), r: parseInt(m[2], 10) - 1 };
  }

  function tokenize(src) {
    const t = []; const n = src.length; let i = 0;
    while (i < n) {
      const ch = src[i];
      if (/\s/.test(ch)) { i++; continue; }
      if (ch === '"') {
        let s = ''; i++;
        for (;;) {
          if (i >= n) throw new ParseError('unterminated string');
          if (src[i] === '"') { if (src[i + 1] === '"') { s += '"'; i += 2; continue; } i++; break; }
          s += src[i++];
        }
        t.push({ t: 'str', v: s }); continue;
      }
      NUMRE.lastIndex = i; let m = NUMRE.exec(src);
      if (m && /[0-9.]/.test(ch)) { t.push({ t: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
      if (ch === '#') {
        ERRRE.lastIndex = i; m = ERRRE.exec(src);
        if (!m) throw new ParseError('bad error literal');
        t.push({ t: 'err', v: m[0].toUpperCase() }); i += m[0].length; continue;
      }
      REFRE.lastIndex = i; m = REFRE.exec(src);
      if (m) {
        const a = parseAddr(m[3]); const b = m[4] ? parseAddr(m[4]) : a;
        // single: 0 a range, 1 one cell with a $, 2 one cell without (it may be a name spelled like a
        // cell, see refNames). A number, not another field: each reference node holds its token's fields.
        t.push({ t: 'ref', sheet: m[1] != null ? m[1].replace(/''/g, "'") : m[2], r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c), single: m[4] ? 0 : m[3].includes('$') ? 1 : 2 });
        i += m[0].length; continue;
      }
      COLRE.lastIndex = i; m = COLRE.exec(src);
      if (m) {
        const a = colToNum(m[3]); const b = colToNum(m[4]);
        t.push({ t: 'ref', sheet: m[1] != null ? m[1].replace(/''/g, "'") : m[2], r1: 0, c1: Math.min(a, b), r2: -1, c2: Math.max(a, b), single: 0 });
        i += m[0].length; continue;
      }
      if (ch === "'") { // quoted sheet name that was not followed by a valid ref
        throw new ParseError('bad sheet reference');
      }
      IDRE.lastIndex = i; m = IDRE.exec(src);
      if (m) {
        let name = m[0]; i += name.length;
        let j = i; while (j < n && /\s/.test(src[j])) j++;
        if (src[j] === '(') { t.push({ t: 'fn', v: name.toUpperCase().replace(/^_XLFN\.|^_XLWS\./, '') }); i = j; continue; }
        const up = name.toUpperCase();
        if (up === 'TRUE' || up === 'FALSE') { t.push({ t: 'bool', v: up === 'TRUE' }); continue; }
        t.push({ t: 'name', v: name }); continue;
      }
      const two = src.substr(i, 2);
      if (two === '<>' || two === '<=' || two === '>=') { t.push({ t: 'op', v: two }); i += 2; continue; }
      if ('+-*/^&=<>%(),;'.includes(ch)) { t.push({ t: 'op', v: ch === ';' ? ',' : ch }); i++; continue; }
      throw new ParseError('unexpected ' + ch);
    }
    return t;
  }

  // ------------------------------------------------------------------- parser
  // The deepest nesting of brackets, functions and signs a formula may have: a deeper one is not worked
  // out (its stored result shows). Excel allows 64 levels of functions. Each level takes the parser
  // about 0.8 KB of stack, so this keeps it to a tenth of the stack.
  const MAXNEST = 128;
  function parse(src) {
    const tk = tokenize(src); let p = 0; let nest = 0;
    const deeper = () => { if (++nest > MAXNEST) throw new ParseError('nested too deep'); };
    const isOp = (v) => tk[p] && tk[p].t === 'op' && tk[p].v === v;
    const bin = (ops, sub) => () => {
      let a = sub();
      while (tk[p] && tk[p].t === 'op' && ops.includes(tk[p].v)) { const op = tk[p++].v; a = { k: 'bin', op, a, b: sub() }; }
      return a;
    };
    function primary() {
      const x = tk[p++];
      if (!x) throw new ParseError('unexpected end');
      switch (x.t) {
        case 'num': return { k: 'lit', v: x.v };
        case 'str': return { k: 'lit', v: x.v };
        case 'bool': return { k: 'lit', v: x.v };
        case 'err': return { k: 'err', v: x.v };
        case 'name': return { k: 'name', v: x.v };
        case 'ref': return { k: 'ref', ...x };
        case 'fn': {
          p++; // (
          deeper();
          const args = [];
          if (isOp(')')) { p++; return { k: 'fn', name: x.v, args }; }
          for (;;) {
            if (isOp(',')) { args.push({ k: 'empty' }); p++; if (isOp(')')) { args.push({ k: 'empty' }); p++; break; } continue; }
            if (isOp(')')) { args.push({ k: 'empty' }); p++; break; }
            args.push(cmp());
            if (isOp(',')) { p++; if (isOp(')')) { args.push({ k: 'empty' }); p++; break; } continue; }
            if (isOp(')')) { p++; break; }
            throw new ParseError('expected , or )');
          }
          nest--;
          return { k: 'fn', name: x.v, args };
        }
        case 'op':
          if (x.v === '(') { deeper(); const e = cmp(); if (!isOp(')')) throw new ParseError('expected )'); p++; nest--; return e; }
      }
      throw new ParseError('unexpected token');
    }
    function post() { let a = primary(); while (isOp('%')) { p++; a = { k: 'pct', a }; } return a; }
    function unary() {
      if (isOp('-')) { p++; deeper(); const a = unary(); nest--; return { k: 'neg', a }; }
      if (isOp('+')) { p++; deeper(); const a = unary(); nest--; return a; }
      return post();
    }
    const pow = bin(['^'], unary);
    const mul = bin(['*', '/'], pow);
    const add = bin(['+', '-'], mul);
    const cat = bin(['&'], add);
    const cmp = bin(['=', '<>', '<', '>', '<=', '>='], cat);
    const ast = cmp();
    if (p < tk.length) throw new ParseError('trailing input');
    return ast;
  }

  // ---------------------------------------------------------------- utilities
  const EPOCH = Date.UTC(1899, 11, 30);
  const serialOf = (y, m, d) => Math.floor((Date.UTC(y, m - 1, d) - EPOCH) / 864e5);
  const dateOf = (s) => new Date(EPOCH + Math.floor(s) * 864e5);
  const NUMLIT = /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/;

  function fmtNum(v) {
    if (!isFinite(v)) return v !== v ? '#NUM!' : '#NUM!';
    if (Number.isInteger(v) && Math.abs(v) < 1e21) return String(v);
    return String(parseFloat(v.toPrecision(15)));
  }
  function display(v) {
    if (v instanceof XlErr) return v.code;
    if (v === null || v === undefined) return '';
    if (typeof v === 'number') return fmtNum(v);
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return String(v);
  }
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

  // shift: days from the workbook's day 0 to 1899-12-30 (1462 in the 1904 date system).
  function textFmt(v, fmt, shift) {
    if (typeof v === 'string') return v;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    v = v === null ? 0 : v;
    if (/[ymdhs]/i.test(fmt.replace(/"[^"]*"/g, '')) && !/[0#]/.test(fmt.replace(/"[^"]*"/g, ''))) {
      const d = dateOf(v + (shift || 0)); const frac = v - Math.floor(v);
      const secs = Math.round(frac * 86400);
      const H = Math.floor(secs / 3600), Mi = Math.floor(secs / 60) % 60, S = secs % 60;
      let prev = '';
      return fmt.replace(/yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|"[^"]*"/gi, (tok) => {
        const t = tok.toLowerCase(); let out;
        if (tok[0] === '"') out = tok.slice(1, -1);
        else if (t === 'yyyy') out = String(d.getUTCFullYear());
        else if (t === 'yy') out = String(d.getUTCFullYear()).slice(-2);
        else if (t === 'mmmm') out = MONTHS[d.getUTCMonth()];
        else if (t === 'mmm') out = MONTHS[d.getUTCMonth()].slice(0, 3);
        else if (t === 'mm' || t === 'm') {
          const isMin = prev === 'h' || prev === 'hh';
          const n = isMin ? Mi : d.getUTCMonth() + 1; out = t === 'mm' ? String(n).padStart(2, '0') : String(n);
        } else if (t === 'dddd') out = DAYS[d.getUTCDay()];
        else if (t === 'ddd') out = DAYS[d.getUTCDay()].slice(0, 3);
        else if (t === 'dd') out = String(d.getUTCDate()).padStart(2, '0');
        else if (t === 'd') out = String(d.getUTCDate());
        else if (t === 'hh') out = String(H).padStart(2, '0');
        else if (t === 'h') out = String(H);
        else if (t === 'ss') out = String(S).padStart(2, '0');
        else if (t === 's') out = String(S);
        else out = H >= 12 ? 'PM' : 'AM';
        prev = t; return out;
      });
    }
    const pct = fmt.includes('%');
    let n = pct ? v * 100 : v;
    const parts = fmt.split('.');
    const decPart = (parts[1] || '').replace(/[^0#]/g, '');
    const intFmt = parts[0];
    const thousands = /,/.test(intFmt);
    const zeros = (intFmt.match(/0/g) || []).length;
    const pre = (/^[^0#]*/.exec(intFmt) || [''])[0].replace(/[,%]/g, '').replace(/"/g, '');
    const suf = pct ? '%' + ((fmt.split('%')[1] || '').replace(/[0#.,]/g, '').replace(/"/g, '')) : (/[^0#.,]*$/.exec(fmt) || [''])[0].replace(/"/g, '');
    // toFixed() takes at most 100 decimals.
    if (decPart.length > 100) throw UNSUPPORTED;
    let s = Math.abs(n).toFixed(decPart.length);
    let [ip, dp] = s.split('.');
    ip = ip.padStart(zeros, '0'); if (!zeros && ip === '0' && /#/.test(intFmt) && dp) ip = '';
    if (thousands) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    if (dp !== undefined) { let keep = dp; const opt = (decPart.match(/#+$/) || [''])[0].length; if (opt) keep = dp.replace(new RegExp('0{0,' + opt + '}$'), ''); dp = keep; }
    return (n < 0 && +s !== 0 ? '-' : '') + pre + ip + (dp ? '.' + dp : '') + suf;
  }

  // ------------------------------------------------------------- wildcards
  const STAR = -1, ONE = -2;
  // A code unit as a JavaScript /i regular expression (no u flag) compares it: its upper case, when
  // that is one code unit and does not take a non-ASCII character to an ASCII one (so "ſ" is not "S").
  const folded = new Map();
  function foldCase(ch) {
    if (ch < 128) return ch >= 97 && ch <= 122 ? ch - 32 : ch;
    let f = folded.get(ch);
    if (f === undefined) {
      const u = String.fromCharCode(ch).toUpperCase();
      f = u.length === 1 && u.charCodeAt(0) >= 128 ? u.charCodeAt(0) : ch;
      folded.set(ch, f);
    }
    return f;
  }
  // The pattern `pat` (globOf: folded code units, STAR, ONE) as the runs between its *s, each matched
  // as a whole. Matching s: the first run must be at its start and the last at its end; each run
  // between is found from where the one before it ended, at its first place, which leaves the most
  // room for the runs after it, so a match is found if there is one. A run without ? is found by
  // indexOf; one with ? by Shift-And, a bit for each of its characters. The time is the text's
  // length times (1 + the run's length / 32) at most, whatever the pattern: a regular expression, or
  // a matcher that went back to the last *, took the text's length times the pattern's.
  function globTest(pat) {
    const runs = [];
    let at = 0;
    for (let k = 0; k <= pat.length; k++) {
      if (k < pat.length && pat[k] !== STAR) continue;
      runs.push(runOf(pat.slice(at, k)));
      at = k + 1;
    }
    const star = runs.length > 1;
    const first = runs[0], last = runs[runs.length - 1];
    return (text) => {
      const n = text.length;
      if (!star) return n === first.len && runAt(first, text, 0);
      if (first.len + last.len > n || !runAt(first, text, 0) || !runAt(last, text, n - last.len)) return false;
      if (runs.length === 2) return true;
      const f = foldedText(text);
      const end = n - last.len;
      let pos = first.len;
      for (let k = 1; k < runs.length - 1; k++) {
        const run = runs[k];
        if (run.len === 0) continue;
        const i = run.plain !== null ? f.indexOf(run.plain, pos) : shiftAnd(run, f, pos, end);
        if (i < 0 || i + run.len > end) return false;
        pos = i + run.len;
      }
      return true;
    };
  }
  // A run of the pattern: its folded code units (ONE for ?), as text when it has no ?.
  function runOf(codes) {
    const run = { codes, len: codes.length, plain: null, masks: null, any: null };
    if (codes.indexOf(ONE) < 0) { run.plain = String.fromCharCode.apply(null, codes); return run; }
    // Shift-And: bit k of the mask of a code unit is set when the run's k-th character matches it.
    const words = (codes.length + 31) >>> 5;
    const any = new Uint32Array(words);
    for (let k = 0; k < codes.length; k++) if (codes[k] === ONE) any[k >>> 5] |= 1 << (k & 31);
    const masks = new Map();
    for (let k = 0; k < codes.length; k++) {
      if (codes[k] === ONE) continue;
      let m = masks.get(codes[k]);
      if (m === undefined) { m = any.slice(); masks.set(codes[k], m); }
      m[k >>> 5] |= 1 << (k & 31);
    }
    run.masks = masks; run.any = any;
    return run;
  }
  // True when `run` matches `text` from `at` (the text not folded yet).
  function runAt(run, text, at) {
    const codes = run.codes;
    for (let k = 0; k < codes.length; k++) if (codes[k] !== ONE && codes[k] !== foldCase(text.charCodeAt(at + k))) return false;
    return true;
  }
  // The text with each code unit folded (see foldCase).
  function foldedText(text) {
    let out = '';
    for (let i = 0; i < text.length; i += 8192) {
      const part = [];
      const e = Math.min(text.length, i + 8192);
      for (let j = i; j < e; j++) part.push(foldCase(text.charCodeAt(j)));
      out += String.fromCharCode.apply(null, part);
    }
    return out;
  }
  // The first place from `from` where `run` (with a ?) matches the folded text f and ends by `end`, or -1.
  function shiftAnd(run, f, from, end) {
    const len = run.len, words = run.any.length, top = (len - 1) >>> 5, bit = 1 << ((len - 1) & 31);
    const d = new Uint32Array(words);
    for (let j = from; j < end; j++) {
      const m = run.masks.get(f.charCodeAt(j)) || run.any;
      let carry = 1;
      for (let w = 0; w < words; w++) {
        const x = d[w];
        d[w] = ((x << 1) | carry) & m[w];
        carry = x >>> 31;
      }
      if (d[top] & bit) return j - len + 1;
    }
    return -1;
  }

  // ------------------------------------------------------------- depth bound
  // A formula reads the cells it refers to, and each of those its own, one call inside the other: a
  // chain of 3,000 running totals is 3,000 calls deep, more than a stack holds. The engine counts how
  // deep it is, in levels: a formula costs FIXED levels and one more for each level of its tree that
  // ev() goes down (a function FNLEVELS, for its helpers). Measured in Node, a level takes at most
  // about 160 bytes of stack, so MAXDEPTH keeps a chain to about a tenth of the 984 KB a stack has in
  // Node and in the webview; with the parser's share (MAXNEST) and a formula's own tree (MAXTREE), a
  // quarter. A cell that would go past MAXDEPTH is worked out first, from the top (see top() below).
  const MAXDEPTH = 600, MAXTREE = 400, FIXED = 2, FNLEVELS = 3;
  // storedWithin's budget ran out: neither an error value nor a limit of the formula's, so no
  // handler on the way out keeps it as a cell's result.
  const SPENT = Object.freeze({ spent: true });
  // Reads between two looks at the clock in storedWithin.
  const CLOCKSTEP = 4096;
  // Most formulas are small, and count as LIGHT; a larger one has its own count (createEngine's heavy).
  const LIGHT = 8;
  // The speed-ups (see createEngine's fast): ranges of fewer cells than SMALL take the walk. What
  // the prefixes and indexes keep is counted in words of 8 bytes, as measured in V8: a value or a sum
  // 1, a new key of an index's map 6 to 12 and its text a word for each 4 characters (see WORDS),
  // another place under a key 1; together they keep SLOTS words at most (64 MB). The memo keeps
  // MEMOS calls and MEMOWORDS words (16 MB: 8 a call, and its key's characters) at most.
  const SMALL = 32, SLOTS = 8000000, MEMOS = 100000, MEMOWORDS = 2000000;
  // The words a key of an index's map takes: the entry (n words), and a text key's own characters.
  const keyWords = (n, k) => (typeof k === 'string' ? n + 3 + Math.ceil(k.length / 4) : n);
  // A formula whose ranges hold more than MAXREADS cells, each range cut to its sheet's used area
  // (see usedRows: the sheet's rows and its longest row as the model holds them, empty cells inside
  // them counted), is not worked out: the most cells a workbook holds
  // (MAX_WORKBOOK_CELLS in limits.ts), so a formula may read a whole workbook once, and none may read
  // more. A function of the formula's text and the workbook only, the same in every order.
  const MAXREADS = 20000000;
  // In circular references through ranges, a range's walk meets a cell being worked out (#CIRC!),
  // and what it read cannot be kept for the next call (see fast): each call walks again. The cells
  // such walks read, over one engine (one pass over the workbook), are counted, each read once: the
  // reads of an outermost walk (with the walks inside it) that met such a cell. Past CYCLEREADS, a
  // walk stops at its next read when its cell is in a circle (see lowMet), a walk stops where it meets
  // a cell being worked out, and one with a range it reads whole that holds a cell being worked out
  // stops at its first read of that range (see memoized); its formula shows the stored result. A
  // formula is in a circle, as Excel counts one, when it reads, directly or through a range or a
  // chain of cells, a cell that reads it back (Excel reports a circular reference). A formula in no
  // circle is always worked out, whatever the budget. Which formulas of a circle are stopped depends
  // on the order the cells are asked for in, unlike MAXREADS.
  const CYCLEREADS = 10000000;
  const DEEPTREE = {};
  // The levels ev() goes down to work out the tree n: a run of one level's operators (A1+A2+A3) is a
  // single level, worked out in a loop (see ev). Past MAXTREE the count stops.
  function treeLevels(n, d) {
    if (d > MAXTREE) throw DEEPTREE;
    switch (n.k) {
      case 'neg': case 'pct': return 1 + treeLevels(n.a, d + 1);
      case 'bin': {
        let h = 0, x = n;
        for (; x.k === 'bin'; x = x.a) h = Math.max(h, treeLevels(x.b, d + 1));
        return 1 + Math.max(h, treeLevels(x, d + 1));
      }
      case 'fn': { let h = 0; for (const a of n.args) h = Math.max(h, treeLevels(a, d + FNLEVELS)); return FNLEVELS + h; }
      default: return 1;
    }
  }
  // A tree too deep to work out is a formula the engine cannot work out.
  function levelsOf(ast) {
    let h;
    try { h = treeLevels(ast, 0); } catch (e) { if (e === DEEPTREE) h = MAXTREE + 1; else throw e; }
    if (h > MAXTREE) throw new ParseError('too deep');
    return FIXED + h;
  }
  // A cell's key in the engine's maps: one number for the sheet, row and column (at most 65,536
  // sheets, 1,048,576 rows and 16,384 columns: 50 bits, exact in a double). A number is made and
  // compared faster than a text such as "0:12:3", which each read built before.
  const cellKey = (si, r, c) => (si * 1048576 + r) * 16384 + c;
  // V8's message for a stack that ran out (Node, and the webview's Chromium).
  const STACK_OUT = 'Maximum call stack size exceeded';
  // A stack that ran out: as a RangeError, or as the SyntaxError V8 gives when it runs out while it
  // compiles a regular expression.
  const stackOut = (e) => (e instanceof RangeError && e.message === STACK_OUT) || (e instanceof SyntaxError && typeof e.message === 'string' && e.message.endsWith(': Stack overflow'));
  // Thrown, all the way out, by a cell that would go past MAXDEPTH: the cell is in where.
  class TooDeep {}

  // ------------------------------------------------------------------- engine
  function createEngine(sheets, opts) {
    opts = opts || {};
    const cache = new Map(); const busy = new Map(); const asts = new Map();
    // The levels of the formulas heavier than LIGHT, by tree; depth: the levels of the cells in busy.
    const heavy = new Map();
    let depth = 0;
    // Cells worked out in a part of the chain set aside (see top()): as busy as the cells in busy,
    // each with the level it is held at (see lowMet): 0 when top() holds it; just above the cell
    // set aside (at0 + 1.5) when setAside() does, so only that cell and those below it in the
    // deep cell's own work read it in a circle.
    const held = new Map();
    const TOODEEP = new TooDeep();
    // opts.maxDepth: another MAXDEPTH, for tests (a small one sets cells aside every few calls).
    const maxDepth = opts.maxDepth || MAXDEPTH;
    // overflow: set when the stack ran out in the cell (see cellValue): only top() works it out again.
    const where = { si: 0, r: 0, c: 0, w: 0, path: null, overflow: false };

    // Walks that survive a restart (see top() and setAside()). A cell set aside by TOODEEP is worked out again from
    // the start once the cell deeper in its chain is done; without these, each walk of a range it had
    // begun would read its cells again, so an aggregate over n long chains read about n * n / 2 cells.
    // A walk keeps its place and what it has added up in a state object; when TOODEEP goes through the
    // cell, the states of its walks (and the results of the walks it had finished) are kept under the
    // cell's key, and its next start takes them back and goes on from there. A state moves on only
    // after every read of a position has returned, so it holds what a walk that was never stopped had
    // at that place, and the values it was made from are all done (cached) by then. The cell is worked
    // out again with the same cells busy and held, as top() or setAside() restarts it in the same
    // place, so it reads the same values in the same order: the result is the same. The kept states go when the cell is
    // done, and all of them when top() returns.
    const resume = new Map();
    // Per level of cells being worked out (lvl, the number in busy): the states taken back for that
    // cell, and the states and results of its walks so far, as [key, state] pairs (see keepAll).
    let lvl = 0;
    // lowMet[l]: the lowest level of a cell being worked out that the work of the cell at level l met
    // (Infinity for none). A held cell has the level it is held at (see held): 0 when top() holds
    // it, below every level; between the cell set aside and the deep cell when setAside() does. The cells at levels lowMet[l] to l
    // read each other in a circle, so the cell at level l is in one when lowMet[l] <= l.
    const takenAt = [], keptAt = [], keptLen = [], lowMet = [Infinity];
    // A walk's state for this cell and `key` (a function's arguments or a tree node: one per call
    // site, and the cell's key apart), taken back if the cell was stopped before, or undefined.
    const take = (key) => { const m = takenAt[lvl]; if (m === null || m === undefined) return undefined; const st = m.get(key); if (st !== undefined) m.delete(key); return st; };
    // Notes a walk's state (stopped by TOODEEP) or result (done), for keepAll if the cell is stopped.
    const note = (key, st) => { let a = keptAt[lvl]; if (a === undefined) a = keptAt[lvl] = []; const n = keptLen[lvl]; a[n] = key; a[n + 1] = st; keptLen[lvl] = n + 2; };
    // A walk that can stop and go on, written in each function as
    //   const st = begin(key, init); if (st.done) return ended(st);
    //   try { ...work on st...; return end(key, result); } catch (e) { stop(key, st, e); throw e; }
    // (the work runs in the function's own frame: a helper that called it would add to the stack each
    // level of a chain takes). st is taken back from a restart, or made by init; a result or an error
    // value the walk ends with is kept for a restart too.
    const begin = (key, init) => { const st = take(key); return st === undefined ? init() : st; };
    const ended = (st) => { if (st.err) throw st.err; return st.value; };
    const end = (key, v) => { note(key, { done: true, value: v }); return v; };
    const stop = (key, st, e) => { if (e === TOODEEP) note(key, st); else if (e instanceof XlErr) note(key, { done: true, err: e }); };
    // A RangeError reached the cell at at0 in busy (of level `level`, depth `d`) from a cell inside
    // it that may have run out of stack in its own way out, before it was no longer busy: what any
    // cell inside it left is undone.
    function unwound(at0, level, d) {
      if (busy.size > at0 + 1) { let i = 0; for (const k of busy.keys()) if (i++ > at0) busy.delete(k); }
      for (let i = level + 1; i <= lvl; i++) { if (lowMet[i] < lowMet[level]) lowMet[level] = lowMet[i]; takenAt[i] = null; const a = keptAt[i]; if (a !== undefined) a.fill(undefined); keptLen[i] = 0; }
      lvl = level; depth = d;
    }
    // TOODEEP has come back to a cell in the first half of the depth, the cell at at0 in where.path
    // (still busy). The cells between it and the deep cell (where) were left; as top() does, they are
    // held (as busy as before, so a cycle through them is found the same way) while the deep cell is
    // worked out from here, with half the depth or more to go. The deep cell may stop deeper again:
    // each cell stopped at is worked out the same way, and its own chain then holds too. True when the
    // deep cell is done (or ended in an error value, Unworked included, kept in the cache): this cell's
    // walks then go on from where they stopped (see begin). False, with where.path the full chain
    // again, when a deep cell cannot even start here: the TOODEEP goes on out.
    const halfDepth = maxDepth / 2;
    function setAside(at0) {
      if (where.overflow || depth + where.w > maxDepth) return false;
      // As in top(): parts[k] holds the cells left when cell k of aside (si, r, c) stopped; the first
      // part is this cell's own.
      const aside = [], parts = [];
      const hold = () => { const path = where.path; where.path = null; const part = path.length > at0 + 1 ? path.slice(at0 + 1) : []; for (const k of part) held.set(k, at0 + 1.5); parts.push(part); };
      hold();
      let si = where.si, r = where.r, c = where.c;
      try {
        for (;;) {
          try { cellValue(si, r, c); } catch (e) {
            if (e === TOODEEP) {
              if (!where.overflow && depth + where.w <= maxDepth) { aside.push(si, r, c); hold(); si = where.si; r = where.r; c = where.c; continue; }
              // Out to a cell higher up, with every cell left on the way in its chain.
              const path = where.path, out = path.slice(0, at0 + 1);
              for (const part of parts) for (const k of part) out.push(k);
              for (let i = at0 + 1; i < path.length; i++) out.push(path[i]);
              where.path = out;
              return false;
            }
            // Unworked: the cache has it; the cells above meet it again on their way down.
            if (!(e instanceof Unsupported)) throw e;
          }
          // Done: the cell stopped for it goes again, its part no longer held.
          for (const k of parts.pop()) held.delete(k);
          if (aside.length === 0) break;
          c = aside.pop(); r = aside.pop(); si = aside.pop();
        }
      } finally {
        for (const part of parts) for (const k of part) held.delete(k);
      }
      // This cell's walks stopped (keptAt) go on from there on its next try.
      const n = keptLen[lvl];
      if (n > 0) {
        let m = takenAt[lvl];
        if (m === null || m === undefined) m = takenAt[lvl] = new Map();
        const a = keptAt[lvl];
        for (let i = 0; i < n; i += 2) { m.set(a[i], a[i + 1]); a[i] = a[i + 1] = undefined; }
        keptLen[lvl] = 0;
      }
      return true;
    }
    // TOODEEP goes through the cell `key`: keep the states and results of its walks for its restart.
    function keepAll(key) {
      const n = keptLen[lvl];
      let m = takenAt[lvl];
      if (n === 0 && (m === null || m === undefined)) return;
      if (m === null || m === undefined) m = new Map();
      const a = keptAt[lvl];
      for (let i = 0; i < n; i += 2) { m.set(a[i], a[i + 1]); a[i] = a[i + 1] = undefined; }
      keptLen[lvl] = 0;
      resume.set(key, m);
    }

    // Exact speed-ups, kept with the engine (a new engine is made after each change of a cell): a
    // memo of whole calls, a running SUM down a column, a group index for COUNTIF, SUMIF, COUNTIFS
    // and SUMIFS, and a first-match index for exact VLOOKUP, HLOOKUP and MATCH. Each gives what the
    // walk gives, and reads no cell the walk would not, in no other order. They rest on one rule, the
    // one item 1's kept walks rest on too: a cell's value, once in the cache, never changes, and only
    // a read that meets a busy or held cell (#CIRC!, which the cache does not keep) depends on when it
    // is made. A kept walk is used only by the same cell, with the same cells busy and held, so it may
    // hold such reads; what is kept here serves other cells, so it holds none: nothing is kept from
    // work during which any read met a busy or held cell (circs, counted in cellValue, moved).
    // opts.fast === false: none of them (for tests, which compare with the walk).
    const fast = opts.fast !== false;
    // opts.slots, opts.memoWords: another SLOTS or MEMOWORDS, for tests.
    const slotsMax = opts.slots || SLOTS, memoMax = opts.memoWords || MEMOWORDS;
    let circs = 0;
    const hits = { memo: 0, prefix: 0, group: 0, lookup: 0, sorted: 0 };
    const memo = new Map(), prefixes = new Map(), snaps = new Map(), looks = new Map(), seen = new Set();
    // The words the prefixes and indexes hold, all together (see SLOTS): past slotsMax, the walk.
    // memoWords: the memo's (see MEMOWORDS).
    let slots = 0, memoWords = 0;
    // Cells read (cellValue calls), and those read by walks that met a cell being worked out (see CYCLEREADS).
    // widest: the most cells one formula's ranges held so far (see stats).
    // outerR0: nread when the outermost walk under way began (see memoized).
    let nread = 0, cycleReads = 0, widest = 0, outerR0 = 0, outerC0 = 0;
    // A budget for storedWithin: past readEnd reads, or past the clock's `until` (looked at every
    // CLOCKSTEP reads), the work stops with SPENT. readCap is the next read to look at: Infinity
    // outside storedWithin, so a read costs one comparison.
    let readCap = Infinity, readEnd = Infinity, until = Infinity;
    function overCap() {
      if (nread > readEnd || Date.now() > until) throw SPENT;
      readCap = Math.min(readEnd, nread + CLOCKSTEP);
    }
    // opts.maxReads, opts.cycleReads: other limits, for tests.
    const maxReads = opts.maxReads || MAXREADS, cycleMax = opts.cycleReads || CYCLEREADS;
    // The formulas not worked out as too large (cellKey).
    const large = new Set();
    // The ranges of each formula that has any (by tree), and the cells they hold for the sheet last asked.
    const rangesOf = new Map();

    const sheetIndex = (name, cur) => {
      if (name == null) return cur;
      const lc = name.toLowerCase();
      for (let i = 0; i < sheets.length; i++) if ((sheets[i].name || '').toLowerCase() === lc) return i;
      return -1;
    };
    const rawAt = (si, r, c) => { const row = sheets[si] && sheets[si].cells[r]; return row ? row[c] : undefined; };
    const isFormula = (s) => typeof s === 'string' && s.length > 1 && s[0] === '=';
    const coerceRaw = (s) => {
      if (s === undefined || s === null || s === '') return null;
      if (typeof s !== 'string') return s;
      if (NUMLIT.test(s.trim())) return parseFloat(s);
      const u = s.trim().toUpperCase();
      if (u === 'TRUE') return true; if (u === 'FALSE') return false;
      return s;
    };

    // opts.kept(si): the cells of sheet si whose text is not what they hold (a workbook's dates and
    // error values), as { kv, texts }: kv is flat [row, col, value] triples in row-major order and
    // texts[i] the text triple i was listed with. A date reads as its serial number, an error value
    // (text starting with #) as that error, and a value of null (or NaN) marks text that is text, though
    // it reads like a number or TRUE ("007", "TRUE"). A cell whose text changed since is read as typed.
    // opts.date1904: serial numbers count days from 1904-01-01, as the workbook's do.
    const shift = opts.date1904 ? 1462 : 0;
    const keptBySheet = [];
    function keptValue(si, r, c, rw) {
      let k = keptBySheet[si];
      if (k === undefined) k = keptBySheet[si] = (opts.kept && opts.kept(si)) || null;
      if (!k) return undefined;
      const kv = k.kv;
      let lo = 0, hi = kv.length / 3 - 1;
      while (lo <= hi) {
        const mid = (lo + hi) >> 1, mr = kv[mid * 3], mc = kv[mid * 3 + 1];
        if (mr < r || (mr === r && mc < c)) lo = mid + 1;
        else if (mr > r || mc > c) hi = mid - 1;
        else {
          if (k.texts[mid] !== rw) return undefined;
          const v = kv[mid * 3 + 2];
          return v === null || v !== v ? rw : rw[0] === '#' ? E(rw) : v;
        }
      }
      return undefined;
    }

    // opts.fallback(si, r, c, text): the result the file stores for the formula `text` in that cell,
    // or undefined (or null) for none. A formula the engine cannot work out shows it (see Unsupported).
    // opts.storedOnly: every formula shows its stored result and none is worked out (a workbook with a
    // cut sheet, whose formulas would be worked out over only the cells shown).
    // opts.refNames: the defined names spelled like a cell ("TAX2023", from an old .xls); a reference
    // spelled so, with no $, cannot be worked out, as the engine does not know which is meant. With a
    // sheet too (S!TAX2023 can be a name local to S). A reference holds no text of its own, so each name
    // is kept as the engine spells a reference back: read with parseAddr, as the tokenizer reads one, and
    // written with numToCol and the row (no zeros before it; a row past 2^53 rounded the same way).
    const refKey = (n) => { const s = String(n); if (!/^[A-Za-z]{1,3}\d+$/.test(s)) return s.toLowerCase(); const a = parseAddr(s); return (numToCol(a.c) + (a.r + 1)).toLowerCase(); };
    const refNames = opts.refNames ? new Set(Array.from(opts.refNames, refKey)) : null;
    // True when the reference `n` may be a name spelled like a cell (see refNames): one cell, no $.
    const cellLikeName = (n) => refNames !== null && n.single === 2 && refNames.has((numToCol(n.c1) + (n.r1 + 1)).toLowerCase());
    // The cells (cellKey) that show the file's stored result because they could not be worked out.
    const stored = new Set();
    // `key` is the cell's cellKey, shared with the cache.
    function storedResult(si, r, c, rw, key) {
      const fb = opts.fallback ? opts.fallback(si, r, c, rw) : undefined;
      if (fb === undefined || fb === null) return new Unworked();
      stored.add(key);
      // A stored error ("#N/A" as the file has it) is that error to the cells that read it. The reader
      // keeps an error result as its text (workbookRead.ts), so a text result spelled like an error,
      // such as ="#N/A", is taken as that error too: rare, and the reader does not say which it was.
      return typeof fb === 'string' && Object.prototype.hasOwnProperty.call(ERRCODES, fb) ? E(fb) : fb;
    }

    // The range references in a formula's tree (not one cell), kept for readsOf.
    function noteRanges(ast) {
      let list = null;
      const todo = [ast];
      while (todo.length > 0) {
        const n = todo.pop();
        if (n.k === 'ref') { if (!n.single) (list || (list = [])).push(n); }
        else if (n.k === 'fn') { for (const x of n.args) todo.push(x); }
        else { if (n.a) todo.push(n.a); if (n.b) todo.push(n.b); }
      }
      if (list !== null) rangesOf.set(ast, { list, si: -1, n: 0 });
    }
    // The cells a formula's ranges hold (rg: see rangesOf) in sheet si, each to its sheet's used area.
    function readsOf(rg, si) {
      if (rg.si === si) return rg.n;
      let n = 0;
      for (const x of rg.list) {
        const ti = sheetIndex(x.sheet, si);
        if (ti < 0) continue;
        const g = { si: ti, r1: x.r1, c1: x.c1, r2: x.r2 === -1 ? Math.max(0, usedRows(ti) - 1) : x.r2, c2: x.c2 };
        const b = boxOf(g, rowsOf(g), colsOf(g));
        n += b[0] * b[1];
      }
      rg.si = si; rg.n = n;
      return n;
    }

    // A cell's value without reading it (no read counted, nothing worked out): a cell without a
    // formula, or a formula's value in the cache; undefined for one not worked out yet, or that
    // cannot be (whose read would be UNSUPPORTED).
    function peek(si, r, c) {
      const hit = cache.get(cellKey(si, r, c));
      if (hit !== undefined) return hit instanceof Unworked ? undefined : hit;
      const rw = rawAt(si, r, c);
      if (isFormula(rw) && opts.formulas !== false) return undefined;
      if (opts.kept && typeof rw === 'string' && rw !== '') {
        const v = keptValue(si, r, c, rw);
        if (v !== undefined) return v;
      }
      return coerceRaw(rw);
    }

    function cellValue(si, r, c) {
      nread++;
      if (nread > readCap) overCap();
      // Past the cycle budget, a walk that met a cell being worked out stops at its next read, when
      // the cell reading is in a circle (see lowMet). A cell in none, worked out inside such a walk,
      // reads on.
      if (walking > 0 && cycleReads + (nread - outerR0) > cycleMax && circs !== outerC0 && lowMet[lvl] <= lvl) throw TOOLARGE;
      if (doomed !== null && lvl === doomed.lvl && walking === doomed.walking && si === doomed.si && r >= doomed.r1 && r <= doomed.r2 && c >= doomed.c1 && c <= doomed.c2) throw TOOLARGE;
      const key = cellKey(si, r, c);
      // A cached value is never undefined (see below), so one lookup tells.
      const hit = cache.get(key);
      if (hit !== undefined) {
        // Read by another formula, a cell that cannot be worked out makes it one too.
        if (hit instanceof Unworked && busy.size > 0) throw UNSUPPORTED;
        return hit;
      }
      const rw = rawAt(si, r, c);
      if (!isFormula(rw) || opts.formulas === false) {
        if (opts.kept && typeof rw === 'string' && rw !== '') {
          const v = keptValue(si, r, c, rw);
          if (v !== undefined) return v;
        }
        return coerceRaw(rw);
      }
      // No formula is worked out, so none reads another: this runs for the cell asked for only.
      if (opts.storedOnly) { const s = storedResult(si, r, c, rw, key); cache.set(key, s); return s; }
      if (busy.has(key) || (held.size > 0 && held.has(key))) {
        circs++;
        const m = busy.has(key) ? busy.get(key) : held.get(key);
        if (m < lowMet[lvl]) lowMet[lvl] = m;
        if (walking > 0 && cycleReads + (nread - outerR0) > cycleMax) throw TOOLARGE; return E(CIRC); }
      let ast = asts.get(rw);
      if (!ast) {
        let kept = true;
        try { ast = parse(rw.slice(1)); const w = levelsOf(ast); if (w > LIGHT) heavy.set(ast, w); } catch (e) {
          if (e instanceof ParseError) ast = { k: 'unsup' };
          else if (!stackOut(e)) throw e;
          // The stack ran out while the formula was read: below other cells, it is read again from
          // the top (see the same in the catch below); asked for itself, it cannot be worked out
          // here, and is read again the next time (with more stack, it may be).
          else if (busy.size > 0) {
            where.si = si; where.r = r; where.c = c; where.w = LIGHT; where.path = Array.from(busy.keys()); where.overflow = true;
            throw TOODEEP;
          } else { ast = { k: 'unsup' }; kept = false; }
        }
        if (kept) { asts.set(rw, ast); noteRanges(ast); }
      }
      // Too large to work out (see MAXREADS): what the file stores, before any cell is read.
      if (rangesOf.size > 0) {
        const rg = rangesOf.get(ast);
        const n = rg === undefined ? 0 : readsOf(rg, si);
        if (n > widest) widest = n;
        if (n > maxReads) {
          const v = storedResult(si, r, c, rw, key);
          large.add(key);
          cache.set(key, v);
          if (v instanceof Unworked && busy.size > 0) throw UNSUPPORTED;
          return v;
        }
      }
      const w = heavy.size > 0 ? heavy.get(ast) || LIGHT : LIGHT;
      if (busy.size > 0 && depth + w > maxDepth) {
        where.si = si; where.r = r; where.c = c; where.w = w; where.path = Array.from(busy.keys()); where.overflow = false;
        throw TOODEEP;
      }
      const d0 = depth, at0 = busy.size;
      busy.set(key, lvl + 1);
      depth += w;
      const level = ++lvl;
      lowMet[lvl] = Infinity;
      if (resume.size > 0) { const m = resume.get(key); if (m !== undefined) resume.delete(key); takenAt[lvl] = m === undefined ? null : m; }
      else takenAt[lvl] = null;
      keptLen[lvl] = 0;
      let v;
      let unsupported = false;
      for (;;) {
        try {
          v = ev(ast, si);
          if (v && v.rng) v = scalar(v);
        } catch (e) {
          if (e instanceof XlErr) v = e;
          // The stack ran out (a stack smaller than MAXDEPTH, MAXNEST and MAXTREE allow for) in a cell
          // read by others: it is set aside as for TOODEEP and worked out again from the top, with the
          // whole stack, then the cells above it again (see top()).
          else if (stackOut(e) && (unwound(at0, level, d0 + w), at0 > 0)) {
            keepAll(key); { const n = keptLen[lvl]; if (n > 0) { const a = keptAt[lvl]; for (let i = 0; i < n; i++) a[i] = undefined; keptLen[lvl] = 0; } takenAt[lvl] = null; if (lowMet[lvl] < lowMet[lvl - 1]) lowMet[lvl - 1] = lowMet[lvl]; lvl--; busy.delete(key); depth -= w; }
            where.si = si; where.r = r; where.c = c; where.w = w; where.path = Array.from(busy.keys()); where.overflow = true;
            throw TOODEEP;
          }
          // Another RangeError, or the stack run out with the whole stack (the cell asked for): a limit
          // of JavaScript's, not of the formula: the engine cannot work it out, and the cell shows the
          // file's result.
          else if (e instanceof Unsupported || e instanceof RangeError || stackOut(e)) { unsupported = true; if (e === TOOLARGE) large.add(key); }
          // A cell in the first half of the depth works out the deep cell itself and goes again.
          else if (e === TOODEEP && d0 <= halfDepth && setAside(at0)) continue;
          else { if (e === TOODEEP) keepAll(key); { const n = keptLen[lvl]; if (n > 0) { const a = keptAt[lvl]; for (let i = 0; i < n; i++) a[i] = undefined; keptLen[lvl] = 0; } takenAt[lvl] = null; if (lowMet[lvl] < lowMet[lvl - 1]) lowMet[lvl - 1] = lowMet[lvl]; lvl--; busy.delete(key); depth -= w; } throw e; }
        }
        break;
      }
      // The cell is no longer being worked out. Not in a finally (one handler a level makes TOODEEP's
      // way out of a long chain cheaper) and not in a function (no call where the stack may be full).
      { const n = keptLen[lvl]; if (n > 0) { const a = keptAt[lvl]; for (let i = 0; i < n; i++) a[i] = undefined; keptLen[lvl] = 0; } takenAt[lvl] = null; if (lowMet[lvl] < lowMet[lvl - 1]) lowMet[lvl - 1] = lowMet[lvl]; lvl--; busy.delete(key); depth -= w; }
      if (unsupported) v = storedResult(si, r, c, rw, key);
      if (v === null || v === undefined) v = 0;
      cache.set(key, v);
      if (v instanceof Unworked && busy.size > 0) throw UNSUPPORTED;
      return v;
    }

    const usedRows = (si) => (sheets[si] ? sheets[si].cells.length : 0);
    // The used area of a sheet: its rows, and the length of its longest row, as the model holds them
    // (cells inside may be empty). A cell past either holds nothing, reads as empty and is never worked out, so a walk over a range visits only the part
    // inside it, and counts the rest. A range keeps its size (ROWS, COLUMNS, INDEX, COUNTBLANK, MATCH's
    // positions), and a walk the same order, so every result is what a walk of every cell gives.
    const widths = [];
    const usedCols = (si) => {
      let w = widths[si];
      if (w === undefined) {
        w = 0;
        const cells = sheets[si] ? sheets[si].cells : [];
        for (let r = 0; r < cells.length; r++) { const row = cells[r]; if (row && row.length > w) w = row.length; }
        widths[si] = w;
      }
      return w;
    };
    const rowsOf = (g) => g.r2 - g.r1 + 1, colsOf = (g) => g.c2 - g.c1 + 1;
    // Of a walk of rows x cols positions over the cells from (g.r1, g.c1) of g's sheet, the rows and
    // columns from that corner that can hold anything: [rows, cols].
    const boxOf = (g, rows, cols) => [Math.max(0, Math.min(rows, usedRows(g.si) - g.r1)), Math.max(0, Math.min(cols, usedCols(g.si) - g.c1))];
    // The cells of g that a walk does not visit (past its used area): all empty.
    const unvisited = (g) => { const [h, w] = boxOf(g, rowsOf(g), colsOf(g)); return rowsOf(g) * colsOf(g) - h * w; };
    const at = (g, r, c) => cellValue(g.si, g.r1 + r, g.c1 + c);
    // A walk of rows x cols positions over several ranges at once (each read at the same offset from
    // its corner): calls visit(i, j), in row-major order, at each position where any of them can hold
    // anything, and returns how many it visited. Elsewhere every one of them is empty. A position is
    // visited for all ranges or none, so what each range's cells give is what a full walk gives.
    // st.r, st.c: the place to go on from (see begin); st.seen counts the positions visited.
    function walkAll(gs, rows, cols, visit, st) {
      const boxes = gs.map((g) => boxOf(g, rows, cols));
      let h = 0;
      for (const b of boxes) if (b[0] > h) h = b[0];
      for (; st.r < h; st.r++, st.c = 0) {
        let w = 0;
        for (const b of boxes) if (b[0] > st.r && b[1] > w) w = b[1];
        for (; st.c < w; st.c++) { visit(st.r, st.c, st); st.seen++; }
      }
      return st.seen;
    }
    const sumInit = () => ({ r: 0, c: 0, seen: 0, t: 0, n: 0 });
    const lookInit = () => ({ i: 0, hit: -1 });

    // ---- the memo of whole calls
    // A value as part of a memo key, or null for an error (such a call is not kept).
    function valKey(v) {
      if (v === null) return 'Z';
      if (typeof v === 'number') return Object.is(v, -0) ? 'N-0' : 'N' + v;
      if (typeof v === 'string') return 'S' + v.length + ':' + v;
      if (typeof v === 'boolean') return v ? 'T' : 'F';
      return null;
    }
    // The key of a call of `name` with the arguments `a`, or null when it is not kept. A range is
    // its sheet and corners; a literal its value. With early (functions that read each scalar
    // argument, in order, before any range: COUNTIF, MATCH...), a reference to one cell is read here,
    // in that order, and the key has its value; else the call is kept only if every argument is a
    // range or a literal, as reading a cell before the function would change the order of the reads.
    // A call over fewer than SMALL cells is not worth keeping.
    // early: false (the nums family: ranges and literals only), or, for a function that reads its
    // scalar arguments before it walks a range, kind(i) for argument i, in the order the function
    // takes them: 'r' a range, 'x' any value, 'c' a criterion, 'n' a number, 'b' true/false. The key
    // reads a reference to one cell only where the function would read it, in the same order: it
    // stops (null) before a range argument that is not a range (the function reads that one cell and
    // gives #VALUE!) and after a value the function would refuse before reading the next argument.
    function callKey(name, a, si, early) {
      let k = name, cells = 0;
      for (let i = 0; i < a.length; i++) {
        const n = a[i];
        const kind = early ? early(i) : 'x';
        if (n.k === 'ref' && !n.single) {
          if (kind !== 'r' && early) return null;
          const g = ev(n, si);
          const b = boxOf(g, rowsOf(g), colsOf(g));
          cells += b[0] * b[1];
          k += '\u0001R' + g.si + ',' + g.r1 + ',' + g.c1 + ',' + g.r2 + ',' + g.c2;
          continue;
        }
        if (kind === 'r') return null;
        let v;
        if (n.k === 'lit') v = n.v;
        else if (n.k === 'empty') v = null;
        else if (early && n.k === 'ref') v = ev(n, si);
        else return null;
        if (early && !takes(kind, v)) return null;
        const t = n.k === 'empty' ? 'E' : valKey(v);
        if (t === null) return null;
        k += '\u0001' + t;
      }
      return cells >= SMALL && k.length <= 1024 ? k : null;
    }
    // Whether a function takes v as an argument of this kind (see callKey) without an error.
    function takes(kind, v) {
      try {
        if (kind === 'c') critPred(scalar(v));
        else if (kind === 'n') num(v);
        else if (kind === 'b') bool(v);
        return true;
      } catch (e) { if (e instanceof XlErr) return false; throw e; }
    }
    // f, for `name`, with its calls kept: a call with the key of one kept gives its result (or
    // error) without a read. A call is kept when no read during it met a busy or held cell, and its
    // cell was not started again with walks kept (whose earlier reads this cannot see). arity(n):
    // whether n arguments are right; with fewer or more, f reads nothing before its #VALUE!, and
    // neither does this. whole(i): whether f reads every cell of argument i, a range, unless it
    // answers from what is kept (which holds no cell being worked out).
    function memoized(name, f, early, arity, whole) {
      return (a, si) => {
        let key = null;
        if (fast && arity(a.length)) {
          try { key = callKey(name, a, si, early); } catch (e) { if (e instanceof XlErr) key = null; else throw e; }
          if (key !== null) { const m = memo.get(key); if (m !== undefined) { hits.memo++; if (m.err !== null) throw m.err; return m.v; } }
        }
        // Past the cycle budget, a walk with a range it reads whole that holds a cell being worked out
        // stops at its first read of that range: it would go on to meet that cell, so its cell is in a
        // circle (see CYCLEREADS), and the cells before it are not read for nothing.
        const d0 = doomed;
        doomed = cycleReads > cycleMax && busy.size > 0 ? rangesHoldBusy(a, si, whole) : null;
        if (doomed !== null) { doomed.lvl = lvl; doomed.walking = walking + 1; }
        const c0 = circs, l = lvl, r0 = nread;
        const keep = () => key !== null && circs === c0 && (takenAt[l] === null || takenAt[l] === undefined) && memo.size < MEMOS && memoWords + keyWords(5, key) <= memoMax;
        let v;
        if (walking === 0) { outerR0 = r0; outerC0 = c0; }
        walking++;
        try { v = f(a, si); } catch (e) {
          walking--; doomed = d0;
          if (walking === 0 && circs !== c0) cycleReads += nread - r0;
          if (e instanceof XlErr && keep()) { memo.set(key, { v: null, err: e }); memoWords += keyWords(5, key); }
          throw e;
        }
        walking--; doomed = d0;
        if (walking === 0 && circs !== c0) cycleReads += nread - r0;
        else if (keep()) { memo.set(key, { v, err: null }); memoWords += keyWords(5, key); }
        return v;
      };
    }
    // The first range argument of a call (a reference to more than one cell) that the call reads
    // whole (whole(i)) and that holds a cell being worked out or held (see top), or null.
    function rangesHoldBusy(a, si, whole) {
      const many = busy.size + held.size;
      for (let i = 0; i < a.length; i++) {
        const n = a[i];
        if (n.k !== 'ref' || n.single || cellLikeName(n) || !whole(i)) continue;
        const ti = sheetIndex(n.sheet, si);
        if (ti < 0) continue;
        const r2 = n.r2 === -1 ? Math.max(0, usedRows(ti) - 1) : n.r2;
        // The cells being worked out are few against most ranges, and a range is small against a long
        // chain of them: whichever is fewer is looked through.
        const g = { si: ti, r1: n.r1, c1: n.c1, r2, c2: n.c2 };
        const [h, w] = boxOf(g, rowsOf(g), colsOf(g));
        if (h * w < many) {
          for (let r = n.r1; r < n.r1 + h; r++) for (let c = n.c1; c < n.c1 + w; c++) {
            const key = cellKey(ti, r, c);
            if (busy.has(key) || held.has(key)) return g;
          }
          continue;
        }
        for (const set of [busy.keys(), held.keys()]) for (const key of set) {
          const c = key % 16384, rest = (key - c) / 16384, r = rest % 1048576, ks = (rest - r) / 1048576;
          if (ks === ti && r >= n.r1 && r <= r2 && c >= n.c1 && c <= n.c2) return g;
        }
      }
      return null;
    }
    // The range of the walk under way that is to stop at its first read (see memoized), with the
    // level and walk count of the call that reads it, or null.
    let doomed = null;
    // Calls of the functions that walk ranges (see memoized) under way.
    let walking = 0;

    // ---- a running SUM
    // SUM over one range of SMALL cells or more, from the sums of its first rows kept for each
    // corner and width (pre[i]: the sum of the numbers in the first i rows, added in the walk's order,
    // from 0, as nums and reduce add them; err: the first error, in row errRow). Rows already summed
    // are not read again: each of their cells is in the cache, read without meeting a busy or held
    // cell, so the walk would read the same values. A row is kept only when no read in it met one.
    // undefined: the walk.
    function prefixSum(n, si) {
      if (n.k !== 'ref' || n.single) return undefined;
      const g = ev(n, si);
      const [h, w] = boxOf(g, rowsOf(g), colsOf(g));
      if (h * w < SMALL) return undefined;
      const key = g.si + ',' + g.r1 + ',' + g.c1 + ',' + w;
      let P = prefixes.get(key);
      if (P === undefined) {
        if (slots >= slotsMax) return undefined;
        P = { pre: [0], err: null, errRow: -1 };
        prefixes.set(key, P);
      }
      hits.prefix++;
      if (P.err !== null && P.errRow < h) throw P.err;
      if (h < P.pre.length) return P.pre[h];
      let t = P.pre[P.pre.length - 1], grow = true;
      for (let i = P.pre.length - 1; i < h; i++) {
        const c0 = circs;
        for (let j = 0; j < w; j++) {
          const v = cellValue(g.si, g.r1 + i, g.c1 + j);
          if (v instanceof XlErr) { if (grow && circs === c0) { P.err = v; P.errRow = i; } throw v; }
          if (typeof v === 'number') t += v;
        }
        if (grow && circs === c0 && slots < slotsMax) { P.pre.push(t); slots++; } else grow = false;
      }
      return t;
    }

    // ---- the group index (COUNTIF, SUMIF, COUNTIFS, SUMIFS)
    // A criterion (see critOf) that is a plain value: { text } (its folded text: the texts, and error
    // values shown as text, that are that text without case), or { num } (the numbers, and texts that
    // read as numbers, equal to it), as critTest reads it. null for every other criterion (operators,
    // wildcards, ~, blanks, TRUE, FALSE): those take the walk, or the sorted index (see sortedOf).
    function plainCrit(k) {
      if (k.op !== '' && k.op !== '=') return null;
      if (k.kind === NUMK) return k.n === k.n ? { text: undefined, num: k.n } : null;
      if (k.kind !== TEXTK || k.rest === '' || /[*?~]/.test(k.rest)) return null;
      return { text: foldedText(k.rest), num: 0 };
    }
    const NONE = [];
    // The places (i * w + j, in the walk's order) of snapshot S that criterion pc matches, or null (the walk).
    // A map that does not fit in what is left of SLOTS is not made: the snapshot is let go, with its
    // maps, and its range takes the walk from then on.
    function matchesOf(S, pc) {
      if (S.dead) return null;
      if (pc.text !== undefined) {
        if (S.text === null) {
          const m = new Map();
          let n = 0;
          for (let q = 0; q < S.vals.length; q++) {
            const v = S.vals[q];
            if (typeof v !== 'string' && !(v instanceof XlErr)) continue;
            const t = foldedText(typeof v === 'string' ? v : display(v));
            const list = m.get(t);
            if (list === undefined) { m.set(t, [q]); n += keyWords(9, t); } else { list.push(q); n++; }
            if (slots + n > slotsMax) return letGo(S);
          }
          S.text = m; S.words += n; slots += n;
        }
        return S.text.get(pc.text) || NONE;
      }
      if (S.num === null) {
        const m = new Map();
        let n = 0;
        for (let q = 0; q < S.vals.length; q++) {
          const v = S.vals[q];
          let x;
          if (typeof v === 'number') x = v;
          else if (typeof v === 'string' && NUMLIT.test(v.trim())) x = parseFloat(v);
          else continue;
          if (x !== x) continue;
          const list = m.get(x);
          if (list === undefined) { m.set(x, [q]); n += 9; } else { list.push(q); n++; }
          if (slots + n > slotsMax) return letGo(S);
        }
        S.num = m; S.words += n; slots += n;
      }
      return S.num.get(pc.num) || NONE;
    }
    // At a walk's first start (st.mode undefined), over the range g read in rows x cols places, with
    // the first criterion crit: mode 2 (st.list: the places it matches, from the index) when g has
    // a snapshot of its values and crit is plain; else the walk, mode 1 (which keeps a snapshot of
    // g's values as it reads them: st.vals) when g was walked before, or mode 0.
    // With the sorted index (see sortedOf), mode 3: st.so, the index, and st.lo to st.hi, the
    // stretch of it that a comparison matches; or, for COUNTIF (count), a criterion <> with a plain
    // value: st.count, the places it matches.
    function groupStart(st, g, rows, cols, p, count) {
      st.mode = 0;
      if (!fast) return;
      const [h, w] = boxOf(g, rows, cols);
      if (h * w < SMALL) return;
      const key = g.si + ',' + g.r1 + ',' + g.c1 + ',' + h + ',' + w;
      const S = snaps.get(key);
      if (S !== undefined) {
        if (S.dead) return;
        const k = p.crit, pc = plainCrit(k);
        if (pc !== null) {
          const list = matchesOf(S, pc);
          if (list !== null) { hits.group++; st.mode = 2; st.list = list; st.w = w; st.k = 0; }
          return;
        }
        // A criterion that is UNSUPPORTED at an empty cell is answered only where the walk meets none.
        if (!p.sure && (h !== rows || w !== cols || nullsOf(S) > 0)) return;
        if (count && k.op === '<>' && k.kind !== BOOLK) {
          const eq = plainCrit({ kind: k.kind, op: '=', n: k.n, rest: k.rest });
          const list = eq === null ? null : matchesOf(S, eq);
          if (list !== null) { hits.sorted++; st.mode = 3; st.count = h * w - list.length; }
          return;
        }
        const cmp = k.op === '<' || k.op === '>' || k.op === '<=' || k.op === '>=';
        if (!cmp || !(k.kind === NUMK || (k.kind === TEXTK && k.rest !== ''))) return;
        const so = sortedOf(S, k.kind);
        if (so === null) return;
        const x = k.kind === NUMK ? k.n : k.low;
        const lo = k.op === '<' || k.op === '<=' ? 0 : k.op === '>' ? below(so.keys, x, true) : below(so.keys, x, false);
        const hi = k.op === '>' || k.op === '>=' ? so.keys.length : k.op === '<' ? below(so.keys, x, false) : below(so.keys, x, true);
        hits.sorted++; st.mode = 3; st.so = so; st.lo = lo; st.hi = hi; st.count = hi - lo; st.w = w;
        return;
      }
      if (!seen.has(key)) { seen.add(key); return; }
      if (slots + h * w > slotsMax) return;
      st.mode = 1; st.vals = new Array(h * w).fill(null); st.h = h; st.w = w; st.key = key; st.c0 = circs;
    }
    // The empty cells of snapshot S.
    function nullsOf(S) {
      if (S.nulls === undefined) { let n = 0; for (const v of S.vals) if (v === null) n++; S.nulls = n; }
      return S.nulls;
    }
    // How many of the sorted keys are below x (or, with orEqual, not above it).
    function below(keys, x, orEqual) {
      let lo = 0, hi = keys.length;
      while (lo < hi) { const m = (lo + hi) >>> 1; if (orEqual ? keys[m] <= x : keys[m] < x) lo = m + 1; else hi = m; }
      return lo;
    }
    // The sorted index of snapshot S for criteria of kind NUMK or TEXTK that compare (<, >, <=, >=),
    // made at its first use: keys, the values such a criterion compares (NUMK: the numbers, and texts
    // that read as one, as numbers; TEXTK: the texts, lower-cased, as critTest compares them), in
    // order; at[t], the place of keys[t]; rank[q], the place in keys of place q (-1 for none). The
    // places a comparison matches are a stretch of keys, found in two binary searches. Counted toward
    // SLOTS (keys a word each, or a text's words; at and rank half a word each); one that does not
    // fit is not made, and the walk answers. null: the walk.
    function sortedOf(S, kind) {
      if (S.sorted === undefined) S.sorted = [null, undefined, undefined, undefined];
      let so = S.sorted[kind];
      if (so !== undefined) return so;
      const vals = S.vals, n = vals.length, at = [];
      let words = n / 2;
      for (let q = 0; q < n; q++) {
        const v = vals[q];
        if (kind === NUMK) {
          let x = v; if (typeof x === 'string' && NUMLIT.test(x.trim())) x = parseFloat(x);
          if (typeof x !== 'number' || x !== x) continue;
          at.push(q); words += 1.5;
        } else {
          if (typeof v !== 'string') continue;
          at.push(q); words += keyWords(1.5, v);
        }
        if (slots + words > slotsMax) return (S.sorted[kind] = null);
      }
      const key = (q) => { const v = vals[q]; return kind === NUMK ? (typeof v === 'number' ? v : parseFloat(v)) : v.toLowerCase(); };
      const pairs = at.map((q) => [key(q), q]);
      pairs.sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : a[1] - b[1]));
      const keys = kind === NUMK ? new Float64Array(pairs.length) : new Array(pairs.length);
      const ats = new Int32Array(pairs.length), rank = new Int32Array(n).fill(-1);
      for (let t = 0; t < pairs.length; t++) { keys[t] = pairs[t][0]; ats[t] = pairs[t][1]; rank[pairs[t][1]] = t; }
      words = Math.ceil(words);
      slots += words; S.words += words;
      return (S.sorted[kind] = { keys, at: ats, rank, sums: new Map(), S });
    }
    // The places st.lo to st.hi of the sorted index st.so stand for, in the walk's order.
    function stretch(st) {
      const so = st.so, lo = st.lo, hi = st.hi;
      if ((hi - lo) * 8 < so.rank.length) return Array.from(so.at.subarray(lo, hi)).sort((a, b) => a - b);
      const out = [];
      for (let q = 0; q < so.rank.length; q++) { const t = so.rank[q]; if (t >= lo && t < hi) out.push(q); }
      return out;
    }
    // The sum and count of the numbers of range s (read at each place of the index's snapshot, of
    // width w) over the stretch st.lo to st.hi, without a read: { t, n }; or null (the walk's way).
    // Kept for s's corner as running totals in the index's order, made when every value of s at the
    // index's places is known without working anything out (see peek; until then, null, and the next
    // call goes on from there). Exact only when each of these numbers is a whole number and their
    // sizes add up to no more than 2^53: then every sum along the way is exact, in any order, and
    // gives the walk's bits; otherwise never kept (null from then on).
    function sumsOver(st, s, w) {
      const so = st.so, key = s.si + ',' + s.r1 + ',' + s.c1;
      let P = so.sums.get(key);
      if (P === undefined) {
        const m = so.at.length, words = Math.ceil(m * 2.5) + 2;
        if (slots + words > slotsMax || so.S.dead) { so.sums.set(key, null); return null; }
        slots += words; so.S.words += words;
        P = { t: 0, vals: new Float64Array(m), num: new Uint8Array(m), size: 0, pre: null, cnt: null };
        so.sums.set(key, P);
      }
      if (P === null) return null;
      if (P.pre === null) {
        const m = so.at.length;
        for (; P.t < m; P.t++) {
          const q = so.at[P.t], i = Math.floor(q / w), v = peek(s.si, s.r1 + i, s.c1 + q - i * w);
          if (v === undefined) return null;
          if (typeof v !== 'number') continue;
          if (!Number.isInteger(v) || Math.abs(v) > 9007199254740992 - P.size) { so.sums.set(key, null); return null; }
          P.size += Math.abs(v);
          P.vals[P.t] = v; P.num[P.t] = 1;
        }
        const pre = new Float64Array(m + 1), cnt = new Int32Array(m + 1);
        for (let t = 0; t < m; t++) { pre[t + 1] = pre[t] + P.vals[t]; cnt[t + 1] = cnt[t] + P.num[t]; }
        P.pre = pre; P.cnt = cnt; P.vals = null; P.num = null;
      }
      return { t: P.pre[st.hi] - P.pre[st.lo], n: P.cnt[st.hi] - P.cnt[st.lo] };
    }
    // Snapshot S's maps would not fit (see matchesOf): S keeps nothing from now on; null.
    function letGo(S) {
      slots -= S.vals.length + S.words;
      S.vals = NONE; S.text = null; S.num = null; S.sorted = null; S.dead = true; S.words = 0;
      return null;
    }
    // A walk in mode 1 is done: its snapshot is kept, if no read during it met a busy or held cell.
    function groupEnd(st) {
      if (st.mode !== 1 || circs !== st.c0 || slots + st.vals.length > slotsMax) return;
      snaps.set(st.key, { vals: st.vals, text: null, num: null, bools: false, dead: false, words: 0 });
      slots += st.vals.length;
      st.vals = null;
    }

    // ---- the first-match index (exact VLOOKUP, HLOOKUP and MATCH)
    // A value's key: two values match exactly (same rank, cmpVals 0) when their keys are the same.
    // Texts compare lower-cased, as cmpVals compares them; a number is itself (0 and -0 the same,
    // as in a Map). undefined for one that takes the walk: NaN, which cmpVals finds equal to every number.
    const lookKey = (v) => (typeof v === 'string' ? v.toLowerCase() : v === null ? 0 : v !== v ? undefined : v);
    // VLOOKUP's (dir 'v', down the first column) or HLOOKUP's ('h', along the first row) index of
    // the cells from g's corner: map, each key's first place; k, the places read so far (each in the
    // cache, read without meeting a busy or held cell). It grows as lookups read on past it.
    function lookStart(dir, g) {
      const key = dir + g.si + ',' + g.r1 + ',' + g.c1;
      let L = looks.get(key);
      if (L === undefined) {
        if (!seen.has(key)) { seen.add(key); return undefined; }
        if (slots >= slotsMax) return undefined;
        L = { map: new Map(), k: 0, dead: false };
        looks.set(key, L);
      }
      return L.dead ? undefined : L;
    }
    // Place i (= L.k) was read, as v, with circs at c0 before: it joins L if the read met no busy or held cell.
    function lookGrow(L, i, v, c0) {
      if (circs !== c0 || slots >= slotsMax) return false;
      if (v !== null && !(v instanceof XlErr)) {
        const kk = lookKey(v);
        if (kk === undefined) { L.dead = true; return false; }
        if (!L.map.has(kk)) {
          const n = keyWords(6, kk);
          if (slots + n > slotsMax) return false;
          L.map.set(kk, i); slots += n;
        }
      }
      L.k = i + 1;
      return true;
    }
    // At an exact lookup's first start, for x over n places: the index L to grow as the walk reads
    // on (or null). A first place found in L, before n, is the walk's hit (st.hit; st.i = n ends the
    // walk); with none in L, the walk goes on from L.k (the places before it are in the cache and
    // none matches x), or ends there if that is past n.
    function lookFrom(st, dir, g, x, n) {
      if (!fast || st.i !== 0) return null;
      const kx = lookKey(x);
      if (kx === undefined) return null;
      const L = lookStart(dir, g);
      if (L === undefined) return null;
      hits.lookup++;
      const q = L.map.get(kx);
      if (q !== undefined || L.k >= n) { if (q !== undefined && q < n) st.hit = q; st.i = n; return null; }
      st.i = L.k;
      return L;
    }

    // A range of more than one cell where one value belongs (=B1:B3*2, SUMPRODUCT((B1:B3>1)*1)) is an
    // array formula, or a reference Excel takes one cell of: not worked out here, so the cell shows the
    // result the file stores, as for a function the engine does not have.
    function scalar(x) {
      if (x && x.rng) { if (x.r1 === x.r2 && x.c1 === x.c2) x = cellValue(x.si, x.r1, x.c1); else throw UNSUPPORTED; }
      if (x instanceof XlErr) throw x;
      return x;
    }
    function num(v) {
      v = scalar(v);
      if (v === null) return 0;
      if (typeof v === 'number') return v;
      if (typeof v === 'boolean') return v ? 1 : 0;
      const s = String(v).trim();
      if (NUMLIT.test(s)) return parseFloat(s);
      throw E(VALUE);
    }
    function str(v) { v = scalar(v); return display(v === null ? '' : v); }
    const bool = (v) => {
      v = scalar(v);
      if (v === null) return false; if (typeof v === 'boolean') return v; if (typeof v === 'number') return v !== 0;
      const u = String(v).toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; throw E(VALUE);
    };
    const rank = (v) => (typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : 3);
    function cmpVals(a, b) {
      if (a === null && b === null) return 0;
      if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
      if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
      const ra = rank(a), rb = rank(b);
      if (ra !== rb) return ra < rb ? -1 : 1;
      if (ra === 2) { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
      return a < b ? -1 : a > b ? 1 : 0;
    }
    const looseEq = (a, b) => cmpVals(a, b) === 0;

    function ev(n, si) {
      switch (n.k) {
        case 'lit': return n.v;
        case 'empty': return null;
        case 'err': throw E(n.v);
        case 'name': throw UNSUPPORTED;
        case 'unsup': throw UNSUPPORTED;
        case 'ref': {
          if (cellLikeName(n)) throw UNSUPPORTED;
          const ti = sheetIndex(n.sheet, si);
          if (ti < 0) throw E(REF);
          if (n.single) { const v = cellValue(ti, n.r1, n.c1); if (v instanceof XlErr) throw v; return v; }
          return { rng: true, si: ti, r1: n.r1, c1: n.c1, r2: n.r2 === -1 ? Math.max(0, usedRows(ti) - 1) : n.r2, c2: n.c2 };
        }
        case 'neg': return -num(ev(n.a, si));
        case 'pct': return num(ev(n.a, si)) / 100;
        case 'bin': {
          if (n.a.k !== 'bin') return binOf(n, ev(n.a, si), ev(n.b, si));
          // A run of one level's operators (=A1+A2+...+A9000) is a chain of nodes down the left: it is
          // worked out in a loop, in the order the calls would take, so its length takes no stack.
          const run = [];
          let x = n;
          for (; x.k === 'bin'; x = x.a) run.push(x);
          let v = ev(x, si);
          for (let i = run.length - 1; i >= 0; i--) v = binOf(run[i], v, ev(run[i].b, si));
          return v;
        }
        case 'fn': {
          const f = FN[n.name];
          if (!f) throw UNSUPPORTED;
          return f(n.args, si);
        }
      }
      throw E(VALUE);
    }
    function binOf(n, a, b) {
          switch (n.op) {
            case '+': return num(a) + num(b);
            case '-': return num(a) - num(b);
            case '*': return num(a) * num(b);
            case '/': { const d = num(b); if (d === 0) throw E(DIV0); return num(a) / d; }
            case '^': { const r = Math.pow(num(a), num(b)); if (!isFinite(r)) throw E(NUM); return r; }
            case '&': { const x = str(a), y = str(b); fits(x.length + y.length); return x + y; }
            default: {
              const c = cmpVals(scalar(a), scalar(b));
              return n.op === '=' ? c === 0 : n.op === '<>' ? c !== 0 : n.op === '<' ? c < 0 : n.op === '>' ? c > 0 : n.op === '<=' ? c <= 0 : c >= 0;
            }
          }
    }

    const argv = (a, si, i) => ev(a[i], si);
    // A walk's place: the argument (ai), and the row and column from the range's corner (r, c).
    const walkInit = () => ({ ai: 0, r: 0, c: 0, out: [] });
    // Each argument's values in order, a range's cells row by row inside its used area (see boxOf),
    // given to each(st, v, a); the walk keeps its place in st (see begin).
    function eachArg(args, si, st, each) {
      for (; st.ai < args.length; st.ai++, st.r = 0, st.c = 0) {
        const a = args[st.ai];
        const x = ev(a, si);
        if (x && x.rng) {
          const [h, w] = boxOf(x, rowsOf(x), colsOf(x));
          for (; st.r < h; st.r++, st.c = 0) for (; st.c < w; st.c++) each(st, cellValue(x.si, x.r1 + st.r, x.c1 + st.c), null);
        } else each(st, x, a);
      }
    }
    const numOf = (st, v, a) => {
      if (a === null) { if (v instanceof XlErr) throw v; if (typeof v === 'number') st.out.push(v); }
      else if (a.k !== 'empty') st.out.push(num(v));
    };
    function nums(args, si, key = args) {
      const st = begin(key, walkInit); if (st.done) return ended(st);
      try { eachArg(args, si, st, numOf); return end(key, st.out); } catch (e) { stop(key, st, e); throw e; }
    }
    const itemOf = (st, v) => { st.out.push(v); };
    function items(args, si) { // all values, flattened, errors preserved
      const st = begin(args, walkInit); if (st.done) return ended(st);
      try { eachArg(args, si, st, itemOf); return end(args, st.out); } catch (e) { stop(args, st, e); throw e; }
    }
    // The texts joined with d, if the result fits.
    const joined = (texts, d) => { let n = 0; for (const t of texts) n += t.length; fits(n + Math.max(0, texts.length - 1) * d.length); return texts.join(d); };
    const opt = (a, i, d) => (a.length > i && a[i].k !== 'empty' ? true : false);

    // A criterion, read once: { kind, op, n | b | rest, re }. kind NUM: a number (a number, or text
    // that reads as one after its operator); BOOL: TRUE or FALSE (the value, or that text, any case);
    // TEXT: any other text (rest: after the operator, re: it as a wildcard pattern). op: '' (none),
    // '=', '<>', '<', '>', '<=' or '>='. As Excel does, from countifExamples.xls: types do not cross
    // (a number criterion matches numbers and text that reads as one, TRUE/FALSE only TRUE/FALSE, text
    // only text and error values), except that <> matches every value of another type. "" matches an
    // empty cell and empty text, "=" an empty cell only, "<>" all but an empty cell; a comparison with
    // nothing after it matches no empty text. An empty criterion cell is read by Excel as 0, empty text
    // as "": the engine holds both as an empty cell, so that criterion is UNSUPPORTED.
    const NUMK = 1, BOOLK = 2, TEXTK = 3;
    function critOf(c) {
      c = scalar(c);
      // As in Excel, a criterion text longer than 255 characters is #VALUE!.
      if (typeof c === 'string' && c.length > 255) throw E(VALUE);
      if (c === null) throw UNSUPPORTED;
      if (typeof c === 'number') return { kind: NUMK, op: '=', n: c };
      if (typeof c === 'boolean') return { kind: BOOLK, op: '=', b: c };
      const s = String(c);
      const m = /^(>=|<=|<>|>|<|=)?([\s\S]*)$/.exec(s); const op = m[1] || ''; const rest = m[2];
      if (NUMLIT.test(rest.trim())) return { kind: NUMK, op: op || '=', n: parseFloat(rest) };
      const u = rest.toUpperCase();
      if (u === 'TRUE' || u === 'FALSE') return { kind: BOOLK, op: op || '=', b: u === 'TRUE' };
      return { kind: TEXTK, op, rest, re: globOf(rest), low: rest.toLowerCase() };
    }
    const cmpOp = (op, x, y) => (op === '=' ? x === y : op === '<>' ? x !== y : op === '>' ? x > y : op === '<' ? x < y : op === '>=' ? x >= y : x <= y);
    // Whether criterion k matches v, a cell's value, or BLANK for an empty cell.
    const BLANK = {};
    function critTest(k, v) {
      const op = k.op;
      if (k.kind === NUMK) {
        let x = v; if (typeof x === 'string' && NUMLIT.test(x.trim())) x = parseFloat(x);
        if (typeof x !== 'number') return op === '<>';
        return cmpOp(op, x, k.n);
      }
      if (k.kind === BOOLK) return typeof v === 'boolean' ? cmpOp(op, v ? 1 : 0, k.b ? 1 : 0) : op === '<>';
      if (k.rest === '') {
        if (op === '') return v === BLANK || v === '';
        if (op === '=') return v === BLANK;
        if (op === '<>') return v !== BLANK;
        if (typeof v !== 'string' || v === '') return false;
      } else if (op === '' || op === '=' || op === '<>') {
        const hit = typeof v === 'string' ? k.re.test(v) : v instanceof XlErr ? k.re.test(display(v)) : false;
        return op === '<>' ? !hit : hit;
      }
      if (typeof v !== 'string') return false;
      const x = v.toLowerCase();
      return op === '>' ? x > k.low : op === '<' ? x < k.low : op === '>=' ? x >= k.low : x <= k.low;
    }
    // The test of criterion c on a cell's value: an empty cell (null) where the answer for an empty
    // cell and for empty text differ is UNSUPPORTED. p.blank: the answer for a cell known to be empty
    // (past the used area); p.crit: the criterion (see critOf).
    function critPred(c) {
      const k = critOf(c);
      const blank = critTest(k, BLANK), empty = critTest(k, '');
      const p = blank === empty ? (v) => (v === null ? blank : critTest(k, v)) : (v) => { if (v === null) throw UNSUPPORTED; return critTest(k, v); };
      p.blank = blank; p.crit = k; p.sure = blank === empty;
      return p;
    }
    // A criterion's text as a wildcard pattern: * any run, ? any one character (one UTF-16 code unit),
    // ~* and ~? those characters themselves; every other character is itself, compared without case
    // as a JavaScript /i regular expression compares (see foldCase). test() is globTest's: its time
    // grows with the text's length, not with the pattern's times the text's.
    function globOf(text) {
      const pat = [];
      for (let i = 0; i < text.length; i++) {
        const ch = text.charCodeAt(i);
        if (ch === 126 && (text[i + 1] === '*' || text[i + 1] === '?')) { pat.push(foldCase(text.charCodeAt(++i))); continue; }
        pat.push(ch === 42 ? STAR : ch === 63 ? ONE : foldCase(ch));
      }
      return { test: globTest(pat) };
    }
    const need = (a, lo, hi) => { if (a.length < lo || (hi !== undefined && a.length > hi)) throw E(VALUE); };
    // An argument that is not a range where a range belongs (SUMPRODUCT((B1:B3>1)*1), MATCH(1,(A1:A9=2)*1,0)):
    // an array, which the engine does not work out (see scalar).
    // A one-cell reference there (COUNTIF(A1,">0"), ROWS(A1)) is a range of that cell.
    const rangeOf = (n, si) => {
      if (n.k === 'ref' && n.single && !cellLikeName(n)) {
        const ti = sheetIndex(n.sheet, si);
        if (ti < 0) throw E(REF);
        return { rng: true, si: ti, r1: n.r1, c1: n.c1, r2: n.r1, c2: n.c1 };
      }
      const g = ev(n, si); if (!g || !g.rng) throw UNSUPPORTED; return g;
    };

    const stat = (fn) => (a, si) => { const v = nums(a, si); return fn(v); };
    const mean = (v) => v.reduce((x, y) => x + y, 0) / v.length;
    const variance = (v, p) => { if (v.length < (p ? 1 : 2)) throw E(DIV0); const m = mean(v); return v.reduce((s, x) => s + (x - m) * (x - m), 0) / (v.length - (p ? 0 : 1)); };
    const round = (x, d, mode) => { const f = Math.pow(10, d); const y = x * f; const r = mode === 'up' ? (y < 0 ? -Math.ceil(-y - 1e-12) : Math.ceil(y - 1e-12)) : mode === 'down' ? Math.trunc(y) : Math.sign(y) * Math.round(Math.abs(y) + 1e-12); return r / f; };
    const math1 = (f) => (a, si) => { need(a, 1, 1); const r = f(num(ev(a[0], si))); if (!isFinite(r)) throw E(NUM); return r; };

    const FN = {
      SUM: (a, si) => { if (fast && a.length === 1) { const t = prefixSum(a[0], si); if (t !== undefined) return t; } return nums(a, si).reduce((x, y) => x + y, 0); },
      PRODUCT: stat((v) => v.reduce((x, y) => x * y, 1)),
      AVERAGE: stat((v) => { if (!v.length) throw E(DIV0); return mean(v); }),
      // In a loop: Math.min(...v) passes each number as an argument, and fails past about 120,000.
      MIN: stat((v) => { if (!v.length) return 0; let m = v[0]; for (let i = 1; i < v.length; i++) if (v[i] < m || (v[i] === 0 && m === 0 && Object.is(v[i], -0))) m = v[i]; return m; }),
      MAX: stat((v) => { if (!v.length) return 0; let m = v[0]; for (let i = 1; i < v.length; i++) if (v[i] > m || (v[i] === 0 && m === 0 && Object.is(m, -0))) m = v[i]; return m; }),
      MEDIAN: stat((v) => { if (!v.length) throw E(NUM); const s = v.slice().sort((x, y) => x - y); const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }),
      STDEV: stat((v) => Math.sqrt(variance(v, false))), 'STDEV.S': stat((v) => Math.sqrt(variance(v, false))), 'STDEV.P': stat((v) => Math.sqrt(variance(v, true))), STDEVP: stat((v) => Math.sqrt(variance(v, true))),
      VAR: stat((v) => variance(v, false)), 'VAR.S': stat((v) => variance(v, false)), 'VAR.P': stat((v) => variance(v, true)), VARP: stat((v) => variance(v, true)),
      COUNT: (a, si) => { let n = 0; for (const v of items(a, si)) if (typeof v === 'number') n++; return n; },
      COUNTA: (a, si) => items(a, si).filter((v) => v !== null && v !== '').length,
      COUNTBLANK: (a, si) => {
        // st.ai: the argument; the walk of a range keeps its place in st.r, st.c.
        const st = begin(a, sumInit); if (st.done) return ended(st);
        try {
          if (st.ai === undefined) st.ai = 0;
          for (; st.ai < a.length; st.ai++, st.r = 0, st.c = 0, st.seen = 0) {
            const v = ev(a[st.ai], si);
            if (v && v.rng) { walkAll([v], rowsOf(v), colsOf(v), (i, j, st) => { const c = at(v, i, j); if (c === null || c === '') st.n++; }, st); st.n += unvisited(v); }
            else if (v === null || v === '') st.n++;
          }
          return end(a, st.n);
        } catch (e) { stop(a, st, e); throw e; }
      },
      LARGE: (a, si) => { need(a, 2, 2); const v = nums([a[0]], si, a).sort((x, y) => y - x); const k = num(ev(a[1], si)); if (k < 1 || k > v.length) throw E(NUM); return v[k - 1]; },
      SMALL: (a, si) => { need(a, 2, 2); const v = nums([a[0]], si, a).sort((x, y) => x - y); const k = num(ev(a[1], si)); if (k < 1 || k > v.length) throw E(NUM); return v[k - 1]; },
      SUMPRODUCT: (a, si) => {
        need(a, 1); const gs = a.map((n) => rangeOf(n, si));
        const r = rowsOf(gs[0]), c = colsOf(gs[0]);
        for (const g of gs) if (rowsOf(g) !== r || colsOf(g) !== c) throw E(VALUE);
        const st = begin(a, sumInit); if (st.done) return ended(st);
        try {
          walkAll(gs, r, c, (i, j, st) => { let p = 1; for (const g of gs) { const v = at(g, i, j); if (v instanceof XlErr) throw v; p *= typeof v === 'number' ? v : 0; } st.t += p; }, st);
          return end(a, st.t);
        } catch (e) { stop(a, st, e); throw e; }
      },
      COUNTIF: (a, si) => {
        need(a, 2, 2); const g = rangeOf(a[0], si); const crit = scalar(ev(a[1], si)); const p = critPred(crit);
        const st = begin(a, sumInit); if (st.done) return ended(st);
        if (st.mode === undefined) groupStart(st, g, rowsOf(g), colsOf(g), p, true);
        // The index's places all match; a plain criterion matches no empty cell.
        if (st.mode === 2) return end(a, st.list.length);
        if (st.mode === 3) return end(a, p.blank ? st.count + unvisited(g) : st.count);
        try {
          walkAll([g], rowsOf(g), colsOf(g), (i, j, st) => { const v = at(g, i, j); if (st.mode === 1 && i < st.h && j < st.w) st.vals[i * st.w + j] = v; if (p(v)) st.n++; }, st);
          groupEnd(st);
          return end(a, p.blank ? st.n + unvisited(g) : st.n);
        } catch (e) { stop(a, st, e); throw e; }
      },
      SUMIF: (a, si) => {
        need(a, 2, 3); const g = rangeOf(a[0], si); const crit = scalar(ev(a[1], si)); const p = critPred(crit); const s = a.length > 2 ? rangeOf(a[2], si) : g;
        const st = begin(a, sumInit); if (st.done) return ended(st);
        if (st.mode === undefined) groupStart(st, g, rowsOf(g), colsOf(g), p);
        try {
          if (st.mode === 3) { const r = sumsOver(st, s, st.w); if (r !== null) return end(a, r.t); st.list = stretch(st); st.mode = 2; st.k = 0; }
          // The walk reads g at each place, and s where g matches; g's cells are in the cache: only s is read.
          if (st.mode === 2) for (const list = st.list, w = st.w; st.k < list.length; st.k++) { const q = list[st.k], i = Math.floor(q / w); const v = at(s, i, q - i * w); if (typeof v === 'number') st.t += v; }
          else {
            walkAll([g, s], rowsOf(g), colsOf(g), (i, j, st) => { const x = at(g, i, j); if (st.mode === 1 && i < st.h && j < st.w) st.vals[i * st.w + j] = x; if (p(x)) { const v = at(s, i, j); if (typeof v === 'number') st.t += v; } }, st);
            groupEnd(st);
          }
          return end(a, st.t);
        } catch (e) { stop(a, st, e); throw e; }
      },
      AVERAGEIF: (a, si) => {
        need(a, 2, 3); const g = rangeOf(a[0], si); const p = critPred(ev(a[1], si)); const s = a.length > 2 ? rangeOf(a[2], si) : g;
        let st = begin(a, sumInit);
        if (st.done) st = ended(st);
        else try {
          if (st.mode === undefined) groupStart(st, g, rowsOf(g), colsOf(g), p);
          let r = null;
          if (st.mode === 3) { r = sumsOver(st, s, st.w); if (r === null) { st.list = stretch(st); st.mode = 2; st.k = 0; } }
          if (r !== null) { st.t = r.t; st.n = r.n; }
          else if (st.mode === 2) for (const list = st.list, w = st.w; st.k < list.length; st.k++) { const q = list[st.k], i = Math.floor(q / w); const v = at(s, i, q - i * w); if (typeof v === 'number') { st.t += v; st.n++; } }
          else {
            walkAll([g, s], rowsOf(g), colsOf(g), (i, j, st) => { const x = at(g, i, j); if (st.mode === 1 && i < st.h && j < st.w) st.vals[i * st.w + j] = x; if (p(x)) { const v = at(s, i, j); if (typeof v === 'number') { st.t += v; st.n++; } } }, st);
            groupEnd(st);
          }
          end(a, st);
        } catch (e) { stop(a, st, e); throw e; }
        if (!st.n) throw E(DIV0); return st.t / st.n;
      },
      COUNTIFS: (a, si) => {
        need(a, 2); if (a.length % 2) throw E(VALUE);
        const gs = [], ps = [];
        for (let i = 0; i < a.length; i += 2) { gs.push(rangeOf(a[i], si)); ps.push(critPred(ev(a[i + 1], si))); }
        const rows = rowsOf(gs[0]), cols = colsOf(gs[0]);
        const st = begin(a, sumInit); if (st.done) return ended(st);
        if (st.mode === undefined) groupStart(st, gs[0], rows, cols, ps[0]);
        try {
          if (st.mode === 3) { st.list = stretch(st); st.mode = 2; st.k = 0; }
          // As the walk, at the places where the first range matches (its cells are in the cache).
          if (st.mode === 2) {
            for (const list = st.list, w = st.w; st.k < list.length; st.k++) { const q = list[st.k], i = Math.floor(q / w), j = q - i * w; if (gs.every((g, k) => k === 0 || ps[k](at(g, i, j)))) st.n++; }
            return end(a, st.n);
          }
          const seen = walkAll(gs, rows, cols, (i, j, st) => { const x = at(gs[0], i, j); if (st.mode === 1 && i < st.h && j < st.w) st.vals[i * st.w + j] = x; if (ps[0](x) && gs.every((g, k) => k === 0 || ps[k](at(g, i, j)))) st.n++; }, st);
          groupEnd(st);
          return end(a, ps.every((p) => p.blank) ? st.n + rows * cols - seen : st.n);
        } catch (e) { stop(a, st, e); throw e; }
      },
      SUMIFS: (a, si) => {
        need(a, 3); if (!(a.length % 2)) throw E(VALUE);
        const s = rangeOf(a[0], si); const gs = [], ps = [];
        for (let i = 1; i < a.length; i += 2) { gs.push(rangeOf(a[i], si)); ps.push(critPred(ev(a[i + 1], si))); }
        const st = begin(a, sumInit); if (st.done) return ended(st);
        if (st.mode === undefined) groupStart(st, gs[0], rowsOf(s), colsOf(s), ps[0]);
        try {
          if (st.mode === 3) { st.list = stretch(st); st.mode = 2; st.k = 0; }
          if (st.mode === 2) for (const list = st.list, w = st.w; st.k < list.length; st.k++) { const q = list[st.k], i = Math.floor(q / w), j = q - i * w; if (gs.every((g, k) => k === 0 || ps[k](at(g, i, j)))) { const v = at(s, i, j); if (typeof v === 'number') st.t += v; } }
          else {
            walkAll([s, ...gs], rowsOf(s), colsOf(s), (i, j, st) => { const x = at(gs[0], i, j); if (st.mode === 1 && i < st.h && j < st.w) st.vals[i * st.w + j] = x; if (ps[0](x) && gs.every((g, k) => k === 0 || ps[k](at(g, i, j)))) { const v = at(s, i, j); if (typeof v === 'number') st.t += v; } }, st);
            groupEnd(st);
          }
          return end(a, st.t);
        } catch (e) { stop(a, st, e); throw e; }
      },
      IF: (a, si) => { need(a, 2, 3); if (bool(ev(a[0], si))) return a[1].k === 'empty' ? 0 : ev(a[1], si); return a.length > 2 ? (a[2].k === 'empty' ? 0 : ev(a[2], si)) : false; },
      IFERROR: (a, si) => { need(a, 2, 2); try { const v = ev(a[0], si); return scalar(v); } catch (e) { if (e instanceof XlErr) return ev(a[1], si); throw e; } },
      IFNA: (a, si) => { need(a, 2, 2); try { return scalar(ev(a[0], si)); } catch (e) { if (e instanceof XlErr && e.code === NA) return ev(a[1], si); throw e; } },
      AND: (a, si) => { const v = items(a, si).filter((x) => x !== null && typeof x !== 'string'); if (!v.length) throw E(VALUE); return v.every((x) => bool(x)); },
      OR: (a, si) => { const v = items(a, si).filter((x) => x !== null && typeof x !== 'string'); if (!v.length) throw E(VALUE); return v.some((x) => bool(x)); },
      XOR: (a, si) => items(a, si).filter((x) => x !== null && typeof x !== 'string').reduce((t, x) => t !== bool(x), false),
      NOT: (a, si) => { need(a, 1, 1); return !bool(ev(a[0], si)); },
      TRUE: () => true, FALSE: () => false,
      CHOOSE: (a, si) => { need(a, 2); const i = Math.trunc(num(ev(a[0], si))); if (i < 1 || i >= a.length) throw E(VALUE); return ev(a[i], si); },
      ABS: math1(Math.abs), SQRT: math1(Math.sqrt), EXP: math1(Math.exp), LN: math1(Math.log), LOG10: math1(Math.log10),
      SIN: math1(Math.sin), COS: math1(Math.cos), TAN: math1(Math.tan), ASIN: math1(Math.asin), ACOS: math1(Math.acos), ATAN: math1(Math.atan),
      SINH: math1(Math.sinh), COSH: math1(Math.cosh), TANH: math1(Math.tanh),
      DEGREES: math1((x) => x * 180 / Math.PI), RADIANS: math1((x) => x * Math.PI / 180), INT: math1(Math.floor), SIGN: math1(Math.sign),
      PI: () => Math.PI,
      ATAN2: (a, si) => { need(a, 2, 2); const x = num(ev(a[0], si)); return Math.atan2(num(ev(a[1], si)), x); },
      LOG: (a, si) => { need(a, 1, 2); const x = num(ev(a[0], si)); const b = a.length > 1 ? num(ev(a[1], si)) : 10; const r = Math.log(x) / Math.log(b); if (!isFinite(r)) throw E(NUM); return r; },
      POWER: (a, si) => { need(a, 2, 2); const r = Math.pow(num(ev(a[0], si)), num(ev(a[1], si))); if (!isFinite(r)) throw E(NUM); return r; },
      MOD: (a, si) => { need(a, 2, 2); const x = num(ev(a[0], si)), d = num(ev(a[1], si)); if (d === 0) throw E(DIV0); return x - d * Math.floor(x / d); },
      ROUND: (a, si) => { need(a, 1, 2); return round(num(ev(a[0], si)), a.length > 1 ? num(ev(a[1], si)) : 0, 'half'); },
      ROUNDUP: (a, si) => { need(a, 1, 2); return round(num(ev(a[0], si)), a.length > 1 ? num(ev(a[1], si)) : 0, 'up'); },
      ROUNDDOWN: (a, si) => { need(a, 1, 2); return round(num(ev(a[0], si)), a.length > 1 ? num(ev(a[1], si)) : 0, 'down'); },
      TRUNC: (a, si) => { need(a, 1, 2); return round(num(ev(a[0], si)), a.length > 1 ? num(ev(a[1], si)) : 0, 'down'); },
      CEILING: (a, si) => { need(a, 1, 2); const x = num(ev(a[0], si)); const s = a.length > 1 ? num(ev(a[1], si)) : 1; return s === 0 ? 0 : Math.ceil(x / s) * s; },
      FLOOR: (a, si) => { need(a, 1, 2); const x = num(ev(a[0], si)); const s = a.length > 1 ? num(ev(a[1], si)) : 1; if (s === 0) throw E(DIV0); return Math.floor(x / s) * s; },
      FACT: (a, si) => { need(a, 1, 1); const n = Math.trunc(num(ev(a[0], si))); if (n < 0 || n > 170) throw E(NUM); let r = 1; for (let i = 2; i <= n; i++) r *= i; return r; },
      RAND: () => Math.random(),
      RANDBETWEEN: (a, si) => { need(a, 2, 2); const lo = Math.ceil(num(ev(a[0], si))), hi = Math.floor(num(ev(a[1], si))); return lo + Math.floor(Math.random() * (hi - lo + 1)); },
      CONCATENATE: (a, si) => joined(items(a, si).map((v) => str(v)), ''),
      CONCAT: (a, si) => joined(items(a, si).map((v) => str(v)), ''),
      TEXTJOIN: (a, si) => {
        need(a, 3); const d = str(ev(a[0], si)); const skip = bool(ev(a[1], si));
        // Each empty cell past the used area is an empty text, so without skip it adds one more d; a
        // run of k of them is written as k of d, in its place in the range's order.
        // Every value is read first, then each is made text, as before: an error is met only after
        // every cell is read.
        let parts;
        const st = begin(a, walkInit);
        if (st.done) parts = ended(st);
        else try {
          parts = st.out;
          const blanks = (k) => { if (!skip && k > 0) parts.push(new Blanks(k)); };
          if (st.ai === 0) st.ai = 2;
          for (; st.ai < a.length; st.ai++, st.r = 0, st.c = 0) {
            const v = ev(a[st.ai], si);
            if (!(v && v.rng)) { parts.push(v); continue; }
            const rows = rowsOf(v), cols = colsOf(v), [h, w] = boxOf(v, rows, cols);
            for (; st.r < h; st.r++, st.c = 0) { for (; st.c < w; st.c++) parts.push(cellValue(v.si, v.r1 + st.r, v.c1 + st.c)); blanks(cols - w); }
            blanks((rows - h) * cols);
          }
          end(a, parts);
        } catch (e) { stop(a, st, e); throw e; }
        const texts = [];
        let count = 0, len = 0;
        for (const p of parts) {
          if (p instanceof Blanks) { texts.push(p); count += p.n; continue; }
          const t = str(p);
          if (skip && t === '') continue;
          texts.push(t); count++; len += t.length;
        }
        fits(len + Math.max(0, count - 1) * d.length);
        let out = '', first = true;
        for (const p of texts) {
          if (p instanceof Blanks) { out += d.repeat(first ? p.n - 1 : p.n); first = false; continue; }
          out += (first ? '' : d) + p; first = false;
        }
        return out;
      },
      LEN: (a, si) => { need(a, 1, 1); return str(ev(a[0], si)).length; },
      // A change of case can make a text longer (ß is SS), by at most three times.
      UPPER: (a, si) => { need(a, 1, 1); return capped(str(ev(a[0], si)).toUpperCase()); },
      LOWER: (a, si) => { need(a, 1, 1); return capped(str(ev(a[0], si)).toLowerCase()); },
      PROPER: (a, si) => { need(a, 1, 1); return capped(str(ev(a[0], si)).toLowerCase().replace(/(^|[^a-z])([a-z])/g, (m, p, c) => p + c.toUpperCase())); },
      TRIM: (a, si) => { need(a, 1, 1); return str(ev(a[0], si)).trim().replace(/ +/g, ' '); },
      LEFT: (a, si) => { need(a, 1, 2); const s = str(ev(a[0], si)); const n = a.length > 1 ? num(ev(a[1], si)) : 1; if (n < 0) throw E(VALUE); return s.slice(0, n); },
      RIGHT: (a, si) => { need(a, 1, 2); const s = str(ev(a[0], si)); const n = a.length > 1 ? num(ev(a[1], si)) : 1; if (n < 0) throw E(VALUE); return n === 0 ? '' : s.slice(-n); },
      MID: (a, si) => { need(a, 3, 3); const s = str(ev(a[0], si)); const st = num(ev(a[1], si)), n = num(ev(a[2], si)); if (st < 1 || n < 0) throw E(VALUE); return s.substr(st - 1, n); },
      // The count is cut to a whole number, as repeat() cuts it; an empty text repeats to an empty text,
      // however large the count (repeat() refused an infinite one with a RangeError).
      REPT: (a, si) => { need(a, 2, 2); const s = str(ev(a[0], si)); const n = num(ev(a[1], si)); if (n < 0) throw E(VALUE); if (s === '') return ''; fits(s.length * Math.trunc(n)); return s.repeat(n); },
      EXACT: (a, si) => { need(a, 2, 2); return str(ev(a[0], si)) === str(ev(a[1], si)); },
      SUBSTITUTE: (a, si) => {
        need(a, 3, 4); const s = str(ev(a[0], si)), o = str(ev(a[1], si)), n = str(ev(a[2], si));
        if (o === '') return s;
        if (a.length > 3) { let k = num(ev(a[3], si)), i = -1; while (k-- > 0) { i = s.indexOf(o, i + 1); if (i < 0) return s; } fits(s.length - o.length + n.length); return s.slice(0, i) + n + s.slice(i + o.length); }
        // As split() finds them: from the left, without overlap.
        let count = 0;
        for (let i = s.indexOf(o); i >= 0; i = s.indexOf(o, i + o.length)) count++;
        fits(s.length + count * (n.length - o.length));
        return s.split(o).join(n);
      },
      FIND: (a, si) => { need(a, 2, 3); const t = str(ev(a[0], si)); const i = str(ev(a[1], si)).indexOf(t, a.length > 2 ? num(ev(a[2], si)) - 1 : 0); if (i < 0) throw E(VALUE); return i + 1; },
      SEARCH: (a, si) => { need(a, 2, 3); const t = str(ev(a[0], si)).toLowerCase(); const i = str(ev(a[1], si)).toLowerCase().indexOf(t, a.length > 2 ? num(ev(a[2], si)) - 1 : 0); if (i < 0) throw E(VALUE); return i + 1; },
      VALUE: (a, si) => { need(a, 1, 1); const v = scalar(ev(a[0], si)); if (typeof v === 'number') return v; const s = String(v === null ? '' : v).trim().replace(/,/g, ''); if (s.endsWith('%') && NUMLIT.test(s.slice(0, -1))) return parseFloat(s) / 100; if (!NUMLIT.test(s)) throw E(VALUE); return parseFloat(s); },
      TEXT: (a, si) => { need(a, 2, 2); return capped(textFmt(scalar(ev(a[0], si)), str(ev(a[1], si)), shift)); },
      ISNUMBER: (a, si) => { need(a, 1, 1); try { return typeof scalar(ev(a[0], si)) === 'number'; } catch (e) { if (e instanceof XlErr) return false; throw e; } },
      ISTEXT: (a, si) => { need(a, 1, 1); try { return typeof scalar(ev(a[0], si)) === 'string'; } catch (e) { if (e instanceof XlErr) return false; throw e; } },
      ISLOGICAL: (a, si) => { need(a, 1, 1); try { return typeof scalar(ev(a[0], si)) === 'boolean'; } catch (e) { if (e instanceof XlErr) return false; throw e; } },
      ISBLANK: (a, si) => { need(a, 1, 1); try { const x = ev(a[0], si); return (x && x.rng ? cellValue(x.si, x.r1, x.c1) : x) === null; } catch (e) { if (e instanceof XlErr) return false; throw e; } },
      ISERROR: (a, si) => { need(a, 1, 1); try { scalar(ev(a[0], si)); return false; } catch (e) { if (e instanceof XlErr) return true; throw e; } },
      ISERR: (a, si) => { need(a, 1, 1); try { scalar(ev(a[0], si)); return false; } catch (e) { if (e instanceof XlErr) return e.code !== NA; throw e; } },
      ISNA: (a, si) => { need(a, 1, 1); try { scalar(ev(a[0], si)); return false; } catch (e) { if (e instanceof XlErr) return e.code === NA; throw e; } },
      NA: () => { throw E(NA); },
      // These read where the argument is, not its value: a name (or none, the formula's own cell) cannot be worked out here.
      ROW: (a, si) => { const n = a[0]; if (!n || n.k !== 'ref' || cellLikeName(n)) throw UNSUPPORTED; return n.r1 + 1; },
      COLUMN: (a, si) => { const n = a[0]; if (!n || n.k !== 'ref' || cellLikeName(n)) throw UNSUPPORTED; return n.c1 + 1; },
      ROWS: (a, si) => { need(a, 1, 1); return rowsOf(rangeOf(a[0], si)); },
      COLUMNS: (a, si) => { need(a, 1, 1); return colsOf(rangeOf(a[0], si)); },
      INDEX: (a, si) => {
        need(a, 2, 3); const g = rangeOf(a[0], si);
        const pos = (n) => (n.k === 'empty' ? 0 : num(ev(n, si)));
        const rows = rowsOf(g), cols = colsOf(g);
        let r = pos(a[1]), c = a.length > 2 ? pos(a[2]) : 1;
        if (a.length === 2 && rows === 1) { c = r; r = 1; }
        // As in Excel, a position is truncated (2.5 is the second), and a negative one is #VALUE!.
        if (r < 0 || c < 0) throw E(VALUE);
        r = Math.trunc(r); c = Math.trunc(c);
        if (r > rows || c > cols) throw E(REF);
        // A row of a range of more than one column and row, with no column: a whole row, as below.
        if (a.length === 2 && rows > 1 && cols > 1) throw UNSUPPORTED;
        // 0 (or left out) is the whole column, row or range: one cell is its value; more (Excel gives
        // them as an array, which SUM adds, or the cell of the formula's own row or column) is not
        // worked out here, and the stored result shows.
        if (r === 0 || c === 0) {
          if ((r === 0 && rows > 1) || (c === 0 && cols > 1)) throw UNSUPPORTED;
          r = r || 1; c = c || 1;
        }
        const v = at(g, r - 1, c - 1); if (v instanceof XlErr) throw v; return v;
      },
      MATCH: (a, si) => {
        need(a, 2, 3); const x = scalar(ev(a[0], si)); const g = rangeOf(a[1], si); const t = a.length > 2 ? num(ev(a[2], si)) : 1;
        // As in Excel, a text to look for longer than 255 characters is #VALUE!.
        if (typeof x === 'string' && x.length > 255) throw E(VALUE);
        // Every cell inside the used area is read first, as before; the empty ones past it match nothing.
        // A position counts every cell of the range, row by row: vs[k] is at position pos(k).
        let vs;
        const cols = colsOf(g), w = boxOf(g, rowsOf(g), cols)[1];
        const pos = (k) => Math.floor(k / w) * cols + (k % w);
        const st = begin(a, walkInit);
        // Exact, with a value that is not a pattern: from the index of the whole range's first
        // places (made after a walk that met no busy or held cell), without a read, as every cell is
        // in the cache. MATCH reads them all before it looks, so the index is made only when all are.
        let mkey = null;
        if (st.mode === undefined && !st.done) {
          st.mode = 0;
          const kx = lookKey(x);
          if (fast && t === 0 && kx !== undefined && !(typeof x === 'string' && /[*?]/.test(x)) && rowsOf(g) * cols >= SMALL) {
            mkey = 'm' + g.si + ',' + g.r1 + ',' + g.c1 + ',' + g.r2 + ',' + g.c2;
            const M = looks.get(mkey);
            if (M !== undefined && !M.dead) { hits.lookup++; const q = M.map.get(kx); if (q === undefined) throw E(NA); return pos(q) + 1; }
            if (M === undefined && seen.has(mkey) && slots < slotsMax) { st.mode = 1; st.c0 = circs; st.key = mkey; } else seen.add(mkey);
          }
        }
        if (st.done) vs = ended(st);
        else try {
          walkAll([g], rowsOf(g), colsOf(g), (i, j, st) => { st.out.push(at(g, i, j)); }, st);
          // Kept only whole: an index cut short by the cap would miss values past its end.
          if (st.mode === 1 && circs === st.c0) {
            const L = { map: new Map(), k: 0, dead: false };
            const s0 = slots;
            let whole = true;
            for (let q = 0; q < st.out.length && whole; q++) whole = lookGrow(L, q, st.out[q], circs);
            if (whole && !L.dead) looks.set(st.key, L); else slots = s0;
          }
          vs = end(a, st.out);
        } catch (e) { stop(a, st, e); throw e; }
        if (t === 0) { const i = vs.findIndex((v) => !(v instanceof XlErr) && v !== null && rank(v) === rank(x === null ? 0 : x) && (typeof x === 'string' && /[*?]/.test(x) ? critPred(x)(v) : looseEq(v, x))); if (i < 0) throw E(NA); return pos(i) + 1; }
        let best = -1;
        for (let i = 0; i < vs.length; i++) { const v = vs[i]; if (v === null || v instanceof XlErr || rank(v) !== rank(x)) continue; const c = cmpVals(v, x); if (t > 0 ? c <= 0 : c >= 0) best = i; else break; }
        if (best < 0) throw E(NA); return pos(best) + 1;
      },
      VLOOKUP: (a, si) => {
        need(a, 3, 4); const x = scalar(ev(a[0], si)); const g = rangeOf(a[1], si); const ci = num(ev(a[2], si)); const approx = a.length > 3 ? bool(ev(a[3], si)) : true;
        if (ci < 1 || ci > colsOf(g)) throw E(REF);
        let hit = -1;
        // Past the used rows the first column is empty, and empty cells match nothing.
        const hr = boxOf(g, rowsOf(g), 1)[0];
        const st = begin(a, lookInit);
        if (st.done) hit = ended(st);
        else try {
          if (st.L === undefined) st.L = !approx && hr >= SMALL ? lookFrom(st, 'v', g, x, hr) : null;
          for (; st.i < hr; st.i++) {
            const c0 = circs;
            const v = at(g, st.i, 0);
            if (st.L !== null && (st.L.k !== st.i || !lookGrow(st.L, st.i, v, c0))) st.L = null;
            if (v === null || v instanceof XlErr || rank(v) !== rank(x === null ? 0 : x)) continue; const c = cmpVals(v, x); if (approx) { if (c <= 0) st.hit = st.i; else break; } else if (c === 0) { st.hit = st.i; break; }
          }
          hit = end(a, st.hit);
        } catch (e) { stop(a, st, e); throw e; }
        if (hit < 0) throw E(NA); const r = at(g, hit, ci - 1); if (r instanceof XlErr) throw r; return r;
      },
      HLOOKUP: (a, si) => {
        need(a, 3, 4); const x = scalar(ev(a[0], si)); const g = rangeOf(a[1], si); const ri = num(ev(a[2], si)); const approx = a.length > 3 ? bool(ev(a[3], si)) : true;
        if (ri < 1 || ri > rowsOf(g)) throw E(REF);
        let hit = -1;
        const hc = boxOf(g, 1, colsOf(g))[1];
        const st = begin(a, lookInit);
        if (st.done) hit = ended(st);
        else try {
          if (st.L === undefined) st.L = !approx && hc >= SMALL ? lookFrom(st, 'h', g, x, hc) : null;
          for (; st.i < hc; st.i++) {
            const c0 = circs;
            const v = at(g, 0, st.i);
            if (st.L !== null && (st.L.k !== st.i || !lookGrow(st.L, st.i, v, c0))) st.L = null;
            if (v === null || v instanceof XlErr || rank(v) !== rank(x === null ? 0 : x)) continue; const c = cmpVals(v, x); if (approx) { if (c <= 0) st.hit = st.i; else break; } else if (c === 0) { st.hit = st.i; break; }
          }
          hit = end(a, st.hit);
        } catch (e) { stop(a, st, e); throw e; }
        if (hit < 0) throw E(NA); const r = at(g, ri - 1, hit); if (r instanceof XlErr) throw r; return r;
      },
      DATE: (a, si) => { need(a, 3, 3); return serialOf(num(ev(a[0], si)), num(ev(a[1], si)), num(ev(a[2], si))) - shift; },
      TODAY: () => { const d = new Date(); return serialOf(d.getFullYear(), d.getMonth() + 1, d.getDate()) - shift; },
      NOW: () => { const d = new Date(); return serialOf(d.getFullYear(), d.getMonth() + 1, d.getDate()) - shift + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; },
      YEAR: (a, si) => { need(a, 1, 1); return dateOf(num(ev(a[0], si)) + shift).getUTCFullYear(); },
      MONTH: (a, si) => { need(a, 1, 1); return dateOf(num(ev(a[0], si)) + shift).getUTCMonth() + 1; },
      DAY: (a, si) => { need(a, 1, 1); return dateOf(num(ev(a[0], si)) + shift).getUTCDate(); },
      WEEKDAY: (a, si) => { need(a, 1, 2); return dateOf(num(ev(a[0], si)) + shift).getUTCDay() + 1; },
    };
    // The calls kept (see memoized). These read their arguments in order, ranges walked as they come:
    // a call is kept only with ranges and literals.
    const any = () => true;
    for (const name of ['SUM', 'PRODUCT', 'AVERAGE', 'MIN', 'MAX', 'MEDIAN', 'STDEV', 'STDEV.S', 'STDEV.P', 'STDEVP', 'VAR', 'VAR.S', 'VAR.P', 'VARP', 'COUNT', 'COUNTA', 'COUNTBLANK', 'SUMPRODUCT', 'LARGE', 'SMALL']) FN[name] = memoized(name, FN[name], false, any, any);
    // These read each scalar argument before any range is walked: a reference to one cell may be read first.
    // [arity, kind of each argument (see callKey)].
    const early = {
      COUNTIF: [(n) => n === 2, (i) => (i === 0 ? 'r' : 'c')],
      SUMIF: [(n) => n === 2 || n === 3, (i) => (i === 1 ? 'c' : 'r')],
      AVERAGEIF: [(n) => n === 2 || n === 3, (i) => (i === 1 ? 'c' : 'r')],
      COUNTIFS: [(n) => n >= 2 && n % 2 === 0, (i) => (i % 2 === 0 ? 'r' : 'c')],
      SUMIFS: [(n) => n >= 3 && n % 2 === 1, (i) => (i === 0 || i % 2 === 1 ? 'r' : 'c')],
      MATCH: [(n) => n === 2 || n === 3, (i) => 'xrn'[i]],
      VLOOKUP: [(n) => n === 3 || n === 4, (i) => 'xrnb'[i]],
      HLOOKUP: [(n) => n === 3 || n === 4, (i) => 'xrnb'[i]],
    };
    // The range each reads whole: the first one its criteria are tested on, and MATCH's (it reads
    // every cell before it looks); a lookup stops at its hit, and a sum range is read where the
    // criteria match.
    const whole = { COUNTIF: 0, SUMIF: 0, AVERAGEIF: 0, COUNTIFS: 0, SUMIFS: 1, MATCH: 1, VLOOKUP: -1, HLOOKUP: -1 };
    for (const name of Object.keys(early)) FN[name] = memoized(name, FN[name], early[name][1], early[name][0], (i) => i === whole[name]);
    // These walk ranges too, and are not kept (their results can be long texts): counted for CYCLEREADS only.
    for (const name of ['AVERAGEIF', 'TEXTJOIN', 'CONCATENATE', 'CONCAT', 'AND', 'OR', 'XOR']) if (!(name in early)) FN[name] = memoized(name, FN[name], false, () => false, (i) => name !== 'TEXTJOIN' || i >= 2);

    // Whether argument i (of n) of the function `name` may be a range of more than one cell (see
    // staticStored), `ranged` telling the same of the call's own place: IF, CHOOSE, IFERROR and IFNA
    // give back such an argument as it is.
    const RANGED = new Set(['SUM', 'PRODUCT', 'AVERAGE', 'MIN', 'MAX', 'MEDIAN', 'STDEV', 'STDEV.S', 'STDEV.P', 'STDEVP', 'VAR', 'VAR.S', 'VAR.P', 'VARP', 'COUNT', 'COUNTA', 'COUNTBLANK', 'SUMPRODUCT', 'AND', 'OR', 'XOR', 'CONCATENATE', 'CONCAT']);
    const FIRSTRANGED = new Set(['LARGE', 'SMALL', 'ROWS', 'COLUMNS', 'INDEX', 'ISBLANK', 'ROW', 'COLUMN']);
    // Whether the criterion n (argument i of a criteria function) can never be UNSUPPORTED (see
    // critPred), from its text and the cells it names: a literal, a reference to a cell that holds no
    // formula, or ">" & anything (a comparison never is). Errors are not stored results: those count too.
    function critSure(n, si) {
      let v;
      if (n.k === 'lit') v = n.v;
      else if (n.k === 'bin' && n.op === '&' && n.a.k === 'lit' && typeof n.a.v === 'string' && n.a.v[0] === '>') return true;
      else if (n.k === 'ref' && n.single && !cellLikeName(n)) {
        const ti = sheetIndex(n.sheet, si);
        if (ti < 0) return true;
        v = peek(ti, n.r1, n.c1);
        if (v === undefined) return false;
      } else return false;
      try { return critPred(v).sure; } catch (e) { return e instanceof XlErr; }
    }
    function onlyRange(name, i) {
      if (name === 'SUMPRODUCT') return true;
      if (name === 'INDEX' || name === 'ROWS' || name === 'COLUMNS') return i === 0;
      return name in early && early[name][1](i) === 'r';
    }
    function rangeArg(name, i, n, ranged) {
      if (RANGED.has(name)) return true;
      if (FIRSTRANGED.has(name)) return i === 0;
      if (name === 'TEXTJOIN') return i >= 2;
      if (name in early) return early[name][1](i) === 'r';
      if (name === 'IF') return i > 0 && ranged;
      if (name === 'CHOOSE') return i > 0 && ranged;
      if (name === 'IFERROR' || name === 'IFNA') return i === 1 && ranged;
      return false;
    }

    // A cell asked for from outside. When a cell deep in its chain would go past MAXDEPTH, the work
    // stops there (TOODEEP) and that cell is worked out first, from here, with the cells above it held
    // busy, as they are while it is worked out inside them; then the work starts again, and finds it
    // done. Each cell is worked out once, as in a stack deep enough, with the same cells busy, so the
    // results are the same, #CIRC! included, and the time grows with the chain's length.
    function top(si, r, c) {
      if (busy.size > 0) return cellValue(si, r, c);
      const aside = [];
      try {
        for (;;) {
          let v;
          try { v = cellValue(si, r, c); } catch (e) {
            if (e !== TOODEEP) throw e;
            const path = where.path;
            where.path = null;
            for (const k of path) held.set(k, 0);
            aside.push(si, r, c, path);
            si = where.si; r = where.r; c = where.c;
            continue;
          }
          if (aside.length === 0) return v;
          for (const k of aside.pop()) held.delete(k);
          c = aside.pop(); r = aside.pop(); si = aside.pop();
        }
      } finally {
        // Nothing is being worked out now. A stack that ran out on the way out of a cell (in the
        // engine's own steps) cannot leave a cell busy, held or counted for the next call.
        if (held.size > 0) held.clear();
        if (busy.size > 0 || lvl !== 0) {
          busy.clear(); depth = 0;
          for (let i = 1; i <= lvl; i++) { takenAt[i] = null; keptLen[i] = 0; }
          for (const a of keptAt) if (a !== undefined) a.fill(undefined);
          lvl = 0;
        }
        if (resume.size > 0) resume.clear();
      }
    }

    return {
      value: (si, r, c) => top(si, r, c),
      display: (si, r, c) => display(top(si, r, c)),
      // True when the cell shows the result the file stores, as it could not be worked out here.
      isStored: (si, r, c) => { top(si, r, c); return stored.size > 0 && stored.has(cellKey(si, r, c)); },
      // isStored, within a budget: null, with the cell not known, once the engine has read more than
      // `endReads` cells in all (see stats().reads) or the clock (Date.now()) is past `endMs`. Then the
      // work stopped part way: the cells it finished are kept, the others are worked out again when asked.
      // A cell already worked out is answered whatever the budget: it costs no read.
      storedWithin: (si, r, c, endReads, endMs) => {
        const key = cellKey(si, r, c);
        if (cache.has(key) && busy.size === 0) return stored.size > 0 && stored.has(key);
        if (nread >= endReads || Date.now() > endMs) return null;
        readEnd = endReads; until = endMs; readCap = Math.min(endReads, nread + CLOCKSTEP);
        try { top(si, r, c); } catch (e) { if (e === SPENT) return null; throw e; } finally { readCap = readEnd = until = Infinity; }
        return stored.size > 0 && stored.has(cellKey(si, r, c));
      },
      // From the formula's text alone, without working anything out: false when the formula, reading
      // no formula cell, is worked out here, whatever the cells it reads hold. True when it may show
      // its stored result for a reason its text tells: text that cannot be read, a name, a function the
      // engine does not have, a range where one value belongs (see scalar and rangeOf), ROW or COLUMN
      // of anything but a reference, TEXT with a format that is not a short literal, more than MAXREADS
      // cells, or a workbook that shows only stored results. A formula that reads a formula cell may
      // show it for that cell (a circle, a chain, a cell that cannot be worked out): the caller looks.
      staticStored: (si, r, c) => {
        const rw = rawAt(si, r, c);
        if (!isFormula(rw) || opts.formulas === false) return false;
        if (opts.storedOnly) return true;
        let ast = asts.get(rw);
        if (!ast) {
          let w;
          try { ast = parse(rw.slice(1)); w = levelsOf(ast); } catch (e) { return true; }
          if (w > LIGHT) heavy.set(ast, w);
          asts.set(rw, ast);
          noteRanges(ast);
        }
        const rg = rangesOf.get(ast);
        if (rg !== undefined && readsOf(rg, si) > maxReads) return true;
        // Each node with whether a range of more than one cell may stand there.
        const todo = [ast, false];
        while (todo.length > 0) {
          const ranged = todo.pop(), n = todo.pop();
          switch (n.k) {
            case 'name': case 'unsup': return true;
            case 'ref': if (cellLikeName(n) || (!n.single && !ranged)) return true; break;
            case 'fn': {
              const name = n.name;
              if (!FN[name]) return true;
              if ((name === 'ROW' || name === 'COLUMN') && (n.args.length === 0 || n.args[0].k !== 'ref')) return true;
              // INDEX at a position that may be 0 or left out (a whole row or column), or a row of a 2-D range.
              if (name === 'INDEX') {
                const sure = (x) => x !== undefined && ((x.k === 'lit' && typeof x.v === 'number' && x.v >= 1) || (x.k === 'fn' && x.name === 'MATCH'));
                if (!sure(n.args[1]) || (n.args.length > 2 && !sure(n.args[2]))) return true;
                const g = n.args[0];
                if (n.args.length === 2 && (g.k !== 'ref' || (g.r2 !== g.r1 && g.c2 !== g.c1))) return true;
              }
              if (name === 'TEXT' && (n.args.length !== 2 || n.args[1].k !== 'lit' || typeof n.args[1].v !== 'string' || n.args[1].v.length > 100)) return true;
              for (let i = 0; i < n.args.length; i++) {
                // Where only a range is taken (see rangeOf), anything but a reference may not be one.
                if (n.args[i].k !== 'ref' && onlyRange(name, i)) return true;
                if (name in early && early[name][1](i) === 'c' && !critSure(n.args[i], si)) return true;
                todo.push(n.args[i], rangeArg(name, i, n.args.length, ranged));
              }
              break;
            }
            default: if (n.a) todo.push(n.a, false); if (n.b) todo.push(n.b, false);
          }
        }
        return false;
      },
      // How often each speed-up answered (for tests).
      stats: () => ({ ...hits, slots, memos: memo.size, cycleReads, widest, reads: nread }),
      // The cells the formula in a cell reads, as written ([sheet, r1, c1, r2, c2], each range to its
      // sheet's used area; another formula's reads are not followed): [] for a cell without one, null
      // when they cannot be told from its text (a name, INDIRECT or OFFSET, text that cannot be read).
      refsOf: (si, r, c) => {
        const rw = rawAt(si, r, c);
        if (!isFormula(rw)) return [];
        let ast = asts.get(rw);
        if (!ast) {
          // Read and kept as cellValue keeps it, so the formula is not read again when worked out.
          let w;
          try { ast = parse(rw.slice(1)); w = levelsOf(ast); } catch (e) { return null; }
          if (w > LIGHT) heavy.set(ast, w);
          asts.set(rw, ast);
          noteRanges(ast);
        }
        const out = [];
        const todo = [ast];
        while (todo.length > 0) {
          const n = todo.pop();
          if (n.k === 'name' || n.k === 'unsup') return null;
          if (n.k === 'ref') {
            if (cellLikeName(n)) return null;
            const ti = sheetIndex(n.sheet, si);
            if (ti < 0) continue;
            const r2 = n.r2 === -1 ? Math.max(0, usedRows(ti) - 1) : n.r2;
            out.push([ti, n.r1, n.c1, Math.min(r2, Math.max(0, usedRows(ti) - 1)), Math.min(n.c2, Math.max(0, usedCols(ti) - 1))]);
          } else if (n.k === 'fn') {
            if (n.name === 'INDIRECT' || n.name === 'OFFSET') return null;
            for (const x of n.args) todo.push(x);
          } else { if (n.a) todo.push(n.a); if (n.b) todo.push(n.b); }
        }
        return out;
      },
      // True when the cell shows the stored result (or #NAME?) as its formula is too large to work out here.
      tooLarge: (si, r, c) => { top(si, r, c); return large.size > 0 && large.has(cellKey(si, r, c)); },
      isFormula,
    };
  }

  // Excel error codes, for writing cached values to .xlsx
  const ERRCODES = { '#NULL!': 0, '#DIV/0!': 7, '#VALUE!': 15, '#REF!': 23, '#NAME?': 29, '#NUM!': 36, '#N/A': 42 };

  // True when a cell's text reads as a number or TRUE/FALSE, not as text (see coerceRaw).
  const readsAsValue = (s) => typeof s === 'string' && (NUMLIT.test(s.trim()) || /^\s*(true|false)\s*$/i.test(s));
  return { createEngine, display, XlErr, ERRCODES, isFormula: (s) => typeof s === 'string' && s.length > 1 && s[0] === '=', readsAsValue, numToCol, colToNum };
});

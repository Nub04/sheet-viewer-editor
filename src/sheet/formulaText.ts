// Formula text as it is stored in an .xlsx: tokenizing, the "_xlfn." and
// "_xlpm." prefixes Excel writes, moving shared-formula references, and a
// syntax check that keeps formulas Excel refuses to open out of saved files.

/** Longest formula Excel accepts, in characters. */
export const MAX_FORMULA_CHARS = 8192;

const MAX_ROWS = 1048576;
const MAX_COLUMNS = 16384;

/**
 * Functions added after Excel 2007. Excel stores them with an "_xlfn." prefix;
 * without it the file shows #NAME? until the formula is re-entered. FILTER and
 * SORT take "_xlfn._xlws." instead. The list was checked against what Excel
 * itself writes. NETWORKDAYS.INTL, WORKDAY.INTL, ISO.CEILING and ECMA.CEILING
 * are left out because Excel writes them without a prefix.
 */
const XLFN_FUNCTIONS = new Set([
  "ACOT", "ACOTH", "AGGREGATE", "ANCHORARRAY", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV", "BINOM.DIST",
  "BINOM.DIST.RANGE", "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "BYCOL", "BYROW",
  "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST",
  "CHOOSECOLS", "CHOOSEROWS", "COMBINA", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T", "COT", "COTH",
  "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "DROP", "ENCODEURL", "ERF.PRECISE",
  "ERFC.PRECISE", "EXPAND", "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "FILTERXML",
  "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY",
  "FORECAST.ETS.STAT", "FORECAST.LINEAR", "FORMULATEXT", "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE",
  "GAUSS", "GROUPBY", "HSTACK", "HYPGEOM.DIST", "IFNA", "IFS", "IMAGE", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH",
  "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISOMITTED", "ISOWEEKNUM", "LAMBDA", "LET", "LOGNORM.DIST",
  "LOGNORM.INV", "MAKEARRAY", "MAP", "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL", "MUNIT", "NEGBINOM.DIST",
  "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC",
  "PERCENTILE.INC", "PERCENTOF", "PERCENTRANK.EXC", "PERCENTRANK.INC", "PERMUTATIONA", "PHI", "PIVOTBY",
  "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "RANK.AVG", "RANK.EQ", "REDUCE", "REGEXEXTRACT",
  "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH", "SEQUENCE", "SHEET", "SHEETS", "SINGLE", "SKEW.P", "SORTBY",
  "STDEV.P", "STDEV.S", "STOCKHISTORY", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T",
  "T.TEST", "TAKE", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "TRIMRANGE", "UNICHAR",
  "UNICODE", "UNIQUE", "VALUETOTEXT", "VAR.P", "VAR.S", "VSTACK", "WEBSERVICE", "WEIBULL.DIST", "WRAPCOLS",
  "WRAPROWS", "XLOOKUP", "XMATCH", "XOR", "Z.TEST",
]);
const XLWS_FUNCTIONS = new Set(["FILTER", "SORT"]);
/** Functions whose arguments declare parameter names, which Excel stores with "_xlpm.". */
const SCOPE_FUNCTIONS = new Set(["LET", "LAMBDA"]);
const XLPM = "_xlpm.";

export type FormulaTokenKind =
  | "text"
  | "struct"
  | "error"
  | "sheet"
  | "cell"
  | "func"
  | "name"
  | "number"
  | "space"
  | "char";

export interface FormulaToken {
  kind: FormulaTokenKind;
  text: string;
}

/**
 * One alternative per kind of formula token, tried in order. Identifiers are
 * consumed whole, so "LOG10(" is a function and "A1" inside a name is not a
 * reference. Anything else is taken one character at a time.
 *
 * A quoted sheet name ('My Sheet'!, '(?:[^']|'')*'!) is a "sheet" token too, but
 * tokenizeFormula reads it itself (see quotedSheetEnds): as an alternative here it
 * was tried again from every apostrophe of a run, each time to the end of the run,
 * so a formula of n apostrophes took n * n steps.
 */
const TOKEN_KINDS: [FormulaTokenKind, string][] = [
  ["text", String.raw`"(?:[^"]|"")*"`],
  ["struct", String.raw`\[[^[\]]*\]`],
  ["error", String.raw`#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|EXTERNAL!|PYTHON!)`],
  ["sheet", String.raw`[\p{L}_][\p{L}\p{N}_.]*!`],
  ["cell", String.raw`\$?[A-Za-z]{1,3}\$?\d+(?![\p{L}\p{N}_.(!\[])`],
  ["func", String.raw`\$?[\p{L}_\\][\p{L}\p{N}_.\\]*\(`],
  ["name", String.raw`\$?[\p{L}_\\][\p{L}\p{N}_.?\\]*`],
  ["number", String.raw`\$?\d+(?:\.\d*)?(?:[Ee][+-]?\d+)?|\.\d+(?:[Ee][+-]?\d+)?`],
  ["space", String.raw`\s+`],
  ["char", String.raw`[\s\S]`],
];
// Sticky: each token starts where the last one ended. The last kind takes any character,
// so there is always a match.
const FORMULA_TOKEN = new RegExp(TOKEN_KINDS.map(([, re]) => `(${re})`).join("|"), "iuy");

const APOSTROPHE = 39;
const BANG = 33;

/**
 * For a formula, a function that gives where the quoted sheet name starting at an
 * apostrophe ends, or 0 when none starts there. The name's text takes any character
 * but an apostrophe, and apostrophes in pairs; it ends at an apostrophe that is not
 * followed by another, and the token needs a "!" right after that. So, read from the
 * start of a run of apostrophes, a run of even length is all pairs and the text goes
 * on, and a run of odd length ends the text at its last apostrophe. The runs are
 * found once, and the answers for one formula take one pass over them in all.
 * Starts must be asked for in increasing order.
 */
function quotedSheetEnds(formula: string): (start: number) => number {
  const n = formula.length;
  const runStart: number[] = [];
  const runEnd: number[] = [];
  for (let i = 0; i < n; ) {
    if (formula.charCodeAt(i) !== APOSTROPHE) {
      i++;
      continue;
    }
    let e = i + 1;
    while (e < n && formula.charCodeAt(e) === APOSTROPHE) e++;
    runStart.push(i);
    runEnd.push(e);
    i = e;
  }
  // stopFrom[r]: where text that enters run r at its start ends, the last apostrophe of
  // the first run of odd length from r on, or -1 when the text runs to the end.
  const stopFrom = new Array<number>(runStart.length + 1);
  stopFrom[runStart.length] = -1;
  for (let r = runStart.length - 1; r >= 0; r--) {
    stopFrom[r] = (runEnd[r] - runStart[r]) % 2 === 1 ? runEnd[r] - 1 : stopFrom[r + 1];
  }
  let r = 0;
  return (start) => {
    while (runEnd[r] <= start) r++;
    // The text starts right after `start`, inside run r: what is left of the run is pairs,
    // or ends the text at the run's last apostrophe.
    const rest = runEnd[r] - start - 1;
    const stop = rest % 2 === 1 ? runEnd[r] - 1 : stopFrom[r + 1];
    return stop >= 0 && formula.charCodeAt(stop + 1) === BANG ? stop + 2 : 0;
  };
}

export function tokenizeFormula(formula: string): FormulaToken[] {
  const out: FormulaToken[] = [];
  let sheetEnd: ((start: number) => number) | undefined;
  for (let pos = 0; pos < formula.length; ) {
    // No other kind starts with an apostrophe: it is a quoted sheet name or a lone character.
    if (formula.charCodeAt(pos) === APOSTROPHE) {
      sheetEnd ??= quotedSheetEnds(formula);
      const end = sheetEnd(pos);
      out.push(end ? { kind: "sheet", text: formula.slice(pos, end) } : { kind: "char", text: "'" });
      pos = end || pos + 1;
      continue;
    }
    FORMULA_TOKEN.lastIndex = pos;
    const m = FORMULA_TOKEN.exec(formula)!;
    let k = 1;
    while (m[k] === undefined) k++;
    out.push({ kind: TOKEN_KINDS[k - 1][0], text: m[0] });
    pos += m[0].length;
  }
  return out;
}

function columnNumber(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function columnLetters(n: number): string {
  let s = "";
  for (let k = n; k > 0; k = Math.floor((k - 1) / 26)) s = String.fromCharCode(65 + ((k - 1) % 26)) + s;
  return s;
}

/** Index of the next token that is not white space, or -1. */
function nextSolid(tokens: FormulaToken[], from: number, step: 1 | -1): number {
  for (let j = from; j >= 0 && j < tokens.length; j += step) if (tokens[j].kind !== "space") return j;
  return -1;
}

/**
 * Names declared by LET and LAMBDA calls, with the token span each applies to.
 * LET(x,1,y,2,x+y) declares x and y; LAMBDA(a,b,a+b) declares a and b.
 */
function parameterScopes(tokens: FormulaToken[]): { from: number; to: number; names: Set<string> }[] {
  interface Frame {
    scope: string | null;
    start: number;
    args: number[][];
  }
  const scopes: { from: number; to: number; names: Set<string> }[] = [];
  const stack: Frame[] = [];
  let braces = 0;
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    const top = stack[stack.length - 1];
    if (tok.kind === "func") {
      top?.args[top.args.length - 1].push(i);
      const name = bareFunctionName(tok.text);
      stack.push({ scope: SCOPE_FUNCTIONS.has(name) ? name : null, start: i, args: [[]] });
      continue;
    }
    if (tok.text === "{") braces++;
    else if (tok.text === "}") braces = Math.max(0, braces - 1);
    if (tok.text === "(") {
      top?.args[top.args.length - 1].push(i);
      stack.push({ scope: null, start: i, args: [[]] });
    } else if (tok.text === ")") {
      const frame = stack.pop();
      if (frame?.scope) {
        const last = frame.args.length - 1;
        const names = new Set<string>();
        frame.args.forEach((arg, n) => {
          const declares = frame.scope === "LET" ? n % 2 === 0 && n < last : n < last;
          const solid = arg.filter((j) => tokens[j].kind !== "space");
          if (declares && solid.length === 1 && tokens[solid[0]].kind === "name") {
            names.add(bareParameter(tokens[solid[0]].text));
          }
        });
        if (names.size > 0) scopes.push({ from: frame.start, to: i, names });
      }
      stack[stack.length - 1]?.args[stack[stack.length - 1].args.length - 1].push(i);
    } else if (tok.text === "," && braces === 0 && top) {
      top.args.push([]);
    } else if (top) {
      top.args[top.args.length - 1].push(i);
    }
  }
  return scopes;
}

function bareFunctionName(token: string): string {
  return token
    .slice(0, -1)
    .toUpperCase()
    .replace(/^_XLFN\.(?:_XLWS\.)?/, "");
}

function bareParameter(name: string): string {
  return name.replace(/^_xlpm\./i, "").toUpperCase();
}

/**
 * Formula text as Excel stores it:
 * - post-2007 function names get their "_xlfn." prefix;
 * - LET and LAMBDA parameter names get "_xlpm.";
 * - ";" typed as an argument separator (as on comma-decimal locales) becomes ",".
 * Only function calls and names are touched, so a sheet called 'Days (2024)'
 * keeps its name. SheetJS drops the prefixes when it reads, so formulas taken
 * from it need them back.
 */
export function storedFormula(formula: string): string {
  const tokens = tokenizeFormula(formula);
  const scopes = formula.includes("(") ? parameterScopes(tokens) : [];
  const spills = formula.includes("#") ? spillStarts(tokens) : null;
  let braces = 0;
  return tokens
    .map((tok, i) => {
      if (spills) {
        // A1# (a spill reference) is stored as _xlfn.ANCHORARRAY(A1).
        if (spills.ends.has(i)) return ")";
        const opens = spills.starts.get(i);
        if (opens) return "_xlfn.ANCHORARRAY(".repeat(opens) + storedToken(tok, i);
      }
      return storedToken(tok, i);
    })
    .join("");

  function storedToken(tok: FormulaToken, i: number): string {
      if (tok.text === "{") braces++;
      else if (tok.text === "}") braces = Math.max(0, braces - 1);
      if (tok.kind === "char" && tok.text === ";" && braces === 0) return ",";
      if (tok.kind === "name" && scopes.length > 0) {
        const bare = bareParameter(tok.text);
        if (scopes.some((s) => i >= s.from && i <= s.to && s.names.has(bare))) {
          return XLPM + tok.text.replace(/^_xlpm\./i, "");
        }
        return tok.text;
      }
      if (tok.kind !== "func") return tok.text;
      const name = tok.text.slice(0, -1).toUpperCase();
      if (XLWS_FUNCTIONS.has(name)) return `_xlfn._xlws.${name}(`;
      if (XLFN_FUNCTIONS.has(name)) return `_xlfn.${name}(`;
      return tok.text;
  }
}

/**
 * The spill operators ("#" right after a cell or a closing parenthesis) of a
 * formula: `ends` holds each "#" token, `starts` where its operand begins
 * (a sheet name, a cell, or the function or "(" that the ")" closes) and how
 * many spill operators begin there.
 */
function spillStarts(tokens: FormulaToken[]): { starts: Map<number, number>; ends: Set<number> } {
  const starts = new Map<number, number>();
  const ends = new Set<number>();
  /** Token index of each open "(" or function call. */
  const open: number[] = [];
  /** Token index where the group closed by each ")" began. */
  const closedAt = new Map<number, number>();
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.kind === "func" || tok.text === "(") open.push(i);
    else if (tok.text === ")") {
      const from = open.pop();
      if (from !== undefined) closedAt.set(i, from);
    } else if (tok.kind === "char" && tok.text === "#" && i > 0) {
      const prev = tokens[i - 1];
      let from = -1;
      if (prev.kind === "cell") from = i > 1 && tokens[i - 2].kind === "sheet" ? i - 2 : i - 1;
      else if (prev.text === ")") from = closedAt.get(i - 1) ?? -1;
      if (from < 0) continue;
      ends.add(i);
      starts.set(from, (starts.get(from) ?? 0) + 1);
    }
  }
  return { starts, ends };
}

/**
 * The "[@Column]" shorthand written out the way Excel stores it:
 * "Table[[#This Row],[Column]]". A bare "[@Column]" takes the name of the
 * table the cell is in; with no such table it is left as typed.
 */
export function expandThisRow(formula: string, table: string | undefined): string {
  if (!formula.includes("[@")) return formula;
  const tokens = tokenizeFormula(formula);
  const out: string[] = [];
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    let column: string | null = null;
    let used = 1;
    if (tok.kind === "struct" && tok.text.startsWith("[@")) {
      column = "[" + tok.text.slice(2);
    } else if (tok.text === "[" && tokens[i + 1]?.text === "@" && tokens[i + 2]?.kind === "struct" && tokens[i + 3]?.text === "]") {
      column = tokens[i + 2].text;
      used = 4;
    }
    const qualified = i > 0 && tokens[i - 1].kind === "name";
    if (column === null || (!qualified && !table)) {
      out.push(tok.text);
      continue;
    }
    const body = column === "[]" ? "[[#This Row]]" : `[[#This Row],${column}]`;
    out.push((qualified ? "" : table) + body);
    i += used - 1;
  }
  return out.join("");
}

/** A cell reference such as "$B7" or "C$3", moved by the given offset where it is relative. */
function shiftedCell(text: string, dRow: number, dCol: number): string {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(text);
  if (!m || (dRow === 0 && dCol === 0)) return text;
  const col = m[1] ? columnNumber(m[2].toUpperCase()) : columnNumber(m[2].toUpperCase()) + dCol;
  const row = m[3] ? Number(m[4]) : Number(m[4]) + dRow;
  if (row < 1 || row > MAX_ROWS || col < 1 || col > MAX_COLUMNS) return "#REF!";
  return `${m[1]}${columnLetters(col)}${m[3]}${row}`;
}

/**
 * The formula for a shared-formula dependent: every relative reference moves
 * by the dependent's offset from the master. Text in string literals, sheet
 * names, structured references and function names is left alone. A range
 * with an end moved off the grid becomes a single #REF!, as Excel writes it.
 */
export function shiftFormula(formula: string, dRow: number, dCol: number): string {
  const tokens = tokenizeFormula(formula);
  const adjacentToColon = (i: number, step: 1 | -1): boolean => {
    const j = nextSolid(tokens, i + step, step);
    return j >= 0 && tokens[j].text === ":";
  };
  const texts = tokens.map((tok, i) => {
    if (tok.kind === "cell") return shiftedCell(tok.text, dRow, dCol);
    const isRangeEnd = adjacentToColon(i, -1) || adjacentToColon(i, 1);
    if (!isRangeEnd) return tok.text;
    if (tok.kind === "name" && /^\$?[A-Za-z]{1,3}$/.test(tok.text)) {
      const m = /^(\$?)([A-Za-z]{1,3})$/.exec(tok.text)!;
      const col = m[1] ? columnNumber(m[2].toUpperCase()) : columnNumber(m[2].toUpperCase()) + dCol;
      return col < 1 || col > MAX_COLUMNS ? "#REF!" : `${m[1]}${columnLetters(col)}`;
    }
    if (tok.kind === "number" && /^\$?\d+$/.test(tok.text)) {
      const m = /^(\$?)(\d+)$/.exec(tok.text)!;
      const row = m[1] ? Number(m[2]) : Number(m[2]) + dRow;
      return row < 1 || row > MAX_ROWS ? "#REF!" : `${m[1]}${row}`;
    }
    return tok.text;
  });
  // Collapse "X:#REF!" and "#REF!:X" ranges into one #REF!.
  for (let i = 0; i < tokens.length; i++) {
    if (tokens[i].text !== ":") continue;
    const a = nextSolid(tokens, i - 1, -1);
    const b = nextSolid(tokens, i + 1, 1);
    if (a < 0 || b < 0) continue;
    const moved = (j: number) => texts[j] === "#REF!" && tokens[j].text !== "#REF!";
    if (!moved(a) && !moved(b)) continue;
    for (let j = a; j <= b; j++) texts[j] = "";
    texts[a] = "#REF!";
  }
  return texts.join("");
}

// ------------------------------------------------------------ row and column moves

/** A row or column inserted or deleted on one sheet; `at` counts from 0. */
export interface SheetMove {
  axis: "row" | "col";
  at: number;
  insert: boolean;
}

/** The name a sheet token ("Sheet1!" or "'My Sheet'!") qualifies, as Excel compares names. */
function qualifiedSheet(token: string): string {
  const name = token.slice(0, -1);
  return (name.startsWith("'") ? name.slice(1, -1).replace(/''/g, "'") : name).toUpperCase();
}

/** One end of a reference on the moving axis: its position (from 1), or null when it is not one. */
interface RefEnd {
  index: number;
  /** Builds the token again with a new position. */
  make(position: number): string;
}

function refEnd(tok: FormulaToken, axis: "row" | "col", rangeEnd: boolean): RefEnd | null {
  if (tok.kind === "cell") {
    const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(tok.text);
    if (!m) return null;
    if (axis === "row") return { index: Number(m[4]), make: (n) => `${m[1]}${m[2]}${m[3]}${n}` };
    return { index: columnNumber(m[2].toUpperCase()), make: (n) => `${m[1]}${columnLetters(n)}${m[3]}${m[4]}` };
  }
  if (!rangeEnd) return null;
  if (axis === "row" && tok.kind === "number") {
    const m = /^(\$?)(\d+)$/.exec(tok.text);
    return m ? { index: Number(m[2]), make: (n) => `${m[1]}${n}` } : null;
  }
  if (axis === "col" && tok.kind === "name") {
    const m = /^(\$?)([A-Za-z]{1,3})$/.exec(tok.text);
    if (!m || columnNumber(m[2].toUpperCase()) > MAX_COLUMNS) return null;
    return { index: columnNumber(m[2].toUpperCase()), make: (n) => `${m[1]}${columnLetters(n)}` };
  }
  return null;
}

/**
 * Formula text after a row or column insert or delete, adjusted as Excel
 * adjusts it: references to cells past the insert or delete move, absolute
 * ones too; a range grows or shrinks with it; a reference to a deleted cell
 * becomes #REF!. Only references into `sheetName` change: qualified ones
 * naming it, and unqualified ones when the formula is on that sheet
 * (`local`). Everything else, white space included, is kept as it was.
 * References into other workbooks and 3D references are left alone.
 */
export function movedFormula(formula: string, move: SheetMove, sheetName: string, local: boolean): string {
  const tokens = tokenizeFormula(formula);
  const texts = tokens.map((t) => t.text);
  const target = sheetName.toUpperCase();
  const limit = move.axis === "row" ? MAX_ROWS : MAX_COLUMNS;
  const line = move.at + 1;
  let changed = false;
  /** Whether the next reference points into the moved sheet. */
  let qualifiedHere: boolean | null = null;
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.kind === "sheet") {
      const prev = nextSolid(tokens, i - 1, -1);
      // [1]Sheet1!A1 points into another workbook; Sheet1:Sheet3!A1 is a 3D reference.
      const foreign = prev >= 0 && (tokens[prev].kind === "struct" || tokens[prev].text === ":");
      qualifiedHere = !foreign && qualifiedSheet(tok.text) === target;
      continue;
    }
    if (tok.kind === "space") continue;
    const here = qualifiedHere ?? local;
    qualifiedHere = null;
    const colon = nextSolid(tokens, i + 1, 1);
    let far = colon >= 0 && tokens[colon].text === ":" ? nextSolid(tokens, colon + 1, 1) : -1;
    if (far >= 0 && tokens[far].kind === "sheet") {
      // Sheet1!A1:Sheet1!B2 names its sheet again at the far end; after a name, Sheet1:Sheet3!A1 is a 3D reference.
      if (tok.kind !== "cell") continue;
      far = nextSolid(tokens, far + 1, 1);
      if (far < 0 || tokens[far].kind !== "cell") continue;
    }
    if (!here) {
      // Skip the far end of a range that belongs to another sheet.
      if (far >= 0 && refEnd(tok, move.axis, true)) i = far;
      continue;
    }
    const a = refEnd(tok, move.axis, far >= 0);
    if (!a) continue;
    const b = far >= 0 ? refEnd(tokens[far], move.axis, true) : null;
    // A column letter or a row number is a reference only as an end of a range.
    if (!b && tok.kind !== "cell") continue;
    if (b) {
      // A range: its low end and high end move separately.
      const lowFirst = a.index <= b.index;
      const lo = Math.min(a.index, b.index);
      const hi = Math.max(a.index, b.index);
      let nlo = lo;
      let nhi = hi;
      if (move.insert) {
        if (lo >= line) nlo++;
        if (hi >= line) nhi++;
      } else if (lo === line && hi === line) {
        nlo = nhi = 0;
      } else {
        if (lo > line) nlo--;
        if (hi >= line) nhi--;
      }
      if (nlo < 1 || nhi > limit) {
        texts[i] = "#REF!";
        for (let j = i + 1; j <= far; j++) texts[j] = "";
      } else {
        texts[i] = a.make(lowFirst ? nlo : nhi);
        texts[far] = b.make(lowFirst ? nhi : nlo);
      }
      changed = true;
      i = far;
      continue;
    }
    let n = a.index;
    if (move.insert) {
      if (n >= line) n++;
    } else if (n === line) {
      n = 0;
    } else if (n > line) {
      n--;
    }
    if (n === a.index) continue;
    texts[i] = n < 1 || n > limit ? "#REF!" : a.make(n);
    changed = true;
  }
  return changed ? texts.join("") : formula;
}

// ------------------------------------------------------------ syntax check

/** Functions that return a reference, so "#" may follow their call. */
const SPILL_CALLS = new Set(["OFFSET", "INDIRECT", "INDEX"]);

/** A name that is spelled like a cell reference, such as the "A1" of "A1[1]". */
const CELL_LIKE = /^\$?[A-Za-z]{1,3}\$?\d+$/;

/** True when the operand before a ":" (its kind and text) can start a range. */
function rangeStart(kind: string, text: string): boolean {
  if (kind === "number") return /^\$?\d+$/.test(text);
  if (kind === "error") return text.toUpperCase() === "#REF!";
  return kind === "cell" || kind === "name" || kind === "ref" || kind === ")" || kind === "struct";
}

const BINARY_OPERATORS = new Set(["*", "/", "^", "&", "=", "<", ">", "<>", "<=", ">=", ":"]);
/** Operands that can take part in an intersection (a space between two references). */
const REFERENCE_KINDS = new Set<string>(["cell", "name", "struct", ")", "ref"]);

/** Tokens with "<>", "<=" and ">=" joined into one operator token. */
function joinedTokens(formula: string): FormulaToken[] {
  const raw = tokenizeFormula(formula);
  const out: FormulaToken[] = [];
  for (let i = 0; i < raw.length; i++) {
    const tok = raw[i];
    const next = raw[i + 1];
    if (tok.kind === "char" && next?.kind === "char" && ((tok.text === "<" && (next.text === ">" || next.text === "=")) || (tok.text === ">" && next.text === "="))) {
      out.push({ kind: "char", text: tok.text + next.text });
      i++;
    } else {
      out.push(tok);
    }
  }
  return out;
}

/**
 * Why formula text (without its "=") cannot be stored as a formula, or null.
 * A small grammar walk: operators need operands on both sides, parentheses,
 * braces and brackets must balance, a "," outside a function is refused, and
 * characters Excel has no meaning for are reported. Anything it cannot judge
 * (names, structured references, intersections, external references) is
 * trusted. Callers should not apply it to formulas read from the file.
 */
export function formulaProblem(formula: string): string | null {
  if (formula.length > MAX_FORMULA_CHARS) return "it is longer than Excel's limit of 8,192 characters";
  const tokens = joinedTokens(formula);
  type Frame = "func" | "paren" | "struct" | "brace";
  const stack: Frame[] = [];
  /** Each open function call, parallel to the "func" frames: its name and the arguments read so far. */
  interface Call {
    name: string;
    /** Arguments finished so far. */
    args: number;
    /** Tokens in the current argument, and the first of them. */
    solid: number;
    first: FormulaToken | null;
  }
  const calls: Call[] = [];
  const newCall = (name: string): Call => ({ name, args: 0, solid: 0, first: null });
  /** Where an array constant is: at its start, after a sign, after a value or after a separator. */
  let brace: "start" | "sign" | "value" | "sep" = "start";
  /** Text of the previous solid token. */
  let prevText = "";
  let expectOperand = true;
  let spaceBefore = false;
  /**
   * Role of the previous solid token: an operand kind ("cell", "name",
   * "number", "struct", "error", "text", ")" and "ref" for a finished range),
   * or "op", "open", "func", "," and "start".
   */
  let prev = "start";
  /** The function whose call the last ")" closed, if any. */
  let closedCall: string | null = null;
  /** Kind of the operand on the left of a pending ":". */
  let rangeLeft: string | null = null;
  let any = false;

  const nextSolid = (from: number): FormulaToken | undefined => {
    for (let j = from; j < tokens.length; j++) if (tokens[j].kind !== "space") return tokens[j];
    return undefined;
  };
  /** True for a LET or LAMBDA argument that declares a name: one plain name. */
  const isDeclaration = (call: Call) =>
    call.solid === 1 && call.first?.kind === "name" && !/^(?:TRUE|FALSE)$/i.test(call.first.text);
  /** Finish the current argument of the innermost call; LET and LAMBDA names are checked. */
  const endArgument = (call: Call, last: boolean): string | null => {
    const index = call.args++;
    const declares = !last && (call.name === "LAMBDA" || (call.name === "LET" && index % 2 === 0));
    const declaration = isDeclaration(call);
    call.solid = 0;
    call.first = null;
    return declares && !declaration ? `it has a ${call.name} argument that is not a name` : null;
  };
  /** Take an operand. `ref` says it can be one side of an intersection (a space between references). */
  const operand = (kind: string, ref: boolean): string | null => {
    if (!expectOperand) {
      const adjacentName = !spaceBefore && (prev === "name" || prev === "letter") && (kind === "name" || kind === "letter" || kind === "number");
      if (adjacentName) {
        prev = "name";
        return null;
      }
      if (!(spaceBefore && REFERENCE_KINDS.has(prev) && ref)) return "it has two values with no operator between them";
    }
    expectOperand = false;
    if (rangeLeft !== null) {
      if (kind === "text" || kind === "boolean" || (kind === "error" && !isRefError)) return "it has a range with an end that is not a reference";
      if ((rangeLeft === "number") !== (kind === "number")) return "it has a range whose ends do not match";
      rangeLeft = null;
      prev = "ref";
      return null;
    }
    prev = kind === "letter" ? "name" : kind;
    return null;
  };

  /** Whether the token being read is #REF!, which can end a range. */
  let isRefError = false;
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.kind === "space") {
      spaceBefore = true;
      continue;
    }
    any = true;
    const top = stack[stack.length - 1];
    let problem: string | null = null;
    isRefError = tok.kind === "error" && tok.text.toUpperCase() === "#REF!";

    if (top === "struct") {
      if (tok.text === "[") stack.push("struct");
      else if (tok.text === "]") {
        stack.pop();
        if (stack[stack.length - 1] !== "struct") prev = "struct";
      } else if (tok.kind === "char" && tok.text === '"') return "it has an unterminated string";
      spaceBefore = false;
      continue;
    }
    if (top === "brace") {
      // An array constant holds literals, each with an optional "-" before a number, between single "," or ";".
      const bad = "it has an array constant Excel cannot read";
      if (tok.text === "}") {
        if (brace !== "value") return bad;
        stack.pop();
        expectOperand = false;
        prev = "number";
        prevText = "}";
      } else if (tok.text === "," || tok.text === ";") {
        if (brace !== "value") return bad;
        brace = "sep";
      } else if (tok.text === "-") {
        if (brace !== "start" && brace !== "sep") return bad;
        brace = "sign";
      } else if (
        (tok.kind === "number" && tok.text[0] !== "$") ||
        ((tok.kind === "text" || tok.kind === "error" || /^(?:TRUE|FALSE)$/i.test(tok.text)) && brace !== "sign")
      ) {
        if (brace === "value") return bad;
        brace = "value";
      } else {
        return tok.text === '"' ? "it has an unterminated string" : bad;
      }
      spaceBefore = false;
      continue;
    }

    // Count the tokens of the current argument of the innermost call, for LET and LAMBDA.
    if (top === "func" && !(tok.kind === "char" && (tok.text === "," || tok.text === ";" || tok.text === ")"))) {
      const call = calls[calls.length - 1];
      if (call && call.solid++ === 0) call.first = tok;
    }

    const next = tokens[i + 1];
    switch (tok.kind) {
      case "cell":
        problem = operand("cell", true);
        break;
      case "name":
        problem = /^(?:TRUE|FALSE)$/i.test(tok.text) ? operand("boolean", false) : operand("name", true);
        break;
      case "number":
        // A row number is a reference when it starts or ends a row range, as in 1:1.
        problem = operand("number", nextSolid(i + 1)?.text === ":" || rangeLeft === "number");
        break;
      case "error":
        if (tok.text.toUpperCase() === "#REF!" && next && ["cell", "name", "number"].includes(next.kind)) {
          // #REF!A1: a reference into a sheet that was deleted.
          problem = operand("cell", true);
          i++;
        } else {
          problem = operand("error", false);
        }
        break;
      case "text":
        problem = operand("text", false);
        break;
      case "struct":
        if (expectOperand && next && (next.kind === "sheet" || next.text === "!")) {
          // [1]Sheet1!A1 or [1]!Name: a reference into another workbook; what follows is the operand.
          if (next.text === "!") i++;
        } else if (!expectOperand && !spaceBefore && (prev === "name" || prev === "struct")) {
          // Table[Column] continues the table name; A1[1] is not a table.
          // Excel opens Tbl1[@Qty] but refuses A1[1], so a cell-like name is refused before a plain [Column] only.
          if (prev === "name" && CELL_LIKE.test(prevText) && !/^\[[@#]/.test(tok.text)) {
            problem = "it has two values with no operator between them";
          }
          prev = "struct";
        } else {
          problem = operand("struct", true);
        }
        break;
      case "sheet": {
        // A sheet name must be followed directly by what it qualifies: Sheet1!A1, Sheet1!Name, Sheet1!2:3.
        if (!next || !["cell", "name", "number", "error"].includes(next.kind)) {
          problem = "it has a sheet name that is not followed by a reference";
        } else {
          problem =
            next.kind === "number"
              ? operand("number", true)
              : next.kind === "error"
                ? operand("error", false)
                : operand("cell", true);
          i++;
        }
        break;
      }
      case "func":
        if (!expectOperand && !(spaceBefore && REFERENCE_KINDS.has(prev))) {
          problem = "it has two values with no operator between them";
        } else {
          stack.push("func");
          calls.push(newCall(bareFunctionName(tok.text)));
          expectOperand = true;
          prev = "func";
          rangeLeft = null;
        }
        break;
      case "char": {
        const t = tok.text;
        if (t === '"') return "it has an unterminated string";
        if (t === "(") {
          const callsResult = !spaceBefore && prev === ")" && closedCall === "LAMBDA";
          if (!expectOperand && !callsResult && !(spaceBefore && REFERENCE_KINDS.has(prev))) {
            problem = "it has two values with no operator between them";
          } else if (callsResult) {
            // LAMBDA(x,x+1)(2): the LAMBDA is called right away.
            stack.push("func");
            calls.push(newCall(""));
            expectOperand = true;
            prev = "func";
          } else {
            stack.push("paren");
            expectOperand = true;
            prev = "open";
            rangeLeft = null;
          }
        } else if (t === ")") {
          if (top !== "func" && top !== "paren") return "it has an unmatched )";
          if (expectOperand && !(top === "func" && (prev === "func" || prev === ","))) {
            problem = prev === "open" ? "it has empty parentheses" : "it has an operator before )";
          } else {
            stack.pop();
            closedCall = null;
            if (top === "func") {
              const call = calls.pop()!;
              if (prev !== "func") problem = endArgument(call, true);
              if (!problem && call.name === "LET" && (call.args < 3 || call.args % 2 === 0)) {
                problem = "it has a LET without a name, a value and a calculation";
              } else if (!problem && call.name === "LAMBDA" && call.args === 0) {
                problem = "it has a LAMBDA with no calculation";
              }
              closedCall = call.name;
            }
            rangeLeft = null;
            expectOperand = false;
            prev = ")";
          }
        } else if (t === "," || t === ";") {
          if (top === "func") {
            if (expectOperand && prev !== "func" && prev !== ",") problem = "it ends an argument with an operator";
            else problem = endArgument(calls[calls.length - 1], false);
          } else if (top === "paren") {
            if (expectOperand) problem = "it has an operator before ,";
          } else {
            problem = `it has a ${t} outside a function`;
          }
          expectOperand = true;
          prev = ",";
        } else if (t === "{") {
          if (!expectOperand) problem = "it has two values with no operator between them";
          else if (rangeLeft !== null) problem = "it has a range with an end that is not a reference";
          else {
            stack.push("brace");
            brace = "start";
          }
        } else if (t === "}") {
          return "it has an unmatched }";
        } else if (t === "[") {
          if (!(expectOperand || (!spaceBefore && (prev === "name" || prev === "struct")))) {
            problem = "it has two values with no operator between them";
          } else {
            if (expectOperand) operand("struct", true);
            stack.push("struct");
          }
        } else if (t === "]") {
          return "it has an unmatched ]";
        } else if (t === "+" || t === "-") {
          if (!expectOperand) {
            expectOperand = true;
            prev = "op";
          }
        } else if (t === "@") {
          if (!expectOperand) problem = "it has an @ after a value";
        } else if (t === "%") {
          if (expectOperand) problem = "it has a % with no value before it";
        } else if (BINARY_OPERATORS.has(t)) {
          if (expectOperand) {
            problem = prev === "start" ? `it starts with the operator ${t}` : "it has two operators in a row";
          } else if (t === ":" && !rangeStart(prev, prevText)) {
            problem = "it has a range with an end that is not a reference";
          } else {
            if (t === ":") rangeLeft = prev === "number" ? "number" : "ref";
            expectOperand = true;
            prev = "op";
          }
        } else if (t === "#" && !expectOperand && !spaceBefore && (prev === "cell" || (prev === ")" && SPILL_CALLS.has(closedCall ?? "")))) {
          // A1# or OFFSET(...)#: the spill range of a reference, stored as _xlfn.ANCHORARRAY.
          // Excel refuses it after a call that returns an array instead of a reference, such as SEQUENCE(4)#.
        } else if (/^\p{L}$/u.test(t)) {
          problem = operand("letter", true);
        } else {
          problem = `it has an unexpected ${t === "#" ? "# (not an error value)" : t}`;
        }
        break;
      }
    }
    if (problem) return problem;
    spaceBefore = false;
    prevText = tokens[i].text;
  }
  if (!any) return "it is empty";
  if (stack.includes("brace")) return "it has unmatched braces";
  if (stack.includes("struct")) return "it has unmatched brackets";
  if (stack.length > 0) return "it has unmatched parentheses";
  if (expectOperand) return "it ends with an operator";
  return null;
}

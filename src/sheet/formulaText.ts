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
  "ACOT", "ACOTH", "AGGREGATE", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV", "BINOM.DIST",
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
  "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH", "SEQUENCE", "SHEET", "SHEETS", "SKEW.P", "SORTBY",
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
 */
const TOKEN_KINDS: [FormulaTokenKind, string][] = [
  ["text", String.raw`"(?:[^"]|"")*"`],
  ["struct", String.raw`\[[^[\]]*\]`],
  ["error", String.raw`#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|EXTERNAL!|PYTHON!)`],
  ["sheet", String.raw`'(?:[^']|'')*'!|[\p{L}_][\p{L}\p{N}_.]*!`],
  ["cell", String.raw`\$?[A-Za-z]{1,3}\$?\d+(?![\p{L}\p{N}_.(!\[])`],
  ["func", String.raw`\$?[\p{L}_\\][\p{L}\p{N}_.\\]*\(`],
  ["name", String.raw`\$?[\p{L}_\\][\p{L}\p{N}_.?\\]*`],
  ["number", String.raw`\$?\d+(?:\.\d*)?(?:[Ee][+-]?\d+)?|\.\d+(?:[Ee][+-]?\d+)?`],
  ["space", String.raw`\s+`],
  ["char", String.raw`[\s\S]`],
];
const FORMULA_TOKEN = new RegExp(TOKEN_KINDS.map(([, re]) => `(${re})`).join("|"), "giu");

export function tokenizeFormula(formula: string): FormulaToken[] {
  const out: FormulaToken[] = [];
  for (const m of formula.matchAll(FORMULA_TOKEN)) {
    let k = 1;
    while (m[k] === undefined) k++;
    out.push({ kind: TOKEN_KINDS[k - 1][0], text: m[0] });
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
  let braces = 0;
  return tokens
    .map((tok, i) => {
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
    })
    .join("");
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

// ------------------------------------------------------------ syntax check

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
  /** Name of each open function call, parallel to the "func" frames. */
  const calls: string[] = [];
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
      if ((rangeLeft === "number") !== (kind === "number")) return "it has a range whose ends do not match";
      rangeLeft = null;
      prev = "ref";
      return null;
    }
    prev = kind === "letter" ? "name" : kind;
    return null;
  };

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.kind === "space") {
      spaceBefore = true;
      continue;
    }
    any = true;
    const top = stack[stack.length - 1];
    let problem: string | null = null;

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
      if (tok.text === "}") {
        stack.pop();
        expectOperand = false;
        prev = "number";
      } else if (!(tok.kind === "number" || tok.kind === "text" || tok.kind === "error" || /^(?:,|;|-|\+)$/.test(tok.text) || /^(?:TRUE|FALSE)$/i.test(tok.text))) {
        return tok.text === '"' ? "it has an unterminated string" : "it has an array constant Excel cannot read";
      }
      spaceBefore = false;
      continue;
    }

    const next = tokens[i + 1];
    switch (tok.kind) {
      case "cell":
      case "name":
        problem = operand(tok.kind, true);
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
          // Table[Column] continues the table name.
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
          calls.push(bareFunctionName(tok.text));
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
            calls.push("");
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
            closedCall = top === "func" ? (calls.pop() ?? null) : null;
            rangeLeft = null;
            expectOperand = false;
            prev = ")";
          }
        } else if (t === "," || t === ";") {
          if (top === "func") {
            if (expectOperand && prev !== "func" && prev !== ",") problem = "it ends an argument with an operator";
          } else if (top === "paren") {
            if (expectOperand) problem = "it has an operator before ,";
          } else {
            problem = `it has a ${t} outside a function`;
          }
          expectOperand = true;
          prev = ",";
        } else if (t === "{") {
          if (!expectOperand) problem = "it has two values with no operator between them";
          else stack.push("brace");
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
          } else {
            if (t === ":") rangeLeft = prev === "number" ? "number" : "ref";
            expectOperand = true;
            prev = "op";
          }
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
  }
  if (!any) return "it is empty";
  if (stack.includes("brace")) return "it has unmatched braces";
  if (stack.includes("struct")) return "it has unmatched brackets";
  if (stack.length > 0) return "it has unmatched parentheses";
  if (expectOperand) return "it ends with an operator";
  return null;
}

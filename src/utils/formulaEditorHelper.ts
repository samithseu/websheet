import * as XLSX from "xlsx";
import {
  FORMULA_BY_NAME,
  FORMULA_CATALOG,
  resolveActiveParamIndex,
  type FormulaCatalogEntry,
} from "./formulaCatalog";

export type FormulaHighlightTokenKind =
  | "eq"
  | "fn"
  | "ref"
  | "string"
  | "number"
  | "bool"
  | "op"
  | "paren"
  | "comma"
  | "error"
  | "plain";

export interface FormulaHighlightToken {
  kind: FormulaHighlightTokenKind;
  text: string;
  start: number;
  end: number;
  refColorIndex?: number; // 0..5 for kind === "ref"
  parenMatch?: "matched" | "unmatched"; // for kind === "paren"
}

export interface FormulaReferenceHighlight {
  text: string;
  start: number;
  end: number;
  sheetName?: string;
  range: {
    sri: number;
    sci: number;
    eri: number;
    eci: number;
    isFullRow?: boolean;
    isFullCol?: boolean;
  };
  colorIndex: number; // 0..5
}

export interface FormulaHighlightResult {
  tokens: FormulaHighlightToken[];
  references: FormulaReferenceHighlight[];
}

export interface ActiveFormulaCall {
  entry: FormulaCatalogEntry;
  argIndex: number;
  activeParamIndex: number; // -1 if zero-arg or excess arg
  fnStart: number;
  openParenPos: number;
}

export interface FormulaAutocompleteContext {
  query: string;
  replaceStart: number;
  replaceEnd: number;
  matches: readonly FormulaCatalogEntry[];
}

const MAX_EXCEL_ROW = 1_048_575;
const MAX_EXCEL_COL = 16_383;
const REF_COLOR_COUNT = 6;
const MAX_AUTOCOMPLETE_MATCHES = 8;

const ERROR_LITERAL_RE = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|CIRC!)/i;
const SHEET_PREFIX_RE = /^(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!/;
const CELL_RANGE_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7}):\$?([A-Za-z]{1,3})\$?(\d{1,7})/;
const FULL_COL_RANGE_RE = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9_])/;
const FULL_ROW_RANGE_RE = /^\$?(\d{1,7}):\$?(\d{1,7})(?![0-9.])/;
const SINGLE_CELL_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?![A-Za-z0-9_:])/;
const IDENT_RE = /^[A-Za-z_][A-Za-z0-9_.]*/;
const NUMBER_RE = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/;
const TWO_CHAR_OP_RE = /^(?:<=|>=|<>)/;
const SINGLE_OP_CHARS = new Set(["+", "-", "*", "/", "^", "&", "=", "<", ">", "%"]);
const SHEET_PREFIX_ONLY_RE = /^(?:(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?/;
const FULL_COL_EXACT_RE = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})$/;
const FULL_ROW_EXACT_RE = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})$/;
const SINGLE_CELL_EXACT_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/;
const CELL_RANGE_EXACT_RE =
  /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}):(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/;

function decodeColStrict(rawCol: string): number | null {
  const clean = rawCol.replace(/\$/g, "").toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(clean)) return null;
  const col = XLSX.utils.decode_col(clean);
  return Number.isInteger(col) && col >= 0 && col <= MAX_EXCEL_COL ? col : null;
}

function decodeRowStrict(rawRow: string): number | null {
  const clean = rawRow.replace(/\$/g, "");
  if (!/^\d{1,7}$/.test(clean)) return null;
  const num = Number.parseInt(clean, 10);
  if (!Number.isFinite(num) || num < 1 || num > MAX_EXCEL_ROW + 1) return null;
  return num - 1;
}

interface ParsedRefMatch {
  length: number;
  sheetName?: string;
  range: FormulaReferenceHighlight["range"];
}

function tryMatchReference(slice: string): ParsedRefMatch | null {
  let offset = 0;
  let sheetName: string | undefined;

  const sheetMatch = SHEET_PREFIX_RE.exec(slice);
  if (sheetMatch) {
    sheetName = sheetMatch[1] ? sheetMatch[1].replace(/''/g, "'") : sheetMatch[2];
    offset = sheetMatch[0].length;
  }

  const body = slice.slice(offset);

  const cellRange = CELL_RANGE_RE.exec(body);
  if (cellRange) {
    const c1 = decodeColStrict(cellRange[1]);
    const r1 = decodeRowStrict(cellRange[2]);
    const c2 = decodeColStrict(cellRange[3]);
    const r2 = decodeRowStrict(cellRange[4]);
    if (c1 !== null && r1 !== null && c2 !== null && r2 !== null) {
      return {
        length: offset + cellRange[0].length,
        ...(sheetName !== undefined ? { sheetName } : {}),
        range: {
          sri: Math.min(r1, r2),
          sci: Math.min(c1, c2),
          eri: Math.max(r1, r2),
          eci: Math.max(c1, c2),
        },
      };
    }
  }

  const colRange = FULL_COL_RANGE_RE.exec(body);
  if (colRange) {
    const c1 = decodeColStrict(colRange[1]);
    const c2 = decodeColStrict(colRange[2]);
    if (c1 !== null && c2 !== null) {
      return {
        length: offset + colRange[0].length,
        ...(sheetName !== undefined ? { sheetName } : {}),
        range: {
          sri: 0,
          sci: Math.min(c1, c2),
          eri: MAX_EXCEL_ROW,
          eci: Math.max(c1, c2),
          isFullCol: true,
        },
      };
    }
  }

  const rowRange = FULL_ROW_RANGE_RE.exec(body);
  if (rowRange) {
    const r1 = decodeRowStrict(rowRange[1]);
    const r2 = decodeRowStrict(rowRange[2]);
    if (r1 !== null && r2 !== null) {
      return {
        length: offset + rowRange[0].length,
        ...(sheetName !== undefined ? { sheetName } : {}),
        range: {
          sri: Math.min(r1, r2),
          sci: 0,
          eri: Math.max(r1, r2),
          eci: MAX_EXCEL_COL,
          isFullRow: true,
        },
      };
    }
  }

  const singleCell = SINGLE_CELL_RE.exec(body);
  if (singleCell) {
    // Do not treat identifiers immediately followed by "(" as cell refs
    let after = offset + singleCell[0].length;
    while (after < slice.length && /\s/.test(slice[after])) after++;
    if (slice[after] === "(") return null;

    const c = decodeColStrict(singleCell[1]);
    const r = decodeRowStrict(singleCell[2]);
    if (c !== null && r !== null) {
      return {
        length: offset + singleCell[0].length,
        ...(sheetName !== undefined ? { sheetName } : {}),
        range: { sri: r, sci: c, eri: r, eci: c },
      };
    }
  }

  return null;
}

export function tokenizeFormulaForHighlight(
  formula: string,
  caretPos?: number,
): FormulaHighlightResult {
  if (!formula.startsWith("=")) {
    return {
      tokens:
        formula.length > 0 ? [{ kind: "plain", text: formula, start: 0, end: formula.length }] : [],
      references: [],
    };
  }

  const tokens: FormulaHighlightToken[] = [{ kind: "eq", text: "=", start: 0, end: 1 }];
  const references: FormulaReferenceHighlight[] = [];
  const colorByKey = new Map<string, number>();
  let nextColorIdx = 0;

  let i = 1;
  const len = formula.length;

  while (i < len) {
    const ch = formula[i];

    // Preserve whitespace losslessly
    if (/\s/.test(ch)) {
      let end = i + 1;
      while (end < len && /\s/.test(formula[end])) end++;
      tokens.push({ kind: "plain", text: formula.slice(i, end), start: i, end });
      i = end;
      continue;
    }

    // Double-quoted string literal (Excel escapes quotes by doubling: "")
    if (ch === '"') {
      let end = i + 1;
      while (end < len) {
        if (formula[end] === '"') {
          if (formula[end + 1] === '"') {
            end += 2;
            continue;
          }
          end++;
          break;
        }
        end++;
      }
      tokens.push({ kind: "string", text: formula.slice(i, end), start: i, end });
      i = end;
      continue;
    }

    const slice = formula.slice(i);

    // Error literal
    const errMatch = ERROR_LITERAL_RE.exec(slice);
    if (errMatch) {
      const end = i + errMatch[0].length;
      tokens.push({ kind: "error", text: errMatch[0], start: i, end });
      i = end;
      continue;
    }

    // Cell / range / full-row / full-col reference (including cross-sheet)
    const refMatch = tryMatchReference(slice);
    if (refMatch) {
      const end = i + refMatch.length;
      const text = formula.slice(i, end);
      const r = refMatch.range;
      const key = `${(refMatch.sheetName ?? "").toUpperCase()}!${r.sri}:${r.sci}:${r.eri}:${r.eci}:${r.isFullRow ? 1 : 0}:${r.isFullCol ? 1 : 0}`;
      let colorIndex = colorByKey.get(key);
      if (colorIndex === undefined) {
        colorIndex = nextColorIdx++ % REF_COLOR_COUNT;
        colorByKey.set(key, colorIndex);
      }
      tokens.push({ kind: "ref", text, start: i, end, refColorIndex: colorIndex });
      references.push({
        text,
        start: i,
        end,
        ...(refMatch.sheetName !== undefined ? { sheetName: refMatch.sheetName } : {}),
        range: r,
        colorIndex,
      });
      i = end;
      continue;
    }

    // Function name or identifier or boolean literal (fn precedes bool so TRUE() is "fn")
    const identMatch = IDENT_RE.exec(slice);
    if (identMatch) {
      const text = identMatch[0];
      const end = i + text.length;
      let lookahead = end;
      while (lookahead < len && /\s/.test(formula[lookahead])) lookahead++;
      const upper = text.toUpperCase();
      if (formula[lookahead] === "(") {
        tokens.push({ kind: "fn", text, start: i, end });
      } else if (upper === "TRUE" || upper === "FALSE") {
        tokens.push({ kind: "bool", text, start: i, end });
      } else {
        tokens.push({ kind: "plain", text, start: i, end });
      }
      i = end;
      continue;
    }

    // Numeric literal
    const numMatch = NUMBER_RE.exec(slice);
    if (numMatch) {
      const end = i + numMatch[0].length;
      tokens.push({ kind: "number", text: numMatch[0], start: i, end });
      i = end;
      continue;
    }

    // Parentheses
    if (ch === "(" || ch === ")") {
      tokens.push({ kind: "paren", text: ch, start: i, end: i + 1 });
      i++;
      continue;
    }

    // Comma
    if (ch === ",") {
      tokens.push({ kind: "comma", text: ",", start: i, end: i + 1 });
      i++;
      continue;
    }

    // Multi-char operators
    const twoOp = TWO_CHAR_OP_RE.exec(slice);
    if (twoOp) {
      const end = i + twoOp[0].length;
      tokens.push({ kind: "op", text: twoOp[0], start: i, end });
      i = end;
      continue;
    }

    // Single-char operators & colon
    if (SINGLE_OP_CHARS.has(ch) || ch === ":") {
      tokens.push({ kind: "op", text: ch, start: i, end: i + 1 });
      i++;
      continue;
    }

    // Fallback: emit single char losslessly
    tokens.push({ kind: "plain", text: ch, start: i, end: i + 1 });
    i++;
  }

  // Match parentheses and mark unmatched / caret-adjacent matched pair
  const stack: Array<{ tokenIdx: number; start: number }> = [];
  const pairs: Array<{ openIdx: number; closeIdx: number; openStart: number; closeEnd: number }> =
    [];

  for (let idx = 0; idx < tokens.length; idx++) {
    const tok = tokens[idx];
    if (tok.kind !== "paren") continue;
    if (tok.text === "(") {
      stack.push({ tokenIdx: idx, start: tok.start });
    } else if (tok.text === ")") {
      const open = stack.pop();
      if (!open) {
        tok.parenMatch = "unmatched";
      } else {
        pairs.push({
          openIdx: open.tokenIdx,
          closeIdx: idx,
          openStart: open.start,
          closeEnd: tok.end,
        });
      }
    }
  }
  for (const unmatched of stack) {
    tokens[unmatched.tokenIdx].parenMatch = "unmatched";
  }

  if (caretPos !== undefined) {
    // Prefer paren immediately before caret, else immediately after caret
    let matchedPair: (typeof pairs)[number] | null = null;
    for (const pair of pairs) {
      if (pair.openStart + 1 === caretPos || pair.closeEnd === caretPos) {
        matchedPair = pair;
        break;
      }
    }
    if (!matchedPair) {
      for (const pair of pairs) {
        if (pair.openStart === caretPos || pair.closeEnd - 1 === caretPos) {
          matchedPair = pair;
          break;
        }
      }
    }
    if (matchedPair) {
      tokens[matchedPair.openIdx].parenMatch = "matched";
      tokens[matchedPair.closeIdx].parenMatch = "matched";
    }
  }

  return { tokens, references };
}

export function getActiveFormulaCall(formula: string, caretPos: number): ActiveFormulaCall | null {
  if (!formula.startsWith("=") || caretPos <= 1) return null;
  const { tokens } = tokenizeFormulaForHighlight(formula);
  const stack: Array<{
    name: string | null;
    argIndex: number;
    fnStart: number;
    openParenPos: number;
  }> = [];

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.start >= caretPos) break;
    // If caret is inside a string literal, stop without popping or incrementing
    if (tok.kind === "string" && tok.end > caretPos) break;

    if (tok.kind === "paren" && tok.text === "(" && tok.end <= caretPos) {
      let prevIdx = i - 1;
      while (
        prevIdx >= 0 &&
        tokens[prevIdx].kind === "plain" &&
        /^\s+$/.test(tokens[prevIdx].text)
      ) {
        prevIdx--;
      }
      const prev = prevIdx >= 0 ? tokens[prevIdx] : null;
      if (prev && prev.kind === "fn") {
        stack.push({
          name: prev.text.toUpperCase(),
          argIndex: 0,
          fnStart: prev.start,
          openParenPos: tok.start,
        });
      } else {
        stack.push({ name: null, argIndex: 0, fnStart: -1, openParenPos: tok.start });
      }
    } else if (tok.kind === "comma" && tok.end <= caretPos) {
      if (stack.length > 0) {
        stack[stack.length - 1].argIndex++;
      }
    } else if (tok.kind === "paren" && tok.text === ")" && tok.end <= caretPos) {
      stack.pop();
    }
  }

  for (let i = stack.length - 1; i >= 0; i--) {
    const frame = stack[i];
    if (frame.name === null) continue;
    const entry = FORMULA_BY_NAME.get(frame.name);
    if (!entry) continue;
    return {
      entry,
      argIndex: frame.argIndex,
      activeParamIndex: resolveActiveParamIndex(entry, frame.argIndex),
      fnStart: frame.fnStart,
      openParenPos: frame.openParenPos,
    };
  }
  return null;
}

function isCaretInsideString(tokens: readonly FormulaHighlightToken[], caretPos: number): boolean {
  for (const tok of tokens) {
    if (tok.kind === "string" && caretPos > tok.start && caretPos <= tok.end) {
      // If string is closed and caret sits right after closing quote, we are outside
      if (tok.end - tok.start >= 2 && tok.text.endsWith('"') && caretPos === tok.end) {
        return false;
      }
      return true;
    }
  }
  return false;
}

export function getFormulaAutocompleteContext(
  formula: string,
  caretPos: number,
): FormulaAutocompleteContext | null {
  if (!formula.startsWith("=") || caretPos <= 1) return null;
  const clampedCaret = Math.min(caretPos, formula.length);
  const { tokens } = tokenizeFormulaForHighlight(formula);
  if (isCaretInsideString(tokens, clampedCaret)) return null;

  let replaceStart = clampedCaret;
  while (replaceStart > 1 && /[A-Za-z_.]/.test(formula[replaceStart - 1])) {
    replaceStart--;
  }
  if (replaceStart === clampedCaret) return null;

  // Reject sheet refs, range endpoints, absolute refs, or identifiers after digits
  if (replaceStart > 0 && /[!:$0-9]/.test(formula[replaceStart - 1])) {
    return null;
  }

  // Reject if already followed by "("
  let lookahead = clampedCaret;
  while (lookahead < formula.length && /\s/.test(formula[lookahead])) lookahead++;
  if (formula[lookahead] === "(") return null;

  const query = formula.slice(replaceStart, clampedCaret);
  const upper = query.toUpperCase();
  const prefixMatches: FormulaCatalogEntry[] = [];
  const containsMatches: FormulaCatalogEntry[] = [];

  for (const entry of FORMULA_CATALOG) {
    const nameUpper = entry.name.toUpperCase();
    if (nameUpper.startsWith(upper)) {
      prefixMatches.push(entry);
    } else if (nameUpper.includes(upper)) {
      containsMatches.push(entry);
    }
  }

  const matches = prefixMatches.concat(containsMatches).slice(0, MAX_AUTOCOMPLETE_MATCHES);
  if (matches.length === 0) return null;

  return {
    query,
    replaceStart,
    replaceEnd: clampedCaret,
    matches,
  };
}

export function isCaretAwaitingFormulaOperand(formula: string, caretPos: number): boolean {
  if (!formula.startsWith("=")) return false;
  const before = formula.slice(0, Math.max(0, caretPos)).trimEnd();
  if (before === "=") return true;
  const last = before[before.length - 1];
  return (
    last === "(" ||
    last === "," ||
    last === "+" ||
    last === "-" ||
    last === "*" ||
    last === "/" ||
    last === "^" ||
    last === "&" ||
    last === "=" ||
    last === "<" ||
    last === ">"
  );
}

export function findRefTokenAtCaret(
  formula: string,
  caretPos: number,
): { start: number; end: number; text: string } | null {
  if (!formula.startsWith("=")) return null;
  const { tokens } = tokenizeFormulaForHighlight(formula);
  for (const tok of tokens) {
    if (tok.kind !== "ref") continue;
    if (caretPos >= tok.start && caretPos <= tok.end) {
      return { start: tok.start, end: tok.end, text: tok.text };
    }
  }
  return null;
}

function nextAbsoluteMode(absCol: boolean, absRow: boolean): [boolean, boolean] {
  // Cycle: A1 (F,F) -> $A$1 (T,T) -> A$1 (F,T) -> $A1 (T,F) -> A1 (F,F)
  if (!absCol && !absRow) return [true, true];
  if (absCol && absRow) return [false, true];
  if (!absCol && absRow) return [true, false];
  return [false, false];
}

export function cycleReferenceAbsoluteMode(refText: string): string {
  const prefixMatch = SHEET_PREFIX_ONLY_RE.exec(refText);
  const prefix = prefixMatch ? prefixMatch[0] : "";
  const body = refText.slice(prefix.length);

  const rangeMatch = CELL_RANGE_EXACT_RE.exec(body);
  if (rangeMatch) {
    const [absC, absR] = nextAbsoluteMode(rangeMatch[1] === "$", rangeMatch[3] === "$");
    const cPrefix = absC ? "$" : "";
    const rPrefix = absR ? "$" : "";
    return `${prefix}${cPrefix}${rangeMatch[2]}${rPrefix}${rangeMatch[4]}:${cPrefix}${rangeMatch[6]}${rPrefix}${rangeMatch[8]}`;
  }

  const colMatch = FULL_COL_EXACT_RE.exec(body);
  if (colMatch) {
    const abs = colMatch[1] === "$" || colMatch[3] === "$";
    const flag = abs ? "" : "$";
    return `${prefix}${flag}${colMatch[2]}:${flag}${colMatch[4]}`;
  }

  const rowMatch = FULL_ROW_EXACT_RE.exec(body);
  if (rowMatch) {
    const abs = rowMatch[1] === "$" || rowMatch[3] === "$";
    const flag = abs ? "" : "$";
    return `${prefix}${flag}${rowMatch[2]}:${flag}${rowMatch[4]}`;
  }

  const cellMatch = SINGLE_CELL_EXACT_RE.exec(body);
  if (cellMatch) {
    const [absC, absR] = nextAbsoluteMode(cellMatch[1] === "$", cellMatch[3] === "$");
    return `${prefix}${absC ? "$" : ""}${cellMatch[2]}${absR ? "$" : ""}${cellMatch[4]}`;
  }

  return refText;
}

export function replaceFormulaRangeAtCaret(
  formula: string,
  replaceStart: number,
  replaceEnd: number,
  refText: string,
): { text: string; caretPos: number; tokenStart: number; tokenEnd: number } {
  const safeStart = Math.max(0, Math.min(replaceStart, formula.length));
  const safeEnd = Math.max(safeStart, Math.min(replaceEnd, formula.length));
  const text = `${formula.slice(0, safeStart)}${refText}${formula.slice(safeEnd)}`;
  const tokenEnd = safeStart + refText.length;
  return {
    text,
    caretPos: tokenEnd,
    tokenStart: safeStart,
    tokenEnd,
  };
}

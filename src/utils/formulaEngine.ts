import * as XLSX from "xlsx";
import {
  getXSpreadsheetHooks,
  type XSpreadsheetCell,
  type XSpreadsheetData,
  type XSpreadsheetDataProxy,
} from "../types/spreadsheet";
import { FORMULA_CATALOG } from "./formulaCatalog";

export type FormulaErrorCode =
  | "#DIV/0!"
  | "#VALUE!"
  | "#REF!"
  | "#NAME?"
  | "#N/A"
  | "#NUM!"
  | "#CIRC!";

export type FormulaError = { error: FormulaErrorCode };
export type FormulaScalar = number | string | boolean | null | FormulaError;

export interface FormulaSheetSource {
  name: string;
  getCell: (row: number, col: number) => XSpreadsheetCell | undefined;
  getRowMap?: () => Record<string, { cells?: Record<string, XSpreadsheetCell> }> | undefined;
}

export const SUPPORTED_FORMULA_NAMES: ReadonlySet<string> = new Set(
  FORMULA_CATALOG.map((f) => f.name.toUpperCase()),
);

function isFormulaError(val: unknown): val is FormulaError {
  return (
    typeof val === "object" &&
    val !== null &&
    "error" in val &&
    typeof (val as FormulaError).error === "string"
  );
}

function errVal(code: FormulaErrorCode): FormulaError {
  return { error: code };
}

// ============================================================================
// AST & Tokenizer
// ============================================================================

type TokenType =
  | "number"
  | "string"
  | "bool"
  | "ident"
  | "ref"
  | "op"
  | "lparen"
  | "rparen"
  | "comma"
  | "colon"
  | "eof";

interface Token {
  type: TokenType;
  value: string;
}

type AstNode =
  | { kind: "num"; value: number }
  | { kind: "str"; value: string }
  | { kind: "bool"; value: boolean }
  | { kind: "err"; code: FormulaErrorCode }
  | { kind: "cell"; sheet?: string; row: number; col: number }
  | {
      kind: "range";
      sheet?: string;
      sri: number;
      sci: number;
      eri: number;
      eci: number;
      fullCol?: boolean;
      fullRow?: boolean;
    }
  | { kind: "unary"; op: "+" | "-" | "%"; expr: AstNode }
  | { kind: "binary"; op: string; left: AstNode; right: AstNode }
  | { kind: "call"; name: string; args: AstNode[] };

interface AstCacheEntry {
  node: AstNode;
  isVolatile: boolean;
}

const AST_CACHE_LIMIT = 2000;
const PACKED_COL_STRIDE = 16384;
const astCache = new Map<string, AstCacheEntry>();

export function clearFormulaAstCache(): void {
  astCache.clear();
}

function unquoteSheetName(raw: string): string {
  if (raw.startsWith("'") && raw.endsWith("'")) {
    return raw.slice(1, -1).replace(/''/g, "'");
  }
  return raw;
}

const MAX_EXCEL_ROW = 1_048_575;
const MAX_EXCEL_COL = 16_383;

function parseCellRefParts(ref: string): { row: number; col: number } | null {
  const cleaned = ref.replace(/\$/g, "").toUpperCase();
  const m = /^([A-Z]{1,3})(\d{1,7})$/.exec(cleaned);
  if (!m) return null;
  try {
    const decoded = XLSX.utils.decode_cell(cleaned);
    if (decoded.r < 0 || decoded.c < 0 || decoded.r > MAX_EXCEL_ROW || decoded.c > MAX_EXCEL_COL) {
      return null;
    }
    return { row: decoded.r, col: decoded.c };
  } catch {
    return null;
  }
}

function parseColRefPart(ref: string): number | null {
  const cleaned = ref.replace(/\$/g, "");
  if (!/^[A-Za-z]{1,3}$/.test(cleaned)) return null;
  const col = XLSX.utils.decode_col(cleaned.toUpperCase());
  return Number.isInteger(col) && col >= 0 && col <= MAX_EXCEL_COL ? col : null;
}

function parseRowRefPart(ref: string): number | null {
  const cleaned = ref.replace(/\$/g, "");
  if (!/^\d{1,7}$/.test(cleaned)) return null;
  const rowNum = Number.parseInt(cleaned, 10);
  if (!Number.isFinite(rowNum) || rowNum < 1 || rowNum > MAX_EXCEL_ROW + 1) return null;
  return rowNum - 1;
}

function makeRangeNodeFromPair(aStr: string, bStr: string, sheet?: string): RangeAstNode | null {
  const a = parseCellRefParts(aStr);
  const b = parseCellRefParts(bStr);
  if (a && b) {
    return {
      kind: "range",
      ...(sheet !== undefined ? { sheet } : {}),
      sri: Math.min(a.row, b.row),
      sci: Math.min(a.col, b.col),
      eri: Math.max(a.row, b.row),
      eci: Math.max(a.col, b.col),
    };
  }
  const colA = parseColRefPart(aStr);
  const colB = parseColRefPart(bStr);
  if (colA !== null && colB !== null) {
    return {
      kind: "range",
      ...(sheet !== undefined ? { sheet } : {}),
      sri: 0,
      sci: Math.min(colA, colB),
      eri: MAX_EXCEL_ROW,
      eci: Math.max(colA, colB),
      fullCol: true,
    };
  }
  const rowA = parseRowRefPart(aStr);
  const rowB = parseRowRefPart(bStr);
  if (rowA !== null && rowB !== null) {
    return {
      kind: "range",
      ...(sheet !== undefined ? { sheet } : {}),
      sri: Math.min(rowA, rowB),
      sci: 0,
      eri: Math.max(rowA, rowB),
      eci: MAX_EXCEL_COL,
      fullRow: true,
    };
  }
  return null;
}

function tokenize(input: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const len = input.length;

  while (i < len) {
    const ch = input[i];
    if (ch === " " || ch === "\t" || ch === "\r" || ch === "\n") {
      i++;
      continue;
    }

    // String literal
    if (ch === '"') {
      let str = "";
      i++;
      while (i < len) {
        if (input[i] === '"') {
          if (i + 1 < len && input[i + 1] === '"') {
            str += '"';
            i += 2;
          } else {
            i++;
            break;
          }
        } else {
          str += input[i++];
        }
      }
      tokens.push({ type: "string", value: str });
      continue;
    }

    // Quoted sheet reference: 'My Sheet'!A1
    if (ch === "'") {
      let raw = "'";
      i++;
      while (i < len) {
        if (input[i] === "'") {
          if (i + 1 < len && input[i + 1] === "'") {
            raw += "''";
            i += 2;
          } else {
            raw += "'";
            i++;
            break;
          }
        } else {
          raw += input[i++];
        }
      }
      if (input[i] === "!") {
        raw += input[i++];
        const start = i;
        while (i < len && /[A-Za-z0-9_$:]/.test(input[i])) i++;
        raw += input.slice(start, i);
        tokens.push({ type: "ref", value: raw });
        continue;
      }
      tokens.push({ type: "ident", value: raw });
      continue;
    }

    // Number literal
    if (/[0-9]/.test(ch) || (ch === "." && i + 1 < len && /[0-9]/.test(input[i + 1]))) {
      const start = i;
      while (i < len && /[0-9.]/.test(input[i])) i++;
      if (i < len && (input[i] === "e" || input[i] === "E")) {
        i++;
        if (i < len && (input[i] === "+" || input[i] === "-")) i++;
        while (i < len && /[0-9]/.test(input[i])) i++;
      }
      tokens.push({ type: "number", value: input.slice(start, i) });
      continue;
    }

    // Multi-char operators
    if (i + 1 < len) {
      const two = input.slice(i, i + 2);
      if (two === "<>" || two === "<=" || two === ">=") {
        tokens.push({ type: "op", value: two });
        i += 2;
        continue;
      }
    }

    // Single-char punctuation / operators
    if (ch === "(") {
      tokens.push({ type: "lparen", value: ch });
      i++;
      continue;
    }
    if (ch === ")") {
      tokens.push({ type: "rparen", value: ch });
      i++;
      continue;
    }
    if (ch === ",") {
      tokens.push({ type: "comma", value: ch });
      i++;
      continue;
    }
    if (ch === ":") {
      tokens.push({ type: "colon", value: ch });
      i++;
      continue;
    }
    if ("+-*/^&=<>%".includes(ch)) {
      tokens.push({ type: "op", value: ch });
      i++;
      continue;
    }

    // Identifiers, cell refs, sheet refs, errors
    if (/[A-Za-z_$#]/.test(ch)) {
      const start = i;
      while (i < len && /[A-Za-z0-9_.$#]/.test(input[i])) i++;
      if (input[i] === "!") {
        i++;
        while (i < len && /[A-Za-z0-9_$]/.test(input[i])) i++;
        tokens.push({ type: "ref", value: input.slice(start, i) });
        continue;
      }
      const word = input.slice(start, i);
      const upper = word.toUpperCase();
      if (upper === "TRUE" || upper === "FALSE") {
        tokens.push({ type: "bool", value: upper });
      } else {
        tokens.push({ type: "ident", value: word });
      }
      continue;
    }

    i++;
  }

  tokens.push({ type: "eof", value: "" });
  return tokens;
}

class Parser {
  private pos = 0;
  private tokens: Token[];
  constructor(tokens: Token[]) {
    this.tokens = tokens;
  }

  private peek(): Token {
    return this.tokens[this.pos] ?? { type: "eof", value: "" };
  }

  private next(): Token {
    return this.tokens[this.pos++] ?? { type: "eof", value: "" };
  }

  parse(): AstNode {
    const node = this.parseComparison();
    return node;
  }

  private parseComparison(): AstNode {
    let left = this.parseConcat();
    while (
      this.peek().type === "op" &&
      ["=", "<>", "<", "<=", ">", ">="].includes(this.peek().value)
    ) {
      const op = this.next().value;
      const right = this.parseConcat();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parseConcat(): AstNode {
    let left = this.parseAdditive();
    while (this.peek().type === "op" && this.peek().value === "&") {
      this.next();
      const right = this.parseAdditive();
      left = { kind: "binary", op: "&", left, right };
    }
    return left;
  }

  private parseAdditive(): AstNode {
    let left = this.parseMultiplicative();
    while (this.peek().type === "op" && (this.peek().value === "+" || this.peek().value === "-")) {
      const op = this.next().value;
      const right = this.parseMultiplicative();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parseMultiplicative(): AstNode {
    let left = this.parsePower();
    while (this.peek().type === "op" && (this.peek().value === "*" || this.peek().value === "/")) {
      const op = this.next().value;
      const right = this.parsePower();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parsePower(): AstNode {
    let left = this.parseUnary();
    while (this.peek().type === "op" && this.peek().value === "^") {
      this.next();
      const right = this.parseUnary();
      left = { kind: "binary", op: "^", left, right };
    }
    return left;
  }

  private parseUnary(): AstNode {
    const tok = this.peek();
    if (tok.type === "op" && (tok.value === "+" || tok.value === "-")) {
      this.next();
      return { kind: "unary", op: tok.value, expr: this.parseUnary() };
    }
    let node = this.parsePrimary();
    while (this.peek().type === "op" && this.peek().value === "%") {
      this.next();
      node = { kind: "unary", op: "%", expr: node };
    }
    return node;
  }

  private parsePrimary(): AstNode {
    const tok = this.next();

    if (tok.type === "number") {
      if (this.peek().type === "colon") {
        this.next();
        const endTok = this.next();
        const range = makeRangeNodeFromPair(tok.value, endTok.value);
        return range ?? { kind: "err", code: "#REF!" };
      }
      return { kind: "num", value: Number(tok.value) };
    }
    if (tok.type === "string") {
      return { kind: "str", value: tok.value };
    }
    if (tok.type === "bool") {
      if (this.peek().type === "lparen") {
        // TRUE() or FALSE()
        this.next();
        if (this.peek().type === "rparen") this.next();
        return { kind: "call", name: tok.value, args: [] };
      }
      return { kind: "bool", value: tok.value === "TRUE" };
    }
    if (tok.type === "lparen") {
      const inner = this.parseComparison();
      if (this.peek().type === "rparen") this.next();
      return inner;
    }

    if (tok.type === "ref") {
      const bang = tok.value.lastIndexOf("!");
      const sheetName = unquoteSheetName(tok.value.slice(0, bang));
      const rest = tok.value.slice(bang + 1);
      if (rest.includes(":")) {
        const [aStr, bStr] = rest.split(":");
        const range = makeRangeNodeFromPair(aStr, bStr, sheetName);
        return range ?? { kind: "err", code: "#REF!" };
      }
      if (this.peek().type === "colon") {
        this.next();
        const endTok = this.next();
        const endRefStr = endTok.value.includes("!")
          ? (endTok.value.split("!").pop() ?? "")
          : endTok.value;
        const range = makeRangeNodeFromPair(rest, endRefStr, sheetName);
        return range ?? { kind: "err", code: "#REF!" };
      }
      const startRef = parseCellRefParts(rest);
      if (!startRef) return { kind: "err", code: "#REF!" };
      return { kind: "cell", sheet: sheetName, row: startRef.row, col: startRef.col };
    }

    if (tok.type === "ident") {
      const upper = tok.value.toUpperCase();
      if (
        upper === "#DIV/0!" ||
        upper === "#VALUE!" ||
        upper === "#REF!" ||
        upper === "#NAME?" ||
        upper === "#N/A" ||
        upper === "#NUM!" ||
        upper === "#CIRC!"
      ) {
        return { kind: "err", code: upper };
      }

      if (this.peek().type === "lparen") {
        this.next();
        const args: AstNode[] = [];
        if (this.peek().type !== "rparen" && this.peek().type !== "eof") {
          args.push(this.parseComparison());
          while (this.peek().type === "comma") {
            this.next();
            if (this.peek().type === "rparen") {
              args.push({ kind: "str", value: "" });
              break;
            }
            args.push(this.parseComparison());
          }
        }
        if (this.peek().type === "rparen") this.next();
        return { kind: "call", name: upper, args };
      }

      if (this.peek().type === "colon") {
        this.next();
        const endTok = this.next();
        const range = makeRangeNodeFromPair(tok.value, endTok.value);
        return range ?? { kind: "err", code: "#REF!" };
      }

      const cellRef = parseCellRefParts(tok.value);
      if (cellRef) {
        return { kind: "cell", row: cellRef.row, col: cellRef.col };
      }

      return { kind: "err", code: "#NAME?" };
    }

    return { kind: "err", code: "#VALUE!" };
  }
}

function isAstVolatile(node: AstNode): boolean {
  switch (node.kind) {
    case "call":
      return node.name === "TODAY" || node.name === "NOW" || node.args.some(isAstVolatile);
    case "unary":
      return isAstVolatile(node.expr);
    case "binary":
      return isAstVolatile(node.left) || isAstVolatile(node.right);
    default:
      return false;
  }
}

function getAstEntry(formula: string): AstCacheEntry {
  const cached = astCache.get(formula);
  if (cached) {
    if (astCache.size >= AST_CACHE_LIMIT) {
      astCache.delete(formula);
      astCache.set(formula, cached);
    }
    return cached;
  }
  const node = new Parser(tokenize(formula)).parse();
  const entry: AstCacheEntry = { node, isVolatile: isAstVolatile(node) };
  astCache.set(formula, entry);
  if (astCache.size > AST_CACHE_LIMIT) {
    const oldest = astCache.keys().next().value;
    if (oldest !== undefined) astCache.delete(oldest);
  }
  return entry;
}

// ============================================================================
// Sheet Source Adapter (Zero-Copy for DataProxy[] or XSpreadsheetData)
// ============================================================================

type SparseRowMap = Record<string, { cells?: Record<string, XSpreadsheetCell> }>;

function isDataProxy(item: unknown): item is XSpreadsheetDataProxy {
  return (
    typeof item === "object" &&
    item !== null &&
    "rows" in item &&
    typeof (item as XSpreadsheetDataProxy).getCell === "function" &&
    typeof (item as XSpreadsheetDataProxy).getData === "function"
  );
}

function adaptDataProxies(proxies: ReadonlyArray<XSpreadsheetDataProxy>): FormulaSheetSource[] {
  return proxies.map((p) => ({
    name: p.name,
    getCell: (row: number, col: number) => p.getCell(row, col),
    getRowMap: () => p.rows?._ as unknown as SparseRowMap | undefined,
  }));
}

export function adaptSheetsToFormulaSources(
  sheets:
    | XSpreadsheetData
    | ReadonlyArray<FormulaSheetSource>
    | ReadonlyArray<XSpreadsheetDataProxy>,
): ReadonlyArray<FormulaSheetSource> {
  if (sheets.length === 0) return [];
  const first = sheets[0];
  if (isDataProxy(first)) {
    return adaptDataProxies(sheets as ReadonlyArray<XSpreadsheetDataProxy>);
  }
  if (typeof (first as FormulaSheetSource).getCell === "function") {
    return sheets as ReadonlyArray<FormulaSheetSource>;
  }
  return (sheets as XSpreadsheetData).map((sheet) => ({
    name: sheet.name,
    getCell: (row: number, col: number) => sheet.rows?.[row]?.cells?.[col],
    getRowMap: () => sheet.rows as unknown as SparseRowMap | undefined,
  }));
}

// ============================================================================
// Value Coercion & Criteria Matching
// ============================================================================

function toNumber(val: FormulaScalar): number | FormulaError {
  if (isFormulaError(val)) return val;
  if (val === null || val === "") return 0;
  if (typeof val === "number") return Number.isFinite(val) ? val : errVal("#NUM!");
  if (typeof val === "boolean") return val ? 1 : 0;
  const trimmed = val.trim();
  if (trimmed === "") return 0;
  if (trimmed.endsWith("%")) {
    const p = Number(trimmed.slice(0, -1));
    return Number.isFinite(p) ? p / 100 : errVal("#VALUE!");
  }
  const n = Number(trimmed);
  return Number.isFinite(n) ? n : errVal("#VALUE!");
}

function toStringValue(val: FormulaScalar): string {
  if (isFormulaError(val)) return val.error;
  if (val === null) return "";
  if (typeof val === "boolean") return val ? "TRUE" : "FALSE";
  return String(val);
}

function toBoolean(val: FormulaScalar): boolean | FormulaError {
  if (isFormulaError(val)) return val;
  if (val === null || val === "") return false;
  if (typeof val === "boolean") return val;
  if (typeof val === "number") return val !== 0;
  const upper = val.trim().toUpperCase();
  if (upper === "TRUE") return true;
  if (upper === "FALSE") return false;
  return errVal("#VALUE!");
}

function compareScalars(a: FormulaScalar, b: FormulaScalar): number {
  const an = typeof a === "number" ? a : a === null || a === "" ? 0 : Number(a);
  const bn = typeof b === "number" ? b : b === null || b === "" ? 0 : Number(b);
  if (Number.isFinite(an) && Number.isFinite(bn) && a !== "" && b !== "") {
    return an < bn ? -1 : an > bn ? 1 : 0;
  }
  const as = toStringValue(a).toLowerCase();
  const bs = toStringValue(b).toLowerCase();
  return as < bs ? -1 : as > bs ? 1 : 0;
}

function compileCriteriaPredicate(criteria: FormulaScalar): (cellVal: FormulaScalar) => boolean {
  if (typeof criteria === "number" || typeof criteria === "boolean") {
    return (cellVal) => compareScalars(cellVal, criteria) === 0;
  }
  const critStr = toStringValue(criteria);
  const opMatch = /^(<=|>=|<>|<|>|=)(.*)$/.exec(critStr);
  if (opMatch) {
    const op = opMatch[1];
    const rhsRaw = opMatch[2];
    const rhsNum = Number(rhsRaw);
    const rhs: FormulaScalar = rhsRaw !== "" && Number.isFinite(rhsNum) ? rhsNum : rhsRaw;
    switch (op) {
      case "=":
        return (cellVal) => compareScalars(cellVal, rhs) === 0;
      case "<>":
        return (cellVal) => compareScalars(cellVal, rhs) !== 0;
      case "<":
        return (cellVal) => compareScalars(cellVal, rhs) < 0;
      case "<=":
        return (cellVal) => compareScalars(cellVal, rhs) <= 0;
      case ">":
        return (cellVal) => compareScalars(cellVal, rhs) > 0;
      case ">=":
        return (cellVal) => compareScalars(cellVal, rhs) >= 0;
    }
  }
  // Wildcard matching (* and ?)
  if (critStr.includes("*") || critStr.includes("?")) {
    const escaped = critStr
      .replace(/[.+^${}()|[\]\\]/g, "\\$&")
      .replace(/\*/g, ".*")
      .replace(/\?/g, ".");
    const re = new RegExp(`^${escaped}$`, "i");
    return (cellVal) => re.test(toStringValue(cellVal));
  }
  const lower = critStr.toLowerCase();
  return (cellVal) => toStringValue(cellVal).toLowerCase() === lower;
}

function parseDateValue(val: FormulaScalar): Date | null {
  if (val === null || val === "" || isFormulaError(val) || typeof val === "boolean") return null;
  if (typeof val === "number") {
    // Excel serial date epoch (1899-12-30)
    const ms = Math.round((val - 25569) * 86400 * 1000);
    const d = new Date(ms);
    return Number.isNaN(d.getTime()) ? null : d;
  }
  const parsed = new Date(val);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

function formatIsoDate(d: Date): string {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

function formatIsoDateTime(d: Date): string {
  const hh = String(d.getHours()).padStart(2, "0");
  const mm = String(d.getMinutes()).padStart(2, "0");
  return `${formatIsoDate(d)} ${hh}:${mm}`;
}

// ============================================================================
// Evaluator Context
// ============================================================================

interface EvalContext {
  sources: ReadonlyArray<FormulaSheetSource>;
  sheetIndex: number;
  evalCache: Map<string, FormulaScalar>;
  visiting: Set<string>;
  volatileHit: boolean;
  sheetBoundsCache?: Map<number, { maxRow: number; maxCol: number }>;
}

function getSheetPopulatedBounds(
  ctx: EvalContext,
  sIdx: number,
): { maxRow: number; maxCol: number } {
  if (!ctx.sheetBoundsCache) {
    ctx.sheetBoundsCache = new Map();
  }
  const cached = ctx.sheetBoundsCache.get(sIdx);
  if (cached) return cached;
  const rowMap = ctx.sources[sIdx]?.getRowMap?.();
  let maxRow = 0;
  let maxCol = 0;
  if (rowMap) {
    for (const rKey of Object.keys(rowMap)) {
      const r = Number(rKey);
      if (!Number.isInteger(r) || r < 0) continue;
      const cells = rowMap[rKey]?.cells;
      if (!cells || typeof cells !== "object") continue;
      let hasAny = false;
      for (const cKey of Object.keys(cells)) {
        const c = Number(cKey);
        if (!Number.isInteger(c) || c < 0 || cells[cKey] === undefined) continue;
        hasAny = true;
        if (c > maxCol) maxCol = c;
      }
      if (hasAny && r > maxRow) maxRow = r;
    }
  }
  const bounds = { maxRow, maxCol };
  ctx.sheetBoundsCache.set(sIdx, bounds);
  return bounds;
}

function resolveEffectiveRangeBounds(
  ctx: EvalContext,
  sIdx: number,
  node: RangeAstNode,
): { sri: number; sci: number; eri: number; eci: number } {
  if (!node.fullCol && !node.fullRow) {
    return { sri: node.sri, sci: node.sci, eri: node.eri, eci: node.eci };
  }
  const bounds = getSheetPopulatedBounds(ctx, sIdx);
  const eri = node.fullCol ? Math.min(node.eri, Math.max(node.sri, bounds.maxRow)) : node.eri;
  const eci = node.fullRow ? Math.min(node.eci, Math.max(node.sci, bounds.maxCol)) : node.eci;
  return { sri: node.sri, sci: node.sci, eri, eci };
}

interface RankIndex {
  error: FormulaError | null;
  total: number;
  firstIndex: Map<number, number>;
  counts: Map<number, number>;
}

const RANK_INDEX_SENTINEL = "__ws_rank_sentinel__";
const rankIndexStore = new WeakMap<Map<string, FormulaScalar>, Map<string, RankIndex>>();

function getRankIndexMap(evalCache: Map<string, FormulaScalar>): Map<string, RankIndex> {
  if (!evalCache.has(RANK_INDEX_SENTINEL)) {
    const fresh = new Map<string, RankIndex>();
    rankIndexStore.set(evalCache, fresh);
    evalCache.set(RANK_INDEX_SENTINEL, null);
    return fresh;
  }
  let map = rankIndexStore.get(evalCache);
  if (!map) {
    map = new Map<string, RankIndex>();
    rankIndexStore.set(evalCache, map);
  }
  return map;
}

function getOrBuildRankIndex(refNode: AstNode, ctx: EvalContext): RankIndex | FormulaError {
  if (refNode.kind === "cell") {
    const sIdx = resolveSheetIndex(ctx, refNode.sheet);
    if (sIdx < 0) return errVal("#REF!");
    const v = evalCellByCoord(ctx, sIdx, refNode.row, refNode.col);
    if (isFormulaError(v)) {
      return { error: v, total: 0, firstIndex: new Map(), counts: new Map() };
    }
    const firstIndex = new Map<number, number>();
    const counts = new Map<number, number>();
    if (typeof v === "number" && Number.isFinite(v)) {
      firstIndex.set(v, 0);
      counts.set(v, 1);
      return { error: null, total: 1, firstIndex, counts };
    }
    return { error: null, total: 0, firstIndex, counts };
  }

  if (refNode.kind !== "range") {
    return errVal("#VALUE!");
  }

  const sIdx = resolveSheetIndex(ctx, refNode.sheet);
  if (sIdx < 0) return errVal("#REF!");

  const rangeKey = `${sIdx}:${refNode.sri}:${refNode.sci}:${refNode.eri}:${refNode.eci}`;
  const indexMap = getRankIndexMap(ctx.evalCache);
  const cached = indexMap.get(rangeKey);
  if (cached) return cached;

  const parentVolatile = ctx.volatileHit;
  ctx.volatileHit = false;

  const nums: number[] = [];
  let firstErr: FormulaError | null = null;
  const usedSparse = forEachPopulatedInRange(
    ctx,
    sIdx,
    refNode.sri,
    refNode.sci,
    refNode.eri,
    refNode.eci,
    (v) => {
      if (isFormulaError(v)) {
        firstErr = v;
        return false;
      }
      if (typeof v === "number" && Number.isFinite(v)) {
        nums.push(v);
      }
    },
  );
  if (!usedSparse && !firstErr) {
    for (let r = refNode.sri; r <= refNode.eri && !firstErr; r++) {
      for (let c = refNode.sci; c <= refNode.eci; c++) {
        const v = evalCellByCoord(ctx, sIdx, r, c);
        if (isFormulaError(v)) {
          firstErr = v;
          break;
        }
        if (typeof v === "number" && Number.isFinite(v)) {
          nums.push(v);
        }
      }
    }
  }

  const rangeVolatile = ctx.volatileHit;
  ctx.volatileHit = parentVolatile || rangeVolatile;

  const firstIndex = new Map<number, number>();
  const counts = new Map<number, number>();
  let idxObj: RankIndex;
  if (firstErr) {
    idxObj = { error: firstErr, total: 0, firstIndex, counts };
  } else {
    nums.sort((a, b) => b - a);
    for (let i = 0; i < nums.length; i++) {
      const val = nums[i];
      const prevCount = counts.get(val);
      if (prevCount === undefined) {
        firstIndex.set(val, i);
        counts.set(val, 1);
      } else {
        counts.set(val, prevCount + 1);
      }
    }
    idxObj = { error: null, total: nums.length, firstIndex, counts };
  }

  if (!rangeVolatile) {
    indexMap.set(rangeKey, idxObj);
  }
  return idxObj;
}

function resolveSheetIndex(ctx: EvalContext, name?: string): number {
  if (!name) return ctx.sheetIndex;
  const target = name.toLowerCase();
  return ctx.sources.findIndex((s) => s.name.toLowerCase() === target);
}

function evalCellByCoord(
  ctx: EvalContext,
  sheetIdx: number,
  row: number,
  col: number,
): FormulaScalar {
  if (sheetIdx < 0 || sheetIdx >= ctx.sources.length) return errVal("#REF!");
  const key = `${sheetIdx}:${row}:${col}`;
  if (ctx.visiting.has(key)) return errVal("#CIRC!");
  const cached = ctx.evalCache.get(key);
  if (cached !== undefined) return cached;

  const cell = ctx.sources[sheetIdx].getCell(row, col);
  if (!cell) return null;

  const rawText = cell.text !== undefined && cell.text !== null ? String(cell.text) : "";
  const trimmedRaw = rawText.trim();
  const formula = trimmedRaw.startsWith("=")
    ? trimmedRaw
    : cell.formula
      ? `=${cell.formula.trim()}`
      : "";

  let result: FormulaScalar;
  if (formula) {
    const parentVolatile = ctx.volatileHit;
    ctx.volatileHit = false;
    const expr = formula.slice(1).trim();
    if (!expr) {
      result = "";
    } else {
      const entry = getAstEntry(expr);
      if (entry.isVolatile) ctx.volatileHit = true;
      ctx.visiting.add(key);
      try {
        const subCtx = sheetIdx === ctx.sheetIndex ? ctx : { ...ctx, sheetIndex: sheetIdx };
        result = evalNode(entry.node, subCtx);
        if (subCtx !== ctx && subCtx.volatileHit) {
          ctx.volatileHit = true;
        }
      } finally {
        ctx.visiting.delete(key);
      }
    }
    const cellVolatile = ctx.volatileHit;
    ctx.volatileHit = parentVolatile || cellVolatile;
    if (!cellVolatile) {
      ctx.evalCache.set(key, result);
    }
    return result;
  }

  if (rawText === "") {
    result =
      cell.value !== undefined && cell.value !== null && cell.value !== ""
        ? (cell.value as FormulaScalar)
        : null;
  } else if (trimmedRaw.toUpperCase() === "TRUE") {
    result = true;
  } else if (trimmedRaw.toUpperCase() === "FALSE") {
    result = false;
  } else {
    const n = Number(trimmedRaw);
    result = trimmedRaw !== "" && Number.isFinite(n) ? n : rawText;
  }

  ctx.evalCache.set(key, result);
  return result;
}

// ============================================================================
// Sparse Range Iteration Helpers
// ============================================================================

type RangeAstNode = Extract<AstNode, { kind: "range" }>;

function getPopulatedRowNumbers(rowMap: SparseRowMap, sri: number, eri: number): number[] {
  const rows: number[] = [];
  for (const rKey of Object.keys(rowMap)) {
    const r = Number(rKey);
    if (!Number.isInteger(r) || r < sri || r > eri) continue;
    const rowObj = rowMap[rKey];
    if (rowObj && typeof rowObj === "object" && rowObj.cells) {
      rows.push(r);
    }
  }
  rows.sort((a, b) => a - b);
  return rows;
}

function getPopulatedColNumbers(
  cells: Record<string, XSpreadsheetCell>,
  sci: number,
  eci: number,
): number[] {
  const cols: number[] = [];
  for (const cKey of Object.keys(cells)) {
    const c = Number(cKey);
    if (!Number.isInteger(c) || c < sci || c > eci) continue;
    if (cells[cKey] !== undefined) {
      cols.push(c);
    }
  }
  cols.sort((a, b) => a - b);
  return cols;
}

/**
 * Visits populated cells in a range using `source.getRowMap?.()`.
 * Returns `false` if the source has no sparse row map.
 */
function forEachPopulatedInRange(
  ctx: EvalContext,
  sIdx: number,
  sri: number,
  sci: number,
  eri: number,
  eci: number,
  cb: (val: FormulaScalar, r: number, c: number) => boolean | void,
): boolean {
  const rowMap = ctx.sources[sIdx].getRowMap?.();
  if (!rowMap) return false;
  for (const rKey of Object.keys(rowMap)) {
    const r = Number(rKey);
    if (!Number.isInteger(r) || r < sri || r > eri) continue;
    const cells = rowMap[rKey]?.cells;
    if (!cells || typeof cells !== "object") continue;
    for (const cKey of Object.keys(cells)) {
      const c = Number(cKey);
      if (!Number.isInteger(c) || c < sci || c > eci) continue;
      if (cells[cKey] === undefined) continue;
      if (cb(evalCellByCoord(ctx, sIdx, r, c), r, c) === false) return true;
    }
  }
  return true;
}

function forEachOffsetInUnion(
  ranges: ReadonlyArray<{ rowMap: SparseRowMap; node: RangeAstNode }>,
  height: number,
  width: number,
  cb: (dr: number, dc: number) => void,
): void {
  const canPack = width <= PACKED_COL_STRIDE;
  if (canPack) {
    const seen = new Set<number>();
    for (const { rowMap, node } of ranges) {
      for (const rKey of Object.keys(rowMap)) {
        const r = Number(rKey);
        if (!Number.isInteger(r) || r < node.sri || r > node.eri) continue;
        const dr = r - node.sri;
        if (dr >= height) continue;
        const cells = rowMap[rKey]?.cells;
        if (!cells || typeof cells !== "object") continue;
        const rowBase = dr * PACKED_COL_STRIDE;
        for (const cKey of Object.keys(cells)) {
          const c = Number(cKey);
          if (!Number.isInteger(c) || c < node.sci || c > node.eci) continue;
          const dc = c - node.sci;
          if (dc >= width || cells[cKey] === undefined) continue;
          const packed = rowBase + dc;
          if (!seen.has(packed)) {
            seen.add(packed);
            cb(dr, dc);
          }
        }
      }
    }
    return;
  }

  const seen = new Set<string>();
  for (const { rowMap, node } of ranges) {
    for (const rKey of Object.keys(rowMap)) {
      const r = Number(rKey);
      if (!Number.isInteger(r) || r < node.sri || r > node.eri) continue;
      const dr = r - node.sri;
      if (dr >= height) continue;
      const cells = rowMap[rKey]?.cells;
      if (!cells || typeof cells !== "object") continue;
      for (const cKey of Object.keys(cells)) {
        const c = Number(cKey);
        if (!Number.isInteger(c) || c < node.sci || c > node.eci) continue;
        const dc = c - node.sci;
        if (dc >= width || cells[cKey] === undefined) continue;
        const key = `${dr}:${dc}`;
        if (!seen.has(key)) {
          seen.add(key);
          cb(dr, dc);
        }
      }
    }
  }
}

function evalRangeMatrix(ctx: EvalContext, node: AstNode): FormulaScalar[][] | FormulaError {
  if (node.kind === "range") {
    const sIdx = resolveSheetIndex(ctx, node.sheet);
    if (sIdx < 0) return errVal("#REF!");
    const b = resolveEffectiveRangeBounds(ctx, sIdx, node);
    const rows: FormulaScalar[][] = [];
    for (let r = b.sri; r <= b.eri; r++) {
      const row: FormulaScalar[] = [];
      for (let c = b.sci; c <= b.eci; c++) {
        row.push(evalCellByCoord(ctx, sIdx, r, c));
      }
      rows.push(row);
    }
    return rows;
  }
  const v = evalNode(node, ctx);
  if (isFormulaError(v)) return v;
  return [[v]];
}

function collectFlatValues(ctx: EvalContext, args: AstNode[]): FormulaScalar[] {
  const out: FormulaScalar[] = [];
  for (const arg of args) {
    if (arg.kind === "range") {
      const sIdx = resolveSheetIndex(ctx, arg.sheet);
      if (sIdx < 0) {
        out.push(errVal("#REF!"));
        continue;
      }
      const b = resolveEffectiveRangeBounds(ctx, sIdx, arg);
      for (let r = b.sri; r <= b.eri; r++) {
        for (let c = b.sci; c <= b.eci; c++) {
          out.push(evalCellByCoord(ctx, sIdx, r, c));
        }
      }
    } else {
      out.push(evalNode(arg, ctx));
    }
  }
  return out;
}

function forEachNumberInArgs(
  ctx: EvalContext,
  args: AstNode[],
  cb: (n: number) => void,
): FormulaError | null {
  for (const arg of args) {
    if (arg.kind === "range") {
      const sIdx = resolveSheetIndex(ctx, arg.sheet);
      if (sIdx < 0) return errVal("#REF!");
      let rangeErr: FormulaError | null = null;
      const usedSparse = forEachPopulatedInRange(
        ctx,
        sIdx,
        arg.sri,
        arg.sci,
        arg.eri,
        arg.eci,
        (val) => {
          if (isFormulaError(val)) {
            rangeErr = val;
            return false;
          }
          if (typeof val === "number" && Number.isFinite(val)) cb(val);
        },
      );
      if (rangeErr) return rangeErr;
      if (!usedSparse) {
        for (let r = arg.sri; r <= arg.eri; r++) {
          for (let c = arg.sci; c <= arg.eci; c++) {
            const val = evalCellByCoord(ctx, sIdx, r, c);
            if (isFormulaError(val)) return val;
            if (typeof val === "number" && Number.isFinite(val)) cb(val);
          }
        }
      }
    } else {
      const val = evalNode(arg, ctx);
      if (isFormulaError(val)) return val;
      if (typeof val === "number" && Number.isFinite(val)) cb(val);
      else if (typeof val === "boolean") cb(val ? 1 : 0);
      else if (typeof val === "string" && val.trim() !== "") {
        const n = Number(val);
        if (Number.isFinite(n)) cb(n);
      }
    }
  }
  return null;
}

function collectNumbers(ctx: EvalContext, args: AstNode[]): number[] | FormulaError {
  const nums: number[] = [];
  const err = forEachNumberInArgs(ctx, args, (n) => {
    nums.push(n);
  });
  return err ?? nums;
}

function evalFunction(name: string, args: AstNode[], ctx: EvalContext): FormulaScalar {
  switch (name) {
    // --- Math & Trig ---
    case "SUM": {
      let total = 0;
      const err = forEachNumberInArgs(ctx, args, (n) => {
        total += n;
      });
      return err ?? total;
    }
    case "PRODUCT": {
      let prod = 1;
      let count = 0;
      const err = forEachNumberInArgs(ctx, args, (n) => {
        prod *= n;
        count++;
      });
      if (err) return err;
      return count === 0 ? 0 : prod;
    }
    case "SUMIF": {
      if (args.length < 2) return errVal("#VALUE!");
      const crit = evalNode(args[1], ctx);
      if (isFormulaError(crit)) return crit;
      const pred = compileCriteriaPredicate(crit);
      const matchesBlank = pred(null);
      const condNode = args[0];
      const sumNode = args[2] ?? condNode;
      if (condNode.kind === "range" && sumNode.kind === "range") {
        const condIdx = resolveSheetIndex(ctx, condNode.sheet);
        if (condIdx < 0) return errVal("#REF!");
        const sumIdx = resolveSheetIndex(ctx, sumNode.sheet);
        if (sumIdx < 0) return errVal("#REF!");
        const condRowMap = ctx.sources[condIdx].getRowMap?.();
        const sumRowMap = ctx.sources[sumIdx].getRowMap?.();
        if (condRowMap && sumRowMap) {
          const height = condNode.eri - condNode.sri + 1;
          const width = condNode.eci - condNode.sci + 1;
          let total = 0;
          if (!matchesBlank) {
            forEachPopulatedInRange(
              ctx,
              condIdx,
              condNode.sri,
              condNode.sci,
              condNode.eri,
              condNode.eci,
              (cv, r, c) => {
                if (pred(cv)) {
                  const dr = r - condNode.sri;
                  const dc = c - condNode.sci;
                  const sv = evalCellByCoord(ctx, sumIdx, sumNode.sri + dr, sumNode.sci + dc);
                  if (typeof sv === "number" && Number.isFinite(sv)) total += sv;
                }
              },
            );
          } else {
            forEachOffsetInUnion(
              [
                { rowMap: condRowMap, node: condNode },
                { rowMap: sumRowMap, node: sumNode },
              ],
              height,
              width,
              (dr, dc) => {
                const cv = evalCellByCoord(ctx, condIdx, condNode.sri + dr, condNode.sci + dc);
                if (pred(cv)) {
                  const sv = evalCellByCoord(ctx, sumIdx, sumNode.sri + dr, sumNode.sci + dc);
                  if (typeof sv === "number" && Number.isFinite(sv)) total += sv;
                }
              },
            );
          }
          return total;
        }
      }
      const condRange = evalRangeMatrix(ctx, condNode);
      if (isFormulaError(condRange)) return condRange;
      const sumRange = args[2] ? evalRangeMatrix(ctx, args[2]) : condRange;
      if (isFormulaError(sumRange)) return sumRange;
      let total = 0;
      for (let r = 0; r < condRange.length; r++) {
        for (let c = 0; c < condRange[r].length; c++) {
          if (pred(condRange[r][c])) {
            const sv = sumRange[r]?.[c];
            if (typeof sv === "number" && Number.isFinite(sv)) total += sv;
          }
        }
      }
      return total;
    }
    case "SUMIFS": {
      if (args.length < 3 || (args.length - 1) % 2 !== 0) return errVal("#VALUE!");
      const sumNode = args[0];
      const condNodes: RangeAstNode[] = [];
      const condSheetIndices: number[] = [];
      const condRowMaps: SparseRowMap[] = [];
      const preds: Array<{ pred: (v: FormulaScalar) => boolean; matchesBlank: boolean }> = [];
      let allSparse = sumNode.kind === "range";
      for (let i = 1; i < args.length; i += 2) {
        const cv = evalNode(args[i + 1], ctx);
        if (isFormulaError(cv)) return cv;
        const pred = compileCriteriaPredicate(cv);
        preds.push({ pred, matchesBlank: pred(null) });
        const crNode = args[i];
        if (allSparse && crNode.kind === "range") {
          const sIdx = resolveSheetIndex(ctx, crNode.sheet);
          if (sIdx < 0) return errVal("#REF!");
          const rm = ctx.sources[sIdx].getRowMap?.();
          if (rm) {
            condNodes.push(crNode);
            condSheetIndices.push(sIdx);
            condRowMaps.push(rm);
          } else {
            allSparse = false;
          }
        } else {
          allSparse = false;
        }
      }
      if (allSparse && sumNode.kind === "range") {
        const sumIdx = resolveSheetIndex(ctx, sumNode.sheet);
        if (sumIdx < 0) return errVal("#REF!");
        const sumRowMap = ctx.sources[sumIdx].getRowMap?.();
        if (sumRowMap) {
          const height = sumNode.eri - sumNode.sri + 1;
          const width = sumNode.eci - sumNode.sci + 1;
          const nonBlankIdx = preds.findIndex((p) => !p.matchesBlank);
          let total = 0;
          const evalAtOffset = (dr: number, dc: number) => {
            for (let i = 0; i < condNodes.length; i++) {
              const cn = condNodes[i];
              const cv = evalCellByCoord(ctx, condSheetIndices[i], cn.sri + dr, cn.sci + dc);
              if (!preds[i].pred(cv)) return;
            }
            const sv = evalCellByCoord(ctx, sumIdx, sumNode.sri + dr, sumNode.sci + dc);
            if (typeof sv === "number" && Number.isFinite(sv)) total += sv;
          };
          if (nonBlankIdx >= 0) {
            const cn = condNodes[nonBlankIdx];
            forEachPopulatedInRange(
              ctx,
              condSheetIndices[nonBlankIdx],
              cn.sri,
              cn.sci,
              cn.eri,
              cn.eci,
              (_cv, r, c) => {
                const dr = r - cn.sri;
                const dc = c - cn.sci;
                if (dr < height && dc < width) evalAtOffset(dr, dc);
              },
            );
          } else {
            const unionInputs: Array<{ rowMap: SparseRowMap; node: RangeAstNode }> = [
              { rowMap: sumRowMap, node: sumNode },
            ];
            for (let i = 0; i < condNodes.length; i++) {
              unionInputs.push({ rowMap: condRowMaps[i], node: condNodes[i] });
            }
            forEachOffsetInUnion(unionInputs, height, width, evalAtOffset);
          }
          return total;
        }
      }
      const sumRange = evalRangeMatrix(ctx, sumNode);
      if (isFormulaError(sumRange)) return sumRange;
      const denseRanges: FormulaScalar[][][] = [];
      for (let i = 1; i < args.length; i += 2) {
        const cr = evalRangeMatrix(ctx, args[i]);
        if (isFormulaError(cr)) return cr;
        denseRanges.push(cr);
      }
      let total = 0;
      for (let r = 0; r < sumRange.length; r++) {
        for (let c = 0; c < sumRange[r].length; c++) {
          let matched = true;
          for (let i = 0; i < preds.length; i++) {
            if (!preds[i].pred(denseRanges[i][r]?.[c] ?? null)) {
              matched = false;
              break;
            }
          }
          if (matched) {
            const sv = sumRange[r][c];
            if (typeof sv === "number" && Number.isFinite(sv)) total += sv;
          }
        }
      }
      return total;
    }
    case "ABS": {
      const n = toNumber(evalNode(args[0] ?? { kind: "num", value: 0 }, ctx));
      return isFormulaError(n) ? n : Math.abs(n);
    }
    case "ROUND":
    case "ROUNDUP":
    case "ROUNDDOWN": {
      const n = toNumber(evalNode(args[0], ctx));
      if (isFormulaError(n)) return n;
      const digits = args[1] ? toNumber(evalNode(args[1], ctx)) : 0;
      if (isFormulaError(digits)) return digits;
      const factor = Math.pow(10, Math.trunc(digits));
      if (name === "ROUND") return Math.round(n * factor) / factor;
      if (name === "ROUNDUP") {
        return (n >= 0 ? Math.ceil(n * factor) : Math.floor(n * factor)) / factor;
      }
      return Math.trunc(n * factor) / factor;
    }
    case "FLOOR": {
      const n = toNumber(evalNode(args[0], ctx));
      const sig = args[1] ? toNumber(evalNode(args[1], ctx)) : 1;
      if (isFormulaError(n)) return n;
      if (isFormulaError(sig)) return sig;
      if (sig === 0) return errVal("#DIV/0!");
      return Math.floor(n / sig) * sig;
    }
    case "CEILING": {
      const n = toNumber(evalNode(args[0], ctx));
      const sig = args[1] ? toNumber(evalNode(args[1], ctx)) : 1;
      if (isFormulaError(n)) return n;
      if (isFormulaError(sig)) return sig;
      if (sig === 0) return 0;
      return Math.ceil(n / sig) * sig;
    }
    case "INT": {
      const n = toNumber(evalNode(args[0], ctx));
      return isFormulaError(n) ? n : Math.floor(n);
    }
    case "MOD": {
      const n = toNumber(evalNode(args[0], ctx));
      const d = toNumber(evalNode(args[1], ctx));
      if (isFormulaError(n)) return n;
      if (isFormulaError(d)) return d;
      if (d === 0) return errVal("#DIV/0!");
      return n - d * Math.floor(n / d);
    }
    case "POWER": {
      const n = toNumber(evalNode(args[0], ctx));
      const p = toNumber(evalNode(args[1], ctx));
      if (isFormulaError(n)) return n;
      if (isFormulaError(p)) return p;
      const res = Math.pow(n, p);
      return Number.isFinite(res) ? res : errVal("#NUM!");
    }
    case "SQRT": {
      const n = toNumber(evalNode(args[0], ctx));
      if (isFormulaError(n)) return n;
      if (n < 0) return errVal("#NUM!");
      return Math.sqrt(n);
    }
    case "PI":
      return Math.PI;

    // --- Statistical ---
    case "AVERAGE": {
      let total = 0;
      let count = 0;
      const err = forEachNumberInArgs(ctx, args, (n) => {
        total += n;
        count++;
      });
      if (err) return err;
      return count === 0 ? errVal("#DIV/0!") : total / count;
    }
    case "AVERAGEIF": {
      if (args.length < 2) return errVal("#VALUE!");
      const crit = evalNode(args[1], ctx);
      if (isFormulaError(crit)) return crit;
      const pred = compileCriteriaPredicate(crit);
      const matchesBlank = pred(null);
      const condNode = args[0];
      const avgNode = args[2] ?? condNode;
      if (condNode.kind === "range" && avgNode.kind === "range") {
        const condIdx = resolveSheetIndex(ctx, condNode.sheet);
        if (condIdx < 0) return errVal("#REF!");
        const avgIdx = resolveSheetIndex(ctx, avgNode.sheet);
        if (avgIdx < 0) return errVal("#REF!");
        const condRowMap = ctx.sources[condIdx].getRowMap?.();
        const avgRowMap = ctx.sources[avgIdx].getRowMap?.();
        if (condRowMap && avgRowMap) {
          const height = condNode.eri - condNode.sri + 1;
          const width = condNode.eci - condNode.sci + 1;
          let total = 0;
          let count = 0;
          if (!matchesBlank) {
            forEachPopulatedInRange(
              ctx,
              condIdx,
              condNode.sri,
              condNode.sci,
              condNode.eri,
              condNode.eci,
              (cv, r, c) => {
                if (pred(cv)) {
                  const dr = r - condNode.sri;
                  const dc = c - condNode.sci;
                  const sv = evalCellByCoord(ctx, avgIdx, avgNode.sri + dr, avgNode.sci + dc);
                  if (typeof sv === "number" && Number.isFinite(sv)) {
                    total += sv;
                    count++;
                  }
                }
              },
            );
          } else {
            forEachOffsetInUnion(
              [
                { rowMap: condRowMap, node: condNode },
                { rowMap: avgRowMap, node: avgNode },
              ],
              height,
              width,
              (dr, dc) => {
                const cv = evalCellByCoord(ctx, condIdx, condNode.sri + dr, condNode.sci + dc);
                if (pred(cv)) {
                  const sv = evalCellByCoord(ctx, avgIdx, avgNode.sri + dr, avgNode.sci + dc);
                  if (typeof sv === "number" && Number.isFinite(sv)) {
                    total += sv;
                    count++;
                  }
                }
              },
            );
          }
          return count === 0 ? errVal("#DIV/0!") : total / count;
        }
      }
      const condRange = evalRangeMatrix(ctx, condNode);
      if (isFormulaError(condRange)) return condRange;
      const avgRange = args[2] ? evalRangeMatrix(ctx, args[2]) : condRange;
      if (isFormulaError(avgRange)) return avgRange;
      let total = 0;
      let count = 0;
      for (let r = 0; r < condRange.length; r++) {
        for (let c = 0; c < condRange[r].length; c++) {
          if (pred(condRange[r][c])) {
            const sv = avgRange[r]?.[c];
            if (typeof sv === "number" && Number.isFinite(sv)) {
              total += sv;
              count++;
            }
          }
        }
      }
      return count === 0 ? errVal("#DIV/0!") : total / count;
    }
    case "MIN": {
      let minVal = Infinity;
      let hasVal = false;
      const err = forEachNumberInArgs(ctx, args, (n) => {
        if (!hasVal || n < minVal) {
          minVal = n;
          hasVal = true;
        }
      });
      if (err) return err;
      return hasVal ? minVal : 0;
    }
    case "MAX": {
      let maxVal = -Infinity;
      let hasVal = false;
      const err = forEachNumberInArgs(ctx, args, (n) => {
        if (!hasVal || n > maxVal) {
          maxVal = n;
          hasVal = true;
        }
      });
      if (err) return err;
      return hasVal ? maxVal : 0;
    }
    case "MEDIAN": {
      const nums = collectNumbers(ctx, args);
      if (isFormulaError(nums)) return nums;
      if (nums.length === 0) return errVal("#NUM!");
      const sorted = [...nums].sort((a, b) => a - b);
      const mid = Math.floor(sorted.length / 2);
      return sorted.length % 2 === 1 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
    }
    case "COUNT": {
      let count = 0;
      for (const arg of args) {
        if (arg.kind === "range") {
          const sIdx = resolveSheetIndex(ctx, arg.sheet);
          if (sIdx < 0) continue;
          const usedSparse = forEachPopulatedInRange(
            ctx,
            sIdx,
            arg.sri,
            arg.sci,
            arg.eri,
            arg.eci,
            (v) => {
              if (typeof v === "number" && Number.isFinite(v)) count++;
            },
          );
          if (!usedSparse) {
            for (let r = arg.sri; r <= arg.eri; r++) {
              for (let c = arg.sci; c <= arg.eci; c++) {
                const v = evalCellByCoord(ctx, sIdx, r, c);
                if (typeof v === "number" && Number.isFinite(v)) count++;
              }
            }
          }
        } else {
          const v = evalNode(arg, ctx);
          if (typeof v === "number" && Number.isFinite(v)) count++;
        }
      }
      return count;
    }
    case "COUNTA": {
      let count = 0;
      for (const arg of args) {
        if (arg.kind === "range") {
          const sIdx = resolveSheetIndex(ctx, arg.sheet);
          if (sIdx < 0) {
            count++;
            continue;
          }
          const usedSparse = forEachPopulatedInRange(
            ctx,
            sIdx,
            arg.sri,
            arg.sci,
            arg.eri,
            arg.eci,
            (v) => {
              if (v !== null && v !== "") count++;
            },
          );
          if (!usedSparse) {
            for (let r = arg.sri; r <= arg.eri; r++) {
              for (let c = arg.sci; c <= arg.eci; c++) {
                const v = evalCellByCoord(ctx, sIdx, r, c);
                if (v !== null && v !== "") count++;
              }
            }
          }
        } else {
          const v = evalNode(arg, ctx);
          if (v !== null && v !== "") count++;
        }
      }
      return count;
    }
    case "COUNTBLANK": {
      let blanks = 0;
      for (const arg of args) {
        if (arg.kind === "range") {
          const sIdx = resolveSheetIndex(ctx, arg.sheet);
          if (sIdx < 0) continue;
          const b = resolveEffectiveRangeBounds(ctx, sIdx, arg);
          let nonBlank = 0;
          const usedSparse = forEachPopulatedInRange(ctx, sIdx, b.sri, b.sci, b.eri, b.eci, (v) => {
            if (v !== null && v !== "") nonBlank++;
          });
          if (usedSparse) {
            const totalCells = (b.eri - b.sri + 1) * (b.eci - b.sci + 1);
            blanks += totalCells - nonBlank;
          } else {
            for (let r = b.sri; r <= b.eri; r++) {
              for (let c = b.sci; c <= b.eci; c++) {
                const v = evalCellByCoord(ctx, sIdx, r, c);
                if (v === null || v === "") blanks++;
              }
            }
          }
        } else {
          const v = evalNode(arg, ctx);
          if (v === null || v === "") blanks++;
        }
      }
      return blanks;
    }
    case "COUNTIF": {
      if (args.length < 2) return errVal("#VALUE!");
      const crit = evalNode(args[1], ctx);
      if (isFormulaError(crit)) return crit;
      const pred = compileCriteriaPredicate(crit);
      const matchesBlank = pred(null);
      const rangeNode = args[0];
      if (rangeNode.kind === "range") {
        const sIdx = resolveSheetIndex(ctx, rangeNode.sheet);
        if (sIdx < 0) return 0;
        const b = resolveEffectiveRangeBounds(ctx, sIdx, rangeNode);
        let count = 0;
        let visited = 0;
        const usedSparse = forEachPopulatedInRange(ctx, sIdx, b.sri, b.sci, b.eri, b.eci, (v) => {
          visited++;
          if (!isFormulaError(v) && pred(v)) count++;
        });
        if (usedSparse) {
          if (matchesBlank) {
            const totalCells = (b.eri - b.sri + 1) * (b.eci - b.sci + 1);
            count += totalCells - visited;
          }
          return count;
        }
        for (let r = b.sri; r <= b.eri; r++) {
          for (let c = b.sci; c <= b.eci; c++) {
            const v = evalCellByCoord(ctx, sIdx, r, c);
            if (!isFormulaError(v) && pred(v)) count++;
          }
        }
        return count;
      }
      const v = evalNode(rangeNode, ctx);
      return !isFormulaError(v) && pred(v) ? 1 : 0;
    }
    case "COUNTIFS": {
      if (args.length < 2 || args.length % 2 !== 0) return errVal("#VALUE!");
      const condNodes: RangeAstNode[] = [];
      const condSheetIndices: number[] = [];
      const condRowMaps: SparseRowMap[] = [];
      const preds: Array<{ pred: (v: FormulaScalar) => boolean; matchesBlank: boolean }> = [];
      let allSparse = true;
      for (let i = 0; i < args.length; i += 2) {
        const cv = evalNode(args[i + 1], ctx);
        if (isFormulaError(cv)) return cv;
        const pred = compileCriteriaPredicate(cv);
        preds.push({ pred, matchesBlank: pred(null) });
        const crNode = args[i];
        if (allSparse && crNode.kind === "range") {
          const sIdx = resolveSheetIndex(ctx, crNode.sheet);
          if (sIdx < 0) return errVal("#REF!");
          const rm = ctx.sources[sIdx].getRowMap?.();
          if (rm) {
            condNodes.push(crNode);
            condSheetIndices.push(sIdx);
            condRowMaps.push(rm);
          } else {
            allSparse = false;
          }
        } else {
          allSparse = false;
        }
      }
      if (allSparse && condNodes.length > 0) {
        const base = condNodes[0];
        const height = base.eri - base.sri + 1;
        const width = base.eci - base.sci + 1;
        const allMatchBlank = preds.every((p) => p.matchesBlank);
        const unionInputs = condNodes.map((node, i) => ({ rowMap: condRowMaps[i], node }));
        let count = 0;
        let unionVisited = 0;
        forEachOffsetInUnion(unionInputs, height, width, (dr, dc) => {
          unionVisited++;
          for (let i = 0; i < condNodes.length; i++) {
            const cn = condNodes[i];
            const cv = evalCellByCoord(ctx, condSheetIndices[i], cn.sri + dr, cn.sci + dc);
            if (!preds[i].pred(cv)) return;
          }
          count++;
        });
        if (allMatchBlank) {
          count += height * width - unionVisited;
        }
        return count;
      }
      const denseRanges: FormulaScalar[][][] = [];
      for (let i = 0; i < args.length; i += 2) {
        const cr = evalRangeMatrix(ctx, args[i]);
        if (isFormulaError(cr)) return cr;
        denseRanges.push(cr);
      }
      const base = denseRanges[0];
      let count = 0;
      for (let r = 0; r < base.length; r++) {
        for (let c = 0; c < base[r].length; c++) {
          let matched = true;
          for (let i = 0; i < preds.length; i++) {
            if (!preds[i].pred(denseRanges[i][r]?.[c] ?? null)) {
              matched = false;
              break;
            }
          }
          if (matched) count++;
        }
      }
      return count;
    }

    case "RANK":
    case "RANK.EQ":
    case "RANK.AVG": {
      if (args.length < 2) return errVal("#VALUE!");
      const numRaw = evalNode(args[0], ctx);
      if (isFormulaError(numRaw)) return numRaw;
      const targetNum = toNumber(numRaw);
      if (isFormulaError(targetNum)) return targetNum;
      const order = args[2] ? toNumber(evalNode(args[2], ctx)) : 0;
      if (isFormulaError(order)) return order;

      const index = getOrBuildRankIndex(args[1], ctx);
      if (isFormulaError(index)) return index;
      if (index.error) return index.error;

      const pos = index.firstIndex.get(targetNum);
      const count = index.counts.get(targetNum);
      if (pos === undefined || count === undefined) return errVal("#N/A");

      const ascending = order !== 0;
      const baseRank = ascending ? index.total - (pos + count) + 1 : pos + 1;
      if (name === "RANK.AVG" && count > 1) {
        return baseRank + (count - 1) / 2;
      }
      return baseRank;
    }

    // --- Logical ---
    case "IF": {
      if (args.length < 1) return errVal("#VALUE!");
      const cond = toBoolean(evalNode(args[0], ctx));
      if (isFormulaError(cond)) return cond;
      if (cond) return args[1] ? evalNode(args[1], ctx) : true;
      return args[2] ? evalNode(args[2], ctx) : false;
    }
    case "IFS": {
      for (let i = 0; i + 1 < args.length; i += 2) {
        const cond = toBoolean(evalNode(args[i], ctx));
        if (isFormulaError(cond)) return cond;
        if (cond) return evalNode(args[i + 1], ctx);
      }
      return errVal("#N/A");
    }
    case "AND": {
      let result = true;
      for (const arg of args) {
        if (arg.kind === "range") {
          const sIdx = resolveSheetIndex(ctx, arg.sheet);
          if (sIdx < 0) return errVal("#REF!");
          let rangeErr: FormulaError | null = null;
          const usedSparse = forEachPopulatedInRange(
            ctx,
            sIdx,
            arg.sri,
            arg.sci,
            arg.eri,
            arg.eci,
            (v) => {
              if (v === null || v === "") return;
              const b = toBoolean(v);
              if (isFormulaError(b)) {
                rangeErr = b;
                return false;
              }
              if (!b) result = false;
            },
          );
          if (rangeErr) return rangeErr;
          if (!usedSparse) {
            for (let r = arg.sri; r <= arg.eri; r++) {
              for (let c = arg.sci; c <= arg.eci; c++) {
                const v = evalCellByCoord(ctx, sIdx, r, c);
                if (v === null || v === "") continue;
                const b = toBoolean(v);
                if (isFormulaError(b)) return b;
                if (!b) result = false;
              }
            }
          }
        } else {
          const v = evalNode(arg, ctx);
          if (v === null || v === "") continue;
          const b = toBoolean(v);
          if (isFormulaError(b)) return b;
          if (!b) result = false;
        }
      }
      return result;
    }
    case "OR": {
      let any = false;
      for (const arg of args) {
        if (arg.kind === "range") {
          const sIdx = resolveSheetIndex(ctx, arg.sheet);
          if (sIdx < 0) return errVal("#REF!");
          let rangeErr: FormulaError | null = null;
          const usedSparse = forEachPopulatedInRange(
            ctx,
            sIdx,
            arg.sri,
            arg.sci,
            arg.eri,
            arg.eci,
            (v) => {
              if (v === null || v === "") return;
              const b = toBoolean(v);
              if (isFormulaError(b)) {
                rangeErr = b;
                return false;
              }
              if (b) any = true;
            },
          );
          if (rangeErr) return rangeErr;
          if (!usedSparse) {
            for (let r = arg.sri; r <= arg.eri; r++) {
              for (let c = arg.sci; c <= arg.eci; c++) {
                const v = evalCellByCoord(ctx, sIdx, r, c);
                if (v === null || v === "") continue;
                const b = toBoolean(v);
                if (isFormulaError(b)) return b;
                if (b) any = true;
              }
            }
          }
        } else {
          const v = evalNode(arg, ctx);
          if (v === null || v === "") continue;
          const b = toBoolean(v);
          if (isFormulaError(b)) return b;
          if (b) any = true;
        }
      }
      return any;
    }
    case "NOT": {
      if (args.length < 1) return errVal("#VALUE!");
      const b = toBoolean(evalNode(args[0], ctx));
      return isFormulaError(b) ? b : !b;
    }
    case "IFERROR": {
      if (args.length < 2) return errVal("#VALUE!");
      const v = evalNode(args[0], ctx);
      return isFormulaError(v) ? evalNode(args[1], ctx) : v;
    }
    case "TRUE":
      return true;
    case "FALSE":
      return false;

    // --- Lookup & Reference ---
    case "VLOOKUP": {
      if (args.length < 3) return errVal("#VALUE!");
      const needle = evalNode(args[0], ctx);
      if (isFormulaError(needle)) return needle;
      const colIdx = toNumber(evalNode(args[2], ctx));
      if (isFormulaError(colIdx)) return colIdx;
      const exact = args[3] ? !toBoolean(evalNode(args[3], ctx)) : false;
      const ci = Math.trunc(colIdx) - 1;
      const tableNode = args[1];
      if (tableNode.kind === "range") {
        const sIdx = resolveSheetIndex(ctx, tableNode.sheet);
        if (sIdx < 0) return errVal("#REF!");
        const b = resolveEffectiveRangeBounds(ctx, sIdx, tableNode);
        const width = b.eci - b.sci + 1;
        if (ci < 0 || ci >= width) return errVal("#REF!");
        const lookupCol = b.sci;
        const retCol = b.sci + ci;
        const rowMap = ctx.sources[sIdx].getRowMap?.();
        if (rowMap) {
          const rows = getPopulatedRowNumbers(rowMap, b.sri, b.eri);
          let best = -1;
          const needleMatchesNull = compareScalars(null, needle) === 0;
          const needleLeNull = !exact && compareScalars(null, needle) <= 0;
          for (const r of rows) {
            if (rowMap[r]?.cells?.[lookupCol] === undefined) continue;
            const v = evalCellByCoord(ctx, sIdx, r, lookupCol);
            const cmp = compareScalars(v, needle);
            if (cmp === 0) {
              return evalCellByCoord(ctx, sIdx, r, retCol) ?? null;
            }
            if (!exact && cmp <= 0) best = r;
          }
          if (needleMatchesNull) {
            for (let r = b.sri; r <= b.eri; r++) {
              if (rowMap[r]?.cells?.[lookupCol] === undefined) {
                return evalCellByCoord(ctx, sIdx, r, retCol) ?? null;
              }
            }
          }
          if (!exact) {
            if (needleLeNull) {
              for (let r = b.eri; r > best && r >= b.sri; r--) {
                if (rowMap[r]?.cells?.[lookupCol] === undefined) {
                  best = r;
                  break;
                }
              }
            }
            if (best >= 0) return evalCellByCoord(ctx, sIdx, best, retCol) ?? null;
          }
          return errVal("#N/A");
        }
        let best = -1;
        for (let r = b.sri; r <= b.eri; r++) {
          const v = evalCellByCoord(ctx, sIdx, r, lookupCol);
          const cmp = compareScalars(v, needle);
          if (cmp === 0) return evalCellByCoord(ctx, sIdx, r, retCol) ?? null;
          if (!exact && cmp <= 0) best = r;
        }
        if (best >= 0) return evalCellByCoord(ctx, sIdx, best, retCol) ?? null;
        return errVal("#N/A");
      }
      const table = evalRangeMatrix(ctx, tableNode);
      if (isFormulaError(table)) return table;
      if (ci < 0 || (table[0] && ci >= table[0].length)) return errVal("#REF!");
      for (let r = 0; r < table.length; r++) {
        if (compareScalars(table[r][0], needle) === 0) {
          return table[r][ci] ?? null;
        }
      }
      if (!exact) {
        let best = -1;
        for (let r = 0; r < table.length; r++) {
          if (compareScalars(table[r][0], needle) <= 0) best = r;
        }
        if (best >= 0) return table[best][ci] ?? null;
      }
      return errVal("#N/A");
    }
    case "HLOOKUP": {
      if (args.length < 3) return errVal("#VALUE!");
      const needle = evalNode(args[0], ctx);
      if (isFormulaError(needle)) return needle;
      const rowIdx = toNumber(evalNode(args[2], ctx));
      if (isFormulaError(rowIdx)) return rowIdx;
      const exact = args[3] ? !toBoolean(evalNode(args[3], ctx)) : false;
      const ri = Math.trunc(rowIdx) - 1;
      const tableNode = args[1];
      if (tableNode.kind === "range") {
        const sIdx = resolveSheetIndex(ctx, tableNode.sheet);
        if (sIdx < 0) return errVal("#REF!");
        const b = resolveEffectiveRangeBounds(ctx, sIdx, tableNode);
        const height = b.eri - b.sri + 1;
        if (ri < 0 || ri >= height) return errVal("#REF!");
        const lookupRow = b.sri;
        const retRow = b.sri + ri;
        const rowMap = ctx.sources[sIdx].getRowMap?.();
        if (rowMap) {
          const topCells = rowMap[lookupRow]?.cells;
          let best = -1;
          if (topCells) {
            const cols = getPopulatedColNumbers(topCells, b.sci, b.eci);
            for (const c of cols) {
              const v = evalCellByCoord(ctx, sIdx, lookupRow, c);
              const cmp = compareScalars(v, needle);
              if (cmp === 0) {
                return evalCellByCoord(ctx, sIdx, retRow, c) ?? null;
              }
              if (!exact && cmp <= 0) best = c;
            }
          }
          if (compareScalars(null, needle) === 0) {
            for (let c = b.sci; c <= b.eci; c++) {
              if (topCells?.[c] === undefined) {
                return evalCellByCoord(ctx, sIdx, retRow, c) ?? null;
              }
            }
          }
          if (!exact) {
            if (compareScalars(null, needle) <= 0) {
              for (let c = b.eci; c > best && c >= b.sci; c--) {
                if (topCells?.[c] === undefined) {
                  best = c;
                  break;
                }
              }
            }
            if (best >= 0) return evalCellByCoord(ctx, sIdx, retRow, best) ?? null;
          }
          return errVal("#N/A");
        }
        let best = -1;
        for (let c = b.sci; c <= b.eci; c++) {
          const v = evalCellByCoord(ctx, sIdx, lookupRow, c);
          const cmp = compareScalars(v, needle);
          if (cmp === 0) return evalCellByCoord(ctx, sIdx, retRow, c) ?? null;
          if (!exact && cmp <= 0) best = c;
        }
        if (best >= 0) return evalCellByCoord(ctx, sIdx, retRow, best) ?? null;
        return errVal("#N/A");
      }
      const table = evalRangeMatrix(ctx, tableNode);
      if (isFormulaError(table)) return table;
      if (ri < 0 || ri >= table.length) return errVal("#REF!");
      const topRow = table[0] ?? [];
      for (let c = 0; c < topRow.length; c++) {
        if (compareScalars(topRow[c], needle) === 0) {
          return table[ri]?.[c] ?? null;
        }
      }
      if (!exact) {
        let best = -1;
        for (let c = 0; c < topRow.length; c++) {
          if (compareScalars(topRow[c], needle) <= 0) best = c;
        }
        if (best >= 0) return table[ri]?.[best] ?? null;
      }
      return errVal("#N/A");
    }
    case "XLOOKUP": {
      if (args.length < 3) return errVal("#VALUE!");
      const needle = evalNode(args[0], ctx);
      if (isFormulaError(needle)) return needle;
      const lookupNode = args[1];
      const retNode = args[2];
      if (lookupNode.kind === "range") {
        const lIdx = resolveSheetIndex(ctx, lookupNode.sheet);
        if (lIdx >= 0) {
          const lb = resolveEffectiveRangeBounds(ctx, lIdx, lookupNode);
          const width = lb.eci - lb.sci + 1;
          const rowMap = ctx.sources[lIdx].getRowMap?.();
          let matchedIdx = -1;
          if (rowMap) {
            const rows = getPopulatedRowNumbers(rowMap, lb.sri, lb.eri);
            for (const r of rows) {
              const cells = rowMap[r]?.cells;
              if (!cells) continue;
              const cols = getPopulatedColNumbers(cells, lb.sci, lb.eci);
              for (const c of cols) {
                if (compareScalars(evalCellByCoord(ctx, lIdx, r, c), needle) === 0) {
                  matchedIdx = (r - lb.sri) * width + (c - lb.sci);
                  break;
                }
              }
              if (matchedIdx >= 0) break;
            }
            if (matchedIdx < 0 && compareScalars(null, needle) === 0) {
              for (let r = lb.sri; r <= lb.eri && matchedIdx < 0; r++) {
                const cells = rowMap[r]?.cells;
                for (let c = lb.sci; c <= lb.eci; c++) {
                  if (cells?.[c] === undefined) {
                    matchedIdx = (r - lb.sri) * width + (c - lb.sci);
                    break;
                  }
                }
              }
            }
          } else {
            for (let r = lb.sri; r <= lb.eri && matchedIdx < 0; r++) {
              for (let c = lb.sci; c <= lb.eci; c++) {
                if (compareScalars(evalCellByCoord(ctx, lIdx, r, c), needle) === 0) {
                  matchedIdx = (r - lb.sri) * width + (c - lb.sci);
                  break;
                }
              }
            }
          }
          if (matchedIdx >= 0) {
            if (retNode.kind === "range") {
              const rIdx = resolveSheetIndex(ctx, retNode.sheet);
              if (rIdx < 0) return errVal("#REF!");
              const rWidth = retNode.eci - retNode.sci + 1;
              const rHeight = retNode.eri - retNode.sri + 1;
              const dr = Math.floor(matchedIdx / rWidth);
              const dc = matchedIdx % rWidth;
              if (dr >= rHeight) return null;
              return evalCellByCoord(ctx, rIdx, retNode.sri + dr, retNode.sci + dc) ?? null;
            }
            return matchedIdx === 0 ? evalNode(retNode, ctx) : null;
          }
          return args[3] ? evalNode(args[3], ctx) : errVal("#N/A");
        }
      }
      const lookup = collectFlatValues(ctx, [lookupNode]);
      const ret = collectFlatValues(ctx, [retNode]);
      for (let i = 0; i < lookup.length; i++) {
        if (compareScalars(lookup[i], needle) === 0) {
          return ret[i] ?? null;
        }
      }
      return args[3] ? evalNode(args[3], ctx) : errVal("#N/A");
    }
    case "INDEX": {
      if (args.length < 2) return errVal("#VALUE!");
      const rNum = toNumber(evalNode(args[1], ctx));
      if (isFormulaError(rNum)) return rNum;
      const cNum = args[2] ? toNumber(evalNode(args[2], ctx)) : 1;
      if (isFormulaError(cNum)) return cNum;
      const r = Math.trunc(rNum) - 1;
      const c = Math.trunc(cNum) - 1;
      const refNode = args[0];
      if (refNode.kind === "range") {
        const sIdx = resolveSheetIndex(ctx, refNode.sheet);
        if (sIdx < 0) return errVal("#REF!");
        const height = refNode.eri - refNode.sri + 1;
        const width = refNode.eci - refNode.sci + 1;
        if (r < 0 || r >= height || c < 0 || c >= width) return errVal("#REF!");
        return evalCellByCoord(ctx, sIdx, refNode.sri + r, refNode.sci + c) ?? null;
      }
      const v = evalNode(refNode, ctx);
      if (isFormulaError(v)) return v;
      if (r !== 0 || c !== 0) return errVal("#REF!");
      return v ?? null;
    }
    case "MATCH": {
      if (args.length < 2) return errVal("#VALUE!");
      const needle = evalNode(args[0], ctx);
      if (isFormulaError(needle)) return needle;
      const matchType = args[2] ? toNumber(evalNode(args[2], ctx)) : 1;
      if (isFormulaError(matchType)) return matchType;
      const rangeNode = args[1];
      if (rangeNode.kind === "range") {
        const sIdx = resolveSheetIndex(ctx, rangeNode.sheet);
        if (sIdx < 0) return errVal("#N/A");
        const b = resolveEffectiveRangeBounds(ctx, sIdx, rangeNode);
        const width = b.eci - b.sci + 1;
        const rowMap = ctx.sources[sIdx].getRowMap?.();
        if (matchType === 0) {
          const pred = compileCriteriaPredicate(needle);
          if (rowMap) {
            const rows = getPopulatedRowNumbers(rowMap, b.sri, b.eri);
            for (const r of rows) {
              const cells = rowMap[r]?.cells;
              if (!cells) continue;
              const cols = getPopulatedColNumbers(cells, b.sci, b.eci);
              for (const c of cols) {
                if (pred(evalCellByCoord(ctx, sIdx, r, c))) {
                  return (r - b.sri) * width + (c - b.sci) + 1;
                }
              }
            }
            if (pred(null)) {
              for (let r = b.sri; r <= b.eri; r++) {
                const cells = rowMap[r]?.cells;
                for (let c = b.sci; c <= b.eci; c++) {
                  if (cells?.[c] === undefined) {
                    return (r - b.sri) * width + (c - b.sci) + 1;
                  }
                }
              }
            }
            return errVal("#N/A");
          }
          for (let r = b.sri; r <= b.eri; r++) {
            for (let c = b.sci; c <= b.eci; c++) {
              if (pred(evalCellByCoord(ctx, sIdx, r, c))) {
                return (r - b.sri) * width + (c - b.sci) + 1;
              }
            }
          }
          return errVal("#N/A");
        }
        let best = -1;
        if (rowMap) {
          const rows = getPopulatedRowNumbers(rowMap, b.sri, b.eri);
          for (const r of rows) {
            const cells = rowMap[r]?.cells;
            if (!cells) continue;
            const cols = getPopulatedColNumbers(cells, b.sci, b.eci);
            for (const c of cols) {
              const cmp = compareScalars(evalCellByCoord(ctx, sIdx, r, c), needle);
              const idx = (r - b.sri) * width + (c - b.sci);
              if (matchType > 0 && cmp <= 0) best = idx;
              if (matchType < 0 && cmp >= 0) best = idx;
            }
          }
          const nullCmp = compareScalars(null, needle);
          if ((matchType > 0 && nullCmp <= 0) || (matchType < 0 && nullCmp >= 0)) {
            for (let r = b.eri; r >= b.sri; r--) {
              const cells = rowMap[r]?.cells;
              for (let c = b.eci; c >= b.sci; c--) {
                const idx = (r - b.sri) * width + (c - b.sci);
                if (idx <= best) return best >= 0 ? best + 1 : errVal("#N/A");
                if (cells?.[c] === undefined) {
                  best = idx;
                  return best + 1;
                }
              }
            }
          }
        } else {
          for (let r = b.sri; r <= b.eri; r++) {
            for (let c = b.sci; c <= b.eci; c++) {
              const cmp = compareScalars(evalCellByCoord(ctx, sIdx, r, c), needle);
              const idx = (r - b.sri) * width + (c - b.sci);
              if (matchType > 0 && cmp <= 0) best = idx;
              if (matchType < 0 && cmp >= 0) best = idx;
            }
          }
        }
        return best >= 0 ? best + 1 : errVal("#N/A");
      }
      const vals = collectFlatValues(ctx, [rangeNode]);
      if (matchType === 0) {
        const pred = compileCriteriaPredicate(needle);
        for (let i = 0; i < vals.length; i++) {
          if (pred(vals[i])) return i + 1;
        }
        return errVal("#N/A");
      }
      let best = -1;
      for (let i = 0; i < vals.length; i++) {
        const cmp = compareScalars(vals[i], needle);
        if (matchType > 0 && cmp <= 0) best = i;
        if (matchType < 0 && cmp >= 0) best = i;
      }
      return best >= 0 ? best + 1 : errVal("#N/A");
    }

    // --- Text ---
    case "CONCAT":
    case "CONCATENATE": {
      const vals = collectFlatValues(ctx, args);
      for (const v of vals) {
        if (isFormulaError(v)) return v;
      }
      return vals.map((v) => toStringValue(v)).join("");
    }
    case "TEXTJOIN": {
      if (args.length < 3) return errVal("#VALUE!");
      const delim = toStringValue(evalNode(args[0], ctx));
      const ignoreEmpty = toBoolean(evalNode(args[1], ctx));
      if (isFormulaError(ignoreEmpty)) return ignoreEmpty;
      const vals = collectFlatValues(ctx, args.slice(2));
      const parts: string[] = [];
      for (const v of vals) {
        if (isFormulaError(v)) return v;
        const s = toStringValue(v);
        if (ignoreEmpty && s === "") continue;
        parts.push(s);
      }
      return parts.join(delim);
    }
    case "LEFT": {
      const s = toStringValue(evalNode(args[0], ctx));
      const n = args[1] ? toNumber(evalNode(args[1], ctx)) : 1;
      if (isFormulaError(n)) return n;
      return n < 0 ? errVal("#VALUE!") : s.slice(0, Math.trunc(n));
    }
    case "RIGHT": {
      const s = toStringValue(evalNode(args[0], ctx));
      const n = args[1] ? toNumber(evalNode(args[1], ctx)) : 1;
      if (isFormulaError(n)) return n;
      if (n < 0) return errVal("#VALUE!");
      return Math.trunc(n) === 0 ? "" : s.slice(-Math.trunc(n));
    }
    case "MID": {
      if (args.length < 3) return errVal("#VALUE!");
      const s = toStringValue(evalNode(args[0], ctx));
      const start = toNumber(evalNode(args[1], ctx));
      const count = toNumber(evalNode(args[2], ctx));
      if (isFormulaError(start)) return start;
      if (isFormulaError(count)) return count;
      if (start < 1 || count < 0) return errVal("#VALUE!");
      return s.slice(Math.trunc(start) - 1, Math.trunc(start) - 1 + Math.trunc(count));
    }
    case "LEN": {
      const s = toStringValue(evalNode(args[0], ctx));
      return s.length;
    }
    case "TRIM": {
      const s = toStringValue(evalNode(args[0], ctx));
      return s.trim().replace(/\s+/g, " ");
    }
    case "UPPER": {
      return toStringValue(evalNode(args[0], ctx)).toUpperCase();
    }
    case "LOWER": {
      return toStringValue(evalNode(args[0], ctx)).toLowerCase();
    }

    // --- Date & Time ---
    case "TODAY":
      ctx.volatileHit = true;
      return formatIsoDate(new Date());
    case "NOW":
      ctx.volatileHit = true;
      return formatIsoDateTime(new Date());
    case "DATE": {
      if (args.length < 3) return errVal("#VALUE!");
      const y = toNumber(evalNode(args[0], ctx));
      const m = toNumber(evalNode(args[1], ctx));
      const d = toNumber(evalNode(args[2], ctx));
      if (isFormulaError(y)) return y;
      if (isFormulaError(m)) return m;
      if (isFormulaError(d)) return d;
      return formatIsoDate(new Date(Math.trunc(y), Math.trunc(m) - 1, Math.trunc(d)));
    }
    case "YEAR": {
      const d = parseDateValue(evalNode(args[0], ctx));
      return d ? d.getFullYear() : errVal("#VALUE!");
    }
    case "MONTH": {
      const d = parseDateValue(evalNode(args[0], ctx));
      return d ? d.getMonth() + 1 : errVal("#VALUE!");
    }
    case "DAY": {
      const d = parseDateValue(evalNode(args[0], ctx));
      return d ? d.getDate() : errVal("#VALUE!");
    }
    case "DAYS": {
      if (args.length < 2) return errVal("#VALUE!");
      const end = parseDateValue(evalNode(args[0], ctx));
      const start = parseDateValue(evalNode(args[1], ctx));
      if (!end || !start) return errVal("#VALUE!");
      const endUtc = Date.UTC(end.getFullYear(), end.getMonth(), end.getDate());
      const startUtc = Date.UTC(start.getFullYear(), start.getMonth(), start.getDate());
      return Math.round((endUtc - startUtc) / 86400000);
    }

    default:
      return errVal("#NAME?");
  }
}

function evalNode(node: AstNode, ctx: EvalContext): FormulaScalar {
  switch (node.kind) {
    case "num":
      return node.value;
    case "str":
      return node.value;
    case "bool":
      return node.value;
    case "err":
      return errVal(node.code);
    case "cell": {
      const sIdx = resolveSheetIndex(ctx, node.sheet);
      if (sIdx < 0) return errVal("#REF!");
      return evalCellByCoord(ctx, sIdx, node.row, node.col);
    }
    case "range":
      return errVal("#VALUE!");
    case "unary": {
      const v = evalNode(node.expr, ctx);
      if (isFormulaError(v)) return v;
      const n = toNumber(v);
      if (isFormulaError(n)) return n;
      if (node.op === "-") return -n;
      if (node.op === "%") return n / 100;
      return n;
    }
    case "binary": {
      const left = evalNode(node.left, ctx);
      if (isFormulaError(left)) return left;
      const right = evalNode(node.right, ctx);
      if (isFormulaError(right)) return right;

      if (node.op === "&") {
        return toStringValue(left) + toStringValue(right);
      }

      if (["=", "<>", "<", "<=", ">", ">="].includes(node.op)) {
        const cmp = compareScalars(left, right);
        switch (node.op) {
          case "=":
            return cmp === 0;
          case "<>":
            return cmp !== 0;
          case "<":
            return cmp < 0;
          case "<=":
            return cmp <= 0;
          case ">":
            return cmp > 0;
          case ">=":
            return cmp >= 0;
        }
      }

      const ln = toNumber(left);
      if (isFormulaError(ln)) return ln;
      const rn = toNumber(right);
      if (isFormulaError(rn)) return rn;
      switch (node.op) {
        case "+":
          return ln + rn;
        case "-":
          return ln - rn;
        case "*":
          return ln * rn;
        case "/":
          return rn === 0 ? errVal("#DIV/0!") : ln / rn;
        case "^": {
          const res = Math.pow(ln, rn);
          return Number.isFinite(res) ? res : errVal("#NUM!");
        }
        default:
          return errVal("#VALUE!");
      }
    }
    case "call":
      return evalFunction(node.name, node.args, ctx);
  }
}

// ============================================================================
// Public API
// ============================================================================

export function evaluateWorkbookFormula(
  formulaText: string,
  sheets: XSpreadsheetData | ReadonlyArray<FormulaSheetSource>,
  sheetIndex: number,
  evalCache?: Map<string, FormulaScalar>,
  visiting?: Set<string>,
): FormulaScalar {
  if (!formulaText) return "";
  const trimmed = formulaText.trim();
  if (!trimmed.startsWith("=")) return formulaText;
  const expr = trimmed.slice(1).trim();
  if (!expr) return "";

  const sources = adaptSheetsToFormulaSources(sheets);
  const ctx: EvalContext = {
    sources,
    sheetIndex,
    evalCache: evalCache ?? new Map<string, FormulaScalar>(),
    visiting: visiting ?? new Set<string>(),
    volatileHit: false,
  };

  try {
    const entry = getAstEntry(expr);
    if (entry.isVolatile) ctx.volatileHit = true;
    return evalNode(entry.node, ctx);
  } catch {
    return errVal("#VALUE!");
  }
}

export function evaluateSheetCell(
  sheets: XSpreadsheetData | ReadonlyArray<FormulaSheetSource>,
  sheetIndex: number,
  rowIndex: number,
  colIndex: number,
  evalCache?: Map<string, FormulaScalar>,
  visiting?: Set<string>,
): FormulaScalar {
  const sources = adaptSheetsToFormulaSources(sheets);
  const ctx: EvalContext = {
    sources,
    sheetIndex,
    evalCache: evalCache ?? new Map<string, FormulaScalar>(),
    visiting: visiting ?? new Set<string>(),
    volatileHit: false,
  };
  return evalCellByCoord(ctx, sheetIndex, rowIndex, colIndex);
}

export function formatFormulaValue(val: FormulaScalar): string {
  if (val === null || val === undefined) return "";
  if (isFormulaError(val)) return val.error;
  if (typeof val === "boolean") return val ? "TRUE" : "FALSE";
  if (typeof val === "number") {
    if (!Number.isFinite(val)) return "#NUM!";
    // Avoid floating point noise like 0.30000000000000004
    const rounded = Math.round(val * 1e10) / 1e10;
    return String(rounded);
  }
  return String(val);
}

/**
 * Installs the unified formula evaluator & autocomplete catalog into
 * `x-data-spreadsheet` via the Vite transform hook (`window.__websheetXSpreadsheet`).
 * Registration is idempotent under React 19 StrictMode.
 */
export function installXSpreadsheetFormulaHook(
  getDataProxies: () => ReadonlyArray<XSpreadsheetDataProxy>,
  getFrameEvalCache: () => Map<string, FormulaScalar>,
): () => void {
  const hooks = getXSpreadsheetHooks();
  if (!hooks) return () => {};

  // Idempotently repopulate formulas catalog for editor Suggest & toolbar Σ dropdown
  hooks.formulas.length = 0;
  for (const key of Object.keys(hooks.formulaMap)) {
    delete hooks.formulaMap[key];
  }
  for (const entry of FORMULA_CATALOG) {
    const item = {
      key: entry.name,
      title: () => entry.name,
      render: (ary: unknown[]) => ary.join(","),
    };
    hooks.formulas.push(item);
    hooks.formulaMap[entry.name] = item;
  }

  let lastVersion = hooks.dataVersion;
  let lastProxies: ReadonlyArray<XSpreadsheetDataProxy> | null = null;
  let cachedSources: ReadonlyArray<FormulaSheetSource> | null = null;
  const displayCaches: Map<number, string>[] = [];

  hooks.setEvaluator((rawText, dataProxy, rowIndex, colIndex) => {
    if (!rawText || typeof rawText !== "string" || !rawText.startsWith("=")) {
      return rawText ?? "";
    }
    const currentHooks = getXSpreadsheetHooks();
    const currentVersion = currentHooks ? currentHooks.dataVersion : lastVersion;
    const cache = getFrameEvalCache();
    if (currentVersion !== lastVersion) {
      cache.clear();
      displayCaches.length = 0;
      cachedSources = null;
      lastProxies = null;
      lastVersion = currentVersion;
    }

    const proxies = getDataProxies();
    if (cachedSources === null || proxies !== lastProxies) {
      cachedSources = adaptDataProxies(proxies);
      lastProxies = proxies;
    }

    const sheetIndex = proxies.indexOf(dataProxy);
    if (sheetIndex < 0) {
      return formatFormulaValue(
        evaluateWorkbookFormula(rawText, adaptDataProxies([dataProxy]), 0, cache),
      );
    }

    const canPack = rowIndex >= 0 && colIndex >= 0 && colIndex < PACKED_COL_STRIDE;
    const packedKey = canPack ? rowIndex * PACKED_COL_STRIDE + colIndex : -1;
    let sheetDisplayCache = displayCaches[sheetIndex];
    if (canPack && sheetDisplayCache) {
      const cachedDisplay = sheetDisplayCache.get(packedKey);
      if (cachedDisplay !== undefined) return cachedDisplay;
    }

    const key = `${sheetIndex}:${rowIndex}:${colIndex}`;
    const cachedVal = cache.get(key);
    if (cachedVal !== undefined) {
      const display = formatFormulaValue(cachedVal);
      if (canPack) {
        if (!sheetDisplayCache) {
          sheetDisplayCache = new Map<number, string>();
          displayCaches[sheetIndex] = sheetDisplayCache;
        }
        sheetDisplayCache.set(packedKey, display);
      }
      return display;
    }

    const trimmed = rawText.trim();
    const expr = trimmed.slice(1).trim();
    if (!expr) return "";

    const visiting = new Set<string>([key]);
    const ctx: EvalContext = {
      sources: cachedSources,
      sheetIndex,
      evalCache: cache,
      visiting,
      volatileHit: false,
    };
    let val: FormulaScalar;
    try {
      const entry = getAstEntry(expr);
      if (entry.isVolatile) ctx.volatileHit = true;
      val = evalNode(entry.node, ctx);
    } catch {
      val = errVal("#VALUE!");
    }

    const isVolatile = ctx.volatileHit;
    if (!isVolatile) {
      cache.set(key, val);
    }
    const display = formatFormulaValue(val);
    if (!isVolatile && canPack) {
      if (!sheetDisplayCache) {
        sheetDisplayCache = new Map<number, string>();
        displayCaches[sheetIndex] = sheetDisplayCache;
      }
      sheetDisplayCache.set(packedKey, display);
    }
    return display;
  });

  return () => {
    hooks.setEvaluator(null);
  };
}

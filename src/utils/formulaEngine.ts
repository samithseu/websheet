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
  | { kind: "range"; sheet?: string; sri: number; sci: number; eri: number; eci: number }
  | { kind: "unary"; op: "+" | "-" | "%"; expr: AstNode }
  | { kind: "binary"; op: string; left: AstNode; right: AstNode }
  | { kind: "call"; name: string; args: AstNode[] };

const AST_CACHE_LIMIT = 2000;
const astCache = new Map<string, AstNode>();

export function clearFormulaAstCache(): void {
  astCache.clear();
}

function unquoteSheetName(raw: string): string {
  if (raw.startsWith("'") && raw.endsWith("'")) {
    return raw.slice(1, -1).replace(/''/g, "'");
  }
  return raw;
}

function parseCellRefParts(ref: string): { row: number; col: number } | null {
  const cleaned = ref.replace(/\$/g, "").toUpperCase();
  const m = /^([A-Z]{1,3})(\d{1,7})$/.exec(cleaned);
  if (!m) return null;
  try {
    const decoded = XLSX.utils.decode_cell(cleaned);
    if (decoded.r < 0 || decoded.c < 0) return null;
    return { row: decoded.r, col: decoded.c };
  } catch {
    return null;
  }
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
        const a = parseCellRefParts(aStr);
        const b = parseCellRefParts(bStr);
        if (!a || !b) return { kind: "err", code: "#REF!" };
        return {
          kind: "range",
          sheet: sheetName,
          sri: Math.min(a.row, b.row),
          sci: Math.min(a.col, b.col),
          eri: Math.max(a.row, b.row),
          eci: Math.max(a.col, b.col),
        };
      }
      const startRef = parseCellRefParts(rest);
      if (!startRef) return { kind: "err", code: "#REF!" };
      if (this.peek().type === "colon") {
        this.next();
        const endTok = this.next();
        const endRefStr = endTok.value.includes("!")
          ? (endTok.value.split("!").pop() ?? "")
          : endTok.value;
        const endRef = parseCellRefParts(endRefStr);
        if (!endRef) return { kind: "err", code: "#REF!" };
        return {
          kind: "range",
          sheet: sheetName,
          sri: Math.min(startRef.row, endRef.row),
          sci: Math.min(startRef.col, endRef.col),
          eri: Math.max(startRef.row, endRef.row),
          eci: Math.max(startRef.col, endRef.col),
        };
      }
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

      const cellRef = parseCellRefParts(tok.value);
      if (cellRef) {
        if (this.peek().type === "colon") {
          this.next();
          const endTok = this.next();
          const endRef = parseCellRefParts(endTok.value);
          if (!endRef) return { kind: "err", code: "#REF!" };
          return {
            kind: "range",
            sri: Math.min(cellRef.row, endRef.row),
            sci: Math.min(cellRef.col, endRef.col),
            eri: Math.max(cellRef.row, endRef.row),
            eci: Math.max(cellRef.col, endRef.col),
          };
        }
        return { kind: "cell", row: cellRef.row, col: cellRef.col };
      }

      return { kind: "err", code: "#NAME?" };
    }

    return { kind: "err", code: "#VALUE!" };
  }
}

function getAst(formula: string): AstNode {
  const cached = astCache.get(formula);
  if (cached) {
    astCache.delete(formula);
    astCache.set(formula, cached);
    return cached;
  }
  const ast = new Parser(tokenize(formula)).parse();
  astCache.set(formula, ast);
  if (astCache.size > AST_CACHE_LIMIT) {
    const oldest = astCache.keys().next().value;
    if (oldest !== undefined) astCache.delete(oldest);
  }
  return ast;
}

// ============================================================================
// Sheet Source Adapter (Zero-Copy for DataProxy[] or XSpreadsheetData)
// ============================================================================

function normalizeSources(
  sheets: XSpreadsheetData | ReadonlyArray<FormulaSheetSource>,
): ReadonlyArray<FormulaSheetSource> {
  if (sheets.length === 0) return [];
  const first = sheets[0] as FormulaSheetSource | XSpreadsheetData[number];
  if (typeof (first as FormulaSheetSource).getCell === "function") {
    return sheets as ReadonlyArray<FormulaSheetSource>;
  }
  return (sheets as XSpreadsheetData).map((sheet) => ({
    name: sheet.name,
    getCell: (row: number, col: number) => sheet.rows?.[row]?.cells?.[col],
  }));
}

function adaptDataProxies(proxies: ReadonlyArray<XSpreadsheetDataProxy>): FormulaSheetSource[] {
  return proxies.map((p) => ({
    name: p.name,
    getCell: (row: number, col: number) => p.getCell(row, col),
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

function matchCriteria(cellVal: FormulaScalar, criteria: FormulaScalar): boolean {
  if (typeof criteria === "number" || typeof criteria === "boolean") {
    return compareScalars(cellVal, criteria) === 0;
  }
  const critStr = toStringValue(criteria);
  const opMatch = /^(<=|>=|<>|<|>|=)(.*)$/.exec(critStr);
  if (opMatch) {
    const op = opMatch[1];
    const rhsRaw = opMatch[2];
    const rhsNum = Number(rhsRaw);
    const rhs: FormulaScalar = rhsRaw !== "" && Number.isFinite(rhsNum) ? rhsNum : rhsRaw;
    const cmp = compareScalars(cellVal, rhs);
    switch (op) {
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
  // Wildcard matching (* and ?)
  if (critStr.includes("*") || critStr.includes("?")) {
    const escaped = critStr
      .replace(/[.+^${}()|[\]\\]/g, "\\$&")
      .replace(/\*/g, ".*")
      .replace(/\?/g, ".");
    const re = new RegExp(`^${escaped}$`, "i");
    return re.test(toStringValue(cellVal));
  }
  return toStringValue(cellVal).toLowerCase() === critStr.toLowerCase();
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
  const formula = rawText.startsWith("=") ? rawText : cell.formula ? `=${cell.formula}` : "";

  let result: FormulaScalar;
  if (formula) {
    ctx.visiting.add(key);
    try {
      result = evalNode(getAst(formula.slice(1)), { ...ctx, sheetIndex: sheetIdx });
    } finally {
      ctx.visiting.delete(key);
    }
  } else if (rawText === "") {
    result =
      cell.value !== undefined && cell.value !== null && cell.value !== ""
        ? (cell.value as FormulaScalar)
        : null;
  } else {
    const trimmed = rawText.trim();
    if (trimmed.toUpperCase() === "TRUE") result = true;
    else if (trimmed.toUpperCase() === "FALSE") result = false;
    else {
      const n = Number(trimmed);
      result = trimmed !== "" && Number.isFinite(n) ? n : rawText;
    }
  }

  ctx.evalCache.set(key, result);
  return result;
}

function evalRangeMatrix(ctx: EvalContext, node: AstNode): FormulaScalar[][] | FormulaError {
  if (node.kind === "range") {
    const sIdx = resolveSheetIndex(ctx, node.sheet);
    if (sIdx < 0) return errVal("#REF!");
    const rows: FormulaScalar[][] = [];
    for (let r = node.sri; r <= node.eri; r++) {
      const row: FormulaScalar[] = [];
      for (let c = node.sci; c <= node.eci; c++) {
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
      for (let r = arg.sri; r <= arg.eri; r++) {
        for (let c = arg.sci; c <= arg.eci; c++) {
          out.push(evalCellByCoord(ctx, sIdx, r, c));
        }
      }
    } else {
      out.push(evalNode(arg, ctx));
    }
  }
  return out;
}

function collectNumbers(ctx: EvalContext, args: AstNode[]): number[] | FormulaError {
  const nums: number[] = [];
  for (const arg of args) {
    if (arg.kind === "range") {
      const sIdx = resolveSheetIndex(ctx, arg.sheet);
      if (sIdx < 0) return errVal("#REF!");
      for (let r = arg.sri; r <= arg.eri; r++) {
        for (let c = arg.sci; c <= arg.eci; c++) {
          const val = evalCellByCoord(ctx, sIdx, r, c);
          if (isFormulaError(val)) return val;
          if (typeof val === "number" && Number.isFinite(val)) nums.push(val);
        }
      }
    } else {
      const val = evalNode(arg, ctx);
      if (isFormulaError(val)) return val;
      if (typeof val === "number" && Number.isFinite(val)) nums.push(val);
      else if (typeof val === "boolean") nums.push(val ? 1 : 0);
      else if (typeof val === "string" && val.trim() !== "") {
        const n = Number(val);
        if (Number.isFinite(n)) nums.push(n);
      }
    }
  }
  return nums;
}

function evalFunction(name: string, args: AstNode[], ctx: EvalContext): FormulaScalar {
  switch (name) {
    // --- Math & Trig ---
    case "SUM": {
      const nums = collectNumbers(ctx, args);
      if (isFormulaError(nums)) return nums;
      return nums.reduce((acc, n) => acc + n, 0);
    }
    case "PRODUCT": {
      const nums = collectNumbers(ctx, args);
      if (isFormulaError(nums)) return nums;
      return nums.length === 0 ? 0 : nums.reduce((acc, n) => acc * n, 1);
    }
    case "SUMIF": {
      if (args.length < 2) return errVal("#VALUE!");
      const condRange = evalRangeMatrix(ctx, args[0]);
      if (isFormulaError(condRange)) return condRange;
      const crit = evalNode(args[1], ctx);
      if (isFormulaError(crit)) return crit;
      const sumRange = args[2] ? evalRangeMatrix(ctx, args[2]) : condRange;
      if (isFormulaError(sumRange)) return sumRange;
      let total = 0;
      for (let r = 0; r < condRange.length; r++) {
        for (let c = 0; c < condRange[r].length; c++) {
          if (matchCriteria(condRange[r][c], crit)) {
            const sv = sumRange[r]?.[c];
            if (typeof sv === "number" && Number.isFinite(sv)) total += sv;
          }
        }
      }
      return total;
    }
    case "SUMIFS": {
      if (args.length < 3 || (args.length - 1) % 2 !== 0) return errVal("#VALUE!");
      const sumRange = evalRangeMatrix(ctx, args[0]);
      if (isFormulaError(sumRange)) return sumRange;
      const pairs: Array<{ range: FormulaScalar[][]; crit: FormulaScalar }> = [];
      for (let i = 1; i < args.length; i += 2) {
        const cr = evalRangeMatrix(ctx, args[i]);
        if (isFormulaError(cr)) return cr;
        const cv = evalNode(args[i + 1], ctx);
        if (isFormulaError(cv)) return cv;
        pairs.push({ range: cr, crit: cv });
      }
      let total = 0;
      for (let r = 0; r < sumRange.length; r++) {
        for (let c = 0; c < sumRange[r].length; c++) {
          if (pairs.every((p) => matchCriteria(p.range[r]?.[c] ?? null, p.crit))) {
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
      const nums = collectNumbers(ctx, args);
      if (isFormulaError(nums)) return nums;
      if (nums.length === 0) return errVal("#DIV/0!");
      return nums.reduce((acc, n) => acc + n, 0) / nums.length;
    }
    case "AVERAGEIF": {
      if (args.length < 2) return errVal("#VALUE!");
      const condRange = evalRangeMatrix(ctx, args[0]);
      if (isFormulaError(condRange)) return condRange;
      const crit = evalNode(args[1], ctx);
      if (isFormulaError(crit)) return crit;
      const avgRange = args[2] ? evalRangeMatrix(ctx, args[2]) : condRange;
      if (isFormulaError(avgRange)) return avgRange;
      let total = 0;
      let count = 0;
      for (let r = 0; r < condRange.length; r++) {
        for (let c = 0; c < condRange[r].length; c++) {
          if (matchCriteria(condRange[r][c], crit)) {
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
      const nums = collectNumbers(ctx, args);
      if (isFormulaError(nums)) return nums;
      return nums.length === 0 ? 0 : Math.min(...nums);
    }
    case "MAX": {
      const nums = collectNumbers(ctx, args);
      if (isFormulaError(nums)) return nums;
      return nums.length === 0 ? 0 : Math.max(...nums);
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
      const vals = collectFlatValues(ctx, args);
      return vals.filter((v) => typeof v === "number" && Number.isFinite(v)).length;
    }
    case "COUNTA": {
      const vals = collectFlatValues(ctx, args);
      return vals.filter((v) => v !== null && v !== "").length;
    }
    case "COUNTBLANK": {
      const vals = collectFlatValues(ctx, args);
      return vals.filter((v) => v === null || v === "").length;
    }
    case "COUNTIF": {
      if (args.length < 2) return errVal("#VALUE!");
      const vals = collectFlatValues(ctx, [args[0]]);
      const crit = evalNode(args[1], ctx);
      if (isFormulaError(crit)) return crit;
      return vals.filter((v) => !isFormulaError(v) && matchCriteria(v, crit)).length;
    }
    case "COUNTIFS": {
      if (args.length < 2 || args.length % 2 !== 0) return errVal("#VALUE!");
      const pairs: Array<{ range: FormulaScalar[][]; crit: FormulaScalar }> = [];
      for (let i = 0; i < args.length; i += 2) {
        const cr = evalRangeMatrix(ctx, args[i]);
        if (isFormulaError(cr)) return cr;
        const cv = evalNode(args[i + 1], ctx);
        if (isFormulaError(cv)) return cv;
        pairs.push({ range: cr, crit: cv });
      }
      const base = pairs[0].range;
      let count = 0;
      for (let r = 0; r < base.length; r++) {
        for (let c = 0; c < base[r].length; c++) {
          if (pairs.every((p) => matchCriteria(p.range[r]?.[c] ?? null, p.crit))) {
            count++;
          }
        }
      }
      return count;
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
      const vals = collectFlatValues(ctx, args);
      for (const v of vals) {
        if (v === null || v === "") continue;
        const b = toBoolean(v);
        if (isFormulaError(b)) return b;
        if (!b) return false;
      }
      return true;
    }
    case "OR": {
      const vals = collectFlatValues(ctx, args);
      let any = false;
      for (const v of vals) {
        if (v === null || v === "") continue;
        const b = toBoolean(v);
        if (isFormulaError(b)) return b;
        if (b) any = true;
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
      const table = evalRangeMatrix(ctx, args[1]);
      if (isFormulaError(table)) return table;
      const colIdx = toNumber(evalNode(args[2], ctx));
      if (isFormulaError(colIdx)) return colIdx;
      const exact = args[3] ? !toBoolean(evalNode(args[3], ctx)) : false;
      const ci = Math.trunc(colIdx) - 1;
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
      const table = evalRangeMatrix(ctx, args[1]);
      if (isFormulaError(table)) return table;
      const rowIdx = toNumber(evalNode(args[2], ctx));
      if (isFormulaError(rowIdx)) return rowIdx;
      const exact = args[3] ? !toBoolean(evalNode(args[3], ctx)) : false;
      const ri = Math.trunc(rowIdx) - 1;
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
      const lookup = collectFlatValues(ctx, [args[1]]);
      const ret = collectFlatValues(ctx, [args[2]]);
      for (let i = 0; i < lookup.length; i++) {
        if (compareScalars(lookup[i], needle) === 0) {
          return ret[i] ?? null;
        }
      }
      return args[3] ? evalNode(args[3], ctx) : errVal("#N/A");
    }
    case "INDEX": {
      if (args.length < 2) return errVal("#VALUE!");
      const arr = evalRangeMatrix(ctx, args[0]);
      if (isFormulaError(arr)) return arr;
      const rNum = toNumber(evalNode(args[1], ctx));
      if (isFormulaError(rNum)) return rNum;
      const cNum = args[2] ? toNumber(evalNode(args[2], ctx)) : 1;
      if (isFormulaError(cNum)) return cNum;
      const r = Math.trunc(rNum) - 1;
      const c = Math.trunc(cNum) - 1;
      if (r < 0 || r >= arr.length || c < 0 || c >= (arr[r]?.length ?? 0)) {
        return errVal("#REF!");
      }
      return arr[r][c] ?? null;
    }
    case "MATCH": {
      if (args.length < 2) return errVal("#VALUE!");
      const needle = evalNode(args[0], ctx);
      if (isFormulaError(needle)) return needle;
      const vals = collectFlatValues(ctx, [args[1]]);
      const matchType = args[2] ? toNumber(evalNode(args[2], ctx)) : 1;
      if (isFormulaError(matchType)) return matchType;
      if (matchType === 0) {
        for (let i = 0; i < vals.length; i++) {
          if (matchCriteria(vals[i], needle)) return i + 1;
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
      return formatIsoDate(new Date());
    case "NOW":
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

  const sources = normalizeSources(sheets);
  const ctx: EvalContext = {
    sources,
    sheetIndex,
    evalCache: evalCache ?? new Map<string, FormulaScalar>(),
    visiting: visiting ?? new Set<string>(),
  };

  try {
    return evalNode(getAst(expr), ctx);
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
  const sources = normalizeSources(sheets);
  const ctx: EvalContext = {
    sources,
    sheetIndex,
    evalCache: evalCache ?? new Map<string, FormulaScalar>(),
    visiting: visiting ?? new Set<string>(),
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

  hooks.setEvaluator((rawText, dataProxy, rowIndex, colIndex) => {
    if (!rawText || typeof rawText !== "string" || !rawText.startsWith("=")) {
      return rawText ?? "";
    }
    const proxies = getDataProxies();
    const sheetIndex = proxies.indexOf(dataProxy);
    if (sheetIndex < 0) {
      return formatFormulaValue(
        evaluateWorkbookFormula(rawText, adaptDataProxies([dataProxy]), 0, getFrameEvalCache()),
      );
    }
    const key = `${sheetIndex}:${rowIndex}:${colIndex}`;
    const cache = getFrameEvalCache();
    const cached = cache.get(key);
    if (cached !== undefined) {
      return formatFormulaValue(cached);
    }
    const visiting = new Set<string>([key]);
    const sources = adaptDataProxies(proxies);
    const val = evaluateWorkbookFormula(rawText, sources, sheetIndex, cache, visiting);
    cache.set(key, val);
    return formatFormulaValue(val);
  });

  return () => {
    hooks.setEvaluator(null);
  };
}

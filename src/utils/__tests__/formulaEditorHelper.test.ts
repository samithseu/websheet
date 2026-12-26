import { describe, it, expect } from "vite-plus/test";
import { FORMULA_BY_NAME, FORMULA_CATALOG, resolveActiveParamIndex } from "../formulaCatalog";
import {
  cycleReferenceAbsoluteMode,
  findRefTokenAtCaret,
  getActiveFormulaCall,
  getFormulaAutocompleteContext,
  isCaretAwaitingFormulaOperand,
  replaceFormulaRangeAtCaret,
  tokenizeFormulaForHighlight,
} from "../formulaEditorHelper";

describe("formulaCatalog structured metadata", () => {
  it("defines params and returns on all 58 catalog entries", () => {
    expect(FORMULA_CATALOG.length).toBeGreaterThanOrEqual(55);
    for (const entry of FORMULA_CATALOG) {
      expect(Array.isArray(entry.params)).toBe(true);
      expect(typeof entry.returns).toBe("string");
      expect(entry.returns.length).toBeGreaterThan(0);
    }
  });

  it("resolves active param indices for repeating, variadic, fixed, and zero-arg functions", () => {
    const sumifs = FORMULA_BY_NAME.get("SUMIFS")!;
    expect(resolveActiveParamIndex(sumifs, 0)).toBe(0);
    expect(resolveActiveParamIndex(sumifs, 1)).toBe(1);
    expect(resolveActiveParamIndex(sumifs, 2)).toBe(2);
    expect(resolveActiveParamIndex(sumifs, 3)).toBe(1);
    expect(resolveActiveParamIndex(sumifs, 4)).toBe(2);

    const sum = FORMULA_BY_NAME.get("SUM")!;
    expect(resolveActiveParamIndex(sum, 9)).toBe(1);

    const abs = FORMULA_BY_NAME.get("ABS")!;
    expect(resolveActiveParamIndex(abs, 0)).toBe(0);
    expect(resolveActiveParamIndex(abs, 2)).toBe(-1);

    const today = FORMULA_BY_NAME.get("TODAY")!;
    expect(resolveActiveParamIndex(today, 0)).toBe(-1);
  });
});

describe("formulaEditorHelper", () => {
  it("tokenizes losslessly and keeps repeated reference colors stable", () => {
    const formula = "=SUM(A1:A5)+AVERAGE(A1:A5, Sheet2!B2)";
    const res = tokenizeFormulaForHighlight(formula, formula.length);
    expect(res.tokens.map((t) => t.text).join("")).toBe(formula);

    const refTokens = res.tokens.filter((t) => t.kind === "ref");
    expect(refTokens.length).toBe(3);
    expect(refTokens[0].refColorIndex).toBe(0);
    expect(refTokens[1].refColorIndex).toBe(0);
    expect(refTokens[2].refColorIndex).toBe(1);

    const lastParen = res.tokens[res.tokens.length - 1];
    expect(lastParen.kind).toBe("paren");
    expect(lastParen.parenMatch).toBe("matched");
  });

  it("distinguishes TRUE() function from TRUE boolean literal and handles error literals", () => {
    const fnRes = tokenizeFormulaForHighlight("=TRUE()");
    expect(fnRes.tokens[1].kind).toBe("fn");

    const boolRes = tokenizeFormulaForHighlight("=IF(A1, TRUE, FALSE)");
    const boolTokens = boolRes.tokens.filter((t) => t.kind === "bool");
    expect(boolTokens.map((t) => t.text)).toEqual(["TRUE", "FALSE"]);

    const errRes = tokenizeFormulaForHighlight("=#DIV/0!+#N/A");
    expect(errRes.tokens.filter((t) => t.kind === "error").map((t) => t.text)).toEqual([
      "#DIV/0!",
      "#N/A",
    ]);
  });

  it("detects nested active formula calls and ignores commas inside string literals", () => {
    const nested = '=IF(SUM(A1:A5)>10, "Yes, ok", "No")';
    const insideSum = getActiveFormulaCall(nested, 12);
    expect(insideSum?.entry.name).toBe("SUM");
    expect(insideSum?.argIndex).toBe(0);
    expect(insideSum?.activeParamIndex).toBe(0);

    const insideString = getActiveFormulaCall(nested, 24);
    expect(insideString?.entry.name).toBe("IF");
    expect(insideString?.argIndex).toBe(1);
    expect(insideString?.activeParamIndex).toBe(1);
  });

  it("excludes sheet refs, ranges, and absolute markers from autocomplete", () => {
    expect(getFormulaAutocompleteContext("=SUM(A1:C", 9)).toBeNull();
    expect(getFormulaAutocompleteContext("=SUM($A", 7)).toBeNull();
    expect(getFormulaAutocompleteContext("=Sheet2!A", 9)).toBeNull();
    expect(getFormulaAutocompleteContext('="SU', 4)).toBeNull();

    const ctx = getFormulaAutocompleteContext("=AVE", 4);
    expect(ctx?.query).toBe("AVE");
    expect(ctx?.matches[0].name).toBe("AVERAGE");
  });

  it("decodes lowercase full-column and escaped-apostrophe sheet references", () => {
    const res = tokenizeFormulaForHighlight("=SUM(a:b)+SUM('Bob''s Sheet'!C1:D4)");
    expect(res.references).toHaveLength(2);
    expect(res.references[0].range).toMatchObject({ sci: 0, eci: 1, isFullCol: true });
    expect(res.references[1].sheetName).toBe("Bob's Sheet");
    expect(res.references[1].range).toMatchObject({ sri: 0, sci: 2, eri: 3, eci: 3 });
  });

  it("cycles F4 reference modes including escaped sheet prefixes, ranges, full cols, and full rows", () => {
    const r0 = "'Bob''s Sheet'!A1:B10";
    const r1 = cycleReferenceAbsoluteMode(r0);
    const r2 = cycleReferenceAbsoluteMode(r1);
    const r3 = cycleReferenceAbsoluteMode(r2);
    const r4 = cycleReferenceAbsoluteMode(r3);
    expect(r1).toBe("'Bob''s Sheet'!$A$1:$B$10");
    expect(r2).toBe("'Bob''s Sheet'!A$1:B$10");
    expect(r3).toBe("'Bob''s Sheet'!$A1:$B10");
    expect(r4).toBe(r0);

    expect(cycleReferenceAbsoluteMode("A:D")).toBe("$A:$D");
    expect(cycleReferenceAbsoluteMode("$A:$D")).toBe("A:D");
    expect(cycleReferenceAbsoluteMode("1:10")).toBe("$1:$10");
    expect(cycleReferenceAbsoluteMode("$1:$10")).toBe("1:10");
  });

  it("checks operand awaiting, finds ref token at caret, and splices range text", () => {
    expect(isCaretAwaitingFormulaOperand("=SUM(", 5)).toBe(true);
    expect(isCaretAwaitingFormulaOperand("=A1+", 4)).toBe(true);
    expect(isCaretAwaitingFormulaOperand("=SUM(A1", 7)).toBe(false);

    expect(findRefTokenAtCaret("=SUM(A1:B5)", 7)).toEqual({
      start: 5,
      end: 10,
      text: "A1:B5",
    });

    const replaced = replaceFormulaRangeAtCaret("=SUM(A1)", 5, 7, "A1:C10");
    expect(replaced).toEqual({
      text: "=SUM(A1:C10)",
      caretPos: 11,
      tokenStart: 5,
      tokenEnd: 11,
    });
  });
});

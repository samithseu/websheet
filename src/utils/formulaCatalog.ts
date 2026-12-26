export type FormulaCategory =
  | "Math & Trig"
  | "Statistical"
  | "Logical"
  | "Lookup & Reference"
  | "Text"
  | "Date & Time";

export interface FormulaParamSpec {
  name: string;
  description: string;
  optional?: boolean;
  variadic?: boolean;
}

export interface FormulaCatalogEntry {
  name: string;
  category: FormulaCategory;
  syntax: string;
  description: string;
  example: string;
  template: string;
  params: readonly FormulaParamSpec[];
  /** For repeating parameter groups (e.g. SUMIFS=1, COUNTIFS=0, IFS=0). */
  repeatParamsFrom?: number;
  returns: string;
}

export const FORMULA_CATEGORIES: readonly FormulaCategory[] = [
  "Math & Trig",
  "Statistical",
  "Logical",
  "Lookup & Reference",
  "Text",
  "Date & Time",
];

const ZERO_ARG_FUNCTIONS = new Set(["PI", "TRUE", "FALSE", "TODAY", "NOW"]);

type CatalogTuple = readonly [
  name: string,
  categoryIndex: number,
  syntax: string,
  description: string,
  example: string,
];

const CATALOG_ROWS: readonly CatalogTuple[] = [
  // Math & Trig (0)
  [
    "SUM",
    0,
    "SUM(number1, [number2], ...)",
    "Adds all numeric values in the provided arguments or cell ranges.",
    "=SUM(A1:A10)",
  ],
  [
    "SUMIF",
    0,
    "SUMIF(range, criteria, [sum_range])",
    "Sums cells that meet a single condition.",
    '=SUMIF(A1:A10, ">100", B1:B10)',
  ],
  [
    "SUMIFS",
    0,
    "SUMIFS(sum_range, criteria_range1, criteria1, ...)",
    "Sums cells that meet multiple conditions.",
    '=SUMIFS(C1:C10, A1:A10, "East", B1:B10, ">50")',
  ],
  [
    "PRODUCT",
    0,
    "PRODUCT(number1, [number2], ...)",
    "Multiplies all numbers given as arguments.",
    "=PRODUCT(A1:A4)",
  ],
  ["ABS", 0, "ABS(number)", "Returns the absolute value of a number.", "=ABS(A1)"],
  [
    "ROUND",
    0,
    "ROUND(number, num_digits)",
    "Rounds a number to a specified number of digits.",
    "=ROUND(A1, 2)",
  ],
  [
    "ROUNDUP",
    0,
    "ROUNDUP(number, num_digits)",
    "Rounds a number up, away from zero.",
    "=ROUNDUP(A1, 2)",
  ],
  [
    "ROUNDDOWN",
    0,
    "ROUNDDOWN(number, num_digits)",
    "Rounds a number down, toward zero.",
    "=ROUNDDOWN(A1, 2)",
  ],
  [
    "FLOOR",
    0,
    "FLOOR(number, significance)",
    "Rounds a number down to the nearest multiple of significance.",
    "=FLOOR(14.7, 5)",
  ],
  [
    "CEILING",
    0,
    "CEILING(number, significance)",
    "Rounds a number up to the nearest multiple of significance.",
    "=CEILING(14.2, 5)",
  ],
  ["INT", 0, "INT(number)", "Rounds a number down to the nearest integer.", "=INT(A1)"],
  [
    "MOD",
    0,
    "MOD(number, divisor)",
    "Returns the remainder after dividing number by divisor.",
    "=MOD(10, 3)",
  ],
  [
    "POWER",
    0,
    "POWER(number, power)",
    "Returns the result of a number raised to a power.",
    "=POWER(2, 8)",
  ],
  ["SQRT", 0, "SQRT(number)", "Returns the positive square root of a number.", "=SQRT(A1)"],
  ["PI", 0, "PI()", "Returns the mathematical constant π (3.14159265358979).", "=PI()"],
  // Statistical (1)
  [
    "AVERAGE",
    1,
    "AVERAGE(number1, [number2], ...)",
    "Returns the arithmetic mean of numeric values.",
    "=AVERAGE(B1:B10)",
  ],
  [
    "AVERAGEIF",
    1,
    "AVERAGEIF(range, criteria, [average_range])",
    "Returns the average of cells that meet a single condition.",
    '=AVERAGEIF(A1:A10, ">0", B1:B10)',
  ],
  [
    "MIN",
    1,
    "MIN(number1, [number2], ...)",
    "Returns the smallest numeric value in the arguments.",
    "=MIN(A1:A10)",
  ],
  [
    "MAX",
    1,
    "MAX(number1, [number2], ...)",
    "Returns the largest numeric value in the arguments.",
    "=MAX(A1:A10)",
  ],
  [
    "MEDIAN",
    1,
    "MEDIAN(number1, [number2], ...)",
    "Returns the median (middle value) of the given numbers.",
    "=MEDIAN(A1:A9)",
  ],
  [
    "COUNT",
    1,
    "COUNT(value1, [value2], ...)",
    "Counts the number of cells that contain numbers.",
    "=COUNT(A1:A20)",
  ],
  [
    "COUNTA",
    1,
    "COUNTA(value1, [value2], ...)",
    "Counts the number of non-empty cells.",
    "=COUNTA(A1:A20)",
  ],
  [
    "COUNTBLANK",
    1,
    "COUNTBLANK(range)",
    "Counts the number of empty cells in a range.",
    "=COUNTBLANK(A1:A20)",
  ],
  [
    "COUNTIF",
    1,
    "COUNTIF(range, criteria)",
    "Counts cells within a range that meet a single criterion.",
    '=COUNTIF(A1:A10, "Active")',
  ],
  [
    "COUNTIFS",
    1,
    "COUNTIFS(criteria_range1, criteria1, ...)",
    "Counts cells that satisfy multiple criteria.",
    '=COUNTIFS(A1:A10, "East", B1:B10, ">50")',
  ],
  [
    "RANK",
    1,
    "RANK(number, ref, [order])",
    "Returns the rank of a number in a list of numbers (order 0 or omitted = descending, non-zero = ascending).",
    "=RANK(A2, $A$2:$A$10, 0)",
  ],
  [
    "RANK.EQ",
    1,
    "RANK.EQ(number, ref, [order])",
    "Returns the rank of a number in a list of numbers; tied values receive the same top rank.",
    "=RANK.EQ(A2, $A$2:$A$10, 0)",
  ],
  [
    "RANK.AVG",
    1,
    "RANK.AVG(number, ref, [order])",
    "Returns the rank of a number in a list of numbers; tied values receive their average rank.",
    "=RANK.AVG(A2, $A$2:$A$10, 0)",
  ],
  // Logical (2)
  [
    "IF",
    2,
    "IF(logical_test, value_if_true, [value_if_false])",
    "Returns one value if a condition is TRUE and another if FALSE.",
    '=IF(A1>10, "High", "Low")',
  ],
  [
    "IFS",
    2,
    "IFS(condition1, value1, [condition2, value2], ...)",
    "Checks multiple conditions and returns the value for the first TRUE condition.",
    '=IFS(A1>=90, "A", A1>=80, "B", TRUE, "C")',
  ],
  [
    "AND",
    2,
    "AND(logical1, [logical2], ...)",
    "Returns TRUE if all arguments evaluate to TRUE.",
    "=AND(A1>0, B1<100)",
  ],
  [
    "OR",
    2,
    "OR(logical1, [logical2], ...)",
    "Returns TRUE if any argument evaluates to TRUE.",
    '=OR(A1="Yes", B1="Yes")',
  ],
  ["NOT", 2, "NOT(logical)", "Reverses the boolean value of its argument.", "=NOT(A1=0)"],
  [
    "IFERROR",
    2,
    "IFERROR(value, value_if_error)",
    "Returns value_if_error if value evaluates to an error, otherwise returns value.",
    "=IFERROR(A1/B1, 0)",
  ],
  ["TRUE", 2, "TRUE()", "Returns the logical value TRUE.", "=TRUE()"],
  ["FALSE", 2, "FALSE()", "Returns the logical value FALSE.", "=FALSE()"],
  // Lookup & Reference (3)
  [
    "VLOOKUP",
    3,
    "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])",
    "Searches the first column of a range and returns a value in the same row.",
    "=VLOOKUP(A2, D1:F10, 2, FALSE)",
  ],
  [
    "HLOOKUP",
    3,
    "HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])",
    "Searches the top row of a range and returns a value in the same column.",
    '=HLOOKUP("Q2", A1:E5, 3, FALSE)',
  ],
  [
    "XLOOKUP",
    3,
    "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found])",
    "Searches a range for a match and returns the corresponding item.",
    '=XLOOKUP(A2, D1:D10, E1:E10, "Not Found")',
  ],
  [
    "INDEX",
    3,
    "INDEX(array, row_num, [column_num])",
    "Returns the value at a given row and column position in a range.",
    "=INDEX(A1:C10, 2, 3)",
  ],
  [
    "MATCH",
    3,
    "MATCH(lookup_value, lookup_array, [match_type])",
    "Searches for a specified item in a range and returns its 1-based position.",
    '=MATCH("Apple", A1:A10, 0)',
  ],
  // Text (4)
  [
    "CONCAT",
    4,
    "CONCAT(text1, [text2], ...)",
    "Combines text strings and ranges into a single text string.",
    '=CONCAT(A1, " ", B1)',
  ],
  [
    "CONCATENATE",
    4,
    "CONCATENATE(text1, [text2], ...)",
    "Joins several text strings into one text string.",
    '=CONCATENATE(A1, "-", B1)',
  ],
  [
    "TEXTJOIN",
    4,
    "TEXTJOIN(delimiter, ignore_empty, text1, ...)",
    "Joins text from ranges using a delimiter, optionally skipping empty cells.",
    '=TEXTJOIN(", ", TRUE, A1:A5)',
  ],
  [
    "LEFT",
    4,
    "LEFT(text, [num_chars])",
    "Returns the first characters in a text string.",
    "=LEFT(A1, 3)",
  ],
  [
    "RIGHT",
    4,
    "RIGHT(text, [num_chars])",
    "Returns the last characters in a text string.",
    "=RIGHT(A1, 4)",
  ],
  [
    "MID",
    4,
    "MID(text, start_num, num_chars)",
    "Returns a specific number of characters starting at a 1-based position.",
    "=MID(A1, 2, 3)",
  ],
  ["LEN", 4, "LEN(text)", "Returns the number of characters in a text string.", "=LEN(A1)"],
  [
    "TRIM",
    4,
    "TRIM(text)",
    "Removes extra spaces from text, keeping single spaces between words.",
    "=TRIM(A1)",
  ],
  ["UPPER", 4, "UPPER(text)", "Converts text to uppercase.", "=UPPER(A1)"],
  ["LOWER", 4, "LOWER(text)", "Converts text to lowercase.", "=LOWER(A1)"],
  // Date & Time (5)
  ["TODAY", 5, "TODAY()", "Returns the current local date (YYYY-MM-DD).", "=TODAY()"],
  ["NOW", 5, "NOW()", "Returns the current local date and time.", "=NOW()"],
  [
    "DATE",
    5,
    "DATE(year, month, day)",
    "Constructs an ISO date string from year, month, and day numbers.",
    "=DATE(2026, 12, 23)",
  ],
  ["YEAR", 5, "YEAR(date)", "Returns the 4-digit year of a date value.", "=YEAR(TODAY())"],
  ["MONTH", 5, "MONTH(date)", "Returns the month (1–12) of a date value.", "=MONTH(A1)"],
  ["DAY", 5, "DAY(date)", "Returns the day of the month (1–31) of a date value.", "=DAY(A1)"],
  [
    "DAYS",
    5,
    "DAYS(end_date, start_date)",
    "Returns the number of days between two dates.",
    '=DAYS("2026-12-31", "2026-01-01")',
  ],
];

const p = (
  name: string,
  description: string,
  optional?: boolean,
  variadic?: boolean,
): FormulaParamSpec => {
  const spec: FormulaParamSpec = { name, description };
  if (optional) spec.optional = true;
  if (variadic) spec.variadic = true;
  return spec;
};

interface FormulaParamMeta {
  params: readonly FormulaParamSpec[];
  returns: string;
  repeatParamsFrom?: number;
}

const FORMULA_META: Record<string, FormulaParamMeta> = {
  // Math & Trig
  SUM: {
    params: [
      p("number1", "First number, cell reference, or range to add."),
      p("number2", "Additional numbers or ranges to add.", true, true),
    ],
    returns: "number",
  },
  SUMIF: {
    params: [
      p("range", "Range of cells to evaluate against criteria."),
      p("criteria", 'Condition such as ">100", "East", or a cell reference.'),
      p("sum_range", "Cells to sum; defaults to range if omitted.", true),
    ],
    returns: "number",
  },
  SUMIFS: {
    params: [
      p("sum_range", "Cells to sum when all criteria match."),
      p("criteria_range1", "First range to evaluate."),
      p("criteria1", "Condition to apply to criteria_range1."),
    ],
    repeatParamsFrom: 1,
    returns: "number",
  },
  PRODUCT: {
    params: [
      p("number1", "First number or range to multiply."),
      p("number2", "Additional numbers or ranges to multiply.", true, true),
    ],
    returns: "number",
  },
  ABS: { params: [p("number", "Number whose absolute value is returned.")], returns: "number" },
  ROUND: {
    params: [
      p("number", "Number to round."),
      p("num_digits", "Decimal places (negative rounds left of decimal)."),
    ],
    returns: "number",
  },
  ROUNDUP: {
    params: [
      p("number", "Number to round away from zero."),
      p("num_digits", "Decimal places to keep."),
    ],
    returns: "number",
  },
  ROUNDDOWN: {
    params: [
      p("number", "Number to round toward zero."),
      p("num_digits", "Decimal places to keep."),
    ],
    returns: "number",
  },
  FLOOR: {
    params: [
      p("number", "Value to round down."),
      p("significance", "Multiple to which to round down."),
    ],
    returns: "number",
  },
  CEILING: {
    params: [
      p("number", "Value to round up."),
      p("significance", "Multiple to which to round up."),
    ],
    returns: "number",
  },
  INT: { params: [p("number", "Number to round down to an integer.")], returns: "number" },
  MOD: {
    params: [p("number", "Dividend value."), p("divisor", "Non-zero divisor value.")],
    returns: "number",
  },
  POWER: {
    params: [p("number", "Base number."), p("power", "Exponent to raise the base to.")],
    returns: "number",
  },
  SQRT: { params: [p("number", "Non-negative number.")], returns: "number" },
  PI: { params: [], returns: "number" },
  // Statistical
  AVERAGE: {
    params: [
      p("number1", "First number, cell reference, or range."),
      p("number2", "Additional numbers or ranges.", true, true),
    ],
    returns: "number",
  },
  AVERAGEIF: {
    params: [
      p("range", "Range of cells to test against criteria."),
      p("criteria", 'Condition such as ">0" or "Active".'),
      p("average_range", "Cells to average; defaults to range if omitted.", true),
    ],
    returns: "number",
  },
  MIN: {
    params: [
      p("number1", "First number or range."),
      p("number2", "Additional numbers or ranges.", true, true),
    ],
    returns: "number",
  },
  MAX: {
    params: [
      p("number1", "First number or range."),
      p("number2", "Additional numbers or ranges.", true, true),
    ],
    returns: "number",
  },
  MEDIAN: {
    params: [
      p("number1", "First number or range."),
      p("number2", "Additional numbers or ranges.", true, true),
    ],
    returns: "number",
  },
  COUNT: {
    params: [
      p("value1", "First cell, range, or value to count if numeric."),
      p("value2", "Additional cells, ranges, or values.", true, true),
    ],
    returns: "number",
  },
  COUNTA: {
    params: [
      p("value1", "First cell, range, or value to count if non-empty."),
      p("value2", "Additional cells, ranges, or values.", true, true),
    ],
    returns: "number",
  },
  COUNTBLANK: { params: [p("range", "Range in which to count empty cells.")], returns: "number" },
  COUNTIF: {
    params: [
      p("range", "Range of cells to evaluate."),
      p("criteria", "Condition determining which cells are counted."),
    ],
    returns: "number",
  },
  COUNTIFS: {
    params: [
      p("criteria_range1", "First range to evaluate."),
      p("criteria1", "Condition to apply to criteria_range1."),
    ],
    repeatParamsFrom: 0,
    returns: "number",
  },
  RANK: {
    params: [
      p("number", "Number whose rank you want to find."),
      p("ref", "Range of numbers to compare against."),
      p("order", "0 or omitted = descending; non-zero = ascending.", true),
    ],
    returns: "number",
  },
  "RANK.EQ": {
    params: [
      p("number", "Number whose rank you want to find."),
      p("ref", "Range of numbers to compare against."),
      p("order", "0 or omitted = descending; non-zero = ascending.", true),
    ],
    returns: "number",
  },
  "RANK.AVG": {
    params: [
      p("number", "Number whose rank you want to find."),
      p("ref", "Range of numbers to compare against."),
      p("order", "0 or omitted = descending; non-zero = ascending.", true),
    ],
    returns: "number",
  },
  // Logical
  IF: {
    params: [
      p("logical_test", "Condition that evaluates to TRUE or FALSE."),
      p("value_if_true", "Value returned when the condition is TRUE."),
      p("value_if_false", "Value returned when the condition is FALSE.", true),
    ],
    returns: "any",
  },
  IFS: {
    params: [
      p("condition1", "First logical condition to test."),
      p("value1", "Value returned when condition1 is TRUE."),
    ],
    repeatParamsFrom: 0,
    returns: "any",
  },
  AND: {
    params: [
      p("logical1", "First condition that evaluates to TRUE or FALSE."),
      p("logical2", "Additional conditions to test.", true, true),
    ],
    returns: "boolean",
  },
  OR: {
    params: [
      p("logical1", "First condition that evaluates to TRUE or FALSE."),
      p("logical2", "Additional conditions to test.", true, true),
    ],
    returns: "boolean",
  },
  NOT: { params: [p("logical", "Condition whose boolean value is reversed.")], returns: "boolean" },
  IFERROR: {
    params: [
      p("value", "Expression to check for an error."),
      p("value_if_error", "Value returned if value is an error."),
    ],
    returns: "any",
  },
  TRUE: { params: [], returns: "boolean" },
  FALSE: { params: [], returns: "boolean" },
  // Lookup & Reference
  VLOOKUP: {
    params: [
      p("lookup_value", "Value to search for in the first column."),
      p("table_array", "Range containing lookup and return columns."),
      p("col_index_num", "1-based column number to return."),
      p("range_lookup", "FALSE = exact match; TRUE or omitted = approximate.", true),
    ],
    returns: "any",
  },
  HLOOKUP: {
    params: [
      p("lookup_value", "Value to search for in the first row."),
      p("table_array", "Range containing lookup and return rows."),
      p("row_index_num", "1-based row number to return."),
      p("range_lookup", "FALSE = exact match; TRUE or omitted = approximate.", true),
    ],
    returns: "any",
  },
  XLOOKUP: {
    params: [
      p("lookup_value", "Value to search for."),
      p("lookup_array", "Range to search in."),
      p("return_array", "Range to return a corresponding value from."),
      p("if_not_found", "Fallback value if no match is found.", true),
    ],
    returns: "any",
  },
  INDEX: {
    params: [
      p("array", "Range of cells."),
      p("row_num", "1-based row position within the range."),
      p("column_num", "1-based column position within the range.", true),
    ],
    returns: "any",
  },
  MATCH: {
    params: [
      p("lookup_value", "Value to search for."),
      p("lookup_array", "1D range to search in."),
      p("match_type", "0 = exact; 1 = sorted ascending; -1 = sorted descending.", true),
    ],
    returns: "number",
  },
  // Text
  CONCAT: {
    params: [
      p("text1", "First text string or range to join."),
      p("text2", "Additional text strings or ranges.", true, true),
    ],
    returns: "text",
  },
  CONCATENATE: {
    params: [
      p("text1", "First text string to join."),
      p("text2", "Additional text strings to join.", true, true),
    ],
    returns: "text",
  },
  TEXTJOIN: {
    params: [
      p("delimiter", "Text inserted between each item."),
      p("ignore_empty", "TRUE to skip empty cells."),
      p("text1", "Text strings or ranges to join.", false, true),
    ],
    returns: "text",
  },
  LEFT: {
    params: [
      p("text", "Text string containing characters to extract."),
      p("num_chars", "Number of characters from the start (default 1).", true),
    ],
    returns: "text",
  },
  RIGHT: {
    params: [
      p("text", "Text string containing characters to extract."),
      p("num_chars", "Number of characters from the end (default 1).", true),
    ],
    returns: "text",
  },
  MID: {
    params: [
      p("text", "Text string to extract from."),
      p("start_num", "1-based position of the first character."),
      p("num_chars", "Number of characters to return."),
    ],
    returns: "text",
  },
  LEN: { params: [p("text", "Text string to measure.")], returns: "number" },
  TRIM: { params: [p("text", "Text string to trim extra spaces from.")], returns: "text" },
  UPPER: { params: [p("text", "Text string to convert to uppercase.")], returns: "text" },
  LOWER: { params: [p("text", "Text string to convert to lowercase.")], returns: "text" },
  // Date & Time
  TODAY: { params: [], returns: "date" },
  NOW: { params: [], returns: "datetime" },
  DATE: {
    params: [
      p("year", "4-digit year."),
      p("month", "Month number (1–12)."),
      p("day", "Day of month (1–31)."),
    ],
    returns: "date",
  },
  YEAR: { params: [p("date", "Date string or serial value.")], returns: "number" },
  MONTH: { params: [p("date", "Date string or serial value.")], returns: "number" },
  DAY: { params: [p("date", "Date string or serial value.")], returns: "number" },
  DAYS: {
    params: [p("end_date", "End date value."), p("start_date", "Start date value.")],
    returns: "number",
  },
};

/**
 * Single source of truth for WebSheet's ~55 unified Excel-compatible formulas.
 * Shared by FormulaGuideDialog, FormulaAssistPopover, x-data-spreadsheet autocomplete,
 * and the formula engine registry.
 */
export const FORMULA_CATALOG: readonly FormulaCatalogEntry[] = CATALOG_ROWS.map(
  ([name, catIdx, syntax, description, example]) => {
    const meta = FORMULA_META[name] ?? { params: [], returns: "any" };
    return {
      name,
      category: FORMULA_CATEGORIES[catIdx],
      syntax,
      description,
      example,
      template: ZERO_ARG_FUNCTIONS.has(name) ? `=${name}()` : `=${name}(`,
      params: meta.params,
      ...(meta.repeatParamsFrom !== undefined ? { repeatParamsFrom: meta.repeatParamsFrom } : {}),
      returns: meta.returns,
    };
  },
);

export const FORMULA_BY_NAME: ReadonlyMap<string, FormulaCatalogEntry> = new Map(
  FORMULA_CATALOG.map((entry) => [entry.name.toUpperCase(), entry]),
);

export function resolveActiveParamIndex(entry: FormulaCatalogEntry, argIndex: number): number {
  if (entry.params.length === 0 || argIndex < 0) return -1;
  if (argIndex < entry.params.length) return argIndex;
  if (entry.repeatParamsFrom !== undefined) {
    const groupLen = entry.params.length - entry.repeatParamsFrom;
    if (groupLen > 0) {
      return entry.repeatParamsFrom + ((argIndex - entry.repeatParamsFrom) % groupLen);
    }
  }
  if (entry.params[entry.params.length - 1].variadic) {
    return entry.params.length - 1;
  }
  return -1;
}

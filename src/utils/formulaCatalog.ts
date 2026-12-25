export type FormulaCategory =
  | "Math & Trig"
  | "Statistical"
  | "Logical"
  | "Lookup & Reference"
  | "Text"
  | "Date & Time";

export interface FormulaCatalogEntry {
  name: string;
  category: FormulaCategory;
  syntax: string;
  description: string;
  example: string;
  template: string;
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

/**
 * Single source of truth for WebSheet's ~55 unified Excel-compatible formulas.
 * Shared by FormulaGuideDialog, x-data-spreadsheet autocomplete (Suggest),
 * and the formula engine registry.
 */
export const FORMULA_CATALOG: readonly FormulaCatalogEntry[] = CATALOG_ROWS.map(
  ([name, catIdx, syntax, description, example]) => ({
    name,
    category: FORMULA_CATEGORIES[catIdx],
    syntax,
    description,
    example,
    template: ZERO_ARG_FUNCTIONS.has(name) ? `=${name}()` : `=${name}(`,
  }),
);

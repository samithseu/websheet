import type { XSpreadsheetData } from "./spreadsheetConverter";

export interface SampleTemplate {
  id: string;
  name: string;
  description: string;
  filename: string;
  data: XSpreadsheetData;
}

type BorderSide = [string, string];
const border = (t: BorderSide, b: BorderSide, l: BorderSide, r: BorderSide) => ({
  top: t,
  bottom: b,
  left: l,
  right: r,
});
const thin = (color: string): BorderSide => ["thin", color];
const med = (color: string): BorderSide => ["medium", color];

const colsFromWidths = (widths: readonly number[]) =>
  Object.fromEntries(widths.map((width, i) => [i, { width }]));

const rowsFromAoA = (
  entries: ReadonlyArray<
    readonly [rowIdx: number, cells: ReadonlyArray<string>, styleIdx?: number | readonly number[]]
  >,
) => {
  const out: XSpreadsheetData[number]["rows"] = {};
  for (const [r, texts, styleIdx] of entries) {
    const cells: Record<number, { text: string; style?: number }> = {};
    texts.forEach((text, c) => {
      const style = Array.isArray(styleIdx) ? styleIdx[c] : styleIdx;
      cells[c] = style !== undefined ? { text, style } : { text };
    });
    out[r] = { cells };
  }
  return out;
};

const BUDGET_BORDER_DARK = border(
  thin("#a1a1aa"),
  thin("#a1a1aa"),
  thin("#a1a1aa"),
  thin("#a1a1aa"),
);
const BUDGET_BORDER_HDR = border(thin("#d4d4d8"), med("#71717a"), thin("#d4d4d8"), thin("#d4d4d8"));
const BUDGET_BORDER_DATA = border(
  thin("#e4e4e7"),
  thin("#e4e4e7"),
  thin("#d4d4d8"),
  thin("#d4d4d8"),
);
const BUDGET_BORDER_TOTAL = border(
  thin("#a1a1aa"),
  med("#71717a"),
  thin("#d4d4d8"),
  thin("#d4d4d8"),
);

export const SAMPLE_TEMPLATES: SampleTemplate[] = [
  {
    id: "monthly-budget",
    name: "Monthly Budget",
    description: "Personal income and expense tracker with formulas",
    filename: "Monthly_Budget.xlsx",
    data: [
      {
        name: "Summary",
        merges: ["A1:D1", "A3:D3", "A10:D10"],
        cols: colsFromWidths([180, 120, 120, 140]),
        styles: [
          {
            font: { bold: true, size: 12 },
            bgcolor: "#f4f4f5",
            color: "#18181b",
            align: "left",
            border: BUDGET_BORDER_DARK,
          },
          {
            font: { bold: true, size: 10 },
            bgcolor: "#e4e4e7",
            color: "#27272a",
            align: "left",
            border: BUDGET_BORDER_DARK,
          },
          {
            font: { bold: true, size: 10 },
            bgcolor: "#fafafa",
            color: "#3f3f46",
            align: "left",
            border: BUDGET_BORDER_HDR,
          },
          {
            font: { bold: true, size: 10 },
            bgcolor: "#fafafa",
            color: "#3f3f46",
            align: "right",
            border: BUDGET_BORDER_HDR,
          },
          { align: "left", border: BUDGET_BORDER_DATA },
          { align: "right", border: BUDGET_BORDER_DATA },
          {
            font: { bold: true, size: 10 },
            bgcolor: "#fafafa",
            color: "#18181b",
            align: "left",
            border: BUDGET_BORDER_TOTAL,
          },
          {
            font: { bold: true, size: 10 },
            bgcolor: "#fafafa",
            color: "#18181b",
            align: "right",
            border: BUDGET_BORDER_TOTAL,
          },
        ],
        rows: {
          ...rowsFromAoA([
            [3, ["Source", "Expected ($)", "Actual ($)", "Difference ($)"], [2, 3, 3, 3]],
            [4, ["Primary Salary", "4500", "4500", "=C5-B5"], [4, 5, 5, 5]],
            [5, ["Freelance & Consulting", "1200", "1450", "=C6-B6"], [4, 5, 5, 5]],
            [6, ["Investments / Dividends", "300", "280", "=C7-B7"], [4, 5, 5, 5]],
            [7, ["Total Income", "=SUM(B5:B7)", "=SUM(C5:C7)", "=C8-B8"], [6, 7, 7, 7]],
            [10, ["Category", "Budget ($)", "Actual ($)", "Remaining ($)"], [2, 3, 3, 3]],
            [11, ["Rent / Mortgage", "1800", "1800", "=B12-C12"], [4, 5, 5, 5]],
            [12, ["Groceries & Dining", "600", "645", "=B13-C13"], [4, 5, 5, 5]],
            [13, ["Utilities & Internet", "250", "230", "=B14-C14"], [4, 5, 5, 5]],
            [14, ["Transportation / Fuel", "200", "190", "=B15-C15"], [4, 5, 5, 5]],
            [15, ["Entertainment & Hobbies", "250", "310", "=B16-C16"], [4, 5, 5, 5]],
            [16, ["Total Expenses", "=SUM(B12:B16)", "=SUM(C12:C16)", "=B17-C17"], [6, 7, 7, 7]],
            [18, ["Net Savings", "=B8-B17", "=C8-C17", "=C19-B19"], [6, 7, 7, 7]],
          ]),
          0: {
            cells: { 0: { text: "Monthly Personal Budget & Expenses", merge: [0, 3], style: 0 } },
          },
          2: { cells: { 0: { text: "INCOME", merge: [0, 3], style: 1 } } },
          9: { cells: { 0: { text: "EXPENSES", merge: [0, 3], style: 1 } } },
        },
      },
    ],
  },
  {
    id: "sales-tracker",
    name: "Sales Tracker",
    description: "Quarterly product sales by region with units & revenue",
    filename: "Quarterly_Sales.xlsx",
    data: [
      {
        name: "Q1 Sales",
        merges: ["A1:F1"],
        cols: colsFromWidths([140, 120, 100, 100, 120, 130]),
        rows: {
          ...rowsFromAoA([
            [
              2,
              ["Product", "Region", "Units Sold", "Unit Price", "Total Revenue", "Commission (5%)"],
            ],
            [3, ["MacBook Pro M3", "North America", "42", "1999", "=C4*D4", "=E4*0.05"]],
            [4, ["iPad Air", "Europe", "78", "599", "=C5*D5", "=E5*0.05"]],
            [5, ["Dell XPS 15", "Asia Pacific", "35", "1499", "=C6*D6", "=E6*0.05"]],
            [6, ["Sony WH-1000XM5", "North America", "120", "399", "=C7*D7", "=E7*0.05"]],
            [7, ["Logitech MX Master 3S", "Latin America", "160", "99", "=C8*D8", "=E8*0.05"]],
            [8, ["Totals", "", "=SUM(C4:C8)", "=AVERAGE(D4:D8)", "=SUM(E4:E8)", "=SUM(F4:F8)"]],
          ]),
          0: { cells: { 0: { text: "Quarterly Product Sales Report", merge: [0, 5] } } },
        },
      },
    ],
  },
  {
    id: "student-grades",
    name: "Gradebook Tracker",
    description: "Student test scores, assignment grades, and class averages",
    filename: "Class_Gradebook.xlsx",
    data: [
      {
        name: "Computer Science 101",
        merges: ["A1:G1"],
        cols: colsFromWidths([160, 100, 100, 100, 100, 110, 90]),
        rows: {
          ...rowsFromAoA([
            [
              2,
              [
                "Student Name",
                "Homework (20%)",
                "Midterm (30%)",
                "Project (20%)",
                "Final Exam (30%)",
                "Weighted Average",
                "Passed?",
              ],
            ],
            [
              3,
              [
                "Alice Johnson",
                "95",
                "88",
                "92",
                "94",
                "=B4*0.2+C4*0.3+D4*0.2+E4*0.3",
                '=IF(F4>=70,"YES","NO")',
              ],
            ],
            [
              4,
              [
                "Bob Smith",
                "80",
                "74",
                "85",
                "78",
                "=B5*0.2+C5*0.3+D5*0.2+E5*0.3",
                '=IF(F5>=70,"YES","NO")',
              ],
            ],
            [
              5,
              [
                "Charlie Davis",
                "65",
                "60",
                "70",
                "62",
                "=B6*0.2+C6*0.3+D6*0.2+E6*0.3",
                '=IF(F6>=70,"YES","NO")',
              ],
            ],
            [
              6,
              [
                "Diana Prince",
                "98",
                "95",
                "100",
                "97",
                "=B7*0.2+C7*0.3+D7*0.2+E7*0.3",
                '=IF(F7>=70,"YES","NO")',
              ],
            ],
            [
              7,
              [
                "Evan Wright",
                "72",
                "81",
                "78",
                "85",
                "=B8*0.2+C8*0.3+D8*0.2+E8*0.3",
                '=IF(F8>=70,"YES","NO")',
              ],
            ],
            [
              8,
              [
                "Class Average",
                "=AVERAGE(B4:B8)",
                "=AVERAGE(C4:C8)",
                "=AVERAGE(D4:D8)",
                "=AVERAGE(E4:E8)",
                "=AVERAGE(F4:F8)",
                "",
              ],
            ],
          ]),
          0: { cells: { 0: { text: "CS 101 - Student Performance & Grades", merge: [0, 6] } } },
        },
      },
    ],
  },
];

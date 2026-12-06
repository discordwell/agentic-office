// The golden workbook projection: one fixed SheetProjection value of the FY27 stormwater fixture at draft 0, and its
// X-A and X-B texts, xa.txt and xb.txt, written by hand. renderSheetProjection, with the MCP CallRenderer over the
// workbook tools, must reproduce both byte for byte. README.md beside this file gives the rules the texts follow.
import { readFileSync } from "node:fs";
import type { DraftRev, FileId, StyleClassId } from "@agentic-office/types";
import type {
  RegionView,
  RowLine,
  SheetProjection,
  ShownCell,
} from "../../src/sheet/projection.ts";

const S = (n: number): StyleClassId => `S${n}` as StyleClassId;
const MONEY = "$#,##0";
const CHANGE = "$#,##0;($#,##0)";

function cell(
  at: string,
  shown: string,
  raw: string,
  numberFormat: string,
  style: number,
  formula: string | null = null,
): ShownCell {
  return {
    at,
    shown,
    raw,
    formula,
    numberFormat,
    style: S(style),
    merge: null,
    names: [],
    flags: [],
  };
}
const text = (at: string, s: string, style = 2): ShownCell => cell(at, s, s, "General", style);

/** One data row of Lines: fund, line, FY26, FY27, change, change % shown, and the change's raw ratio. */
type LinesRow = readonly [
  row: number,
  fund: string,
  line: string,
  c: number,
  d: number,
  pct: string,
  raw: string,
];
const LINES_ROWS: readonly LinesRow[] = [
  [5, "General", "Street sweeping", 412_300, 431_000, "4.5%", "0.0454"],
  [6, "Water", "Hydrant flushing", 88_000, 91_500, "4.0%", "0.0398"],
  [7, "Water", "Main breaks, emergency", 240_000, 252_000, "5.0%", "0.05"],
  [8, "Sewer", "Lift station power", 61_750, 64_200, "4.0%", "0.0397"],
  [9, "Storm", "Inlet cleaning", 55_000, 58_300, "6.0%", "0.06"],
];
const dollars = (n: number): string => `$${n.toLocaleString("en-US")}`;

function linesCells(r: LinesRow): ShownCell[] {
  const [row, fund, line, c, d, pct, raw] = r;
  return [
    text(`A${row}`, fund),
    text(`B${row}`, line),
    cell(`C${row}`, dollars(c), String(c), MONEY, 3),
    cell(`D${row}`, dollars(d), String(d), MONEY, 3),
    cell(`E${row}`, dollars(d - c), String(d - c), CHANGE, 4, `=D${row}-C${row}`),
    cell(`F${row}`, pct, raw, "0.0%", 5, `=IF(C${row}=0,"",E${row}/C${row})`),
  ];
}
const rowLine = (row: number, cells: readonly ShownCell[]): RowLine => ({
  row,
  cells: cells.map((c) => ({ col: c.at.replace(/\d+$/u, ""), shown: c.shown, flag: null })),
  hidden: false,
});

const LINES_REGION: RegionView = {
  range: "A4:F212",
  source: "detected",
  table: null,
  header: 4,
  data: { first: 5, last: 211 },
  total: 212,
  columns: [
    {
      col: "A",
      header: "Fund",
      headerStyle: S(1),
      role: "label",
      key: false,
      type: "text",
      style: S(2),
      formula: null,
      fills: null,
      facts: ["list from FundList", "General 61, Water 48, Sewer 52, Storm 46"],
      departures: [],
      rules: [],
    },
    {
      col: "B",
      header: "Line",
      headerStyle: S(1),
      role: "label",
      key: true,
      type: "text",
      style: S(2),
      formula: null,
      fills: null,
      facts: ["207 distinct"],
      departures: [],
      rules: [],
    },
    {
      col: "C",
      header: "FY26 actual",
      headerStyle: S(1),
      role: "input",
      key: false,
      type: "number",
      style: S(3),
      formula: null,
      fills: null,
      facts: ["207 filled"],
      departures: [],
      rules: [],
    },
    {
      col: "D",
      header: "FY27 request",
      headerStyle: S(1),
      role: "input",
      key: false,
      type: "number",
      style: S(3),
      formula: null,
      fills: null,
      facts: ["205 filled", "empty: D88, D141"],
      departures: [],
      rules: [],
    },
    {
      col: "E",
      header: "Change",
      headerStyle: S(1),
      role: "formula",
      key: false,
      type: "number",
      style: S(4),
      formula: "=D5-C5",
      fills: "E5, same to E211",
      facts: [],
      departures: [],
      rules: [],
    },
    {
      col: "F",
      header: "Change %",
      headerStyle: S(1),
      role: "formula",
      key: false,
      type: "number",
      style: S(5),
      formula: '=IF(C5=0,"",E5/C5)',
      fills: "F5, same to F211",
      facts: [],
      departures: ["F87 holds the typed number 0.042"],
      rules: ["red fill when F5>0.1, on F5:F211"],
    },
  ],
  totals: {
    row: 212,
    style: S(6),
    cells: [
      { col: "A", text: "Total", formula: null, shown: "Total" },
      { col: "C", text: null, formula: "=SUM(C5:C211)", shown: "$4,812,300" },
      { col: "D", text: null, formula: "=SUM(D5:D211)", shown: "$5,104,950" },
      { col: "E", text: null, formula: "=D212-C212", shown: "$292,650" },
      { col: "F", text: null, formula: "=E212/C212", shown: "6.1%" },
    ],
  },
};
const A1: ShownCell = { ...text("A1", "FY27 stormwater budget, line items", 1), merge: "A1:F1" };
const A2 = text("A2", "Draft for council, 14 October 2026");
const G2 = text("G2", "Lines");
const H2 = cell("H2", "207", "207", "General", 2, "=COUNTA(B5:B211)");
const HEADERS = ["Fund", "Line", "FY26 actual", "FY27 request", "Change", "Change %"];
const ROW4 = HEADERS.map((h, i) => text(`${"ABCDEF"[i] ?? ""}4`, h, 1));

const RATES_A1 = text("A1", "Rates and assumptions", 1);
const C4: ShownCell = { ...cell("C4", "$6.50", "6.5", "$0.00", 7), names: ["BaseFee"] };
const C5 = cell("C5", "3%", "0.03", "0%", 8);
const SHARES = [
  [7, "General", "40%", "0.4"],
  [8, "Water", "25%", "0.25"],
  [9, "Sewer", "20%", "0.2"],
  [10, "Storm", "15%", "0.15"],
] as const;
const SHARE_CELLS = SHARES.map(
  ([r, fund, pct, raw]) => [text(`A${r}`, fund), cell(`B${r}`, pct, raw, "0%", 8)] as const,
);
const A12 = text("A12", "Source: Finance memo 26-118");

export const GOLDEN_SHEET_PROJECTION: SheetProjection = {
  header: {
    doc: "FY27 stormwater budget.xlsx",
    file: "fy27-stormwater" as FileId,
    draft: 0 as DraftRev,
    sheets: [
      { name: "Lines", state: "visible", used: "A1:H212", layout: "regions" },
      { name: "Rates", state: "visible", used: "A1:D12", layout: "form" },
    ],
    names: [
      { name: "BaseFee", refersTo: "Rates!$C$4", shows: "$6.50" },
      { name: "FundList", refersTo: "Rates!$A$7:$A$10", shows: null },
    ],
    kept: [
      {
        description: 'chart "Fund shares" on Rates, reading Rates!$A$7:$B$10',
        onStructuralEdit: "shifted",
      },
      { description: "1 note on Lines!B140", onStructuralEdit: "shifted" },
    ],
    hidden: [],
    engine: { agreed: 419, formulas: 419, untrusted: [], state: "checked" },
    classes: [
      { id: S(1), label: "header (bold, fill D9E1F2)" },
      { id: S(2), label: "text" },
      { id: S(3), label: "money input ($#,##0, blue font)" },
      { id: S(4), label: "money ($#,##0;($#,##0))" },
      { id: S(5), label: "percent (0.0%)" },
      { id: S(6), label: "total (bold, top border, $#,##0;($#,##0))" },
      { id: S(7), label: "rate input ($0.00, blue font)" },
      { id: S(8), label: "percent input (0%, blue font)" },
    ],
    defaultClass: S(2),
    changedSinceBase: [],
  },
  sheets: [
    {
      view: "regions",
      sheet: "Lines",
      used: "A1:H212",
      frozen: "below row 4",
      narrow: [],
      charts: [],
      notes: [],
      filled: 1_255,
      above: [A1, A2],
      forms: [],
      regions: [LINES_REGION],
      outside: [G2, H2],
      window: {
        first: 5,
        last: 9,
        of: { first: 1, last: 212 },
        columns: HEADERS.map((h, i) => `${"ABCDEF"[i] ?? ""} ${h}`),
        rows: LINES_ROWS.map((r) => rowLine(r[0], linesCells(r))),
      },
      below: [],
      cells: [A1, A2, G2, H2, ...ROW4, ...LINES_ROWS.flatMap(linesCells)],
    },
    {
      view: "regions",
      sheet: "Rates",
      used: "A1:D12",
      frozen: null,
      narrow: [],
      charts: [],
      notes: [],
      filled: 18,
      above: [RATES_A1],
      forms: [
        { label: text("A4", "Base fee per month"), value: C4 },
        { label: text("A5", "Growth assumption"), value: C5 },
      ],
      regions: [
        {
          range: "A6:B11",
          source: "detected",
          table: null,
          header: 6,
          data: { first: 7, last: 10 },
          total: 11,
          columns: [
            {
              col: "A",
              header: "Fund",
              headerStyle: S(1),
              role: "label",
              key: true,
              type: "text",
              style: S(2),
              formula: null,
              fills: null,
              facts: ["name FundList"],
              departures: [],
              rules: [],
            },
            {
              col: "B",
              header: "Share",
              headerStyle: S(1),
              role: "input",
              key: false,
              type: "number",
              style: S(8),
              formula: null,
              fills: null,
              facts: [],
              departures: [],
              rules: [],
            },
          ],
          totals: {
            row: 11,
            style: S(6),
            cells: [
              { col: "A", text: "Total", formula: null, shown: "Total" },
              { col: "B", text: null, formula: "=SUM(B7:B10)", shown: "100%" },
            ],
          },
        },
      ],
      outside: [],
      window: {
        first: 7,
        last: 10,
        of: { first: 1, last: 12 },
        columns: ["A Fund", "B Share"],
        rows: SHARE_CELLS.map(([a, b], i) => rowLine(7 + i, [a, b])),
      },
      below: [A12],
      cells: [
        RATES_A1,
        text("A4", "Base fee per month"),
        C4,
        text("A5", "Growth assumption"),
        C5,
        text("A6", "Fund", 1),
        text("B6", "Share", 1),
        ...SHARE_CELLS.flat(),
        text("A11", "Total", 6),
        cell("B11", "100%", "1", "0%", 8, "=SUM(B7:B10)"),
        A12,
      ],
    },
  ],
  footer: {
    sheets: [
      { sheet: "Rates", complete: true, first: null, last: null, of: null },
      { sheet: "Lines", complete: false, first: 5, last: 9, of: { first: 1, last: 212 } },
    ],
    next: { sheet: "Lines", rows: "10-69" },
  },
};

const golden = (name: string): string =>
  readFileSync(new URL(`./${name}`, import.meta.url), "utf8").replace(/\n$/u, "");
/** The texts without their files' final newline. */
export const goldenXA = (): string => golden("xa.txt");
export const goldenXB = (): string => golden("xb.txt");
export const goldenReceipt = (ask: 1 | 2 | 6 | 7): string => golden(`ask-${ask}.txt`);

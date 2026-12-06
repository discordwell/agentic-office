// Budget lines: a Lines sheet of fund, line, last year's actual and this year's
// request, a change and a change percent filled down as shared formulas, a total row, a frozen header, a highlight, a
// list validation and a note; a Rates sheet with named inputs, a fund table that reads Lines by SUMIF, and its total.
// Departures, when asked, are planted at seeded data rows.
import { absolute, XSheet, type XBook } from "../book.ts";
import { sharedColumn } from "../columns.ts";
import type { DepartureKind, SheetSpec } from "../fixture.ts";
import { draw, FUNDS, lineNames } from "../random.ts";
import type { Family, FamilyDecl } from "./family.ts";

const KINDS: readonly DepartureKind[] = [
  "typed_in_formula_column",
  "empty_in_formula_column",
  "formula_differs",
  "total_partial",
];
const FIRST = 5;

interface Line {
  readonly row: number;
  readonly fund: string;
  readonly name: string;
  readonly fy26: number;
  readonly fy27: number;
}

function ratesSheet(lines: readonly Line[], last: number): XSheet {
  const s = new XSheet("Rates");
  s.put(1, 1, { v: "Rates and fund shares", s: "title" });
  s.line(3, 1, [{ v: "Base fee" }, { v: 120, s: "moneyInput" }]);
  s.line(4, 1, [{ v: "Growth" }, { v: 0.035, s: "percentInput" }]);
  s.line(
    6,
    1,
    ["Fund", "Share", "Requested"].map((v) => ({ v, s: "header" as const })),
  );
  // Dyadic shares, so their SUM is exactly 1 whichever summation an engine uses.
  const shares = [0.375, 0.25, 0.25, 0.125];
  FUNDS.forEach((fund, i) => {
    const r = 7 + i;
    const sum = lines.filter((l) => l.fund === fund).reduce((n, l) => n + l.fy27, 0);
    const f = `SUMIF(Lines!$A$${FIRST}:$A$${last},A${r},Lines!$D$${FIRST}:$D$${last})`;
    s.line(r, 1, [
      { v: fund },
      { v: shares[i] ?? 0, s: "percentInput" },
      { f, v: sum, s: "money" },
    ]);
  });
  const requested = lines.reduce((n, l) => n + l.fy27, 0);
  s.line(11, 1, [
    { v: "Total", s: "header" },
    { f: "SUM(B7:B10)", v: 1, s: "totalPercent" },
    { f: "SUM(C7:C10)", v: requested, s: "total" },
  ]);
  return s;
}

/** Departure rows, distinct and apart from the first and last data rows. */
function plant(spec: SheetSpec, last: number): Map<DepartureKind, number> {
  const d = draw(spec.seed ^ 0x5eed);
  const out = new Map<DepartureKind, number>();
  const used = new Set<number>();
  for (const kind of KINDS.slice(0, spec.departures)) {
    let r = d.int(FIRST + 1, last - 1);
    while (used.has(r)) r = r + 1 > last - 1 ? FIRST + 1 : r + 1;
    used.add(r);
    out.set(kind, r);
  }
  return out;
}

/** Column E: the change, with the planted empty and differing cells. Each row's stored change, and the next shared
 * index. */
function changeColumn(
  s: XSheet,
  lines: readonly Line[],
  dep: ReadonlyMap<DepartureKind, number>,
): [Map<number, number>, number] {
  const empty = dep.get("empty_in_formula_column");
  const differs = dep.get("formula_differs");
  const out = new Map<number, number>();
  for (const l of lines)
    if (l.row !== empty) out.set(l.row, l.row === differs ? l.fy26 - l.fy27 : l.fy27 - l.fy26);
  const rows = lines.map((l) => l.row).filter((r) => r !== empty && r !== differs);
  const si = sharedColumn(
    s,
    {
      col: 5,
      rows,
      text: (r) => `D${r}-C${r}`,
      value: (r) => out.get(r) ?? 0,
      style: "moneySigned",
    },
    0,
  );
  if (differs !== undefined)
    s.put(differs, 5, { f: `C${differs}-D${differs}`, v: out.get(differs) ?? 0, s: "moneySigned" });
  return [out, si];
}

function linesSheet(lines: readonly Line[], dep: ReadonlyMap<DepartureKind, number>): XSheet {
  const last = FIRST + lines.length - 1;
  const total = last + 1;
  const s = new XSheet("Lines");
  s.put(1, 1, { v: "FY27 budget, line items", s: "title" });
  s.put(2, 1, { v: "Draft for council", s: "italic" });
  s.line(2, 7, [{ v: "Lines" }, { f: `COUNTA(B${FIRST}:B${last})`, v: lines.length }]);
  s.merges.push("A1:F1");
  const heads = ["Fund", "Line", "FY26 actual", "FY27 request", "Change", "Change %"];
  s.line(
    4,
    1,
    heads.map((v) => ({ v, s: "header" as const })),
  );
  for (const l of lines)
    s.line(l.row, 1, [
      { v: l.fund },
      { v: l.name },
      { v: l.fy26, s: "moneyInput" },
      { v: l.fy27, s: "moneyInput" },
    ]);
  const [change, si] = changeColumn(s, lines, dep);
  const typed = dep.get("typed_in_formula_column");
  const fy26 = new Map(lines.map((l) => [l.row, l.fy26]));
  const pct = (r: number): number => (change.get(r) ?? 0) / (fy26.get(r) ?? 1);
  const pctRows = lines.map((l) => l.row).filter((r) => r !== typed);
  sharedColumn(
    s,
    {
      col: 6,
      rows: pctRows,
      text: (r) => `IF(C${r}=0,"",E${r}/C${r})`,
      value: pct,
      style: "percent",
    },
    si,
  );
  if (typed !== undefined)
    s.put(typed, 6, { v: Math.round(pct(typed) * 1000) / 1000, s: "percent" });
  const to = dep.has("total_partial") ? last - 1 : last;
  const c = lines.reduce((n, l) => n + l.fy26, 0);
  const dSum = lines.filter((l) => l.row <= to).reduce((n, l) => n + l.fy27, 0);
  const e = [...change.values()].reduce((n, v) => n + v, 0);
  s.line(total, 1, [
    { v: "Total", s: "header" },
    null,
    { f: `SUM(C${FIRST}:C${last})`, v: c, s: "total" },
    { f: `SUM(D${FIRST}:D${to})`, v: dSum, s: "total" },
    { f: `SUM(E${FIRST}:E${last})`, v: e, s: "total" },
    { f: `IF(C${total}=0,"",E${total}/C${total})`, v: e / c, s: "totalPercent" },
  ]);
  s.freeze = { rows: 4, cols: 0 };
  s.conditional.push({ sqref: `F${FIRST}:F${last}`, formula: `F${FIRST}>0.1`, dxf: "alert" });
  s.validations.push({ sqref: `A${FIRST}:A${last}`, type: "list", formula1: "FundList" });
  const noted = FIRST + Math.floor(lines.length / 2);
  s.notes.push({
    ref: `B${noted}`,
    author: "Finance",
    text: "Check against the renewal quote before council.",
  });
  s.cols.push({ min: 2, max: 2, width: 28 }, { min: 3, max: 6, width: 14 });
  return s;
}

const DEPARTURE_COLUMN: Readonly<Record<DepartureKind, string>> = {
  typed_in_formula_column: "F",
  empty_in_formula_column: "E",
  formula_differs: "E",
  total_partial: "D",
};

function declare(lines: readonly Line[], dep: ReadonlyMap<DepartureKind, number>): FamilyDecl {
  const last = FIRST + lines.length - 1;
  const total = last + 1;
  const named = (row: number): { sheet: string; row: number; label: string } => ({
    sheet: "Lines",
    row,
    label: lines[row - FIRST]?.name ?? "",
  });
  return {
    shape: "regular",
    regions: {
      lines: {
        sheet: "Lines",
        range: `A4:F${total}`,
        title: ["A1", "A2"],
        header: { first: 4, last: 4 },
        data: { first: FIRST, last },
        totals: [total],
        key: 2,
        source: "detected",
      },
      inputs: {
        sheet: "Rates",
        range: "A3:B4",
        title: ["A1"],
        header: null,
        data: { first: 3, last: 4 },
        totals: [],
        key: 1,
        source: "form",
      },
      funds: {
        sheet: "Rates",
        range: "A6:C11",
        title: [],
        header: { first: 6, last: 6 },
        data: { first: 7, last: 10 },
        totals: [11],
        key: 1,
        source: "detected",
      },
    },
    rows: Object.fromEntries([
      ["first", named(FIRST)],
      ["last", named(last)],
      ...[...dep.entries()].map(([k, r]) => [k, named(r)] as const),
    ]),
    cells: {
      "total.request": `Lines!D${total}`,
      "total.change": `Lines!E${total}`,
      "rates.base_fee": "Rates!B3",
      "rates.growth": "Rates!B4",
      "lines.count": "Lines!H2",
    },
    codes: [],
    departures: [...dep.entries()].map(([kind, r]) => ({
      kind,
      at: `Lines!${DEPARTURE_COLUMN[kind]}${kind === "total_partial" ? total : r}`,
    })),
  };
}

export const budget: Family = (spec) => {
  const d = draw(spec.seed);
  const n = Math.max(4, spec.rows);
  const last = FIRST + n - 1;
  const dep = plant(spec, last);
  const lines: Line[] = lineNames(d, n).map((name, i) => {
    const fy26 = d.int(30, 900) * 100;
    const fy27 = Math.round((fy26 * (1 + d.int(-3, 9) / 100)) / 50) * 50;
    return { row: FIRST + i, fund: d.pick(FUNDS), name, fy26, fy27 };
  });
  const book: XBook = {
    title: "FY27 budget",
    sheets: [linesSheet(lines, dep), ratesSheet(lines, last)],
    names: [
      { name: "BaseFee", formula: `Rates!${absolute(3, 2, 3, 2)}` },
      { name: "Growth", formula: `Rates!${absolute(4, 2, 4, 2)}` },
      { name: "FundList", formula: `Rates!${absolute(7, 1, 10, 1)}` },
    ],
    date1904: false,
  };
  return { book, ...declare(lines, dep) };
};

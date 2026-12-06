import { describe, expect, test } from "vitest";
import type { SheetReadInput } from "@agentic-office/contracts";
import type { DraftRev, FileId } from "@agentic-office/types";
import { model, row, sheetData } from "../sml/fixtures/book.fixture.ts";
import type { Region, WorkbookModel } from "../sml/model.ts";
import { projectWorkbook, regionsOf, type ReadContext, type ReadResult } from "./index.ts";

const t = (ref: string, s: string): [string, string, string] => [
  ref,
  `<is><t>${s}</t></is>`,
  't="inlineStr"',
];
const n = (ref: string, v: number): [string, string] => [ref, `<v>${v}</v>`];
const f = (ref: string, formula: string, v: number): [string, string] => [
  ref,
  `<f>${formula}</f><v>${v}</v>`,
];

function regions(body: string): { m: WorkbookModel; regions: readonly Region[] } {
  const m = model({ sheets: [{ name: "Data", body }] });
  const sheet = m.sheets[0];
  return { m, regions: sheet === undefined ? [] : regionsOf(sheet, m) };
}

const shape = (r: Region) => ({
  source: r.source,
  range: [r.range.top, r.range.left, r.range.bottom, r.range.right],
  header: r.headerRow,
  data: r.data,
  total: r.totalRow,
});

describe("region detection", () => {
  test("a two-row header over numbers, a label column left of it, a total row, and a note left out", () => {
    const { regions: rs } = regions(
      sheetData(
        row(1, [t("A1", "Table 4: equity")]),
        row(3, [t("B3", "2019/20"), t("C3", "2020/21")]),
        row(4, [t("B4", "Budget"), t("C4", "Budget")]),
        row(5, [t("A5", "Opening balance"), n("B5", 10), n("C5", 20)]),
        row(6, [t("A6", "Increase"), n("B6", 3), n("C6", 4)]),
        row(7, [t("A7", "Total equity"), f("B7", "SUM(B5:B6)", 13), f("C7", "SUM(C5:C6)", 24)]),
        row(8, [t("A8", "Source: council papers")]),
      ),
    );
    expect(rs.map(shape)).toEqual([
      { source: "detected", range: [3, 1, 7, 3], header: 4, data: { first: 5, last: 6 }, total: 7 },
    ]);
    expect(rs[0]?.columns.map((p) => p.header)).toEqual([null, "2019/20 Budget", "2020/21 Budget"]);
  });

  test("label and value pairs beside no table are a form", () => {
    const { regions: rs } = regions(
      sheetData(
        row(1, [t("A1", "Base fee"), n("C1", 6.5)]),
        row(2, [t("A2", "Growth"), n("C2", 0.03)]),
      ),
    );
    expect(rs.map(shape)).toEqual([
      {
        source: "form",
        range: [1, 1, 2, 3],
        header: null,
        data: { first: 1, last: 2 },
        total: null,
      },
    ]);
  });

  test("each break of a formula column is a departure: a typed value, another formula, an empty cell", () => {
    const rows = [row(1, [t("A1", "Item"), t("B1", "Amount"), t("C1", "Double")])];
    for (let r = 2; r <= 12; r++) {
      const c =
        r === 5
          ? n(`C${r}`, 7)
          : r === 7
            ? f(`C${r}`, `B${r}*3`, r * 3)
            : r === 8
              ? null
              : f(`C${r}`, `B${r}*2`, r * 2);
      rows.push(row(r, [t(`A${r}`, `Item ${r}`), n(`B${r}`, r), ...(c === null ? [] : [c])]));
    }
    const { regions: rs } = regions(sheetData(...rows));
    const c = rs[0]?.columns[2];
    expect([c?.role, c?.group?.firstFormula, c?.group?.first.row, c?.group?.last.row]).toEqual([
      "formula",
      "=B2*2",
      2,
      12,
    ]);
    expect(c?.departures.map((d) => [d.kind, d.at.row])).toEqual([
      ["typed_in_formula_column", 5],
      ["formula_differs", 7],
      ["empty_in_formula_column", 8],
    ]);
  });
});

type Entry = readonly [string, string] | null;
/** Items 2 to 12 with an amount in B and C = B*2, except where `at` says. */
function doubled(at: Readonly<Record<number, Entry>>): string {
  const rows = [row(1, [t("A1", "Item"), t("B1", "Amount"), t("C1", "Double")])];
  for (let r = 2; r <= 12; r++) {
    const c = r in at ? (at[r] ?? null) : f(`C${r}`, `B${r}*2`, r * 2);
    rows.push(row(r, [t(`A${r}`, `Item ${r}`), n(`B${r}`, r), ...(c === null ? [] : [c])]));
  }
  return sheetData(...rows);
}

const render: ReadContext["render"] = {
  surface: "mcp",
  call: (tool, input) => `${tool} ${JSON.stringify(input)}`,
  name: (tool) => tool,
  names: (prose) => prose,
};
/** The read's text, then the text of each read its END line names, until one names none. */
function read(m: WorkbookModel, first: SheetReadInput): string {
  const texts: string[] = [];
  let input: SheetReadInput | null = first;
  for (let k = 0; input !== null && k < 10; k++) {
    const r = once(m, input);
    texts.push(r.text);
    input = r.projection.footer.next;
  }
  return texts.join("\n");
}
function once(m: WorkbookModel, input: SheetReadInput): Extract<ReadResult, { ok: true }> {
  const r = projectWorkbook(m, input, {
    doc: "book.xlsx",
    file: "book" as FileId,
    draft: 0 as DraftRev,
    engine: { agreed: 0, formulas: 0, untrusted: [], state: "not_computed" },
    changedSinceBase: [],
    arm: { view: "x_a", classes: true },
    budgetChars: 16_000,
    render,
  });
  if (!r.ok) throw new Error(r.refusal.code);
  return r;
}

describe("a formula column departs at the first and the last data row too", () => {
  test.each([
    ["C12 typed", { 12: n("C12", 99) }, [["typed_in_formula_column", 12]]],
    ["C2 typed", { 2: n("C2", 99) }, [["typed_in_formula_column", 2]]],
    ["C12 empty", { 12: null }, [["empty_in_formula_column", 12]]],
    ["C12 another formula", { 12: f("C12", "B12*3", 36) }, [["formula_differs", 12]]],
    ["C2 another formula", { 2: f("C2", "B2*3", 6) }, [["formula_differs", 2]]],
  ] as const)("%s", (_name, at, departures) => {
    const { regions: rs } = regions(doubled(at));
    const c = rs[0]?.columns[2];
    expect({
      formula: c?.group?.firstFormula,
      fills: [c?.group?.first.row, c?.group?.last.row],
      departures: c?.departures.map((d) => [d.kind, d.at.row]),
    }).toEqual({ formula: "=B2*2", fills: [2, 12], departures });
  });

  test("X-A flags the typed first row and prints the formula written for it", () => {
    const { text } = once(regions(doubled({ 2: n("C2", 99) })).m, {});
    expect(text).toContain("formula =B2*2 in C2, same to C12");
    expect(text).toMatch(/^ {4}2 +\| Item 2 +\| 2 +\| 99 ⚑ typed 99, column C is a formula$/mu);
  });

  test("a running balance's first row, which cannot read the row above, is no departure", () => {
    const balance: Record<number, Entry> = { 2: f("C2", "B2", 2) };
    for (let r = 3; r <= 12; r++) balance[r] = f(`C${r}`, `C${r - 1}+B${r}`, 0);
    const { regions: rs } = regions(doubled(balance));
    const c = rs[0]?.columns[2];
    expect([c?.group?.firstFormula, c?.group?.first.row, c?.departures]).toEqual(["=C2+B3", 3, []]);
  });
});

describe("a read holds every row of a region's total block", () => {
  const body = sheetData(
    row(1, [t("A1", "Item"), t("B1", "Amount")]),
    ...[2, 3, 4, 5, 6].map((r) => row(r, [t(`A${r}`, `Line ${r}`), n(`B${r}`, (r - 1) * 10)])),
    row(7, [t("A7", "Total"), f("B7", "SUM(B2:B6)", 150)]),
    row(8, [t("A8", "Less rebates"), n("B8", -5)]),
    row(9, [t("A9", "Net total"), f("B9", "B7+B8", 145)]),
  );
  const { m, regions: rs } = regions(body);

  test("the region's totals run from row 7 to row 9", () => {
    expect(rs.map((r) => [r.totalRow, r.range.bottom])).toEqual([[7, 9]]);
  });
  test.each([
    ["the map", {}],
    ["a read of the sheet's rows", { sheet: "Data", rows: "1-20" }],
    ["a read of rows 8 to 9", { sheet: "Data", rows: "8-9" }],
  ] as const)("%s, with each read its END line names, prints rows 8 and 9", (_name, input) => {
    const text = read(m, input);
    expect(text).toMatch(/^ +8 +\| Less rebates +\| -5$/mu);
    expect(text).toMatch(/^ +9 +\| Net total +\| =B7\+B8 → 145$/mu);
  });
});

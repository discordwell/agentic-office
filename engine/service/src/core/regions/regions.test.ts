// The lists of a sheet, as a person sees them: where the headings end, which row is the total, and which column is of one formula.
import { expect, test } from "vitest";
import { model, row, sheetData } from "../sml/fixtures/book.fixture.ts";
import type { Region } from "../sml/model.ts";
import { regionsOf } from "./index.ts";

type Cell = string | number | readonly [string, number] | null;
/** The lists of a sheet with these cells, from A on; a formula is given with its result. */
function lists(rows: Readonly<Record<number, readonly Cell[]>>): readonly Region[] {
  const cell = (at: string, v: Exclude<Cell, null>): [string, string, string] =>
    typeof v === "string" ? [at, `<is><t>${v}</t></is>`, 't="inlineStr"'] : typeof v === "number" ? [at, `<v>${v}</v>`, ""] : [at, `<f>${v[0]}</f><v>${v[1]}</v>`, ""];
  const m = model({ sheets: [{ name: "Data", body: sheetData(...Object.entries(rows).map(([r, cells]) => row(Number(r), cells.flatMap((v, k) => (v === null ? [] : [cell(`${"ABC".charAt(k)}${r}`, v)]))))) }] });
  return regionsOf(m.sheets[0]!, m);
}

test("a list has its headings, over two rows too, its rows and its total, and a note above or below is not of it", () => {
  const [r, ...more] = lists({
    1: ["Table 4: equity"], 3: [null, "2019/20", "2020/21"], 4: [null, "Budget", "Budget"], 5: ["Opening balance", 10, 20], 6: ["Increase", 3, 4],
    7: ["Total equity", ["SUM(B5:B6)", 13], ["SUM(C5:C6)", 24]], 8: ["Source: council papers"],
  });
  expect(more).toEqual([]);
  expect(r).toMatchObject({ source: "detected", range: { top: 3, left: 1, bottom: 7, right: 3 }, headerRow: 4, data: { first: 5, last: 6 }, totalRow: 7 });
  expect(r?.columns.map((p) => p.header)).toEqual([null, "2019/20 Budget", "2020/21 Budget"]);
});

test("the rows under a total that go on from it are the list's too", () => {
  const items = Object.fromEntries([2, 3, 4, 5, 6].map((r) => [r, [`Line ${r}`, r]]));
  const [r] = lists({ 1: ["Item", "Amount"], ...items, 7: ["Total", ["SUM(B2:B6)", 20]], 8: ["Less rebates", -5], 9: ["Net total", ["B7+B8", 15]] });
  expect([r?.totalRow, r?.range.bottom]).toEqual([7, 9]);
});

test("words with a figure beside them, under no headings, are a form", () => {
  expect(lists({ 1: ["Base fee", null, 6.5], 2: ["Growth", null, 0.03] })).toMatchObject([{ source: "form", range: { top: 1, left: 1, bottom: 2, right: 3 }, headerRow: null, totalRow: null }]);
});

test("a cell that breaks the one formula of its column is found, on the first and the last row too", () => {
  const column = (at: Readonly<Record<number, Cell>>) => {
    const rows = Object.fromEntries(Array.from({ length: 11 }, (_, k) => k + 2).map((r) => [r, [`Item ${r}`, r, r in at ? at[r]! : ([`B${r}*2`, r * 2] as const)]]));
    const c = lists({ 1: ["Item", "Amount", "Double"], ...rows })[0]?.columns[2];
    return [c?.group?.firstFormula, c?.departures.map((d) => [d.kind, d.at.row])];
  };
  const [typed, empty, other] = ["typed_in_formula_column", "empty_in_formula_column", "formula_differs"];
  expect(column({ 5: 7, 7: ["B7*3", 21], 8: null })).toEqual(["=B2*2", [[typed, 5], [other, 7], [empty, 8]]]);
  expect(column({ 2: 99, 12: null })).toEqual(["=B2*2", [[typed, 2], [empty, 12]]]);
  expect(column({ 2: ["B2*3", 6], 12: ["B12*3", 36] })).toEqual(["=B2*2", [[other, 2], [other, 12]]]);
  // A running balance, whose first row has none above it to read.
  expect(column(Object.fromEntries(Array.from({ length: 11 }, (_, k) => k + 2).map((r) => [r, [r === 2 ? "B2" : `C${r - 1}+B${r}`, 0] as const])))).toEqual(["=C2+B3", []]);
});

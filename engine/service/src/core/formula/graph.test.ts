import { parseA1, type CellAt, type RangeAt, type SheetKey } from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import { ORDER, SHEETS, sheetKey } from "./fixtures/sheets.ts";
import { dependencyGraph, readFormula, type DependencyGraph, type GraphInput } from "./index.ts";

/** "Lines!D212" to a cell of the hand cases' workbook. */
function at(a1: string): CellAt {
  const p = parseA1(a1);
  const sheet = p.ok ? sheetKey(p.sheet ?? "Sheet1") : null;
  if (!p.ok || sheet === null) throw new Error(`not a cell: ${a1}`);
  return { sheet, row: p.range.top, col: p.range.left };
}

const name = (c: CellAt): string =>
  `${SHEETS[c.sheet - 1] ?? "?"}!${String.fromCharCode(64 + c.col)}${c.row}`;
const names = (cells: readonly CellAt[]): string[] => cells.map(name).sort();

function graph(
  formulas: Readonly<Record<string, string>>,
  definedNames: Readonly<Record<string, string>> = {},
  table: GraphInput["table"] = () => null,
): DependencyGraph {
  return dependencyGraph({
    sheets: SHEETS.map((_, i) => (i + 1) as SheetKey),
    formulas: Object.entries(formulas).map(([cell, f]) => ({
      at: at(cell),
      reading: readFormula(f, ORDER),
    })),
    names: Object.entries(definedNames).map(([n, f]) => ({
      name: n,
      scope: null,
      reading: readFormula(f, ORDER),
    })),
    table,
  });
}

const one = (a1: string): readonly CellAt[] => [at(a1)];

describe("the affected set closes over every formula that reads an affected cell", () => {
  it("C1 reads B1, which reads A1 through INDIRECT, so setting A1 reaches C1", () => {
    const g = graph({ "Sheet1!B1": 'INDIRECT("A1")', "Sheet1!C1": "B1*2" });
    expect(names(g.opaque)).toEqual(["Sheet1!B1"]);
    expect(names(g.closure([at("Sheet1!A1"), ...g.opaque]))).toEqual([
      "Sheet1!A1",
      "Sheet1!B1",
      "Sheet1!C1",
    ]);
  });
  it("a total over a range, and a summary on another sheet that reads the total", () => {
    const g = graph({
      "Lines!D212": "SUM(D5:D211)",
      "Summary!B3": "Lines!D212/2",
      "Summary!B4": "Lines!D213",
    });
    expect(names(g.closure(one("Lines!D100")))).toEqual(["Lines!D100", "Lines!D212", "Summary!B3"]);
    expect(names(g.closure(one("Lines!D4")))).toEqual(["Lines!D4"]);
  });
  it("whole columns, whole rows and a 3D reference read every cell they cover", () => {
    const g = graph({
      "Sheet1!A1": "COUNTA(Data!C:C)",
      "Sheet1!A2": "SUM(Data!7:7)",
      "Sheet1!A3": "SUM(Jan:Mar!B2)",
    });
    expect(
      names(g.dependents({ sheet: at("Data!C1").sheet, top: 900, left: 3, bottom: 900, right: 3 })),
    ).toEqual(["Sheet1!A1"]);
    expect(
      names(g.dependents({ sheet: at("Data!A1").sheet, top: 7, left: 26, bottom: 7, right: 26 })),
    ).toEqual(["Sheet1!A2"]);
    expect(names(g.closure(one("Feb!B2")))).toEqual(["Feb!B2", "Sheet1!A3"]);
    expect(names(g.closure(one("Summary!B2")))).toEqual(["Summary!B2"]);
  });
  it("a defined name reads what its formula reads, and a name used twice is no cycle", () => {
    const g = graph({ "Lines!G5": "D5*(1+Growth)+Growth" }, { Growth: "Rates!$C$5" });
    expect(names(g.closure(one("Rates!C5")))).toEqual(["Lines!G5", "Rates!C5"]);
    expect(g.opaque).toEqual([]);
  });
  it("a name or a table the workbook does not define makes its reader opaque", () => {
    const g = graph({ "Sheet1!A1": "Missing*2", "Sheet1!A2": "SUM(Table9[Q1])" });
    expect(names(g.opaque)).toEqual(["Sheet1!A1", "Sheet1!A2"]);
  });
  it("a structured reference reads the cells its table gives", () => {
    const cells: RangeAt = { sheet: at("Data!A1").sheet, top: 2, left: 2, bottom: 9, right: 2 };
    const g = graph({ "Sheet1!A1": "SUM(Table1[Q1])" }, {}, (ref) =>
      ref.table === "Table1" ? [cells] : null,
    );
    expect(names(g.closure(one("Data!B5")))).toEqual(["Data!B5", "Sheet1!A1"]);
    expect(g.precedents(at("Sheet1!A1"))).toEqual([cells]);
  });
  it("a spill's members join through `also`, so a reader of a member is affected", () => {
    const g = graph({ "Sheet1!C2": "_xlfn._xlws.SORT(A2:A9)", "Sheet1!E3": "D3*2" });
    const members = (c: CellAt): CellAt[] => (name(c) === "Sheet1!C2" ? [at("Sheet1!D3")] : []);
    expect(names(g.closure(one("Sheet1!A5"), members))).toEqual([
      "Sheet1!A5",
      "Sheet1!C2",
      "Sheet1!D3",
      "Sheet1!E3",
    ]);
  });
  it("a circular pair ends the closure", () => {
    const g = graph({ "Sheet1!A1": "B1+1", "Sheet1!B1": "A1+1" });
    expect(names(g.closure(one("Sheet1!A1")))).toEqual(["Sheet1!A1", "Sheet1!B1"]);
  });
  it("the readers of a cell come in the order of the formulas, those of a wide range first, each once", () => {
    const g = graph({
      "Sheet1!A9": "SUM(D1:D8)",
      "Sheet1!B9": "D4+D4",
      "Sheet1!C9": "SUM(1:8)",
      "Sheet1!E9": "SUM(D3:D5,D1:D8)",
      "Sheet1!F9": "SUM(C4:D4)-D5",
      "Sheet1!G9": "D5",
    });
    const readers = (a1: string, to = a1): string[] => g.dependents({ sheet: at(a1).sheet, top: at(a1).row, left: at(a1).col, bottom: at(to).row, right: at(to).col }).map(name);
    expect(readers("Sheet1!D4")).toEqual(["Sheet1!C9", "Sheet1!A9", "Sheet1!B9", "Sheet1!E9", "Sheet1!F9"]);
    expect(readers("Sheet1!C5", "Sheet1!D6")).toEqual(["Sheet1!C9", "Sheet1!A9", "Sheet1!E9", "Sheet1!F9", "Sheet1!G9"]);
    expect(g.closure([at("Sheet1!D5"), at("Sheet1!D4")]).map(name)).toEqual(["Sheet1!D5", "Sheet1!D4", "Sheet1!C9", "Sheet1!A9", "Sheet1!E9", "Sheet1!F9", "Sheet1!G9", "Sheet1!B9"]);
  });
  it("circles are the cells that read one another through any chain, and a cell that names itself, in their order", () => {
    const g = graph({
      "Sheet1!A1": "C1",
      "Sheet1!B1": "SUM(A1:A3)",
      "Sheet1!C1": "Lines!B2*2",
      "Sheet1!D1": "B1",
      "Sheet1!E1": "SUM(E1:E4)",
      "Lines!B2": "Sheet1!B1",
      "Lines!C2": "Lines!C3",
    });
    expect(g.circles().map((c) => c.map(name))).toEqual([["Sheet1!A1", "Sheet1!B1", "Sheet1!C1", "Lines!B2"], ["Sheet1!E1"]]);
    expect(graph({ "Sheet1!A1": "SUM(B1:B9)", "Sheet1!B1": "C1", "Sheet1!B2": "B1" }).circles()).toEqual([]);
  });
  it("precedents list what a formula reads, its own sheet filled in", () => {
    const g = graph({ "Lines!E5": "D5-C5" });
    const lines = at("Lines!A1").sheet;
    expect(g.precedents(at("Lines!E5"))).toEqual([
      { sheet: lines, top: 5, left: 4, bottom: 5, right: 4 },
      { sheet: lines, top: 5, left: 3, bottom: 5, right: 3 },
    ]);
  });
});

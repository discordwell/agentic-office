import type { SheetKey } from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import { ORDER } from "./fixtures/sheets.ts";
import { readFormula } from "./index.ts";

const key = (n: number): SheetKey => n as SheetKey;

describe("a formula's references, with sheet names resolved to keys", () => {
  it("cells and ranges carry their sheet, their rows and columns in order, and each bound's $", () => {
    expect(readFormula("A1+Data!$B$2:C$9+'My Sheet'!D4", ORDER).refs).toEqual([
      {
        kind: "cell",
        sheet: null,
        range: { top: 1, left: 1, bottom: 1, right: 1 },
        absolute: [false, false, false, false],
        span: [0, 2],
      },
      {
        kind: "range",
        sheet: key(2),
        range: { top: 2, left: 2, bottom: 9, right: 3 },
        absolute: [true, true, true, false],
        span: [3, 16],
      },
      {
        kind: "cell",
        sheet: key(3),
        range: { top: 4, left: 4, bottom: 4, right: 4 },
        absolute: [false, false, false, false],
        span: [17, 30],
      },
    ]);
  });
  it("an area written bottom-right first reads as the same cells", () => {
    expect(readFormula("B9:A2", ORDER).refs[0]).toMatchObject({
      range: { top: 2, left: 1, bottom: 9, right: 2 },
    });
  });
  it("whole rows and columns, 3D references, names and other workbooks", () => {
    expect(
      readFormula("SUM(3:5,B:D,Jan:Mar!B2,Data!Rate,Growth,[1]Rates!A1,[2]!Fee)", ORDER).refs,
    ).toEqual([
      { kind: "whole_rows", sheet: null, first: 3, last: 5, span: [4, 7] },
      { kind: "whole_cols", sheet: null, first: 2, last: 4, span: [8, 11] },
      {
        kind: "three_d",
        sheets: [key(4), key(6)],
        range: { top: 2, left: 2, bottom: 2, right: 2 },
        span: [12, 22],
      },
      { kind: "name", sheet: key(2), name: "Rate", span: [23, 32] },
      { kind: "name", sheet: null, name: "Growth", span: [33, 39] },
      { kind: "external", book: 1, span: [40, 51] },
      { kind: "external", book: 2, span: [52, 59] },
    ]);
  });
  it("structured references name a table, its columns and its rows", () => {
    expect(
      readFormula(
        "Table1[[#This Row],[Q1]:[Q4]]+Table1[[#Headers],[#Data],[Rate]]+[@Fee]+T[]",
        ORDER,
      ).refs,
    ).toEqual([
      {
        kind: "structured",
        table: "Table1",
        column: "Q1",
        toColumn: "Q4",
        item: "this_row",
        span: [0, 29],
      },
      {
        kind: "structured",
        table: "Table1",
        column: "Rate",
        toColumn: null,
        item: "headers_data",
        span: [30, 63],
      },
      {
        kind: "structured",
        table: null,
        column: "Fee",
        toColumn: null,
        item: "this_row",
        span: [64, 70],
      },
      {
        kind: "structured",
        table: "T",
        column: null,
        toColumn: null,
        item: "data",
        span: [71, 74],
      },
    ]);
  });
  it("a #REF! a delete left reads nothing, and so does a sheet the workbook does not have", () => {
    expect(readFormula("Data!#REF!+#REF!", ORDER)).toMatchObject({ parsed: true, refs: [] });
    expect(readFormula("NoSuchSheet!A1+B2", ORDER)).toMatchObject({ parsed: true, refs: [{ kind: "cell", sheet: null }] });
  });
  it("!A1 in a name is the cell of the sheet that uses it", () => {
    expect(readFormula("!$A$1", ORDER)).toMatchObject({ parsed: true, refs: [{ kind: "cell", sheet: null }] });
  });
});

describe("a formula the core cannot place is parsed: false and read as opaque", () => {
  it.for([
    "SUM(Jan:NoSuchSheet!A1)",
    "'C:\\Docs\\[Rates.xlsx]Rates'!B2",
    "SUM(A1",
    "Table1[[#This Row],[#Totals]]",
  ])("%s", (formula) => {
    expect(readFormula(formula, ORDER)).toEqual({
      parsed: false,
      refs: [],
      functions: [],
      volatile: "indirect",
    });
  });
});

describe("functions are named as the catalog keys them, and volatility follows it", () => {
  it.for([
    ["SUM(A1:A9)", ["SUM"], "none"],
    ["_xlfn.XLOOKUP(A1,B:B,C:C)", ["XLOOKUP"], "none"],
    ["_xlfn._xlws.SORT(A1:A9)+sum(B1)", ["SORT", "SUM"], "none"],
    ["_xlfn.SINGLE(A1:A9)+_xlfn.ANCHORARRAY(B1)", [], "none"],
    ["TODAY()-A1", ["TODAY"], "environment"],
    ["OFFSET(A1,1,0)+NOW()", ["OFFSET", "NOW"], "indirect"],
    ['NOW()+INDIRECT("A1")', ["NOW", "INDIRECT"], "indirect"],
    ["IF(A1,SUM(B1),SUM(C1))", ["IF", "SUM"], "none"],
  ] as const)("%s", ([formula, functions, volatile]) => {
    expect(readFormula(formula, ORDER)).toMatchObject({ parsed: true, functions, volatile });
  });
});

import type { SheetKey } from "@agentic-office/types";
import { expect, test } from "vitest";
import { ORDER } from "./fixtures/sheets.ts";
import { readFormula } from "./index.ts";

const key = (n: number): SheetKey => n as SheetKey;
const refs = (formula: string): unknown => readFormula(formula, ORDER).refs;

test("a formula's references are read with their sheets, their cells in order and what stays of each", () => {
  expect(refs("A1+Data!C$9:$B$2")).toEqual([
    { kind: "cell", sheet: null, range: { top: 1, left: 1, bottom: 1, right: 1 }, absolute: [false, false, false, false], span: [0, 2] },
    { kind: "range", sheet: key(2), range: { top: 2, left: 2, bottom: 9, right: 3 }, absolute: [true, true, true, false], span: [3, 16] },
  ]);
  expect(refs("SUM(3:5,B:D,Jan:Mar!B2,Data!Rate,Growth,[1]Rates!A1,[2]!Fee)")).toEqual([
    { kind: "whole_rows", sheet: null, first: 3, last: 5, span: [4, 7] },
    { kind: "whole_cols", sheet: null, first: 2, last: 4, span: [8, 11] },
    { kind: "three_d", sheets: [key(4), key(6)], range: { top: 2, left: 2, bottom: 2, right: 2 }, span: [12, 22] },
    { kind: "name", sheet: key(2), name: "Rate", span: [23, 32] },
    { kind: "name", sheet: null, name: "Growth", span: [33, 39] },
    { kind: "external", book: 1, span: [40, 51] },
    { kind: "external", book: 2, span: [52, 59] },
  ]);
  const structured = (table: string | null, column: string | null, toColumn: string | null, item: string): unknown => expect.objectContaining({ kind: "structured", table, column, toColumn, item });
  expect(refs("Table1[[#This Row],[Q1]:[Q4]]+Table1[[#Headers],[#Data],[Rate]]+[@Fee]+T[]")).toEqual([
    structured("Table1", "Q1", "Q4", "this_row"), structured("Table1", "Rate", null, "headers_data"), structured(null, "Fee", null, "this_row"), structured("T", null, null, "data"),
  ]);
  expect(refs("Data!#REF!+#REF!")).toEqual([]);
  expect(refs("NoSuchSheet!A1+B2")).toMatchObject([{ kind: "cell", sheet: null, range: { top: 2 } }]);
  expect(refs("!$A$1")).toMatchObject([{ kind: "cell", sheet: null }]);
});

test("a formula whose cells cannot be told may read any", () => {
  for (const f of ["SUM(Jan:NoSuchSheet!A1)", "'C:\\Docs\\[Rates.xlsx]Rates'!B2", "SUM(A1", "Table1[[#This Row],[#Totals]]"])
    expect([f, readFormula(f, ORDER)]).toEqual([f, { parsed: false, refs: [], functions: [], volatile: "indirect" }]);
});

test("a formula's functions are told once each, and whether its value may change with nothing it names", () => {
  const cases = [
    ["_xlfn._xlws.SORT(A1:A9)+sum(B1)+SUM(C1)", ["SORT", "SUM"], "none"],
    ["_xlfn.SINGLE(A1:A9)+_xlfn.ANCHORARRAY(B1)", [], "none"],
    ["TODAY()-A1", ["TODAY"], "environment"],
    ["OFFSET(A1,1,0)+NOW()", ["OFFSET", "NOW"], "indirect"],
    ['NOW()+INDIRECT("A1")', ["NOW", "INDIRECT"], "indirect"],
  ] as const;
  for (const [f, functions, volatile] of cases) expect([f, readFormula(f, ORDER)]).toMatchObject([f, { parsed: true, functions, volatile }]);
});

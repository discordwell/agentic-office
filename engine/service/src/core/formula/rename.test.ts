import { expect, test } from "vitest";
import { renameSheet } from "./index.ts";

const CASES = [
  ["SUM(Lines!D5:D211)/lines!D212", "Lines", "FY27 Lines", "SUM('FY27 Lines'!D5:D211)/'FY27 Lines'!D212"],
  ["'Old Name'!A1", "Old Name", "New", "New!A1"],
  ["Data!$A$1:$B$9", "Data", "O'Brien", "'O''Brien'!$A$1:$B$9"],
  ["Data!A1", "Data", "2024", "'2024'!A1"],
  ["Data!A1", "Data", "A1", "'A1'!A1"],
  ["SUM(Jan:Mar!B2)", "Jan", "January", "SUM(January:Mar!B2)"],
  ["SUM(Jan:Mar!B2)", "Mar", "March 26", "SUM('Jan:March 26'!B2)"],
  ["Lines!#REF!+Lines!Rate*Lines!A:A", "Lines", "Items", "Items!#REF!+Items!Rate*Items!A:A"],
] as const;

test("a sheet's new name stands in every reference that names it, in the quotes it needs, and in nothing else", () => {
  expect(CASES.map(([f, from, to]) => renameSheet(f, from, to))).toEqual(CASES.map(([, , , text]) => ({ text, changed: true })));
  for (const f of ["[1]Lines!D6", "D6+Rate", '"Lines!D6"&LinesTotal', "Linesx!D6"]) expect(renameSheet(f, "Lines", "Items")).toEqual({ text: f, changed: false });
  expect(renameSheet("SUM(Lines!A1", "Lines", "Items")).toBeNull();
});

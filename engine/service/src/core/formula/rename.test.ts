import { describe, expect, it } from "vitest";
import { renameSheet } from "./index.ts";

describe("renaming a sheet rewrites every reference that names it, quoted as the new name needs", () => {
  it.for([
    ["Lines!D6", "Lines", "FY27 Lines", "'FY27 Lines'!D6"],
    [
      "SUM(Lines!D5:D211)/Lines!D212",
      "Lines",
      "FY27 Lines",
      "SUM('FY27 Lines'!D5:D211)/'FY27 Lines'!D212",
    ],
    ["lines!D6", "Lines", "Budget", "Budget!D6"],
    ["'Old Name'!A1", "Old Name", "New", "New!A1"],
    ["Data!A1", "Data", "O'Brien", "'O''Brien'!A1"],
    ["Data!A1", "Data", "2024", "'2024'!A1"],
    ["Data!A1", "Data", "A1", "'A1'!A1"],
    ["SUM(Jan:Mar!B2)", "Jan", "January", "SUM(January:Mar!B2)"],
    ["SUM(Jan:Mar!B2)", "Mar", "March 26", "SUM('Jan:March 26'!B2)"],
    ["Lines!#REF!+Lines!A1", "Lines", "Items", "Items!#REF!+Items!A1"],
    ["Lines!Rate*Lines!A:A", "Lines", "Items", "Items!Rate*Items!A:A"],
    ["Data!$A$1:$B$9", "Data", "Raw Data", "'Raw Data'!$A$1:$B$9"],
  ] as const)("%s with %s renamed %s is %s", ([formula, from, to, expected]) => {
    expect(renameSheet(formula, from, to)).toEqual({ text: expected, changed: true });
  });
  it.for([
    ["[1]Lines!D6", "another workbook's sheet of the same name"],
    ["D6+Rate", "a reference with no sheet name"],
    ['"Lines!D6"&LinesTotal', "text and a name that start the same"],
    ["Linesx!D6", "a sheet whose name only starts the same"],
  ] as const)("%s keeps %s", ([formula]) => {
    expect(renameSheet(formula, "Lines", "Items")).toEqual({ text: formula, changed: false });
  });
  it("a formula the tokenizer cannot read is not rewritten", () => {
    expect(renameSheet("SUM(Lines!A1", "Lines", "Items")).toBeNull();
  });
});

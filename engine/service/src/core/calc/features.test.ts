// What a formula's text alone says of whether its result can be worked out here.
import { expect, test } from "vitest";
import { bookFacts, formulaFacts } from "./index.ts";
import { book, row, sheetData } from "./fixtures/calc.fixture.ts";

/** What is said of each formula, which stands in column B beside A1 = 45000. */
function said(formulas: readonly string[], extra: { readonly workbookPr?: string; readonly names?: string } = {}): string[] {
  const cells = formulas.map((f, i) => row(i + 2, [[`B${i + 2}`, `<f>${f.replaceAll("&", "&amp;").replaceAll("<", "&lt;")}</f><v>0</v>`]]));
  const { model } = book({ sheets: [{ name: "S", body: sheetData(row(1, [["A1", "<v>45000</v>"]]), ...cells) }, { name: "T", body: sheetData(row(1, [["A1", "<v>1</v>"]])) }], ...extra });
  const facts = bookFacts(model);
  return formulas.map((_, i) => {
    const f = formulaFacts(model.sheets[0]!.cells.get(i + 2, 2)!, facts);
    return f === null ? "no formula" : f.external ? "external" : (f.lacks ?? f.risky?.feature ?? (f.environment ? "environment" : "none"));
  });
}

test("a formula that is worked out otherwise than Excel does it, or not at all, is known by its text", () => {
  const table = {
    union_or_intersection: ["SUM((A1,A1))", "SUM(A1:A3 A2:A4)"],
    text_custom_format: ["TEXT(A1,A1)", 'TEXT(A1,"yyyy ""AD""")'],
    date_before_1900_03_01: ["DATE(1900,2,28)", "DAY(1)"],
    three_d_reference: ["S:T!A1+1"],
    environment_function: ['CELL("row",A1)', 'INFO("osversion")'],
    "the workbook has no table Tbl yet": ["SUM(Tbl[['#Rate]])"],
    "IronCalc lacks BAHTTEXT": ["BAHTTEXT(A1)"],
    "IronCalc lacks MYADDIN": ["MYADDIN(A1)"],
    environment: ["TODAY()"],
    external: ["[1]R!A1*2", "Ext*2"],
    none: ["SUM(A1, A1)", "SUM( A1 )", 'TEXT(A1,"0.00")', 'TEXT(A1,"yyyy")', 'TEXT(A1,"#,##0")', "DATE(1900,3,1)", "EDATE(A1,3)", "MONTH(61)", "SUM(S:T!A1)", "YEAR(A1)"],
  };
  for (const [what, formulas] of Object.entries(table)) expect(said(formulas, { names: '<definedName name="Ext">[1]R!$A$1</definedName>' })).toEqual(formulas.map(() => what));
});

test("in a workbook that counts its days from 1904, a formula of a date is not worked out, and plain arithmetic is", () => {
  expect(said(["YEAR(A1)", "A1+1"], { workbookPr: 'date1904="1"' })).toEqual([expect.stringContaining("1904"), "none"]);
});

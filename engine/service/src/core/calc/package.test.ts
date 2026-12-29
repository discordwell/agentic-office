// The small workbook that is handed to the engine in place of the whole one.
import { expect, test } from "vitest";
import { writeCalcPackage } from "./index.ts";
import { book, num, partOf, row, scripted, sheet, sheetData, type Book } from "./fixtures/calc.fixture.ts";
import { evaluateBook } from "./readings.ts";

const sheetOf = (b: Book): string => partOf(writeCalcPackage(b.doc, b.model), "xl/worksheets/sheet1.xml");
const bookOf = (b: Book): string => partOf(writeCalcPackage(b.doc, b.model), "xl/workbook.xml");

test("it holds each formula in full, the values of a what-if table, and the first cell of a list that a formula makes with its range", () => {
  const s = sheetOf(sheet([
    row(1, [["A1", "<v>1</v>"], ["B1", '<f t="shared" ref="B1:B2" si="0">A1*2</f><v>2</v>'], ["C1", '<f t="array" ref="C1:C2">_xlfn._xlws.SORT(D1:D2)</f><v>x</v>', 't="str" cm="1"'], ["D1", "<v>y</v>", 't="str"']]),
    row(2, [["A2", "<v>2</v>"], ["B2", '<f t="shared" si="0"/><v>4</v>'], ["C2", "<v>y</v>", 't="str"'], ["D2", "<v>x</v>", 't="str"']]),
    row(3, [["B3", '<f t="dataTable" ref="B3:B4" dt2D="0" dtr="0" r1="A1"/><v>10</v>'], ["C3", '<f>"a"&amp;CHAR(1)</f><v>a_x0001_</v>', 't="str"']]),
  ]));
  for (const cell of [
    '<c r="B1"><f>A1*2</f><v>2</v></c>', '<c r="B2"><f>A2*2</f><v>4</v></c>', '<c r="B3"><v>10</v></c>', '<c r="C2" t="str"><v>y</v></c>',
    '<c r="C1" t="str" cm="1"><f t="array" ref="C1:C2">_xlfn._xlws.SORT(D1:D2)</f><v>x</v></c>', '<f>"a"&amp;CHAR(1)</f><v>a_x0001_</v>',
  ]) expect(s).toContain(cell);
});

test("a whole column goes in down to the last filled row, but to a function that counts empty cells and beside a formula that may fill more", () => {
  const formulas = ["MAX(A:A)/COUNTBLANK(A:A)", "SUBTOTAL(9,$A2:$A1048576)", "LARGE(S!A:B,2)", "SUMPRODUCT((A:A=1)*1)", "SUM(MAX(A:A),A:A)"];
  const given = (more: string, attrs = ""): string[] => {
    const b = sheet([row(1, [["A1", "<v>1</v>"]]), row(2, formulas.map((f, k) => [`${"CDEFG"[k]}2`, `<f>${f}</f>`])), row(4, [["A4", "<v>2</v>"], ["B4", more, attrs]])]);
    return [...sheetOf(b).matchAll(/<f>([^<]*)/gu)].map((m) => m[1] ?? "").slice(0, formulas.length);
  };
  expect(given("<v>5</v>")).toEqual(["MAX($A$1:$A$4)/COUNTBLANK(A:A)", "SUBTOTAL(9,$A$2:$A$4)", "LARGE(S!$A$1:$B$4,2)", "SUMPRODUCT((A:A=1)*1)", "SUM(MAX($A$1:$A$4),A:A)"]);
  const list = '<f t="array" ref="B4:B5">_xlfn.SEQUENCE(2)</f><v>1</v>';
  expect([given(list)[0], given(list, 'cm="1"')[0]]).toEqual(["MAX($A$1:$A$5)/COUNTBLANK(A:A)", "MAX(A:A)/COUNTBLANK(A:A)"]);
});

test("it keeps how the workbook counts days, and a name of one sheet stays that sheet's", () => {
  const days = bookOf(sheet([row(1, [["A1", "<v>1</v>"]])], { workbookPr: 'date1904="1"', calcPr: 'calcId="130407"' }));
  expect([/<workbookPr date1904="1"\/>/u.test(days), /<calcPr[^>]*date1904/u.test(days)]).toEqual([true, false]);
  const one = (name: string, sheetId: number) => ({ name, sheetId, body: sheetData(row(1, [["A1", "<v>1</v>"]])) });
  const named = bookOf(book({ sheets: [one("One", 1), one("Two", 7)], names: '<definedName name="Rate" localSheetId="1">Two!$A$1</definedName>' }));
  expect(named).toContain('<definedName name="Rate" localSheetId="1">Two!$A$1</definedName>');
  expect(named).toContain('<sheet name="Two" sheetId="7" r:id="rId2"/>');
});

test("a workbook saved as Strict goes in as an ordinary one, and rules of colours and of typing stay out", () => {
  const rules = '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>A1&gt;0</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" sqref="A1"><formula1>1</formula1></dataValidation></dataValidations>';
  const b = book({ strict: true, sheets: [{ name: "S", body: `${sheetData(row(1, [["A1", "<v>1</v>"], ["B1", "<f>A1+1</f><v>2</v>"]]))}${rules}` }] });
  expect([bookOf(b).includes("spreadsheetml/2006/main"), bookOf(b).includes("purl.oclc.org"), /conditionalFormatting|dataValidation/u.test(sheetOf(b))]).toEqual([true, false, false]);
});

test("a formula that reads a range as numbers is left for Excel where the range reaches words with a digit, and only there", async () => {
  const formulas = { E10: "C1:C9*1", F10: "D1:D9*1", G10: "B1:D9*1", H10: "C:C*1", I10: "B:B*1", J10: "4:6*1", K10: "7:9*1" };
  const b = sheet([row(5, [["C5", "<is><t>7:00pm</t></is>", 't="inlineStr"']]), row(10, Object.entries(formulas).map(([at, f]) => [at, `<f>SUMPRODUCT(${f})</f>`] as const))]);
  const { outcome: o } = await evaluateBook(scripted(Object.fromEntries(Object.keys(formulas).map((at) => [`1!${at}`, num(1)]))), b.doc, b.model, 3_000);
  expect(o.ok && [...o.unsupported.keys()].sort()).toEqual(["1!E10", "1!G10", "1!H10", "1!J10"]);
});

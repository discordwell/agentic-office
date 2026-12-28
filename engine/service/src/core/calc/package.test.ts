import { describe, expect, test } from "vitest";
import { writeCalcPackage } from "./index.ts";
import { book, partOf, row, sheet, sheetData } from "./fixtures/calc.fixture.ts";

const pkgOf = (b: ReturnType<typeof sheet>) => writeCalcPackage(b.doc, b.model);

describe("the calculation package", () => {
  test("a 1904 workbook says so on workbookPr, which is where the date system lives, never on calcPr", () => {
    const b = sheet([row(1, [["A1", "<v>1</v>"]])], {
      workbookPr: 'date1904="1"',
      calcPr: 'calcId="130407"',
    });
    const wb = partOf(pkgOf(b), "xl/workbook.xml");
    expect([/<workbookPr date1904="1"\/>/u.test(wb), /<calcPr[^>]*date1904/u.test(wb)]).toEqual([
      true,
      false,
    ]);
  });

  test("a shared group is expanded: each follower carries its own formula", () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>1</v>"],
        ["B1", '<f t="shared" ref="B1:B2" si="0">A1*2</f><v>2</v>'],
      ]),
      row(2, [
        ["A2", "<v>2</v>"],
        ["B2", '<f t="shared" si="0"/><v>4</v>'],
      ]),
    ]);
    const s = partOf(pkgOf(b), "xl/worksheets/sheet1.xml");
    expect([
      s.includes('<c r="B1"><f>A1*2</f><v>2</v></c>'),
      s.includes('<c r="B2"><f>A2*2</f><v>4</v></c>'),
    ]).toEqual([true, true]);
  });

  test("a whole column goes in down to the last filled row, but to a function that counts empty cells and beside a formula that may fill more", () => {
    const formulas = ["MAX(A:A)/COUNTBLANK(A:A)", "SUBTOTAL(9,$A2:$A1048576)", "LARGE(S!A:B,2)", "SUMPRODUCT((A:A=1)*1)", "SUM(MAX(A:A),A:A)"];
    const given = (more: string, attrs = ""): string[] => {
      const b = sheet([row(1, [["A1", "<v>1</v>"]]), row(2, formulas.map((f, k) => [`${"CDEFG"[k]}2`, `<f>${f}</f>`])), row(4, [["A4", "<v>2</v>"]]).replace("</row>", `<c r="B4"${attrs}>${more}</c></row>`)]);
      return [...partOf(pkgOf(b), "xl/worksheets/sheet1.xml").matchAll(/<f>([^<]*)/gu)].map((m) => m[1] ?? "").slice(0, formulas.length);
    };
    expect(given("<v>5</v>")).toEqual(["MAX($A$1:$A$4)/COUNTBLANK(A:A)", "SUBTOTAL(9,$A$2:$A$4)", "LARGE(S!$A$1:$B$4,2)", "SUMPRODUCT((A:A=1)*1)", "SUM(MAX($A$1:$A$4),A:A)"]);
    expect(given('<f t="array" ref="B4:B5">_xlfn.SEQUENCE(2)</f><v>1</v>')[0]).toBe("MAX($A$1:$A$5)/COUNTBLANK(A:A)");
    expect(given('<f t="array" ref="B4:B5">_xlfn.SEQUENCE(2)</f><v>1</v>', ' cm="1"')[0]).toBe("MAX(A:A)/COUNTBLANK(A:A)");
  });

  test("a data table's cells go in as their values, since the engine refuses a data-table formula", () => {
    const b = sheet([
      row(1, [["A1", "<v>1</v>"]]),
      row(3, [["B3", '<f t="dataTable" ref="B3:B4" dt2D="0" dtr="0" r1="A1"/><v>10</v>']]),
      row(4, [["B4", "<v>20</v>"]]),
    ]);
    const pkg = pkgOf(b);
    const s = partOf(pkg, "xl/worksheets/sheet1.xml");
    expect([
      s.includes("dataTable"),
      s.includes('<c r="B3"><v>10</v></c>'),
      pkg.formulaCells,
    ]).toEqual([false, true, 0]);
  });

  test("a spill's anchor keeps cm and its ref, and a member's text is t=str so the engine reads it as spilled", () => {
    const b = sheet([
      row(1, [
        ["A1", '<f t="array" ref="A1:A2">_xlfn._xlws.SORT(B1:B2)</f><v>x</v>', 't="str" cm="1"'],
        ["B1", "<v>y</v>", 't="str"'],
      ]),
      row(2, [
        ["A2", "<v>y</v>", 't="str"'],
        ["B2", "<v>x</v>", 't="str"'],
      ]),
    ]);
    const s = partOf(pkgOf(b), "xl/worksheets/sheet1.xml");
    expect([
      s.includes(
        '<c r="A1" t="str" cm="1"><f t="array" ref="A1:A2">_xlfn._xlws.SORT(B1:B2)</f><v>x</v></c>',
      ),
      s.includes('<c r="A2" t="str"><v>y</v></c>'),
      s.includes('<c r="B1" t="s">'),
    ]).toEqual([true, true, true]);
  });

  test("conditional formats, validation and every other part recalculation does not need stay out", () => {
    const b = book({
      sheets: [
        {
          name: "S",
          body: `${sheetData(row(1, [["A1", "<v>1</v>"]]))}<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>A1&gt;0</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" sqref="A1"><formula1>1</formula1></dataValidation></dataValidations>`,
        },
      ],
    });
    const s = partOf(pkgOf(b), "xl/worksheets/sheet1.xml");
    expect([s.includes("conditionalFormatting"), s.includes("dataValidation")]).toEqual([
      false,
      false,
    ]);
  });

  test("a Strict workbook's package is transitional", () => {
    const b = book({
      strict: true,
      sheets: [
        {
          name: "S",
          body: sheetData(
            row(1, [
              ["A1", "<v>1</v>"],
              ["B1", "<f>A1+1</f><v>2</v>"],
            ]),
          ),
        },
      ],
    });
    const pkg = pkgOf(b);
    const wb = partOf(pkg, "xl/workbook.xml");
    expect([
      wb.includes("spreadsheetml/2006/main"),
      wb.includes("purl.oclc.org"),
      pkg.formulaCells,
    ]).toEqual([true, false, 1]);
  });

  test("a sheet-scoped name keeps its scope as the sheet's place in tab order", () => {
    const b = book({
      sheets: [
        { name: "One", body: sheetData(row(1, [["A1", "<v>1</v>"]])) },
        { name: "Two", body: sheetData(row(1, [["A1", "<v>2</v>"]])), sheetId: 7 },
      ],
      names: '<definedName name="Rate" localSheetId="1">Two!$A$1</definedName>',
    });
    const pkg = pkgOf(b);
    const wb = partOf(pkg, "xl/workbook.xml");
    expect([
      wb.includes('<definedName name="Rate" localSheetId="1">Two!$A$1</definedName>'),
      wb.includes('<sheet name="Two" sheetId="7" r:id="rId2"/>'),
      pkg.sheets.map((s) => [Number(s.key), s.name]),
    ]).toEqual([
      true,
      true,
      [
        [1, "One"],
        [7, "Two"],
      ],
    ]);
  });

  test("text that XML cannot carry is escaped as Excel escapes it", () => {
    const b = sheet([row(1, [["A1", '<f>"a"&amp;CHAR(1)</f><v>a_x0001_</v>', 't="str"']])]);
    expect(partOf(pkgOf(b), "xl/worksheets/sheet1.xml")).toContain(
      '<f>"a"&amp;CHAR(1)</f><v>a_x0001_</v>',
    );
  });
});

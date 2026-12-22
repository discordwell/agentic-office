// Each part of these workbooks parses, and Excel stops at it or repairs it: the door writes none that a save made so.
import { describe, expect, it } from "vitest";
import { zip } from "./packages.fixture.ts";
import { unreadPart } from "./written-parts.ts";

const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const REL = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SML = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const SHEET = "xl/worksheets/sheet1.xml";
const RELS = "xl/worksheets/_rels/sheet1.xml.rels";

const rels = (...targets: readonly (readonly [string, string])[]): string =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${targets.map(([kind, to], i) => `<Relationship Id="rId${String(i + 1)}" Type="${OFFICE}/${kind}" Target="${to}"/>`).join("")}</Relationships>`;
const table = (id: number, name: string, columns = ["Kind", "Count"]): string =>
  `<table ${MAIN} id="${String(id)}" name="${name}" displayName="${name}" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2">${columns.map((c, i) => `<tableColumn id="${String(i + 1)}" name="${c}"/>`).join("")}</tableColumns></table>`;

const PARTS: Readonly<Record<string, string>> = {
  "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${SML}.sheet.main+xml"/><Override PartName="/${SHEET}" ContentType="${SML}.worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="${SML}.table+xml"/><Override PartName="/xl/tables/table2.xml" ContentType="${SML}.table+xml"/><Override PartName="/xl/comments1.xml" ContentType="${SML}.comments+xml"/></Types>`,
  "xl/workbook.xml": `<workbook ${MAIN} ${REL}><sheets><sheet name="Racks" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Rate">Racks!$D$1</definedName></definedNames></workbook>`,
  "xl/_rels/workbook.xml.rels": rels(["worksheet", "worksheets/sheet1.xml"]),
  [SHEET]: `<worksheet ${MAIN} ${REL}><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"/></sheetData><legacyDrawing r:id="rId3"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`,
  [RELS]: rels(["table", "../tables/table1.xml"], ["comments", "../comments1.xml"], ["vmlDrawing", "/xl/comments1.xml"], ["table", "../tables/table2.xml"]),
  "xl/tables/table1.xml": table(1, "Racks_1"),
  "xl/tables/table2.xml": table(2, "Racks_2"),
  "xl/comments1.xml": `<comments ${MAIN}><authors><author>Store</author></authors><commentList><comment ref="A1" authorId="0"/></commentList></comments>`,
};

/** The workbook with `from` in one part said as `to`. */
function changed(part: string, from: string, to: string, of = PARTS): Record<string, string> {
  const text = of[part] ?? "";
  expect(text).toContain(from);
  return { ...of, [part]: text.replace(from, to) };
}

const STOPS: readonly (readonly [string, string, string, string, string])[] = [
  ["a second list of tables", SHEET, "</worksheet>", '<tableParts count="1"><tablePart r:id="rId4"/></tableParts></worksheet>', "it holds <tableParts> twice"],
  ["a list out of its place", SHEET, "<sheetData>", '<mergeCells/><sheetData>', "<sheetData> stands after <mergeCells>"],
  ["an id that names no relationship", SHEET, '<tablePart r:id="rId1"/>', '<tablePart r:id="rId9"/>', 'r:id="rId9" names no relationship of the part'],
  ["a relationship to no part", RELS, "../tables/table2.xml", "../tables/table3.xml", "rId4 names /xl/tables/table3.xml, which the file does not hold"],
  ["a part of no type", "[Content_Types].xml", '<Override PartName="/xl/comments1.xml"', '<Override PartName="/xl/comments2.xml"', "it gives /xl/comments1.xml no type"],
  ["a type given twice", "[Content_Types].xml", '<Default Extension="xml"', '<Default Extension="XML" ContentType="application/xml"/><Default Extension="xml"', "it gives xml a type twice"],
  ["two columns of one name", "xl/tables/table1.xml", 'name="Count"', 'name="kind"', 'two of its columns are called "kind"'],
  ["two tables of one name", "xl/tables/table2.xml", 'displayName="Racks_2"', 'displayName="Racks_1"', "another table is called racks_1"],
  ["two tables of one id", "xl/tables/table2.xml", 'id="2" name="R', 'id="1" name="R', "another table has the id 1"],
  ["a table called as a name", "xl/tables/table2.xml", 'displayName="Racks_2"', 'displayName="Rate"', "a name of the workbook is rate too"],
  ["a name given twice", "xl/workbook.xml", "</definedNames>", '<definedName name="rate">1</definedName></definedNames>', "the name rate is given twice"],
  ["a name of no sheet", "xl/workbook.xml", "</definedNames>", '<definedName name="Heads" localSheetId="1">1</definedName></definedNames>', "the name Heads is of a sheet the book does not have"],
  ["two sheets of one name", "xl/workbook.xml", "</sheets>", '<sheet name="racks" sheetId="2" r:id="rId1"/></sheets>', 'two sheets have the name "racks"'],
  ["two notes on a cell", "xl/comments1.xml", "</commentList>", '<comment ref="A1" authorId="0"/></commentList>', "the cell A1 has two notes"],
];

describe("a workbook a save wrote", () => {
  it.each(STOPS)("is not written with %s", (_, part, from, to, detail) => {
    const now = changed(part, from, to);
    expect(unreadPart(zip(PARTS), zip(now))).toEqual({ part: `/${part}`, detail });
  });

  it.each(STOPS)("may keep %s it had, and take another change", (_, part, from, to) => {
    const was = changed(part, from, to);
    const now = changed(SHEET, "<v>1</v>", "<v>2</v>", { ...was, [part]: `${was[part] ?? ""}\n` });
    expect(unreadPart(zip(was), zip(now))).toBeNull();
  });

  it("has every part its relationships name, where the save took one out", () => {
    const { "xl/tables/table2.xml": _gone, ...now } = PARTS;
    expect(unreadPart(zip(PARTS), zip(now))?.detail).toBe("rId4 names /xl/tables/table2.xml, which the file does not hold");
  });

  it("may hold several rules' lists, a link of no address, and lists of other namespaces", () => {
    const now = changed(SHEET, "<legacyDrawing", '<conditionalFormatting sqref="A1"/><conditionalFormatting sqref="A2"/><hyperlinks><hyperlink ref="A1" r:id=""/></hyperlinks><legacyDrawing');
    const wrapped = changed(SHEET, "<legacyDrawing", '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"/><legacyDrawing', now);
    expect(unreadPart(zip(PARTS), zip(wrapped))).toBeNull();
  });
});

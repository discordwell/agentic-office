// What a workbook holds that a person who opens it in Excel does not see.
import { expect, test } from "vitest";
import type { HiddenFact } from "@agentic-office/contracts";
import type { PartName, SheetKey } from "@agentic-office/types";
import { model, row, sheetData, type BookSpec } from "./fixtures/book.fixture.ts";

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const COLOURS = { dk1: "000000", lt1: "FFFFFF", dk2: "1F497D", lt2: "EEECE1", accent1: "4F81BD", accent2: "C0504D", accent3: "9BBB59", accent4: "8064A2", accent5: "4BACC6", accent6: "F79646", hlink: "0000FF", folHlink: "800080" };
const THEME = `<a:theme xmlns:a="${A}" name="T"><a:themeElements><a:clrScheme name="T">${Object.entries(COLOURS).map(([k, c]) => `<a:${k}><a:srgbClr val="${c}"/></a:${k}>`).join("")}</a:clrScheme></a:themeElements></a:theme>`;
const font = (color: string): string => `<font>${color}<sz val="11"/><name val="Calibri"/></font>`;
const fill = (color: string): string => `<fill><patternFill patternType="solid"><fgColor ${color}/></patternFill></fill>`;
// Style 1: white; 2: the theme's window colour; 3: red on red; 4: white of the old palette; 5: the theme's text colour on itself; 6: red on nothing.
const STYLES = `<fonts>${["", '<color rgb="FFFFFFFF"/>', '<color theme="0"/>', '<color rgb="FFFF0000"/>', '<color indexed="9"/>', '<color theme="1"/>'].map(font).join("")}</fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fill('rgb="FFFF0000"')}${fill('theme="1"')}</fills><borders><border/></borders><cellXfs>${[[0, 0], [1, 0], [2, 0], [3, 2], [4, 0], [5, 3], [3, 0]].map(([f, g]) => `<xf fontId="${f}" fillId="${g}"/>`).join("")}</cellXfs>`;
const cells = (style = 0, hidden = ""): string => sheetData(row(1, [["A1", "<v>1</v>"], ["B1", "<v>2</v>", `s="${style}"`], ["C1", "<v>3</v>"]]), ...(hidden === "" ? [] : [hidden]), row(3, [["A3", "<v>4</v>"], ["C3", "<v>5</v>", 's="6"']]));

function hidden(main: string, more: Partial<BookSpec> = {}): readonly HiddenFact[] {
  return model({
    ...more,
    styles: STYLES,
    parts: { "xl/theme/theme1.xml": { contentType: "application/vnd.openxmlformats-officedocument.theme+xml", text: THEME }, ...more.parts },
    bookRels: [{ id: "rIdTheme", type: "theme", target: "theme/theme1.xml" }, ...(more.bookRels ?? [])],
    sheets: [{ name: "Main", body: main }, ...(more.sheets ?? [])],
  }).hidden;
}

test("hidden sheets, rows, columns and names, the links to other files and the macros of a workbook are found", () => {
  const link = '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"/></externalLink>';
  const found = hidden(`<cols><col min="2" max="2" hidden="1"/></cols>${cells(0, '<row r="2" hidden="1"/>')}`, {
    sheets: [{ name: "Back", state: "hidden", body: cells() }, { name: "Deep", state: "veryHidden", body: sheetData(row(1, [["A1", "<v>1</v>"]])) }],
    names: '<definedName name="Quiet" hidden="1">Main!$A$1</definedName>',
    bookRels: [{ id: "rIdX", type: "externalLink", target: "externalLinks/externalLink1.xml" }, { id: "rIdV", type: "http://schemas.microsoft.com/office/2006/relationships/vbaProject", target: "vbaProject.bin" }],
    parts: {
      "xl/externalLinks/externalLink1.xml": { contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml", text: link, rels: [{ id: "rId1", type: "externalLinkPath", target: "file:///C:/books/rates.xlsx", external: true }] },
      "xl/vbaProject.bin": { contentType: "application/vnd.ms-office.vbaProject", text: new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]) },
    },
  });
  expect(new Set(found)).toEqual(new Set([
    { kind: "hidden_sheet", sheet: "Back", state: "hidden", cells: 5 },
    { kind: "hidden_sheet", sheet: "Deep", state: "veryHidden", cells: 1 },
    { kind: "hidden_lines", sheet: "Main", axis: "row", lines: [2] },
    { kind: "hidden_lines", sheet: "Main", axis: "col", lines: [2] },
    { kind: "hidden_name", name: "Quiet" },
    { kind: "external_link", target: "file:///C:/books/rates.xlsx" },
    { kind: "macros", part: "/xl/vbaProject.bin" as PartName },
  ]));
});

test("words of the colour behind them are found, however the colour is given", () => {
  for (const style of [1, 2, 3, 4, 5]) expect([style, hidden(cells(style))]).toEqual([style, [{ kind: "white_text", sheet: "Main", cells: [{ sheet: 1 as SheetKey, row: 1, col: 2 }] }]]);
});

test("columns hidden past the last cell, and the name that Excel hides for a filter, hide nothing", () => {
  const filter = '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Main!$A$1:$C$3</definedName>';
  expect(hidden(`<cols><col min="5" max="16384" hidden="1"/></cols>${cells()}`, { names: filter })).toEqual([]);
});

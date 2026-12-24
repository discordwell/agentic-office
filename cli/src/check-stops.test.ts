// ao check on small files that parse, with one thing in each that Excel opens nothing of, as Excel for Mac showed, or that
// a reader misses, as LibreOffice shows; and on what is against the schemas and nobody saw a program stop at.
import { writeFileSync } from "node:fs";
import { box } from "@agentic-office/bench/generator/pptx";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A part, and what of its text is written as what. */
type Edit = readonly [part: string, from: string | RegExp, to: string];

function book(): Uint8Array {
  const s = new XSheet("Orchard");
  s.line(1, 1, [{ v: "Tree" }, { v: "Baskets" }]);
  for (const [k, tree] of ["Pear", "Plum", "Quince"].entries()) s.line(k + 2, 1, [{ v: tree }, { v: 12 - k }]);
  s.put(6, 2, { f: "SUM(B2:B4)", v: 33 });
  s.tables.push({ name: "Trees", ref: "A1:B4", totals: false, columns: [{ name: "Tree" }, { name: "Baskets" }] });
  s.merges.push("A8:B8");
  s.validations.push({ sqref: "C2:C4", type: "list", formula1: '"Ripe,Late"' });
  s.pictures.push({ name: "Wall", descr: "The old wall", png: framedSquarePng(20, 4, 16), from: [1, 4], to: [4, 6] });
  return writeXlsx({ title: "Orchard", sheets: [s, new XSheet("Prices")], names: [{ name: "Picked", formula: "Orchard!$B$2:$B$4" }], date1904: false });
}

const deck = (): Uint8Array =>
  smallDeck("Orchard", [
    { layout: "Title Only", pieces: [titleOf("Baskets by tree"), boxOf("Note", 2, "Picked in September")] },
    { layout: "Title Only", pieces: [titleOf("Prices"), { kind: "table", name: "By tree", box: box(1, 2, 8, 1), rows: [["Tree", "Price"], ["Pear", "4"]] }] },
  ]);

const SHEET = "xl/worksheets/sheet1.xml";
const SLIDE = "ppt/slides/slide1.xml";

/** The first line of the check of the file with `edit` made in it, held against the file without it or by itself. */
async function saysOf(format: "xlsx" | "pptx", [part, from, to]: Edit, held: boolean): Promise<string> {
  const good = format === "xlsx" ? book() : deck();
  const [old, now] = [written(`Orchard.${format}`, good), written(`Edited.${format}`, good)];
  const made = editedPart(good, part, (text) => text.replace(from, to));
  expect(made).not.toEqual(editedPart(good, part, (text) => text));
  writeFileSync(now, made);
  const { text } = await runAo(["check", now, ...(held ? ["--against", old] : [])], { PATH: "" });
  return text.split("\n").find((l) => l.startsWith("- ")) ?? "";
}

it.each<[string, Edit, RegExp]>([
  ["a word in a number cell", [SHEET, "<v>11</v>", "<v>eleven</v>"], /B3: .*"eleven"/u],
  ["a table with a column too few", ["xl/tables/table1.xml", '<tableColumn id="2" name="Baskets"/>', ""], /A1:B4: .*table Trees .*2 columns.*1/u],
  ["a table of its heading alone", ["xl/tables/table1.xml", /A1:B4/gu, "A1:B1"], /A1:B1: .*Trees/u],
  ["a value before its formula", [SHEET, "<f>SUM(B2:B4)</f><v>33</v>", "<v>33</v><f>SUM(B2:B4)</f>"], /B6: /u],
  ["an empty list of merged cells", [SHEET, '<mergeCell ref="A8:B8"/>', ""], /"Orchard": .*<mergeCells>/u],
  ["an empty list of columns", [SHEET, "<sheetData>", "<cols/><sheetData>"], /"Orchard": .*<cols>/u],
  ["a column with two entries in the list of widths", [SHEET, "<sheetData>", '<cols><col min="2" max="4" width="14" customWidth="1"/><col min="3" max="3" width="20" customWidth="1"/></cols><sheetData>'], /"Orchard": .*column C stands twice in the list of its widths, in the run B:D .*`ws\.column_dimensions\["B"\]\.max = 2`\), and set the width of the others in the run again: D 14\.$/u],
  ["a message past its length in a file that puts a prefix on it", [SHEET, "<dataValidation ", `<x:dataValidation xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" sqref="F2" prompt="${"Pick a tree. ".repeat(20)}"/><dataValidation `], /F2: .*260 characters/u],
  ["a message past its length", [SHEET, "<dataValidation ", `<dataValidation prompt="${"Pick a tree. ".repeat(20)}" `], /C2:C4: .*260 characters/u],
  ["a pane the sheet has not", [SHEET, /<sheetView ([^>]*?)\/?>(?:<\/sheetView>)?/u, '<sheetView $1><selection pane="bottomLeft"/></sheetView>'], /"Orchard": .*bottomLeft/u],
  ["a font past the last", ["xl/styles.xml", /(<cellXfs.*?fontId=")\d+/su, "$199"], /styles.*font 99/u],
  ["an anchor without its end", ["xl/drawings/drawing1.xml", /<xdr:clientData\/>/u, ""], /drawing1.*<xdr:clientData>/u],
  ["no sheet that shows", ["xl/workbook.xml", /<sheet (?=name)/gu, '<sheet state="hidden" '], /the workbook: .*hidden/u],
  ["two sheets of one id", ["xl/workbook.xml", 'sheetId="2"', 'sheetId="1"'], /"Orchard" and "Prices": /u],
  ["a name with a hyphen", ["xl/workbook.xml", 'name="Picked"', 'name="All-picked"'], /"All-picked" .*All_picked/u],
  ["a name with a space", ["xl/workbook.xml", 'name="Picked"', 'name="All picked"'], /"All picked" .*All_picked/u],
  ["a sheet's name too long", ["xl/workbook.xml", 'name="Prices"', 'name="Prices of every fruit that we picked"'], /36 characters/u],
  ["two sheets of one name", ["xl/workbook.xml", 'name="Prices"', 'name="ORCHARD"'], /"ORCHARD"/u],
  ["a list out of its order", [SHEET, /(<mergeCells.*?<\/mergeCells>)(<dataValidations.*?<\/dataValidations>)/su, "$2$1"], /<mergeCells> stands after its <dataValidations>/u],
  ["a list twice", [SHEET, /(<mergeCells.*?<\/mergeCells>)/su, "$1$1"], /<mergeCells> twice/u],
  ["rows out of order", [SHEET, /(<row r="3".*?<\/row>)(<row r="4".*?<\/row>)/su, "$2$1"], /row 3: /u],
  ["a cell twice", [SHEET, '<c r="B3">', '<c r="B3"><v>1</v></c><c r="B3">'], /B3: .*twice/u],
  ["a text past the last", [SHEET, '<c r="B3"><v>11</v>', '<c r="B3" t="s"><v>999</v>'], /B3: .*999/u],
  ["a style past the last", [SHEET, '<c r="B3">', '<c r="B3" s="99">'], /B3: .*99/u],
  ["a heading that its table calls otherwise", ["xl/tables/table1.xml", 'name="Baskets"', 'name="Crates"'], /B1: .*"Baskets".*"Crates"/u],
  ["merged cells in a table", [SHEET, 'ref="A8:B8"', 'ref="A3:B3"'], /A1:B4: .*Trees .*A3:B3/u],
  ["merged cells that share a cell", [SHEET, '<mergeCell ref="A8:B8"/>', '<mergeCell ref="D9:E9"/><mergeCell ref="B7:C9"/><mergeCell ref="A8:B8"/>'], /B7:C9 and A8:B8: .*share cells/u],
  ["the sheet's filter over a table", [SHEET, "<mergeCells", '<autoFilter ref="A1:B4"/><mergeCells'], /A1:B4: .*filter/u],
])("says before all else that Excel does not open a workbook with %s", async (_, edit, fault) => {
  for (const held of [true, false]) {
    const line = await saysOf("xlsx", edit, held);
    expect(line).toContain(": Excel does not open this file as it is: ");
    expect(line).toMatch(fault);
  }
});

it.each<[string, Edit, RegExp]>([
  ["with no run around them", [SLIDE, /<a:r>(?:(?!<\/a:r>).)*(<a:t>Picked in September<\/a:t>)<\/a:r>/su, "$1"], /slide 1: .*"Picked in September" .*nowhere/u],
  ["in letters of a fifth of a point", [SLIDE, /<a:rPr(?=(?:(?!<a:rPr).)*Picked in September)[^>]*>/su, '<a:rPr sz="18"/>'], /slide 1: .*"Picked in September" .*0\.18 pt.*sz="1800"/u],
])("names words of a slide that nobody sees, %s", async (_, edit, fault) => {
  expect(await saysOf("pptx", edit, false)).toMatch(fault);
});

it.each<[string, "xlsx" | "pptx", Edit, RegExp]>([
  ["a picture whose part is gone", "xlsx", ["xl/drawings/drawing1.xml", /r:embed="[^"]*"/u, 'r:embed="rId77"'], /"Orchard": the picture "Wall" .*does not show/u],
  ["a formula with semicolons", "xlsx", [SHEET, "<f>SUM(B2:B4)</f>", "<f>SUM(B2;B4)</f>"], /B6: .*`=SUM\(B2;B4\)`.*Err:508/u],
  ["a name of a sheet that is not there", "xlsx", ["xl/workbook.xml", 'name="Picked"', 'name="Picked" localSheetId="2"'], /names: LibreOffice does not open this file .*"Picked"/u],
  ["two slides of one id", "pptx", ["ppt/presentation.xml", 'id="257"', 'id="256"'], /the file: two of its slides have one id, 256/u],
  ["a theme that is gone", "pptx", ["ppt/slideMasters/_rels/slideMaster1.xml.rels", "theme1.xml", "theme7.xml"], /the slide master: its theme is not in the file, and LibreOffice draws/u],
  ["a table with no column widths", "pptx", ["ppt/slides/slide2.xml", /<a:gridCol\b[^>]*?(?:\/>|>.*?<\/a:gridCol>)/gsu, ""], /slide 2 "Prices": the table "By tree" states no column widths, and LibreOffice draws/u],
])("names %s for what shows of it, and not for what its program may do", async (_, format, edit, fault) => {
  const line = await saysOf(format, edit, true);
  expect(line).toMatch(fault);
  expect(line).not.toMatch(/\bmay\b|repair/u);
});

it.each<[string, "xlsx" | "pptx", Edit]>([
  ["a cell of a type there is none of", "xlsx", [SHEET, '<c r="B3">', '<c r="B3" t="number">']],
  ["a style written with a fraction", "xlsx", [SHEET, '<c r="B3">', '<c r="B3" s="0.0">']],
  ["a paragraph's settings before each of its runs", "pptx", [SLIDE, /(<a:p>)(<a:r>(?:(?!<\/a:r>).)*Picked in September<\/a:t><\/a:r>)/su, '$1<a:pPr algn="ctr"/>$2<a:pPr algn="ctr"/><a:r><a:t>.</a:t></a:r>']],
  ["the notes' master after the slides", "pptx", ["ppt/presentation.xml", /(<p:notesMasterIdLst>.*?<\/p:notesMasterIdLst>)(<p:sldIdLst>.*?<\/p:sldIdLst>)/su, "$2$1"]],
  ["a name written as a cell's", "xlsx", ["xl/workbook.xml", 'name="Picked"', 'name="AB12"']],
  ["a sheet's name whose line's end is written as _x000a_", "xlsx", ["xl/workbook.xml", 'name="Prices"', 'name="Prices of fruit we picked_x000a_"']],
  ["a long typed list of choices", "xlsx", [SHEET, "Ripe,Late", `Ripe,Late${",Middling".repeat(40)}`]],
])("says nothing of %s, which its program opens or nobody saw it stop at", async (_, format, edit) => {
  expect(await saysOf(format, edit, true)).toBe("");
});

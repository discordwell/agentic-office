// ao check on small files that parse, and that LibreOffice opens, with one thing in each that Excel opens nothing of, as
// Excel for Mac showed, or that nobody sees; and on what is against the schemas and opens all the same.
import { writeFileSync } from "node:fs";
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
    { layout: "Title Only", pieces: [titleOf("Prices")] },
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
  ["a message past its length", [SHEET, "<dataValidation ", `<dataValidation prompt="${"Pick a tree. ".repeat(20)}" `], /C2:C4: .*260 characters/u],
  ["a pane the sheet has not", [SHEET, /<sheetView ([^>]*?)\/?>(?:<\/sheetView>)?/u, '<sheetView $1><selection pane="bottomLeft"/></sheetView>'], /"Orchard": .*bottomLeft/u],
  ["a font past the last", ["xl/styles.xml", /(<cellXfs.*?fontId=")\d+/su, "$199"], /styles.*font 99/u],
  ["an anchor without its end", ["xl/drawings/drawing1.xml", /<xdr:clientData\/>/u, ""], /drawing1.*<xdr:clientData>/u],
  ["no sheet that shows", ["xl/workbook.xml", /<sheet (?=name)/gu, '<sheet state="hidden" '], /the workbook: .*hidden/u],
  ["two sheets of one id", ["xl/workbook.xml", 'sheetId="2"', 'sheetId="1"'], /"Orchard" and "Prices": /u],
  ["a name with a hyphen", ["xl/workbook.xml", 'name="Picked"', 'name="All-picked"'], /"All-picked" .*All_picked/u],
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

it("names two slides of one id before all else", async () => {
  expect(await saysOf("pptx", ["ppt/presentation.xml", 'id="257"', 'id="256"'], true)).toMatch(/^- the file: PowerPoint may .*slide id 256/u);
});

it.each<[string, "xlsx" | "pptx", Edit]>([
  ["a cell of a type there is none of", "xlsx", [SHEET, '<c r="B3">', '<c r="B3" t="number">']],
  ["a style written with a fraction", "xlsx", [SHEET, '<c r="B3">', '<c r="B3" s="0.0">']],
  ["a paragraph's settings before each of its runs", "pptx", [SLIDE, /(<a:p>)(<a:r>(?:(?!<\/a:r>).)*Picked in September<\/a:t><\/a:r>)/su, '$1<a:pPr algn="ctr"/>$2<a:pPr algn="ctr"/><a:r><a:t>.</a:t></a:r>']],
  ["the notes' master after the slides", "pptx", ["ppt/presentation.xml", /(<p:notesMasterIdLst>.*?<\/p:notesMasterIdLst>)(<p:sldIdLst>.*?<\/p:sldIdLst>)/su, "$2$1"]],
])("says nothing of %s, which the program opens", async (_, format, edit) => {
  expect(await saysOf(format, edit, true)).toBe("");
});

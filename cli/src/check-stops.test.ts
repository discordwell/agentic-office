// ao check on small files that parse, and that LibreOffice opens, with one thing in each that Excel or PowerPoint repairs
// or stops at; and on what libraries in wide use write against the schemas, which the programs open.
import { writeFileSync } from "node:fs";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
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
  return writeXlsx({ title: "Orchard", sheets: [s, new XSheet("Prices")], names: [{ name: "Picked", formula: "Orchard!$B$2:$B$4" }], date1904: false });
}

const TREES: GPiece = { kind: "table", name: "Trees", box: box(1, 3, 8, 1), rows: [["Tree", "Baskets"], ["Pear", "12"]] };
const deck = (): Uint8Array =>
  smallDeck("Orchard", [
    { layout: "Title Only", pieces: [titleOf("Baskets by tree"), boxOf("Note", 2, "Picked in September", { bold: true }), TREES] },
    { layout: "Title Only", pieces: [titleOf("Prices")] },
  ]);

const SHEET = "xl/worksheets/sheet1.xml";
const SLIDE = "ppt/slides/slide1.xml";
const NOTE = '<a:rPr lang="en-US" b="1" dirty="0"/>';
const CELL = "<a:tc>(?:(?!</a:tc>).)*</a:tc>";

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

it.each<[string, "xlsx" | "pptx", Edit, RegExp]>([
  ["a word in a number cell", "xlsx", [SHEET, "<v>11</v>", "<v>eleven</v>"], /B3 .*"eleven"/u],
  ["a type no cell has", "xlsx", [SHEET, '<c r="B3">', '<c r="B3" t="number">'], /B3 .*"number"/u],
  ["a table with a column too few", "xlsx", ["xl/tables/table1.xml", '<tableColumn id="2" name="Baskets"/>', ""], /table Trees on A1:B4 .*2 columns.*1/u],
  ["a value before its formula", "xlsx", [SHEET, "<f>SUM(B2:B4)</f><v>33</v>", "<v>33</v><f>SUM(B2:B4)</f>"], /<f> .*<v> in <c>.*sheet1/u],
  ["an empty list", "xlsx", [SHEET, '<mergeCell ref="A8:B8"/>', ""], /<mergeCells> .*no <mergeCell>.*sheet1/u],
  ["two slides of one id", "pptx", ["ppt/presentation.xml", 'id="257"', 'id="256"'], /slide id 256/u],
  ["a colour after the typeface", "pptx", [SLIDE, NOTE, '<a:rPr><a:latin typeface="Arial"/><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></a:rPr>'], /<a:solidFill> .*<a:latin> in <a:rPr>.*"Note" of .*slide1/u],
  ["words with no paragraph", "pptx", [SLIDE, /<a:p>(?:(?!<a:p>).)*Picked in September.*?<\/a:p>/su, ""], /<p:txBody> .*no <a:p>.*"Note" of .*slide1/u],
  ["a table's row of a cell too few", "pptx", [SLIDE, new RegExp(`${CELL}</a:tr>`, "su"), "</a:tr>"], /slide1.*row 1 of the table "Trees" .*1 cell.*2 columns/u],
  ["a place with a fraction", "pptx", [SLIDE, 'x="914400" y="1828800"', 'x="914400.0" y="1828800.5"'], /2 numbers.*<a:off x="914400\.0"> in "Note" of .*slide1.*Round/u],
  ["a colour with a #", "pptx", [SLIDE, NOTE, '<a:rPr><a:solidFill><a:srgbClr val="#AA0000"/></a:solidFill></a:rPr>'], /"#AA0000"> in "Note" of .*slide1.*without its #/u],
  ["letters in points", "pptx", [SLIDE, NOTE, '<a:rPr sz="18"/>'], /sz="18"> in "Note" of .*slide1.*sz="1800"/u],
])("names %s before all else", async (_, format, edit, fault) => {
  for (const held of [true, false]) {
    const line = await saysOf(format, edit, held);
    expect(line).toMatch(format === "xlsx" ? /^- the file: Excel may/u : /^- the file: PowerPoint may/u);
    expect(line).toMatch(fault);
  }
});

it.each<[string, Edit]>([
  ["a paragraph's settings before each of its runs", [SLIDE, /(<a:p>)(<a:r>(?:(?!<\/a:r>).)*Picked in September<\/a:t><\/a:r>)/su, '$1<a:pPr algn="ctr"/>$2<a:pPr algn="ctr"/><a:r><a:t>.</a:t></a:r>']],
  ["the notes' master after the slides", ["ppt/presentation.xml", /(<p:notesMasterIdLst>.*?<\/p:notesMasterIdLst>)(<p:sldIdLst>.*?<\/p:sldIdLst>)/su, "$2$1"]],
])("says nothing of %s, which PptxGenJS writes and PowerPoint opens", async (_, edit) => {
  expect(await saysOf("pptx", edit, true)).toBe("");
});

// A deck, a Word file and a workbook drawn as PDF pages by the real LibreOffice, SOFFICE or the one on the PATH: what
// stands on the pages. What it is handed, and what ao makes of its answer, is in drawn.test.ts.
import { appendFileSync, mkdirSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { content, deckOf, title } from "@agentic-office/calls/testing/deck";
import { book, sheet } from "@agentic-office/calls/testing/books";
import { commented, para, run, tracked, word } from "@agentic-office/calls/testing/word";
import { sofficeOf } from "@agentic-office/host/soffice";
import { decodePng } from "@agentic-office/service/core/pdf/projection";
import { afterEach, beforeAll, expect, it } from "vitest";
import { runAo } from "../cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "../testing/page-files.ts";
import { ruledDeck } from "../testing/ruled-deck.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

/** A new PDF of this file, drawn with the settings given: its path, what was said, its pages' texts and its page list. */
async function drawn(name: string, bytes: Uint8Array, settings = "") {
  const from = besides({ [name]: bytes })[name] ?? "";
  const file = join(dirname(from), "Drawn.pdf");
  const { exit, text } = await runAo(["new", file, "--from", `${from}${settings}`], env);
  expect([text, exit]).toEqual([text, 0]);
  return { file, text, ...pagesOf(file) };
}
function pagesOf(file: string): { readonly pages: string[]; readonly list: string[] } {
  const list = folderLines(file, "page-order.md").filter((l) => l.startsWith("{"));
  return { list, pages: list.map((_, k) => pageMd(file, k + 1)) };
}
/** The pages as pictures, to hold two drawings against each other. */
async function look(file: string): Promise<Buffer> {
  const out = join(dirname(file), "seen");
  mkdirSync(out);
  await runAo(["look", file, "--out", out], env);
  return Buffer.from(decodePng(new Uint8Array(readFileSync(join(out, "page-01.png")))).rgb);
}

const gauges = deckOf(["Tide gauges", "Where they stand", "Cost of floats", "A slide kept back", "Who reads them"].map((t, k) => ({ layout: "Title and Content", pieces: [title(t), content([`Point ${k + 1}`])], notes: [`Notes for slide ${k + 1}`], hidden: k === 3 })));

it("a deck's handout has each slide on its sheet but the hidden one, and a page list brings in its notes pages between a PDF's own", async () => {
  const { pages, list, text } = await drawn("Gauges.pptx", gauges, " · 3 slides a page, lines for notes · A4");
  expect([list.length, ["Tide gauges", "Where they stand", "Cost of floats"].every((t) => pages[0]?.includes(t)), pages[1]?.includes("Who reads them"), pages.join().includes("kept back")]).toEqual([2, true, true, false]);
  expect(text).toMatch(/Drawn by LibreOffice \d+\.\d+, not PowerPoint/u);
  const file = besides({ "Minutes.pdf": textPdf([{ lines: ["Minutes of the meeting"] }]), "Gauges.pptx": gauges })["Minutes.pdf"] ?? "";
  await runAo(["open", file], env);
  appendFileSync(join(`${file}.ao`, "page-order.md"), 'pages 2-3 of "Gauges.pptx" · slides with notes\n');
  expect((await runAo(["save", file], env)).exit).toBe(0);
  expect(pagesOf(file).pages).toEqual([expect.stringContaining("Minutes"), expect.stringMatching(/Where they stand[\s\S]*Notes for slide 2/u), expect.stringMatching(/Cost of floats[\s\S]*Notes for slide 3/u)]);
}, 240_000);

it("every word of long speaker notes is on a page, those too long for the room under the slide on pages of their own right after it", async () => {
  const words = Array.from({ length: 700 }, (_, k) => `n${String(k + 1).padStart(5, "0")}`);
  const { pages, text } = await drawn("Raku.pptx", deckOf([[words.join(" ")], ["Then stop."]].map((notes, k) => ({ layout: "Title and Content", pieces: [title(`Raku ${k + 1}`), content(["Verse"])], notes }))), " · slides with notes");
  expect([pages.join("\n").match(/n\d{5}/gu), pages.at(-1)?.includes("Then stop."), text.includes("Not in the PDF")]).toEqual([words, true, false]);
}, 240_000);

it("a table's lines and a chart's title are drawn as those of a deck that states their width and weight", async () => {
  const [said, unsaid, bold] = [ruledDeck({ width: 9525, weight: false }), ruledDeck({ width: null, weight: null }), ruledDeck({ width: 9525, weight: true })];
  const seen = await look((await drawn("Raku.pptx", said)).file);
  expect([seen.equals(await look((await drawn("Raku.pptx", unsaid)).file)), seen.equals(await look((await drawn("Raku.pptx", bold)).file))]).toEqual([true, false]);
}, 240_000);

it("a Word file is drawn as it prints, its tracked changes accepted or marked where asked, its comment not drawn", async () => {
  const report = word(para(`${run("Checked at ")}${tracked("del", 1, "first light")}${tracked("ins", 2, "dusk")}${run(" by two divers.")}`) + para(commented(5, run("Three floats need tethers."))), { comments: { 5: "Which floats?" } });
  const plain = await drawn("Survey.docx", report);
  expect([plain.pages[0]?.includes("Checked at dusk by two divers"), /first light|Which floats/u.test(plain.pages[0] ?? "")]).toEqual([true, false]);
  expect((await drawn("Survey.docx", report, " · with changes")).pages[0]).toMatch(/first light[\s\S]*dusk/u);
}, 240_000);

it("a workbook's wide sheet is a page wide with its headings on each page, or as it is set; its hidden sheet and one with nothing in it have no page", async () => {
  const wide = [["Gauge", ...Array.from({ length: 13 }, (_, k) => `Week ${k + 1}`), "Last column"], ...Array.from({ length: 100 }, (_, r) => [`Gauge ${r + 1}`, ...Array<number>(13).fill(r), `end ${r + 1}`])];
  const soundings = book({}, { sheets: [sheet("Tally", [["Gauge", 3]]), sheet("Soundings", wide), sheet("Shim", [["kept back"]], { state: "hidden" }), sheet("Grommets", [])], names: '<definedName name="_xlnm.Print_Titles" localSheetId="1">Soundings!$1:$1</definedName>' });
  const { pages } = await drawn("Book.xlsx", soundings);
  expect([pages[1]?.includes("Last column"), pages.at(-1)?.includes("Week 1"), pages.at(-1)?.includes("end 100"), pages.join().includes("kept back")]).toEqual([true, true, true, false]);
  expect((await drawn("Book.xlsx", soundings, " · as set")).pages[1]).not.toContain("Last column");
}, 240_000);

it("a workbook's values stand on the page as the file stores them: of functions LibreOffice lacks, and numbers whose column fits them in a face that is not here, which is named", async () => {
  const s = new XSheet("Dowels");
  const [face, shown] = [{ font: { name: "Tahoma" } }, [[98765, "98,765", 7.43], [1234567, "1,234,567", 10], [250000000, "250,000,000", 12.29]] as const];
  s.line(1, 1, shown.map(([v]) => ({ v, s: { ...face, numFmt: "#,##0" } })));
  s.line(2, 1, [{ f: '_xlfn.XLOOKUP("a",A5:A6,B5:B6)', v: 4180, s: face }, { f: '_xlfn.XLOOKUP("b",A5:A6,B5:B6)', s: face }]);
  shown.forEach(([, , width], k) => s.cols.push({ min: k + 1, max: k + 1, width }));
  const { pages, text } = await drawn("Dowels.xlsx", writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false }));
  for (const n of [...shown.map(([, n]) => n), "4180"]) expect(pages[0]).toContain(n);
  expect([pages[0]?.includes("###"), text]).toEqual([false, expect.stringMatching(/#NAME\? in B2 of "Dowels"/u)]);
  expect(text).toMatch(/"Tahoma" is not installed here, drawn with/u);
}, 240_000);

// A Word file, a workbook and a deck drawn as PDF pages, with a stand-in for LibreOffice that keeps each copy it is
// given and answers with pages a test made. What the real one draws is in drawn.harness.ts.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { pdf, type Page } from "@agentic-office/calls/pdf/testing/pdf";
import { book, sheet, type Rows } from "@agentic-office/calls/testing/books";
import { content, deckOf, title } from "@agentic-office/calls/testing/deck";
import { commented, para, run, tracked, word } from "@agentic-office/calls/testing/word";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { drawSource, type Drawn } from "@agentic-office/service/print";
import type { PartName, PrintSettings } from "@agentic-office/types";
import { afterEach, expect, test } from "vitest";
import { runAo } from "../cli.ts";
import { cannedSoffice, removeCanned } from "../testing/canned-soffice.ts";
import { facedPdf } from "../testing/faced-pdf.ts";
import { besides, removeFolders } from "../testing/page-files.ts";
import { ruledDeck } from "../testing/ruled-deck.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
});

const pdfium = pdfiumEngine(pdfiumHere());
/** Rows of words, 90 pt across and 20 pt down from each other. */
const grid = (...rows: readonly (readonly string[])[]): Page => ({ text: rows.flatMap((r, k) => r.map((words, c) => ({ at: [72 + 90 * c, 80 + 20 * k] as const, words }))) });
type Facts<K extends string> = Omit<Extract<Drawn["facts"], { readonly kind: K }>, "kind">;

/** The copies handed over, in order, and what was drawn; the file itself is held to be as it was. */
async function drawn(name: string, bytes: Uint8Array, settings: PrintSettings, answers: readonly Uint8Array[]) {
  const given: Uint8Array[] = [];
  const convert = (input: { readonly bytes: Uint8Array }, target: never) => {
    given.push(input.bytes);
    return Promise.resolve({ ok: true as const, target, pdf: answers[Math.min(given.length, answers.length) - 1] ?? new Uint8Array() });
  };
  const before = Uint8Array.from(bytes);
  const result = await drawSource({ name, bytes }, settings, { convert } as never, 5_000, pdfium);
  expect(Buffer.from(bytes).equals(before)).toBe(true);
  return { given, result, facts: (result.ok ? result.drawn.facts : {}) as Facts<"word"> & Facts<"workbook"> & Facts<"deck"> };
}
function part(bytes: Uint8Array | undefined, end: string): string {
  const opened = openPackage(bytes ?? new Uint8Array(), DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const name = packageParts(opened.doc).find((p) => p.name.endsWith(end))?.name;
  const read = name === undefined ? undefined : partXml(opened.doc, name as PartName);
  return read?.ok === true ? read.xml.text : "";
}
const sheetsOf = (bytes: Uint8Array | undefined) => {
  const read = modelOf(bytes ?? new Uint8Array());
  if (typeof read === "string") throw new Error(read);
  return read.model.sheets;
};
/** Each cell of the first sheet of a copy: its formula, or its value. */
const cells = (bytes: Uint8Array | undefined): string[] => {
  const of = sheetsOf(bytes)[0]?.cells;
  return (of?.rowNumbers() ?? []).flatMap((r) => (of?.row(r) ?? []).map((c) => (c.formula !== null ? `=${c.formula.stored}` : c.cached?.kind === "text" ? c.cached.s : c.cached?.kind === "number" ? String(c.cached.n) : "")));
};
const SHEETS: PrintSettings = { kind: "workbook", sheets: null, asSet: false };
const SLIDES: PrintSettings = { kind: "deck", pages: { as: "slides" }, hidden: false };

const REPORT = word(
  para(`${run("Checked at ")}${tracked("del", 1, "first light")}${tracked("ins", 2, "dusk")}${run(" by two divers.")}`) + para(commented(5, run("Three floats need tethers."))),
  { comments: { 5: "Which?" } },
);

test("a Word file is handed over with its tracked changes accepted, or marked where that is asked, its changes and comments are counted, and a paragraph the drawing lacks is named", async () => {
  const pages = pdf([grid(["Checked at dusk by two divers."])]);
  const plain = await drawn("survey.docx", REPORT, { kind: "word", withChanges: false }, [pages]);
  expect([part(plain.given[0], "/settings.xml"), part(plain.given[0], "/document.xml")]).toEqual([expect.stringContaining('<w:revisionView w:markup="0" w:insDel="0" w:formatting="0"/>'), expect.stringMatching(/first light.*dusk/su)]);
  expect(plain.facts).toMatchObject({ review: { insertions: 1, deletions: 1, comments: 1 }, lacks: [{ where: expect.stringContaining("Three floats"), words: expect.arrayContaining(["Three"]) }] });
  const marked = await drawn("survey.docx", REPORT, { kind: "word", withChanges: true }, [pages]);
  expect(part(marked.given[0], "/settings.xml")).toContain('<w:revisionView w:markup="1" w:insDel="1" w:formatting="1"/>');
});

const WIDE: Rows = [["Gauge", ...Array.from({ length: 14 }, (_, k) => `Week number ${k + 1}`)]];
const SOUNDINGS = book({}, { sheets: [sheet("Tally", [["Gauge", 3]]), sheet("Soundings", WIDE), sheet("Shim", [["kept back"]], { state: "hidden" }), sheet("Grommets", []), sheet("Gaskets", [["spindle", { f: "SUM(A1:A1)" }]])] });
const MARKS = ["Tally", "Soundings", "Gaskets"].map((name, k) => `<< /Title (${name}) /Parent {o0} ${k < 2 ? `/Next {o${k + 2}}` : ""} /Dest [{p${[0, 1, 3][k]}} /Fit] >>`);
const BOOKMARKED = pdf([{}, {}, {}, {}], { catalog: "/Outlines {o0}", objects: ["<< /Type /Outlines /First {o1} /Last {o3} /Count 3 >>", ...MARKS] });

test("a workbook prints the sheets it shows, or those named, each one page wide unless its own scale is asked for; hidden and empty sheets and formulas with no value are told, and a sheet it lacks is refused", async () => {
  const print = async (sheets: string[] | null, asSet = false) => drawn("book.xlsx", SOUNDINGS, { kind: "workbook", sheets, asSet }, [BOOKMARKED]);
  const shown = (bytes: Uint8Array | undefined): string[] => sheetsOf(bytes).flatMap((s) => (s.state === "visible" ? [`${s.name}${s.print.fitWidth ? " fitted" : ""}`] : []));
  const all = await print(null);
  expect([all.facts.sheets.map((s) => [s.name, s.pages, s.fitted !== null]), shown(all.given[0])]).toEqual([[["Tally", 1, false], ["Soundings", 2, true], ["Gaskets", 1, false]], ["Tally fitted", "Soundings fitted", "Grommets fitted", "Gaskets fitted"]]);
  expect(all.facts).toMatchObject({ hidden: ["Shim"], empty: ["Grommets"], unstored: [{ sheet: "Gaskets", cells: ["B1"], functions: ["SUM"] }] });
  expect([shown((await print(null, true)).given[0])[1], shown((await print(["shim", "Soundings"])).given[0])]).toEqual(["Soundings", ["Soundings fitted", "Shim fitted"]]);
  const lacking = await print(["Bolts"]);
  expect([lacking.result, lacking.given]).toEqual([{ ok: false, why: "asked", detail: expect.stringContaining('no sheet "Bolts"') }, []]);
});

test("a workbook whose every sheet is hidden and a deck whose every slide is are not drawn, and what draws them is said", async () => {
  const hidden = book({}, { sheets: [sheet("Dowels", [["cotters"]], { state: "hidden" })] });
  const deck = deckOf([{ layout: "Title and Content", pieces: [title("Raku")], hidden: true }]);
  for (const [name, bytes, settings, how] of [["dowels.xlsx", hidden, SHEETS, 'sheets "Dowels"'], ["raku.pptx", deck, SLIDES, "hidden slides too"]] as const) {
    const { given, result } = await drawn(name, bytes, settings, [pdf([{}])]);
    expect([given, result]).toEqual([[], { ok: false, why: "asked", detail: expect.stringContaining(how) }]);
  }
});

test("a formula LibreOffice cannot work out is handed over as the value the file stores, and so is one it draws as an error; one with no value is named", async () => {
  const dowels = book({ Dowels: [["washer", { f: '_xlfn.XLOOKUP("a",A1:A2,A1:A2)', v: 200 }], ["half", { f: "B1/2", v: 8.5 }], ["lost", { f: '_xlfn.XLOOKUP("b",A1:A2,A1:A2)' }]] });
  const first = pdf([grid(["washer", "200"], ["half", "Err:504"], ["lost", "#NAME?"])]);
  const { given, facts } = await drawn("dowels.xlsx", dowels, SHEETS, [first, pdf([grid(["washer", "200"], ["half", "8.5"], ["lost", "#NAME?"])])]);
  expect(given.map((g) => cells(g).filter((_, k) => k % 2 === 1).slice(0, 2))).toEqual([["200", "=B1/2"], ["200", "8.5"]]);
  expect(facts.wrong).toEqual([{ sheet: "Dowels", mark: "#NAME?", cells: ["B3"] }]);
});

test("a number drawn as ### is drawn again in a column wide enough, and is named where it still does not show", async () => {
  const cols = '<cols><col min="1" max="1" width="12" customWidth="1"/><col min="2" max="2" width="9" customWidth="1"/></cols>';
  const s = sheet("Dowels", [["spindle", 45678901], ["cotter", 12]]);
  const dowels = book({}, { sheets: [{ ...s, body: `${cols}${s.body}` }] });
  const [cut, whole] = ["###", "45678901"].map((n) => pdf([grid(["spindle", n], ["cotter", "12"])])) as [Uint8Array, Uint8Array];
  const { given, facts } = await drawn("dowels.xlsx", dowels, SHEETS, [cut, whole]);
  expect(given.map((g) => [1, 2].map((c) => Math.floor(sheetsOf(g)[0]?.cols.get(c)?.size ?? 0)))).toEqual([[12, 9], [12, expect.toSatisfy((n: number) => n > 9)]]);
  expect([facts.wider, facts.wrong]).toEqual([[{ sheet: "Dowels", columns: ["B"] }], []]);
  expect((await drawn("dowels.xlsx", dowels, SHEETS, [cut, cut])).facts).toMatchObject({ wider: [], wrong: [{ mark: "###", cells: ["B1"] }] });
});

test("what a file leaves unsaid and LibreOffice draws otherwise is said in the copy: a workbook's Normal style, the width of a table's lines, the weight of a chart's title", async () => {
  const plain = await drawn("dowels.xlsx", book({ Dowels: [["cotters"]] }), SHEETS, [pdf([grid(["cotters"])])]);
  expect(part(plain.given[0], "/styles.xml")).toMatch(/<name val="Calibri".*<cellStyleXfs.*<cellStyle\b[^>]*name="Normal"/su);
  const lines = async (width: number | null, weight: boolean | null): Promise<unknown[]> => {
    const { given } = await drawn("raku.pptx", ruledDeck({ width, weight }), SLIDES, [pdf([grid(["Raku"])])]);
    return [/<a:lnB\b[^>]*>/u.exec(part(given[0], "/slide1.xml"))?.[0], /<c:title>.*?<a:rPr\b[^>]*\bb="(\d)"/su.exec(part(given[0], "/chart1.xml"))?.[1]];
  };
  expect([await lines(null, null), await lines(25_400, true)]).toEqual([['<a:lnB w="9525">', "0"], ['<a:lnB w="25400">', "1"]]);
});

const slide = (n: number, notes: readonly string[]) => ({ layout: "Title and Content" as const, pieces: [title(`Raku ${n}`), content([`Verse ${n}`])], notes });
/** A notes page as LibreOffice draws it: a slide's words, then its notes, 14 pt apart and on past the foot of the page. */
const notesPage = (n: number, notes: readonly string[]): Page => ({ keys: "/MediaBox [0 0 540 842]", text: [{ at: [72, 80], words: `Raku ${n}` }, { at: [72, 100], words: `Verse ${n}` }, ...notes.map((words, k) => ({ at: [72, 482 + 14 * k] as const, words, size: 12 }))] });
const notesOf = (bytes: Uint8Array | undefined): { readonly text: string[][]; readonly pt: number } => {
  const opened = openPackage(bytes ?? new Uint8Array(), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (deck?.ok !== true) throw new Error("the copy does not read");
  const runs = deck.model.slides.map((s) => (s.notes?.body?.paragraphs ?? []).map((p) => p.runs.flatMap((r) => (r.kind === "text" ? [r] : []))));
  return { text: runs.map((ps) => ps.map((p) => p.map((r) => r.text).join(""))), pt: (runs[0]?.[0]?.[0]?.props.size ?? 0) / 100 };
};

test("speaker notes too long for their page go on on a page of their own after it, or are drawn a little smaller, and words the drawing still lacks are named", async () => {
  const lines = (n: number): string[] => Array.from({ length: n }, (_, k) => `Rung ${k + 1} of the ladder.`);
  const notes: PrintSettings = { kind: "deck", pages: { as: "notes" }, hidden: false };
  const long = await drawn("raku.pptx", deckOf([slide(1, lines(40)), slide(2, ["Stop."])]), notes, [pdf([notesPage(1, lines(40)), notesPage(2, ["Stop."])]), pdf([notesPage(1, lines(20)), notesPage(2, ["Stop."]), grid(["1  Raku 1"], ...lines(40).slice(20).map((l) => [l]))])]);
  const [own = [], other, on = []] = notesOf(long.given[1]).text;
  expect([[...own, ...on.slice(1)], other, long.facts.numbers, long.facts.lacks, own.length > 15 && own.length < 30]).toEqual([lines(40), ["Stop."], [1, 1, 2], [], true]);
  const near = await drawn("raku.pptx", deckOf([slide(1, lines(27))]), notes, [pdf([notesPage(1, lines(27))]), pdf([notesPage(1, lines(20))])]);
  const { text, pt } = notesOf(near.given[1]);
  expect([text, pt >= 9 && pt < 12, near.facts.smaller.map((s) => s.slide), near.facts.lacks]).toEqual([[lines(27)], true, [1], [{ where: expect.stringContaining("slide 1"), words: expect.arrayContaining(["21"]) }]]);
});

test("through the command: a source is drawn with the settings after its name, the faces drawn with others are told, and the PDF opens as text", async () => {
  const file = besides({ "Raku.pptx": deckOf([slide(1, []), { ...slide(2, []), hidden: true }]) })["Raku.pptx"] ?? "";
  const office = cannedSoffice([facedPdf([["BAAAAA+DejaVuSans", "Raku 1"], ["CAAAAA+Carlito-Regular", "Verse 1"]])]);
  const made = join(dirname(file), "Raku.pdf");
  const said = await runAo(["new", made, "--from", `${file} · 2 slides a page · hidden slides too`], office.env);
  expect([said.exit, said.text]).toEqual([0, expect.stringMatching(/"Calibri Light" is not installed here, drawn with DejaVu Sans.*Calibri drawn with Carlito \(same widths\)/u)]);
  expect(readFileSync(join(`${made}.ao`, "pages/01.md"), "utf8")).toContain("Verse 1");
});

// The lines of book.md: sheets put in, moved, renamed, copied, hidden and taken out, the sheet the file opens on, and how each prints.
import { expect, test } from "vitest";
import { book, partsOf } from "../testing/book.ts";
import { folderSaved, type FolderSaved } from "../testing/folder.ts";
import { made } from "../testing/sheets.ts";

const FLEET = made(
  { Hires: [["Boat", "Hours"], ["Gig", 2], ["Skiff", 3], ["All", { f: "SUM(B2:B3)", v: 5 }]], Rates: [["Kind", "Rate"], ["Gig", 7], [{ f: "Hires!B4*2", v: 10 }]], Old: [["x"]] },
  (hires) => {
    hires.freeze = { rows: 1, cols: 0 };
    hires.notes.push({ ref: "A2", author: "Ann Teal", text: "Leaks" });
    hires.conditional.push({ sqref: "B2:B3", formula: "B2>2", dxf: "good" });
  },
  [{ name: "Hours_all", formula: "Hires!$B$4" }],
);
const sheets = (to: (lines: string[]) => string[], more: Parameters<typeof folderSaved>[1] = {}): Promise<FolderSaved> => folderSaved(FLEET, { "book.md": to, ...more });
const [HIRES, RATES, OLD] = ["1. Hires · frozen at A2 · opens here", "2. Rates", "3. Old"];

test("a sheet is put in, moved and taken out by its line, and a file of its own makes it too", async () => {
  const r = await sheets((l) => ["Notes", ...l, "Later"], { "sheets/Notes.md": () => ["A1: =Hires!B4"], "sheets/Later.md": () => ["1 | a | b", "2 | 1 | 2"], "sheets/Extra.md": () => ["A1: 5"] });
  expect(r.lines("book.md").map((l) => l.replace(" · one page wide", ""))).toEqual(["1. Notes", "2. Hires · frozen at A2 · opens here", "3. Rates", "4. Old", "5. Later", "6. Extra"]);
  expect([r.result("Notes!A1"), r.held("Later!B2"), r.held("Extra!A1")]).toEqual([5, 2, 5]);
  expect((await sheets(() => ["1. Old", "2. Rates", "3. Hires · frozen at A2 · opens here"])).lines("book.md")).toEqual(["1. Old", "2. Rates", "3. Hires · frozen at A2 · opens here"]);
  expect((await sheets((l) => l.filter((x) => x !== OLD))).lines("book.md")).toEqual([HIRES, RATES]);
});

test("a sheet's new name on its line is in every formula and name that reads it, and its looks stay", async () => {
  const r = await sheets((l) => l.map((x) => x.replace("Hires", "Hires 2027")));
  expect([r.held("Rates!A3"), r.result("Rates!A3"), r.model.names.map((n) => n.formula)]).toEqual(["='Hires 2027'!B4*2", 10, ["'Hires 2027'!$B$4"]]);
  expect(r.lines("format.md")[0]).toBe("## Hires 2027");
});

test("a copy of a sheet reads its own cells where the first reads its own, and may come without the figures typed", async () => {
  const r = await sheets((l) => [...l, "4. June · copy of Hires · figures empty", "5. May · copy of Hires", "6. Rates May · copy of Rates"], { "sheets/May.md": () => ["B2: 9"] });
  expect(["June!A2", "June!B2", "June!B4", "May!B2", "May!B4", "Rates May!A3"].map((at) => r.held(at.startsWith("Rates") ? "'Rates May'!A3" : at))).toEqual(["Gig", null, "=SUM(B2:B3)", 9, "=SUM(B2:B3)", "=Hires!B4*2"]);
  expect([r.result("June!B4"), r.result("May!B4")]).toEqual([0, 12]);
  const may = r.model.sheets.find((s) => s.name === "May");
  expect([may?.notes.length, may?.conditional.length, r.lines("book.md")[4]]).toEqual([1, 1, "5. May · frozen at A2"]);
});

test("a sheet is hidden, frozen and opened on by the words of its line, and one sheet always stays in view", async () => {
  const r = await sheets((l) => l.map((x) => (x === OLD ? "3. Old · hidden" : x === RATES ? "2. Rates · opens here" : x.replace("frozen at A2", "frozen at B3"))));
  expect(r.lines("book.md")).toEqual(["1. Hires · frozen at B3", "2. Rates · opens here", "3. Old · hidden"]);
  const none = await sheets((l) => l.map((x) => (/^\d/u.test(x) ? `${x.replace(" · opens here", "")} · hidden` : x)));
  expect([none.lines("book.md").filter((l) => !l.includes("hidden")).length, none.sent.refused.map((x) => x.reason.code)]).toEqual([1, ["last_visible_sheet"]]);
});

test("a sheet's line that no workbook can hold is refused, and the lines beside it are written", async () => {
  const bad = ["A/B", "History", "x".repeat(32), "hires", "June · copy of May"];
  const r = await sheets((l) => [...l.map((x) => (x === RATES ? "2. Rates · frozen at row 1" : x)), ...bad, "Good"]);
  expect([r.model.sheets.map((s) => s.name), r.not.length]).toEqual([["Hires", "Rates", "Old", "Good"], bad.length + 1]);
  const read = await sheets((l) => l.filter((x) => x !== HIRES));
  expect([read.model.sheets.length, read.sent.refused.map((x) => x.reason.code)]).toEqual([3, ["would_break_references"]]);
});

const SHEET = "/xl/worksheets/sheet1.xml";
const FULL = [
  '<printOptions horizontalCentered="1" headings="1" gridLines="1"/>',
  '<pageMargins left="0.25" right="0.25" top="1" bottom="0.5" header="0.2" footer="0.1"/>',
  '<pageSetup paperSize="9" fitToWidth="1" fitToHeight="1" pageOrder="overThenDown" orientation="portrait" blackAndWhite="1" cellComments="atEnd" errors="dash" firstPageNumber="4" useFirstPageNumber="1" copies="2"/>',
  '<headerFooter differentFirst="1" scaleWithDoc="0"><oddHeader>&amp;LBoats_x000a_2031</oddHeader><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter><firstHeader>&amp;CThe boats</firstHeader></headerFooter>',
].join("");
const printed = (after: string, before = ""): Uint8Array => book([{ name: "Boats", rows: [["Boat", "Pairs"], ...Array.from({ length: 60 }, (_, k) => [`dinghy ${k}`, 2 * k])], before, after }]);
const words = (file: Uint8Array, to: (line: string) => string): Promise<FolderSaved> => folderSaved(file, { "book.md": (l) => l.map((x) => (x.startsWith("1. ") ? to(x) : x)) });

test("every setting of a sheet's pages stands on its line, and one changed leaves the others as they were in the file", async () => {
  const file = printed(FULL, '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
  const line = [
    "1. Boats", "A4", "one page wide", "one page tall", "margins 1 in top, 0.25 in right, 0.5 in bottom, 0.25 in left", "header 0.2 in and footer 0.1 in from the edge", 'header "&LBoats\\n2031"', 'footer "&CPage &P of &N"',
    'first page header "&CThe boats"', 'first page footer ""', "centred across the page", "gridlines printed", "row and column headings printed", "pages across, then down", "black and white", "notes printed at the end", "errors printed as --", "page numbers from 4",
  ].join(" · ");
  const r = await words(file, (l) => {
    expect(l).toBe(line);
    return `${l} · landscape`;
  });
  expect(partsOf(r.file).get(SHEET)).toBe(partsOf(file).get(SHEET)?.replace('orientation="portrait"', 'orientation="landscape"'));
});

test("a sheet's pages are set by words, as Excel stores them, and a word taken off is unset", async () => {
  const set = "Legal · one page wide · 2 pages tall · margins 1.8 cm · header \"Boats, all\" · prints only A1:B40 · centred on the page · gridlines printed · prints row 1 atop each page";
  const r = await words(printed(""), (l) => `${l} · ${set}`);
  const xml = partsOf(r.file).get(SHEET) ?? "";
  expect(xml).toContain('<pageSetup paperSize="5" orientation="portrait" fitToWidth="1" fitToHeight="2"/>');
  expect(xml).toContain('<printOptions gridLines="1" horizontalCentered="1" verticalCentered="1"/>');
  expect([/<pageSetUpPr fitToPage="1"\/>/u.test(xml), /<oddHeader>([^<]*)</u.exec(xml)?.[1], Number(/<pageMargins[^>]* top="([^"]*)"/u.exec(xml)?.[1]).toFixed(4)]).toEqual([true, "Boats, all", "0.7087"]);
  expect([...(partsOf(r.file).get("/xl/workbook.xml") ?? "").matchAll(/<definedName name="([^"]+)" localSheetId="0">([^<]*)</gu)].map((m) => [m[1], m[2]]).toSorted()).toEqual([["_xlnm.Print_Area", "Boats!$A$1:$B$40"], ["_xlnm.Print_Titles", "Boats!$1:$1"]]);
  const off = await words(r.file, () => "1. Boats · Legal · scale 80%");
  expect(off.lines("book.md")).toEqual(["1. Boats · Legal · scale 80%"]);
});

test("a print area takes in the rows a save puts in it, and settings that fight or are none are refused", async () => {
  const r = await words(printed(""), (l) => `${l} · prints only A1:B61`);
  const more = await folderSaved(r.file, { "sheets/Boats.md": (l) => [...l, "insert 2 rows after 10", "A11: gig", "A12: skiff"] });
  expect(more.lines("book.md")).toEqual(["1. Boats · prints only A1:B63"]);
  for (const bad of ["one page wide · scale 80%", "one page wide · 2 pages wide", "A4 · one page thick", "prints only =OFFSET(A1,0,0,9,2)"]) {
    const not = await words(printed(""), (l) => `${l} · ${bad}`);
    expect([not.not.length, not.edits.length]).toEqual([1, 0]);
  }
});

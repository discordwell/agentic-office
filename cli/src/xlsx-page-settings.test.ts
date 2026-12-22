// Every setting of a sheet's pages the file holds is in its line in book.md: the paper, the pages it is fitted to, its
// scale, margins, header and footer, print area, order, centring, gridlines and headings (ECMA-376 Part 1, 18.3.1.46,
// 18.3.1.62, 18.3.1.63 and 18.3.1.70). A save that changes one leaves the rest as they were, each is set by its words,
// and one taken off is named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const NO_RENDERER = { PATH: "" };
const SHEET = "xl/worksheets/sheet1.xml";
const MARGINS = /<pageMargins[^>]*\/>/u;

/** Sheet "Rowlocks": a header and 60 boats with their pairs. */
function boats(): Uint8Array {
  const s = new XSheet("Rowlocks");
  s.line(1, 1, [{ v: "Boat" }, { v: "Pairs" }]);
  for (let r = 2; r <= 61; r++) s.line(r, 1, [{ v: `dinghy ${r - 1}` }, { v: r * 2 }]);
  return writeXlsx({ title: "Rowlocks", sheets: [s], names: [], date1904: false });
}

const partOf = (bytes: Uint8Array, name: string): string => {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const xml = partXml(opened.doc, `/${name}` as PartName);
  return xml?.ok === true ? xml.xml.text : "";
};
const saved = (file: string, name = SHEET): string => partOf(new Uint8Array(readFileSync(file)), name);

/** The boats with `setup` in place of the sheet's margins, and the sheet fitted to pages where `fit`. */
function fileWith(setup: string, fit: boolean): string {
  let bytes = boats();
  const text = partOf(bytes, SHEET);
  bytes = withPart(bytes, SHEET, MARGINS.exec(text)?.[0] ?? "</worksheet>", setup);
  const root = /<worksheet[^>]*>/u.exec(text)?.[0] ?? "";
  if (fit)
    bytes = withPart(bytes, SHEET, root, `${root}<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>`);
  return written("Rowlocks.xlsx", bytes);
}
const bookOf = (file: string): string => join(`${file}.ao`, "book.md");
const lineOf = (file: string): string =>
  readFileSync(bookOf(file), "utf8").split("\n").find((l) => l.startsWith("1. ")) ?? "";

/** The file saved with the sheet's line as `to` makes it. */
async function resaved(file: string, to: (line: string) => string): Promise<{ exit: number; text: string }> {
  const line = lineOf(file);
  writeFileSync(bookOf(file), readFileSync(bookOf(file), "utf8").replace(line, () => to(line)));
  return runAo(["save", file], NO_RENDERER);
}
async function opened(setup: string, fit = false): Promise<string> {
  const file = fileWith(setup, fit);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

const PLAIN = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
const FULL = [
  '<printOptions horizontalCentered="1" headings="1" gridLines="1"/>',
  '<pageMargins left="0.25" right="0.25" top="1" bottom="0.5" header="0.2" footer="0.1"/>',
  '<pageSetup paperSize="9" fitToWidth="1" fitToHeight="1" pageOrder="overThenDown" orientation="portrait" blackAndWhite="1" cellComments="atEnd" errors="dash" firstPageNumber="4" useFirstPageNumber="1" copies="2"/>',
  '<headerFooter differentFirst="1" scaleWithDoc="0"><oddHeader>&amp;L&amp;"Arial,Bold"Boat house · 2031</oddHeader><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter><firstHeader>&amp;CThe boats</firstHeader></headerFooter>',
].join("");

describe("a sheet's page settings", () => {
  it("keep one page tall in a save that turns the page", async () => {
    const file = await opened(`${PLAIN}<pageSetup fitToWidth="1" fitToHeight="1"/>`, true);
    const line = lineOf(file);
    const r = await resaved(file, (l) => `${l} · landscape`);
    expect({ line, exit: r.exit, setup: /<pageSetup[^>]*>/u.exec(saved(file))?.[0] }).toEqual({
      line: "1. Rowlocks · one page wide · one page tall",
      exit: 0,
      setup: expect.stringMatching(/^(?=.*orientation="landscape")(?=.*fitToWidth="1")(?=.*fitToHeight="1")/u) as string,
    });
  });

  it("are all shown, and all stay as they were in a save that turns the page", async () => {
    const file = await opened(FULL, true);
    expect(lineOf(file)).toBe(
      [
        "1. Rowlocks",
        "A4",
        "one page wide",
        "one page tall",
        "margins 1 in top, 0.25 in right, 0.5 in bottom, 0.25 in left",
        "header 0.2 in and footer 0.1 in from the edge",
        String.raw`header "&L&\"Arial,Bold\"Boat house · 2031"`,
        'footer "&CPage &P of &N"',
        'first page header "&CThe boats"',
        'first page footer ""',
        "centred across the page",
        "gridlines printed",
        "row and column headings printed",
        "pages across, then down",
        "black and white",
        "notes printed at the end",
        "errors printed as --",
        "page numbers from 4",
      ].join(" · "),
    );
    const before = saved(file);
    expect((await resaved(file, (l) => `${l} · landscape`)).exit).toBe(0);
    expect(saved(file)).toBe(before.replace('orientation="portrait"', 'orientation="landscape"'));
  });

  it("are set by their words on a sheet with none", async () => {
    const file = await opened(PLAIN);
    const r = await resaved(
      file,
      (l) =>
        `${l} · Legal · one page wide · 2 pages tall · margins 1.8 cm · header "Boats · all" · prints only A1:B40 · centred on the page · gridlines printed`,
    );
    const xml = saved(file);
    expect({
      exit: r.exit,
      fit: xml.includes('<pageSetUpPr fitToPage="1"/>'),
      setup: /<pageSetup [^>]*>/u.exec(xml)?.[0],
      options: /<printOptions[^>]*>/u.exec(xml)?.[0],
      top: Number(/<pageMargins[^>]* top="([^"]*)"/u.exec(xml)?.[1]).toFixed(4),
      header: /<oddHeader>([^<]*)</u.exec(xml)?.[1],
      area: /<definedName name="_xlnm.Print_Area" localSheetId="0">([^<]*)</u.exec(saved(file, "xl/workbook.xml"))?.[1],
    }).toEqual({
      exit: 0,
      fit: true,
      setup: '<pageSetup paperSize="5" orientation="portrait" fitToWidth="1" fitToHeight="2"/>',
      options: '<printOptions gridLines="1" horizontalCentered="1" verticalCentered="1"/>',
      top: "0.7087",
      header: "Boats · all",
      area: "Rowlocks!$A$1:$B$40",
    });
    expect(lineOf(file)).toBe(
      '1. Rowlocks · prints only A1:B40 · Legal · one page wide · 2 pages tall · margins 1.8 cm · header "Boats · all" · centred on the page · gridlines printed',
    );
  });

  it("are named in the receipt where a line leaves them out, but the paper, which stays", async () => {
    const file = await opened(FULL, true);
    const r = await resaved(file, () => '1. Rowlocks · one page wide · footer "&CPage &P of &N"');
    const xml = saved(file);
    expect(r.exit).toBe(0);
    expect(r.text).toContain("no longer set: `one page tall`, `margins 1 in top");
    expect(r.text).not.toContain('`footer "&CPage &P of &N"`');
    expect(xml).toContain('paperSize="9"');
    expect(xml).toContain('fitToHeight="0"');
    expect(xml).toContain('copies="2"');
    expect(xml).toContain('<headerFooter scaleWithDoc="0"><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter></headerFooter>');
    expect(xml).not.toContain("gridLines");
  });

  it("show a line's end in a header as the new line Excel makes of it, in book.md and in the pages drawn", async () => {
    const file = await opened(`${PLAIN}<headerFooter><oddHeader>&amp;LBoats_x000a_Spring</oddHeader><oddFooter>&amp;C_x000D_Page &amp;P</oddFooter></headerFooter>`);
    expect(lineOf(file)).toContain(String.raw`header "&LBoats\nSpring" · footer "&C\nPage &P"`);
    const office = cannedSoffice([textPdf([{ lines: ["Boats"] }])]);
    expect((await runAo(["look", file], office.env)).exit).toBe(0);
    const drawn = partOf(office.sent()[0] ?? new Uint8Array(), SHEET);
    expect(drawn).toContain("<oddHeader>&amp;LBoats\nSpring</oddHeader><oddFooter>&amp;C\nPage &amp;P</oddFooter>");
    // The file keeps them as they are, but for the one that changes.
    expect((await resaved(file, (l) => `${l.replace("Spring", "Summer")} · landscape`)).exit).toBe(0);
    expect(saved(file)).toContain("<oddHeader>&amp;LBoats\nSummer</oddHeader><oddFooter>&amp;C_x000D_Page &amp;P</oddFooter>");
  });

  it("keep the print area grown by the rows the same save inserts", async () => {
    const file = await opened(PLAIN);
    expect((await resaved(file, (l) => `${l} · prints only A1:B61`)).exit).toBe(0);
    const sheet = join(`${file}.ao`, "sheets", "Rowlocks.md");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\ninsert 2 rows after 10\nA11: gig\nA12: skiff\n`);
    expect((await resaved(file, (l) => `${l} · A4`)).exit).toBe(0);
    expect(lineOf(file)).toBe("1. Rowlocks · prints only A1:B63 · A4");
  });
});

describe("a line of book.md that cannot be written", () => {
  it.each([
    ["a scale beside pages to fit", "one page wide · scale 80%", "a sheet prints at a scale or fitted to a number of pages, not both"],
    ["two widths", "one page wide · 2 pages wide", "both one page wide and 2 pages wide"],
    ["a word of no setting", "A4 · one page thick", '"one page thick" is no word of a sheet\'s line: hidden, frozen at A5'],
    ["a formula for the cells that print", "prints only =OFFSET(A1,0,0,9,2)", "prints only A1:F40"],
  ])("names %s and what to write", async (_, words, why) => {
    const file = await opened(PLAIN);
    const before = saved(file);
    const r = await resaved(file, (l) => `${l} · ${words}`);
    expect(r.exit).toBe(1);
    expect(r.text).toContain(why);
    expect(saved(file)).toBe(before);
  });

  it("says that a paper taken off stays, and what to write for another", async () => {
    const file = await opened(`${PLAIN}<pageSetup paperSize="9"/>`);
    const r = await resaved(file, (l) => l.replace(" · A4", ""));
    expect(r.exit).toBe(1);
    expect(r.text).toContain("Rowlocks stays on A4: write the paper it is to print on in its place, A4, Letter, Legal or A3");
  });
});

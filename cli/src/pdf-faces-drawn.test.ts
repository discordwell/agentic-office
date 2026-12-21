// The receipt of a drawn PDF names each face the source's words are set in that another face drew, with the one that
// drew it, and no face that only a theme or a style names. Seen through a stand-in soffice.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writePptx } from "@agentic-office/bench/generator/pptx";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { facedPdf } from "./testing/faced-pdf.ts";
import { removeCopies } from "./testing/files.ts";
import { besides, removeFolders } from "./testing/page-files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeFolders();
  removeCanned();
});

/** The receipt's line on what drew the PDF. */
async function drawnBy(name: string, source: Uint8Array, drawing: Uint8Array): Promise<string> {
  const office = cannedSoffice([drawing]);
  const path = besides({ [name]: source })[name] ?? "";
  const said = await runAo(["new", join(dirname(path), "drawn.pdf"), "--from", path], office.env);
  expect([said.exit, office.sent().length]).toEqual([0, 1]);
  return said.text.split("\n").find((l) => l.startsWith("Drawn by")) ?? "";
}

const COLORS = {
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "22304A",
  lt2: "E7E6E6",
  accent1: "1F4E79",
  accent2: "C55A11",
  accent3: "70AD47",
  accent4: "FFC000",
  accent5: "5B9BD5",
  accent6: "A5A5A5",
  hlink: "0563C1",
  folHlink: "954F72",
};

/** A slide of these runs, a paragraph each, on a theme whose headings are Constantia and whose text is Calibri. */
const deck = (title: string | null, runs: readonly { readonly text: string; readonly font?: string }[]): Uint8Array =>
  writePptx({
    title: "Dowels",
    theme: { name: "Office", colors: COLORS, major: "Constantia", minor: "Calibri" },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title and Content",
        pieces: [
          ...(title === null
            ? []
            : [{ kind: "shape" as const, name: "Title 1", ph: { type: "title" as const, idx: 0 }, body: { paras: [{ runs: [{ text: title }] }] } }]),
          { kind: "shape", name: "Content 2", ph: { type: "body", idx: 1 }, body: { paras: runs.map((r) => ({ runs: [r] })) } },
        ],
      },
    ],
    charts: [],
    media: [],
  });

const other = (face: string, by: string): string =>
  `"${face}" is not installed here, drawn with ${by}, so its lines may end elsewhere`;

it("gives each face of a slide the one that drew its words, and no heading face where there is no heading", async () => {
  const source = deck(null, [
    { text: "Cotters lie by the saw", font: "Verdana" },
    { text: "Spindles stand by the drill" },
  ]);
  const line = await drawnBy(
    "dowels.pptx",
    source,
    facedPdf([
      ["BAAAAA+DejaVuSans", "Cotters lie by the saw"],
      ["CAAAAA+Carlito-Regular", "Spindles stand by the drill"],
    ]),
  );
  expect(line).toBe(
    `Drawn by the converter, not PowerPoint: ${other("Verdana", "DejaVu Sans")}; Calibri drawn with Carlito (same widths).`,
  );
}, 60_000);

it("reads a heading's face from the heading where its words stand in the text too", async () => {
  const line = await drawnBy(
    "dowels.pptx",
    deck("Cotters", [{ text: "Cotters and spindles lie by the saw" }, { text: "Ferrules hang by the door", font: "Verdana" }]),
    facedPdf([
      ["BAAAAA+DejaVuSerif-Bold", "Cotters"],
      ["CAAAAA+Carlito", "Cotters and spindles lie by the saw"],
      ["DAAAAA+DejaVuSans", "Ferrules hang by the door"],
    ]),
  );
  expect(line).toBe(
    `Drawn by the converter, not PowerPoint: ${other("Constantia", "DejaVu Serif")}; Calibri drawn with Carlito (same widths); ${other("Verdana", "DejaVu Sans")}.`,
  );
}, 60_000);

it("names the face a workbook's cells are set in, not the one its default style names", async () => {
  const s = new XSheet("Dowels");
  const set = { font: { name: "Corbel" } };
  s.line(1, 1, [{ v: "cotters", s: set }, { v: 4180, s: set }]);
  s.line(2, 1, [{ v: "spindles", s: set }, { v: 2075, s: set }]);
  const line = await drawnBy(
    "dowels.xlsx",
    writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false }),
    facedPdf(["cotters", "4180", "spindles", "2075"].map((t) => ["BAAAAA+DejaVuSans", t] as const)),
  );
  expect(line).toBe(`Drawn by the converter, not Excel: ${other("Corbel", "DejaVu Sans")}.`);
}, 60_000);

it("names the faces a Word file's runs are set in, and none that was drawn with itself", async () => {
  const run = (face: string, text: string): string =>
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  const path = wordFile("dowels.docx", run("Constantia", "Cotters lie by the saw") + run("Courier New", "Spindles stand by the drill"));
  const line = await drawnBy(
    "dowels.docx",
    new Uint8Array(readFileSync(path)),
    facedPdf([
      ["BAAAAA+DejaVuSerif", "Cotters lie by the saw"],
      ["CAAAAA+CourierNewPSMT", "Spindles stand by the drill"],
    ]),
  );
  expect(line).toBe(`Drawn by the converter, not Word: ${other("Constantia", "DejaVu Serif")}.`);
}, 60_000);

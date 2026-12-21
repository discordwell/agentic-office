// ao says a stand-in font has a face's widths only where that was measured: in a PDF, by the widths the file gives the
// font's characters; in a deck's folder, never of Caladea, whose installed copies are not all as wide as Cambria.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writePptx } from "@agentic-office/bench/generator/pptx";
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

const WORDS = "Cotters lie by the saw, 4180 of them, and spindles by the drill";
const NARROW = 0.96;

/** The receipt's line on what drew a Word file in Cambria, its PDF's Caladea `share` of Cambria's width. */
async function drawnBy(share: number): Promise<string> {
  const office = cannedSoffice([facedPdf([["BAAAAA+Caladea-Regular", WORDS]], share)]);
  const path = wordFile(
    "dowels.docx",
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="Cambria" w:hAnsi="Cambria"/></w:rPr><w:t>${WORDS}</w:t></w:r></w:p>`,
  );
  const said = await runAo(["new", join(dirname(path), "drawn.pdf"), "--from", path], office.env);
  expect(said.exit).toBe(0);
  return said.text.split("\n").find((l) => l.startsWith("Drawn by")) ?? "";
}

it("reads from a drawn PDF whether the face that stood in has the named face's widths", async () => {
  expect(await drawnBy(NARROW)).toBe(
    'Drawn by the converter, not Word: "Cambria" is not installed here, drawn with Caladea, so its lines may end elsewhere.',
  );
  expect(await drawnBy(1)).toBe("Drawn by the converter, not Word: Cambria drawn with Caladea (same widths).");
}, 60_000);

it("reads from a PDF made a Word file whether its font has the widths of the font Word is given", async () => {
  const fonts = async (share: number): Promise<string> => {
    const pdf = facedPdf(Array.from({ length: 6 }, () => ["BAAAAA+Caladea-Regular", WORDS] as const), share);
    const path = besides({ "dowels.pdf": pdf })["dowels.pdf"] ?? "";
    const said = await runAo(["new", join(dirname(path), "dowels.docx"), "--from", path], { PATH: "" });
    expect(said.exit).toBe(0);
    return said.text.split("\n").find((l) => l.startsWith("Caladea")) ?? "";
  };
  expect(await fonts(NARROW)).toBe(
    "Caladea, a font of the PDF, is not one Word has: it is set as Cambria, the nearest ao knows, so lines may end elsewhere.",
  );
  expect(await fonts(1)).toBe("Caladea, a font of the PDF, is set as Cambria, which has its widths.");
}, 60_000);

it("does not say in a deck's folder that Caladea has Cambria's widths", async () => {
  const rgb = "22304A";
  const colors = { dk1: rgb, lt1: "FFFFFF", dk2: rgb, lt2: "E7E6E6", accent1: rgb, accent2: rgb, accent3: rgb, accent4: rgb, accent5: rgb, accent6: rgb, hlink: rgb, folHlink: rgb };
  const deck = writePptx({
    title: "Dowels",
    theme: { name: "Office", colors, major: "Cambria", minor: "Calibri" },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title and Content",
        pieces: [
          { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [{ text: "Cotters" }] }] } },
        ],
      },
    ],
    charts: [],
    media: [],
  });
  const path = besides({ "dowels.pptx": deck })["dowels.pptx"] ?? "";
  const said = await runAo(["open", path], { PATH: "" });
  expect(said.exit).toBe(0);
  const theme = readFileSync(join(`${path}.ao`, "theme.md"), "utf8");
  expect(theme).toContain(
    "heading font Cambria (drawn here with Caladea, whose widths may differ) · body font Calibri (drawn here with Carlito, same widths)",
  );
}, 60_000);

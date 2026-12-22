// ao new <file.docx> --from <file.pdf>: words typed on a page as text boxes, as a person fills in a form that has no
// fields, are words of the Word file where each stands: on its label's line, before the words a mark ticks, or in a
// paragraph of their own. A callout stays a note, and a box typed on a scan is named with its words. ao open lists them
// all as notes. The page is drawn by hand, 612 pt by 792.
import { readFileSync } from "node:fs";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { picture, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const HIGH = 792;
const MS = 120_000;

/** A text box of 10 pt type, its box from the page's top left corner. */
const box = (text: string, x0: number, y0: number, x1: number, y1: number, keys = ""): string =>
  `<< /Type /Annot /Subtype /FreeText /F 4 /P 3 0 R /DA (/F 10 Tf 0 g) /Rect [${x0} ${HIGH - y1} ${x1} ${HIGH - y0}] /Contents (${text}) ${keys} >>`;

const page = (ops: readonly string[], boxes: readonly string[]): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${boxes.map((_, k) => `${6 + k} 0 R`).join(" ")}] >>`,
    stream("", ops.join("\n")),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...boxes,
  ]);

const FORM = [
  words(72, 72, "Ask for a berth", "F 16"),
  words(72, 110, "Name: ______________________"),
  words(72, 140, "Berth:"),
  rule(180, 142, 330, 142),
  words(90, 176, "The fee is paid"),
  rule(74, 168, 82, 168), rule(74, 176, 82, 176), rule(74, 168, 74, 176), rule(82, 168, 82, 176),
  words(72, 210, "The slip is kept for one season and is given back in October."),
  words(72, 300, "The harbour office reads each letter on the first of the month."),
];

it("holds what was typed on its label's line, before the words it ticks, or in a paragraph of its own", async () => {
  const pdf = written(
    "berth.pdf",
    page(FORM, [
      box("Odo Pelt", 104, 98, 300, 113),
      box("Slip 14", 182, 128, 330, 142),
      box("X", 73, 166, 84, 178),
      box("She leaks a little at the stern.\\rPlease lay her by the crane.", 72, 230, 420, 260),
      box("Only from May", 200, 198, 300, 212),
      box("Which month?", 430, 290, 560, 306, "/IT /FreeTextCallout /CL [420 480 430 490]"),
    ]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const made = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(made.exit, made.text).toBe(0);
  const lines = wordFactsOf(docx).paragraphs.map((p) => p.text);
  expect(lines).toEqual([
    "Ask for a berth",
    "Name: Odo Pelt",
    "Berth: Slip 14",
    "X The fee is paid",
    "The slip is kept for one season and is given back in October.",
    "Only from May",
    "She leaks a little at the stern.",
    "Please lay her by the crane.",
    "The harbour office reads each letter on the first of the month.",
  ]);
  expect(made.text).toContain("The 5 text boxes typed on page 1 are words of the Word file, where each stood.");
  expect(made.text).toContain("Not in the Word file: the PDF's note (page 1).");

  expect((await runAo(["open", pdf], { PATH: "" })).exit).toBe(0);
  const notes = readFileSync(`${pdf}.ao/notes.md`, "utf8");
  for (const said of ["Odo Pelt", "Slip 14", "Which month?"]) expect(notes).toContain(said);
}, MS);

it("names the words typed over a scan, which has no words to stand among", async () => {
  const pdf = written("scan.pdf", page([picture(0, 0, 612, 792)], [box("Odo Pelt", 104, 98, 300, 113)]));
  const made = await runAo(["new", pdf.replace(/\.pdf$/u, ".docx"), "--from", pdf], { PATH: "" });
  expect(made.exit).toBe(2);
  expect(made.text).toContain('The words typed over it as text boxes: page 1 "Odo Pelt".');
}, MS);

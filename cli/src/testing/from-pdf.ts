// The made-up PDFs of from-pdf/ for ao new --from's tests: each drawn by LibreOffice from a Word file whose body.md
// lines stand beside it (name.txt), or, for the picture, from an HTML page; scan.pdf is the letter drawn as one
// picture, ocr.pdf that picture over three lines of the letter as invisible text (the layer a scanner that reads its
// scans writes), mixed.pdf the table's page and that picture, scans.pdf mixed.pdf and scan.pdf joined, no-words.pdf
// two pages of shapes only. orchard.pdf is a tagged drawing of a report whose section headings are in a style of the
// file's own, which the PDF tags as plain paragraphs beside its tagged subsections. ledger.pdf and ledger-tagged.pdf
// draw a table with no rules over a page end, its head row filled and repeated on the next page, every cell centred
// top to bottom (set in the Word file's XML after ao made it, as the lines cannot say it).
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { written } from "./files.ts";
import { typedWords } from "./pdf-word.ts";

export const FROM_PDF: string = join(import.meta.dirname, "from-pdf");

/** A fixture PDF copied into a folder of its own, and the path of a Word file beside it. */
export function fromPdfFixture(name: string): { pdf: string; docx: string } {
  const pdf = written(name, new Uint8Array(readFileSync(join(FROM_PDF, name))));
  return { pdf, docx: pdf.replace(/\.pdf$/u, ".docx") };
}

/** A fixture's typed lines' words, as a reader sees them. */
export const fixtureWords = (name: string): string[] => typedWords(readFileSync(join(FROM_PDF, name), "utf8"));

// A PDF of hundreds of pages opens whole: each page with more lines than half an answer of the PDF's reader holds, so
// that no two of them are read in one answer.
import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterAll(removeCopies);

const PAGES = 410;
const LINES = 230;
const range = (n: number): number[] => Array.from({ length: n }, (_, k) => k);

/** Tall pages of one-word lines, large and small in turn, so that each is a paragraph of its own. */
function log(): Uint8Array {
  const line = (page: number, k: number): string =>
    `BT /F1 ${k % 2 === 0 ? 9 : 6} Tf 50 ${LINES * 11 - k * 11 + 20} Td (Buoy ${page}.${k + 1}) Tj ET`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${range(PAGES).map((i) => `${4 + i * 2} 0 R`).join(" ")}] /Count ${PAGES} >>`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...range(PAGES).flatMap((i) => [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 ${LINES * 11 + 60}] /Contents ${5 + i * 2} 0 R /Resources << /Font << /F1 3 0 R >> >> >>`,
      stream("", range(LINES).map((k) => line(i + 1, k)).join("\n")),
    ]),
  ]);
}

test("a PDF of 410 full pages is laid out, every page of it", { timeout: 180_000 }, async () => {
  const file = written("Buoys.pdf", log());
  expect(await ao("open", file)).toMatchObject({ exit: 0 });
  expect(readdirSync(join(`${file}.ao`, "pages")).filter((f) => f.endsWith(".md"))).toHaveLength(PAGES);
  expect(readFileSync(join(`${file}.ao`, "pages/410.md"), "utf8")).toContain("Buoy 410.180");
});

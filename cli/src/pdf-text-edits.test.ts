// A reviewer marks text edits in a PDF with carets (ISO 32000-1 12.5.6.11): a caret alone holds words to insert at its
// point, and a caret that a strikeout makes one change with (/IRT to it, /RT /Group, 12.5.6.2) holds the words that
// replace the struck ones. notes.md says of each caret where its words go, and of the strikeout which words it strikes,
// so an agent can carry the edits into the document they came from.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** Courier 11 pt: every character is 6.6 points across (its AFM), so the test knows where each one sits. */
const LINES = ["Quinces ripen by the kiln.", "Varnishers begin at noon."];
const annot = (body: string): string =>
  `<< ${body} /T (Wendeline Brunnock) /M (D:20330412090000Z) /F 4 /P 3 0 R >>`;

/**
 * A page of LINES from x 72, baselines 700 and 684. "Quinces" (x 72 to 118.2) is struck out by a strikeout grouped
 * with a caret just after it that holds "Medlars"; a caret in the space after "Varnishers" (x 138 to 144.6) holds
 * " and glazers", its rectangle wider on the right than the caret by its /RD.
 */
const marked = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R 7 0 R 8 0 R] >>",
    stream(
      "",
      LINES.map((l, i) => `BT /F1 11 Tf 72 ${700 - 16 * i} Td (${l}) Tj ET`).join("\n"),
    ),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>",
    annot("/Sub#74ype /Caret /R#65ct [117.5 696 125.5 710] /Contents (Medlars) /Sy /None"),
    annot(
      "/Sub#74ype /StrikeOut /R#65ct [71 696 119 710] /QuadPoints [72 708 118.2 708 72 697 118.2 697] /IRT 6 0 R /RT /Group",
    ),
    annot(
      "/Sub#74ype /Caret /R#65ct [137 680 170 694] /RD [0 0 25 0] /Contents ( and glazers) /Sy /None",
    ),
  ]);

const lineWith = (notes: string, words: string): string =>
  notes.split("\n").find((l) => l.includes(words)) ?? "";
const anchor = (line: string): string => /^\{(\w{6})\}/u.exec(line)?.[1] ?? "none";

describe("a reviewer's text edits in notes.md", () => {
  it("says which words a replacement strikes and where an insertion goes", async () => {
    const file = written("Orchard.pdf", marked());
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const notes = readFileSync(join(`${file}.ao`, "notes.md"), "utf8");
    const caret = lineWith(notes, "Medlars");
    const strike = lineWith(notes, "strikeout");
    // The replacement: the caret names the struck words and the strikeout; the strikeout its words and the caret.
    expect(caret).toContain('replacing "Quinces"');
    expect(caret).toContain(`{${anchor(strike)}}`);
    expect(strike).toContain('"Quinces"');
    expect(strike).toContain(`{${anchor(caret)}}`);
    // The insertion: the words on each side of the caret's point.
    const insert = lineWith(notes, "and glazers");
    expect(insert).toContain('after "Varnishers"');
    expect(insert).toContain('before "begin');
  });
});

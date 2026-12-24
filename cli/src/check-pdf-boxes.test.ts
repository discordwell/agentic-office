// ao check on a form whose boxes do not show their answers whole: more lines than the box has room for at the field's
// size, and a look that was drawn from a part of the value, as in a field of one cell a letter.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const TURNS = ["The gate sticks in wet weather", "The lamp by the door is out", "Two planks of the quay are loose", "The hoist wants a new rope"];

/** A form of one field, its answer's look drawn as `look`. */
function form(name: string, answer: string, flags: string, high: number, look: string): string {
  return written(
    "Report.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DR << /Font << /F 5 0 R >> >> >> >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [6 0 R] >>",
      stream("", words(72, 60, "Report of the week")),
      "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      `<< /Type /Annot /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (${name}) /TU (${name}) /V (${answer}) ${flags} /DA (/F 10 Tf 0 g) /Re#63t [200 500 400 ${500 + high}] /F 4 /AP << /N 7 0 R >> >>`,
      stream(`/Type /XObject /Sub#74ype /Form /BBox [0 0 200 ${high}] /Resources << /Font << /F 5 0 R >> >>`, `/Tx BMC ${look} EMC`),
    ]),
  );
}
const inLines = (high: number): string => form("Faults", TURNS.join("\\n"), "/Ff 4096", high, TURNS.map((t, k) => `BT /F 10 Tf 2 ${high - 12 - 12 * k} Td (${t}) Tj ET`).join("\n"));
/** The same turns in letters of six points, the field's size too. */
function inSmall(high: number): string {
  const file = form("Faults", TURNS.join("\\n"), "/Ff 4096", high, TURNS.map((t, k) => `BT /F 6 Tf 2 ${high - 7.2 * (k + 1)} Td (${t}) Tj ET`).join("\n"));
  // As many bytes as before, as the file counts them.
  return written("Report.pdf", Buffer.from(readFileSync(file, "latin1").replace("/DA (/F 10 Tf", "/DA (/F 06 Tf"), "latin1"));
}
const cells = (drawn: string, wide = 20): string => form("Account number", "4021977338", "/Ff 16777216 /MaxLen 10", 18, [...drawn].map((c, k) => `BT /F 10 Tf ${7 + wide * k} 5 Td (${c}) Tj ET`).join("\n"));

const findings = async (file: string): Promise<string[]> => (await runAo(["check", file], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

it("names an answer of more lines than its box has room for, with the size at which they all stand in it", async () => {
  expect(await findings(inLines(40))).toEqual([
    '- the form: the box of "Faults" has no room for all of its answer: it stops at "…of the quay are loose". Let the box take all the room printed for it, or set its letters at 7 pt in /DA, and draw the look (/AP) anew at that size.',
  ]);
  expect(await findings(inLines(64))).toEqual([]);
});

it("gives no size for letters where only ones too small to read stand in the box", async () => {
  for (const high of [30, 31, 32, 33])
    expect(await findings(inSmall(high)), `${high}`).toEqual([
      expect.stringMatching(/^- the form: the box of "Faults" has no room .* Let the box take all the room printed for it, or carry the answer on on a page of its own and say so in the box\.$/u),
    ]);
});

it("names an answer whose look begins left of its box, if the box has room for it", async () => {
  // As a library draws it that sets the figures of a field of cells in the middle by the width of one cell.
  const from = (x: number): string => form("Account number", "4021977338", "/Ff 16777216 /MaxLen 10", 18, `BT /F 10 Tf ${x} 5 Td (4021977338) Tj ET`);
  expect(await findings(from(-17.8))).toEqual([
    '- the form: the look (/AP) of "Account number" begins left of the box, which cuts the first letters off: it shows "1977338", where its answer is "4021977338". Draw it anew within the box, one letter to a cell where the field has cells (pymupdf\'s `widget.update()` does so).',
  ]);
  expect(await findings(from(2))).toEqual([]);
});

it("says how a field of cells is drawn beside the answers that show nothing", async () => {
  expect(await findings(form("Account number", "4021977338", "/Ff 16777216 /MaxLen 10", 18, ""))).toEqual([
    '- the form: "Account number" holds "4021977338" and shows nothing in many viewers. Write each field\'s look (/AP) with its value, not the value alone. "Account number" takes one letter to a cell (pymupdf\'s `widget.update()` does so, and pypdf may set the letters left of the box).',
  ]);
});

it("names a field of cells whose look leaves out figures of its value, or draws them all at one spot", async () => {
  expect(await findings(cells("7338"))).toEqual([
    '- the form: the look (/AP) of "Account number" shows "7338", where its answer is "4021977338". Draw its look anew from the whole answer, one letter to a cell where the field has cells (pymupdf\'s `widget.update()` does so).',
  ]);
  expect(await findings(cells("4021977338", 0))).toEqual(['- the form: the look (/AP) of "Account number" draws the letters of the answer one on another. Draw it anew, one letter to a cell (pymupdf\'s `widget.update()` does so).']);
  expect(await findings(cells("4021977338"))).toEqual([]);
});

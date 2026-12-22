// ao check on what a script draws on a PDF's page: lines that run through its own new words, and a sum whose minus the
// font did not have.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const page = (...drawn: readonly string[]): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> >>",
    stream("", [words(72, 100, "Plan of the lower boat house"), ...drawn].join("\n")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);
async function findings(...drawn: readonly string[]): Promise<string[]> {
  const args = ["check", written("Boat house, with notes.pdf", page(...drawn)), "--against", written("Boat house.pdf", page())];
  return (await runAo(args, { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
}

const NOTE = words(72, 400, "Oil the hinge of the long door");
/** From (90, 300 down the page) to well under the note: through its words. */
const LEADER = "q 1 0 0 RG 90 492 m 160 300 l S Q";

it("names new words that a new line runs through, and none that it stops at, strikes out or is drawn under", async () => {
  expect(await findings(NOTE, LEADER)).toEqual([
    '- page 1: new lines run through the new words "Oil the hinge of the long door". Set each note beside what it speaks of, or lead its line round the words.',
  ]);
  expect(await findings(NOTE, "q 1 0 0 RG 90 492 m 110 410 l S Q")).toEqual([]);
  expect(await findings("q 1 0 0 RG 90 740 m 160 650 l S Q")).toEqual([]);
  expect(await findings(LEADER, "q 1 g 60 380 300 30 re f Q", NOTE)).toEqual([]);
});

it("names a sum that shows a dot for its minus, and no product", async () => {
  expect(await findings(words(72, 400, "5y = 16 \u00b7 6 = 10, not 8"))).toEqual([
    '- page 1: "16 \u00b7 6 = 10" shows "\u00b7" where "\u2212" is meant: the font has no such sign. Write "-" there, or set the words in a font that has the sign, and look for other signs of yours lost so.',
  ]);
  expect(await findings(words(72, 400, "16 \u00b7 6 = 96"))).toEqual([]);
});

// ao check on a PDF that something else than ao changed, against the PDF as it was: answers that no viewer shows, words
// left under a box or printed over others, pages with nothing on them; and nothing where a change was made as it should be.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** What ao check says of `now` against `old`, a line a finding. */
async function findings(now: Uint8Array, old: Uint8Array): Promise<string[]> {
  const { exit, text } = await runAo(["check", written("Mooring.pdf", now), "--against", written("Mooring, as it was.pdf", old)], { PATH: "" });
  const lines = text.split("\n").filter((l) => l.startsWith("- "));
  expect(exit).toBe(lines.length === 0 ? 0 : 1);
  return lines;
}

const DAY = words(72, 100, "The mooring is free from 4 May 2027.");
const FEE = words(72, 130, "The fee is 85 pounds a season.");
const LETTER = drawnPdf([[DAY, FEE]]);

/** A form of one field, "Boat", holding `value`, its look drawn with `drawn`. */
const form = (value: string, drawn: string | null): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 11 Tf 72 700 Td (Boat) Tj ET"),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Sub#74ype /Widget /P 3 0 R /FT /Tx /T (boat) /TU (Boat) /V (${value}) /DA (/Helv 11 Tf 0 g) /F 4 /Re#63t [140 694 400 712]${drawn === null ? "" : " /AP << /N 7 0 R >>"} >>`,
    stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 260 18] /Resources << /Font << /Helv 5 0 R >> >>", drawn === null || drawn === "" ? "/Tx BMC EMC" : `/Tx BMC q BT /Helv 11 Tf 2 5 Td (${drawn}) Tj ET Q EMC`),
  ]);

describe("ao check on a PDF against the PDF as it was", () => {
  it("names an answer the form holds and no viewer draws, one that shows as it was, and one that is gone", async () => {
    const old = form("Petrel", "Petrel");
    expect(await findings(form("Puffin", "Puffin"), old)).toEqual([]);
    expect(await findings(form("Puffin", null), old)).toEqual([
      '- the form: "Boat" holds "Puffin" and shows nothing in many viewers. Write each field\'s look (/AP) with its value, not the value alone.',
    ]);
    expect(await findings(form("Puffin", "Petrel"), old)).toEqual([
      '- the form: "Boat" holds "Puffin" and shows "Petrel" in many viewers. Write each field\'s look (/AP) with its value, not the value alone.',
    ]);
    expect(await findings(form("", ""), old)).toEqual([
      '- the form: "Boat" is empty, where the file held "Petrel". Write it again, or say in your reply that it was emptied.',
    ]);
  });

  it("names words left under the box drawn over them, and not a line written anew", async () => {
    const covered = drawnPdf([[DAY, FEE, "q 1 g 70 685 300 16 re f Q", words(72, 100, "The mooring is free from 11 May 2027.")]]);
    expect(await findings(covered, LETTER)).toEqual([
      '- page 1: "The mooring is free from 4 May…" lies under what is drawn over it, where anyone can copy it out. Take the words themselves out of the page, and draw nothing over them.',
    ]);
    expect(await findings(drawnPdf([[words(72, 100, "The mooring is free from 11 May 2027."), FEE]]), LETTER)).toEqual([]);
  });

  it("names words printed over others, and a page with nothing on it", async () => {
    const over = drawnPdf([[DAY, FEE, words(90, 126, "Paid by the harbour office in April")], []]);
    expect(await findings(over, LETTER)).toEqual([
      '- page 1: "Paid by the harbour office in April" is printed over "The fee is 85 pounds a season.". Move one of the two clear of the other, or take the old words out.',
      "- page 2: it is empty. Take the page out, or put back what stood on it.",
    ]);
  });
});

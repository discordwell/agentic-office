// ao check on a PDF that something else than ao changed, against the PDF as it was: answers that no viewer shows, words
// left under a box or printed over others, pages with nothing on them; and nothing where a change was made as it should be.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, turned, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { formOf } from "./testing/pdf-form.ts";
import { taggedPdf } from "./testing/tagged-pdf.ts";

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

const form = (value: string, drawn: string | null): Uint8Array => formOf([{ name: "Boat", value, drawn }]);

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
      '- the form: "Boat" is empty, where the file held "Petrel". Say in your reply that it was emptied, or fill it in where the request gives the answer.',
    ]);
  });

  it("names the fields that still print the form's own prompt where others that printed it were filled in", async () => {
    const boats = (...answers: string[]): Uint8Array => formOf(["Boat", "Owner", "Berth", "Mast", "Hull"].map((name, k) => ({ name, value: answers[k] ?? "Write here", drawn: answers[k] ?? "Write here" })));
    expect(await findings(boats("Petrel", "Ines Holt", "", "9 m"), boats())).toEqual([
      '- the form: a field still prints the form\'s own prompt "Write here" ("Hull"), where 3 others were filled in. Fill it in only where the request gives the answer; else empty it and name it in your reply. Never make one up.',
    ]);
    expect(await findings(boats("Petrel", "Ines Holt"), boats())).toEqual([]);
  });

  it("asks for no made-up answer where one says openly that it is not known", async () => {
    expect(await findings(form("TBC", "TBC"), form("", ""))).toEqual([
      expect.stringMatching(/^- the form.*: "TBC" stands there for what is not known yet\. Write it only if the request or the file gives it; else leave it as it stands and name it in your reply\. Never make one up\.$/u),
    ]);
    expect(await findings(form("Rent to be agreed", "Rent to be agreed"), form("", ""))).toEqual([]);
  });

  it("names words left under the box drawn over them, and not a line written anew", async () => {
    const covered = drawnPdf([[DAY, FEE, "q 1 g 70 685 300 16 re f Q", words(72, 100, "The mooring is free from 11 May 2027.")]]);
    expect(await findings(covered, LETTER)).toEqual([
      '- page 1: "The mooring is free from 4 May…" lies under what is drawn over it, where anyone can copy it out. Take the words themselves out of the page if nobody is to read them; if they are to be read, set what covers them behind them.',
    ]);
    expect(await findings(drawnPdf([[words(72, 100, "The mooring is free from 11 May 2027."), FEE]]), LETTER)).toEqual([]);
  });

  it("names the whole word where something hides the foot of its last letters", async () => {
    const foot = "q 1 g 190 655 60 10 re f Q";
    expect(await findings(drawnPdf([[DAY, FEE, foot]]), LETTER)).toEqual(['- page 1: "season" is hidden in part by what is drawn over it. Make what is drawn there smaller, or move it clear of the words.']);
  });

  it("leaves words drawn again at the same place, each over a white ground of its own", async () => {
    // Three lines of a diagram end at one place, each drawn with its "0..1" and with other words after it; a reader has "000......111".
    const end = (x: number, k: number): string[] => [`q 1 g ${x} 582.5 17 11 re f Q`, words(x, 208, "0..1"), ...Array.from({ length: 8 }, (_, i) => words(72 + 150 * k, 300 + 20 * i, `Berth ${i + 1}${k}`))];
    expect(await findings(drawnPdf([[DAY, FEE, ...[72, 72.7, 72.7].flatMap(end)]]), LETTER)).toEqual([]);
  });

  it("names words printed over others, and a page with nothing on it", async () => {
    const over = drawnPdf([[DAY, FEE, words(90, 126, "Paid by the harbour office in April")], []]);
    expect(await findings(over, LETTER)).toEqual([
      '- page 1: "Paid by the harbour office in April" is printed over "The fee is 85 pounds a season.". Move one of the two clear of the other, or take the old words out.',
      "- page 2: it is empty. Take the page out, or say in your reply why it is empty.",
    ]);
  });

  it("names words that a box drawn over the line beside them hides in part", async () => {
    const high = "q 1 g 70 665 300 36 re f Q";
    expect(await findings(drawnPdf([[DAY, FEE, high, words(72, 100, "The mooring is free from 11 May 2027.")]]), LETTER)).toEqual([
      expect.stringContaining("The mooring is free from 4 May"),
      expect.stringContaining('"The fee is 85 pounds a season" is hidden in part by what is drawn over it. Make what is drawn there smaller, or move it clear of the words.'),
    ]);
  });

  it("names words under a filled text box or shape set on the page as a note, and none under one with no ground", async () => {
    const noted = (note: string): Uint8Array =>
      pdfBytes([
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${note === "" ? "" : "6 0 R"}] >>`,
        stream("", `${DAY}\n${FEE}`),
        "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
        ...(note === "" ? [] : [note]),
      ]);
    const box = (rest: string): string => `<< /Type /An#6eot /Re#63t [70 655 300 675] /F 4 ${rest} >>`;
    const said = '- page 1: "The fee is 85 pounds a season." lies under a filled box set on the page as a note: anyone can move it, or copy it out. Take the words themselves out of the page, and write the new ones in their place.';
    expect(await findings(noted(box("/Sub#74ype /FreeText /C [1 1 1] /DA (/Helv 10 Tf 0 g) /Contents (The fee is 90 pounds a season.)")), noted(""))).toEqual([said]);
    expect(await findings(noted(box("/Sub#74ype /Square /C [1 1 1] /IC [1 1 1]")), noted(""))).toEqual([said]);
    expect(await findings(noted(box("/Sub#74ype /Square /C [1 0 0]")), noted(""))).toEqual([]);
  });

  it("has a note moved, or the words taken out, where most of what it covers is empty paper", async () => {
    const noted = (at: string): Uint8Array =>
      pdfBytes([
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${at === "" ? "" : "6 0 R"}] >>`,
        stream("", `${DAY}\n${FEE}`),
        "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
        ...(at === "" ? [] : [`<< /Type /An#6eot /Sub#74ype /FreeText /Re#63t [${at}] /F 4 /C [1 1 0.8] /DA (/Helv 10 Tf 0 g) /Contents (Ask for ninety pounds, and say by when.) >>`]),
      ]);
    expect(await findings(noted("70 475 300 675"), noted(""))).toEqual([
      '- page 1: "The fee is 85 pounds a season." lies under a filled box set on the page as a note, which hides it. Move the box clear of it; or, if it is to go, take the words themselves out of the page.',
    ]);
    expect(await findings(noted("70 650 300 700"), noted(""))).toEqual([expect.stringContaining("Take the words themselves out of the page, and write the new ones in their place.")]);
  });

  it("has a note moved that hides words where the other new notes stand clear of all words", async () => {
    const noted = (boxes: readonly string[]): Uint8Array =>
      pdfBytes([
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${boxes.map((_, i) => `${6 + i} 0 R`).join(" ")}] >>`,
        stream("", `${DAY}\n${FEE}`),
        "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
        ...boxes.map((at) => `<< /Type /An#6eot /Sub#74ype /Square /Re#63t [${at}] /F 4 /C [1 1 0.6] /IC [1 1 0.6] >>`),
      ]);
    expect(await findings(noted(["70 655 300 675", "320 655 420 675", "70 500 300 520"]), noted([]))).toEqual([
      '- page 1: "The fee is 85 pounds a season." lies under a filled box set on the page as a note, which hides it. Move the box clear of it, as the other new ones are.',
    ]);
  });

  it("leaves words turned on their side or aslant, whose letters stand over one another in no reader's eyes", async () => {
    const tag = [turned(300, 300, 90, "Twelve pounds a dozen"), turned(150, 400, 30, "Fresh from the north quay"), words(170, 380, "Every morning")];
    expect(await findings(drawnPdf([[DAY, FEE, ...tag]]), LETTER)).toEqual([]);
  });

  it("says nothing of tags that a page written anew has not", async () => {
    const tagged = taggedPdf({ rows: 1, cols: 2, head: 1 }, [[{ row: 0, col: 0, ops: [DAY] }, { row: 0, col: 1, ops: [FEE] }]]);
    expect(await findings(LETTER, tagged)).toEqual([]);
  });
});

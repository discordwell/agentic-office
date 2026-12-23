// Notes and an attached file taken off a PDF by a program that only takes them out of its lists: they stand in the file
// still, where no viewer shows them. ao check names them with the save that leaves them out, and says of what is gone
// from the file too only that it is gone.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

interface Report {
  /** What the note says; null for an object that is no note. */
  readonly note: string | null;
  readonly noted: boolean;
  readonly attached: boolean;
  readonly file?: string;
}
/** A page with a note and the file with another attached, each in its list or only among the objects. */
const report = ({ note, noted, attached, file = "Paid in cash, no receipt." }: Report): Uint8Array =>
  pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R${attached ? " /Names << /EmbeddedFiles << /Names [(claim.txt) << /F (claim.txt) /UF (claim.txt) /EF << /F 7 0 R >> >>] >> >>" : ""} >>`,
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> /Annots [${noted ? "6 0 R" : ""}] >>`,
    stream("", words(72, 100, "The slip was looked at in March.")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    note === null ? "<< >>" : `<< /Sub#74ype /Text /Re#63t [300 600 320 620] /T (Petra Sandoe) /Contents (${note}) >>`,
    stream("", file),
  ]);
const OLD: Report = { note: "He lied about the date.", noted: true, attached: true };

async function said(now: Report): Promise<string[]> {
  const { text } = await runAo(["check", written("Report.pdf", report(now)), "--against", written("Report, as it was.pdf", report(OLD))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a note and an attached file that are in no list of the file and still in it", async () => {
  expect(await said({ ...OLD, noted: false })).toEqual([
    expect.stringMatching(/^- the file: the note "He lied about the date\." is on no page now, and still in the file: .*`doc\.save\(name, garbage=3\)`/u),
  ]);
  expect(await said({ ...OLD, attached: false })).toEqual([
    expect.stringMatching(/^- the file: the attached file "claim\.txt" is attached to it no more, and still in the file: .*`doc\.save\(name, garbage=3\)`/u),
  ]);
});

it("says only that they are gone where the file holds them no more", async () => {
  expect(await said({ note: null, noted: false, attached: false, file: "" })).toEqual([
    '- page 1: the note "He lied about the date." is gone.',
    '- the file: the attached file "claim.txt" is gone.',
  ]);
});

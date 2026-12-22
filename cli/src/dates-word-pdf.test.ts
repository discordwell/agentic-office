// A date a Word or PDF save writes that the file gives nowhere is named in its receipt, as a workbook's and a deck's
// are (dates-said.ts), so the agent checks it came from the request: in a Word file, a line's words, a comment's or a
// note's; in a PDF, a note's words, a printed note's or a field's value. A date the file gives, in any form, is not.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { addNotes } from "./testing/pdf-written.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HEAD =
  "Dates this save wrote that the file gives nowhere, each to check against the request:";

/** The receipt's lines under its dates heading, up to the next line that is not one of them. */
function datesSaid(receipt: string): string[] {
  const lines = receipt.split("\n");
  const at = lines.indexOf(HEAD);
  if (at < 0) return [];
  const end = lines.findIndex((l, i) => i > at && !l.startsWith("- "));
  return lines.slice(at + 1, end < 0 ? undefined : end);
}

/** The dates a receipt names, as quoted, in its order. */
const quoted = (receipt: string): string[] =>
  datesSaid(receipt).map((l) => /: "([^"]*)"$/u.exec(l)?.[1] ?? l);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

describe("a Word save", () => {
  it("does not name the day a ↳ line stamps on a change of its own, once that line is turned to accept", async () => {
    const file = wordFile("Hall booking.docx", para("The hall opens at nine."));
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    editBody(file, (lines) => lines.map((l) => l.replace("at nine", "at ten")));
    expect((await runAo(["save", file, "--track"], NO_RENDERER)).exit).toBe(0);
    editBody(file, (lines) => lines.map((l) => l.replace("↳ your pending", "↳ your accept")));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("accepted");
    expect(datesSaid(saved.text)).toEqual([]);
  });

  it("names a date its lines or comments give that the file gives nowhere, and not one it gives", async () => {
    const file = wordFile(
      "Hall booking.docx",
      [para("The hall opens on 3 March 2027."), para("Bring your own cups.")].join(""),
    );
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    editBody(file, (lines) =>
      lines.flatMap((l) =>
        l.endsWith("The hall opens on 3 March 2027.")
          ? [l.replace("3 March 2027.", "March 3, 2027, at noon.")]
          : l.endsWith("Bring your own cups.")
            ? [
                l,
                '↳ comment on "cups": Ask the caretaker by 9 June 2027.',
                "Keys go back by 14 April 2027.",
              ]
            : [l],
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, dates: quoted(saved.text) }).toEqual({
      exit: 0,
      dates: ["9 June 2027", "14 April 2027"],
    });
    expect(datesSaid(saved.text).every((l) => /^- body\.md line \d+: "/u.test(l))).toBe(true);
  });
});

const field = (name: string, label: string, y: number): string =>
  `<< /FT /Tx /T (${name}) /TU (${label}) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [250 ${y} 400 ${y + 16}] >>`;

/** A tour form: a line of text that gives a date, and a box for the tour's date. */
const tour = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R] /DR << /Font << /Helv 6 0 R >> >> /DA (/Helv 0 Tf 0 g) >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 6 0 R >> >> /Annots [5 0 R] >>",
    stream(
      "",
      [
        "BT /F1 10 Tf 72 740 Td (Tours run from 3 March 2027.) Tj ET",
        "BT /F1 10 Tf 72 704 Td (Date of the tour) Tj ET",
      ].join("\n"),
    ),
    field("tour", "Date of the tour", 700),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

describe("a PDF save", () => {
  it("names a date its notes or field values give that the file gives nowhere, and not one it gives", async () => {
    const file = written("Tour.pdf", tour());
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const fields = join(`${file}.ao`, "fields.md");
    const text = readFileSync(fields, "utf8");
    const line = text.split("\n").find((l) => l.startsWith("{") && l.includes("Date of the tour"));
    if (line === undefined) throw new Error("fields.md has no line for the tour's date");
    writeFileSync(
      fields,
      text.replace(line, `${line.slice(0, line.lastIndexOf(":") + 1)} 12 May 2027`),
    );
    addNotes(file, [
      'printed on page 1 "Tours run from": Tours begin March 3, 2027.',
      'on page 1 "Date of the tour": The last tour is on 30 June 2027.',
    ]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, dates: quoted(saved.text) }).toEqual({
      exit: 0,
      dates: ["12 May 2027", "30 June 2027"],
    });
  });
});

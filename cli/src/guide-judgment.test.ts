// What the guides tell a model about the parts of a document it adds or fills. A new section, part, row or slide
// carries all its siblings carry, and in a deck a value it lacks is proposed from theirs and said. A length is met by
// cutting what matters least before margins, spacing or type size. A form field or a number cell holds a plain value;
// a doubt goes in the reply or beside the cell. The user's source data and other people's notes and comments stay as
// they are. Pages read on paper take printed notes. A change in percent is measured from the value it changed from.
// Read from the guides of new files as `ao new` lays them out, and of PDFs as `ao open` lays them out.
import { readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

async function guide(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  return readFileSync(join(`${file}.ao`, "README.md"), "utf8");
}

/** README.md and notes.md of a PDF as ao open lays it out. */
async function pdfGuide(name: string, bytes: Uint8Array): Promise<string> {
  const file = written(name, bytes);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return ["README.md", "notes.md"]
    .map((f) => readFileSync(join(`${file}.ao`, f), "utf8"))
    .join("\n");
}

const HELV = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
/** A page with one text field, "Coupons", after its printed label. */
const oneField = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [5 0 R] /DR << /Font << /Helv 6 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 6 0 R >> >> /Annots [5 0 R] >>",
    stream("", "BT /F1 10 Tf 72 700 Td (Coupons) Tj ET"),
    "<< /FT /Tx /T (coupons) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /Rect [120 694 220 712] >>",
    HELV,
  ]);
/** A page with a printed box for an answer under the words that ask for it. */
const onePlace = (): Uint8Array =>
  letterPage([
    "0 G 0.75 w 72 600 360 40 re S",
    "BT /F1 10 Tf 72 650 Td (Full name of the person signing) Tj ET",
  ]);

describe("a new part of a series", () => {
  it("in a deck, carries what its siblings carry, a missing value proposed from theirs and said", async () => {
    expect(await guide("Deck.pptx")).toMatch(
      /A new part or slide carries all its siblings carry \(a divider, a number, an agenda or contents row\); a value it lacks is proposed from theirs and said\./u,
    );
  });

  it("in a Word file, carries what its siblings carry", async () => {
    expect(await guide("Memo.docx")).toMatch(
      /a new section or row carries all its siblings carry/u,
    );
  });

  it("in a workbook, carries the look, formulas and totals of the rows, columns or sheets like it", async () => {
    expect(await guide("Book.xlsx")).toMatch(
      /a new row, column or sheet among like ones carries all they carry \(look, formulas, totals\)/u,
    );
  });
});

describe("a length", () => {
  it("is met in a Word file by cutting what matters least before margins, spacing or type size, and saying so", async () => {
    expect(await guide("Memo.docx")).toMatch(
      /To meet a length, cut or condense what matters least before margins, spacing or type size, and say what you cut\./u,
    );
  });
});

describe("a value in a field or a number cell", () => {
  it("is written plain in a PDF form's field, a doubt in the reply", async () => {
    expect(await pdfGuide("Form.pdf", oneField())).toMatch(
      /Write each value plain, as the form asks, a date in its format; doubt goes in the reply/u,
    );
  });

  it("is written plain in a printed form's place", async () => {
    expect(await pdfGuide("Sheet.pdf", onePlace())).toMatch(
      /To answer, write a plain value after the colon/u,
    );
  });

  it("is a number alone in a workbook's number cell, a doubt never in it", async () => {
    expect(await guide("Book.xlsx")).toMatch(
      /each doubt about the data goes in the file, not only your reply, and never in a number cell/u,
    );
  });
});

describe("the user's data and other people's notes", () => {
  it("stay as they are in a workbook, new inputs and working where asked or beside them", async () => {
    expect(await guide("Book.xlsx")).toMatch(
      /Leave the user's source data and others' notes as they are; new inputs and working go where asked, or beside them\./u,
    );
  });

  it("include another's comment in a Word file, deleted only if asked", async () => {
    expect(await guide("Memo.docx")).toMatch(
      /delete its ↳ comment line; another's only if asked\./u,
    );
  });
});

describe("pages read on paper", () => {
  it("take printed notes, which print beside what they mark", async () => {
    expect(await pdfGuide("Plan.pdf", onePlace())).toMatch(
      /prints it\n# beside what it marks, for pages read on paper, its text never cut to fit\./u,
    );
  });
});

describe("a change in percent", () => {
  it("is measured in a workbook from the value it changed from", async () => {
    expect(await guide("Book.xlsx")).toMatch(/a percent change is measured from the old value/u);
  });
});

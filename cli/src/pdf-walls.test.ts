// ao's PDF folder on a file with no fields and no words: a note on a scanned page with no words to quote is placed by
// its page, the open says that nothing on the file can be filled, and a note carries no name unless --author names a
// person.
import { appendFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** One Letter page that draws nothing but a grey square, as a scan's page holds no text. */
const noText = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R >>",
    stream("", "0.6 g 72 72 468 648 re f"),
  ]);

describe("a note's author", () => {
  it("is nobody's when the save names no one, and the person's --author names; the receipt says which", async () => {
    const file = written("Slip.pdf", noText());
    await runAo(["open", file], {});
    const notes = join(`${file}.ao`, "notes.md");
    appendFileSync(notes, "on page 1: First remark.\n");
    const unsigned = await runAo(["save", file], {});
    expect(unsigned.text).toContain("The new notes carry no author's name");
    const line = readFileSync(notes, "utf8")
      .split("\n")
      .find((l) => l.endsWith("First remark."));
    expect(line).toMatch(/^\{\w+\} page 1, [^:]*, [\d-]+: First remark\.$/u);
    expect(line).not.toMatch(/ by | as /u);
    expect(line).not.toContain("(read only)");
    appendFileSync(notes, "on page 1, 50% down: Second remark.\n");
    const signed = await runAo(["save", file, "--author", "Pat Q. Doe"], {});
    expect(signed.text).toContain('The new notes are signed "Pat Q. Doe".');
    expect(readFileSync(notes, "utf8")).toMatch(
      /, written by ao as Pat Q\. Doe, [\d-]+: Second remark\.$/mu,
    );
  });
});

describe("a PDF with no fields and no words", () => {
  it("says at open that nothing on it can be filled, and takes a note by its page", async () => {
    const file = written("Slip.pdf", noText());
    const opened = await runAo(["open", file], {});
    expect(opened.text).toContain("no form fields");
    expect(opened.text).toContain("nothing on its pages can be filled in");
    appendFileSync(
      join(`${file}.ao`, "notes.md"),
      "on page 1: Ask the archive for the clipping.\n",
    );
    const said = await runAo(["save", file], {});
    expect(said.exit).toBe(0);
    expect(said.text).toMatch(/^Saved Slip\.pdf: 1 note,/u);
  });
});

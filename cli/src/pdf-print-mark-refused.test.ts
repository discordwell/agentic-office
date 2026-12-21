// A line that asks for a highlight's or an underline's text printed on the page is refused with why, its text shows on
// screen only, and the two lines that do both: the mark at the words, and a printed note after the same words.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

describe("a printed highlight or underline", () => {
  it("is refused with why and the mark and the printed note to write in its place", async () => {
    const file = written(
      "Dues.pdf",
      letterPage([
        "0 g BT /F1 10 Tf 72 700 Td (send the invoices to the buyer by the end of the month.) Tj ET",
      ]),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    addNotes(file, [
      'printed highlight in green on page 1 "the invoices": Take this out.',
      'printed underline on page 1 "the buyer": Say which one.',
    ]);
    const said = (await runAo(["save", file], {})).text;
    expect(printedNotes(file)).toEqual([]);
    const why = (words: string): string =>
      said
        .split("\n")
        .find((l) => l.includes(words) && l.includes("not printed"))
        ?.replace(/^.*?\): /u, "") ?? "";
    const highlight = why('"the invoices"');
    expect(highlight).toContain("a highlight's text");
    expect(highlight).toContain('`highlight in green on page 1 "the invoices": Take this out.`');
    expect(highlight).toContain(
      '`printed in green on page 1 after "the invoices": Take this out.`',
    );
    const underline = why('"the buyer"');
    expect(underline).toContain("an underline's text");
    expect(underline).toContain('`underline on page 1 "the buyer": Say which one.`');
    expect(underline).toContain('`printed on page 1 after "the buyer": Say which one.`');
  });
});

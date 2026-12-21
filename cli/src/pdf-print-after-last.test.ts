// A printed note after words that end their line sits level with that line when the next line down is far off, as a
// letter's last signature line is from the page's foot: never in the empty page between the two.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** The page's own text, Helvetica 10 pt at a baseline: its glyphs reach about 2 pt below it and 7 pt above. */
const text = (x: number, y: number, s: string): string =>
  `0 g BT /F1 10 Tf ${x} ${y} Td (${s}) Tj ET`;

describe("a printed note after the words that end a signature line", () => {
  it("is drawn level with that line, not halfway down to the page's foot", async () => {
    const file = written(
      "Letter.pdf",
      letterPage([
        text(72, 700, "Please send the invoices dated after the transfer to the buyer."),
        text(72, 660, "With our thanks,"),
        "0 G 0.5 w 72 612 m 300 612 l S 72 580 m 300 580 l S",
        text(72, 600, "for and on behalf of the seller"),
        text(72, 568, "for and on behalf of the buyer"),
        text(72, 60, "page 1 of 1, kept with the letter"),
      ]),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    addNotes(file, [
      'printed on page 1 after "on behalf of the buyer": Signs when the letter goes out.',
    ]);
    const said = (await runAo(["save", file], {})).text;
    expect(said).toContain("printed note added");
    const note = printedNotes(file).find((n) => n.text === "Signs when the letter goes out.");
    if (note === undefined) throw new Error("no printed note");
    // The marked line's glyphs run from 566 to 575; a line of it is 12 pt. The note's box reaches into that band grown
    // by a line's height, and no further down than it.
    const [, bottom, , top] = note.rect;
    expect(top).toBeGreaterThan(566 - 12);
    expect(bottom).toBeLessThan(575 + 12);
    expect(bottom).toBeGreaterThan(566 - 12 - 13);
  });
});

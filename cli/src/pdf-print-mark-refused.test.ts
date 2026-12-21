// A line that asks for a highlight's or an underline's text printed on the page is refused with why, its text shows on
// screen only, and the two lines that do both: the mark at the words, and a printed note after the same words; or,
// where that note has no room beside the words, the mark alone, which the next save takes.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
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

  it("gives the mark alone where a printed note has no room beside the words, and the next save takes it", async () => {
    // Running text half an inch from each edge: a long note has no gap in its line and too narrow a margin beside it.
    const file = written(
      "Rooms.pdf",
      letterPage(
        [
          "1. Rent. The renter shall pay a rent of nine hundred (900) coins each month, on the first day of the month, and",
          "the rent for any part month is set by the days in it. The owner may raise the rent once a year by no more than",
          "four percent (4%) on thirty (30) days' notice to the renter. 2. Repairs. The renter shall keep the rooms clean",
          "and shall report any leak within two (2) days after it is found. 3. Keys. The owner keeps a spare key at the",
          "front desk, and the renter shall hand back every key on the last day of the stay, or pay for a new lock.",
        ].map((t, i) => `0 g BT /F1 10 Tf 40 ${700 - 14 * i} Td (${t}) Tj ET`),
      ),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const asked =
      'printed highlight in blue on page 1 "thirty (30) days": agreed on the call: sixty (60) days of notice, and no more than two percent (2%) a year, in writing.';
    addNotes(file, [asked]);
    const said = (await runAo(["save", file], {})).text;
    const why = said.split("\n").find((l) => l.includes("not printed")) ?? "";
    const alone =
      '`highlight in blue on page 1 "thirty (30) days": agreed on the call: sixty (60) days of notice, and no more than two percent (2%) a year, in writing.`';
    expect({
      noRoom: why.includes("a printed note has no room beside those words"),
      alone: why.includes(alone),
      printed: why.includes('after "thirty (30) days"'),
      reply: why.includes("say in your reply"),
    }).toEqual({ noRoom: true, alone: true, printed: false, reply: true });

    const notes = join(`${file}.ao`, "notes.md");
    writeFileSync(notes, readFileSync(notes, "utf8").replace(asked, alone.slice(1, -1)));
    const next = await runAo(["save", file], {});
    expect(next.exit).toBe(0);
    expect(next.text).toMatch(/^Saved Rooms\.pdf: 1 note/u);
    expect(readFileSync(file, "latin1")).toMatch(/\/Highlight\b/u);
  });
});

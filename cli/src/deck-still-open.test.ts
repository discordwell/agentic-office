// The faults a save's receipt ends with, on generated decks: each fault new since ao open that the file still has, on
// any slide, the slides the save did not change among them; one the file had at open only when it is worse; one line
// when none is left. Text boxes of 6.00 × 1.00 in hold three 18 pt lines (deck-ink.ts).
import { readFileSync, writeFileSync } from "node:fs";
import type { DeckModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { wordsBoxOn } from "./testing/deck-ink.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Words that take about six lines in a text box 6.00 in wide, so they overflow its three. */
const LONG = Array.from({ length: 6 }, () => "Many more words than the box has room for").join(" ");

/** Slide 3 with a box that overflows when the file is opened; slides 2 and 5 with a box whose words fit. */
const deck = (): Uint8Array => {
  let bytes = wordsBoxOn(generatedDeck("briefing.6"), 3, { x: 1, y: 1 }, 0, LONG);
  bytes = wordsBoxOn(bytes, 5, { x: 1, y: 1 }, 0, "Fits on slide five");
  return wordsBoxOn(bytes, 2, { x: 1, y: 1 }, 0, "Fits on slide two");
};

/** A save's answer split where the faults new since open start: its last section. */
function split(text: string): { readonly before: string[]; readonly open: string[] } {
  const lines = text.split("\n");
  const at = lines.findIndex((l) => /new since ao open/iu.test(l));
  return at < 0
    ? { before: lines, open: [] }
    : { before: lines.slice(0, at), open: lines.slice(at) };
}
const stillOpen = (text: string): string[] => split(text).open;

const overflowOn = (n: number) =>
  new RegExp(
    `^- slides/0${n}-[a-z0-9]+\\.md line \\d+ \\{[a-z0-9]+\\} [^:]*: ⚑ overflows by `,
    "u",
  );

describe("the faults a save leaves open", () => {
  it("names a fault an earlier save made on a slide this save did not change, and none the file had at open", async () => {
    const file = written("Deck.pptx", deck());
    await ao("open", file);
    edit(file, 5, /: Fits on slide five$/u, (l) => l.replace("Fits on slide five", LONG));
    const first = await ao("save", file);
    edit(file, 2, /: Fits on slide two$/u, (l) => l.replace("Fits on slide two", "Still fits"));
    const second = await ao("save", file);
    const [made, kept] = [stillOpen(first.text), stillOpen(second.text)];
    expect({
      first: made.some((l) => overflowOn(5).test(l)),
      second: kept.some((l) => overflowOn(5).test(l)),
      // The rest of the second save's answer is of slide 2 alone.
      elsewhere: split(second.text).before.filter((l) => l.includes("slides/05-")),
      opened: [...made, ...kept].filter((l) => l.startsWith("- slides/03-")),
    }).toEqual({ first: true, second: true, elsewhere: [], opened: [] });
  });

  it("says in one line, last, that none is left once a later save clears it", async () => {
    const file = written("Deck.pptx", deck());
    await ao("open", file);
    edit(file, 5, /: Fits on slide five$/u, (l) => l.replace("Fits on slide five", LONG));
    await ao("save", file);
    edit(file, 5, /: Many more words /u, (l) =>
      l.replace(/: Many more words .*$/u, ": Fits again"),
    );
    const cleared = await ao("save", file);
    expect({
      cleared: stillOpen(cleared.text).length,
      last: cleared.text.split("\n").at(-1) === stillOpen(cleared.text)[0],
    }).toEqual({ cleared: 1, last: true });
  });

  it("names after another program's change and a second open what a save and that program made, and none the deck had", async () => {
    const file = written("Deck.pptx", deck());
    await ao("open", file);
    edit(file, 5, /: Fits on slide five$/u, (l) => l.replace("Fits on slide five", LONG));
    await ao("save", file);
    const second = (d: DeckModel): PartName[] => d.slides.slice(1, 2).map((s) => s.part);
    const outside = (xml: string): string => xml.replace("Fits on slide two", LONG);
    writeFileSync(file, partsRewritten(new Uint8Array(readFileSync(file)), second, outside));
    expect((await ao("open", file)).text).toContain("changed on disk since");
    pieceAdded(file, 4, "text box · x 1.00 y 1.00 w 2.00 h 0.50: Tally");
    const open = stillOpen((await ao("save", file)).text);
    expect({
      byTheSave: open.some((l) => overflowOn(5).test(l)),
      byTheProgram: open.some((l) => overflowOn(2).test(l)),
      had: open.filter((l) => l.startsWith("- slides/03-")),
    }).toEqual({ byTheSave: true, byTheProgram: true, had: [] });
  });

  it("names a fault the file had at open once a save makes it worse", async () => {
    const file = written("Deck.pptx", deck());
    await ao("open", file);
    edit(file, 3, /: Many more words /u, (l) => `${l} ${LONG}`);
    const longer = await ao("save", file);
    expect(
      stillOpen(longer.text).filter((l) => overflowOn(3).test(l) && / worse /u.test(l)).length,
    ).toBe(1);
  });
});

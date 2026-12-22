// ao check on a table shaded by turns that a row put in broke.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { shaded, type RowLook } from "./testing/shaded-table.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const table = (name: string, rows: string[][]): GPiece => ({ kind: "table", name, box: box(1, 2, 11, 0.4 * rows.length), rows });
const slide = (title: string, ...pieces: GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), ...pieces] });
const FARES = slide("Fares", table("Fares table", [["Ticket", "Price"], ["Adult", "4.00"], ["Child", "free"]]));
const PIERS = [["Pier", "Berths"], ["North", "4"], ["South", "9"], ["East", "2"], ["West", "3"]];
const deck = (rows: string[][], looks: readonly RowLook[]): Uint8Array => shaded(smallDeck("Ferry", [FARES, slide("Piers", table("Piers table", rows))]), 2, looks);
const [PALE, WHITE] = ["E6EEF2", "FFFFFF"];
const turns = (...fills: string[]): RowLook[] => [{}, ...fills.map((fill) => ({ fill }))];

describe("ao check on a table shaded by turns", () => {
  const old = deck(PIERS, turns(PALE, WHITE, PALE, WHITE));
  const more = [...PIERS.slice(0, 3), ["Mid", "6"], ...PIERS.slice(3)];

  it("names a row put in with its neighbour's shade, and the rows to turn", async () => {
    expect(await checkLines(deck(more, turns(PALE, WHITE, WHITE, PALE, WHITE)), old)).toEqual([
      `- slide 2: the rows of the table "Pier | Berths" are shaded by turns, and rows 3 and 4 have one shade since the change. Give row 2 white and row 3 ${PALE}, counted from its first row.`,
    ]);
    expect(await checkLines(deck([...PIERS, ["Mid", "6"]], turns(PALE, WHITE, PALE, WHITE, WHITE)), old)).toEqual([expect.stringMatching(/rows 5 and 6 have one shade since the change\. Give row 6 E6EEF2, counted from its first row\.$/u)]);
  });

  it("says nothing where the turns are kept, were none before, or were given up", async () => {
    expect(await checkLines(deck(more, turns(PALE, WHITE, PALE, WHITE, PALE)), old)).toEqual([]);
    const marked = turns(WHITE, WHITE, PALE, WHITE);
    expect(await checkLines(deck(more, turns(WHITE, WHITE, WHITE, PALE, WHITE)), deck(PIERS, marked))).toEqual([]);
    expect(await checkLines(deck(more, turns(WHITE, WHITE, WHITE, WHITE, WHITE)), old)).toEqual([]);
  });
});

// ao check on a table's header words that are unlike those of the deck's other tables.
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
const TEAL = "1F6F8B";

describe("ao check on a table's header words", () => {
  it("names those that are black on a dark fill where the deck's other tables have theirs white", async () => {
    const black = deck(PIERS, [{ fill: TEAL, ink: "000000" }]);
    const line = `- slide 2: the header words of the table "Pier | Berths" are black on ${TEAL}, where the deck's other table has its white. Set them white.`;
    expect(await checkLines(black)).toEqual([line]);
    expect(await checkLines(black, smallDeck("Ferry", [FARES]))).toEqual([line]);
    expect(await checkLines(black, black)).toEqual([]);
  });

  it("says nothing of white words, of dark words on a light fill, or of a deck whose other heads are dark too", async () => {
    expect(await checkLines(deck(PIERS, [{ fill: TEAL, ink: "FFFFFF" }]))).toEqual([]);
    expect(await checkLines(deck(PIERS, [{ fill: "DCE9EE", ink: "000000" }]))).toEqual([]);
    expect(await checkLines(shaded(deck(PIERS, [{ fill: TEAL, ink: "000000" }]), 1, [{ fill: TEAL, ink: "000000" }]))).toEqual([]);
  });
});

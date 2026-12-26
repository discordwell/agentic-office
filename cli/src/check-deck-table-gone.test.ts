// ao check on a table that a script took off a slide, whose words and small figures stand elsewhere in the deck, each
// by itself.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const ROWS = [["Month", "Leaks", "Lost oars"], ["April", "12", "7"], ["May", "9", "4"], ["June", "3", "2"]];
const LINES = ["April, May and June were wet", "The crew of 12 met 9 times", "Boats 2, 3, 4 and 7 stayed in"];
const table: GPiece = { kind: "table", name: "Months", box: box(1, 2, 9, 2.5), rows: ROWS };
const deck = (...pieces: readonly GPiece[]): Uint8Array =>
  smallDeck("The boats", [
    { layout: "Title and Content", pieces: [titleOf("The spring"), contentOf(LINES)] },
    { layout: "Title Only", pieces: [titleOf("Leaks and lost oars"), ...pieces] },
  ]);

it("names the table by the rows that no slide tells now", async () => {
  expect(await checkLines(deck(), deck(table))).toEqual(['- slide 2 "Leaks and lost oars": the table "Month Leaks Lost oars April 12 7 May 9 4 June 3…" is gone.']);
});

it("says nothing where the slide tells the rows in words", async () => {
  const told = contentOf(["Month by month, leaks and lost oars:", "April: 12 and 7", "May: 9 and 4", "June: 3 and 2"]);
  expect(await checkLines(deck(told), deck(table))).toEqual([]);
});

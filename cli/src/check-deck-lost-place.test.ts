// ao check on words of a slide that stood in the middle or at the right and stand at the left since a script wrote them
// anew, as python-pptx's `text_frame.text = …` leaves them, whether or not they lost their size and colour too.
import { afterEach, expect, it } from "vitest";
import type { GPara, GRun } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

type Line = readonly [text: string, align?: GPara["align"], look?: Omit<GRun, "text">];
const BIG = { size: 44, bold: true, color: { rgb: "1F6F4A" } } as const;
/** A slide of boxes, each of one line that stands where it says. */
const deck = (...lines: readonly Line[]): Uint8Array =>
  smallDeck("Quay dues", [{
    layout: "Title Only",
    pieces: [titleOf("The dues"), ...lines.map(([text, align, look = BIG], k) => ({ ...boxOf(`Text ${k + 2}`, 2 + k, ""), body: { paras: [{ runs: [{ text, ...look }], ...(align === undefined ? {} : { align }) }] } }))],
  }]);

it("names words written anew that stand at the left, with the look they lost beside it", async () => {
  const old = deck(["£1,300", "ctr"], ["Barges, £900", "r"]);
  expect(await checkLines(deck(["£1,400"], ["Barges, £900", "r"]), old)).toEqual([
    '- slide 1 "The dues": "£1,400" shows at the left, where the words before it showed in the middle. Give it that place: write new words into the run that is there, not over the whole text.',
  ]);
  expect(await checkLines(deck(["£1,300", "ctr"], ["Barges, £950", undefined, {}]), old)).toEqual([
    '- slide 1 "The dues": "Barges, £950" shows in Calibri 18 in #1B1F2A, at the left, where the words before it showed in Calibri 44 bold in #1F6F4A, at the right. Give it that look: write new words into the run that is there, not over the whole text.',
  ]);
});

it("says nothing of words set at the left on purpose, of ones that stood there, or of a deck that was set so throughout", async () => {
  const old = deck(["£1,300", "ctr"], ["Barges, £900", "ctr"], ["Skiffs, £150", "ctr"]);
  expect(await checkLines(deck(["£1,400", "l"], ["Barges, £900", "ctr"], ["Skiffs, £150", "ctr"]), old)).toEqual([]);
  expect(await checkLines(deck(["£1,400"], ["Barges, £900"], ["Skiffs, £150"]), old)).toEqual([]);
  expect(await checkLines(deck(["£1,400"], ["Barges, £900"]), deck(["£1,300"], ["Barges, £900"]))).toEqual([]);
});

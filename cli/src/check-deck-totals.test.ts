// ao check on a table of a slide whose total no longer is the sum of its rows.
import { afterEach, expect, it } from "vitest";
import { box } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A deck of one slide with a table of three costs and the total under them. */
const ferry = (paint: string): Uint8Array => {
  const rows = [["What", "Cost"], ["Paint", paint], ["Ropes", "£2,300"], ["Lamps", "£1,150"], ["Total", "£7,650"]];
  return smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("Costs"), { kind: "table", name: "Costs table", box: box(1, 2, 11, 2), rows }] }]);
};

it("names the total and what its rows make, the rows by their place", async () => {
  expect(await checkLines(ferry("£4,900"), ferry("£4,200"))).toEqual([
    '- slide 1 ("Total | £7,650"): "£7,650" was the sum of the rows above it and no longer is: they add up to £8,350. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.',
  ]);
  expect(await checkLines(ferry("£4,200"), ferry("£4,200"))).toEqual([]);
});

it("does not add a new row that is a part of the one over it, and adds any other", async () => {
  const dues = (...more: readonly (readonly string[])[]): Uint8Array => {
    const rows = [["From", "Dues"], ["Skiffs", "£4,200"], ["Gigs", "£2,300"], ...more.map((r) => [...r]), ["Punts", "£1,150"], ["Total", "£7,650"]];
    return smallDeck("Dues", [{ layout: "Title Only", pieces: [titleOf("Dues"), { kind: "table", name: "Dues table", box: box(1, 2, 11, 2), rows }] }]);
  };
  expect(await checkLines(dues(["of which from the young", "£450"]), dues())).toEqual([]);
  expect(await checkLines(dues(["Barges", "£450"]), dues())).toEqual([expect.stringContaining('"£7,650" was the sum of the rows above it and no longer is: they add up to £8,100')]);
});

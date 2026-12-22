// What a save that changed printed words of a PDF left as it was in its other printed words: the old price in a
// sentence whose table prints the new one, a total its rows no longer add up to, a day that is another everywhere else.
import { afterEach, describe, expect, it } from "vitest";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordsMade } from "./testing/printed-words.ts";

afterEach(removeCopies);

const HIRE = [
  ["Boat", "Hour", "Day"],
  ["Rowing boat", "5.40", "21.50"],
  ["Canoe", "6.10", "24.50"],
  ["Launch", "24.10", "96.50"],
] as const;
const COSTS = [
  ["Item", "Pounds"],
  ["Paint", "120"],
  ["Rope", "85"],
  ["Two pumps", "340"],
  ["Total", "545"],
] as const;

/** A table's rows, ruled, the first `down` points from the page's top. */
const rows = (all: readonly (readonly string[])[], down: number): string[] =>
  all.flatMap((cells, r) => [
    ...cells.map((c, k) => words(76 + 130 * k, down + 20 * r, c)),
    rule(72, down + 20 * r + 6, 72 + 130 * cells.length, down + 20 * r + 6),
  ]);

const list = (): string =>
  written(
    "Hire list.pdf",
    drawnPdf([
      [
        words(72, 60, "Tern Hollow boat hire", "B 20"),
        words(72, 92, "These prices hold from 1 April 2032 for every boat on the lake."),
        ...rows(HIRE, 130),
        words(72, 240, "Three days in the canoe for the price of two, as a day in the canoe is 24.50 pounds."),
        words(72, 256, "The offer for the canoe holds from 1 April 2032 until the end of September."),
        words(72, 320, "Bookings for the lake open on 1 April 2032 at nine in the morning."),
      ],
      [words(72, 60, "What the winter cost", "B 20"), ...rows(COSTS, 100), words(72, 230, "The work was done by the members in ten evenings.")],
    ]),
  );

/** What the save says of the words it left. */
async function left(changes: readonly (readonly [string, string])[], page = "01"): Promise<string[]> {
  const saved = await wordsMade(list(), changes, page);
  expect(saved.exit, saved.text).toBe(0);
  return saved.text.split("\n").filter((l) => / still stands? in |no longer is/u.test(l));
}

describe("printed words a save of a PDF left as they were", () => {
  it("are named where a sentence still quotes the old figure of a table", async () => {
    expect(await left([["Canoe | 6.10 | 24.50", "Canoe | 6.10 | 26.00"]])).toEqual([
      expect.stringMatching(/^"24\.50", changed to "26\.00" in pages\/01\.md line 4, still stands in pages\/01\.md line 5 \("….*24\.50 pounds.*"\)\. Write "26\.00" there/u),
    ]);
  });

  it("are named where a total is no longer the sum of its rows", async () => {
    expect(await left([["Rope | 85", "Rope | 95"]], "02")).toEqual([expect.stringMatching(/545.* no longer is: they add up to 555\. Put right the one that is wrong/u)]);
  });

  it("are named where a day is another in most of its places", async () => {
    expect(await left([["hold from 1 April 2032", "hold from 1 May 2032"], ["holds from 1 April 2032", "holds from 1 May 2032"]])).toEqual([
      expect.stringMatching(/^"1 April 2032", changed to "1 May 2032" in 2 places, still stands in pages\/01\.md line \d+ .*Write "1 May 2032" there/u),
    ]);
  });

  it("are not named where all of them were changed, or another thing has the same figure", async () => {
    expect(await left([["Canoe | 6.10 | 24.50", "Canoe | 6.10 | 26.00"], ["canoe is 24.50", "canoe is 26.00"]])).toEqual([]);
    expect(await left([["Paint | 120", "Paint | 120.00"]], "02")).toEqual([]);
  });
});

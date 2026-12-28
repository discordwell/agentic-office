// ao check on a long list over several slides, each headed by the letters of its page, once names went in or out and the
// rows moved on from page to page.
import { afterEach, expect, it } from "vitest";
import { box, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const NAMES = ["Alder, Ines", "Berg, Tove", "Curlew, Per", "Dory, Ann", "Gannet, Karl", "Heron, Marta", "Ketch, Odalys", "Lind, Marta", "Osprey, Ines", "Punt, Tove", "Strand, Per", "Teal, Ann"];
const page = (heading: string, names: readonly string[]): GSlide => ({
  layout: "Title Only",
  pieces: [titleOf(heading), { kind: "table", name: "Rowers", box: box(1, 1.8, 8, 3), rows: [["Name", "Boat"], ...names.map((n, k) => [n, `${k + 1}`])] }],
});
const list = (names: readonly string[], heads = ["A to D", "G to L", "O to T"]): Uint8Array => smallDeck("Rowers", heads.map((h, k) => page(`Rowers ${h}`, names.slice(k * 4, k * 4 + 4))));

it("names a heading that gives other letters than the names under it begin with, where all did before", async () => {
  // Four rows a page: one name in at the top moves the last of each page on.
  const more = ["Alder, Britt", ...NAMES.slice(0, 11)];
  expect(await checkLines(list(more), list(NAMES))).toEqual([
    '- slide 1, "Rowers A to D": the names under it go from "Alder, Britt" to "Curlew, Per" now. Have it give the letters of its own page, as the others do. 2 more like it: slide 2, slide 3.',
  ]);
  expect(await checkLines(list(more, ["A to C", "D to K", "L to S"]), list(NAMES))).toEqual([]);
});

it("says nothing where the old headings were no such letters, or gave them wrongly", async () => {
  const more = ["Alder, Britt", ...NAMES.slice(0, 11)];
  const lanes = ["Lane A to B", "Lane B to C", "Lane C to D"];
  expect(await checkLines(list(more, lanes), list(NAMES, lanes))).toEqual([]);
  expect(await checkLines(list(more), list(NAMES, ["A to D", "G to L", "O to S"]))).toEqual([]);
});

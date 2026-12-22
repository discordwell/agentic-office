// ao check on a deck whose slides were made narrower by a script that narrowed the places of the layouts and then
// those places again on the slides that take them from there.
import { afterEach, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const [WIDE, NARROW] = [12_192_000, 9_144_000];
/** Three slides whose title and text take 80% of a wide slide, in places of their own `by` as wide. */
function ferry(by: number): Uint8Array {
  const at = (y: number, h: number) => ({ x: 0.1 * WIDE * by, y, w: 0.8 * WIDE * by, h });
  const slides = ["Why it runs", "Fares", "Piers"].map(
    (title): GSlide => ({
      layout: "Title and Content",
      pieces: [{ ...titleOf(title), box: at(400_000, 900_000) }, { ...contentOf(["It goes where people want to go", "It is back before the school bus"]), box: at(1_600_000, 3_000_000) }] as GSlide["pieces"],
    }),
  );
  return smallDeck("Ferry", slides);
}
const narrow = (bytes: Uint8Array): Uint8Array => partsRewritten(bytes, (d) => [d.part], (xml) => xml.replace(/(<p:sldSz\b[^>]*\bcx=")\d+/u, `$1${NARROW}`));
const twice = (lines: readonly string[]): string[] => lines.filter((l) => l.includes("more than once"));

it("names titles and texts narrowed more than once for narrower slides, and none narrowed once", async () => {
  expect(twice(await checkLines(narrow(ferry(0.75 * 0.75)), ferry(1)))).toEqual([
    "- the slides: on slides 1, 2 and 3 the title takes 60% of the slide's width, where it took 80%: the slides went from 13.33 in wide to 10 in, and these places were narrowed for that more than once. Multiply each left edge and width of the old deck by 0.750 once: on the master, on the layouts, and on a slide where the place has its own there (a:xfrm).",
  ]);
  expect(twice(await checkLines(narrow(ferry(0.75)), ferry(1)))).toEqual([]);
});

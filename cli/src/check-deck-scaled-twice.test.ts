// ao check on a deck whose slides were made narrower by a script that narrowed the places of the layouts and then
// those places again on the slides that take them from there.
import { afterEach, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import type { MasterModel } from "@agentic-office/service/core/pml";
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

/** The same deck with slides `by` as wide, its master's places with them, and each place of its layouts that took its own from there given one, `more` as wide as the master's. */
function layoutsPut(bytes: Uint8Array, by: number, more: number): Uint8Array {
  let master: MasterModel | undefined;
  const wide = partsRewritten(
    partsRewritten(bytes, (d) => [d.part], (xml) => xml.replace(/(<p:sldSz\b[^>]*\bcx=")\d+/u, `$1${Math.round(WIDE * by)}`)),
    ({ masters }) => masters.slice(0, 1).map((m) => (master = m).part),
    (xml) => xml.replace(/<a:off x="(\d+)" y="(\d+)"\/>\s*<a:ext cx="(\d+)"/gu, (_, x: string, y: string, cx: string) => `<a:off x="${Math.round(Number(x) * by)}" y="${y}"/><a:ext cx="${Math.round(Number(cx) * by)}"`),
  );
  const title = master?.placeholders.find((p) => p.type === "title")?.box;
  if (title == null) throw new Error("the master has no title");
  const xfrm = `<a:xfrm><a:off x="${Math.round(title.x * by * more)}" y="${title.y}"/><a:ext cx="${Math.round(title.w * by * more)}" cy="${title.h}"/></a:xfrm>`;
  return partsRewritten(wide, (d) => d.masters.flatMap((m) => m.layouts.filter((l) => l.placeholders.some((p) => p.type === "title" && p.box === null)).map((l) => l.part)), (xml) =>
    xml.replace(/(<p:ph type="title"[^>]*\/>.*?<p:spPr)(?:\/>|>.*?<\/p:spPr>)/su, `$1>${xfrm}</p:spPr>`));
}

it("names places of the layouts alone that were narrowed or widened with the master and once more by themselves", async () => {
  const old = ferry(1);
  const of = async (by: number, more: number): Promise<string[]> => (await checkLines(layoutsPut(old, by, more), old)).filter((l) => l.includes("slide layout"));
  expect(await of(0.75, 0.75)).toEqual([
    expect.stringMatching(/^- \d+ slide layouts: \d+ places there, which the master gave theirs, are 0\.75 times as wide as the master's now: they were made narrower with it and once more by themselves, so a new slide has its title too narrow and too far to the left\. Take the position that was put on each out again \(its a:xfrm\), so that it takes its place from the master, as it did: what is set on the master then holds for it too\.$/u),
  ]);
  expect(await of(4 / 3, 4 / 3)).toEqual([expect.stringContaining("they were made wider with it and once more by themselves, so a new slide has its title too wide and too far to the right")]);
  expect(await of(0.75, 1)).toEqual([]);
});

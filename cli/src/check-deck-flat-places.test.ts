// ao check on a deck of whose layouts a script set the left edge and the width of the places alone.
import { afterEach, expect, it } from "vitest";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

it("names layouts whose places have no height", async () => {
  const old = smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("Why it runs")] }]);
  const flat = partsRewritten(old, (d) => d.masters.flatMap((m) => m.layouts.filter((l) => l.name === "Title Only").map((l) => l.part)), (xml) =>
    xml.replace(/(<p:ph type="title"[^>]*\/>.*?<p:spPr)(?:\/>|>.*?<\/p:spPr>)/su, '$1><a:xfrm><a:off x="473438" y="0"/><a:ext cx="8000000" cy="0"/></a:xfrm></p:spPr>'));
  expect((await checkLines(flat, old)).filter((l) => l.includes("no height"))).toEqual([
    "- a slide layout: a place there has no height, a title's among them, so a new slide has its title at the top edge with no room for it. Take the position that was put on it out again (its a:xfrm), so that it takes its place from the master, as it did: what is set on the master then holds for it too. python-pptx writes 0 for what is not set, once the left edge or the width is.",
  ]);
  // Where nobody knows the old deck, nobody knows that the master gave it.
  expect((await checkLines(flat)).filter((l) => l.includes("no height"))).toEqual([expect.stringMatching(/Set the left edge, the top, the width and the height of each: python-pptx writes 0 for those not set, once one is, on a place that took them from the master\.$/u)]);
});

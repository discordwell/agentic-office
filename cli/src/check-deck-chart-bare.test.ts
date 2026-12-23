// ao check on a chart whose frame reaches over words: one with a ground of its own hides them, and one with none only
// where it draws, which is inside a bare margin.
import { afterEach, expect, it } from "vitest";
import { box, type GChart } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const LOADS: GChart = { title: "Loads by month", categories: ["March", "April", "May"], series: [{ name: "Oak", values: [14, 22, 31] }] };
/** A slide with a line of words that ends 1.95 in down and a chart from `top` in, whose own ground is `ground`. */
function slide(top: number, ground: string): Uint8Array {
  const words = { ...boxOf("Says", 1.55, "What the kiln burnt this spring", { size: 18 }), box: box(1, 1.55, 7, 0.4) };
  const deck = smallDeck("Kiln", [{ layout: "Title Only", pieces: [titleOf("The kiln in spring"), words, { kind: "chart", name: "Loads", box: box(1, top, 8, 4.5), chart: 0, alt: "Loads by month" }] }], [], [LOADS]);
  return partsRewritten(deck, (d) => d.kept.flatMap((k) => (k.kind === "chart" ? [k.part] : [])), (xml) => xml.replace("<c:externalData", `<c:spPr>${ground}<a:ln><a:noFill/></a:ln></c:spPr><c:externalData`));
}
const WHITE = '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>';

it("names words under the edge of a chart with a ground, and not where the chart has none and leaves that edge bare", async () => {
  expect(await checkLines(slide(1.7, WHITE))).toEqual([expect.stringMatching(/^- slide 1, chart, .*: it hides words of the text box "What the kiln burnt this spring"/u)]);
  expect(await checkLines(slide(1.7, "<a:noFill/>"))).toEqual([]);
});

it("names words that such a chart runs over further in", async () => {
  expect(await checkLines(slide(1.3, "<a:noFill/>"))).toEqual([expect.stringMatching(/^- slide 1, chart, .*: it runs over the text box "What the kiln burnt this spring"/u)]);
});

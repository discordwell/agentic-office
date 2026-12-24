// ao check on where a table ends: by its rows and their words, not by the height its frame keeps from before a script
// lowered them, and in the place it stands in, not the one above it whose number it carries.
import { afterEach, describe, expect, it } from "vitest";
import { box, LAYOUTS, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const FARES = [["Ticket", "Price"], ["Adult", "4.00"], ["Child", "free"]];

/** The deck's first layout, whose second place is as low as a line of words. */
const layout = LAYOUTS[0]?.name ?? "Blank";

describe("ao check on a table's foot", () => {
  it("takes it from the rows where a script has lowered them and left the frame as tall as it was", async () => {
    const slide: GSlide = { layout: "Title Only", pieces: [titleOf("Fares"), { kind: "table", name: "Fares table", box: box(1, 2, 9, 4.5), rows: FARES }, boxOf("Note", 3.6, "The fares hold until October.")] };
    const tall = smallDeck("Ferry", [slide]);
    const low = partsRewritten(tall, (d) => d.slides.map((s) => s.part), (xml) => xml.replace(/<a:tr h="\d+"/gu, '<a:tr h="420000"'));
    expect(await checkLines(tall)).toEqual([expect.stringMatching(/it runs over the table 3 × 2 "Ticket Price", 2\.92 × 0\.30 in of it\. Set its top at 1\.40 in, not 3\.60 in/u)]);
    expect(await checkLines(low)).toEqual([]);
  });

  it("does not hold a table to the foot of the place it stands under", async () => {
    const under = (y: number): Uint8Array =>
      smallDeck("Ferry", [{ layout, pieces: [{ kind: "shape", name: "Title 1", ph: { type: "ctrTitle", idx: 0 }, body: { paras: [{ runs: [{ text: "Fares" }] }] } }, { kind: "table", name: "Fares table", ph: { type: "obj", idx: 1 }, box: box(1.67, y, 10, 1.2), rows: FARES }] }]);
    expect(await checkLines(under(5.1))).toEqual([]);
    expect(await checkLines(under(4.3))).toEqual([expect.stringContaining("in past the foot of its place")]);
  });
});

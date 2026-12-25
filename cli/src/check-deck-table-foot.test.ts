// ao check on where a table ends: by its rows and their words, not by the height its frame keeps from before a script
// lowered them, and in the place it stands in, not the one above it whose number it carries; and on its right by its
// columns, not by the width a script left its frame at.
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

  describe("with a line of words in a tall box over its last rows", () => {
    const note = (y: number): GSlide["pieces"][number] => ({ ...boxOf("Note", y, "The fares hold until October."), box: box(1, y, 7, 1.2) });
    const deck = (y: number, frame: number): Uint8Array => {
      const made = smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("Fares"), { kind: "table", name: "Fares table", box: box(1, 2, 9, 1.5), rows: FARES }, note(y)] }]);
      return frame === 1.5 ? made : partsRewritten(made, (d) => d.slides.map((s) => s.part), (xml) => xml.replace(`cy="${1.5 * 914_400}"`, `cy="${frame * 914_400}"`));
    };

    it.each([
      ["whose frame ends with its rows", 1.5],
      ["whose frame ends above the rows a script put under it", 0.7],
    ])("names the place that sets all of the words under a table %s", async (_, frame) => {
      const [line = "", ...rest] = await checkLines(deck(2.8, frame));
      expect(rest).toEqual([]);
      const to = Number(/it runs over the table 3 × 2 .*\. Set its top at ([\d.]+) in, not 2\.80 in/u.exec(line)?.[1]);
      expect(to, line).toBeGreaterThan(3.4);
      expect(await checkLines(deck(to, frame))).toEqual([]);
    });
  });

  it("names a table that runs into its neighbour now though another under the same heading did before", async () => {
    const slide = (note: number): GSlide => ({ layout: "Title Only", pieces: [titleOf("Fares"), { kind: "table", name: "Fares table", box: box(1, 2, 9, 1.5), rows: FARES }, boxOf("Note", note, "The fares hold until October.")] });
    const [was, now] = [smallDeck("Ferry", [slide(3.2), slide(4.2)]), smallDeck("Ferry", [slide(3.2), slide(3.2)])];
    expect(await checkLines(was)).toEqual([expect.stringContaining("slide 1")]);
    expect(await checkLines(now, was)).toEqual([expect.stringMatching(/^- slide 2, .*runs over the table 3 × 2 "Ticket Price"/u)]);
    expect(await checkLines(was, was)).toEqual([]);
  });

  it("does not hold a table to the foot of the place it stands under", async () => {
    const under = (y: number): Uint8Array =>
      smallDeck("Ferry", [{ layout, pieces: [{ kind: "shape", name: "Title 1", ph: { type: "ctrTitle", idx: 0 }, body: { paras: [{ runs: [{ text: "Fares" }] }] } }, { kind: "table", name: "Fares table", ph: { type: "obj", idx: 1 }, box: box(1.67, y, 10, 1.2), rows: FARES }] }]);
    expect(await checkLines(under(5.1))).toEqual([]);
    expect(await checkLines(under(4.3))).toEqual([expect.stringContaining("in past the foot of its place")]);
  });

  describe("whose rows keep the height that is stored, as in a deck that a script changed", () => {
    const LONG = "Return on the last boat of the day, which leaves from the north landing stage and not from the town quay as the others do";
    /** A table of `rows` rows `high` in high, `size` pt large where that is given, its third one of two lines. */
    const fares = (rows: number, high: number, size?: number): Uint8Array => {
      const of = [["Ticket", "What it is for"], ...Array.from({ length: rows - 1 }, (_, k) => [`No ${k + 1}`, k === 1 ? LONG : "One way"])];
      const made = smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("Fares"), { kind: "table", name: "Fares table", box: box(1, 2, 11, 4.5), rows: of }] }]);
      return partsRewritten(made, (d) => d.slides.map((s) => s.part), (xml) => {
        const lower = xml.replace(/<a:tr h="\d+"/gu, `<a:tr h="${Math.round(high * 914_400)}"`);
        return size === undefined ? lower : lower.replace(/(<a:tbl>.*<\/a:tbl>)/su, (t) => t.replace(/ sz="\d+"/gu, "").replace(/<a:rPr /gu, `<a:rPr sz="${size * 100}" `));
      });
    };

    it("is told to have them lower where each has a little room, and their words then stay as large", async () => {
      expect(await checkLines(fares(12, 0.433))).toEqual([expect.stringMatching(/Make rows 1, 2 and 4 to 12 lower, by 0\.\d\d in together: the words leave 0\.\d\d in of them free\.$/u)]);
      expect(await checkLines(fares(12, 0.4))).toEqual([]);
    });

    it("is told to have them lower with the smaller words, which take nothing off it alone", async () => {
      const [line = ""] = await checkLines(fares(14, 0.42));
      const size = Number(/set its text at (\d+) pt(?:, not \d+ pt)?, and its rows no higher than the words then need, to keep it inside\.$/u.exec(line)?.[1]);
      expect(size).toBeGreaterThan(11);
      expect(await checkLines(fares(14, 0.42, size))).toHaveLength(1);
      expect(await checkLines(fares(14, 0.1, size))).toEqual([]);
    });
  });

  it("takes its right edge from the columns, whose widths PowerPoint draws, and not from its frame", async () => {
    const slide: GSlide = { layout: "Title Only", pieces: [titleOf("Fares"), { kind: "table", name: "Fares table", box: box(1, 2, 6, 1.2), rows: FARES }] };
    const made = smallDeck("Ferry", [slide]);
    const said = (frame: number, col: number): Promise<string[]> =>
      checkLines(partsRewritten(made, (d) => d.slides.map((s) => s.part), (xml) => xml.replace(`cx="${6 * 914_400}"`, `cx="${frame * 914_400}"`).replace(/<a:gridCol w="\d+"/gu, `<a:gridCol w="${col * 914_400}"`)));
    expect(await said(13, 3)).toEqual([]);
    expect(await said(6, 7)).toEqual([expect.stringMatching(/it runs 1\.67 in past the slide's right edge, which cuts it off\. Narrow its columns to [\d.]+ in together, from 14\.00 in/u)]);
  });
});

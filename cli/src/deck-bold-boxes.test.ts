// A deck drawn by hand has most of its text boxes bold, the titles, figures and labels, and its sentences in plain
// ones. Each box's line shows whether its own words are bold, taking the marks off makes them regular, and a box put
// beside them is regular until its words carry marks.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck } from "./testing/small-deck.ts";

afterEach(removeCopies);

const PLAIN = "Lanterns go out at ten";

/** Eight slides of two bold boxes and a plain one each. */
function lanternDeck(): string {
  const slides = Array.from({ length: 8 }, (_, i): GSlide => ({
    layout: "Blank",
    pieces: [boxOf("Head", 0.6, `Lantern walk ${i + 1}`, { bold: true }), boxOf("Figure", 2, `${20 + i} lanterns lit`, { bold: true }), boxOf("Line", 3.4, PLAIN)],
  }));
  return written("Lanterns.pptx", smallDeck("Lanterns", slides));
}

const lineOf = (text: string, find: string): string => text.split("\n").find((l) => l.includes(find)) ?? "";

describe("bold in a deck whose text boxes are mostly bold", () => {
  it("is shown on the line of each box that has it, and on no other", async () => {
    const file = lanternDeck();
    await ao("open", file);
    const slide = readFileSync(slidePath(file, 3), "utf8");
    expect(lineOf(slide, "Lantern walk 3")).toMatch(/\*\*Lantern walk 3\*\*$/u);
    expect(lineOf(slide, PLAIN)).toMatch(/: Lanterns go out at ten$/u);
  });

  it("goes with its marks, and a new box has none of its own", async () => {
    const file = lanternDeck();
    await ao("open", file);
    edit(file, 3, /22 lanterns lit/u, (l) => l.replaceAll("**", ""));
    pieceAdded(file, 3, "text box · x 1.00 y 5.00 w 8.00 h 0.70: Bring a torch for the way home");
    pieceAdded(file, 3, "text box · x 1.00 y 6.00 w 8.00 h 0.70: **Dogs on leads**");
    expect(await ao("save", file)).toMatchObject({ exit: 0 });
    const after = await reread(file, 3);
    const shown = (find: string): boolean => lineOf(after, find).includes("**");
    expect(["Lantern walk 3", "22 lanterns lit", "Bring a torch", "Dogs on leads"].map(shown)).toEqual([true, false, false, true]);
  });
});

describe("a new box given a size in such a deck", () => {
  it("is bold where the deck's words of that size are, and its line then says so", async () => {
    const slides = Array.from({ length: 5 }, (_, i): GSlide => ({
      layout: "Blank",
      pieces: [boxOf("Figure", 1, `${40 + i}`, { bold: true, size: 80 }), boxOf("Line", 3.4, PLAIN, { size: 18 }), boxOf("Second", 4.4, "Bring a warm coat", { size: 18 })],
    }));
    const file = written("Lanterns.pptx", smallDeck("Lanterns", slides));
    await ao("open", file);
    pieceAdded(file, 2, "text box · x 1.00 y 5.40 w 8.00 h 1.60 · text 80 pt: 302");
    pieceAdded(file, 2, "text box · x 9.00 y 5.40 w 4.00 h 0.50 · text 18 pt: Counted at the gate");
    const saved = await ao("save", file);
    expect(saved.text).not.toContain("Not written");
    expect(saved.exit).toBe(0);
    const after = await reread(file, 2);
    expect(["302", "Counted at the gate"].map((x) => lineOf(after, x).replace(/^.*: /u, ""))).toEqual(["**302**", "Counted at the gate"]);
  });
});

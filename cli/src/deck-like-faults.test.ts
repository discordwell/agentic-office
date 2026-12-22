// The last lines of a deck's save where many slides have the like fault: every slide's words written anew in a face that
// is not here, whose widths nobody knows. One line says the first in full and on which slides there are more, after the
// faults that are sure. Pieces that stood on one another when the deck was opened are none of them, two pieces newly on
// one another are named once, and an overlap a viewer cannot see is no fault.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A face no machine here has. */
const FACE = { font: "Quillmark" };
const placed = (name: string, x: number, y: number, w: number, h: number, text: string): GPiece => ({
  ...boxOf(name, y, text, FACE),
  box: box(x, y, w, h),
});
/** A hall's slide: its hours in one line, and `under` inches down a line under them. */
const hall = (n: number, under = 3): GSlide => ({
  layout: "Title Only",
  pieces: [titleOf(`Hall ${n}`), placed("Hours", 1, 1.95, 6, 0.45, `Hours in hall ${n}`), boxOf("Desk", under, "Bring a lamp", FACE)],
});
const LONG = "Öffnungszeiten der Halle mit allen Räumen im Hof und am Tor";

async function saved(slides: readonly GSlide[], change: (file: string) => void): Promise<{ text: string; last: string[]; file: string }> {
  const file = written("Halls.pptx", smallDeck("Halls", slides));
  await ao("open", file);
  change(file);
  const { text } = await ao("save", file);
  const lines = text.split("\n");
  const at = lines.findIndex((l) => l.startsWith("Faults new since ao open"));
  return { text, last: at < 0 ? [] : lines.slice(at + 1), file };
}
const translated = (file: string, slides: readonly number[]): void => {
  for (const n of slides) edit(file, n, /: Hours in hall/u, (l) => l.replace("Hours in hall", LONG));
};

describe("a fault that many slides have alike", () => {
  it("is one line with the slides, after the faults that are sure", async () => {
    const { text, last } = await saved([1, 2, 3, 4, 5, 6, 7].map((n) => hall(n)), (file) => {
      translated(file, [1, 2, 4, 5, 6]);
      edit(file, 7, /^\{[a-z0-9]+\} title /u, (l) => l.replace(/ · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+/u, " · x 0.92 y 1.40 w 11.50 h 1.45"));
    });
    expect(last.map((l) => l.replace(/-[a-z0-9]{6}\.md/u, ".md").replace(/\{[a-z0-9]+\}/gu, "{}"))).toEqual([
      expect.stringMatching(/^- slides\/07\.md line \d+ \{\} .*in front of /u),
      "- slides/01.md line 4 {} text box: ⚑ may overflow: measured with a font of other widths; 4 more like it, on slides 2 and 4 to 6",
    ]);
    expect(text.match(/may overflow/gu)).toHaveLength(1);
  });

  it("is a line each on a few slides", async () => {
    const { last } = await saved([1, 2, 3, 4].map((n) => hall(n)), (file) => translated(file, [1, 3]));
    expect(last).toHaveLength(2);
  });
});

describe("two pieces on one another", () => {
  const thanks: GSlide = {
    layout: "Title Only",
    pieces: [
      titleOf("Thanks"),
      placed("Back", 1, 2, 8, 1.2, "Until the spring, and thank you for every hour in the yard"),
      placed("Trust", 1.2, 2.05, 5, 0.6, "Harl Trust and the yard"),
      placed("Ask", 1.4, 2.2, 5, 0.6, "Ask Ysolt Fenn"),
    ],
  };

  it("are no new fault where they stood so when the deck was opened", async () => {
    const { text, last, file } = await saved([hall(1), thanks], (f) => {
      edit(f, 2, /: Until the spring/u, (l) => l.replace("Until the spring", "Bis zum Frühling im Hof"));
      edit(f, 2, /: Harl Trust/u, (l) => l.replace("and the yard", "und der Hof"));
      edit(f, 2, /: Ask Ysolt/u, (l) => l.replace("Ask", "Fragen Sie"));
    });
    expect(readFileSync(slidePath(file, 2), "utf8")).toContain("overlapping it by");
    expect({ last, said: /overlapping it by|words over/u.test(text) }).toEqual({ last: [], said: false });
  });

  it("are named once where the save put them so, though each of them shows it", async () => {
    const { last } = await saved([hall(1), hall(2)], (file) => {
      edit(file, 2, /: Bring a lamp$/u, (l) => l.replace("y 3.00", "y 1.95").replace("Bring a lamp", LONG));
    });
    const [one = "", ...more] = last.filter((l) => !l.includes("may overflow"));
    expect({ one: /\{[a-z0-9]+\}.*\{[a-z0-9]+\}/u.test(one), more }).toEqual({ one: true, more: [] });
  });

  it("are no fault where a line more would bring their words a hair's breadth together", async () => {
    const fact = / · with a line more, words over the words of \{[a-z0-9]+\}[^:]*? (\d\.\d\d) in clears it/u;
    const reach = async (under: number): Promise<number | null> => {
      const { file, last } = await saved([hall(1, under)], (f) => translated(f, [1]));
      const by = fact.exec(readFileSync(slidePath(file, 1), "utf8"))?.[1];
      expect(last.some((l) => l.includes("with a line more"))).toBe(by !== undefined);
      return by === undefined ? null : Number(by);
    };
    const near = (await reach(2.6)) ?? 0;
    expect(near).toBeGreaterThan(0.05);
    expect(await reach(2.6 + near - 0.02)).toBeNull();
  });
});

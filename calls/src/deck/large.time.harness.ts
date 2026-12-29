// How long a large deck takes: one of hundreds of slides laid out, and a save that changes, fills or copies forty slides,
// against one that does it to one slide.
import { expect, test } from "vitest";
import { deckOf, textBox, title } from "../testing/deck.ts";
import { deckFolder, type DeckFolder } from "../testing/deck-folder.ts";

const timed = async <T>(work: () => Promise<T>): Promise<readonly [seconds: number, made: T]> => {
  const from = performance.now();
  const made = await work();
  return [(performance.now() - from) / 1000, made];
};

test("a deck of 410 full slides is laid out within a quarter of a minute, every slide of it", async () => {
  const words = "The ferry leaves at six and comes back at nine. ".repeat(180);
  const file = deckOf(Array.from({ length: 410 }, (_, k) => ({ layout: "Title Only" as const, pieces: [title(`Sailing ${k + 1}`), textBox("Log", 2, words, { size: 1 })] })));
  const [seconds, folder] = await timed(() => deckFolder(file));
  expect([folder.slides.length, folder.lines(410).join("\n").includes("Sailing 410")]).toEqual([410, true]);
  expect(seconds).toBeLessThan(15);
});

const SLIDES = 40;
const mill = (): Uint8Array => deckOf(Array.from({ length: SLIDES }, (_, k) => ({ layout: "Title Only" as const, pieces: [title(`Shed ${k + 1}`), ...Array.from({ length: 6 }, (_x, b) => textBox(`Loom ${b + 1}`, 1.9 + b * 0.7, `Loom ${k + 1} warp ${b + 1}`))] })));
type Edits = Parameters<DeckFolder["saved"]>[0];

test("a save of forty slides takes less than forty times one of a single slide, whether it changes them, fills them or copies one", async () => {
  const folder = await deckFolder(mill());
  const first = folder.lines(1).join("\n");
  const each: Readonly<Record<string, (n: number) => Edits>> = {
    changed: (n) => ({ [n]: (ls: string[]) => ls.map((l) => l.replace(/ w 7\.00 h 0\.60/u, " w 6.50 h 0.60").replace(/Loom (\d+) warp/u, "Telar $1 warp")) }),
    filled: (n) => ({ [n]: (ls: string[]) => ls.flatMap((l) => (l.startsWith("notes") ? [`text box · x 9.00 y 2.00 w 3.00 h 0.40: Weft ${n}`, "table · x 9.00 y 3.00 w 3.00 h 0.80", "  | Reed | Picks |", `  | ${n} | ${n + 7} |`, l] : [l])) }),
    copied: (n) => ({ [`slides/01b${String(n).padStart(2, "0")}.md`]: first.replaceAll("Loom 1 ", `Loom ${100 + n} `) }),
  };
  for (const [how, edits] of Object.entries(each)) {
    const all = Object.assign({}, ...Array.from({ length: SLIDES }, (_, k) => edits(k + 1))) as Edits;
    await folder.saved(edits(1));
    const [one] = await timed(() => folder.saved(edits(1)));
    const [forty, saved] = await timed(() => folder.saved(all));
    expect([how, saved.not]).toEqual([how, []]);
    expect(saved.did.length).toBeGreaterThanOrEqual(SLIDES);
    expect(forty / one).toBeLessThan(SLIDES);
  }
});

// A new shape's words typed with bullets, as the folder shows a list, are a list in the shape: each line's bullet hangs
// before its words, and words in a list start at the left, where a shape's own stand centred. It is so whether the
// shape is made by its name or in the look of another, on a slide that stands or a new one.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { chartOpened } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

interface Line {
  readonly text: string;
  readonly algn: string;
  /** The bullet's sign, "" for none written, "none" where it is taken off. */
  readonly bullet: string;
  /** Its words hang off where the line starts. */
  readonly hangs: boolean;
}
/** The paragraphs of the shape on a slide that holds `words`, as the file has them. */
function linesOf(file: string, n: number, words: string): Line[] {
  const sp = deckPart(file, `/ppt/slides/slide${n}.xml`).split("<p:sp>").find((s) => s.includes(words)) ?? "";
  return (sp.match(/<a:p>[^]*?<\/a:p>/gu) ?? []).map((p) => {
    const pPr = /<a:pPr\b[^]*?(?:\/>|<\/a:pPr>)/u.exec(p)?.[0] ?? "";
    return {
      text: [...p.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join(""),
      algn: /\balgn="(\w+)"/u.exec(pPr)?.[1] ?? "",
      bullet: /<a:buNone\/>/u.test(p) ? "none" : (/<a:buChar char="([^"]+)"/u.exec(p)?.[1] ?? ""),
      hangs: /\bindent="-\d+"/u.test(p) && /\bmarL="[1-9]\d*"/u.test(p),
    };
  });
}
const head = { text: "In spring", algn: "l", bullet: "", hangs: false };
const point = (text: string): Line => ({ text, algn: "l", bullet: "•", hangs: true });
const LIST = "\n  **In spring**\n  • Card the wool\n  • Wet the felt";

type GPara = NonNullable<Extract<GPiece, { kind: "shape" }>["body"]>["paras"][number];
/** A shape of the slide's own, each of `paras` a line of it. */
const drawn = (geom: string, y: number, paras: readonly GPara[]): GPiece => ({ kind: "shape", name: "Own", geom, box: box(1, y, 4, 1), body: { paras } });
const run = (text: string): GPara["runs"] => [{ text, size: 12 }];

/** The words of a piece's lines in the slide's file, from its own line to the next piece's, anchors taken off. */
const shown = (text: string, words: string): string[] => {
  const all = text.split("\n").map((l) => l.replace(/\{\w+\} /u, ""));
  const at = all.findIndex((l) => l.includes(words));
  return all.slice(at, at + 3).map((l) => l.trim());
};

it("makes a list of the lines typed with bullets under a new shape on a slide that stands", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, `rectangle · x 1.00 y 2.00 w 4.00 h 2.00 · fill FBE9D7${LIST}`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(linesOf(file, 1, "In spring")).toEqual([head, point("Card the wool"), point("Wet the felt")]);
  expect(shown(await reread(file, 1), "In spring")).toEqual(["**In spring**", "• Card the wool", "• Wet the felt"]);
});

it("makes one on a new slide, and of a shape whose words stand on its own line", async () => {
  const file = await chartOpened([]);
  writeFileSync(
    join(`${file}.ao`, "slides", "02a.md"),
    `# slide · layout "Title Only"\ntitle: How felt is made\nrectangle · x 1.00 y 2.00 w 4.00 h 2.00${LIST}\noval · x 7.00 y 2.00 w 3.00 h 2.00: • Roll the mat\n`,
  );
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(linesOf(file, 2, "In spring")).toEqual([head, point("Card the wool"), point("Wet the felt")]);
  expect(linesOf(file, 2, "Roll the mat")).toEqual([point("Roll the mat")]);
});

it.each([
  ["a shape of its kind", "rectangle"],
  ["a shape of another kind", "diamond"],
])("makes one in the look of %s, whose words stand centred", async (_what, name) => {
  const file = await chartOpened([drawn("rect", 1.5, [{ align: "ctr", runs: run("Trim it") }])]);
  pieceAdded(file, 1, `${name} · x 1.00 y 3.00 w 4.00 h 2.50${LIST}`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  expect(linesOf(file, 1, "In spring")).toEqual([head, point("Card the wool"), point("Wet the felt")]);
  expect(linesOf(file, 1, "Trim it")[0]?.algn).toBe("ctr");
});

it("numbers the lines of a new shape and a new text box typed with numbers, and keeps a list's levels", async () => {
  const file = await chartOpened([]);
  const steps = "\n  1. Card the wool\n  2. Wet the felt";
  pieceAdded(
    file,
    1,
    [
      `rectangle · x 1.00 y 2.00 w 4.00 h 1.50${steps}`,
      `text box · x 6.00 y 2.00 w 4.00 h 1.00${steps.replace("Card", "Comb")}`,
      "oval · x 1.00 y 4.00 w 4.00 h 2.50\n  • Roll the mat\n    • Both ways\n  • Dry it flat",
    ].join("\n"),
  );
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  const now = await reread(file, 1);
  expect(shown(now, "Card the wool").slice(0, 2)).toEqual(["1. Card the wool", "2. Wet the felt"]);
  expect(shown(now, "Comb the wool").slice(0, 2)).toEqual(["1. Comb the wool", "2. Wet the felt"]);
  expect(deckPart(file, "/ppt/slides/slide1.xml").match(/<a:buAutoNum type="arabicPeriod"/gu)).toHaveLength(4);
  const starts = (words: string): number => {
    const p = deckPart(file, "/ppt/slides/slide1.xml").match(/<a:p>[^]*?<\/a:p>/gu)?.find((x) => x.includes(words)) ?? "";
    return Number(/marL="(\d+)"/u.exec(p)?.[1] ?? 0);
  };
  expect(starts("Both ways")).toBeGreaterThan(starts("Roll the mat"));
  expect(starts("Dry it flat")).toBe(starts("Roll the mat"));
});

it("starts a nested line where the words above it start, in a deck whose levels state no indent", async () => {
  const file = written("Felt.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const nested = "\n  • Card the wool\n    • Both ways\n  • Wet the felt";
  writeFileSync(
    join(`${file}.ao`, "slides", "02a.md"),
    `# slide · layout "Title Only"\ntitle: How felt is made\nrectangle · x 1.00 y 2.00 w 4.00 h 2.00${nested}\ntext box · x 7.00 y 2.00 w 4.00 h 2.00${nested.replace("Both", "All")}\n`,
  );
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  const starts = (words: string): number[] => {
    const p = deckPart(file, "/ppt/slides/slide2.xml").match(/<a:p>[^]*?<\/a:p>/gu)?.find((x) => x.includes(words)) ?? "";
    return [Number(/marL="(\d+)"/u.exec(p)?.[1]), Number(/indent="(-?\d+)"/u.exec(p)?.[1])];
  };
  const [under = 0, hang = 0] = starts("Card the wool");
  expect(hang).toBe(-under);
  expect(starts("Both ways")).toEqual([2 * under, hang]);
  expect(starts("All ways")).toEqual([2 * under, hang]);
});

it("keeps a list centred where its line says so", async () => {
  const file = await chartOpened([]);
  pieceAdded(file, 1, `rectangle · x 1.00 y 2.00 w 4.00 h 2.00 · centered${LIST}`);
  expect((await ao("save", file)).exit).toBe(0);
  expect(linesOf(file, 1, "In spring").map((l) => `${l.algn} ${l.bullet}`)).toEqual(["ctr ", "ctr •", "ctr •"]);
});

it("draws no bullet before lines typed with none in the look of a shape that holds a list", async () => {
  const list = drawn("rect", 1.5, ["Trim it", "Dry it"].map((text) => ({ bullet: { char: "•" }, runs: run(text) })));
  const file = await chartOpened([list]);
  expect(await reread(file, 1)).toMatch(/• Trim it/u);
  pieceAdded(file, 1, "rectangle · x 1.00 y 3.00 w 4.00 h 1.00\n  Card the wool\n  Wet the felt");
  expect((await ao("save", file)).exit).toBe(0);
  const made = linesOf(file, 1, "Card the wool");
  expect(made.map((l) => l.text)).toEqual(["Card the wool", "Wet the felt"]);
  expect(made.map((l) => l.bullet)).not.toContain("•");
  expect(await reread(file, 1)).not.toMatch(/• Card the wool/u);
});

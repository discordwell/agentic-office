// An agent passes a ⚑ on to the person it works for, often without its end. Where the end names a line to write in the
// folder, the words before it are a sentence of their own: what is wrong, on what, with no folder word in it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const rows = Array.from({ length: 12 }, (_, i) => `  | Bed ${i + 1} | ${40 + i} |`);
const SLIDES: Readonly<Record<string, string>> = {
  "01a.md": [
    '# slide · layout "Title and Content"',
    "title: Bundles cut",
    "content: chart column",
    "  categories: May · June",
    '  series "Bundles": 4446 · 4612',
  ].join("\n"),
  "01b.md": ['# slide · layout "Title and Content"', "title: Bundles by bed", "content: table", "  | Bed | Bundles |", ...rows].join("\n"),
  "01c.md": [
    '# slide · layout "Title Only"',
    "title: Reed cutting",
    "text box · x 1.00 y 3.00 w 6.00 h 0.60 · words FFFFFF on FFFFFF: Cut above the water line",
  ].join("\n"),
};

/** The ⚑ of slide `n` that name a line to write, each as its words before that and those that name it. */
const halves = (file: string, n: number): [string, string][] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .filter((l) => /^ *⚑ .*`/u.test(l))
    .map((l) => {
      const at = l.indexOf(": ");
      return [l.slice(0, at).trim().replace(/\d+\.\d\d/gu, "N"), l.slice(at + 2)];
    });

it("says what is wrong in a sentence that stands without the line to write", async () => {
  const file = written("Bundles.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  for (const [name, text] of Object.entries(SLIDES)) writeFileSync(join(`${file}.ao`, "slides", name), `${text}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  const untitled = slidePath(file, 4);
  writeFileSync(untitled, readFileSync(untitled, "utf8").replace(/^\{\w+\} title · .*\n(?: .*\n)*/mu, ""));
  expect((await ao("save", file)).exit).toBe(0);
  const [chart, table, box] = [2, 3, 4].map((n) => halves(file, n));
  expect(chart).toEqual([
    [
      "⚑ the chart's scale starts above zero, as its bars are close in value, so its bars look further apart than their numbers are",
      "write `value axis: 0 to auto` under it to start it at zero",
    ],
  ]);
  expect(table?.map(([said]) => said)).toEqual(["⚑ the table's foot runs N in past the foot of its place, at y N in"]);
  expect(box).toEqual([
    [
      "⚑ this slide has no title, so the outline, a list of the slides and a screen reader find none",
      "change `text box` to `title` on the line of the box that holds it, or write `title: words`",
    ],
    ["⚑ a viewer can hardly read these words, in nearly the colour behind them", "write `words tx1 on lt1` in its line"],
  ]);
});

// A series put on a slide's chart that stands is drawn as it was typed, in the folder and by the labels at its bars: rates
// in per cent and money in its sign beside counts, and counts beside rates, where its labels took its neighbour's format
// and 40% was printed as 0.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { cacheFormats, chartXmlOf, labelFormats } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A chart of the first series on a slide of a new deck, given the second by the next save. */
async function putOn(first: string, second: string) {
  const file = written("Jars.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const chart = ["chart column · x 0.90 y 1.90 w 7.00 h 4.20", "  title: Jars", "  categories: Q1 | Q2 | Q3", `  series "Oars": ${first}`];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), ['# slide · layout "Title Only"', "title: Jars", ...chart, ""].join("\n"));
  expect((await ao("save", file)).exit).toBe(0);
  edit(file, 2, /^ {2}series "Oars"/u, (l) => `${l}\n  series "Jars": ${second}`);
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  const lines = [...readFileSync(slidePath(file, 2), "utf8").matchAll(/^ {2}series "[^"]*": (.*?) · colour .*$/gmu)];
  const xml = chartXmlOf(file);
  return { drawn: lines.map((m) => m[1]), said: text.includes("otherwise than written"), values: cacheFormats(xml), labels: labelFormats(xml) };
}

it.each([
  ["12 | 14 | 11", "40% | 35% | 25%", ["#,##0", "0%"]],
  ["12 | 14 | 11", "40.5% | 35.0% | 24.5%", ["#,##0", "0.0%"]],
  ["12 | 14 | 11", "$1,200 | $950 | $1,400", ["#,##0", "$#,##0"]],
  ["$40 | $35 | $25", "40% | 35% | 25%", ["$#,##0", "0%"]],
  ["$40 | $35 | $25", "$12 | $14 | $11", ["$#,##0", "$#,##0"]],
])("%s, then %s", async (first, second, codes) => {
  expect(await putOn(first, second)).toEqual({
    drawn: [first, second].map((v) => v.replaceAll(" | ", " · ")),
    said: false,
    values: codes,
    labels: codes.map((c) => `${c}|0`),
  });
});

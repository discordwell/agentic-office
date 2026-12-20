// A chart point written with as many decimal places as its series' finest point already has is in the series' own
// form: the receipt names no figure written finer. A point finer than every point of its series still is named.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** One slide: a column chart of three pits whose points are written with two decimals but for one whole number. */
const hauls = (): Uint8Array =>
  writePptx({
    title: "Marlpit hauls",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Marlpit hauls" }] }] },
          },
          { kind: "chart", name: "Chart 2", box: box(0.9, 1.8, 11, 4.8), chart: 0 },
        ],
      },
    ],
    charts: [
      {
        title: "Loads hauled",
        categories: ["North pit", "East pit", "West pit"],
        series: [{ name: "Loads", values: [41.25, 18, 7.06] }],
      },
    ],
    media: [],
  });

/** The chart's series line rewritten from `from` to `to`, saved: the receipt. */
async function saved(from: string, to: string): Promise<string> {
  const file = written("Marlpit hauls.pptx", hauls());
  await ao("open", file);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  expect(text).toContain(from);
  writeFileSync(path, text.replace(from, to));
  return (await ao("save", file)).text;
}

it("names no point written as finely as its series already writes", async () => {
  const receipt = await saved(": 41.25 · 18 · 7.06", ": 41.25 · 17.65 · 7.06");
  expect(receipt).not.toContain("Not written");
  expect(receipt).not.toContain("Figures this save wrote finer");
});

it("still names a point finer than every point of its series", async () => {
  const receipt = await saved(": 41.25 · 18 · 7.06", ": 41.25 · 17.655 · 7.06");
  expect(receipt).toMatch(/"17\.655" replaces "18", with 3 decimal places where it had none/u);
});

// Figures keep the deck's rounding: the receipt names a number a save writes into slide text, a table or a chart's
// points with more decimal places than the number it replaced, or than the deck gives its measure elsewhere (percents
// and point changes alike); a figure in the deck's own form is not named.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** One slide: renewals in whole percents in a text box and a table, and a chart of the two years. */
const members = (): Uint8Array =>
  writePptx({
    title: "Members",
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
            body: { paras: [{ runs: [{ text: "Renewals" }] }] },
          },
          {
            kind: "shape",
            name: "Points 2",
            textBox: true,
            box: box(0.6, 1.8, 5.5, 1.6),
            body: {
              paras: [
                { runs: [{ text: "Renewals at 64% from 62%", size: 20 }] },
                { runs: [{ text: "Lapsed members fell", size: 20 }] },
              ],
            },
          },
          {
            kind: "table",
            name: "Table 3",
            box: box(0.6, 4, 5.5, 1.2),
            rows: [
              ["Group", "Share"],
              ["Couples", "37%"],
            ],
          },
          { kind: "chart", name: "Chart 4", box: box(6.6, 1.8, 6, 4.5), chart: 0 },
        ],
      },
    ],
    charts: [
      {
        title: "Renewal rate",
        categories: ["Last year", "This year"],
        series: [{ name: "Rate", values: [62, 64] }],
      },
    ],
    media: [],
  });

/** The slide file with `edit` applied to its lines, saved: the receipt. */
async function saved(edit: (lines: string[]) => string[]): Promise<string> {
  const file = written("Members.pptx", members());
  await ao("open", file);
  const path = slidePath(file, 1);
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
  return (await ao("save", file)).text;
}

const swap =
  (from: string, to: string) =>
  (ls: string[]): string[] =>
    ls.map((l) => (l.includes(from) ? l.replace(from, to) : l));
const HEAD = "Figures this save wrote finer than the deck writes them";

describe("a figure written finer than the deck writes its measure", () => {
  it("is named: a point change in tenths beside whole percents", async () => {
    const receipt = await saved(
      swap("Lapsed members fell", "Lapsed members fell, renewals up 2.4 points"),
    );
    expect(receipt).toContain(HEAD);
    expect(receipt).toMatch(
      /"2\.4 points" has 1 decimal place where the deck writes percents and points with none/u,
    );
  });

  it("is named where it replaces a figure in a coarser form, in a table and in a chart", async () => {
    const receipt = await saved((ls) =>
      swap(
        " 37% |",
        " 37.5% |",
      )(ls).map((l) =>
        /^ *series "Rate": /u.test(l) ? l.replace(/: 62 · 64/u, ": 62 · 64.7") : l,
      ),
    );
    expect(receipt).toMatch(/"37\.5%" replaces "37%", with 1 decimal place where it had none/u);
    expect(receipt).toMatch(/"64\.7" replaces "64", with 1 decimal place where it had none/u);
  });
});

describe("a figure in the deck's own form", () => {
  it("is not named", async () => {
    const receipt = await saved(
      swap("Lapsed members fell", "Lapsed members fell, renewals up 2 points"),
    );
    expect(receipt).not.toContain(HEAD);
  });
});

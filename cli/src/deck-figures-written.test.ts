// A figure a save writes finer than the deck writes it is named to check, not to round, and a point left out of a
// chart is empty.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import {
  ao,
  edit,
  notesLine,
  notesOf,
  reread,
  slidePath,
  slideWith,
} from "./testing/deck-folder.ts";
import { chartLabelOn, generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("finer than its neighbours", () => {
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
});

describe("a chart's empty point", () => {
  const SERIES = /^ {2}series "([^"]*)": (.+)$/mu;

  describe("a chart's point emptied on its series line", () => {
    it("empties the points written `(empty)` or left out, in the chart and its own workbook, and keeps the rest", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.12"));
      await ao("open", file);
      const [, name = "", list = ""] = SERIES.exec(readFileSync(slidePath(file, 6), "utf8")) ?? [];
      const [a = "", b = "", c = "", ...rest] = list.split(" · ");
      const inBook = async (v: string): Promise<boolean> =>
        (await ao("find", file, v)).text
          .split("\n")
          .some((l) => l.includes("own workbook of a chart on slides/06-"));
      const had = [await inBook(b), await inBook(c)];
      edit(file, 6, SERIES, () => `  series "${name}": ${[a, "(empty)", " ", ...rest].join(" · ")}`);
      const save = await ao("save", file);
      const line = SERIES.exec(await reread(file, 6))?.[2];
      expect({
        head: save.text.split("\n")[0],
        line,
        had,
        has: [await inBook(b), await inBook(c)],
      }).toEqual({
        head: "Saved Deck.pptx: 1 change written.",
        line: [a, "(empty)", "(empty)", ...rest].join(" · "),
        had: [true, true],
        has: [false, false],
      });
    });
  });
});

describe("a chart's label and a tab", () => {
  describe("a chart's data labels", () => {
    it("shows a label's own words, and counts them when a category says the same", async () => {
      const file = written("Deck.pptx", chartLabelOn(generatedDeck("briefing.12"), 2, "FY25"));
      await ao("open", file);
      const n = slideWith(file, /^ +categories: /mu);
      const shown = /^ +label "[^"]*" 2: FY25$/mu.test(readFileSync(slidePath(file, n), "utf8"));
      edit(file, n, /^ +categories: /u, (l) => l.replace(" FY25 ", " FY 2025 "));
      const save = await ao("save", file);
      const after = await reread(file, n);
      expect({
        shown,
        head: save.text.split("\n")[0],
        category: /^ +categories: [^\n]* FY 2025 /mu.test(after),
        label: /^ +label "[^"]*" 2: FY25$/mu.test(after),
      }).toEqual({
        shown: true,
        head: "Saved Deck.pptx: 1 change written.",
        category: true,
        label: true,
      });
    });
  });

  describe("line forms the save accepts", () => {
    it("writes a tab from the sign ⇥ the folder prints for one, not the sign itself", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      const { n, line } = notesLine(file);
      edit(file, n, line, (l) => `${l.trimEnd()}⇥Q4`);
      await ao("save", file);
      const notes = notesOf(await reread(file, n));
      expect({ tab: /[^\\]⇥Q4$/mu.test(notes), sign: notes.includes("\\⇥") }).toEqual({
        tab: true,
        sign: false,
      });
    });
  });
});

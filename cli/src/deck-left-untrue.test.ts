// What a deck's save left untrue on the slides it did not change: the old day in another slide's notes, a chart beside
// the table whose figures it drew, a line of the agenda with a slide's old title, "see slide 3" where it is slide 4
// now. Each is named after the save's faults with its words and what to write, and no line then says none is left.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { box, writePptx, type GSlide } from "@agentic-office/bench/generator/pptx";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { COLORS } from "./testing/notes-deck.ts";
import { contentOf, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const NONE = "No fault new since ao open is left in the file.";

/** Five slides of a pottery's winter: its title and day, its agenda, a table beside its chart, a cost, what comes next. */
async function kilns(): Promise<string> {
  const slide = (title: string, lines: readonly string[], notes?: readonly string[]): GSlide => ({
    layout: "Title and Content",
    pieces: [titleOf(title), contentOf(lines)],
    ...(notes === undefined ? {} : { notes: [...notes] }),
  });
  const fired: GSlide = {
    layout: "Title Only",
    pieces: [
      titleOf("What we fired in winter"),
      { kind: "table", name: "Table 2", box: box(0.8, 1.8, 5, 2), rows: [["Ware", "Pots"], ["Raku", "140"], ["Slipware", "96"]] },
      { kind: "chart", name: "Chart 3", box: box(6.8, 1.8, 5.5, 4), chart: 0, alt: "Pots by ware" },
    ],
  };
  const file = written(
    "Kilns.pptx",
    writePptx({
      title: "Kilns",
      theme: { name: "Office", colors: COLORS, major: "Calibri", minor: "Calibri" },
      sectionTitleSize: 40,
      slides: [
        slide("Kiln rounds, 4 March 2032", ["For all who fire here"], ["The yard opens at nine on 4 March 2032."]),
        slide("What this covers", ["What we fired in winter", "What a firing costs", "What comes next"]),
        fired,
        slide("What a firing costs", ["Wood came to $4,320 in all", "The pots are on slide 3"], ["The $4,320 is paid."]),
        slide("What comes next", ["Raku again in the autumn"]),
      ],
      charts: [{ title: "", categories: ["Raku", "Slipware"], series: [{ name: "Pots", values: [140, 96] }] }],
      media: [],
    }),
  );
  const opened = await ao("open", file);
  expect(opened.exit, opened.text).toBe(0);
  return file;
}

/** The save's lines after its faults' own last line, and whether it says that no fault is left. */
async function left(file: string): Promise<string[]> {
  const { text } = await ao("save", file);
  expect(text).toContain("Saved Kilns.pptx");
  const lines = text.split("\n");
  const at = lines.findLastIndex((l) => l.startsWith("No fault new") || l.startsWith("No overflow, overlap") || l.startsWith("Faults new"));
  expect(at, text).toBeGreaterThan(0);
  return [...(lines[at] === NONE ? [NONE] : []), ...lines.slice(at + 1)];
}

describe("what a deck's save left untrue elsewhere", () => {
  it("is named in another slide's notes, once, and handed over before the deck closes", async () => {
    const file = await kilns();
    edit(file, 1, / title /u, (l) => l.replace("4 March", "11 March"));
    const said =
      /^"4 March 2032", changed to "11 March 2032" in slides\/01-\w+\.md line 2, still stands in slides\/01-\w+\.md line \d+ \("The yard opens at nine on 4 March 2032\."\)\. Write "11 March 2032" there, unless it means another date\.$/u;
    expect(await left(file)).toEqual([expect.stringMatching(said)]);
    edit(file, 5, /autumn/u, (l) => l.replace("autumn", "summer"));
    expect(await left(file)).toEqual([
      expect.stringMatching(/^Untrue still, as an earlier receipt says: slides\/01-\w+\.md line \d+ \("The yard opens at nine on 4 March 2032\."\)\.$/u),
    ]);
    expect((await ao("close", file)).text).toContain("4 March 2032");
  });

  it("is the chart that drew the table a save changed alone", async () => {
    const file = await kilns();
    edit(file, 3, /Raku/u, (l) => l.replace("140", "155"));
    expect(await left(file)).toEqual([
      expect.stringMatching(
        /^slides\/03-\w+\.md line \d+ \(series "Pots"\): it drew the table's figures and no longer does: Raku is 140 in the chart and 155 in slides\/03-\w+\.md line \d+\. Write the same figures in both\.$/u,
      ),
    ]);
  });

  it("is the agenda's line with a slide's old title", async () => {
    const file = await kilns();
    edit(file, 3, / title /u, (l) => l.replace("winter", "spring"));
    expect(await left(file)).toEqual([
      expect.stringMatching(/^slides\/02-\w+\.md line \d+ \("What we fired in winter"\): it was the title of slide 3, which is "What we fired in spring" now\. Write that there\.$/u),
    ]);
  });

  it("is the number of a slide another now stands before, and the agenda without it", async () => {
    const file = await kilns();
    writeFileSync(join(`${file}.ao`, "slides/02-zzzzzz.md"), '# slide · layout "Title and Content"\ntitle: Who fires where\ncontent:\n  • Raku in the yard\n');
    expect(await left(file)).toEqual([
      expect.stringMatching(/^slides\/05-\w+\.md line \d+ \("The pots are on slide 3"\): "slide 3" names "What we fired in winter", which has another number now\. Write "slide 4" there\.$/u),
      expect.stringMatching(/^slides\/02-\w+\.md line \d+ \("What comes next"\): the agenda ends there and lists every slide but the new slide 3, "Who fires where"\. Give it its line, or say in your reply that it stays off\.$/u),
    ]);
  });
});

describe("a deck's save that leaves nothing untrue", () => {
  it("says nothing of two of the things a table lists, where it lists three now", async () => {
    const file = await kilns();
    edit(file, 5, /Raku again/u, (l) => l.replace("Raku again in the autumn", "Two wares again in the autumn"));
    await left(file);
    await ao("close", file);
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, 3, /Slipware/u, (l) => `${l}\n  | Salt | 12 |`);
    expect(await left(file)).toEqual([NONE]);
  });

  it("says that no fault is left, as before", async () => {
    const file = await kilns();
    edit(file, 1, / title /u, (l) => l.replace("4 March", "11 March"));
    edit(file, 1, /yard opens/u, (l) => l.replace("4 March", "11 March"));
    edit(file, 3, /Raku/u, (l) => l.replace("140", "155"));
    edit(file, 3, /^ +series/u, (l) => l.replace("140", "155"));
    expect(await left(file)).toEqual([NONE]);
    edit(file, 4, / title /u, (l) => l.replace("What a firing costs", "Each firing costs us more wood than the one before it did"));
    expect(await left(file)).toEqual([NONE]);
  });
});

describe("a sum a slide prints that does not work out", () => {
  const LAMP = "slides/02-zzzzzz.md";
  const wrong = /line [56] \("Step 1: 0\.8 ÷ 1,000 = 0\.008 kW"\): 0\.8 ÷ 1,000 makes 0\.0008, not 0\.008\./u;

  it("is named by the save that wrote it, then at each open, and by no save that left it as it was", async () => {
    const file = await kilns();
    writeFileSync(
      join(`${file}.ao`, LAMP),
      '# slide · layout "Title and Content"\ntitle: A lamp\ncontent:\n  • Step 1: 0.8 ÷ 1,000 = 0.008 kW\n  • Step 2: 0.5 × 10 = 5 kWh\n',
    );
    const lines = await left(file);
    expect(lines.filter((l) => l.includes(" makes "))).toEqual([expect.stringMatching(wrong)]);
    expect(lines[0]).toMatch(/Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply\.$/u);
    expect((await ao("close", file)).text).toContain("0.8 ÷ 1,000 makes 0.0008, not 0.008");
    await ao("close", file);
    const opened = await ao("open", file);
    expect(opened.text.split("\n").at(-1)).toMatch(wrong);
    edit(file, 6, /autumn/u, (l) => l.replace("autumn", "summer"));
    expect((await left(file)).filter((l) => l.includes(" makes "))).toEqual([]);
  });
});

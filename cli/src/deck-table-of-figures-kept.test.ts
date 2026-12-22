// A new slide whose table of figures leaves its lower part empty is offered the table with a chart of one of its columns
// beside it, or taller rows where half the slide does not hold its words, never cards that bury the figures in lines of
// text; those are for rows of words. What is offered is done as it stands, and the slide is then full and has no new ⚑.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { done, toldLines, type ToldLines } from "./testing/told-lines.ts";

afterEach(removeCopies);

const EMPTY = /^Slides this save added or rearranged that stand empty/u;
const table = (title: string, ...rows: string[]): string =>
  ['# slide · layout "Title and Content"', `title: ${title}`, "content: table", ...rows.map((r) => `  | ${r} |`)].join("\n");

/** What the save of a new deck of this slide offers for it. */
async function offered(text: string): Promise<{ file: string; told: ToldLines }> {
  const { file, saved } = await newDeck(text);
  const told = toldLines(file, saved, EMPTY, 2);
  if (told === null) throw new Error("the slide is not named");
  return { file, told };
}
/** The lines written as they stand: the save's exit, what it still says of the slide, and the slide's own file. */
async function written(file: string, told: ToldLines) {
  done(file, 2, told);
  const again = await ao("save", file);
  const faults = again.text.split("\n").filter((l) => EMPTY.test(l) || /^- .*(?:⚑|ot written)/u.test(l));
  return { exit: again.exit, faults, slide: readFileSync(slidePath(file, 2), "utf8") };
}

describe("a slide half empty under a table of figures", () => {
  it("keeps the table, its rows taller, and gets a chart of its first column of figures beside it", async () => {
    const { file, told } = await offered(
      table("Bait costs the most", "Stock | Crowns | Share", "Bait | 5400 | 45%", "Nets | 4200 | 35%", "Rope | 2400 | 20%"),
    );
    expect(told.lines.slice(0, 5)).toEqual([
      "chart bar · x 7.61 y 1.65 w 5.12 h 4.60",
      "  title: Crowns",
      "  categories: Bait · Nets · Rope",
      '  series "Crowns": 5400 · 4200 · 2400',
      "  number format: #,##0",
    ]);
    const { exit, faults, slide } = await written(file, told);
    expect([exit, faults]).toEqual([0, []]);
    expect(slide).toMatch(/ content · table 4 × 3 · x 0\.60 y 1\.65 w 6\.61 h 4\.60 /u);
    expect(slide).toMatch(/ chart, clustered bar, /u);
    expect(slide).toMatch(/\} Rope \| \{\w+\} 2400 \| \{\w+\} 20% \|/u);
  });

  it("gets the chart of the column its title names, without the row that totals the others", async () => {
    const { told } = await offered(
      table("Two stalls hold most of the share", "Stall | Crowns | Share", "Bait | 5400 | 45%", "Nets | 4200 | 35%", "Rope | 2400 | 20%", "Total | 12000 | 100%").replace("table\n", "table · text 14 pt\n"),
    );
    expect(told.lines).toContain("  categories: Bait · Nets · Rope");
    expect(told.lines).toContain('  series "Share": 45 · 35 · 20');
  });

  it("shows periods as columns over time, not as a timeline of figures", async () => {
    const { told } = await offered(
      table("Takings rose with every quarter", "Quarter | Boats | Takings", "Q1 | 42 | $9,400", "Q2 | 118 | $31,250", "Q3 | 194 | $58,900"),
    );
    expect(told.lines.slice(0, 4)).toEqual([
      "chart column · x 7.61 y 1.65 w 5.12 h 4.60",
      "  title: Takings",
      "  categories: Q1 · Q2 · Q3",
      '  series "Takings": 9400 · 31250 · 58900',
    ]);
    expect(told.lines).toContain("  number format: $#,##0");
    const dated = await offered(table("The plan", "Date | Step", "4 March | Clay dug", "2 May | Kiln lit", "9 June | First pots out"));
    expect(dated.told.lines[0]).toBe("pieces · timeline");
  });

  it("has taller rows where half of it does not hold the table's words", async () => {
    const { file, told } = await offered(
      table(
        "What the quay needs",
        "Work | Who does it | Days",
        "New ladder on the north side | The smith from the upper village and two helpers | 12",
        "Rings for six more boats | The quay's own crew, on the days with no landing | 4",
      ),
    );
    expect(told.lines).toHaveLength(1);
    const { exit, faults, slide } = await written(file, told);
    expect([exit, faults]).toEqual([0, []]);
    expect(Number(/ table 3 × 3 · x [\d.]+ y [\d.]+ w 12\.13 h ([\d.]+)/u.exec(slide)?.[1])).toBeCloseTo(3.45, 1);
  });

  it("shows each figure large where the two columns pair a name with a figure of its own kind", async () => {
    const { file, told } = await offered(table("The quay in figures", "What | How much", "Boats a week | 34", "Depth at low tide | 2.4 m", "Fee a night | £12"));
    expect(told.lines).toEqual([
      "pieces · row",
      "  - stat: 34",
      "    heading: Boats a week",
      "  - stat: 2.4 m",
      "    heading: Depth at low tide",
      "  - stat: £12",
      "    heading: Fee a night",
    ]);
    expect((await written(file, told)).faults).toEqual([]);
  });

  it("is offered cards where the cells are words, or days", async () => {
    const { told } = await offered(table("Who mends what", "What | Who | When", "Ladder | The smith | 12 March", "Rings | The crew | 4 April"));
    expect(told.lines.slice(0, 4)).toEqual(["pieces · row", "  - heading: Ladder", "    text: Who: The smith", "    text: When: 12 March"]);
  });
});

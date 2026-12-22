// A slide that ends half way down is offered another form its own words name, with the lines to write, and no form
// where they name none.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { drawing } from "./testing/toc.ts";
import { done, toldLines, type ToldLines } from "./testing/told-lines.ts";

afterEach(removeCopies);

describe("an empty lower half", () => {
  const HEAD = /^Slides this save added or rearranged that stand empty\b/u;

  const slide = (title: string, ...lines: string[]): string =>
    [`# slide · layout "Title and Content"`, `title: ${title}`, "content:", ...lines.map((l) => `  ${l}`)].join("\n");

  const DATES = slide("Three dates", "• 4 March 2031: the clay is dug", "• 2 May 2031: the kiln is lit", "• 9 August 2031: the first sale");

  const POINTS = slide("Why it cracked", "• Clay: dug too wet", "• Glaze: mixed too thick", "• Kiln: opened too soon");

  const FIGURE = slide("One in three cracked", "• 34% of the pots cracked in the second firing");

  const NUMBERS = slide("Pots by kiln", "| Kiln | Sold |", "| East | $1,310 |", "| West | $720 |");

  const KILNS = slide("Two kilns", "| Kiln | Heat | Fuel |", "| East | High | Gas |", "| West | Low | Wood |");

  const SIDES = [
    '# slide · layout "Two Content"',
    "title: What the buyers say",
    "left:",
    "  • Heavy to carry",
    "  • Slow to come",
    "right:",
    "  • Warm to hold",
    "  • Easy to wash",
  ].join("\n");

  describe("a slide that ends half way down", () => {
    it("is named before any ⚑, with the lines of the form its words ask for", async () => {
      const { file, saved } = await newDeck(DATES, POINTS, FIGURE, NUMBERS, SIDES, KILNS);
      const flags = saved.indexOf("New ⚑");
      const first = saved.search(/^Slides this save added or rearranged that stand empty/mu);
      const lines = (n: number): readonly string[] | undefined => toldLines(file, saved, HEAD, n)?.lines;
      expect({
        first: first >= 0 && (flags < 0 || first < flags),
        dates: lines(2)?.slice(0, 3),
        points: lines(3)?.slice(0, 3),
        figure: lines(4),
        numbers: lines(5),
        sides: lines(6),
        table: lines(7)?.slice(0, 4),
      }).toEqual({
        first: true,
        dates: ["pieces · timeline", "  - heading: 4 March 2031", "    text: The clay is dug"],
        points: ["pieces · row", "  - heading: Clay", "    text: Dug too wet"],
        figure: ["pieces · row", "  - stat: 34%", "    text: of the pots cracked in the second firing", "    tone: dark"],
        numbers: ["chart column", "  categories: East · West", '  series "Sold": 1310 · 720', "  number format: $#,##0"],
        sides: [
          "pieces · column",
          "  - heading: Heavy to carry",
          "  - heading: Slow to come",
          "pieces · column · beside",
          "  - heading: Warm to hold",
          "  - heading: Easy to wash",
        ],
        table: ["pieces · row", "  - heading: East", "    text: Heat: High", "    text: Fuel: Gas"],
      });
    });

    it("takes the layout made for it where it is an agenda or the closing list", async () => {
      const { file, saved } = await newDeck(
        slide("Agenda", "• The clay", "• The kiln, the glaze and the two who fire it all summer", "• The sale"),
        slide("What we ask", "• Buy the second kiln", "• Hire one more hand"),
      );
      const told = [2, 3].map((n) => toldLines(file, saved, HEAD, n));
      for (const [i, t] of told.entries()) if (t !== null) done(file, i + 2, t);
      const again = await ao("save", file);
      expect([told.map((t) => t?.layout), again.exit, HEAD.test(again.text), again.text.includes("⚑")]).toEqual([
        ["Agenda", "Closing"],
        0,
        false,
        false,
      ]);
    });
  });
});

describe("two slides of one form", () => {
  const HEAD = /^Slides in a row that look alike\b/u;

  const figure = (title: string, n: string, means: string): string =>
    ['# slide · layout "Big Number"', `title: ${title}`, "content:", `  ${n}`, `takeaway: ${means}`].join("\n");

  const table = (title: string, ...rows: string[]): string =>
    ['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...rows.map((r) => `  | ${r} |`)].join("\n");

  const CRACKED = figure("One pot in three cracks", "34%", "Counted over the summer. We aim for one in ten.");

  const RAKU = figure("One buyer takes most of them", "41%", "Raku House's share of our pots. In May it sent back a whole crate for one crack in the glaze, and asked how we check the pots.");

  const KILNS = table(
    "Four kilns and what ails them",
    "Kiln | Fuel | What ails it",
    "East | Gas | The door sticks in wet weather and lets out heat",
    "West | Wood | It needs two people through the night, and a third to cut",
    "North | Gas | The burner is older than its maker's spare parts",
    "Yard | Wood | It stands in the rain, and the bricks have moved",
  );

  const PLAN = table(
    "The plan",
    "Date | Step",
    "4 March | Clay dug at the lower field and left under sacking to dry",
    "2 May | Kiln lit, with both crews there through the first night",
    "9 June | First pots out, counted and marked by the crew that fired them",
    "1 July | Raku House comes to see how the second firing went",
    "9 August | First sale",
  );

  describe("two slides in a row of one form", () => {
    it("are named with the lines of the form one of them could take, and once written so are not", async () => {
      const { file, saved } = await newDeck(CRACKED, RAKU, KILNS, PLAN);
      const [raku, plan] = [3, 5].map((n) => toldLines(file, saved, HEAD, n));
      expect({ layout: raku?.layout, raku: raku?.lines, plan: plan?.lines.slice(0, 3) }).toEqual({
        layout: "Title and Content",
        raku: [
          "pieces · row",
          "  - stat: 41%",
          "    text: Raku House's share of our pots",
          "    tone: dark",
          "pieces · column · beside",
          "  - text: In May it sent back a whole crate for one crack in the glaze, and asked how we check the pots",
        ],
        plan: ["pieces · timeline", "  - heading: 4 March", "    text: Clay dug at the lower field and left under sacking to dry"],
      });
      if (raku != null) done(file, 3, raku);
      if (plan != null) done(file, 5, plan);
      const again = await ao("save", file);
      expect([again.exit, HEAD.test(again.text), again.text.split("\n").filter((l) => /^- .*⚑/u.test(l))]).toEqual([0, false, []]);
    });

    it("are not named where their forms differ, or their words name no other", async () => {
      const wide = (title: string): string =>
        table(
          title,
          "Kiln | Fuel | Crew | Heat | Bricks | What ails it",
          ...["East", "West", "North", "Yard", "Low", "Old"].map((k) => `${k} | Gas | Two | High | Red | The door sticks`),
        );
      const { saved } = await newDeck(CRACKED, wide("Six kilns"), RAKU, wide("Six more"), wide("And six"));
      expect(saved.split("\n").filter((l) => HEAD.test(l))).toEqual([]);
    });
  });
});

describe("a table of figures", () => {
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
  });
});

describe("a slide its save emptied", () => {
  const OVENS = [
    "Ovens heat by six each weekday morning",
    "The rye starter is fed before the doors open",
    "Trays go back on the left rack once they cool",
    "Flour sacks stand on racks, never on the floor",
    "The night baker logs each oven's last firing",
    "Spare caps hang on the hooks by the sink",
    "Bread for the market van waits by the side door",
    "Leftover loaves are sliced for crumbs at closing",
  ];

  /** A deck of a cover and two slides of OVENS, saved and closed, then opened again: the version a session opens. */
  async function bakeryDeck(): Promise<string> {
    const file = written("Bakery.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    ["Oven rota", "Shop rules"].forEach((title, i) =>
      writeFileSync(
        join(`${file}.ao`, `slides/01${"ab"[i] ?? ""}.md`),
        [
          '# slide · layout "Title and Content"',
          `title: ${title}`,
          "content:",
          ...OVENS.map((t) => `  ${t}`),
          "",
        ].join("\n"),
      ),
    );
    expect((await ao("save", file)).exit).toBe(0);
    expect((await ao("close", file)).exit).toBe(0);
    expect((await ao("open", file)).exit).toBe(0);
    return file;
  }

  /** Slide n's file with each bullet line of OVENS that `keep` refuses removed. */
  function cut(file: string, n: number, keep: (line: string) => boolean): void {
    const path = slidePath(file, n);
    const lines = readFileSync(path, "utf8").split("\n");
    writeFileSync(path, lines.filter((l) => !OVENS.some((t) => l.endsWith(t)) || keep(l)).join("\n"));
  }

  describe("a slide this session's removals left mostly empty", () => {
    it("is named by ao look, with how full it is now and was, and asked to be filled; a slide still full is not", async () => {
      const file = await bakeryDeck();
      // Slide 2 keeps one bullet of eight; slide 3 keeps every bullet, one cut to fewer words.
      cut(file, 2, (l) => l.endsWith(OVENS[0] ?? ""));
      const path = slidePath(file, 3);
      writeFileSync(
        path,
        readFileSync(path, "utf8").replace(
          "The rye starter is fed before the doors open",
          "The rye starter is fed",
        ),
      );
      expect((await ao("save", file)).exit).toBe(0);
      const look = await runAo(["look", file], drawing([["1"], ["2"], ["3"]]));
      const said = look.text.split("\n").filter((l) => l.includes("this session's removals"));
      expect(said).toHaveLength(1);
      const m = /^- slide 2: .* (\d+)% full \((\d+)% when the deck was opened\): (.*)$/u.exec(
        said[0] ?? "",
      );
      expect(Number(m?.[1] ?? 100)).toBeLessThan(100 / 3);
      expect(Number(m?.[2] ?? 0)).toBeGreaterThanOrEqual(100 / 3);
      expect(m?.[3]).toMatch(/fill it from the request, or ask the user/u);
    });
  });
});

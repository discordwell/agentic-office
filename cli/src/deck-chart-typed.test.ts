// A chart's values are read as people type them: in a list however it is parted, as percentages or money, and of two
// lines that say the same thing the last.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  axisFormat,
  cacheFormats,
  chartXmlOf,
  labelFormats,
  withChartXml,
} from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("lists however they are parted", () => {
  const slide = (categories: string, values: string, ...more: string[]): string =>
    [
      '# slide · layout "Title and Content"',
      "title: Oars sold",
      "content: chart column",
      `  categories: ${categories}`,
      `  series "Oars": ${values}`,
      ...more,
      "  alt: Oars sold",
    ].join("\n");

  /** The chart's categories and first series' values as its part holds them, null for a point with none. */
  function held(file: string): { names: string[]; values: (number | null)[] } {
    const xml = chartXmlOf(file);
    const points = (tag: string): (string | null)[] => {
      const one = new RegExp(`<c:${tag}>(.*?)</c:${tag}>`, "su").exec(xml)?.[1] ?? "";
      const out = Array<string | null>(Number(/<c:ptCount val="(\d+)"/u.exec(one)?.[1] ?? 0)).fill(null);
      for (const m of one.matchAll(/<c:pt idx="(\d+)"[^>]*><c:v>([^<]*)/gu)) out[Number(m[1])] = m[2] ?? "";
      return out;
    };
    return {
      names: points("cat").map((x) => x ?? ""),
      values: points("val").map((x) => (x === null ? null : Number(x))),
    };
  }

  /** A chart of three values on slide 2, its categories and values typed over, then a save. */
  async function typedOver(categories: string, values: string, was = ["Hornbeam · Hazel · Medlar", "11 · 12 · 13"]) {
    const { file } = await newDeck(slide(was[0] ?? "", was[1] ?? ""));
    if (categories !== was[0]) edit(file, 2, /^ {2}categories: /u, () => `  categories: ${categories}`);
    edit(file, 2, /^ {2}series /u, () => `  series "Oars": ${values}`);
    return { file, save: await ao("save", file) };
  }

  const MONTHS = ["May", "June", "July"];

  const TYPED: readonly (readonly [how: string, categories: string, values: string, names: string[], held: (number | null)[]])[] = [
    ["commas", "May, June, July", "40, 55, 62", MONTHS, [40, 55, 62]],
    ["semicolons", "Leith, dock; Goole, quay", "1,200; 1,350", ["Leith, dock", "Goole, quay"], [1200, 1350]],
    ["a value left out", "May, June, July", "40, , 62", MONTHS, [40, null, 62]],
  ];

  describe("a chart's lists typed with", () => {
    it.each(TYPED)("%s are a new chart's", async (_, categories, values, names, numbers) => {
      const { file, saved } = await newDeck(slide(categories, values));
      expect(saved).not.toContain("ot written");
      expect(held(file)).toEqual({ names, values: numbers });
    });
  });

  const NOT: readonly (readonly [how: string, values: string, said: string[]])[] = [
    ["a list of another length than its two readings", "1,200, 1,350", ["2 (1,200 · 1,350)", "4 (1 · 200 · 1 · 350)", "3 categories"]],
    ["a group of two digits", "12,34 · 5 · 6", ['"12,34" is not a number']],
  ];

  describe("a chart's values that are", () => {
    it.each(NOT)("%s are not written, and are named with what to write", async (_, values, said) => {
      const now = await typedOver("Hornbeam · Hazel · Medlar", values);
      expect(now.save.exit).toBe(1);
      expect(held(now.file)).toEqual({ names: ["Hornbeam", "Hazel", "Medlar"], values: [11, 12, 13] });
      const { saved } = await newDeck(slide("Hornbeam · Hazel · Medlar", values));
      for (const x of said) {
        expect(now.save.text).toContain(x);
        expect(saved).toContain(x);
      }
    });

    it("one number or two, by the chart's one category or its name's two parts, are asked about", async () => {
      const { file, save } = await typedOver("Goole, quay", "120,180", ["Goole, quay", "1200"]);
      expect(save.exit).toBe(1);
      expect(save.text).toContain("1 (120,180) or 2 (120 · 180) values");
      expect(held(file).values).toEqual([1200]);
    });

    it("percentages with a bare number among them are not written on a new chart", async () => {
      const { saved } = await newDeck(slide("May, June, July", "40%, 55, 0"));
      expect(saved).toContain('"55" has no % and "40%" has one');
      expect((await newDeck(slide("May, June, July", "40%, 0, 5%"))).saved).not.toContain("ot written");
    });
  });

  it("reads a value axis's end with a comma for its decimal as no number", async () => {
    const { file } = await newDeck(slide("Hornbeam · Hazel · Medlar", "11 · 12 · 13", "  value axis: 0 to auto"));
    edit(file, 2, /^ {2}value axis: /u, () => "  value axis: 0 to 12,5");
    const save = await ao("save", file);
    expect(save.exit).toBe(1);
    expect(chartXmlOf(file)).not.toContain('<c:max val="125"/>');
  });
});

describe("a new chart's values as they were typed", () => {
  /** A new deck with a slide of one chart of these series and other lines: its chart's lines, and the save's answer. */
  async function charted(series: Readonly<Record<string, string>>, ...more: readonly string[]) {
    const file = written("Jars.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const lines = Object.entries(series).map(([name, values]) => `  series "${name}": ${values}`);
    const chart = ["chart column · x 0.90 y 1.90 w 7.00 h 4.20", "  title: Jars", "  categories: Q1 | Q2 | Q3", ...lines, ...more.map((l) => `  ${l}`)];
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), ['# slide · layout "Title Only"', "title: Jars", ...chart, ""].join("\n"));
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    return { file, said: said(text), drawn: drawn(file) };
  }

  const drawn = (file: string): string[] =>
    [...readFileSync(slidePath(file, 2), "utf8").matchAll(/^ {2}series "[^"]*": (.*?) · colour .*$/gmu)].map((m) => m[1] ?? "");

  /** What a save says is drawn otherwise than written, each without its file and anchor. */
  const said = (text: string): string[] =>
    [...text.matchAll(/^- slides\/\S+ \{[a-z0-9]+\} (series "[^"]*": written as .*)$/gmu)].map((m) => m[1] ?? "");

  describe("a new chart whose lines name no number format", () => {
    it.each([
      ["40% | 35% | 25%", "40% · 35% · 25%"],
      ["40 € | 35 € | 25 €", "40 € · 35 € · 25 €"],
      ["12.345 | 18 | 9", "12.345 · 18.000 · 9.000"],
      ["12 | 18.5 | 9", "12.0 · 18.5 · 9.0"],
    ])("draws %s as %s, and has nothing to say of it", async (typed, shown) => {
      const x = await charted({ Plum: typed });
      expect({ drawn: x.drawn, said: x.said }).toEqual({ drawn: [shown], said: [] });
    });
  });

  describe("the page draws series typed in different signs as their lines do", () => {
    it("with the axis of money in money beside rates on a second axis", async () => {
      const { file } = await charted({ Take: "$1,200 | $950 | $1,400", Share: "40.5% | 35.0% | 24.5% · as line · on second axis" });
      expect(axisFormat(chartXmlOf(file))).toBe("$#,##0|0");
    });

    it("with the labels a line asks for, which follow their values' own format", async () => {
      const { file } = await charted({ Jars: "12 | 14 | 11", Take: "$40 | $35 | $25" }, 'axes "Quarter" / "Jars"', "data labels");
      const xml = chartXmlOf(file);
      expect({ labels: labelFormats(xml), values: cacheFormats(xml) }).toEqual({ labels: ["none", "none"], values: ["#,##0", "$#,##0"] });
    });
  });

  describe("a new chart whose lines name its number format", () => {
    it("is told that bare figures are drawn a hundredfold in a % format, with how to write them", async () => {
      const x = await charted({ Plum: "40 | 35 | 25" }, "number format: 0%");
      expect(x.said).toHaveLength(1);
      expect(x.said[0]).toMatch(/written as 40 · 35 · 25, drawn as 4000% · 3500% · 2500% in .*; in a % format a value is written with its %, as `40%`$/u);
    });
  });
});

describe("a line typed twice", () => {
  const read = (line: number, key: string, by: number): string =>
    `line ${line}: a chart has one \`${key}\` line, and line ${by} is another: that one is read, this one is not written`;

  it("names each line of a chart that a second one takes the place of", async () => {
    const file = written("Oars.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const lines = [
      '# slide · layout "Title and Content"',
      "title: Oars by month",
      "content: chart column",
      "  categories: May · June",
      '  series "Oars": 1200 · 1450',
      "  number format: #,##0",
      "  number format: 0.0",
      "  legend: none",
      "  legend: bottom",
      "  value axis: 0 to auto",
      "  value axis: 0 to auto",
    ];
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
    const made = await ao("save", file);
    expect(made.exit).toBe(0);
    expect(made.text).toContain(`- slides/01a.md ${read(6, "number format:", 7)}\n- slides/01a.md ${read(8, "legend:", 9)}\n`);
    // Two that say the same leave nothing out.
    expect(made.text).not.toContain("one `value axis:` line");
    const path = slidePath(file, 2);
    expect(readFileSync(path, "utf8")).toMatch(/^ {2}number format: 0\.0$/mu);
    edit(file, 2, /^ *number format:/u, (l) => `${l}\n  number format: 0.00`);
    const n = readFileSync(path, "utf8").split("\n").findIndex((l) => l.includes("number format:")) + 1;
    const changed = await ao("save", file);
    expect(changed.exit).toBe(0);
    expect(changed.text).toContain(read(n, "number format:", n + 1));
    expect(readFileSync(path, "utf8").match(/number format: .*/gu)).toEqual(["number format: 0.00"]);
  });

  it.each([
    ["above", (empty: string, typed: string) => `${typed}\n${empty}`],
    ["below", (empty: string, typed: string) => `${empty}\n${typed}`],
  ])("reads a title and an alt text typed %s the empty line that the folder shows of each", async (_, both) => {
    const file = written("Oars.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const head = '# slide · layout "Title and Content"';
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${[head, "title: Oars by month", "content: chart column", "  categories: May · June", '  series "Oars": 12 · 14'].join("\n")}\n`);
    writeFileSync(join(`${file}.ao`, "slides", "01b.md"), `${[head, "title: Oars by maker", "content: table", "  | Maker | Oars |", "  | Reed | 12 |"].join("\n")}\n`);
    expect((await ao("save", file)).exit).toBe(0);
    edit(file, 2, /^ {2}title: *$/u, (l) => both(l, "  title: Oars sold"));
    edit(file, 3, /^ {2}alt: *$/u, (l) => both(l, "  alt: Oars by who makes them"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/^Saved Oars\.pptx: 2 changes written/u);
    expect(s.text).not.toContain("is another");
    expect(readFileSync(slidePath(file, 2), "utf8").match(/^ {2}title:.*$/gmu)).toEqual(["  title: Oars sold"]);
    expect(readFileSync(slidePath(file, 3), "utf8").match(/^ {2}alt:.*$/gmu)).toEqual(["  alt: Oars by who makes them"]);
  });
});

describe("percentages typed in a % format", () => {
  /** briefing.12's chart, of series "Revenue" and "Cost", is on slide 6 (the generator's cycle). */
  const CHART = 6;

  const SERIES = /^ {2}series "Revenue": (.+?)((?: · colour [^·]*)?)$/mu;

  const FORMAT = /^ {2}number format: .*$/mu;

  const PERCENTS = "40% · 41% · 42% · 43%";

  /** The first series' cached values. */
  const revenue = (xml: string): number[] => {
    const ser = /<c:ser>.*?<\/c:ser>/su.exec(xml)?.[0] ?? "";
    const val = /<c:val>.*?<\/c:val>/su.exec(ser)?.[0] ?? "";
    return [...val.matchAll(/<c:v>([^<]*)<\/c:v>/gu)].map((m) => Number(m[1]));
  };

  /** briefing.12 with its chart's caches in `cache` (null: General), Revenue and the code set in one save. */
  async function savedWith(
    cache: string | null,
    values: string,
    code: string,
  ): Promise<{ exit: number; text: string; file: string }> {
    const bytes = generatedDeck("briefing.12");
    const own = `<c:formatCode>${cache ?? "General"}</c:formatCode>`;
    const file = written(
      "Deck.pptx",
      cache === null
        ? bytes
        : withChartXml(bytes, (x) => x.replaceAll("<c:formatCode>General</c:formatCode>", own)),
    );
    await ao("open", file);
    const line = `  number format: ${code}`;
    edit(file, CHART, SERIES, (l) =>
      l.replace(SERIES, (_, _v, colour: string) => `  series "Revenue": ${values}${colour}`),
    );
    // The chart's line where it shows one, else a new one under its last series.
    if (FORMAT.test(readFileSync(slidePath(file, CHART), "utf8")))
      edit(file, CHART, FORMAT, () => line);
    else edit(file, CHART, /^ {2}series "Cost": /u, (l) => `${l}\n${line}`);
    const save = await ao("save", file);
    return { exit: save.exit, text: save.text, file };
  }

  describe("a chart's values written with % in the save that sets a percent code", () => {
    it.each([
      ["General", null],
    ] as const)("are hundredths, drawn as written, on a chart in %s", async (_, cache) => {
      const { exit, file } = await savedWith(cache, PERCENTS, "0%");
      const text = readFileSync(slidePath(file, CHART), "utf8");
      const xml = chartXmlOf(file);
      expect({
        exit,
        caches: [...new Set(cacheFormats(xml))],
        revenue: revenue(xml),
        drawn: SERIES.exec(text)?.[1],
      }).toEqual({
        exit: 0,
        caches: ["0%"],
        revenue: [0.4, 0.41, 0.42, 0.43],
        drawn: PERCENTS,
      });
    });
  });

  describe("a chart's values read back after the save that sets its code", () => {
    it("names a series whose values were written with a % the code does not draw", async () => {
      const { text } = await savedWith(null, PERCENTS, "0");
      const said = text.split("\n").find((l) => l.includes('series "Revenue": written as')) ?? "";
      expect(said).toContain("drawn as 40 · 41 · 42 · 43");
      expect(said).toContain("number format 0");
    });
  });
});

// A slide's chart with more points than its lines show: they show the first and name a file of all, charts/<anchor>.md,
// a row for each category and a column for each series, and a save writes what changed there, on the lines, or in both
// places never. A chart over dates keeps them as dates when one is added.
import { existsSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const days = [...Array(40).keys()].map((i) => `Day ${i + 1}`);
const north = days.map((_, i) => 20 + (i % 9));
const south = days.map((_, i) => 50 + (i % 7));

/** A new deck whose second slide's chart has these series over these categories, its folder open. */
async function deck(series: Readonly<Record<string, readonly number[]>>, cats: readonly string[] = days): Promise<string> {
  const file = written("Fulmars.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = Object.entries(series).map(([name, v]) => `  series "${name}": ${v.join(" · ")}`);
  const slide = ['# slide · layout "Title and Content"', "title: Fulmars a day", "content: chart line", `  categories: ${cats.join(" · ")}`, ...lines, ""];
  writeFileSync(join(`${file}.ao`, "slides/02a.md"), slide.join("\n"));
  await save(file);
  return file;
}

async function save(file: string, exit = 0): Promise<string> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(exit);
  return s.text;
}

/** The chart's file of points. */
function rowsAt(file: string): string {
  const dir = join(`${file}.ao`, "charts");
  const [name, ...more] = existsSync(dir) ? readdirSync(dir) : [];
  expect(more).toEqual([]);
  return join(dir, name ?? "none.md");
}
const rowEdit = (file: string, from: RegExp, to: string): void => {
  const text = readFileSync(rowsAt(file), "utf8");
  expect(text).toMatch(from);
  writeFileSync(rowsAt(file), text.replace(from, to));
};

const pointsIn = (xml: string): string[] => [...xml.matchAll(/<c:v>([^<]*)<\/c:v>/gu)].map((m) => m[1] ?? "");
/** The categories of the chart's first series, and each series' values by its name, from the chart part. */
function drawn(file: string): { cats: string[]; series: Record<string, number[]> } {
  const sers = [...chartXmlOf(file).matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map((m) => m[0]);
  const part = (s: string, k: string): string => new RegExp(`<c:${k}>.*?</c:${k}>`, "su").exec(s)?.[0] ?? "";
  return {
    cats: pointsIn(part(sers[0] ?? "", "cat")),
    series: Object.fromEntries(sers.map((s) => [pointsIn(part(s, "tx"))[0] ?? "", pointsIn(part(s, "val")).map(Number)])),
  };
}
const but = (v: readonly number[], at: number, n: number): number[] => v.map((x, i) => (i === at ? n : x));

describe("a slide's chart of forty points", () => {
  it("says on its lines where all of them stand, a row each", async () => {
    const file = await deck({ North: north, South: south });
    const at = rowsAt(file);
    const lines = readFileSync(slidePath(file, 2), "utf8");
    expect(lines).toContain(`Day 12 · and 28 more categories: a row each in ${at.slice(`${file}.ao/`.length)}\n`);
    const rows = readFileSync(at, "utf8").trimEnd().split("\n").slice(1);
    expect(rows[0]).toBe("|  | North | South |");
    expect(rows.slice(1)).toEqual(days.map((d, i) => `| ${d} | ${north[i]} | ${south[i]} |`));
  });

  it("takes a value changed there, and names its category", async () => {
    const file = await deck({ North: north, South: south });
    rowEdit(file, /^\| Day 31 \| \d+ \|/mu, "| Day 31 | 77 |");
    const text = await save(file);
    expect(text).toContain(`series "North": Day 31 ${north[30]} → 77`);
    expect(text).not.toContain('series "South"');
    expect(drawn(file)).toEqual({ cats: days, series: { North: but(north, 30, 77), South: south } });
  });

  it("takes a row added, one taken out and one renamed", async () => {
    const file = await deck({ North: north, South: south });
    rowEdit(file, /^\| Day 5 \|.*\n/mu, "");
    rowEdit(file, /^\| Day 40 (\|.*)$/mu, "| Last day $1\n| Day 41 | 7 | 8 |");
    await save(file);
    const left = <T>(xs: readonly T[], end: readonly T[]): T[] => [...xs.slice(0, 4), ...xs.slice(5), ...end];
    expect(drawn(file)).toEqual({
      cats: [...left(days, []).slice(0, -1), "Last day", "Day 41"],
      series: { North: left(north, [7]), South: left(south, [8]) },
    });
  });

  it("takes a column added, one renamed and one taken out", async () => {
    const file = await deck({ North: north, South: south });
    const text = readFileSync(rowsAt(file), "utf8").trimEnd().split("\n");
    const rows = text.slice(2).map((l, i) => l.replace(/\| \d+ \|$/u, `| ${i} |`));
    writeFileSync(rowsAt(file), [text[0], "| Day | Upper | East |", ...rows, ""].join("\n"));
    await save(file);
    expect(drawn(file).series).toEqual({ Upper: north, East: days.map((_, i) => i) });
  });

  it("takes what its lines change of the points they show, the rest as they were", async () => {
    const file = await deck({ North: north, South: south });
    edit(file, 2, /^ {2}categories: /u, (l) => l.replace("Day 2 ·", "Monday ·"));
    edit(file, 2, /^ {2}series "North": /u, (l) => l.replace(/: \d+ ·/u, ": 91 ·"));
    await save(file);
    expect(drawn(file)).toEqual({ cats: days.map((d) => (d === "Day 2" ? "Monday" : d)), series: { North: but(north, 0, 91), South: south } });
  });

  it("takes shorter lists typed whole on its lines", async () => {
    const file = await deck({ North: north, South: south });
    edit(file, 2, /^ {2}categories: /u, () => "  categories: Spring · Summer");
    edit(file, 2, /^ {2}series "North": /u, () => '  series "North": 4 · 5');
    edit(file, 2, /^ {2}series "South": /u, () => '  series "South": 6 · 7');
    await save(file);
    expect(drawn(file)).toEqual({ cats: ["Spring", "Summer"], series: { North: [4, 5], South: [6, 7] } });
  });

  it("writes nothing of points changed on its lines and there too, and keeps both", async () => {
    const file = await deck({ North: north, South: south });
    edit(file, 2, /^ {2}series "North": /u, (l) => l.replace(/: \d+ ·/u, ": 91 ·"));
    rowEdit(file, /^\| Day 31 \| \d+ \|/mu, "| Day 31 | 77 |");
    const text = await save(file, 1);
    expect(text).toMatch(/charts\/\w+\.md line 33: not written: .*slides\/02-\w+\.md/u);
    expect(drawn(file).series).toEqual({ North: north, South: south });
    expect(readFileSync(rowsAt(file), "utf8")).toContain("| Day 31 | 77 |");
    expect(readFileSync(slidePath(file, 2), "utf8")).toContain('series "North": 91 ·');
  });

  it.each([
    ["a row with a value too few", "| Day 31 | 77 |", /line 33: not written: this row holds 1 value and the chart has 2 series/u],
    ["a value that is no number", "| Day 31 | many | 8 |", /line 33: not written: "many" is not a number/u],
  ])("names %s, and keeps it", async (_, row, why) => {
    const file = await deck({ North: north, South: south });
    rowEdit(file, /^\| Day 31 \|.*$/mu, row);
    expect(await save(file, 1)).toMatch(why);
    expect(drawn(file).series.North).toEqual(north);
    expect(readFileSync(rowsAt(file), "utf8")).toContain(row);
  });

  it("copied with its slide, has a file of its own there", async () => {
    const file = await deck({ North: north });
    writeFileSync(join(`${file}.ao`, "slides/02b.md"), readFileSync(slidePath(file, 2)));
    await save(file);
    expect(readdirSync(join(`${file}.ao`, "charts"))).toHaveLength(2);
  });
});

it("a chart of ten series says where the last two stand, and they are changed there", async () => {
  const names = [..."ABCDEFGHIJ"].map((c) => `Ledge ${c}`);
  const file = await deck(Object.fromEntries(names.map((n, i) => [n, [i + 1, i + 2]])), ["May", "June"]);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain("  and 2 more series: a column each in charts/");
  rowEdit(file, /\| 11 \|$/mu, "| 70 |");
  await save(file);
  expect(drawn(file).series["Ledge J"]).toEqual([10, 70]);
  expect(Object.keys(drawn(file).series)).toEqual(names);
});

it("a short chart has no such file", async () => {
  const file = await deck({ North: [1, 2] }, ["May", "June"]);
  expect(existsSync(join(`${file}.ao`, "charts"))).toBe(false);
});

describe("a slide's chart over dates", () => {
  const serials = [46_143, 46_174, 46_204];
  /** The chart's three categories made days on an axis of days, drawn in `code`. */
  async function dated(code: string, series: Readonly<Record<string, readonly number[]>> = { North: [4, 5, 6] }): Promise<string> {
    const file = await deck(series, ["May", "June", "July"]);
    await ao("close", file);
    const pts = serials.map((n, i) => `<c:pt idx="${i}"><c:v>${n}</c:v></c:pt>`).join("");
    const made = withChartXml(new Uint8Array(readFileSync(file)), (xml) =>
      xml
        .replace(/<c:cat><c:strRef>(<c:f>[^<]*<\/c:f>).*?<\/c:cat>/gsu, `<c:cat><c:numRef>$1<c:numCache><c:formatCode>${code}</c:formatCode><c:ptCount val="3"/>${pts}</c:numCache></c:numRef></c:cat>`)
        .replace(/<c:lblAlgn[^>]*\/>|<c:noMultiLvlLbl[^>]*\/>/gu, "")
        .replace(/(<\/?c:)catAx>/gu, "$1dateAx>"),
    );
    writeFileSync(file, made);
    await ao("open", file);
    return file;
  }
  const cat = (file: string): string => /<c:cat>.*?<\/c:cat>/su.exec(chartXmlOf(file))?.[0] ?? "";

  it.each([
    ["yyyy-mm-dd", "2026-05-01 · 2026-06-01 · 2026-07-01", "2026-09-15", 46_280],
    ["mmm yyyy", "May 2026 · Jun 2026 · Jul 2026", "Sep 2026", 46_266],
    ["mmm", "May · Jun · Jul", "Aug", 46_235],
  ])("in %s keeps them, one added among them", async (code, shown, more, serial) => {
    const file = await dated(code);
    edit(file, 2, /^ {2}categories: /u, (l) => {
      expect(l).toBe(`  categories: ${shown}`);
      return `${l} · ${more}`;
    });
    edit(file, 2, /^ {2}series "North": /u, (l) => l.replace("6", "6 · 7"));
    await save(file);
    expect(cat(file)).toMatch(/^<c:cat><c:numRef>/u);
    expect(cat(file)).toContain(`<c:formatCode>${code}</c:formatCode>`);
    expect(drawn(file)).toEqual({ cats: [...serials, serial].map(String), series: { North: [4, 5, 6, 7] } });
    expect(chartXmlOf(file)).toContain("<c:dateAx>");
  });

  it("keeps them where its series are led on by a year", async () => {
    const file = await dated("yyyy-mm-dd", { "Year 7": [4, 5, 6], "Year 8": [7, 8, 9] });
    edit(file, 2, /^ {2}categories: /u, (l) => l.replace("2026-07-01", "2026-08-01"));
    edit(file, 2, /^ {2}series "Year 8": /u, () => '  series "Year 9": 1 · 2 · 3');
    edit(file, 2, /^ {2}series "Year 7": /u, () => '  series "Year 8": 7 · 8 · 9');
    await save(file);
    expect(drawn(file)).toEqual({ cats: ["46143", "46174", "46235"], series: { "Year 8": [7, 8, 9], "Year 9": [1, 2, 3] } });
    expect(cat(file)).toMatch(/^<c:cat><c:numRef>/u);
    expect(chartXmlOf(file)).toContain("<c:dateAx>");
  });

  it("whose names are words now has an axis of names", async () => {
    const file = await dated("yyyy-mm-dd");
    edit(file, 2, /^ {2}categories: /u, () => "  categories: Spring · Summer · Autumn");
    await save(file);
    expect(cat(file)).toMatch(/^<c:cat><c:strRef>/u);
    expect(chartXmlOf(file)).toMatch(/<c:catAx>.*<c:auto val="0"\/>.*<\/c:catAx>/su);
    expect(chartXmlOf(file)).not.toContain("dateAx");
  });
});

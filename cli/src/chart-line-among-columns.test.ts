// A series drawn as a line among a chart's columns, on their axis or on an axis of its own at the right, asked for in
// the same words in a workbook's charts.md and on a slide: `as line`, `on second axis`. A new chart is made so, a
// standing one changed so and back, the chart another program combined is changed as any other, and its line says what
// it draws. What no chart draws is refused with what to write, and no word of a series is taken for part of its name.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { bookFile } from "./testing/books.ts";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** What the chart draws: each plot's kind, "right" where it stands on the axis there, and its series' names. */
function plots(file: string): string[] {
  const xml = chartXmlOf(file);
  const right = [...xml.matchAll(/<c:valAx>.*?<\/c:valAx>/gsu)]
    .filter(([a]) => a.includes('<c:axPos val="r"/>') && a.includes('<c:crosses val="max"/>'))
    .map(([a]) => /<c:axId val="(\d+)"/u.exec(a)?.[1] ?? "");
  return [...xml.matchAll(/<c:(bar|line|area)Chart>.*?<\/c:\1Chart>/gsu)].map(([p, kind]) => {
    const names = [...p.matchAll(/<c:tx>.*?<c:v>([^<]*)<\/c:v>/gsu)].map((m) => m[1]);
    const on = right.some((id) => p.includes(`<c:axId val="${id}"/>`)) ? " right" : "";
    return `${kind ?? ""}${on}: ${names.join(", ")}`;
  });
}
/** The value axes' number formats, the first axis's first. */
const axisCodes = (file: string): string[] =>
  [...chartXmlOf(file).matchAll(/<c:valAx>.*?<c:numFmt formatCode="([^"]*)".*?<\/c:valAx>/gsu)].map((m) => m[1] ?? "");

/** Saves and answers the receipt; the folder of a file changed is read anew. */
async function save(file: string, exit = 0): Promise<string> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(exit);
  return s.text;
}

// Peat cut, its cost and the share kept dry, by month.
const ROWS = [
  ["Apr", 410, 260, 0.31],
  ["May", 480, 300, 0.36],
  ["Jun", 530, 340, 0.42],
  ["Jul", 495, 310, 0.39],
] as const;

/** Sheet "Peat" with the rows in A2:D5 under their heads, its folder open with these lines in charts.md. */
async function book(...lines: readonly string[]): Promise<string> {
  const s = new XSheet("Peat");
  s.line(1, 1, [{ v: "Month" }, { v: "Cut" }, { v: "Cost" }, { v: "Dry" }]);
  ROWS.forEach((r, k) => s.line(k + 2, 1, [{ v: r[0] }, { v: r[1] }, { v: r[2] }, { v: r[3], s: { numFmt: "0%" } }]));
  const file = bookFile("Peat.xlsx", [s]);
  await ao("open", file);
  writeFileSync(charts(file), `## Peat\n${lines.join("\n")}\n`);
  return file;
}
const charts = (file: string): string => join(`${file}.ao`, "charts.md");
const chartsText = (file: string): string => readFileSync(charts(file), "utf8");
const resaid = async (file: string, from: string, to: string): Promise<string> => {
  const text = chartsText(file);
  expect(text).toContain(from);
  writeFileSync(charts(file), text.replace(from, to));
  return save(file);
};
const HEAD = 'chart: column "Peat" · at F2:M18 · categories A2:A5 · series B2:B5 named B1 · series C2:C5 named C1';

/** A new deck whose second slide holds a chart of this kind over the months with these lines, not yet saved. */
async function deck(kind: string, ...lines: readonly string[]): Promise<string> {
  const file = written("Peat.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = ['# slide · layout "Title and Content"', "title: Peat by month", `content: chart ${kind}`, "  categories: Apr · May · Jun · Jul", ...lines.map((l) => `  ${l}`), ""];
  writeFileSync(join(`${file}.ao`, "slides/02a.md"), slide.join("\n"));
  return file;
}
const CUT = 'series "Cut": 410 · 480 · 530 · 495';
const COST = 'series "Cost": 260 · 300 · 340 · 310';
const DRY = "31% · 36% · 42% · 39%";
const slideText = (file: string): string => readFileSync(slidePath(file, 2), "utf8");

const COMBINED = ["bar: Cut, Cost", "line right: Dry"];

describe("a new workbook chart with a line among its columns", () => {
  it.each([
    ["after commas", "series D2:D5 named D1, as line, on second axis"],
    ["without commas", "series D2:D5 named D1 as line on second axis"],
    ["as parts of their own", "series D2:D5 named D1 · as line · on second axis"],
    ["in other words", "series D2:D5 named D1, as a line on the secondary axis"],
    ["after a name in quotes", 'series D2:D5 named "Dry" as line, on second axis'],
  ])("draws the line on an axis of its own, asked %s", async (_, series) => {
    const file = await book(`${HEAD} · ${series} · axes "Month" / "Tonnes" / "Kept dry"`);
    await save(file);
    expect(plots(file)).toEqual(COMBINED);
    expect(axisCodes(file)).toEqual(["General", "0%"]);
    expect(chartsText(file)).toMatch(/named (?:Peat!D1|"Dry"), as line, on second axis · axes "Month" \/ "Tonnes" \/ "Kept dry"/u);
  });

  it("draws the line on the columns' axis, where no other is asked for", async () => {
    const file = await book(`${HEAD}, as line`);
    await save(file);
    expect(plots(file)).toEqual(["bar: Cut", "line: Cost"]);
    expect(axisCodes(file)).toHaveLength(1);
    expect(chartsText(file)).toContain("named Peat!C1, as line");
  });

  it("draws a line over a stack of columns", async () => {
    const file = await book(`${HEAD} · series D2:D5 named D1, as line, on second axis · stacked`);
    await save(file);
    expect(plots(file)).toEqual(COMBINED);
    expect(chartXmlOf(file)).toMatch(/<c:barChart>.*?<c:grouping val="stacked"\/>/su);
    expect(chartsText(file)).toContain("stacked");
  });
});

describe("a new slide chart with a line among its columns", () => {
  it.each([
    ["after the values", `series "Dry": ${DRY} · as line · on second axis`],
    ["after the values and commas", `series "Dry": ${DRY}, as line, on second axis`],
    ["before them", `series "Dry" as line, on second axis: ${DRY}`],
  ])("draws the line on an axis of its own, asked %s", async (_, series) => {
    const file = await deck("column", CUT, COST, series);
    await save(file);
    expect(plots(file)).toEqual(COMBINED);
    expect(axisCodes(file)).toEqual(["#,##0", "0%"]);
    expect(slideText(file)).toMatch(/chart, clustered column and line, 3 series/u);
    expect(slideText(file)).toMatch(/series "Dry": 31% · 36% · 42% · 39% · as line · on second axis/u);
    expect(slideText(file)).toContain("alt: Column and line chart");
  });
});

describe("a standing chart", () => {
  it("takes a line in a workbook, and gives it back", async () => {
    const file = await book(HEAD);
    await save(file);
    await resaid(file, "named Peat!C1", "named Peat!C1 · series D2:D5 named D1, as line, on second axis");
    expect(plots(file)).toEqual(COMBINED);
    await resaid(file, ", as line, on second axis", "");
    expect(plots(file)).toEqual(["bar: Cut, Cost, Dry"]);
    expect(axisCodes(file)).toHaveLength(1);
  });

  it("takes a line on a slide, and gives it back", async () => {
    const file = await deck("column", CUT, COST);
    await save(file);
    edit(file, 2, /series "Cost"/u, (l) => `${l}\n  series "Dry": ${DRY} · as line · on second axis`);
    expect(await save(file)).toContain('series "Dry" drawn as a line on a second value axis');
    expect(plots(file)).toEqual(COMBINED);
    edit(file, 2, /series "Dry"/u, (l) => l.replace(" · as line · on second axis", ""));
    await save(file);
    expect(plots(file)).toEqual(["bar: Cut, Cost, Dry"]);
  });

  it("has the points of its line changed on a slide, each in its place", async () => {
    const file = await deck("column", CUT, COST, `series "Dry": ${DRY} · as line · on second axis`);
    await save(file);
    edit(file, 2, /series "Dry"/u, (l) => l.replace("42%", "47%"));
    edit(file, 2, /series "Cost"/u, (l) => l.replace("260", "275"));
    await save(file);
    expect(plots(file)).toEqual(COMBINED);
    const values = [...chartXmlOf(file).matchAll(/<c:val>.*?<\/c:val>/gsu)].map(([v]) => [...v.matchAll(/<c:v>([^<]*)/gu)].map((m) => Number(m[1])));
    expect(values).toEqual([[410, 480, 530, 495], [275, 300, 340, 310], [0.31, 0.36, 0.47, 0.39]]);
  });

  it("keeps its columns whole when one is drawn as an area behind them", async () => {
    const file = await book(HEAD);
    await save(file);
    writeFileSync(file, withChartXml(readFileSync(file), (xml) => xml.replace(/<c:crossBetween[^>]*>/u, "")));
    await ao("close", file);
    await ao("open", file);
    await resaid(file, "named Peat!C1", "named Peat!C1, as area");
    expect(plots(file)).toEqual(["area: Cost", "bar: Cut"]);
    expect(chartXmlOf(file)).toContain('<c:crossBetween val="between"/>');
  });
});

describe("what no chart draws", () => {
  it.each([
    ["words that ask nothing", `${HEAD} · series D2:D5 named D1, dashed`, '"dashed" asks nothing of a series'],
    ["a kind that names two", `${HEAD.replace("column", "combo")}`, "`series C2:C9 named C1, as line`"],
    ["every series on the second axis", 'chart: column "Peat" · at F2:M18 · categories A2:A5 · series B2:B5 named B1, on second axis', "leave `on second axis` off one"],
    ["columns in front of columns", `${HEAD}, on second axis`, "write it `as line, on second axis`"],
    ["a line along lying bars", `${HEAD.replace("column", "bar")}, as line`, "draw a `column` chart"],
  ])("is refused in a workbook with what to write: %s", async (_, line, said) => {
    const file = await book(line);
    const before = readFileSync(file);
    expect(await save(file, 1)).toContain(said);
    expect(readFileSync(file).equals(before)).toBe(true);
  });

  it.each([
    ["a kind that names two", "column + line", CUT, "`· as line · on second axis`"],
    ["columns in front of columns", "column", `${CUT} · on second axis`, "write it `as line, on second axis`"],
    ["a line along lying bars", "bar", `${CUT} · as line`, "draw a `column` chart"],
  ])("is refused on a slide with what to write: %s", async (_, kind, series, said) => {
    expect(await save(await deck(kind, COST, series), 1)).toContain(said);
  });
});

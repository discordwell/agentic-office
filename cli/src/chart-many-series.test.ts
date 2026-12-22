// More series than the theme has accents: each draws in a colour a person tells from every other's in the legend, as
// Excel's and PowerPoint's own do, which take the accents again darker or lighter; in a new chart and for series added
// to one that stands, in a workbook and on a slide, and for the slices of a pie.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { contrast } from "@agentic-office/service/core/checks";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { bookFile } from "./testing/books.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { coloursDrawn, nearest, withAccents } from "./testing/series-colours.ts";

afterEach(removeCopies);

/** Two themes' accents: in the second, the first accent looks like the fourth made darker. */
const THEMES: readonly (readonly [string, readonly string[]])[] = [
  ["six plain accents", ["4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646"]],
  ["an accent like another's shade", ["156082", "E97132", "196B24", "0F9ED5", "A02B93", "4EA72E"]],
  ["two accents of one colour", ["1F5C8A", "1F5C8A", "E08A2E", "7A5BA6", "C0504D", "6B7A89"]],
];
/** Two nearer than this look alike in a legend's small keys. */
const TOLD = 25;
const LETTERS = [..."BCDEFGHIJK"];

const row = (r: number): string => [`Week ${r - 1}`, ...LETTERS.map((_, k) => 10 * k + r)].join(" | ");
const HEADS = ["Week", ...LETTERS.map((c) => `Gauge ${c}`)];

/** A new workbook in these accents whose Sheet1 holds five weeks of ten counts, its folder open. */
async function dippers(accents: readonly string[]): Promise<string> {
  const file = written("Fulmars.xlsx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  await ao("close", file);
  withAccents(file, accents);
  await ao("open", file);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, `# Sheet1\n## A1:K6\n1 | ${HEADS.join(" | ")}\n${[2, 3, 4, 5, 6].map((r) => `${r} | ${row(r)}`).join("\n")}\n`);
  await save(file);
  return file;
}
const part = (c: string): string => `series ${c}2:${c}6 named ${c}1`;

async function save(file: string): Promise<void> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
}

describe.each(THEMES)("ten series in a theme with %s", (_, accents) => {
  it.each(["line", "column", "scatter", "area"])("are told apart in a workbook's new %s chart", async (kind) => {
    const file = await dippers(accents);
    const x = kind === "scatter" ? "B2:B6" : "A2:A6";
    writeFileSync(join(`${file}.ao`, "charts.md"), `## Sheet1\nchart: ${kind} "Tally" · at M2:V20 · categories ${x} · ${LETTERS.map(part).join(" · ")}\n`);
    await save(file);
    const colours = coloursDrawn(file);
    expect(colours).toHaveLength(10);
    expect(nearest(colours), colours.join(" ")).toBeGreaterThan(TOLD);
  });

  it("are told apart where four were added to a workbook's chart of six", async () => {
    const file = await dippers(accents);
    const path = join(`${file}.ao`, "charts.md");
    writeFileSync(path, `## Sheet1\nchart: line "Tally" · at M2:V20 · categories A2:A6 · ${LETTERS.slice(0, 6).map(part).join(" · ")}\n`);
    await save(file);
    const six = coloursDrawn(file);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^(chart 1: .* named Sheet1!G1)/mu, `$1 · ${LETTERS.slice(6).map(part).join(" · ")}`));
    await save(file);
    const colours = coloursDrawn(file);
    expect(colours).toHaveLength(10);
    expect(colours.slice(0, 6)).toEqual(six);
    expect(nearest(colours), colours.join(" ")).toBeGreaterThan(TOLD);
  });

  const series = (from: number, to: number): string[] =>
    LETTERS.slice(from, to).map((c, k) => `  series "Gauge ${c}": ${10 * (k + from) + 1} · ${10 * (k + from) + 4} · ${10 * (k + from) + 2}`);

  /** A deck in these accents whose second slide is a chart of `kind` with these series. */
  async function charted(kind: string, lines: readonly string[], cats = "May · June · July"): Promise<string> {
    const file = written("Fulmars.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    await ao("close", file);
    withAccents(file, accents);
    await ao("open", file);
    const slide = ['# slide · layout "Title and Content"', "title: Fulmars by gauge", `content: chart ${kind}`, `  categories: ${cats}`, ...lines, ""];
    writeFileSync(join(`${file}.ao`, "slides/02a.md"), slide.join("\n"));
    await save(file);
    return file;
  }

  it("are told apart in a slide's new chart, and where four were added to a chart of six", async () => {
    const whole = coloursDrawn(await charted("line", series(0, 10)));
    expect(whole).toHaveLength(10);
    expect(nearest(whole), whole.join(" ")).toBeGreaterThan(TOLD);
    const file = await charted("column", series(0, 6));
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^( {2}series "Gauge G": .*)$/mu, `$1\n${series(6, 10).join("\n")}`));
    await save(file);
    const added = coloursDrawn(file);
    expect(added).toHaveLength(10);
    expect(nearest(added), added.join(" ")).toBeGreaterThan(TOLD);
  });

  it("are told apart as the slices of a pie", async () => {
    const file = await charted("pie", ['  series "Tally": 9 · 8 · 7 · 6 · 5 · 4 · 3 · 2'], "A · B · C · D · E · F · G · H");
    const colours = coloursDrawn(file);
    expect(colours).toHaveLength(8);
    expect(nearest(colours), colours.join(" ")).toBeGreaterThan(TOLD);
  });
});

it("ten series are told apart in a workbook with no theme, which draws the colours by value", async () => {
  const s = new XSheet("Fulmars");
  s.line(1, 1, HEADS.map((v) => ({ v })));
  for (let r = 2; r <= 6; r++) s.line(r, 1, [{ v: `Week ${r - 1}` }, ...LETTERS.map((_, k) => ({ v: 10 * k + r }))]);
  const file = bookFile("Fulmars.xlsx", [s]);
  await ao("open", file);
  writeFileSync(join(`${file}.ao`, "charts.md"), `## Fulmars\nchart: line "Tally" · at M2:V20 · categories A2:A6 · ${LETTERS.map(part).join(" · ")}\n`);
  await save(file);
  const colours = coloursDrawn(file);
  expect(colours).toHaveLength(10);
  expect(nearest(colours), colours.join(" ")).toBeGreaterThan(TOLD);
});

it("ten series show on a dark slide, each told from every other", async () => {
  const file = written("Fulmars.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = LETTERS.map((c, k) => `  series "Gauge ${c}": ${k + 1} · ${k + 3} · ${k + 2}`);
  const slide = ['# slide · layout "Closing"', "title: Fulmars", "chart line · x 1.00 y 2.40 w 7.00 h 3.60", "  categories: May · June · July", ...lines, ""];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide.join("\n"));
  expect((await ao("save", file)).text).toMatch(/a line chart added/u);
  const colours = coloursDrawn(file);
  expect(colours).toHaveLength(10);
  expect(nearest(colours), colours.join(" ")).toBeGreaterThan(TOLD);
  // The starter's closing slide is drawn on its dk2; WCAG 2 has 3 to 1 for a mark, half of that still shows.
  for (const c of colours) expect(contrast(c, "14304A"), c).toBeGreaterThan(1.5);
});

it("keeps the accents as they are for six series or fewer", async () => {
  const [, accents] = THEMES[1] ?? ["", []];
  const file = await dippers(accents);
  writeFileSync(join(`${file}.ao`, "charts.md"), `## Sheet1\nchart: column "Tally" · at M2:V20 · categories A2:A6 · ${LETTERS.slice(0, 6).map(part).join(" · ")}\n`);
  await save(file);
  expect(coloursDrawn(file)).toEqual(accents);
});

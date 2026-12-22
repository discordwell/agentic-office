// A chart taken to another slide by its lines, one that stands or one the save adds, with their anchors or without: the
// copy is the chart itself, in parts of its own, with the look no line of the folder shows and its workbook; what the
// lines change goes to the copy alone; and a chart whose own lines are cut is gone from its own slide.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { withChartXml } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";
import { partTexts } from "./testing/like-deck.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds a chart with round corners, which no line of the folder shows, and slide 3 a title alone. */
async function plots(): Promise<string> {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const chart = ["chart column · x 0.60 y 1.85 w 6.00 h 3.00", "  title: Leeks by bed", "  categories: Hedge · Wall", '  series "Leeks": 41 · 16', "  alt: Leeks by bed"];
  const slides = { "01a.md": ["title: Leek rows", ...chart], "01b.md": ["title: Bean rows"] };
  for (const [f, lines] of Object.entries(slides))
    writeFileSync(join(`${file}.ao`, "slides", f), `${['# slide · layout "Title Only"', ...lines].join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  await ao("close", file);
  const round = (xml: string): string => xml.replace(/<c:roundedCorners [^>]*>/u, "").replace("<c:chart>", '<c:roundedCorners val="1"/><c:chart>');
  writeFileSync(file, withChartXml(readFileSync(file), round));
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** Slide 2's chart's lines, taken out of its file where `gone`, `as` they are to read. */
function chartOf(file: string, gone: boolean, as: (line: string) => string): string[] {
  const from = slidePath(file, 2);
  const all = readFileSync(from, "utf8").split("\n");
  const at = all.findIndex((l) => /^\{\w+\} chart, /u.test(l));
  const end = all.findIndex((l, i) => i > at && !l.startsWith("  "));
  if (gone) writeFileSync(from, [...all.slice(0, at), ...all.slice(end)].join("\n"));
  return all.slice(at, end).filter((l) => !/^\s*⚑/u.test(l)).map(as);
}

/** The lines on slide 3, or on a new slide after it. */
function put(file: string, on: "standing" | "new", lines: readonly string[]): number {
  const to = slidePath(file, 3);
  if (on === "standing") writeFileSync(to, readFileSync(to, "utf8").replace(/^notes \{/mu, () => `${lines.join("\n")}\nnotes {`));
  else writeFileSync(join(`${file}.ao`, "slides", "03a.md"), ['# slide · layout "Title Only"', "title: Again", ...lines, ""].join("\n"));
  return on === "standing" ? 3 : 4;
}

/** A slide's charts: each one's part, its text, and whether its workbook is there. */
function chartsOn(file: string, slide: number): { part: string; xml: string; book: boolean }[] {
  const parts = partTexts(file);
  const target = (rels: string, folder: string): string[] =>
    [...(parts.get(rels) ?? "").matchAll(/Target="\.\.\/([^"]+)"/gu)].flatMap(([, t]) => (t?.startsWith(folder) === true ? [t.slice(folder.length)] : []));
  return target(`/ppt/slides/_rels/slide${slide}.xml.rels`, "charts/").map((name) => ({
    part: name,
    xml: parts.get(`/ppt/charts/${name}`) ?? "",
    book: target(`/ppt/charts/_rels/${name}.rels`, "embeddings/").some((b) => parts.has(`/ppt/embeddings/${b}`)),
  }));
}

const kept = (l: string): string => l;
const bare = (l: string): string => l.replace(/\{\w+\} ?/gu, "");

describe.each([
  ["with its anchor", kept],
  ["without its anchor", bare],
] as const)("a chart's lines put on another slide %s", (_, as) => {
  it.each(["standing", "new"] as const)("copy it there, in parts of its own: a %s slide", async (on) => {
    const file = await plots();
    const [was] = chartsOn(file, 2);
    const n = put(file, on, chartOf(file, false, as));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(chartsOn(file, 2)).toEqual([was]);
    const [copy, ...more] = chartsOn(file, n);
    expect(more).toEqual([]);
    expect(copy?.part).not.toBe(was?.part);
    expect(copy).toEqual({ part: copy?.part, xml: was?.xml, book: true });
    expect((await ao("save", file)).text).toMatch(/^Nothing to/u);
  });

  it.each(["standing", "new"] as const)("move it there where its own are cut: a %s slide", async (on) => {
    const file = await plots();
    const [was] = chartsOn(file, 2);
    const n = put(file, on, chartOf(file, true, as));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(chartsOn(file, 2)).toEqual([]);
    expect(chartsOn(file, n).map((c) => c.xml)).toEqual([was?.xml]);
    expect([...partTexts(file).keys()].filter((p) => /charts\/chart\d*\.xml$/u.test(p))).toHaveLength(1);
  });
});

it("copies a chart whose lines stand twice on its own slide, in parts of its own", async () => {
  const file = await plots();
  const [was] = chartsOn(file, 2);
  const lines = chartOf(file, false, (l) => l.replace(" x 0.60 ", " x 6.80 "));
  const own = slidePath(file, 2);
  writeFileSync(own, readFileSync(own, "utf8").replace(/^notes \{/mu, () => `${lines.join("\n")}\nnotes {`));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  const now = chartsOn(file, 2);
  expect(new Set(now.map((c) => c.part)).size).toBe(2);
  expect(now.map((c) => c.xml)).toEqual([was?.xml, was?.xml]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to/u);
});

it("writes what the copy's lines change to the copy alone", async () => {
  const file = await plots();
  const [was] = chartsOn(file, 2);
  const n = put(file, "standing", chartOf(file, false, (l) => l.replace("Hedge · Wall", "Hedge · Pond").replace("41 · 16", "41 · 23")));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(chartsOn(file, 2)).toEqual([was]);
  const [copy] = chartsOn(file, n);
  expect(copy?.xml).toMatch(/<c:v>Pond<\/c:v>/u);
  expect(copy?.xml).toMatch(/<c:v>23<\/c:v>/u);
  expect(copy?.xml).toContain('<c:roundedCorners val="1"/>');
});

it("makes a new chart of lines with other numbers and names, typed as the folder shows a chart", async () => {
  const file = await plots();
  const lines = chartOf(file, false, (l) => bare(l).replace("Hedge · Wall", "May · June").replace(/"Leeks"/u, '"Beans"').replace("41 · 16", "7 · 9").replace(/Leeks by bed/gu, "Beans by month")).filter((l) => /^chart|title:|categories|series|alt/u.test(l));
  const n = put(file, "new", lines);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  const [made] = chartsOn(file, n);
  expect(made?.xml).toMatch(/<c:v>Beans<\/c:v>/u);
  expect(s.text).toMatch(/: a column chart added$/mu);
  expect(s.text).not.toContain("a copy of");
});

// What a chart is given beside its data, asked for in the same words in a workbook's charts.md and on a slide: its
// legend, title and axis titles, gridlines, where its value axes start and end, and the values at the points of all its
// series or of one. Each is put on, changed and taken off, on a new chart and on one that stands, and its line says so;
// what no chart takes is refused with what to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { bookFile } from "./testing/books.ts";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function save(file: string, exit = 0): Promise<string> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(exit);
  return s.text;
}

interface Drawn {
  readonly title: string | null;
  readonly across: string | null;
  readonly up: string | null;
  /** The axes gridlines run from, the value axis's ends, and the legend's side. */
  readonly grid: string;
  readonly ends: string;
  readonly legend: string | null;
  /** The names of the series whose points are labelled. */
  readonly labelled: readonly string[];
}
/** What the chart part draws. */
function drawn(file: string): Drawn {
  const xml = chartXmlOf(file);
  const el = (s: string, k: string): string => new RegExp(`<c:${k}(?: [^>]*)?>.*?</c:${k}>`, "su").exec(s)?.[0] ?? "";
  const words = (s: string): string | null => /<a:t>([^<]*)<\/a:t>/u.exec(s)?.[1] ?? null;
  const val = (s: string, k: string): string | null => new RegExp(`<c:${k} val="([^"]*)"`, "u").exec(s)?.[1] ?? null;
  const [cat, up] = [el(xml, "catAx"), el(xml, "valAx")];
  const head = xml.slice(0, xml.indexOf("<c:plotArea"));
  const grid = [...(up.includes("<c:majorGridlines") ? ["values"] : []), ...(cat.includes("<c:majorGridlines") ? ["categories"] : [])];
  const scaling = el(up, "scaling");
  return {
    title: words(el(head, "title")),
    across: words(el(cat, "title")),
    up: words(el(up, "title")),
    grid: grid.join(" and "),
    ends: `${val(scaling, "min") ?? "auto"} to ${val(scaling, "max") ?? "auto"}`,
    legend: val(el(xml, "legend"), "legendPos"),
    labelled: [...xml.matchAll(/<c:ser>.*?<\/c:ser>/gsu)].flatMap(([s]) =>
      val(el(s, "dLbls"), "showVal") === "1" ? [/<c:tx>.*?<c:v>([^<]*)/su.exec(s)?.[1] ?? ""] : [],
    ),
  };
}

// Eels caught and let go, by month.
const ROWS = [
  ["Mar", 62, 41],
  ["Apr", 75, 48],
  ["May", 91, 66],
] as const;
const CELLS = "at E2:L18 · categories A2:A4 · series B2:B4 named B1 · series C2:C4 named C1";

const charts = (file: string): string => join(`${file}.ao`, "charts.md");
const line = (file: string): string => readFileSync(charts(file), "utf8").split("\n").find((l) => /^chart 1:/u.test(l)) ?? "";

/** Sheet "Eels" with the rows under their heads, and a chart over them with these parts, saved. */
async function book(parts: string, kind = "column"): Promise<string> {
  const s = new XSheet("Eels");
  s.line(1, 1, [{ v: "Month" }, { v: "Caught" }, { v: "Freed" }]);
  ROWS.forEach((r, k) => s.line(k + 2, 1, r.map((v) => ({ v }))));
  const file = bookFile("Eels.xlsx", [s]);
  await ao("open", file);
  writeFileSync(charts(file), `## Eels\nchart: ${kind} "Eels" · ${CELLS}${parts}\n`);
  return file;
}
async function resaid(file: string, to: (line: string) => string): Promise<string> {
  const was = line(file);
  writeFileSync(charts(file), readFileSync(charts(file), "utf8").replace(was, to(was)));
  return save(file);
}

/** A new deck whose second slide holds a chart of the rows with these lines, not yet saved. */
async function deck(lines: readonly string[], kind = "column"): Promise<string> {
  const file = written("Eels.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const series = ['series "Caught": 62 · 75 · 91', 'series "Freed": 41 · 48 · 66'].slice(0, kind === "pie" ? 1 : 2);
  const own = lines.some((l) => l.startsWith("series")) ? [] : series;
  const slide = ['# slide · layout "Title and Content"', "title: Eels by month", `content: chart ${kind}`, "  categories: Mar · Apr · May", ...[...own, ...lines].map((l) => `  ${l}`), ""];
  writeFileSync(join(`${file}.ao`, "slides/02a.md"), slide.join("\n"));
  return file;
}
const slide = (file: string): string => readFileSync(slidePath(file, 2), "utf8");
/** Slide 2's file with these lines under its chart's series, and without the lines that start as `gone` do. */
function chartLines(file: string, gone: RegExp, ...more: readonly string[]): void {
  const lines = slide(file).split("\n").filter((l) => !gone.test(l.trim()));
  const at = lines.findLastIndex((l) => /^ +series "/u.test(l)) + 1;
  writeFileSync(slidePath(file, 2), [...lines.slice(0, at), ...more.map((l) => `  ${l}`), ...lines.slice(at)].join("\n"));
}

const DRESSED: Drawn = { title: "Eels", across: "Month", up: "Eels a day", grid: "", ends: "0 to 120", legend: "t", labelled: ["Caught", "Freed"] };

describe("a workbook's chart", () => {
  it.each([
    ["as the folder writes them", ' · axes "Month" / "Eels a day" · data labels · value axis 0 to 120 · gridlines none · legend top'],
    ["with colons", ' · axes: "Month" / "Eels a day" · data labels: on · value axis: 0 to 120 · gridlines: none · legend: top'],
    ["in other words", ' · axes "Month" / "Eels a day" · value labels · value axis min 0 max 120 · no gridlines · legend at the top'],
  ])("is made with what its line asks, %s", async (_, parts) => {
    const file = await book(parts);
    await save(file);
    expect(drawn(file)).toEqual(DRESSED);
    expect(line(file)).toContain('· axes "Month" / "Eels a day" · data labels · value axis 0 to 120 · gridlines none · legend top');
  });

  it("has each put on and taken off where it stands", async () => {
    const file = await book(" · legend bottom");
    await save(file);
    const plain = drawn(file);
    expect(plain).toMatchObject({ across: null, up: null, grid: "values", ends: "auto to auto", legend: "b", labelled: [] });
    await resaid(file, (l) => l.replace("legend bottom", DRESSED_PARTS));
    expect(drawn(file)).toEqual(DRESSED);
    await resaid(file, (l) => l.replace(` · ${DRESSED_PARTS}`, " · no legend").replace('"Eels"', "untitled"));
    expect(drawn(file)).toEqual({ ...plain, title: null, legend: null });
  });

  it("labels one series, and takes the labels off one", async () => {
    const file = await book(", data labels", "line");
    await save(file);
    expect(drawn(file).labelled).toEqual(["Freed"]);
    expect(line(file)).toContain("named Eels!C1, data labels");
    await resaid(file, (l) => `${l} · data labels`);
    expect(drawn(file).labelled).toEqual(["Caught", "Freed"]);
    await resaid(file, (l) => l.replace("named Eels!B1", "named Eels!B1, no data labels"));
    expect(drawn(file).labelled).toEqual(["Freed"]);
  });

  it("draws a series in the colour its line names", async () => {
    const file = await book(", colour 7A1F3D", "line");
    await save(file);
    expect(chartXmlOf(file)).toMatch(/<a:ln [^>]*><a:solidFill><a:srgbClr val="7A1F3D"\/>/u);
    expect(line(file)).toContain("named Eels!C1, colour 7A1F3D");
    // A workbook with no theme names a theme's colour by its value in Office's.
    await resaid(file, (l) => l.replace("named Eels!B1", "named Eels!B1, colour accent6"));
    expect(line(file)).toContain("named Eels!B1, colour 70AD47 ·");
  });

  it.each([
    ["value axis 120 to 0", "120 is not below 0"],
    ["gridlines dotted", "as `gridlines none`"],
    ["second value axis 0 to 1", "write `on second axis` on the line of the one that should"],
    ["data labels inside", "writes each point's value at it"],
    ["legend within", "a legend sits right, top, left, bottom, top right, or none"],
    ["labels middle", "the category axis's labels sit next to axis, low, high, none"],
  ])("is refused %s with what to write", async (part, said) => {
    expect(await save(await book(` · ${part}`), 1)).toContain(said);
  });

  it("is refused a colour that is none, and gridlines on a pie", async () => {
    expect(await save(await book(", colour muddy"), 1)).toContain("write six hex digits, or a theme colour such as accent1");
    const pie = await book("", "pie");
    writeFileSync(charts(pie), '## Eels\nchart: pie "Eels" · at E2:L18 · categories A2:A4 · series B2:B4 named B1 · gridlines none\n');
    expect(await save(pie, 1)).toContain("a pie has no axes");
  });
});
const DRESSED_PARTS = 'axes "Month" / "Eels a day" · data labels · value axis 0 to 120 · gridlines none · legend top';

describe("a slide's chart", () => {
  const lines = ["title: Eels", "category axis title: Month", "value axis title: Eels a day", "data labels", "value axis: 0 to 120", "gridlines: none", "legend: top"];

  it.each([
    ["as the folder writes them", lines],
    ["in other words", ["title: Eels", 'axes "Month" / "Eels a day"', "data labels: on", "value axis: min 0 max 120", "no gridlines", "legend at the top"]],
  ])("is made with what its lines ask, %s", async (_, asked) => {
    const file = await deck(asked);
    await save(file);
    expect(drawn(file)).toEqual(DRESSED);
    for (const l of lines) expect(slide(file)).toContain(`  ${l}\n`);
  });

  it("has each put on and taken off where it stands", async () => {
    const file = await deck(["legend: bottom", "no data labels"]);
    await save(file);
    const plain = drawn(file);
    expect(plain).toMatchObject({ title: null, across: null, up: null, grid: "values", ends: "auto to auto", legend: "b", labelled: [] });
    chartLines(file, /^(?:title: *$|legend:)/u, ...lines);
    await save(file);
    expect(drawn(file)).toEqual(DRESSED);
    chartLines(file, /^(?:title: Eels$|.*axis|data labels|gridlines|legend)/u, "no legend");
    const said = await save(file);
    expect(said).toContain('title "Eels" taken off');
    expect(drawn(file)).toEqual({ ...plain, legend: null });
  });

  it("takes a title where it shows the name of its one series", async () => {
    const file = await deck(['series "Caught": 62 · 75 · 91']);
    await save(file);
    const auto = withChartXml(new Uint8Array(readFileSync(file)), (xml) => xml.replace(/<c:autoTitleDeleted[^>]*>/u, '<c:title><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>'));
    await ao("close", file);
    writeFileSync(file, auto);
    await ao("open", file);
    edit(file, 2, /^ {2}title:/u, () => "  title: Eels caught in spring");
    await save(file);
    expect(drawn(file).title).toBe("Eels caught in spring");
    edit(file, 2, /^ {2}title:/u, () => "  title: none");
    await save(file);
    expect(drawn(file).title).toBeNull();
    expect(chartXmlOf(file)).toContain('<c:autoTitleDeleted val="1"/>');
  });

  it("labels one series, and takes the labels off one", async () => {
    const file = await deck(['series "Caught": 62 · 75 · 91', 'series "Freed": 41 · 48 · 66 · data labels'], "line");
    await save(file);
    expect(drawn(file).labelled).toEqual(["Freed"]);
    expect(slide(file)).toMatch(/series "Freed": 41 · 48 · 66 · data labels/u);
    chartLines(file, /^$/u, "data labels");
    edit(file, 2, /series "Freed"/u, (l) => l.replace("· data labels", "· no data labels"));
    await save(file);
    expect(drawn(file).labelled).toEqual(["Caught"]);
  });

  it("draws its values' axis again where its labels, which stood for it, are taken off", async () => {
    const file = await deck([]);
    await save(file);
    expect(slide(file)).toContain("  data labels\n");
    chartLines(file, /^data labels/u);
    await save(file);
    expect(chartXmlOf(file)).toMatch(/<c:valAx>.*?<c:delete val="0"\/>/su);
  });

  it.each([
    ["column", "value axis: 120 to 0", "120 is not below 0"],
    ["column", "gridlines: dotted", "write `gridlines: none`"],
    ["column", "second value axis: 0 to 1", "write `on second axis` on the line of the one that should"],
    ["column", "data labels: inside", "write `data labels`"],
    ["pie", "gridlines: none", "a pie has no axes"],
  ])("a %s is refused %s with what to write", async (kind, asked, said) => {
    expect(await save(await deck([asked], kind), 1)).toContain(said);
  });
});

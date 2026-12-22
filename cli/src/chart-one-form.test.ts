// One form for both: whatever the line of a workbook's chart takes beside its cells, a slide's chart takes in the same
// words, and the other way round, as a part of the chart's own line or as a line of its own under it, on a new chart and
// on one that stands. The table of those forms is CHART_FORMS; each is typed here in every place and read in the file.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { CHART_FORMS } from "@agentic-office/service/ao/deck";
import { bookFile } from "./testing/books.ts";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { packageOf, textOf } from "./testing/parts-read.ts";

afterEach(removeCopies);

type Fact = keyof typeof CHART_FORMS;

/** The element `k` of a text, its first or, with `last`, its last. */
const el = (s: string, k: string, last = false): string =>
  [...s.matchAll(new RegExp(`<c:${k}(?: [^>]*)?>.*?</c:${k}>`, "gsu"))].map((m) => m[0]).at(last ? -1 : 0) ?? "";
const titled = (axis: string, words: string): boolean => el(axis, "title").includes(`<a:t>${words}</a:t>`);
const ranged = (axis: string, max: number): boolean => axis.includes(`<c:max val="${max}"/><c:min val="0"/>`);

/** Whether the file draws what the form of the table asks. */
const DRAWN: Readonly<Record<Fact, (xml: string) => boolean>> = {
  title: (x) => el(x.slice(0, x.indexOf("<c:plotArea")), "title").includes("<a:t>Tins by month</a:t>"),
  axes: (x) => titled(el(x, "catAx"), "Month") && titled(el(x, "valAx"), "Tins"),
  "category axis title": (x) => titled(el(x, "catAx"), "Month"),
  "value axis title": (x) => titled(el(x, "valAx"), "Tins"),
  "second value axis title": (x) => titled(el(x, "valAx", true), "Share"),
  "value axis": (x) => ranged(el(x, "valAx"), 120),
  "second value axis": (x) => ranged(el(x, "valAx", true), 1),
  "number format": (x) => el(x, "valAx").includes('formatCode="#,##0.0" sourceLinked="0"'),
  "data labels": (x) => [...x.matchAll(/<c:ser>.*?<\/c:ser>/gsu)].every(([s]) => el(s, "dLbls").includes('<c:showVal val="1"/>')),
  gridlines: (x) => !x.includes("<c:majorGridlines"),
  legend: (x) => el(x, "legend").includes('<c:legendPos val="t"/>'),
  labels: (x) => el(x, "catAx").includes('<c:tickLblPos val="low"/>'),
  stacked: (x) => x.includes('<c:grouping val="stacked"/>'),
  "first at": (x) => el(x, "catAx").includes('<c:orientation val="minMax"/>'),
  alt: () => true,
};
const ALT = 'descr="Tins rose in May"';

/** Every fact of the table, on the chart that can have it: a line on a second axis, and lying bars. */
const COMBINED: readonly Fact[] = ["title", "axes", "second value axis title", "value axis", "second value axis", "number format", "data labels", "gridlines", "legend", "labels", "stacked", "alt"];
const LYING: readonly Fact[] = ["category axis title", "value axis title", "first at", "legend", "data labels"];

it("holds every form of the table", () => {
  expect([...new Set([...COMBINED, ...LYING])].toSorted()).toEqual(Object.keys(CHART_FORMS).toSorted());
});

async function save(file: string): Promise<void> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
}

type Place = "parts of its own line" | "lines of their own";

/** A workbook's chart of this kind given `forms` in that place, by the save that makes it or by the next. */
async function book(kind: string, forms: readonly string[], place: Place, stands: boolean): Promise<string> {
  const s = new XSheet("Tins");
  s.line(1, 1, [{ v: "Month" }, { v: "Tins" }, { v: "Share" }]);
  ["Apr", "May", "Jun"].forEach((m, k) => s.line(k + 2, 1, [{ v: m }, { v: 62 + 14 * k }, { v: 0.25 + k / 10 }]));
  const file = bookFile("Tins.xlsx", [s]);
  await ao("open", file);
  const path = join(`${file}.ao`, "charts.md");
  const second = kind === "bar" ? "" : ", as line, on second axis";
  const chart = `chart: ${kind} untitled · at E2:L18 · categories A2:A4 · series B2:B4 named B1 · series C2:C4 named C1${second}`;
  const given = (line: string): string => [line, ...forms].join(place === "lines of their own" ? "\n  " : " · ");
  writeFileSync(path, `## Tins\n${stands ? chart : given(chart)}\n`);
  await save(file);
  if (!stands) return file;
  writeFileSync(path, readFileSync(path, "utf8").replace(/^chart 1: .*$/mu, given));
  await save(file);
  return file;
}

/** A slide's chart of this kind given `forms` in that place, by the save that makes it or by the next. */
async function deck(kind: string, forms: readonly string[], place: Place, stands: boolean): Promise<string> {
  const file = written("Tins.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const data = ["  categories: Apr · May · Jun", '  series "Tins": 62 · 76 · 90', `  series "Share": 0.25 · 0.35 · 0.45${kind === "bar" ? "" : " · as line · on second axis"}`];
  const head = `content: chart ${kind}`;
  const given = (line: string, under: readonly string[]): string[] =>
    place === "lines of their own" ? [line, ...under, ...forms.map((f) => `  ${f}`)] : [[line, ...forms].join(" · "), ...under];
  const lines = stands ? [head, ...data] : given(head, data);
  writeFileSync(join(`${file}.ao`, "slides/02a.md"), ['# slide · layout "Title and Content"', "title: Tins", ...lines, ""].join("\n"));
  await save(file);
  if (!stands) return file;
  const now = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const at = now.findIndex((l) => /^\{[a-z0-9]+\} content · chart/u.test(l));
  const block = now.slice(at + 1).findIndex((l) => !l.startsWith("  "));
  now.splice(at, block + 1, ...given(now[at] ?? "", now.slice(at + 1, at + 1 + block)));
  writeFileSync(slidePath(file, 2), now.join("\n"));
  await save(file);
  return file;
}

describe.each([
  ["workbook", book, "/xl/drawings/drawing1.xml"],
  ["slide", deck, "/ppt/slides/slide2.xml"],
] as const)("a %s's chart", (_, chart, frame) => {
  const cases = [COMBINED, LYING].flatMap((facts) =>
    (["parts of its own line", "lines of their own"] as const).flatMap((place) =>
      [false, true].map((stands) => ({ facts, place, stands, kind: facts === LYING ? "bar" : "column", what: stands ? "that stands" : "new" })),
    ),
  );
  it.each(cases)("takes each form of a $kind chart, $what, as $place", async ({ facts, place, stands, kind }) => {
    const file = await chart(kind, facts.map((f) => CHART_FORMS[f]), place, stands);
    const xml = chartXmlOf(file);
    expect(facts.filter((f) => !DRAWN[f](xml))).toEqual([]);
    if (facts.includes("alt")) expect(textOf(packageOf(file), frame)).toContain(ALT);
  });
});

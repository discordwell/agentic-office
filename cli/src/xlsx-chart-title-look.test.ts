// A chart's title and its axes' titles given other words in charts.md keep their look: the size, weight and colour they
// have in the file. A changed title was written anew with none, so Excel drew it in its own usual size.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LOOK = 'sz="1200" b="1" i="1"';
const INK = '<a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill>';

/** A title as Excel stores one a person dressed: `words` in a run of its own look. */
const dressed = (words: string): string =>
  `<c:title><c:tx><c:rich><a:bodyPr rot="0"/><a:lstStyle/><a:p><a:pPr><a:defRPr ${LOOK}>${INK}</a:defRPr></a:pPr><a:r><a:rPr lang="en-GB" ${LOOK}>${INK}</a:rPr><a:t>${words}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/><c:spPr><a:noFill/></c:spPr></c:title>`;
/** A title Excel words itself, from the one series' name, dressed. */
const AUTOMATIC = `<c:title><c:overlay val="0"/><c:txPr><a:bodyPr rot="0"/><a:lstStyle/><a:p><a:pPr><a:defRPr ${LOOK}>${INK}</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:title>`;

/** Sheet "Whelks": four creels' catches and a column chart of them, its title written as `title`; no chart for null. */
function whelks(title: string | null): string {
  const s = new XSheet("Whelks");
  s.line(1, 1, [{ v: "Creel" }, { v: "Landed" }]);
  [12, 30, 21, 8].forEach((v, i) => s.line(i + 2, 1, [{ v: `C${i + 1}` }, { v }]));
  if (title === null) return written("Whelks.xlsx", writeXlsx({ title: "Whelks", sheets: [s], names: [], date1904: false }));
  s.chart = {
    title: "Whelks by creel",
    from: [3, 1],
    to: [10, 12],
    series: [{ name: "Whelks!$B$1", cat: "Whelks!$A$2:$A$5", val: "Whelks!$B$2:$B$5" }],
    cache: [{ cat: ["C1", "C2", "C3", "C4"], val: [12, 30, 21, 8] }],
    fill: "4472C4",
  };
  const book = writeXlsx({ title: "Whelks", sheets: [s], names: [], date1904: false });
  return written("Whelks.xlsx", withChartXml(book, (xml) => xml.replace(/<c:title>.*?<\/c:title>/su, () => title)));
}

/** The chart's part after a save that writes its line in charts.md with `from` as `to`. */
async function retitled(file: string, from: string | RegExp, to: string): Promise<string> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const charts = join(`${file}.ao`, "charts.md");
  const text = readFileSync(charts, "utf8");
  expect(text).toMatch(from);
  writeFileSync(charts, text.replace(from, to));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return chartXmlOf(file);
}

it("keeps a title's own size, weight and colour under new words", async () => {
  const xml = await retitled(whelks(dressed("Whelks by creel")), "Whelks by creel", "Whelks & winkles by creel");
  expect(xml).toContain(dressed("Whelks &amp; winkles by creel"));
});

it("takes the look of a title Excel worded itself for the words it is given", async () => {
  const xml = await retitled(whelks(AUTOMATIC), "untitled", '"Winkles by creel"');
  const title = /<c:title>.*?<\/c:title>/su.exec(xml)?.[0] ?? "";
  expect(title).toMatch(new RegExp(`<a:rPr ${LOOK}>${INK}</a:rPr><a:t>Winkles by creel</a:t>`, "u"));
});

it("changes nothing but the words of the titles ao wrote itself, the chart's and its axes'", async () => {
  const file = whelks(null);
  const made = await retitled(
    file,
    /$/u,
    '\n## Whelks\nchart: column "Whelks by creel" · at D3:K17 · categories A2:A5 · series B2:B5 named B1 · axes "Creel" / "Landed"\n',
  );
  const now = await retitled(file, '"Whelks by creel"', '"Winkles by creel"');
  expect(now).toBe(made.replace("Whelks by creel", "Winkles by creel"));
  expect(await retitled(file, '"Landed"', '"Tallied"')).toBe(now.replace(">Landed</a:t>", ">Tallied</a:t>"));
});

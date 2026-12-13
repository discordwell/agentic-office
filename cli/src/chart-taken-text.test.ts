// A new chart beside a chart the file holds states the text that chart draws: its axis labels', data labels' and
// legend's sizes and colours, its minor tick marks, and its title's weight and size, each read as the old chart draws
// it (its own, else the chart's, else the default: 10 pt and the text colour, a title 18 pt and plain), so every
// reader draws the two alike. In workbooks and in decks.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { withChartXml } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TX = (sz: number, rgb: string): string =>
  `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}"><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
const SHOW =
  '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';

/** Sheet "Looms": yarn spun on three looms, wool and flax, with a column chart of both as the generator writes it. */
function looms(): Uint8Array {
  const s = new XSheet("Looms");
  s.line(1, 1, [{ v: "Loom" }, { v: "Wool" }, { v: "Flax" }]);
  const rows: [string, number, number][] = [
    ["Upper", 14, 9],
    ["Middle", 21, 12],
    ["Lower", 8, 17],
  ];
  rows.forEach(([loom, wool, flax], i) =>
    s.line(i + 2, 1, [{ v: loom }, { v: wool }, { v: flax }]),
  );
  s.chart = {
    title: "Yarn by loom",
    from: [4, 0],
    to: [10, 14],
    series: [
      { name: "Looms!$B$1", cat: "Looms!$A$2:$A$4", val: "Looms!$B$2:$B$4" },
      { name: "Looms!$C$1", cat: "Looms!$A$2:$A$4", val: "Looms!$C$2:$C$4" },
    ],
    cache: [
      { cat: rows.map((r) => r[0]), val: rows.map((r) => r[1]) },
      { cat: rows.map((r) => r[0]), val: rows.map((r) => r[2]) },
    ],
    fills: ["4472C4", "ED7D31"],
  };
  return writeXlsx({ title: "Looms", sheets: [s], names: [], date1904: false });
}

/**
 * The chart in a text look of its own, as Excel writes one: grey 9 pt axis labels with minor tick marks outside, values
 * labelled in red 8 pt, and a legend in dark grey 11 pt.
 */
const stated = (xml: string): string =>
  xml
    .replaceAll("<c:crossAx ", `<c:minorTickMark val="out"/>${TX(900, "7F7F7F")}<c:crossAx `)
    .replace(/<\/c:ser><c:axId/u, `<c:dLbls>${TX(800, "C00000")}${SHOW}</c:dLbls></c:ser><c:axId`)
    .replace(
      /(<\/c:plotArea>)(<c:legend>.*?<\/c:legend>)?/u,
      `$1<c:legend><c:legendPos val="b"/><c:overlay val="0"/>${TX(1100, "404040")}</c:legend>`,
    );

/** The text and tick marks a chart part draws, part by part. */
function textOf(xml: string): Record<string, unknown> {
  const block = (tag: string): string =>
    new RegExp(`<c:${tag}>[\\s\\S]*?</c:${tag}>`, "u").exec(xml)?.[0] ?? "";
  const text = (b: string): string => {
    const pr = /<c:txPr>[\s\S]*?<\/c:txPr>/u.exec(b)?.[0] ?? "";
    const sz = /\bsz="(\d+)"/u.exec(pr)?.[1] ?? "none";
    const ink = /<a:solidFill>(<a:[^]*?)<\/a:solidFill>/u.exec(pr)?.[1] ?? "none";
    return `${sz} ${ink}`;
  };
  const title = /<c:title>[\s\S]*?<\/c:title>/u.exec(xml.split("<c:plotArea>")[0] ?? "")?.[0] ?? "";
  return {
    title: `${/\bsz="(\d+)"/u.exec(title)?.[1] ?? "none"} b=${/\bb="(\d)"/u.exec(title)?.[1] ?? "none"}`,
    categoryAxis: text(block("catAx")),
    valueAxis: text(block("valAx")),
    minor: [...xml.matchAll(/<c:minorTickMark val="(\w+)"\/>/gu)].map((m) => m[1]),
    labels: text(/<c:ser>[\s\S]*<c:dLbls>[\s\S]*?<\/c:dLbls>/u.exec(xml)?.[0] ?? ""),
    legend: text(block("legend")),
  };
}

/** The workbook's charts' parts, the one titled `title` last. */
function chartPart(file: string, title: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, [
    "spreadsheet",
    "presentation",
  ]);
  if (!opened.ok) throw new Error("the file does not open");
  const texts = packageParts(opened.doc).flatMap((p) => {
    const x = /^\/(?:xl|ppt)\/charts\/chart\d+\.xml$/u.test(p.name)
      ? partXml(opened.doc, p.name)
      : undefined;
    return x?.ok === true ? [x.xml.text] : [];
  });
  const made = texts.find((t) => t.includes(title));
  if (made === undefined) throw new Error(`no chart titled ${title}`);
  return made;
}

/** "Yarn by loom, again" added below the table and the old chart, and saved; its part's XML. */
async function newSheetChart(file: string): Promise<string> {
  await runAo(["open", file], { PATH: "" });
  const path = join(`${file}.ao`, "charts.md");
  const line =
    'chart: column "Yarn by loom, again" · at A20:H34 · categories A2:A4 · series B2:B4 named B1 · series C2:C4 named C1';
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${line}\n`);
  const save = await runAo(["save", file], { PATH: "" });
  if (save.exit !== 0) throw new Error(save.text);
  return chartPart(file, "Yarn by loom, again");
}

describe("a new workbook chart beside a chart that states nothing of its text", () => {
  it("states that chart's text as Office draws it: labels and legend at 10 pt in the text colour, a plain 18 pt title, minor tick marks across the axes", async () => {
    const file = written("Looms.xlsx", looms());
    const look = textOf(await newSheetChart(file));
    expect(look).toMatchObject({
      title: "1800 b=0",
      minor: ["cross", "cross"],
    });
    expect([look["categoryAxis"], look["valueAxis"], look["legend"]]).toEqual(
      Array.from({ length: 3 }, () =>
        expect.stringMatching(/^1000 (?:<a:srgbClr val="000000"\/>|<a:schemeClr val="tx1"\/>)$/u),
      ),
    );
  });
});

describe("a new workbook chart beside a chart that states its text", () => {
  it("takes its axis labels', data labels' and legend's sizes and colours and its minor tick marks", async () => {
    const file = written("Looms.xlsx", withChartXml(looms(), stated));
    expect(textOf(await newSheetChart(file))).toMatchObject({
      categoryAxis: '900 <a:srgbClr val="7F7F7F"/>',
      valueAxis: '900 <a:srgbClr val="7F7F7F"/>',
      minor: ["out", "out"],
      labels: '800 <a:srgbClr val="C00000"/>',
      legend: '1100 <a:srgbClr val="404040"/>',
    });
  });
});

/** One slide titled "Barges" with a column chart of grain and coal by wharf, as the generator writes it. */
const barges = (): Uint8Array =>
  writePptx({
    title: "Barges",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Barges" }] }] },
          },
          {
            kind: "chart",
            name: "Chart 2",
            box: box(0.5, 1.8, 6, 5),
            chart: 0,
          },
        ],
      },
    ],
    charts: [
      {
        title: "Tonnes by wharf",
        categories: ["East wharf", "West wharf"],
        series: [
          { name: "Grain", values: [310, 240] },
          { name: "Coal", values: [180, 205] },
        ],
      },
    ],
    media: [],
  });

/** "Tonnes by wharf, next year" added beside the deck's chart and saved; its part's XML. */
async function newDeckChart(file: string): Promise<string> {
  await ao("open", file);
  pieceAdded(
    file,
    1,
    'chart column · x 7.00 y 1.80 w 5.50 h 5.00\n  title: Tonnes by wharf, next year\n  categories: East wharf · West wharf\n  series "Grain": 320 · 250\n  series "Coal": 170 · 210',
  );
  const save = await ao("save", file);
  if (save.exit !== 0) throw new Error(save.text);
  return chartPart(file, "Tonnes by wharf, next year");
}

describe("a new deck chart beside a chart that states nothing of its text", () => {
  it("states that chart's text as PowerPoint draws it: labels and legend at 10 pt in the text colour, a plain 18 pt title, minor tick marks", async () => {
    const file = written("Barges.pptx", barges());
    expect(textOf(await newDeckChart(file))).toEqual({
      title: "1800 b=0",
      categoryAxis: '1000 <a:schemeClr val="tx1"/>',
      valueAxis: '1000 <a:schemeClr val="tx1"/>',
      minor: ["cross", "cross"],
      labels: "none none",
      legend: '1000 <a:schemeClr val="tx1"/>',
    });
  });

  it("takes the sizes and colours a chart that states them draws", async () => {
    const file = written("Barges.pptx", withChartXml(barges(), stated));
    expect(textOf(await newDeckChart(file))).toMatchObject({
      categoryAxis: '900 <a:srgbClr val="7F7F7F"/>',
      valueAxis: '900 <a:srgbClr val="7F7F7F"/>',
      minor: ["out", "out"],
      legend: '1100 <a:srgbClr val="404040"/>',
    });
  });
});

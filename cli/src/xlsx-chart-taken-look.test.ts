// A new chart in a workbook that holds a chart takes the nearest one's look: its title's size, weight, colour and
// face, its gridlines, tick marks and data labels. A workbook with no chart keeps the new chart's own look: a grey
// title that is not bold and no tick marks.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withChartXml } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const SHOW =
  '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';

/** Sheet "Ovens": trays baked in three ovens over two shifts, with a column chart of the first shift when `chart`. */
function ovens(chart: boolean): Uint8Array {
  const s = new XSheet("Ovens");
  s.line(1, 1, [{ v: "Oven" }, { v: "Early" }, { v: "Late" }]);
  const rows: [string, number, number][] = [
    ["Brick", 24, 18],
    ["Deck", 31, 27],
    ["Rack", 12, 20],
  ];
  rows.forEach(([oven, early, late], i) =>
    s.line(i + 2, 1, [{ v: oven }, { v: early }, { v: late }]),
  );
  if (chart)
    s.chart = {
      title: "Early shift trays",
      from: [4, 0],
      to: [10, 14],
      series: [{ name: "Ovens!$B$1", cat: "Ovens!$A$2:$A$4", val: "Ovens!$B$2:$B$4" }],
      cache: [{ cat: rows.map((r) => r[0]), val: rows.map((r) => r[1]) }],
      fill: "4472C4",
    };
  return writeXlsx({ title: "Ovens", sheets: [s], names: [], date1904: false });
}

/**
 * The workbook's chart in a look of its own, as Excel writes one: its title's look on the title's paragraph (16 pt,
 * bold, a near-black, Georgia), tick marks outside both axes, no gridlines, and its values labelled.
 */
const lookPlanted = (bytes: Uint8Array): Uint8Array =>
  withChartXml(bytes, (xml) =>
    xml
      .replace(
        "<a:p><a:r><a:t>",
        '<a:p><a:pPr><a:defRPr sz="1600" b="1"><a:solidFill><a:srgbClr val="1A1A1A"/></a:solidFill><a:latin typeface="Georgia"/></a:defRPr></a:pPr><a:r><a:t>',
      )
      .replaceAll(
        "<c:crossAx ",
        '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx ',
      )
      .replace("<c:cat>", `<c:dLbls>${SHOW}</c:dLbls><c:cat>`),
  );

/** The new chart, "Late shift trays", added beside the table and saved; its part's XML. */
async function newChart(file: string): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "charts.md");
  const was = readFileSync(path, "utf8").trimEnd();
  const line =
    'chart: column "Late shift trays" · at E12:L26 · categories A2:A4 · series C2:C4 named C1';
  writeFileSync(
    path,
    was.includes("## Ovens")
      ? `${was}\n${line}\n`
      : `${was.replace("(no charts)", "")}\n## Ovens\n${line}\n`,
  );
  const save = await runAo(["save", file], NO_RENDERER);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const texts = packageParts(opened.doc).flatMap((p) => {
    const x = /^\/xl\/charts\/chart\d+\.xml$/u.test(p.name)
      ? partXml(opened.doc, p.name)
      : undefined;
    return x?.ok === true ? [x.xml.text] : [];
  });
  const made = texts.find((t) => t.includes("Late shift trays"));
  if (made === undefined) throw new Error(`no new chart: ${save.text}`);
  return made;
}

/** The look of a chart part's title, gridlines, tick marks and data labels. */
function lookOf(xml: string): Record<string, unknown> {
  const title = /<c:title>[\s\S]*?<\/c:title>/u.exec(xml.split("<c:plotArea>")[0] ?? "")?.[0] ?? "";
  return {
    size: /\bsz="(\d+)"/u.exec(title)?.[1],
    bold: /\bb="(\d)"/u.exec(title)?.[1],
    colour: /<a:solidFill>(<a:[^]*?)<\/a:solidFill>/u.exec(title)?.[1],
    face: /<a:latin typeface="([^"]*)"/u.exec(title)?.[1],
    gridlines: xml.includes("<c:majorGridlines"),
    ticks: [...xml.matchAll(/<c:majorTickMark val="(\w+)"\/>/gu)].map((m) => m[1]),
    labels: /<c:ser>[\s\S]*<c:dLbls>[\s\S]*<c:showVal val="1"\/>/u.test(xml),
  };
}

describe("a new chart in a workbook that holds a chart", () => {
  it("takes that chart's title look, gridlines, tick marks and data labels", async () => {
    const file = written("Ovens.xlsx", lookPlanted(ovens(true)));
    expect(lookOf(await newChart(file))).toEqual({
      size: "1600",
      bold: "1",
      colour: '<a:srgbClr val="1A1A1A"/>',
      face: "Georgia",
      gridlines: false,
      ticks: ["out", "out"],
      labels: true,
    });
  });
});

describe("a new chart in a workbook that holds none", () => {
  it("keeps its own look: a grey title that is not bold, gridlines, no tick marks, no labels", async () => {
    const file = written("Ovens.xlsx", ovens(false));
    const look = lookOf(await newChart(file));
    expect({
      bold: look["bold"],
      grey: /lumMod val="65000"|"595959"/u.test(String(look["colour"])),
      gridlines: look["gridlines"],
      ticks: look["ticks"],
      labels: look["labels"],
    }).toEqual({ bold: "0", grey: true, gridlines: true, ticks: ["none", "none"], labels: false });
  });
});

// A new chart beside a chart the file holds takes what that chart states and nothing it leaves unsaid: its title in the
// face, weight and size it states, none where it states none, as one reader draws an unsaid title bold and the next
// plain; its series' colours by place, those past its own told from them; its legend's side, its gridlines' line and how
// close its bars stand. In workbooks and in decks.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withChartXml } from "./testing/chart-xml.ts";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const OLD = "Kites flown";
const NEW = "Kites mended";

/** Sheet "Kites": kites by month in three yards, with a column chart of the first two as `edit` leaves it. */
function kites(edit: (xml: string) => string): Uint8Array {
  const s = new XSheet("Kites");
  s.line(1, 1, ["Month", "Dune", "Cliff", "Pier"].map((v) => ({ v })));
  const rows: [string, number, number, number][] = [
    ["May", 14, 9, 4],
    ["June", 21, 12, 7],
    ["July", 8, 17, 11],
  ];
  rows.forEach((r, i) => s.line(i + 2, 1, r.map((v) => ({ v }))));
  s.chart = {
    title: OLD,
    from: [5, 0],
    to: [11, 14],
    series: ["B", "C"].map((c) => ({ name: `Kites!$${c}$1`, cat: "Kites!$A$2:$A$4", val: `Kites!$${c}$2:$${c}$4` })),
    cache: [1, 2].map((k) => ({ cat: rows.map((r) => r[0]), val: rows.map((r) => Number(r[k])) })),
    fills: ["4472C4", "ED7D31"],
  };
  return withChartXml(writeXlsx({ title: "Kites", sheets: [s], names: [], date1904: false }), edit);
}

/** The text of the chart part titled `title`. */
function partOf(file: string, title: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet", "presentation"]);
  if (!opened.ok) throw new Error("the file does not open");
  const texts = packageParts(opened.doc).flatMap((p) => {
    const x = /^\/(?:xl|ppt)\/charts\/chart\d+\.xml$/u.test(p.name) ? partXml(opened.doc, p.name) : undefined;
    return x?.ok === true ? [x.xml.text] : [];
  });
  const made = texts.find((t) => t.includes(`>${title}<`));
  if (made === undefined) throw new Error(`no chart titled ${title}`);
  return made;
}

/** A new chart under the workbook's own, saved: `chart: <line>`; its part's text. */
async function sheetChart(bytes: Uint8Array, line: string): Promise<string> {
  const file = written("Kites.xlsx", bytes);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "charts.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nchart: ${line}\n`);
  const save = await runAo(["save", file], NO_RENDERER);
  expect(save.exit, save.text).toBe(0);
  return partOf(file, NEW);
}

/** A new chart on the deck's slide beside its first chart as `edit` leaves it, saved; its part's text. */
async function deckChart(edit: (xml: string) => string, line: string): Promise<string> {
  const file = written("Deck.pptx", withChartXml(generatedDeck("briefing.12"), edit));
  await ao("open", file);
  pieceAdded(file, 5, line);
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  return partOf(file, NEW);
}

const THREE = `column "${NEW}" · at E20:L36 · categories A2:A4 · series B2:B4 named B1 · series C2:C4 named C1 · series D2:D4 named D1`;
const SLIDE = `chart column · x 1.00 y 4.60 w 5.00 h 2.40\n  title: ${NEW}\n  categories: May · June\n  series "Dune": 14 · 21\n  series "Cliff": 9 · 12\n  series "Pier": 4 · 7`;

const title = (xml: string): string => /<c:title>.*?<\/c:title>/su.exec(xml.split("<c:plotArea>")[0] ?? "")?.[0] ?? "";
/** The colour of each series' own fill. */
const fills = (xml: string): string[] =>
  [...xml.matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map(([ser]) => /<c:spPr><a:solidFill><a:\w+ val="(\w+)"/u.exec(ser)?.[1] ?? "none");

/** Two series' fills said as `one` and `two`. */
const inked =
  (one: string, two: string) =>
  (xml: string): string => {
    const own = [one, two];
    let k = 0;
    return xml.replace(/(<c:order val="\d"\/>(?:<c:tx>.*?<\/c:tx>)?)(?:<c:spPr>.*?<\/c:spPr>)?/gsu, (_, head: string) => {
      const c = own[k++];
      return `${head}${c === undefined ? "" : `<c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill></c:spPr>`}`;
    });
  };

describe("a new chart beside one whose title states no size or weight", () => {
  const bare = (xml: string): string => xml.replace(/<a:rPr[^>]*?(\/>|>.*?<\/a:rPr>)/su, '<a:rPr lang="en-GB"/>');
  it("states none either, in a workbook", async () => {
    const xml = await sheetChart(kites((x) => x.replace("<c:chart>", "<c:roundedCorners val=\"0\"/><c:chart>")), THREE);
    expect(title(xml)).not.toMatch(/\b(?:sz|b)="/u);
  });
  it("states none either, in a deck", async () => {
    const xml = await deckChart((x) => inked("4472C4", "ED7D31")(bare(x)), SLIDE);
    expect(title(xml)).not.toMatch(/\b(?:sz|b)="/u);
  });
});

describe("a new chart beside one whose series have colours of their own", () => {
  it("draws its series in them by place, and one more in a colour told from both, in a workbook", async () => {
    const [one, two, three] = fills(await sheetChart(kites(inked("9E2A2B", "335C67")), THREE));
    expect([one, two]).toEqual(["9E2A2B", "335C67"]);
    expect(["9E2A2B", "335C67", "none", undefined]).not.toContain(three);
  });
  it("draws its series in them by place, and one more in a colour told from both, in a deck", async () => {
    const [one, two, three] = fills(await deckChart(inked("9E2A2B", "335C67"), SLIDE));
    expect([one, two]).toEqual(["9E2A2B", "335C67"]);
    expect(["9E2A2B", "335C67", "none", undefined]).not.toContain(three);
  });
  it("takes no colour from a series that has a point picked out over grey", async () => {
    const marked = (xml: string): string =>
      inked("BFBFBF", "335C67")(xml).replace(
        /(<c:spPr><a:solidFill><a:srgbClr val="BFBFBF"\/><\/a:solidFill><\/c:spPr>)/u,
        '$1<c:invertIfNegative val="0"/><c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="9E2A2B"/></a:solidFill></c:spPr></c:dPt>',
      );
    const [one, two] = fills(await sheetChart(kites(marked), THREE));
    expect(one).not.toBe("BFBFBF");
    expect(two).toBe("335C67");
  });
});

describe("a new chart beside one with a legend at the right, dashed gridlines and bars well apart", () => {
  const dressed = (xml: string): string =>
    xml
      .replace(/<c:legend>.*?<\/c:legend>/su, "")
      .replace("</c:plotArea>", '</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>')
      .replace(/<c:(gapWidth|overlap) val="[^"]*"\/>/gu, "")
      .replace("</c:ser><c:axId", '</c:ser><c:gapWidth val="220"/><c:axId')
      .replace(/<c:majorGridlines\/>|<c:majorGridlines>.*?<\/c:majorGridlines>/gsu, "")
      .replace(
        /(<c:valAx>.*?<c:axPos val="\w"\/>)/su,
        '$1<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="C9B79C"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:majorGridlines>',
      );
  const looked = (xml: string): unknown => ({
    legend: /<c:legendPos val="(\w+)"/u.exec(xml)?.[1],
    gap: /<c:gapWidth val="(\d+)"/u.exec(xml)?.[1],
    overlap: /<c:overlap/u.test(xml),
    grid: /<c:majorGridlines>.*?<\/c:majorGridlines>/su.exec(xml)?.[0].replace(/<\/?[^>]*>/gu, (m) => (/srgbClr|prstDash|a:ln /u.test(m) ? m : "")),
  });
  const SAME = { legend: "r", gap: "220", overlap: false, grid: '<a:ln w="6350"><a:srgbClr val="C9B79C"/><a:prstDash val="dash"/>' };
  it("has them the same, in a workbook", async () => {
    expect(looked(await sheetChart(kites(dressed), THREE))).toEqual(SAME);
  });
  it("has them the same, in a deck", async () => {
    expect(looked(await deckChart(dressed, SLIDE))).toEqual(SAME);
  });
});

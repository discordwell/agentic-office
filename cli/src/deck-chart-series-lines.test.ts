// A chart's series lines in its slide's file: a line deleted takes its own series out and leaves the others their
// colours, points and labels; lines that change places move their series whole, its workbook's column with it; a new
// line between two is a series there; a series renamed where it stands stays the one it is.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { cellText } from "@agentic-office/service/ao/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const PEAT = '  series "Peat": 4 · 7 · 9 · colour 7A1F2B';
const SILT = '  series "Silt": 2 · 5 · 6 · colour accent5';
const MARL = '  series "Marl": 3 · 1 · 8 · colour 1D6B45';

const SHOW =
  '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';
const LABELS = `<c:dLbls><c:dLbl><c:idx val="0"/><c:dLblPos val="inEnd"/>${SHOW}</c:dLbl>${SHOW}</c:dLbls>`;

/**
 * A deck whose second slide has a chart of three series, each with a look no line shows: a point of its own colour
 * (0A0A01, 0A0A02, 0A0A03), a dash of its own on its outline, and its values written at its points, the first's above.
 */
async function charted(): Promise<string> {
  const lines = ["content: chart column", "  categories: May · June · July", PEAT, SILT, MARL, "  alt: Depths"];
  const slide = ['# slide · layout "Title and Content"', "title: Depths by month", ...lines].join("\n");
  const { file: plain } = await newDeck(slide);
  const dashes = ["dash", "dot", "lgDash"];
  let k = 0;
  const looked = withChartXml(new Uint8Array(readFileSync(plain)), (xml) =>
    xml.replace(/<c:dLbls>.*?<\/c:dLbls>/gsu, "").replace(/(<c:ser>.*?<c:spPr>.*?)(<\/c:spPr>)(<c:invertIfNegative [^>]*>)?/gsu, (_, a: string, b: string, c = "") => {
      const ln = `<a:ln><a:prstDash val="${dashes[k++] ?? ""}"/></a:ln>`;
      const point = `<c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="0A0A0${k}"/></a:solidFill></c:spPr></c:dPt>`;
      return `${a.replace(/<a:ln\b.*?<\/a:ln>/su, "")}${ln}${b}${String(c)}${point}${LABELS}`;
    }),
  );
  const file = written("Bog looked.pptx", looked);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** The chart's series in the order the part holds them: name, colour, dash, second point's colour, values. */
const sers = (file: string): string[] =>
  [...chartXmlOf(file).matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map(([s], i) => {
    const one = (re: RegExp): string => re.exec(s)?.[1] ?? "-";
    expect(one(/<c:order val="(\d+)"/u)).toBe(String(i));
    const values = [...one(/<c:val>(.*?)<\/c:val>/su).matchAll(/<c:v>([^<]*)/gu)].map((m) => m[1]);
    const look = [/<c:spPr>.*?val="([^"]*)"/su, /<a:prstDash val="([^"]*)"/u, /<c:dPt>.*?Clr val="([^"]*)"/su];
    return [one(/<c:tx>.*?<c:v>([^<]*)/su), ...look.map(one), values.join(" ")].join(" · ");
  });

const PEATS = "Peat · 7A1F2B · dash · 0A0A01 · 4 7 9";
const SILTS = "Silt · accent5 · dot · 0A0A02 · 2 5 6";
const MARLS = "Marl · 1D6B45 · lgDash · 0A0A03 · 3 1 8";

/** The rows of the chart's own workbook. */
function rows(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.reason);
  const part = packageParts(opened.doc).find((p) => p.name.endsWith(".xlsx"))?.name;
  const bytes = part === undefined ? undefined : partBytes(opened.doc, part);
  if (bytes?.ok !== true) throw new Error("the chart has no workbook");
  const m = modelOf(bytes.bytes);
  if (typeof m === "string") throw new Error(m);
  return [1, 2, 3, 4].map((row) =>
    [1, 2, 3, 4, 5]
      .map((col) => m.model.sheets[0]?.cells.get(row, col))
      .map((c) => (c === undefined ? "" : cellText(c, m.model)))
      .join(" ")
      .trim(),
  );
}

/** The slide's series lines rewritten by `to`, then a save that writes all of it, and a second with nothing left. */
async function saved(file: string, to: (lines: string[]) => string[]): Promise<string> {
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => l.startsWith("  series "));
  const had = lines.filter((l) => l.startsWith("  series "));
  expect(had).toHaveLength(3);
  lines.splice(at, had.length, ...to(had));
  writeFileSync(path, lines.join("\n"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return s.text;
}

describe("a chart's series lines", () => {
  it("leave the others their colours, points and dashes when the first is deleted", async () => {
    const file = await charted();
    expect(sers(file)).toEqual([PEATS, SILTS, MARLS]);
    expect(await saved(file, (l) => l.slice(1))).toContain('series "Peat" removed');
    expect(sers(file)).toEqual([SILTS, MARLS]);
    expect(rows(file)).toEqual(["Silt Marl", "May 2 3", "June 5 1", "July 6 8"]);
  });

  it("move their series whole when two change places, a value changed with them", async () => {
    const file = await charted();
    const receipt = await saved(file, ([p = "", s = "", m = ""]) => [m, s, p.replace("4 · 7", "4 · 6")]);
    expect(receipt).toContain('series "Peat" set to 4 · 6 · 9; series put in the order "Marl", "Silt", "Peat"');
    expect(sers(file)).toEqual([MARLS, SILTS, PEATS.replace("4 7", "4 6")]);
    expect(rows(file)).toEqual(["Marl Silt Peat", "May 3 2 4", "June 1 5 6", "July 8 6 9"]);
  });

  it("put a new series where its line stands, and keep the look of one renamed beside it", async () => {
    const file = await charted();
    await saved(file, ([p = "", s = "", m = ""]) => [p, '  series "Loam": 5 · 5 · 5 · colour accent2', s, m]);
    const [first, loam, ...rest] = sers(file);
    expect([first, ...rest]).toEqual([PEATS, SILTS, MARLS]);
    expect(loam).toMatch(/^Loam · accent2 · .* · - · 5 5 5$/u);
    expect(rows(file)[0]).toBe("Peat Loam Silt Marl");
  });

  it("write the values of a new series too where every other writes its own, in the format the save sets", async () => {
    const file = await charted();
    const slide = slidePath(file, 2);
    const text = readFileSync(slide, "utf8").replace(/^ {2}number format: .*\n/mu, "");
    writeFileSync(slide, text.replace(/^ {2}alt: /mu, "  number format: 0.0\n$&"));
    await saved(file, (l) => [...l, '  series "Loam": 5 · 5 · 5']);
    const labels = [...chartXmlOf(file).matchAll(/<c:dLbls>.*?<\/c:dLbls>/gsu)].map((m) => m[0]);
    expect(labels).toHaveLength(4);
    expect(labels.map((l) => /formatCode="0\.0"/u.test(l))).toEqual([true, true, true, true]);
    expect(labels.map((l) => l.includes("<c:dLbl>"))).toEqual([true, true, true, false]);
  });

  it("keep the look of a series renamed in the save that takes another out", async () => {
    const file = await charted();
    const receipt = await saved(file, ([, s = "", m = ""]) => [s, m.replace("Marl", "Marl bed")]);
    expect(receipt).toContain('series name: "Marl" → "Marl bed"');
    expect(sers(file)).toEqual([SILTS, MARLS.replace("Marl", "Marl bed")]);
  });
});

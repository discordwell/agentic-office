// The series parts of a workbook chart's line in charts.md: one taken off takes its own series out and leaves the
// others their colours and points, parts that change places move their series whole, and one added later draws in a
// colour no other series has, also after one was taken out. A chart led on by a column, each series to cells another
// had, is new data in the same places: every look stays where it was drawn.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { bookFile } from "./testing/books.ts";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const PEAT = "series Depths!B2:B4 named Depths!B1";
const SILT = "series Depths!C2:C4 named Depths!C1";
const MARL = "series Depths!D2:D4 named Depths!D1";

/** Sheet "Depths" with a chart of three series, each with a point in a colour of its own: 0A0A01, 0A0A02, 0A0A03. */
async function charted(): Promise<string> {
  const s = new XSheet("Depths");
  s.line(1, 1, [{ v: "Month" }, { v: "Peat" }, { v: "Silt" }, { v: "Marl" }]);
  s.line(2, 1, [{ v: "May" }, { v: 4 }, { v: 2 }, { v: 3 }]);
  s.line(3, 1, [{ v: "June" }, { v: 7 }, { v: 5 }, { v: 1 }]);
  s.line(4, 1, [{ v: "July" }, { v: 9 }, { v: 6 }, { v: 8 }]);
  const plain = bookFile("Bog.xlsx", [s]);
  await ao("open", plain);
  const path = join(`${plain}.ao`, "charts.md");
  const line = `chart: column "Depths" · at F2:M18 · categories A2:A4 · ${PEAT} · ${SILT} · ${MARL}`;
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n## Depths\n${line}\n`);
  expect((await ao("save", plain)).exit).toBe(0);
  let k = 0;
  const looked = withChartXml(new Uint8Array(readFileSync(plain)), (xml) =>
    xml.replace(/<c:cat>/gu, (cat) => {
      const fill = `<a:solidFill><a:srgbClr val="0A0A0${++k}"/></a:solidFill>`;
      return `<c:dPt><c:idx val="1"/><c:spPr>${fill}</c:spPr></c:dPt>${cat}`;
    }),
  );
  const file = written("Bog looked.xlsx", looked);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** The chart's series in the order the part holds them: name, colour, second point's colour, values. */
const sers = (file: string): string[] =>
  [...chartXmlOf(file).matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map(([s]) => {
    const one = (re: RegExp): string => re.exec(s)?.[1] ?? "-";
    const values = [...one(/<c:val>(.*?)<\/c:val>/su).matchAll(/<c:v>([^<]*)/gu)].map((m) => m[1]);
    const look = [/<c:spPr>.*?val="([^"]*)"/su, /<c:dPt>.*?Clr val="([^"]*)"/su].map(one);
    return [one(/<c:tx>.*?<c:v>([^<]*)/su), ...look, values.join(" ")].join(" · ");
  });

const numbers = (file: string, tag: "idx" | "order"): string[] =>
  [...chartXmlOf(file).matchAll(new RegExp(`<c:ser>.*?<c:${tag} val="(\\d+)"`, "gsu"))].map((m) => m[1] ?? "");

/** The chart's line rewritten by `to`, then a save that writes it, and a second with nothing left; what the first said. */
async function saved(file: string, to: (line: string) => string): Promise<string> {
  const path = join(`${file}.ao`, "charts.md");
  const text = readFileSync(path, "utf8");
  const now = text.replace(/^chart 1: .*$/mu, to);
  expect(now).not.toBe(text);
  writeFileSync(path, now);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return s.text;
}

describe("a workbook chart's series", () => {
  it("keep their colours and points when the first is taken off, and one added then has a colour of its own", async () => {
    const file = await charted();
    const [peat = "", silt, marl] = sers(file);
    expect(peat).toMatch(/^Peat · \S+ · 0A0A01 · 4 7 9$/u);
    await saved(file, (l) => l.replace(` · ${PEAT}`, ""));
    expect(sers(file)).toEqual([silt, marl]);
    await saved(file, (l) => l.replace(MARL, `${MARL} · ${PEAT}`));
    expect(sers(file)).toEqual([silt, marl, peat.replace("0A0A01", "-")]);
    expect(new Set(numbers(file, "idx")).size).toBe(3);
    expect(numbers(file, "order")).toEqual(["0", "1", "2"]);
  });

  it("move whole when two change places, with a stacking asked in the same save", async () => {
    const file = await charted();
    const [peat, silt, marl] = sers(file);
    await saved(file, (l) => `${l.replace(PEAT, "x").replace(MARL, PEAT).replace("x", MARL)} · stacked`);
    expect(sers(file)).toEqual([marl, silt, peat]);
    expect(numbers(file, "order")).toEqual(["0", "1", "2"]);
    expect(chartXmlOf(file)).toMatch(/<c:overlap val="100"\/>/u);
  });

  it("stay the ones their names' cells say when every range is given anew and the first is taken off", async () => {
    const file = await charted();
    const [, silt, marl] = sers(file);
    await saved(file, (l) => l.replace(` · ${PEAT}`, "").replace(/(\w)2:\w4/gu, (_, c: string) => `${c}2:${c}3`));
    expect(sers(file)).toEqual([silt?.replace(" 6", ""), marl?.replace(" 8", "")]);
  });

  it("stay at their places when the chart is led on by a column, and the receipt says so", async () => {
    const file = await charted();
    const path = join(`${file}.ao`, "charts.md");
    const text = readFileSync(path, "utf8");
    writeFileSync(path, text.replace(` · ${MARL}`, ""));
    expect((await ao("save", file)).exit).toBe(0);
    const [peat = "", silt = ""] = sers(file);
    const said = await saved(file, (l) => l.replace(SILT, MARL).replace(PEAT, SILT));
    expect(sers(file)).toEqual([
      silt.replace(/ · .* · /u, () => ` · ${peat.split(" · ").slice(1, 3).join(" · ")} · `),
      `Marl · ${silt.split(" · ").slice(1, 3).join(" · ")} · 3 1 8`,
    ]);
    expect(said).toContain("new data in the same places, so labels, colours, lines and marks stay with the place");
    const back = await saved(file, (l) => l.replace(` · ${SILT}`, ""));
    expect(back).toContain("the look of each series that stays goes with its name");
  });
});

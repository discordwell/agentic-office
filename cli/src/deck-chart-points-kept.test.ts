// A standing chart's line shows each value as its number format draws it, rounded or with a unit beside it. A point the
// save does not change keeps the number the file holds, in the chart and in its own workbook, whatever else changes: a
// value beside it, a category more, the categories' order. A value typed in the form the line shows is that number.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { cellText } from "@agentic-office/service/ao/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

/** A chart of these values in this format on slide 2; its series line as the folder shows it. */
async function charted(values: string, format: string): Promise<{ file: string; line: string }> {
  const { file } = await newDeck(
    [
      '# slide · layout "Title and Content"',
      "title: Cupping of the boards",
      "content: chart column",
      "  categories: Hazel · Medlar · Quince",
      `  series "Cupping": ${values}`,
      `  number format: ${format}`,
      "  alt: Cupping",
    ].join("\n"),
  );
  return { file, line: /^ {2}series "Cupping": (.*?) · colour/mu.exec(readFileSync(slidePath(file, 2), "utf8"))?.[1] ?? "" };
}

const numbers = (file: string): number[] => {
  const val = /<c:val>.*?<\/c:val>/su.exec(chartXmlOf(file))?.[0] ?? "";
  return [...val.matchAll(/<c:v>([^<]*)<\/c:v>/gu)].map((m) => Number(m[1]));
};

/** The number each cell of the chart's own workbook holds under its series' name. */
function booked(file: string): number[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.reason);
  const part = packageParts(opened.doc).find((p) => p.name.endsWith(".xlsx"))?.name;
  const bytes = part === undefined ? undefined : partBytes(opened.doc, part);
  if (bytes?.ok !== true) throw new Error("the chart has no workbook");
  const m = modelOf(bytes.bytes);
  if (typeof m === "string") throw new Error(m);
  const cells = [2, 3, 4, 5].map((row) => m.model.sheets[0]?.cells.get(row, 2));
  return cells.flatMap((c) => (c === undefined ? [] : [Number(cellText(c, m.model).replace(/,/gu, ""))]));
}

async function saved(file: string): Promise<string> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return s.text;
}

const series = (file: string, from: string, to: string): void =>
  edit(file, 2, /^ {2}series "Cupping"/u, (l) => l.replace(from, to));
const names = (file: string, to: string): void =>
  edit(file, 2, /^ {2}categories: /u, () => `  categories: ${to}`);

describe("the points of a chart drawn in whole percentages", () => {
  const VALUES = "0.0634 · 0.0952 · 0.0418";

  it("keep their numbers when one beside them changes", async () => {
    const { file, line } = await charted(VALUES, "0%");
    expect(line).toBe("6% · 10% · 4%");
    series(file, "10%", "12%");
    expect(await saved(file)).toContain('series "Cupping" set to 6% · 12% · 4%');
    expect(numbers(file)).toEqual([0.0634, 0.12, 0.0418]);
    expect(booked(file)).toEqual([0.0634, 0.12, 0.0418]);
  });

  it("keep their numbers under their own names when a category comes and two change places", async () => {
    const { file } = await charted(VALUES, "0%");
    names(file, "Quince · Hazel · Hornbeam · Medlar");
    series(file, "6% · 10% · 4%", "4% · 6% · 8% · 10%");
    await saved(file);
    expect(numbers(file)).toEqual([0.0418, 0.0634, 0.08, 0.0952]);
  });

  it("keep their numbers when a category beside a changed value takes another name", async () => {
    const { file } = await charted(VALUES, "0%");
    names(file, "Hazel · Medlar tree · Quince");
    series(file, "6%", "7%");
    await saved(file);
    expect(numbers(file)).toEqual([0.07, 0.0952, 0.0418]);
  });
});

describe("a value typed in the form its line shows", () => {
  it.each([
    ['0" kg"', "40 · 55 · 62", "40 kg · 55 kg · 62 kg", "55 kg", "57 kg", [40, 57, 62]],
    ['"kr "#,##0', "1200 · 1300 · 1400", "kr 1,200 · kr 1,300 · kr 1,400", "kr 1,300", "kr 1,350", [1200, 1350, 1400]],
    ['#,##0,"k"', "40200 · 55100 · 62900", "40k · 55k · 63k", "55k", "57k", [40200, 57000, 62900]],
    ['0.0,,"m"', "1240000 · 2300000 · 3150000", "1.2m · 2.3m · 3.2m", "2.3m", "4.35m", [1240000, 4350000, 3150000]],
    ["#,##0;(#,##0)", "-40 · 55 · -62", "(40) · 55 · (62)", "55", "(57)", [-40, -57, -62]],
  ] as const)("in %s is that number", async (format, values, line, from, to, after) => {
    const now = await charted(values, format);
    expect(now.line).toBe(line);
    series(now.file, from, to);
    await saved(now.file);
    expect(numbers(now.file)).toEqual(after);
  });

  it("is that number with its unit left out, and nothing is said of it", async () => {
    const { file } = await charted("40 · 55 · 62", '0" kg"');
    series(file, "55 kg", "57");
    expect(await saved(file)).not.toContain("drawn as");
    expect(numbers(file)).toEqual([40, 57, 62]);
  });

  it("is that number on a new chart too", async () => {
    const { file } = await charted("40 kg · 55 kg · 62 kg", '0" kg"');
    expect(numbers(file)).toEqual([40, 55, 62]);
  });
});

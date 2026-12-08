// A chart's values written with "%" in the save that sets a percent code are hundredths, as "40%" typed into a cell
// drawn in 0% is in Excel: the chart draws them as written, whatever code it had before. The read-back after a save
// names a value drawn otherwise than written also when the same save sets the code.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { cacheFormats, chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** briefing.12's chart, of series "Revenue" and "Cost", is on slide 6 (the generator's cycle). */
const CHART = 6;
const SERIES = /^ {2}series "Revenue": (.+?)((?: · colour [^·]*)?)$/mu;
const FORMAT = /^ {2}number format: .*$/mu;
const PERCENTS = "40% · 41% · 42% · 43%";

/** The first series' cached values. */
const revenue = (xml: string): number[] => {
  const ser = /<c:ser>.*?<\/c:ser>/su.exec(xml)?.[0] ?? "";
  const val = /<c:val>.*?<\/c:val>/su.exec(ser)?.[0] ?? "";
  return [...val.matchAll(/<c:v>([^<]*)<\/c:v>/gu)].map((m) => Number(m[1]));
};

/** briefing.12 with its chart's caches in `cache` (null: General), Revenue and the code set in one save. */
async function savedWith(
  cache: string | null,
  values: string,
  code: string,
): Promise<{ exit: number; text: string; file: string }> {
  const bytes = generatedDeck("briefing.12");
  const own = `<c:formatCode>${cache ?? "General"}</c:formatCode>`;
  const file = written(
    "Deck.pptx",
    cache === null
      ? bytes
      : withChartXml(bytes, (x) => x.replaceAll("<c:formatCode>General</c:formatCode>", own)),
  );
  await ao("open", file);
  const line = `  number format: ${code}`;
  edit(file, CHART, SERIES, (l) =>
    l.replace(SERIES, (_, _v, colour: string) => `  series "Revenue": ${values}${colour}`),
  );
  // The chart's line where it shows one, else a new one under its last series.
  if (FORMAT.test(readFileSync(slidePath(file, CHART), "utf8")))
    edit(file, CHART, FORMAT, () => line);
  else edit(file, CHART, /^ {2}series "Cost": /u, (l) => `${l}\n${line}`);
  const save = await ao("save", file);
  return { exit: save.exit, text: save.text, file };
}

describe("a chart's values written with % in the save that sets a percent code", () => {
  it.each([
    ["General", null],
    ["whole numbers", "#,##0"],
  ] as const)("are hundredths, drawn as written, on a chart in %s", async (_, cache) => {
    const { exit, file } = await savedWith(cache, PERCENTS, "0%");
    const text = readFileSync(slidePath(file, CHART), "utf8");
    const xml = chartXmlOf(file);
    expect({
      exit,
      caches: [...new Set(cacheFormats(xml))],
      revenue: revenue(xml),
      drawn: SERIES.exec(text)?.[1],
    }).toEqual({
      exit: 0,
      caches: ["0%"],
      revenue: [0.4, 0.41, 0.42, 0.43],
      drawn: PERCENTS,
    });
  });
});

describe("a chart's values read back after the save that sets its code", () => {
  it("names a series whose values were written with a % the code does not draw", async () => {
    const { text } = await savedWith(null, PERCENTS, "0");
    const said = text.split("\n").find((l) => l.includes('series "Revenue": written as')) ?? "";
    expect(said).toContain("drawn as 40 · 41 · 42 · 43");
    expect(said).toContain("number format 0");
  });
});

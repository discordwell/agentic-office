// A chart's number format on its `number format:` line, on charts as PowerPoint writes them: the values' own code in
// their caches, a fixed code on the value axis or on the data labels, or none. PowerPoint draws an axis or labels
// linked to their source in the caches' code, and fixed ones in their own (ECMA-376 Part 1, c:numFmt sourceLinked).
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import {
  axisFormat,
  cacheFormats,
  chartXmlOf,
  labelFormats,
  withChartXml,
} from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** briefing.12's chart, of series "Revenue" and "Cost", is on slide 6 (the generator's cycle). */
const CHART = 6;
const FORMAT = /^ {2}number format: (.*)$/mu;
/** A series' line, its values apart from the `· colour` it ends with. */
const SERIES = /^ {2}series "Revenue": (.+?)(?: · colour [^·]*)?$/mu;
const attr = (code: string): string => code.replaceAll('"', "&quot;");

const SHOW = (val: 0 | 1): string =>
  `<c:showLegendKey val="0"/><c:showVal val="${val}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>`;
/** A series' data labels as PowerPoint writes them, with a fixed code or linked to the values' own. */
const labels = (code: string | null): string =>
  `<c:dLbls>${code === null ? "" : `<c:numFmt formatCode="${attr(code)}" sourceLinked="0"/>`}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:dLblPos val="outEnd"/>${SHOW(1)}<c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:showLeaderLines val="1"/></c:ext></c:extLst></c:dLbls>`;

interface Look {
  readonly cache?: string;
  readonly axis?: string;
  /** Each series' labels, in order: a fixed code, or null for labels linked to the values' own. */
  readonly labels?: readonly (string | null)[];
}

/** briefing.12 with its chart's caches, value axis and labels as PowerPoint writes them for `look`. */
function deckWith(look: Look): string {
  const bytes = generatedDeck("briefing.12");
  if (look.cache === undefined && look.axis === undefined && look.labels === undefined)
    return written("Deck.pptx", bytes);
  return written(
    "Deck.pptx",
    withChartXml(bytes, (xml) => {
      let k = 0;
      const own = look.cache ?? "General";
      // An axis linked to its source carries the source's code, as PowerPoint writes it.
      const axis = `<c:numFmt formatCode="${attr(look.axis ?? own)}" sourceLinked="${look.axis === undefined ? 1 : 0}"/>`;
      const plot = look.labels === undefined ? "" : `<c:dLbls>${SHOW(0)}</c:dLbls>`;
      return xml
        .replaceAll(
          "<c:formatCode>General</c:formatCode>",
          () => `<c:formatCode>${own}</c:formatCode>`,
        )
        .replace(
          '<c:axPos val="l"/>',
          (m) =>
            `${m}${axis}<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>`,
        )
        .replaceAll('<c:invertIfNegative val="0"/>', (m) => {
          const code = look.labels?.[k++];
          return code === undefined ? m : `${m}${labels(code)}`;
        })
        .replace("<c:gapWidth", (m) => `${plot}${m}`);
    }),
  );
}

/** The code PowerPoint draws a part in: its own fixed code, else the values' own. */
const drawn = (part: string, own: string): string =>
  part === "none" || part.endsWith("|1") ? own : part.slice(0, part.lastIndexOf("|"));

describe("a chart's `number format:` line", () => {
  it("shows the values' own code, and a value axis or data labels drawn in another, as PowerPoint writes each", async () => {
    const lineOf = async (look: Look): Promise<string | null> => {
      const file = deckWith(look);
      await ao("open", file);
      return FORMAT.exec(readFileSync(slidePath(file, CHART), "utf8"))?.[1] ?? null;
    };
    expect({
      none: await lineOf({}),
      cache: await lineOf({ cache: "$#,##0.00" }),
      axis: await lineOf({ axis: "$#,##0.0" }),
      labels: await lineOf({ labels: ["0.0", null] }),
    }).toEqual({
      none: null,
      cache: "$#,##0.00",
      axis: "General · value axis $#,##0.0",
      labels: "General · data labels 0.0",
    });
  });

  it("sets one code on the caches, the value axis and every data label that draws values", async () => {
    const file = deckWith({ axis: "0.0", labels: ["0.00", null] });
    await ao("open", file);
    const shown = FORMAT.test(readFileSync(slidePath(file, CHART), "utf8"));
    const at = shown ? FORMAT : /^ {2}series "Cost": /u;
    edit(file, CHART, at, (l) => `${shown ? "" : `${l}\n`}  number format: $#,##0.00`);
    const save = await ao("save", file);
    const xml = chartXmlOf(file);
    const [own = ""] = cacheFormats(xml);
    const text = readFileSync(slidePath(file, CHART), "utf8");
    expect({
      exit: save.exit,
      caches: [...new Set(cacheFormats(xml))],
      axis: drawn(axisFormat(xml), own),
      // Each series' labels, then the plot's, which draw no values and keep their own.
      labels: labelFormats(xml).map((l, i, all) => (i === all.length - 1 ? l : drawn(l, own))),
      line: FORMAT.exec(text)?.[1],
      revenue: /^\$\d\.\d\d$/u.test(SERIES.exec(text)?.[1]?.split(" · ")[0] ?? ""),
    }).toEqual({
      exit: 0,
      caches: ["$#,##0.00"],
      axis: "$#,##0.00",
      labels: ["$#,##0.00", "$#,##0.00", "none"],
      line: "$#,##0.00",
      revenue: true,
    });
  });

  it("keeps a series' numbers when its values carry a % the code writes as a sign, not a hundredth", async () => {
    const file = deckWith({ cache: '0.00"%"' });
    await ao("open", file);
    const was = (SERIES.exec(readFileSync(slidePath(file, CHART), "utf8"))?.[1] ?? "").split(" · ");
    edit(
      file,
      CHART,
      SERIES,
      () => `  series "Revenue": ${["9.99%", ...was.slice(1)].join(" · ")}`,
    );
    await ao("save", file);
    const first = /<c:numCache>.*?<\/c:numCache>/su.exec(chartXmlOf(file))?.[0] ?? "";
    const values = [...first.matchAll(/<c:v>([^<]*)<\/c:v>/gu)].map((m) => Number(m[1]));
    expect(values).toEqual([9.99, ...was.slice(1).map((v) => Number(v.replace("%", "")))]);
  });
});

/** A bar chart of whole numbers whose title and categories carry each change as a "%", which its words then draw. */
const NEW_CHART = [
  "chart bar",
  "  title: All services: 19,114 in 2025-26 and 23,128 in 2026-27 (+21%)",
  "  categories: Dial-a-ride (+8%) · Car scheme (+143%) · Shopmobility (−8%) · Shuttle (new) · Group hire (+9%)",
  '  series "2025-26": 14210 · 612 · 3904 · (empty) · 388',
  '  series "2026-27": 15388 · 1486 · 3591 · 2240 · 423',
];

/** briefing.6 with slide 2's content piece given way to `lines`, which take its placeholder, saved. */
async function newChart(
  lines: readonly string[],
): Promise<{ file: string; text: string; head: string }> {
  const file = written("Deck.pptx", generatedDeck("briefing.6"));
  await ao("open", file);
  const path = slidePath(file, 2);
  const was = readFileSync(path, "utf8").split("\n");
  const at = was.findIndex((l) => /^\{[a-z0-9]+\} content\b/u.test(l));
  const end = was.findIndex((l, i) => i > at && !l.startsWith(" "));
  writeFileSync(path, [...was.slice(0, at), ...lines, ...was.slice(end)].join("\n"));
  const head = (await ao("save", file)).text.split("\n")[0] ?? "";
  return { file, text: readFileSync(slidePath(file, 2), "utf8"), head };
}

describe("a new chart's `number format:` line", () => {
  it("draws the chart's values in the code written, whatever its words say", async () => {
    const { file, text } = await newChart([...NEW_CHART, "  number format: #,##0"]);
    expect({
      caches: [...new Set(cacheFormats(chartXmlOf(file)))],
      line: FORMAT.exec(text)?.[1],
      series: /^ {2}series "2025-26": (.+?)(?: · colour [^·]*)?$/mu.exec(text)?.[1],
    }).toEqual({
      caches: ["#,##0"],
      line: "#,##0",
      series: "14,210 · 612 · 3,904 · (empty) · 388",
    });
  });
});

describe("a chart's values read back after a save", () => {
  it("names the number format the chart draws them in, and its line, where it draws a sign not written", async () => {
    const { file, text, head } = await newChart(NEW_CHART);
    const path = slidePath(file, 2);
    // The values written again as whole numbers, with no "%", where the chart draws one.
    const plain = '  series "2025-26": 14210 · 612 · 3904 · (empty) · 388';
    writeFileSync(path, text.replace(/^ {2}series "2025-26": .*$/mu, plain));
    const save = await ao("save", file);
    const lines = readFileSync(path, "utf8").split("\n");
    const at = lines.findIndex((l) => FORMAT.test(l)) + 1;
    const said =
      save.text.split("\n").find((l) => l.includes('series "2025-26": written as')) ?? "";
    expect({
      made: head,
      drawn: said.includes("drawn as 14,210% · 612% · 3,904% · (empty) · 388%"),
      format: said.includes('number format #,##0"%"'),
      line: said.includes(
        `\`number format:\` line, ${path.slice(path.indexOf("slides/"))} line ${at}`,
      ),
      rewrite: said.includes("write the values as the chart draws them"),
    }).toEqual({
      made: "Saved Deck.pptx: 2 changes written.",
      drawn: true,
      format: true,
      line: true,
      rewrite: false,
    });
  });
});

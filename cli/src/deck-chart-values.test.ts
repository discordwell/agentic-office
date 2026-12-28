// A chart draws the values it was given: a number format, or a % typed with them, makes no other number of them, nor
// of a point that nobody changed.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { cellText } from "@agentic-office/service/ao/xlsx";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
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
import { newDeck } from "./testing/new-deck.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

describe("the number format line", () => {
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
  });

  /** A bar chart of whole numbers whose title and categories carry each change as a "%", which its words then draw. */
  const NEW_CHART = [
    "chart bar",
    "  title: All services: 18,942 in 2025-26 and 22,915 in 2026-27 (+21%)",
    "  categories: Night bus (+7%) · Bike share (+152%) · Park and ride (−6%) · Ferry (new) · School run (+9%)",
    '  series "2025-26": 13870 · 594 · 4127 · (empty) · 351',
    '  series "2026-27": 14841 · 1497 · 3879 · 2315 · 383',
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

  describe("a chart's values read back after a save", () => {
    it("names the number format the chart draws them in, and its line, where it draws a sign not written", async () => {
      const { file, text, head } = await newChart(NEW_CHART);
      const path = slidePath(file, 2);
      // The values written again as whole numbers, with no "%", where the chart draws one.
      const plain = '  series "2025-26": 13870 · 594 · 4127 · (empty) · 351';
      writeFileSync(path, text.replace(/^ {2}series "2025-26": .*$/mu, plain));
      const save = await ao("save", file);
      const lines = readFileSync(path, "utf8").split("\n");
      const at = lines.findIndex((l) => FORMAT.test(l)) + 1;
      const said =
        save.text.split("\n").find((l) => l.includes('series "2025-26": written as')) ?? "";
      expect({
        made: head,
        drawn: said.includes("drawn as 13,870% · 594% · 4,127% · (empty) · 351%"),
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
});

describe("a number format taken off", () => {
  const hauls = (): Uint8Array =>
    writePptx({
      title: "Marlpit loads",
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
              body: { paras: [{ runs: [{ text: "Marlpit loads" }] }] },
            },
            { kind: "chart", name: "Chart 2", box: box(0.9, 1.8, 11, 4.8), chart: 0 },
          ],
        },
      ],
      charts: [
        {
          title: "Loads hauled",
          categories: ["North pit", "East pit", "West pit"],
          series: [{ name: "Loads", values: [4125, 1800, 706] }],
        },
      ],
      media: [],
    });

  /** The slide's file with `edit` applied, saved: the receipt, and the folder's file after it. */
  async function saved(file: string, edit: (text: string) => string): Promise<{ out: string; now: string }> {
    const path = slidePath(file, 1);
    writeFileSync(path, edit(readFileSync(path, "utf8")));
    const out = (await ao("save", file)).text;
    return { out, now: readFileSync(path, "utf8") };
  }

  const codes = (file: string): string[] =>
    [...chartXmlOf(file).matchAll(/formatCode="([^"]*)"|<c:formatCode>([^<]*)<\/c:formatCode>/gu)].map(
      (m) => m[1] ?? m[2] ?? "",
    );

  it("takes a chart's number format off when its line is deleted", async () => {
    const file = written("Marlpit loads.pptx", hauls());
    await ao("open", file);
    const set = await saved(file, (t) => t.replace(/^( *)series "Loads": /mu, "$1number format: #,##0.00\n$1series \"Loads\": "));
    expect(set.now).toMatch(/^ *number format: #,##0\.00$/mu);
    expect(codes(file)).toContain("#,##0.00");
    const gone = await saved(file, (t) => t.replace(/^ *number format: #,##0\.00\n/mu, ""));
    expect(gone.out).not.toContain("Nothing to write");
    expect(gone.out).toMatch(/number format set to General/u);
    expect(gone.now).not.toMatch(/number format:/u);
    expect(codes(file)).not.toContain("#,##0.00");
  });
});

describe("points the save does not change", () => {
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
  });

  describe("a value typed in the form its line shows", () => {
    it.each([
      ['#,##0,"k"', "40200 · 55100 · 62900", "40k · 55k · 63k", "55k", "57k", [40200, 57000, 62900]],
      ["#,##0;(#,##0)", "-40 · 55 · -62", "(40) · 55 · (62)", "55", "(57)", [-40, -57, -62]],
    ] as const)("in %s is that number", async (format, values, line, from, to, after) => {
      const now = await charted(values, format);
      expect(now.line).toBe(line);
      series(now.file, from, to);
      await saved(now.file);
      expect(numbers(now.file)).toEqual(after);
    });
  });
});

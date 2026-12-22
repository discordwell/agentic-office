// A chart's colours and text sizes are those its lines give, and a new chart takes those of the deck's other chart.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { footerDeck, generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("sizes and colours on its lines", () => {
  /** briefing.12's chart is on slide 6, its table on slide 4 (the generator's cycle). */
  const CHART = 6;

  /** The XML of the deck's first chart part, or of slide n. */
  function xmlOf(file: string, n: number | "chart"): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    if (!deck.ok) throw new Error("the deck does not read");
    const part =
      n === "chart"
        ? deck.model.kept.find((k) => k.kind === "chart")?.part
        : deck.model.slides[n - 1]?.part;
    const x = part === undefined ? undefined : partXml(opened.doc, part);
    if (x === undefined || !x.ok) throw new Error(`${String(n)} does not read`);
    return x.xml.text;
  }

  /** Each element's text sizes in the chart part, in hundredths of a point. */
  function sizesIn(xml: string, el: string): string[] {
    const block = new RegExp(`<c:${el}>[\\s\\S]*?</c:${el}>`, "u").exec(xml)?.[0] ?? "";
    return [...block.matchAll(/\ssz="(\d+)"/gu)].map((m) => m[1] ?? "");
  }

  /** Slide n's file with each line `edit` gives, the rest as they were. */
  function rewrite(file: string, n: number, edit: (line: string) => string): void {
    const path = slidePath(file, n);
    writeFileSync(path, readFileSync(path, "utf8").split("\n").map(edit).join("\n"));
  }

  /** The chart's `text size:` line set to `sizes`: written where the folder shows one, else after its legend line. */
  function sizesSet(file: string, sizes: string): void {
    const has = /^ {2}text size: /mu.test(readFileSync(slidePath(file, CHART), "utf8"));
    rewrite(file, CHART, (l) => {
      if (/^ {2}text size: /u.test(l)) return `  text size: ${sizes}`;
      return !has && /^ {2}legend: /u.test(l) ? `${l}\n  text size: ${sizes}` : l;
    });
  }

  describe("a chart's text size on its `text size:` line", () => {
    it("writes each text's size in the chart's own part, and the folder shows the sizes it holds", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.12"));
      await ao("open", file);
      sizesSet(file, "title 28 pt · category axis 20 pt · value axis 16 pt · legend 20 pt");
      const save = await ao("save", file);
      const xml = xmlOf(file, "chart");
      const line = /^ {2}text size: (.+)$/mu.exec(readFileSync(slidePath(file, CHART), "utf8"))?.[1];
      expect({
        exit: save.exit,
        title: [...new Set(sizesIn(xml, "title"))],
        category: sizesIn(xml, "catAx"),
        value: sizesIn(xml, "valAx"),
        legend: sizesIn(xml, "legend"),
        line,
      }).toEqual({
        exit: 0,
        title: ["2800"],
        category: ["2000"],
        value: ["1600"],
        legend: ["2000"],
        line: "title 28 pt · category axis 20 pt · value axis 16 pt · legend 20 pt",
      });
    });
  });

  describe("a chart series' own colour on its series line", () => {
    it("writes a theme colour as the theme's and six hex digits as they are, each series its own", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.12"));
      await ao("open", file);
      let k = 0;
      rewrite(file, CHART, (l) => {
        if (!/^ {2}series "[^"]*": /u.test(l)) return l;
        k += 1;
        return `${l.replace(/ · colour [^·]*$/u, "")} · colour ${k === 1 ? "accent4" : "7B2D8E"}`;
      });
      const save = await ao("save", file);
      const fills = [...xmlOf(file, "chart").matchAll(/<c:ser>[\s\S]*?<\/c:ser>/gu)].map(
        (m) => /<c:spPr><a:solidFill>(<a:\w+ val="\w+"\/>)<\/a:solidFill>/u.exec(m[0])?.[1] ?? null,
      );
      expect({ exit: save.exit, series: k, fills }).toEqual({
        exit: 0,
        series: 2,
        fills: ['<a:schemeClr val="accent4"/>', '<a:srgbClr val="7B2D8E"/>'],
      });
    });
  });
});

describe("the look of the deck's own chart", () => {
  const SHOW =
    '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';

  /**
   * The deck's chart in a look of its own, as PowerPoint writes one: its title's look on the title's paragraph (20 pt,
   * bold, a near-black, Georgia), tick marks outside both axes, no gridlines, and each series' values labelled.
   */
  const lookPlanted = (bytes: Uint8Array): Uint8Array =>
    partsRewritten(
      bytes,
      (d) => d.kept.flatMap((k) => (k.kind === "chart" ? [k.part] : [])).slice(0, 1),
      (xml) =>
        xml
          .replace(
            '<a:p><a:r><a:rPr lang="en-US"/>',
            '<a:p><a:pPr><a:defRPr sz="2000" b="1"><a:solidFill><a:srgbClr val="1A1A1A"/></a:solidFill><a:latin typeface="Georgia"/></a:defRPr></a:pPr><a:r><a:rPr lang="en-US"/>',
          )
          .replaceAll(
            "<c:crossAx ",
            '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx ',
          )
          .replaceAll(
            '<c:invertIfNegative val="0"/>',
            `<c:invertIfNegative val="0"/><c:dLbls>${SHOW}</c:dLbls>`,
          ),
    );

  /** The new chart, "Pallets moved", added to slide n at `y` inches and saved; its part's XML. */
  async function newChart(file: string, n: number, y: string): Promise<string> {
    await ao("open", file);
    pieceAdded(
      file,
      n,
      `chart column · x 1.00 y ${y} w 5.00 h 2.40\n  title: Pallets moved\n  categories: East · West\n  series "Pallets": 140 · 95`,
    );
    const save = await ao("save", file);
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const deck = opened.ok ? readDeck(opened.doc) : null;
    if (!opened.ok || deck?.ok !== true) throw new Error("the deck does not read");
    const texts = deck.model.kept.flatMap((k) => {
      const x = k.kind === "chart" ? partXml(opened.doc, k.part) : undefined;
      return x?.ok === true ? [x.xml.text] : [];
    });
    const made = texts.find((t) => t.includes("Pallets moved"));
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

  describe("a new chart in a deck that holds a chart", () => {
    it("takes that chart's title look, gridlines, tick marks and data labels", async () => {
      const file = written("Deck.pptx", lookPlanted(generatedDeck("briefing.12")));
      expect(lookOf(await newChart(file, 5, "4.60"))).toEqual({
        size: "2000",
        bold: "1",
        colour: '<a:srgbClr val="1A1A1A"/>',
        face: "Georgia",
        gridlines: false,
        ticks: ["out", "out"],
        labels: true,
      });
    });
  });

  describe("a new chart in a deck that holds none", () => {
    it("keeps its own look: a grey title that is not bold, no tick marks, its two bars labelled", async () => {
      const file = written("Deck.pptx", footerDeck());
      const look = lookOf(await newChart(file, 1, "2.00"));
      expect({
        bold: look["bold"],
        grey: /lumMod val="65000"/u.test(String(look["colour"])),
        ticks: look["ticks"],
        labels: look["labels"],
      }).toEqual({ bold: "0", grey: true, ticks: ["none", "none"], labels: true });
    });
  });
});

describe("stacked bars", () => {
  /** One slide with a column chart of mugs and bowls fired in two kilns, on the Office theme. */
  const kilns = (): Uint8Array =>
    writePptx({
      title: "Kilns",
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
              body: { paras: [{ runs: [{ text: "Firings" }] }] },
            },
            { kind: "chart", name: "Chart 2", box: box(0.5, 1.8, 6, 5), chart: 0 },
          ],
        },
      ],
      charts: [
        {
          title: "Pots fired by kiln",
          categories: ["North kiln", "South kiln"],
          series: [
            { name: "Mugs", values: [120, 95] },
            { name: "Bowls", values: [60, 80] },
          ],
        },
      ],
      media: [],
    });

  /** Each chart part's text, by its title. */
  function charts(file: string): Map<string, string> {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const deck = opened.ok ? readDeck(opened.doc) : null;
    if (!opened.ok || deck?.ok !== true) throw new Error("the deck does not read");
    const out = new Map<string, string>();
    for (const k of deck.model.kept) {
      const x = k.kind === "chart" ? partXml(opened.doc, k.part) : undefined;
      if (x?.ok !== true) continue;
      const title = /<a:t>([^<]*)<\/a:t>/u.exec(x.xml.text)?.[1] ?? "";
      out.set(title, x.xml.text);
    }
    return out;
  }

  const stackOf = (xml: string | undefined): string =>
    `${/<c:grouping val="(\w+)"\/>/u.exec(xml ?? "")?.[1] ?? "none"} · overlap ${/<c:overlap val="(-?\d+)"\/>/u.exec(xml ?? "")?.[1] ?? "none"}`;

  /** Slide 1's chart lines with `line` in place of a stacking line, or after its last series line. */
  function stackLine(file: string, line: string): void {
    const lines = readFileSync(slidePath(file, 1), "utf8").split("\n");
    const at = lines.findIndex((l) => /^ {2}(?:100% )?stacked$/u.test(l));
    if (at >= 0) lines[at] = line;
    else lines.splice(lines.findLastIndex((l) => /^ {2}series "/u.test(l)) + 1, 0, line);
    writeFileSync(slidePath(file, 1), lines.join("\n"));
  }

  it("restacks a chart by its line, shows the line, and makes a new chart stacked", async () => {
    const file = written("Kilns.pptx", kilns());
    await ao("open", file);
    stackLine(file, "  stacked");
    const first = await ao("save", file);
    const stacked = stackOf(charts(file).get("Pots fired by kiln"));
    const shown = /^ {2}stacked$/mu.test(readFileSync(slidePath(file, 1), "utf8"));
    stackLine(file, "  100% stacked");
    await ao("save", file);
    const percent = stackOf(charts(file).get("Pots fired by kiln"));
    pieceAdded(
      file,
      1,
      'chart column · x 7.00 y 1.80 w 5.50 h 5.00\n  title: Glazes fired by kiln\n  categories: North kiln · South kiln\n  series "Gloss": 40 · 25\n  series "Matte": 15 · 30\n  stacked',
    );
    const made = await ao("save", file);
    expect({
      receipt: first.text.includes("series stacked"),
      stacked,
      shown,
      percent,
      made: stackOf(charts(file).get("Glazes fired by kiln")),
      refused: /not written/u.test(made.text),
    }).toEqual({
      receipt: true,
      stacked: "stacked · overlap 100",
      shown: true,
      percent: "percentStacked · overlap 100",
      made: "stacked · overlap 100",
      refused: false,
    });
  });
});

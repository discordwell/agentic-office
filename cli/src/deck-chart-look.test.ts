// A chart's text sizes and a chart series' or a table cell's own colour, set on their lines by a save, on generated
// decks, as PowerPoint sets them in the file: a size on each text of the chart's part, a series' fill in the series,
// a cell's fill in the cell, a theme colour kept as the theme's.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** briefing.12's chart is on slide 6, its table on slide 4 (the generator's cycle). */
const CHART = 6;
const TABLE = 4;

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

  it("names in the receipt each text that fit before and no longer fits at its new size", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await ao("open", file);
    // At 60 pt a four-letter year is about 1.7 in wide, and the chart, under 6 in wide, gives each of four years less.
    sizesSet(file, "title 18 pt · category axis 60 pt · value axis 10 pt · legend 10 pt");
    const save = await ao("save", file);
    const lines = save.text.split("\n");
    const head = lines.findIndex((l) => l.startsWith("A chart's text that fit and no longer fits"));
    const named = lines.slice(head + 1).filter((l) => l.startsWith("- slides/"));
    expect({
      exit: save.exit,
      head: head >= 0,
      category: named.some((l) => / category axis: at 60 pt /u.test(l)),
      others: named.filter((l) => / (title|legend|value axis): /u.test(l)),
    }).toEqual({ exit: 0, head: true, category: true, others: [] });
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

describe("a table cell's own colour on its table's line", () => {
  it("fills a row's cells and one cell, a theme colour as the theme's", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await ao("open", file);
    const text = readFileSync(slidePath(file, TABLE), "utf8");
    const rows = text.split("\n").filter((l) => /^ {2}\| \{/u.test(l));
    const cell = /\{([a-z0-9]+)\}/u.exec(rows[2] ?? "")?.[1] ?? "";
    rewrite(file, TABLE, (l) =>
      /^\{[a-z0-9]+\} .*\btable \d+ × \d+/u.test(l)
        ? `${l.replace(/ · cell fills [^·:]*/u, "")} · cell fills row 1 7B2D8E, {${cell}} accent2`
        : l,
    );
    const save = await ao("save", file);
    const xml = xmlOf(file, TABLE);
    const tcs = [...xml.matchAll(/<a:tr\b[\s\S]*?<\/a:tr>/gu)].map((r) =>
      [...r[0].matchAll(/<a:tc>[\s\S]*?<\/a:tc>/gu)].map(
        (c) => /<a:tcPr\b[^>]*>\s*<a:solidFill>(<a:\w+ val="\w+"\/>)/u.exec(c[0])?.[1] ?? null,
      ),
    );
    expect({
      exit: save.exit,
      cell: cell !== "",
      header: [...new Set(tcs[0])],
      second: tcs[1]?.every((f) => f === null),
      third: tcs[2]?.[0],
    }).toEqual({
      exit: 0,
      cell: true,
      header: ['<a:srgbClr val="7B2D8E"/>'],
      second: true,
      third: '<a:schemeClr val="accent2"/>',
    });
  });
});

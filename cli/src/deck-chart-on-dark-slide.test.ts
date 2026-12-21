// A new chart's title, axis labels, data labels and legend are in the colour the slide's own text has on a dark slide,
// where greys of the theme's text colour would be dim; so are the texts of a look taken from a chart on a light slide
// that would not read there, and a light slide's chart never takes a dark slide's light words. Its gridlines are faint
// against the slide and each series shows on it, while a light slide's chart has the theme's accents as they are.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { contrast } from "@agentic-office/service/core/checks";
import { drawColor, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A slide on `layout`, "Closing" being drawn on the theme's dark colour, with a chart of two series called `name`. */
const slide = (layout: string, name: string, kind = "column"): string =>
  `# slide · layout "${layout}"\ntitle: Reels spooled\n` +
  `chart ${kind} · x 1.00 y 2.40 w 7.00 h 3.60\n  title: ${name}\n  categories: East · West · North\n` +
  (kind === "pie"
    ? `  series "Spooled": 14 · 9 · 11\n`
    : `  series "Spooled": 14 · 9 · 11\n  series "Unspooled": 3 · 5 · 2\n`);

/** A new deck with the slides, each saved before the next is written; the XML of its charts by their title. */
async function charts(...slides: readonly string[]): Promise<(title: string) => string> {
  const file = written("Reels.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  for (const [i, text] of slides.entries()) {
    writeFileSync(join(`${file}.ao`, `slides/0${i + 1}a.md`), text);
    const saved = await ao("save", file);
    expect(saved.text, saved.text).toMatch(/chart/u);
  }
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || deck?.ok !== true) throw new Error("the deck does not read");
  const texts = deck.model.kept.flatMap((k) => {
    const x = k.kind === "chart" ? partXml(opened.doc, k.part) : undefined;
    return x?.ok === true ? [x.xml.text] : [];
  });
  return (title) => texts.find((t) => t.includes(`<a:t>${title}</a:t>`)) ?? "";
}

/** The starter's theme and what its closing slide is drawn on, its dk2. */
const COLOURS = {
  dk1: "1C2430",
  lt1: "FFFFFF",
  dk2: "14304A",
  lt2: "EAF0F5",
  accent1: "1F5C8A",
  accent2: "E08A2E",
  accent3: "2E8C7E",
  accent4: "7A5BA6",
  accent5: "C0504D",
  accent6: "6B7A89",
  hlink: "0563C1",
  folHlink: "954F72",
};
const MAP = {
  bg1: "lt1",
  tx1: "dk1",
  bg2: "lt2",
  tx2: "dk2",
  accent1: "accent1",
  accent2: "accent2",
  accent3: "accent3",
  accent4: "accent4",
  accent5: "accent5",
  accent6: "accent6",
  hlink: "hlink",
  folHlink: "folHlink",
} as const;

/** The contrast of a fill of the chart with what the slide is drawn on, `ground`, which shows through one let through. */
function against(ground: string, fill: string): number {
  const [, slot = "tx1", inner = ""] = /<a:schemeClr val="(\w+)"(?:\/>|>(.*?)<\/a:schemeClr>)/u.exec(fill) ?? [];
  const mods = [...inner.matchAll(/<a:(\w+) val="(\d+)"\/>/gu)].map((m) => [m[1] ?? "", Number(m[2])] as const);
  const alpha = (mods.find(([n]) => n === "alpha")?.[1] ?? 100_000) / 100_000;
  const drawn = drawColor(
    { slot: slot as "tx1", mods: mods.filter(([n]) => n !== "alpha").map(([n, v]) => `${n}=${v}`) },
    { theme: COLOURS, map: MAP },
  ).rgb;
  const part = (hex: string, k: number): number => Number.parseInt(hex.slice(k, k + 2), 16);
  const mixed = [0, 2, 4]
    .map((k) => Math.round(part(drawn, k) * alpha + part(ground, k) * (1 - alpha)))
    .map((v) => v.toString(16).padStart(2, "0"))
    .join("");
  return contrast(mixed.toUpperCase(), ground);
}

/** The fill of each series' line or bars, in order, and of the gridlines. */
const drawnFills = (xml: string): { series: string[]; grid: string } => ({
  series: [...xml.matchAll(/<c:ser>.*?<c:spPr>.*?<a:solidFill>(.*?)<\/a:solidFill>/gu)].map((m) => m[1] ?? ""),
  grid: /<c:majorGridlines>.*?<a:solidFill>(.*?)<\/a:solidFill>/u.exec(xml)?.[1] ?? "",
});

/** The colours the chart's texts are in, each once. */
const inks = (xml: string): string[] => [
  ...new Set(
    [...xml.matchAll(/<a:defRPr[^>]*>(?:<a:solidFill>(.*?)<\/a:solidFill>)?/gu)].map((m) => m[1] ?? "none"),
  ),
];
const LIGHT = '<a:schemeClr val="bg1"/>';

describe("a new chart on a dark slide", () => {
  it.each(["column", "line", "pie"])("has its texts in the slide's text colour: %s", async (kind) => {
    const of = await charts(slide("Closing", "Reels by yard", kind));
    expect(inks(of("Reels by yard"))).toEqual([LIGHT]);
  });

  it("has them so where its look is a chart's on a light slide", async () => {
    const of = await charts(slide("Title Only", "Reels by yard"), slide("Closing", "Reels by gate"));
    expect(inks(of("Reels by yard"))).not.toContain(LIGHT);
    expect(inks(of("Reels by gate"))).toEqual([LIGHT]);
  });

  it("gives a chart on a light slide its look and not its light words", async () => {
    const of = await charts(slide("Closing", "Reels by yard"), slide("Title Only", "Reels by gate"));
    const got = inks(of("Reels by gate"));
    expect(got.length).toBeGreaterThan(0);
    for (const ink of got) expect(ink).toMatch(/^<a:schemeClr val="tx1"/u);
  });

  it("draws faint gridlines and series that show, also in the look of a chart on a light slide", async () => {
    const alone = (await charts(slide("Closing", "Reels by yard", "line")))("Reels by yard");
    const beside = (
      await charts(slide("Title Only", "Reels by yard", "line"), slide("Closing", "Reels by gate", "line"))
    )("Reels by gate");
    for (const xml of [alone, beside]) {
      const { series, grid } = drawnFills(xml);
      expect(series).toHaveLength(2);
      for (const fill of series) expect(against(COLOURS.dk2, fill)).toBeGreaterThanOrEqual(3);
      expect(against(COLOURS.dk2, grid)).toBeGreaterThan(1.2);
      expect(against(COLOURS.dk2, grid)).toBeLessThan(3);
    }
  });
});

it("draws a light slide's chart in the theme's accents over light grey gridlines, also beside a dark slide's", async () => {
  const of = await charts(slide("Closing", "Reels by yard", "line"), slide("Title Only", "Reels by gate", "line"));
  const { series, grid } = drawnFills(of("Reels by gate"));
  expect(series).toEqual(['<a:schemeClr val="accent1"/>', '<a:schemeClr val="accent2"/>']);
  expect(against(COLOURS.lt1, grid)).toBeGreaterThan(1.2);
  expect(against(COLOURS.lt1, grid)).toBeLessThan(3);
});

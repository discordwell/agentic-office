// A new chart's title, axis labels, data labels and legend are in the colour the slide's own text has on a dark slide,
// where greys of the theme's text colour would be dim; so are the texts of a look taken from a chart on a light slide
// that would not read there, and a light slide's chart never takes a dark slide's light words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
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
});

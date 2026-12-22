// A slide that ends half way down is the first thing a save's receipt asks about, before any ⚑, with the form its own
// words ask for and the lines to write: dates a timeline, short points cards, one figure a card that shows it large,
// a table of plain numbers a chart. Written as the line says, in the place it names, the slide is not named again.
import { readFileSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const HEAD = /^Slides this save added or rearranged that stand empty\b/u;
const slide = (title: string, ...lines: string[]): string =>
  [`# slide · layout "Title and Content"`, `title: ${title}`, "content:", ...lines.map((l) => `  ${l}`)].join("\n");

/** The receipt's line on slide n's empty part, or "". */
function said(file: string, receipt: string, n: number): string {
  const lines = receipt.split("\n");
  const at = lines.findIndex((l) => HEAD.test(l));
  const name = `- slides/${basename(slidePath(file, n))}: `;
  return at < 0 ? "" : (lines.slice(at).find((l) => l.startsWith(name)) ?? "");
}
/** What the line says to write, each line it quotes. */
const quoted = (line: string): string[] => [...line.matchAll(/`([^`]+)`/gu)].map((m) => m[1] ?? "");

const DATES = slide("Three dates", "• 4 March 2031: the clay is dug", "• 2 May 2031: the kiln is lit", "• 9 August 2031: the first sale");
const POINTS = slide("Why it cracked", "• Clay: dug too wet", "• Glaze: mixed too thick", "• Kiln: opened too soon");
const FIGURE = slide("One in three cracked", "• 34% of the pots cracked in the second firing");
const NUMBERS = [
  '# slide · layout "Title and Content"',
  "title: Pots by kiln",
  "content: table",
  "  | Kiln | Pots |",
  "  | East | 1,310 |",
  "  | West | 720 |",
].join("\n");

describe("a slide that ends half way down", () => {
  it("is named before any ⚑, with the form its words ask for", async () => {
    const { file, saved } = await newDeck(DATES, POINTS, FIGURE, NUMBERS);
    const flags = saved.indexOf("New ⚑");
    const first = saved.search(/^Slides this save added or rearranged that stand empty/mu);
    expect({
      first: first >= 0 && (flags < 0 || first < flags),
      dates: quoted(said(file, saved, 2)),
      points: quoted(said(file, saved, 3)),
      figure: quoted(said(file, saved, 4)),
      numbers: quoted(said(file, saved, 5)),
    }).toEqual({
      first: true,
      dates: ["pieces · timeline", "- heading: 4 March 2031", "text: the clay is dug"],
      points: ["pieces · row", "- heading: Clay", "text: dug too wet"],
      figure: ["pieces · row", "- stat: 34%", "text: of the pots cracked in the second firing", "tone: dark"],
      numbers: ["chart column", "categories: East · West", 'series "Pots": 1310 · 720'],
    });
  });

  it("is not named again once its lines are written as the receipt says", async () => {
    const { file, saved } = await newDeck(DATES, FIGURE);
    const steps = [
      ["4 March 2031", "the clay is dug"],
      ["2 May 2031", "the kiln is lit"],
      ["9 August 2031", "the first sale"],
    ].flatMap(([date, what]) => [`  - heading: ${date ?? ""}`, `    text: ${what ?? ""}`]);
    replaceContent(file, 2, ["pieces · timeline", ...steps]);
    const [opens = "", stat = "", ...rest] = quoted(said(file, saved, 3));
    replaceContent(file, 3, [opens, `  ${stat}`, ...rest.map((l) => `    ${l}`)]);
    const again = await ao("save", file);
    expect([again.exit, HEAD.test(again.text) ? again.text : "", said(file, again.text, 2), said(file, again.text, 3)]).toEqual([0, "", "", ""]);
  });

  it("gets no form where its words name none", async () => {
    const { file, saved } = await newDeck(slide("Clay", "• The clay of the lower field dries slowly"));
    const line = said(file, saved, 2);
    expect([line.includes("with no ink below its pieces"), quoted(line)]).toEqual([true, []]);
  });
});

/** The content placeholder's lines of slide n replaced by these. */
function replaceContent(file: string, n: number, lines: readonly string[]): void {
  const path = slidePath(file, n);
  const all = readFileSync(path, "utf8").split("\n");
  const from = all.findIndex((l) => /^\{\w+\} content\b/u.test(l));
  let to = from + 1;
  while (all[to]?.startsWith("  ") === true) to++;
  writeFileSync(path, [...all.slice(0, from), ...lines, ...all.slice(to)].join("\n"));
}

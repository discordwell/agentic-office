// A slide that ends half way down is the first thing a save's receipt asks about, before any ⚑, with the lines that fill
// it, whole, from the slide's own words: dates a timeline, short points cards, one figure a card that shows it large, a
// table of numbers a chart, two lists a column of cards each; an agenda and a closing list the layout made for them.
// Written as the receipt gives them, in the place it names, the slide is not named again.
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { done, toldLines } from "./testing/told-lines.ts";

afterEach(removeCopies);

const HEAD = /^Slides this save added or rearranged that stand empty\b/u;
const slide = (title: string, ...lines: string[]): string =>
  [`# slide · layout "Title and Content"`, `title: ${title}`, "content:", ...lines.map((l) => `  ${l}`)].join("\n");

const DATES = slide("Three dates", "• 4 March 2031: the clay is dug", "• 2 May 2031: the kiln is lit", "• 9 August 2031: the first sale");
const POINTS = slide("Why it cracked", "• Clay: dug too wet", "• Glaze: mixed too thick", "• Kiln: opened too soon");
const FIGURE = slide("One in three cracked", "• 34% of the pots cracked in the second firing");
const NUMBERS = slide("Pots by kiln", "| Kiln | Sold |", "| East | $1,310 |", "| West | $720 |");
const KILNS = slide("Two kilns", "| Kiln | Heat | Fuel |", "| East | High | Gas |", "| West | Low | Wood |");
const SIDES = [
  '# slide · layout "Two Content"',
  "title: What the buyers say",
  "left:",
  "  • Heavy to carry",
  "  • Slow to come",
  "right:",
  "  • Warm to hold",
  "  • Easy to wash",
].join("\n");

describe("a slide that ends half way down", () => {
  it("is named before any ⚑, with the lines of the form its words ask for", async () => {
    const { file, saved } = await newDeck(DATES, POINTS, FIGURE, NUMBERS, SIDES, KILNS);
    const flags = saved.indexOf("New ⚑");
    const first = saved.search(/^Slides this save added or rearranged that stand empty/mu);
    const lines = (n: number): readonly string[] | undefined => toldLines(file, saved, HEAD, n)?.lines;
    expect({
      first: first >= 0 && (flags < 0 || first < flags),
      dates: lines(2)?.slice(0, 3),
      points: lines(3)?.slice(0, 3),
      figure: lines(4),
      numbers: lines(5),
      sides: lines(6),
      table: lines(7)?.slice(0, 4),
    }).toEqual({
      first: true,
      dates: ["pieces · timeline", "  - heading: 4 March 2031", "    text: The clay is dug"],
      points: ["pieces · row", "  - heading: Clay", "    text: Dug too wet"],
      figure: ["pieces · row", "  - stat: 34%", "    text: of the pots cracked in the second firing", "    tone: dark"],
      numbers: ["chart column", "  categories: East · West", '  series "Sold": 1310 · 720', "  number format: $#,##0"],
      sides: [
        "pieces · column",
        "  - heading: Heavy to carry",
        "  - heading: Slow to come",
        "pieces · column · beside",
        "  - heading: Warm to hold",
        "  - heading: Easy to wash",
      ],
      table: ["pieces · row", "  - heading: East", "    text: Heat: High", "    text: Fuel: Gas"],
    });
  });

  it("is named no more, and has no new ⚑, once its lines are written as the receipt gives them", async () => {
    const { file, saved } = await newDeck(DATES, POINTS, FIGURE, NUMBERS, SIDES);
    for (const n of [2, 3, 4, 5, 6]) {
      const told = toldLines(file, saved, HEAD, n);
      if (told === null) throw new Error(`slide ${n} is not named`);
      done(file, n, told);
    }
    const again = await ao("save", file);
    expect([again.exit, HEAD.test(again.text), again.text.split("\n").filter((l) => /^- .*⚑/u.test(l))]).toEqual([
      0,
      false,
      [],
    ]);
  });

  it("takes the layout made for it where it is an agenda or the closing list", async () => {
    const { file, saved } = await newDeck(
      slide("Agenda", "• The clay", "• The kiln, the glaze and the two who fire it all summer", "• The sale"),
      slide("What we ask", "• Buy the second kiln", "• Hire one more hand"),
    );
    const told = [2, 3].map((n) => toldLines(file, saved, HEAD, n));
    for (const [i, t] of told.entries()) if (t !== null) done(file, i + 2, t);
    const again = await ao("save", file);
    expect([told.map((t) => t?.layout), again.exit, HEAD.test(again.text), again.text.includes("⚑")]).toEqual([
      ["Agenda", "Closing"],
      0,
      false,
      false,
    ]);
  });

  it("gets no form where its words name none", async () => {
    const { file, saved } = await newDeck(slide("Clay", "• The clay of the lower field dries slowly"), POINTS);
    const told = toldLines(file, saved, HEAD, 2);
    expect([told?.line.includes("with no ink below its pieces"), told?.lines, told?.layout]).toEqual([true, [], null]);
  });
});

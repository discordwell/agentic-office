// ao check calls nothing gone that stands there still with other words, and no reference astray that leads its reader
// to what it speaks of: a slide's title that took a box's words, a sheet with another name and a row more, a note's
// "slide 4" where the slide that is the fourth now says what the note says. What is gone is named still, and by its own words.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const slide = (title: string, texts: readonly string[], notes?: string): GSlide => ({
  layout: "Title Only",
  pieces: [titleOf(title), ...texts.map((t, i): GPiece => boxOf(`Text ${i + 1}`, 2 + i, t))],
  ...(notes === undefined ? {} : { notes: [notes] }),
});
const deck = (name: string, slides: readonly GSlide[]): string => written(name, smallDeck("Hives", slides));

describe("a slide named by its number", () => {
  const hives = (name: string, ...rest: readonly GSlide[]): string =>
    deck(name, [
      slide("A year with bees", ["From the first warm day to the last"]),
      slide("In the yard", ["Stand beside the hive, never before it"], "Say it twice: light the smoker outside (slide 4)."),
      slide("What we count", ["Frames of brood, frames of honey"]),
      ...rest,
      slide("Whom to ask", ["The keeper of the yard next door"]),
    ]);
  const old = (): string => hives("Hives, as it was.pptx", slide("Dress first, then go in", ["Veil and gloves", "Light the smoker with dry grass"]));

  it("is not astray where the slide that has the number now says what the sentence speaks of", async () => {
    expect(await said(hives("Hives.pptx", slide("Before the lid comes off", ["A smoker, lit and cool to the hand", "No scent, no wool"])), old())).toEqual([]);
    const apart = [slide("Light the smoker", ["Dry grass, and a lid that shuts"]), slide("Dress first, then go in", ["Veil and gloves"])];
    expect(await said(hives("Hives.pptx", ...apart), old())).toEqual([]);
  });

  it("is where that slide speaks of other things", async () => {
    expect(await said(hives("Hives.pptx", slide("Winter feed", ["Two parts sugar, one part water", "Never honey from a shop"])), old())).toEqual([
      '- slide 2 ("Say it twice: light the smoker outside (slide 4)."): "slide 4" names "Dress first, then go in", which this work took out. Name what holds now, or take the words out.',
    ]);
  });
});

describe("a thing that has other words now", () => {
  const honey = (name: string, title: string, ...texts: readonly string[]): string => deck(name, [slide(title, texts), slide("Wax", ["Candles for the lane"])]);
  const old = (): string => honey("Hives, as it was.pptx", "Honey", "Nine jars a hive this year", "Sold at the gate", "Labels by the school");

  it("is no title gone where the title took the words of a box", async () => {
    expect(await said(honey("Hives.pptx", "Nine jars a hive this year", "Sold at the gate", "Labels by the school"), old())).toEqual([]);
  });

  it("leaves the box that is gone to be named, not one that was given new words", async () => {
    const now = deck("Hives.pptx", [
      { layout: "Title Only", pieces: [titleOf("What a hive gives"), boxOf("Text 2", 3, "Buyers come on Sundays"), boxOf("Text 3", 4, "Eleven pounds from the north side")] },
      slide("Wax", ["Candles for the lane"]),
    ]);
    expect(await said(now, old())).toEqual(['- slide 1 "What a hive gives": the text box "Nine jars a hive this year" is gone.']);
  });

  it("is a part's number that was counted anew in a shorter deck, in a wider box", async () => {
    const part = (n: string, title: string, width: number): GSlide => ({
      layout: "Title Only",
      pieces: [titleOf(title), { ...boxOf("Number", 3, n), box: box(1, 3, width, 1) }, boxOf("Text 2", 5, `What ${title.toLowerCase()} asks of the keeper`)],
    });
    const all = ["Bees in spring", "Swarms", "Honey", "Winter feed", "Wax", "Selling at the gate"];
    const was = deck("Hives, as it was.pptx", [slide("A year with bees", ["For the lane"]), ...all.map((t, k) => part(`0${k + 1}`, t, 1.2))]);
    const now = deck("Hives.pptx", [slide("A year with bees", ["For the lane"]), ...[all[0], all[2], all[5]].map((t, k) => part(`0${k + 1}`, t ?? "", 2))]);
    expect((await said(now, was)).filter((l) => l.includes("text box"))).toEqual([]);
  });

  it("is the same sheet under another name with a row more on top", async () => {
    const prices = (name: string, top: readonly string[]): XSheet => {
      const s = new XSheet(name);
      for (const [k, v] of [...top, "Jar", "Clover", "Heather", "Lime", "Comb"].entries()) s.put(k + 1, 1, { v });
      return s;
    };
    const book = (name: string, sheet: XSheet): string => bookFile(name, [prices("Stock", []), sheet]);
    expect(await said(book("Jars.xlsx", prices("Summer prices", ["Prices from June on"])), book("Jars, as it was.xlsx", prices("Prices", [])))).toEqual([]);
  });
});

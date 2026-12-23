// ao check calls no reference astray that leads its reader to what it speaks of: a note's "slide 4" where the slide that
// is the fourth now says what the note says.
import { afterEach, describe, expect, it } from "vitest";
import type { GPiece, GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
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

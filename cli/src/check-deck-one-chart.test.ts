// ao check on a slide whose chart another slide shares since a script copied it, so that the figures written for the copy
// show on both.
import { afterEach, expect, it } from "vitest";
import { box, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A slide that shows the deck's chart `n`. */
const slide = (title: string, n: number): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), { kind: "chart", name: "Loads", box: box(1, 2, 7, 4), chart: n, alt: "Loads by month" }] });
const chart = (...values: number[]) => ({ title: "", categories: ["May", "June", "July"], series: [{ name: "Loads", values }] });
const deck = (slides: readonly GSlide[], ...charts: ReturnType<typeof chart>[]): string => written("Loads.pptx", smallDeck("Loads", slides, [], charts));
const LAST = slide("What the boats carried last year", 0);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("one and the same chart"));
}

it("names the slide whose chart draws the figures written for a copy of it", async () => {
  expect(await said(deck([LAST, slide("What they carried this year", 0)], chart(31, 40, 52)), deck([LAST], chart(31, 28, 47)))).toEqual([
    '- slide 1 "What the boats carried last year": it and slide 2, which is new, show one and the same chart of the file, so the figures written for slide 2 show here too: "June" of "Loads" was 28 and is 40. Give slide 2 a chart of its own (python-pptx: take its frame out and use add_chart), and write the figures of before back here.',
  ]);
});

it("says nothing where each has its own, where the figures are those of before, or where the deck came so", async () => {
  const own = deck([LAST, slide("What they carried this year", 1)], chart(31, 28, 47), chart(31, 40, 52));
  expect(await said(own, deck([LAST], chart(31, 28, 47)))).toEqual([]);
  expect(await said(deck([LAST, slide("Once more", 0)], chart(31, 28, 47)), deck([LAST], chart(31, 28, 47)))).toEqual([]);
  const both = [LAST, slide("Once more", 0)];
  expect(await said(deck(both, chart(31, 40, 52)), deck(both, chart(31, 28, 47)))).toEqual([]);
});

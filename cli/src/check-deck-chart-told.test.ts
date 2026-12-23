// ao check on the words round a deck's chart: a sentence that names a series and a category and still gives the value the
// chart drew there before, however short the figure is, and a chart that shows the name a program gives a series.
import { afterEach, expect, it } from "vitest";
import { box, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

interface Drawn {
  readonly text?: string;
  readonly carts?: readonly number[];
  readonly names?: readonly [string, string];
}

/** A slide with a sentence over a chart of what two stables did in three months. */
function deck({ text = "", carts = [12, 47, 33], names = ["Carts", "Sledges"] }: Drawn): Uint8Array {
  const slide: GSlide = {
    layout: "Title Only",
    pieces: [titleOf("What the stables sent out"), boxOf("Says", 1.6, text, { size: 18 }), { kind: "chart", name: "Sent out", box: box(1, 2.6, 7, 4), chart: 0, alt: "Loads by month" }],
  };
  const series = [carts, [21, 8, 15]].map((values, k) => ({ name: names[k] ?? "", values: [...values] }));
  return smallDeck("Stables", [slide], [], [{ title: "", categories: ["May", "June", "July"], series }]);
}

async function said(now: Drawn, old: Drawn): Promise<string[]> {
  const { text } = await runAo(["check", written("Stables.pptx", deck(now)), "--against", written("Stables, as it was.pptx", deck(old))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a sentence that gives a point as the chart drew it before, and none that fits it or names no point", async () => {
  const carts = [12, 52, 33];
  const text = "Carts took 47 loads in June. Sledges took 8 in June";
  expect(await said({ text, carts }, { text })).toEqual([
    '- slide 1 ("Carts took 47 loads in June."): it still says "47", where the chart on the slide now draws 52 for "Carts" in "June". Give what the chart draws now, and see whether the rest of the sentence still holds.',
  ]);
  expect(await said({ text: text.replace("47", "52"), carts }, { text })).toEqual([]);
  const loose = "The yard has 47 stalls, and June was dry";
  expect(await said({ text: loose, carts }, { text: loose })).toEqual([]);
});

it("names a chart that shows a program's name for a series, where the old one had real names and no slide speaks of series", async () => {
  const names = ["Series 1", "Series 2"] as const;
  expect(await said({ names }, {})).toEqual([expect.stringMatching(/^- slide 1: the chart shows "Series 1" and "Series 2", the name a program gives a series that nobody named\. Name each series by what it draws, /u)]);
  expect(await said({ names }, { names })).toEqual([]);
  const text = "Both series were made in the old barn";
  expect(await said({ names, text }, { text })).toEqual([]);
});

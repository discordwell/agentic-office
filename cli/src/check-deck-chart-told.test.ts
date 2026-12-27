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

it("reads a sum in short for the value drawn in full", async () => {
  const [old, carts] = [[900_000, 1_200_000, 700_000], [900_000, 1_400_000, 700_000]];
  const text = "Carts brought in £1.2m in June";
  expect(await said({ text, carts }, { text, carts: old })).toEqual([expect.stringContaining('it still says "£1.2m", where the chart on the slide now draws 1400000 for "Carts" in "June"')]);
  expect(await said({ text: text.replace("1.2", "1.4"), carts }, { text, carts: old })).toEqual([]);
});

it("names a sentence that gives a long figure of the chart by its month alone, and none that gives the new one beside it", async () => {
  const [old, carts] = [[112, 473, 331], [112, 528, 331]];
  const line = (text: string): string => `- slide 1 ("${text}"): it still says "473", where the chart on the slide now draws 528 for "Carts" in "June". Give what the chart draws now, and see whether the rest of the sentence still holds.`;
  for (const text of ["Carts took 473 loads in June", "June was the best month, with 473 loads"]) expect(await said({ text, carts }, { text, carts: old })).toEqual([line(text)]);
  for (const text of ["June was first counted at 473 loads and came to 528", "The yard has 473 stalls"]) expect(await said({ text, carts }, { text, carts: old })).toEqual([]);
});

it("names a sentence that gives a long figure of what the chart draws and names no month of it", async () => {
  const [old, carts] = [[112, 473, 331], [112, 528, 331]];
  const text = "The most the yard sent out was 473 carts";
  expect(await said({ text, carts }, { text, carts: old })).toEqual([
    `- slide 1 ("${text}"): it still says "473", where the chart on the slide now draws 528 for "Carts" in "June". Give what the chart draws now, and see whether the rest of the sentence still holds.`,
  ]);
  // A month's figure still, one that gives the new one beside it, and one of another month.
  expect(await said({ text, carts: [112, 528, 473] }, { text, carts: old })).toEqual([]);
  for (const other of ["The most the yard sent out was 473 carts, and then 528 carts", "In May the yard could have sent out 473 carts"]) expect(await said({ text: other, carts }, { text: other, carts: old })).toEqual([]);
});

it("says nothing of a sentence that gives a total where the chart draws another measure now", async () => {
  const chart = (name: string, values: readonly number[]): Uint8Array =>
    smallDeck("Stables", [{ layout: "Title Only", pieces: [titleOf("What the carts brought in"), boxOf("Says", 1.6, "The gig brought in £2,100 last year", { size: 18 }), { kind: "chart", name: "Brought in", box: box(1, 2.6, 7, 4), chart: 0, alt: "Money by cart" }] }], [], [
      { title: "", categories: ["Gig", "Dray", "Trap"], series: [{ name, values: [...values] }] },
    ]);
  const lines = async (now: Uint8Array): Promise<string[]> =>
    (await runAo(["check", written("Stables.pptx", now), "--against", written("Stables, as it was.pptx", chart("Hire 2030", [2100, 1120, 980]))], { PATH: "" })).text.split("\n").filter((l) => l.includes("the chart on the slide"));
  expect(await lines(chart("Hire a day", [23, 18, 20]))).toEqual([]);
  expect(await lines(chart("Hire 2031", [2300, 1120, 980]))).toEqual([expect.stringContaining('it still says "£2,100", where the chart on the slide now draws 2300 for "Gig"')]);
});

it("names a chart that shows a program's name for a series, where the old one had real names and no slide speaks of series", async () => {
  const names = ["Series 1", "Series 2"] as const;
  expect(await said({ names }, {})).toEqual([expect.stringMatching(/^- slide 1: the chart shows "Series 1" and "Series 2", the name a program gives a series that nobody named\. Name each series by what it draws, /u)]);
  expect(await said({ names }, { names })).toEqual([]);
  const text = "Both series were made in the old barn";
  expect(await said({ names, text }, { text })).toEqual([]);
});

it("names a chart's alt text that tells each part the chart drew before and not the new ones", async () => {
  const chart = (alt: string, categories: readonly string[]): Uint8Array =>
    smallDeck("Stables", [{ layout: "Title Only", pieces: [titleOf("Who owns the carts"), { kind: "chart", name: "Shares", box: box(1, 2.2, 7, 4), chart: 0, alt }] }], [], [
      { title: "", categories: [...categories], series: [{ name: "Share", values: categories.map((_, k) => 10 + k) }] },
    ]);
  const alt = "Column chart of who owns the carts: the farms, the mill and the parish";
  const [old, more] = [["Farms", "Mill", "Parish"], ["Farms", "Mill", "Ferry company", "Parish"]];
  const lines = async (now: Uint8Array): Promise<string[]> =>
    (await runAo(["check", written("Stables.pptx", now), "--against", written("Stables, as it was.pptx", chart(alt, old))], { PATH: "" })).text.split("\n").filter((l) => l.includes("alt text"));
  expect(await lines(chart(alt, more))).toEqual([
    '- slide 1, the chart "Shares": its alt text names what the chart drew before, and not "Ferry company", which it draws now too. Say in the alt text what the chart draws now: it is all that somebody who hears the slide is told of it.',
  ]);
  expect(await lines(chart(alt.replace("the mill", "the mill, the ferry company"), more))).toEqual([]);
  expect(await lines(chart(alt, old))).toEqual([]);
  // One that tells its subject alone holds for the new parts too.
  const subject = "Column chart of who owns the carts";
  const { text } = await runAo(["check", written("Stables.pptx", chart(subject, more)), "--against", written("Stables, as it was.pptx", chart(subject, old))], { PATH: "" });
  expect(text).not.toContain("alt text");
});

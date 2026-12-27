// ao check names a label that stood centred at the end of an upright line, or over a small mark, and stands to one side
// of it since a script moved the two by different amounts.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A line of three dashes with its middle at `x`, from 2 to 4.1 in down. */
const dashes = (x: number): GPiece[] => [2, 2.8, 3.6].map((y, k): GPiece => ({ kind: "shape", name: `Dash ${k + 1}`, geom: "rect", box: box(x - 0.015, y, 0.03, 0.5) }));
const dot = (id: number, x: number): GPiece => ({ kind: "shape", name: `Dot ${id}`, geom: "ellipse", box: box(x - 0.1, 5, 0.2, 0.2) });
/** Words centred in a box 1.6 in wide whose middle is at `x`. */
const label = (id: number, text: string, x: number, y: number, align: "ctr" | "l" = "ctr"): GPiece => ({ kind: "shape", name: `Label ${id}`, textBox: true, box: box(x - 0.8, y, 1.6, 0.35), body: { paras: [{ align, runs: [{ text, size: 14 }] }] } });

const deck = (name: string, pieces: readonly GPiece[]): string => written(name, smallDeck("The new quay", [{ layout: "Title Only", pieces: [titleOf("When the quay is ready"), ...pieces] }]));
async function said(now: readonly GPiece[], old: readonly GPiece[]): Promise<string[]> {
  const { text } = await runAo(["check", deck("Quay.pptx", now), "--against", deck("Quay, before.pptx", old)], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("stood centred"));
}
const now = (x: number, y = 4.2, align?: "ctr" | "l"): GPiece => label(30, "Now", x, y, align);
const plan = [...dashes(4), now(4)];

it("names a label beside the line whose end it stood at, by how far it is to move", async () => {
  expect(await said([...dashes(3.6), now(3.35)], plan)).toEqual([
    '- slide 1 "When the quay is ready", "Now": it stood centred under its line, and stands 18 pt to the left of it now. Move it 18 pt to the right, or its line to it, whichever stands wrong.',
  ]);
});

it("names the one label of a row of dots that was left where its dot stood", async () => {
  const row = (second: number, words: number): GPiece[] => [dot(40, 2), label(50, "3 May", 2, 4.6), dot(41, second), label(51, "9 June", words, 4.6)];
  expect(await said(row(7, 6), row(6, 6))).toEqual([expect.stringContaining('"9 June": it stood centred over its mark, and stands 72 pt to the left of it now')]);
  expect(await said(row(7, 7), row(6, 6))).toEqual([]);
});

it("says nothing where the two moved as one, where the label went to another place, or where its words were not centred", async () => {
  expect(await said([...dashes(3.6), now(3.6)], plan)).toEqual([]);
  expect(await said([...dashes(3.6), now(4.5, 2.6)], plan)).toEqual([]);
  expect(await said([...dashes(3.6), now(3.35, 4.2, "l")], [...dashes(4), now(4, 4.2, "l")])).toEqual([]);
});

it("says nothing of labels that were all set to one side by the same step", async () => {
  const row = (by: number): GPiece[] => [dot(40, 2), label(50, "3 May", 2 + by, 4.6), dot(41, 6), label(51, "9 June", 6 + by, 4.6)];
  expect(await said(row(0.5), row(0))).toEqual([]);
});

it("says nothing of a card whose line ends further along its edge, and names one whose line ends beside it", async () => {
  const card = (x: number): GPiece => ({ kind: "shape", name: "Card 60", geom: "roundRect", box: box(x - 1.5, 4.15, 3, 0.5), fill: { rgb: "E6EEF2" }, body: { paras: [{ align: "ctr", runs: [{ text: "The slip", size: 14 }] }] } });
  expect(await said([...dashes(3.1), card(4)], [...dashes(4), card(4)])).toEqual([]);
  expect(await said([...dashes(2.3), card(4)], [...dashes(4), card(4)])).toEqual([expect.stringContaining('"The slip": it stood centred under its line')]);
});

// Words that stood out in a line of a slide, where the line was written anew: ao check names those that are plain now
// and the lines that stand out whole, as after a script that sets a paragraph's text, and nothing where they kept it.
import { afterEach, expect, it } from "vitest";
import type { GRun } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const TITLES = ["The fleet", "The crane"];
/** A deck of two slides, a line of these runs on each. */
const deck = (name: string, ...lines: readonly (readonly GRun[])[]): string =>
  written(`${name}.pptx`, smallDeck(name, lines.map((runs, i) => ({ layout: "Title and Content", pieces: [titleOf(TITLES[i] ?? ""), { ...boxOf("Note", 3, ""), body: { paras: [{ runs }] } }] }))));
const said = async (now: string, was: string): Promise<string[]> => (await runAo(["check", now, "--against", was], {})).text.split("\n").filter((l) => l.startsWith("- "));

const was = (): string =>
  deck("Harbour", [{ text: "Repairs took " }, { text: "3.1%", bold: true }, { text: " of what we earned" }], [{ text: "The " }, { text: "Harbours Act", italic: true }, { text: " asks for a yearly test, " }, { text: "May 1", bold: true }, { text: " at the latest" }]);

it("names the words of a slide's line that stood out and are plain in the line written anew", async () => {
  const now = deck("Port", [{ text: "Les réparations ont pris 3,1 % de nos recettes" }], [{ text: "La Loi sur les ports demande un essai par an, le 1er mai au plus tard" }]);
  expect(await said(now, was())).toEqual([
    '- the deck: lines that were written anew are plain now, where some words stood out: "3.1%" on slide 1 (bold), "May 1" on slide 2 (bold) and "Harbours Act" on slide 2 (in italics). Give the words that stand for them now that look again: write a line\'s words into its runs, not all into one.',
  ]);
});

it("names a line written anew that stands out whole, and nothing where the words kept their look", async () => {
  const kept = [{ text: "Les réparations ont pris " }, { text: "3,1 %", bold: true }, { text: " de nos recettes" }];
  const act = [{ text: "La " }, { text: "Loi sur les ports", italic: true }, { text: " demande un essai par an, le " }, { text: "1er mai", bold: true }, { text: " au plus tard" }];
  expect(await said(deck("Port", kept, act), was())).toEqual([]);
  expect(await said(deck("Port", kept.map((r) => ({ ...r, bold: true })), act), was())).toEqual([
    '- slide 1 "The fleet": a line that was written anew stands out from end to end, where only some words did: "3.1%" (bold). Give that look only to the words that stand for it now: write a line\'s words into its runs, not all into one.',
  ]);
});

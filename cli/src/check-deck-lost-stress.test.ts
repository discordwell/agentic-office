// Words that stood out in a line of a slide, where the line was written anew: ao check names those that are plain now
// and the lines that stand out whole, as after a script that sets a paragraph's text, and nothing where they kept it.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import type { GRun } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/chart-xml.ts";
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

it("names them in a deck put into another language, names and all, by the figures that stand in it", async () => {
  const titles = ["The fleet", "The crane", "The quay"];
  const slides = (name: string, lines: readonly (readonly GRun[])[]): string =>
    written(`${name}.pptx`, smallDeck(name, lines.map((runs, i) => ({ layout: "Title and Content", pieces: [titleOf(titles[i] ?? ""), { ...boxOf("Note", 3, ""), body: { paras: [{ runs }] } }] }))));
  const old = slides("Ferry", [
    [{ text: "The report of the " }, { text: "Northern Ferries Board", italic: true }, { text: " counts 3,120 repairs in all" }],
    [{ text: "Members of the Seamen's Union signed 418 of these reports" }],
    [{ text: "Since then the Quay Council has paid for 275 new planks" }],
  ]);
  const now = (first: string): string =>
    slides("Port", [[{ text: `Le rapport du Conseil des ports du Nord compte ${first} réparations` }], [{ text: "Les membres du Syndicat des marins ont signé 418 de ces rapports" }], [{ text: "Depuis, la Régie du quai a payé 275 planches neuves" }]]);
  expect(await said(now("3 120"), old)).toEqual([expect.stringMatching(/^- slide 1 "The fleet": a line .* "Northern Ferries Board" \(in italics\)/u)]);
  // Of a deck about something else, nothing is said.
  expect(await said(slides("Port", [[{ text: "La grue du Vieux Bassin lève 95 tonnes à la fois" }], [{ text: "Les membres du Syndicat des marins ont signé 733 de ces rapports" }], [{ text: "Depuis, la Régie du quai a payé 816 planches neuves" }]]), old)).toEqual([]);
});

it("names raised letters where the line written anew has them behind a figure again, and not inside another word", async () => {
  const old = deck("Ferry", [{ text: "Repairs end on the 3" }, { text: "rd", bold: true }, { text: " day of May" }]);
  writeFileSync(old, withPart(readFileSync(old), "/ppt/slides/slide1.xml", (xml) => xml.replace('b="1"', 'baseline="30000"')));
  expect(await said(deck("Port", [{ text: "Repairs now end on the 23rd day of June" }]), old)).toEqual([expect.stringContaining('"rd" (raised)')]);
  expect(await said(deck("Port", [{ text: "Les travaux finissent, d'accord, le 3e jour de mai" }]), old)).toEqual([]);
});

it("says nothing of a line whose label was taken out, and names one whose label is there yet", async () => {
  const old = deck("Ferry", [{ text: "New: ", bold: true }, { text: "the quay is mended" }]);
  expect(await said(deck("Port", [{ text: "The quay is mended and paid" }]), old)).toEqual([]);
  expect(await said(deck("Port", [{ text: "Done: the quay is mended and paid" }]), old)).toEqual([expect.stringContaining('"New:" (bold)')]);
});

// ao check on what a vote or a plan has turned down and what another place still tells of as to come.
import { afterEach, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { wordFile } from "./testing/word.ts";
import { cell, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const lines = (text: string): string[] => text.split("\n").filter((l) => l.includes("as to come"));
async function said(now: string, old: string): Promise<string[]> {
  return lines((await runAo(["check", now, "--against", old], { PATH: "" })).text);
}

it("names what a slide still promises of a motion that was not carried", async () => {
  const slide = (title: string, words: string): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), boxOf("Words", 2, words)] });
  const deck = (result: string, next = "Night hires start in May, from the north slip"): string =>
    written("Quay day.pptx", smallDeck("Quay day", [slide("Motion 3: night hires", result), slide("What comes next", next)]));
  const open = deck("Result: to follow");
  expect(await said(deck("Result: Not carried, 31 to 40"), open)).toEqual([
    '- slide 2 ("Night hires start in May, from the north slip"): it tells of night hires as to come, and slide 1 says "Result: Not carried, 31 to 40" of that now. Say there what holds now, or take the words out.',
  ]);
  expect(await said(deck("Result: Carried, 40 to 31"), open)).toEqual([]);
  expect(await said(deck("Result: Not carried, 31 to 40", "Night hires will not start this year"), open)).toEqual([]);
});

const plan = (state: string, text: string, what = "Cider pressing"): string => {
  const row = (...of: readonly string[]): string => `<w:tr>${of.map((t) => cell(par(run(t)))).join("")}</w:tr>`;
  return wordFile("Orchard plan.docx", `${par(run(text))}<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${row("What", "State")}${row(what, state)}${row("Bed digging", "Planned")}</w:tbl>${par(run("The keepers meet in March."))}`);
};

it("names it in a Word file whose table calls a thing cancelled, and not what leaves it open", async () => {
  const told = "The cider pressing begins on 4 October by the north gate.";
  expect(await said(plan("Cancelled", told), plan("Planned", told))).toEqual([expect.stringContaining('it tells of cider pressing as to come, and')]);
  const open = "Whether the cider pressing begins on 4 October hangs on the crop.";
  expect(await said(plan("Cancelled", open), plan("Planned", open))).toEqual([]);
  expect(await said(plan("Cancelled", told), plan("Cancelled", told))).toEqual([]);
});

it("does not take what a guest who declined will do besides for a thing to come", async () => {
  const sends = "Karl Wren will send the invoices for the loft before the end of May.";
  expect(await said(plan("Declined", sends, "Karl Wren"), plan("Invited", sends, "Karl Wren"))).toEqual([]);
  const opens = "Karl Wren opens the evening with a word on the skiffs.";
  expect(await said(plan("Declined", opens, "Karl Wren"), plan("Invited", opens, "Karl Wren"))).toHaveLength(1);
  const supper = "The Slip Supper will be held in the loft.";
  expect(await said(plan("Cancelled", supper, "Slip Supper"), plan("Planned", supper, "Slip Supper"))).toHaveLength(1);
});

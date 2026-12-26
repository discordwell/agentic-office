// ao check on numbers that are typed on a deck's slides: the slide's own, once or twice, and one that says something else.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const typed = (name: string, text: string, [x, y, w, h]: readonly [number, number, number, number]): GPiece => ({ kind: "shape", name, textBox: true, box: box(x, y, w, h), body: { paras: [{ runs: text === "" ? [] : [{ text, size: 14 }] }] } });
const large = (text: string): GPiece => typed("Large", text, [0.8, 2.6, 1.2, 1]);
const foot = (text: string): GPiece => typed("Foot", text, [11.4, 7, 0.9, 0.3]);
const words = typed("Words", "Come and see the hives on any Sunday in May", [0.8, 4, 8, 0.6]);
const slide = (title: string, ...pieces: readonly GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), words, ...pieces] });
const first = slide("From comb to jar", foot("1 / 2"));

async function findings(was: GSlide, now: GSlide): Promise<string[]> {
  const deck = (name: string, s: GSlide): string => written(name, smallDeck("Honey", [first, s]));
  const { text } = await runAo(["check", deck("Honey.pptx", now), "--against", deck("Honey, as it was.pptx", was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("says nothing of a slide's number that went where the slide shows it at its foot still", async () => {
  expect(await findings(slide("Thank you", large("2"), foot("2 / 2")), slide("Thank you", large(""), foot("2 / 2")))).toEqual([]);
  expect(await findings(slide("Thank you", foot("2 / 2")), slide("Thank you", foot("")))).toEqual(['- slide 2 "Thank you": the page number is gone.']);
});

it("does not call another number a page number", async () => {
  expect(await findings(slide("Hives", large("48"), foot("2 / 2")), slide("Hives", foot("2 / 2")))).toEqual(['- slide 2 "Hives": the text box "48" is gone.']);
});

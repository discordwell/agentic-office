// ao check on a line or an arrow drawn through words.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const deck = (...pieces: GPiece[]): Uint8Array => smallDeck("Ferry", [{ layout: "Title Only", pieces: [titleOf("Fares"), ...pieces] }]);
const WORDS = boxOf("Note", 3, "Tickets are sold on board and at the kiosk", { size: 20 });
/** An arrow, as every connector of these decks is. */
const line = (x: number, y: number, w: number, h: number): GPiece => ({ kind: "connector", name: "Line", box: box(x, y, w, h) });
const LINE = '- slide 1: an arrow runs through the words "Tickets are sold on board and at the…". Move the arrow or the words.';

describe("ao check on a line through words", () => {
  it("names one that slants or falls across them", async () => {
    expect(await checkLines(deck(WORDS, line(0.6, 2.4, 6, 1.6)))).toEqual([LINE]);
    expect(await checkLines(deck(WORDS, line(3, 2.4, 0, 1.6)))).toEqual([LINE]);
    expect(await checkLines(deck(WORDS, line(3, 2.4, 0, 1.6)), deck(WORDS))).toEqual([LINE]);
    expect(await checkLines(deck(WORDS, line(3, 2.4, 0, 1.6)), deck(WORDS, line(0.6, 2.4, 6, 1.6)))).toEqual([]);
  });

  it("names how far one that goes straight across is moved to run through no words, and it is silent there", async () => {
    const under = boxOf("Prices", 3.45, "Prices hold until the last day of May", { size: 20 });
    const [said = "", ...rest] = await checkLines(deck(WORDS, under, line(0.6, 3.25, 8, 0)));
    expect(rest).toEqual([]);
    expect(said).toMatch(/ Move the arrow (?:up|down) 0\.\d\d in, to [\d.]+ in from the slide's top, where it runs through no words\.$/u);
    const y = Number(/, to ([\d.]+) in/u.exec(said)?.[1]);
    expect(await checkLines(deck(WORDS, under, line(0.6, y, 8, 0)))).toEqual([]);
  });

  it("says nothing of a line under the words, beside them, that ends at them, or that a card hides", async () => {
    expect(await checkLines(deck(WORDS, line(1, 3.55, 7, 0)))).toEqual([]);
    expect(await checkLines(deck(WORDS, line(7.6, 2.4, 0, 1.6)))).toEqual([]);
    expect(await checkLines(deck(WORDS, line(3, 1.8, 0, 1.2)))).toEqual([]);
    const card: GPiece = { ...{ kind: "shape", name: "Card", geom: "rect", box: box(1, 2.8, 6, 1), fill: { rgb: "E6EEF2" } }, body: { paras: [{ runs: [{ text: "Tickets are sold on board", size: 20 }] }] } };
    expect(await checkLines(deck(line(0.4, 3.3, 8, 0), card))).toEqual([]);
  });
});

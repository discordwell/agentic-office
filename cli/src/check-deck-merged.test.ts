// ao check on a deck whose slides were merged: what stands on another slide now is not gone, line by line.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const list = (name: string, y: number, ...lines: string[]): GPiece => ({
  ...{ kind: "shape", name, textBox: true, box: box(1, y, 10, 2.4) },
  body: { paras: lines.map((text) => ({ runs: [{ text, size: 16 }] })) },
});
const slide = (title: string, notes: readonly string[], ...pieces: GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), ...pieces], notes: [...notes] });

const NORTH = ["North pier takes the ferry", "Its crane lifts four tonnes", "The slipway needs new timber"];
const SOUTH = ["South pier takes the yachts.", "Water and power on every berth", "The steps are lit at night"];
const SAID = ["The council walked the quay in May", "Ask Mara for the photographs"];
const FARES = slide("Fares", ["Say that nothing changes before spring"], list("Fares", 2, "Adults pay four pounds on board", "Children under twelve ride free"));
const old = smallDeck("Ferry", [
  FARES,
  slide("North pier", ["Start with the ferry"], list("North", 2, ...NORTH)),
  slide("South pier", SAID, list("South", 2, ...SOUTH)),
]);
/** The two piers on one slide, all lines in one box and in one slide's notes. */
const merged = (lines: readonly string[], notes: readonly string[]): Uint8Array => smallDeck("Ferry", [FARES, slide("Both piers", notes, list("Piers", 2, ...lines))]);
const MIXED = ["South pier takes the yachts", "north pier takes the ferry", "Its crane lifts four tonnes", "Water and power on every berth", "The slipway needs new timber", "The steps are lit at night"];
const BOTH = ["Ask Mara for the photographs", "Start with the ferry", "The council walked the quay in May", "Then the yachts, the berths and the lights, one after the other, and leave time for questions"];

describe("ao check on slides merged into one", () => {
  it("says nothing of a box and notes whose lines all stand there, in another order and with others between", async () => {
    expect(await checkLines(merged(MIXED, BOTH), old)).toEqual([]);
    const share = smallDeck("Ferry", [FARES, slide("Share", [], list("Big", 2, "6.8%"), list("Small", 4.6, "of all trips start at the pier"))]);
    const joined = smallDeck("Ferry", [FARES, slide("Share", [], list("Joined", 3, "Of all trips start at the pier:", "6.8%", "The rest start in the town"))]);
    expect(await checkLines(joined, share)).toEqual([]);
  });

  it("says nothing of a box and notes that went to another slide, where one of another make stands in their slide's place", async () => {
    const last = slide("What we ask", ["Thank them"], list("Ask", 2, "Two hundred pounds for the timber"));
    const was = smallDeck("Ferry", [FARES, slide("North pier", ["Start with the ferry"], list("North", 2, ...NORTH)), last, slide("South pier", SAID, list("South", 2, ...SOUTH)), slide("Close", [], list("End", 2, "Tea is served in the ticket hall"))]);
    const now = smallDeck("Ferry", [FARES, slide("Both piers", BOTH, list("Piers", 2, ...MIXED)), last, slide("The vote", ["Count the hands"], list("Vote", 2, "Members vote by show of hands")), slide("Close", [], list("End", 2, "Tea is served in the ticket hall"))]);
    expect(await checkLines(now, was)).toEqual([]);
  });

  it("names the one line that stands nowhere, and no box", async () => {
    const without = MIXED.filter((l) => !l.startsWith("The steps"));
    expect(await checkLines(merged(without, BOTH), old)).toEqual([
      expect.stringMatching(/^- slide [23] "(?:North|South) pier": the line "The steps are lit at night" is gone\. Put it back from the file as it was, or say in your reply that it went\.$/u),
    ]);
  });

  it("says nothing of a line put in other words, there or in a slide that keeps its place", async () => {
    const reworded = MIXED.map((l) => (l.startsWith("The slipway") ? "New timber for the slipway: 40 planks" : l));
    expect(await checkLines(merged(reworded, BOTH), old)).toEqual([]);
    const said = (tail: string): GSlide => slide("South pier", ["Yachts are the swing: they double between April and June."], list("South", 2, ...SOUTH.slice(0, 2), `Per 100 berths. ${tail}`));
    const was = smallDeck("Ferry", [FARES, slide("North pier", ["Start with the ferry"], list("North", 2, ...NORTH)), said("August counts two boats twice: see the notes.")]);
    const edits = { "August counts two boats twice": "The second quarter uses the mended count", "they double between April and June": "they fall by a third from spring to summer" };
    const now = partsRewritten(was, (d) => d.slides.slice(2).flatMap((s) => [s.part, ...(s.notes === null ? [] : [s.notes.part])]), (x) =>
      Object.entries(edits).reduce((text, [a, b]) => text.replace(a, b), x),
    );
    expect(await checkLines(now, was)).toEqual([]);
  });

  it("says nothing of the questions put anew on a slide, where another slide of the deck was cut", async () => {
    const asked = ["How many boats use the pier?", "Is there a quiet season?", "Which berths stand empty?"];
    const answers = ["Forty daily", "Since November", "Both small ones", "Fares matter"];
    const found = (questions: readonly string[]): GSlide => slide("What we found", ["Three answers"], list("Found", 2, ...questions.flatMap((q, i) => [q, answers[i] ?? ""]), answers[3] ?? ""));
    const deck = (questions: readonly string[], ...rest: GSlide[]): Uint8Array => smallDeck("Ferry", [slide("What we asked", [], list("Asked", 2, ...questions)), FARES, ...rest, found(questions)]);
    const anew = [
      "Q1: What traffic does each quay in the harbour town carry over a whole year of sailings, counted by hand at the gate?",
      "Q2: Do numbers change between summer and winter timetables, and by how much on weekdays and at weekends?",
      "Q3: Where along the front could more visitors moor overnight without a pilot, a tender or a new pontoon?",
    ];
    const seasons = slide("The seasons in a table", ["The table gives the same figures as the chart"], list("Table", 2, "Summer sailings were counted twice"));
    expect(await checkLines(deck(anew), deck(asked, seasons))).toEqual([]);
  });

  it("says nothing of a line of merged slides in a deck that was cut down", async () => {
    const more = slide("Tides", ["Skip this one"], list("Tides", 2, "High water moves by fifty minutes", "Spring tides close the ramp"));
    const was = smallDeck("Ferry", [FARES, slide("North pier", ["Start with the ferry"], list("North", 2, ...NORTH)), slide("South pier", SAID, list("South", 2, ...SOUTH)), more]);
    expect(await checkLines(merged(MIXED, BOTH.filter((l) => !l.startsWith("Start"))), was)).toEqual([]);
  });

  it("names notes that went whole once, and not their lines beside them", async () => {
    const lines = await checkLines(merged(MIXED, []), old);
    expect(lines.join("\n").match(/Start with the ferry/gu)).toHaveLength(1);
    expect(lines.join("\n").match(/The council walked the quay/gu)).toHaveLength(1);
  });

  it("names a line that only the notes had of the slide that is gone", async () => {
    expect(await checkLines(merged(MIXED, BOTH.filter((l) => !l.startsWith("Start"))), old)).toEqual([
      expect.stringMatching(/^- slide 2 "North pier": the line "Start with the ferry" of the speaker notes is gone\./u),
    ]);
  });
});

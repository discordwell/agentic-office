// ao check on a deck whose slides were merged: what stands on another slide now is not gone, line by line.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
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
const SAID = ["The council saw both piers in May", "Ask Mara for the photographs"];
const FARES = slide("Fares", ["Say that nothing changes before spring"], list("Fares", 2, "Adults pay four pounds on board", "Children under twelve ride free"));
const old = smallDeck("Ferry", [
  FARES,
  slide("North pier", ["Start with the ferry"], list("North", 2, ...NORTH)),
  slide("South pier", SAID, list("South", 2, ...SOUTH)),
]);
/** The two piers on one slide, all lines in one box and in one slide's notes. */
const merged = (lines: readonly string[], notes: readonly string[]): Uint8Array => smallDeck("Ferry", [FARES, slide("Both piers", notes, list("Piers", 2, ...lines))]);
const MIXED = ["South pier takes the yachts", "north pier takes the ferry", "Its crane lifts four tonnes", "Water and power on every berth", "The slipway needs new timber", "The steps are lit at night"];
const BOTH = ["Ask Mara for the photographs", "Start with the ferry", "The council saw both piers in May", "Then the yachts, the berths and the lights, one after the other, and leave time for questions"];

describe("ao check on slides merged into one", () => {
  it("says nothing of a box and notes whose lines all stand there, in another order and with others between", async () => {
    expect(await checkLines(merged(MIXED, BOTH), old)).toEqual([]);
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

  it("names a line of which another slide has the twin", async () => {
    const was = smallDeck("Ferry", [FARES, slide("Repair", [], list("Repair", 2, "The crossing shuts for two of them", ...NORTH)), slide("Replace", [], list("Replace", 2, "The crossing shuts for all of them", ...SOUTH))]);
    const now = smallDeck("Ferry", [FARES, slide("Repair or replace", [], list("Both", 2, "The crossing shuts for all of them", ...MIXED))]);
    expect(await checkLines(now, was)).toEqual([expect.stringMatching(/the line "The crossing shuts for two of them" is gone\./u)]);
  });

  it("names notes that went whole once, and not their lines beside them", async () => {
    const lines = await checkLines(merged(MIXED, []), old);
    expect(lines.join("\n").match(/Start with the ferry/gu)).toHaveLength(1);
    expect(lines.join("\n").match(/The council saw both piers/gu)).toHaveLength(1);
  });

  it("names a line that only the notes had", async () => {
    expect(await checkLines(merged(MIXED, BOTH.filter((l) => !l.startsWith("The council"))), old)).toEqual([
      expect.stringMatching(/the line "The council saw both piers in May" of the speaker notes is gone\./u),
    ]);
  });
});

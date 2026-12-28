// The count of words behind each join of decks: a file that lost one, has it twice or has it in another line is known,
// whatever made it, and right work is not.
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import { sideOf, type DeckSide } from "@agentic-office/service/core/deck-compare";
import { unaccounted } from "@agentic-office/service/core/deck-join";
import { expect, test } from "vitest";
import { bullets, deck, table, title } from "../testing/decks.ts";

const side = (...lines: readonly string[]): DeckSide => {
  const r = sideOf(deck([{ id: 256, shapes: title("Boat club") + bullets(...lines) + table(4, [["Gig", "120"]]) }]), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.side;
};
const counted = (base: DeckSide, theirs: DeckSide, now: DeckSide, file: DeckSide, whole = true): unknown => unaccounted({ base, theirs, now, file, acts: [], own: [], isAnew: false, whole, clashes: [] });

test("a word that is gone, stands twice, or went into another line is named, and what both wrote alike is not", () => {
  const [base, theirs, now] = [side("Fees rise in May", "Open all year"), side("Fees rise in early May", "Open all year"), side("Fees rise in May", "Open all winter")];
  expect(counted(base, theirs, now, side("Fees rise in early May", "Open all winter"))).toEqual({ lost: [], misplaced: [] });
  expect(counted(base, theirs, now, now)).toEqual({ lost: ["early"], misplaced: ["early"] });
  expect(counted(base, theirs, now, side("Fees rise in early early May", "Open all winter"))).toEqual({ lost: ["early"], misplaced: [] });
  expect(counted(base, theirs, now, side("Fees rise in May", "Open early all winter"))).toEqual({ lost: [], misplaced: ["early"] });
  expect(counted(base, theirs, theirs, theirs)).toEqual({ lost: [], misplaced: [] });
  // Of some of the changes alone the others are not missed.
  expect(counted(base, theirs, now, now, false)).toEqual({ lost: [], misplaced: [] });
  expect(counted(base, theirs, now, side("Fees rise in May", "Open"), false)).toEqual({ lost: ["all", "winter"], misplaced: [] });
});

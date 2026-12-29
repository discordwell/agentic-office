import { describe, expect, it } from "vitest";
import { compare, join, type BookChange, type BookJoined, type JoinOptions } from "../index.ts";
import { book, hires } from "../testing/books.ts";

const BY: JoinOptions = { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") };
async function joined(base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<BookJoined> {
  const r = await join({ base, theirs, now }, { ...BY, ...more });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "workbook") throw new Error(r.format);
  return r;
}
type Boats = Parameters<typeof hires>[0];
const list = (rows: Boats): Uint8Array => book({ Hires: hires(rows) });
const said = (changes: readonly BookChange[]): unknown[] => changes.map((c) => [c.kind, c.was, c.now]);
/** What two files differ in, "" where they read alike. */
async function apart(a: Uint8Array, b: Uint8Array): Promise<unknown> {
  const r = await compare(a, b);
  return r.ok && r.format === "workbook" ? said(r.changes) : r;
}

const BOATS: Boats = [["Gig 1", 3, 24], ["Gig 2", 2, 27], ["Gig 3", 4, 30], ["Gig 4", 3, 21], ["Gig 5", 5, 22]];
const [ONE, TWO, THREE, FOUR, FIVE] = BOATS as [Boats[number], Boats[number], Boats[number], Boats[number], Boats[number]];
const BASE = list(BOATS);

describe("join of three workbooks", () => {
  it("puts a typed cell beside another, and works out what reads both", async () => {
    const r = await joined(BASE, list([ONE, ["Gig 2", 4, 27], THREE, FOUR, FIVE]), list([ONE, TWO, THREE, ["Gig 4", 3, 25], FIVE]));
    expect(await apart(r.file, list([ONE, ["Gig 2", 4, 27], THREE, ["Gig 4", 3, 25], FIVE]))).toEqual([]);
    expect(said(r.changes)).toEqual([
      ["text", "B3: 2", "B3: 4"],
      ["text", "D3: =B3*C3 → 54", "D3: =B3*C3 → 108"],
      ["text", "D7: =SUM(D2:D6) → 431", "D7: =SUM(D2:D6) → 485"],
    ]);
    expect(said(r.differs).slice(0, 1)).toEqual([["text", "C5: 21", "C5: 25"]]);
    expect([r.clashes, r.notes, r.moved]).toEqual([[], [], []]);
  });

  it("takes a sort back whole", async () => {
    const sorted = list([THREE, TWO, ONE, FIVE, FOUR]);
    const seen = await compare(BASE, sorted);
    const r = await joined(sorted, BASE, sorted, { only: seen.ok ? seen.changes.slice(0, 1).map((c) => c.id) : [] });
    expect(await apart(r.file, BASE)).toEqual([]);
  });

});

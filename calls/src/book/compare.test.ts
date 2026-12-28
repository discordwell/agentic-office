import { describe, expect, it } from "vitest";
import { compare, type BookChange, type BookCompared } from "../index.ts";
import { book, hires, type Rows } from "../testing/books.ts";

async function compared(old: Uint8Array, now: Uint8Array): Promise<BookCompared> {
  const r = await compare(old, now);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r;
}
const sheets = (old: Rows, now: Rows): Promise<BookCompared> => compared(book({ Hires: old }), book({ Hires: now }));
const said = (changes: readonly BookChange[]): unknown[] => changes.map((c) => [c.kind, c.oldCells, c.cells, c.was, c.now, ...(c.followed ? ["follows"] : [])]);

const BOATS = [["Gig 1", 3, 24], ["Gig 2", 2, 27], ["Gig 3", 4, 30], ["Gig 4", 3, 21], ["Gig 5", 5, 22]] as const;
const [ONE, TWO, THREE, FOUR, FIVE] = BOATS;

describe("compare of two workbooks", () => {
  it("names a typed cell, and what its formulas come to as following it", async () => {
    const r = await sheets(hires(BOATS), hires([ONE, ["Gig 2", 4, 27], THREE, FOUR, FIVE]));
    expect(said(r.changes)).toEqual([
      ["text", "B3", "B3", "B3: 2", "B3: 4"],
      ["text", "D3", "D3", "D3: =B3*C3 → 54", "D3: =B3*C3 → 108", "follows"],
      ["text", "D7", "D7", "D7: =SUM(D2:D6) → 419", "D7: =SUM(D2:D6) → 473", "follows"],
    ]);
    expect(r.changes[0]).toMatchObject({ held: [{ cell: "B3", value: 2 }], holds: [{ cell: "B3", value: 4, sheet: "Hires" }] });
    expect(r.moved).toEqual([]);
  });

  it("knows the rows under one that was put in, or taken out, for the ones they were", async () => {
    const r = await sheets(hires(BOATS), hires([ONE, ["Gig 9", 1, 20], TWO, THREE, FIVE]));
    expect(said(r.changes)).toEqual([
      ["added", null, "3:3", null, "3 | Gig 9 | 1 | 20 | → 20"],
      ["removed", "5:5", "5:5", "5 | Gig 4 | 3 | 21 | → 63", null],
      ["text", "D7", "D7", "D7: =SUM(D2:D6) → 419", "D7: =SUM(D2:D6) → 376", "follows"],
    ]);
    expect(r.moved).toEqual([
      { sheet: "Hires", axis: "rows", from: 3, count: 2, to: 4 },
      { sheet: "Hires", axis: "rows", from: 5, count: 1, to: null },
    ]);
  });

  it("tells a sorted list as one change, with a corrected cell in the row where it stands now", async () => {
    const r = await sheets(hires(BOATS), hires([THREE, TWO, ["Gig 1", 3, 25], FIVE, FOUR]));
    expect(said(r.changes)).toEqual([
      ["moved", "2:6", "2:6", "sort rows 2 to 6 by A", "sort rows 2 to 6 by C descending"],
      ["text", "C2", "C4", "C2: 24", "C4: 25"],
      ["text", "D2", "D4", "D2: =B2*C2 → 72", "D4: =B4*C4 → 75", "follows"],
      ["text", "D7", "D7", "D7: =SUM(D2:D6) → 419", "D7: =SUM(D2:D6) → 422", "follows"],
    ]);
    expect(r.moved).toEqual([
      { sheet: "Hires", axis: "rows", from: 2, count: 1, to: 4 },
      { sheet: "Hires", axis: "rows", from: 4, count: 1, to: 2 },
      { sheet: "Hires", axis: "rows", from: 5, count: 1, to: 6 },
      { sheet: "Hires", axis: "rows", from: 6, count: 1, to: 5 },
    ]);
  });

  it("gives a change the same id whichever file is called the older", async () => {
    const [old, now] = [book({ Hires: hires(BOATS) }), book({ Hires: hires([THREE, ONE, ["Gig 9", 1, 20], TWO, ["Gig 4", 9, 21]]) })];
    const [there, back] = [await compared(old, now), await compared(now, old)];
    const ids = (r: BookCompared): string[] => r.changes.map((c) => c.id).sort();
    expect(there.changes.length).toBeGreaterThan(3);
    expect(ids(back)).toEqual(ids(there));
    expect(new Set(ids(there)).size).toBe(there.changes.length);
  });

  it("takes a figure typed on another line for no row that moved", async () => {
    const r = await sheets([["Deposit"], [null, 50], [null], ["Rent"], [null]], [["Deposit"], [null], [null], ["Rent"], [null, 50]]);
    expect(r.moved).toEqual([]);
    expect(r.changes).toHaveLength(2);
  });

  it("follows a column that was put in, and names the new one with what it holds", async () => {
    const old = [["Boat", "Hours", "Fee"], ["Gig 1", 3, 24], ["Gig 2", 2, 27], ["Gig 3", 4, 30]];
    const r = await sheets(old, old.map(([a, ...rest], k) => [a ?? null, k === 0 ? "Day" : `day ${k}`, ...rest]));
    expect(said(r.changes)).toEqual([["added", null, "B:B", null, "B | Day | day 1 | day 2 | day 3"]]);
    expect(r.moved).toEqual([{ sheet: "Hires", axis: "columns", from: 2, count: 16_382, to: 3 }]);
  });

  it("pairs a sheet that was renamed by what it holds, and names the new and the lost one", async () => {
    const list = hires(BOATS);
    const r = await compared(book({ Hires: list, Rates: [["Rate", 5]] }), book({ Crew: list, Log: [["Nothing yet"]] }));
    expect(said(r.changes)).toEqual([
      ["removed", null, null, "Rates", null],
      ["added", null, null, null, "Log"],
      ["text", null, null, "Hires", "Crew"],
    ]);
    expect(r.moved).toEqual([
      { sheet: "Rates", axis: "sheet", to: null },
      { sheet: "Hires", axis: "sheet", to: "Crew" },
    ]);
  });

  it("names a formula that reads other cells, and none that only went along with its rows", async () => {
    const at = (f: string): Rows => [["Rate", 5], ["Boats", 2], ["Due", { f, v: 10 }]];
    expect((await sheets(at("B1*B2"), at("B1*B2+0"))).changes).toHaveLength(1);
    const r = await sheets(at("B1*B2"), [["Season", 2027], ["Rate", 5], ["Boats", 2], ["Due", { f: "B2*B3", v: 10 }]]);
    expect(r.changes.map((c) => c.kind)).toEqual(["added"]);
  });

  it("holds what another program spells its own way for the same", async () => {
    const r = await sheets(
      [["Ann\r\nTeal", 0.1 + 0.2, true, { f: "VLOOKUP(A1,A1:C1,2,FALSE)", v: 1 / 3 }, { f: "SUM(B:B)", v: 0.3 }]],
      [["Ann\nTeal", 0.3, { f: "TRUE()", v: 1 }, { f: "vlookup( A1, A1:C1, 2, 0 )", v: 0.333333333333333 }, { f: "SUM(B1:B1048576)", v: 0.3 }]],
    );
    expect(r.changes).toEqual([]);
    expect(r.notes).toEqual([]);
  });

  it("says in a note where a program wrote no results, and where it works one out its own way", async () => {
    const bare = await sheets([[2, { f: "A1*2", v: 4 }]], [[2, { f: "A1*2" }]]);
    expect([bare.changes, bare.notes.map((n) => n.code)]).toEqual([[], ["values_gone"]]);
    const other = await sheets([[2, { f: "XLOOKUP(2,A1,A1)", v: 2 }]], [[2, { f: "XLOOKUP(2,A1,A1)", v: "#NAME?" }]]);
    expect([other.changes, other.notes.map((n) => [n.code, n.line])]).toEqual([[], [["worked_out_elsewise", "Hires!B1"]]]);
  });

  it("answers for a file that is no workbook with a refusal", async () => {
    const r = await compare(book({ Hires: [[1]] }), new TextEncoder().encode("a,b\n1,2"));
    expect(r).toMatchObject({ ok: false, refused: [{ code: "format_not_served" }] });
  });
});

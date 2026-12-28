import { describe, expect, it } from "vitest";
import { compare, join, type BookChange, type BookJoined, type JoinOptions } from "../index.ts";
import { book, hires, type Rows } from "../testing/books.ts";

const BY: JoinOptions = { author: "Ann Teal", date: new Date("2027-03-02T09:00:00Z") };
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

  it("says where the rows of `now` and those of `theirs` are in the file", async () => {
    const r = await joined(BASE, list([ONE, ["Punt", 1, 9], TWO, THREE, FOUR, FIVE]), list([TWO, THREE, FOUR, FIVE]));
    const rows = (moved: BookJoined["moved"]): (readonly [number, number | null])[] => moved.flatMap((m) => (m.axis === "rows" ? [[m.from, m.to] as const] : []));
    // The Punt stands in row 2 of the file, over all that `now` has.
    expect([rows(r.moved), rows(r.movedFromTheirs)]).toEqual([[[2, 3]], [[2, null], [3, 2]]]);
  });

  it("puts a change on the row where a sort left it, whichever side sorted", async () => {
    const [sorted, fee] = [list([THREE, TWO, ONE, FIVE, FOUR]), list([ONE, TWO, THREE, ["Gig 4", 3, 25], FIVE])];
    const both = list([THREE, TWO, ONE, FIVE, ["Gig 4", 3, 25]]);
    expect(await apart((await joined(BASE, sorted, fee)).file, both)).toEqual([]);
    expect(await apart((await joined(BASE, fee, sorted)).file, both)).toEqual([]);
  });

  it("keeps a row that each side wrote under the list, under one sum of both", async () => {
    const [six, seven] = [["Gig 6", 1, 10], ["Gig 7", 2, 20]] as const;
    const r = await joined(BASE, list([...BOATS, six]), list([...BOATS, seven]));
    expect(await apart(r.file, list([...BOATS, seven, six]))).toEqual([]);
    expect(r.clashes).toEqual([]);
  });

  it("closes the gap where one side took the last row out and the other wrote more under it", async () => {
    const at = (rows: Rows): Uint8Array => book({ Hires: [["Boat", "Fee"], ...rows] });
    const [one, two, three] = [["Gig 1", 24], ["Gig 2", 27], ["Gig 3", 30]] as const;
    const r = await joined(at([one, two]), at([one]), at([one, two, three]));
    expect(await apart(r.file, at([one, three]))).toEqual([]);
  });

  it("sums a row put in where the other side took out the first of the list", async () => {
    const nine = ["Gig 9", 1, 50] as const;
    const r = await joined(BASE, list([ONE, nine, TWO, THREE, FOUR, FIVE]), list(BOATS.slice(1)));
    expect(await apart(r.file, list([nine, TWO, THREE, FOUR, FIVE]))).toEqual([]);
  });

  it("leaves the cell that both changed as `prefer` says, and tells all three texts", async () => {
    const [theirs, now] = [list([ONE, ["Gig 2", 4, 27], THREE, FOUR, FIVE]), list([ONE, ["Gig 2", 9, 27], THREE, FOUR, FIVE])];
    const r = await joined(BASE, theirs, now);
    expect(r.file).toBe(now);
    expect(r.clashes).toMatchObject([{ line: "Hires!B3", sheet: "Hires", cells: "B3", base: "B3: 2", theirs: "B3: 4", now: "B3: 9", stands: "now" }]);
    const other = await joined(BASE, theirs, now, { prefer: "theirs" });
    expect([await apart(other.file, theirs), other.clashes[0]?.stands]).toEqual([[], "theirs"]);
  });

  it("tells a row that one side took out and the other changed", async () => {
    const [out, changed] = [list([ONE, THREE, FOUR, FIVE]), list([ONE, ["Gig 2", 7, 27], THREE, FOUR, FIVE])];
    const r = await joined(BASE, out, changed);
    expect([r.file, r.clashes.map((c) => [c.base, c.theirs, c.now, c.stands])]).toEqual([changed, [["3 | Gig 2 | 2 | 27 | → 54", null, "3 | Gig 2 | 7 | 27 | → 189", "now"]]]);
    expect(await apart((await joined(BASE, changed, out, { prefer: "theirs" })).file, changed)).toEqual([]);
  });

  it("takes one change back by its id and leaves all that came after", async () => {
    const after = list([ONE, ["Gig 2", 4, 27], THREE, FOUR, FIVE, ["Gig 6", 1, 10]]);
    const now = list([ONE, ["Gig 2", 4, 27], THREE, ["Gig 4", 3, 99], FIVE, ["Gig 6", 1, 10]]);
    const seen = await compare(BASE, after);
    const row = seen.ok ? seen.changes.find((c) => c.kind === "added") : undefined;
    const r = await joined(after, BASE, now, { only: [row?.id ?? ""] });
    expect(await apart(r.file, list([ONE, ["Gig 2", 4, 27], THREE, ["Gig 4", 3, 99], FIVE]))).toEqual([]);
    expect(await join({ base: after, theirs: BASE, now }, { ...BY, only: ["none"] })).toMatchObject({ ok: true, file: now, changes: [], notes: [{ code: "change_unknown" }] });
  });

  it("takes a sort back whole", async () => {
    const sorted = list([THREE, TWO, ONE, FIVE, FOUR]);
    const seen = await compare(BASE, sorted);
    const r = await joined(sorted, BASE, sorted, { only: seen.ok ? seen.changes.slice(0, 1).map((c) => c.id) : [] });
    expect(await apart(r.file, BASE)).toEqual([]);
  });

  it("brings nothing a second time, and changes no byte where there is nothing to bring", async () => {
    const theirs = list([ONE, ["Gig 9", 1, 50], ["Gig 2", 4, 27], FOUR, FIVE]);
    const once = await joined(BASE, theirs, BASE);
    expect(once.differs).toEqual([]);
    expect((await joined(BASE, theirs, once.file)).file).toBe(once.file);
    expect((await joined(BASE, BASE, theirs)).file).toBe(theirs);
  });

  it("brings a column, a sheet with formulas and a new name of a sheet", async () => {
    const plain: Rows = [["Boat", "Fee"], ["Gig 1", 24], ["Gig 2", 27]];
    const theirs = book({ Crew: plain.map((r, k) => [r[0] ?? null, ["Day", "Mon", "Tue"][k] ?? null, r[1] ?? null]), Sums: [["Due", { f: "SUM(Crew!C2:C3)", v: 51 }]] });
    const now = book({ Hires: [["Boat", "Fee"], ["Gig 1", 24], ["Gig 2", 30]] });
    const r = await joined(book({ Hires: plain }), theirs, now);
    const both = book({ Crew: [["Boat", "Day", "Fee"], ["Gig 1", "Mon", 24], ["Gig 2", "Tue", 30]], Sums: [["Due", { f: "SUM(Crew!C2:C3)", v: 54 }]] });
    expect(await apart(r.file, both)).toEqual([]);
  });

  it("leaves #REF! where a formula of the other side reads a row that was taken out", async () => {
    const [base, theirs] = [[["Rate", 5], ["Boats", 2], ["Days", 3]], [["Rate", 5], ["Days", 3]]] as const;
    const now = book({ Hires: base, Sum: [[{ f: "Hires!B2*2", v: 4 }]] });
    const r = await joined(book({ Hires: base }), book({ Hires: theirs }), now);
    expect(r.changes.filter((c) => c.sheet === "Sum").map((c) => c.now)).toEqual(["A1: =Hires!#REF!*2 → #REF!"]);
  });
});

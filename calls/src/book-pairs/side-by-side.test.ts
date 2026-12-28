// Two lists beside each other on the same rows, of which one is sorted or gets a row while the other stands still.
import { expect, test } from "vitest";
import { compare, join, read, type BookJoined, type JoinOptions } from "../index.ts";
import { book, type Given } from "../testing/book.ts";

type Row = readonly [name: string, fee: number, hours: number];
const GIGS: readonly Row[] = [["Gig 1", 30, 2], ["Gig 2", 24, 3], ["Gig 3", 27, 1], ["Gig 4", 21, 4], ["Gig 5", 29, 5]];
const PIERS: readonly Row[] = [["Pier 1", 8, 1], ["Pier 2", 9, 2], ["Pier 3", 7, 3], ["Pier 4", 6, 4], ["Pier 5", 11, 5]];
/** Boats in columns A to D and berths in F to I, each row with what it comes to. */
function harbour(boats: readonly Row[], berths: readonly Row[]): Uint8Array {
  const side = (r: Row | undefined, row: number, [fee, hours]: readonly [string, string]): Given[] => (r === undefined ? [null, null, null, null] : [...r, { f: `${fee}${row}*${hours}${row}`, v: r[1] * r[2] }]);
  const rows = Array.from({ length: Math.max(boats.length, berths.length) }, (_, k) => [...side(boats[k], k + 2, ["B", "C"]), null, ...side(berths[k], k + 2, ["G", "H"])]);
  return book([{ name: "Harbour", rows: [["Boat", "Fee", "Hours", "Due", null, "Berth", "Rate", "Days", "Cost"], ...rows] }]);
}
/** Each boat and berth of a file with its figures. */
async function inFile(file: Uint8Array): Promise<Record<string, unknown[]>> {
  const r = await read(file);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  const cells = new Map(r.cells.map((c) => [c.cell, c.value]));
  return Object.fromEntries([2, 3, 4, 5, 6, 7, 8].flatMap((row) => ["ABCD", "FGHI"].flatMap(([a = "", ...others]) => (typeof cells.get(`${a}${row}`) === "string" ? [[cells.get(`${a}${row}`), others.map((c) => cells.get(`${c}${row}`))]] : []))));
}
async function joined(base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<BookJoined> {
  const r = await join({ base, theirs, now }, { author: "Ann Teal", ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
const BASE = harbour(GIGS, PIERS);
const byFee = [...GIGS].sort((a, b) => a[1] - b[1]);
const SORTED = harbour(byFee, PIERS);
const paid = (rows: readonly Row[], name: string, fee: number): Row[] => rows.map((r) => (r[0] === name ? [name, fee, r[2]] : r));

test("a sort of one of two lists is one change, of its cells", async () => {
  const seen = await compare(BASE, SORTED);
  expect(seen.ok && seen.changes).toMatchObject([{ kind: "moved", cells: "A2:D6", oldCells: "A2:D6", was: "sort A2:D6 by A", now: "sort A2:D6 by B" }]);
});

test("a fee typed meanwhile stands with its boat, whichever side sorted, and all of it is taken back", async () => {
  const typed = harbour(paid(GIGS, "Gig 2", 99), paid(PIERS, "Pier 3", 50));
  for (const [theirs, now] of [[SORTED, typed], [typed, SORTED]] as const) {
    const r = await joined(BASE, theirs, now);
    expect(await compare(harbour(paid(byFee, "Gig 2", 99), paid(PIERS, "Pier 3", 50)), r.file)).toMatchObject({ ok: true, changes: [] });
    expect([r.clashes, r.notes]).toEqual([[], []]);
    expect(await inFile(r.file)).toMatchObject({ "Gig 2": [99, 3, 297], "Gig 1": [30, 2, 60], "Pier 3": [50, 3, 150] });
    expect(await compare(now, (await joined(r.file, now, r.file)).file)).toMatchObject({ ok: true, changes: [] });
    expect((await joined(BASE, theirs, r.file)).changes).toEqual([]);
  }
});

test("a row that went into one list pushes down its own rows alone", async () => {
  const more = harbour([...GIGS.slice(0, 2), ["Punt", 5, 6], ...GIGS.slice(2)], PIERS);
  const r = await joined(BASE, more, harbour(paid(GIGS, "Gig 4", 77), paid(PIERS, "Pier 4", 66)));
  expect(await inFile(r.file)).toMatchObject({ Punt: [5, 6, 30], "Gig 3": [27, 1, 27], "Gig 4": [77, 4, 308], "Pier 4": [66, 4, 264], "Pier 5": [11, 5, 55] });
  expect(r.clashes).toEqual([]);
});

test("where both sides moved one list, each its own way, one order stands whole and the other is told", async () => {
  const byHours = harbour([...GIGS].sort((a, b) => b[2] - a[2]), PIERS);
  const r = await joined(BASE, SORTED, byHours);
  expect([r.file === byHours, r.clashes]).toMatchObject([true, [{ cells: expect.stringMatching(/^A\d:D\d$/u), theirs: "sort A2:D6 by B", stands: "now" }]]);
  const its = await joined(BASE, SORTED, byHours, { prefer: "theirs" });
  expect(await compare(SORTED, its.file)).toMatchObject({ ok: true, changes: [] });
});

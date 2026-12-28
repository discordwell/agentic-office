import { describe, expect, it } from "vitest";
import { compare, type BookChange, type BookCompared } from "../index.ts";
import { book, hires, type Rows } from "../testing/books.ts";

async function compared(old: Uint8Array, now: Uint8Array): Promise<BookCompared> {
  const r = await compare(old, now);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "workbook") throw new Error(r.format);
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

  it("names the column a list was sorted by, and not one that counts its rows or was in order before", async () => {
    const list = (rows: readonly (readonly [string, number])[]): Rows => [["No", "Boat", "Day"], ...rows.map(([boat, day], k) => [k + 1, boat, day])];
    const r = await sheets(list([["Ann", 7], ["Bo", 9], ["Cy", 3], ["Di", 5]]), list([["Bo", 9], ["Ann", 7], ["Di", 5], ["Cy", 3]]));
    expect(r.changes.filter((c) => c.kind === "moved").map((c) => [c.was, c.now])).toEqual([["sort rows 2 to 5 by B", "sort rows 2 to 5 by C descending"]]);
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
    expect(said(r.changes)).toEqual([["added", null, "B:B", null, "B:B: Day | day 1 | day 2 | day 3"]]);
    expect(r.moved).toEqual([{ sheet: "Hires", axis: "columns", from: 2, count: 16_382, to: 3 }]);
  });

  it("pairs a sheet that was renamed by what it holds, and names the new and the lost one", async () => {
    const list = hires(BOATS);
    const r = await compared(book({ Hires: list, Rates: [["Rate", 5]] }), book({ Crew: list, Log: [["Nothing yet"]] }));
    expect(said(r.changes)).toEqual([
      ["removed", null, null, "Rates", null],
      ["text", null, null, "Hires", "Crew"],
      ["added", null, null, null, "Log"],
    ]);
    expect(r.moved).toEqual([
      { sheet: "Hires", axis: "sheet", to: "Crew" },
      { sheet: "Rates", axis: "sheet", to: null },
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
    const worked = await sheets([[2, { f: "A1*2" }]], [[2, { f: "A1*2", v: 4 }]]);
    expect([worked.changes, worked.notes.map((n) => n.code)]).toEqual([[], ["values_new"]]);
    const other = await sheets([[2, { f: "XLOOKUP(2,A1,A1)", v: 2 }]], [[2, { f: "XLOOKUP(2,A1,A1)", v: "#NAME?" }]]);
    expect([other.changes, other.notes.map((n) => [n.code, n.line])]).toEqual([[], [["worked_out_elsewise", "Hires!B1"]]]);
  });

  it("leaves what stands under a sorted list where it is, and what reads the list by its places", async () => {
    const list = BOATS.map((r) => [...r]);
    const [old, now] = [[["Boat", "Hours", "Fee"], ...list], [["Boat", "Hours", "Fee"], ...list.toSorted((a, b) => Number(b[2]) - Number(a[2]))]];
    const sum = { f: "SUM(Hires!B2:B50)", v: 17 };
    const r = await compared(book({ Hires: old, Sum: [[sum]] }), book({ Hires: now, Sum: [[sum]] }));
    expect(r.changes.map((c) => c.kind)).toEqual(["moved"]);
    expect(r.moved.every((m) => m.axis === "rows" && m.from <= 6 && m.to !== null)).toBe(true);
  });

  it("knows a row put in over the total of a short list", async () => {
    const list = (items: readonly (readonly [string, number])[]): Rows => [["Item", "Cost"], ...items, ["Total", { f: `SUM(B2:B${items.length + 1})`, v: items.reduce((n, [, cost]) => n + cost, 0) }]];
    const items = [["Rent", 500], ["Water", 40], ["Power", 60]] as const;
    const r = await sheets(list(items), list([...items, ["Gas", 80]]));
    expect(said(r.changes)).toEqual([
      ["added", null, "5:5", null, "5 | Gas | 80"],
      ["text", "B5", "B6", "B5: =SUM(B2:B4) → 600", "B6: =SUM(B2:B5) → 680", "follows"],
    ]);
  });

  it("knows a row put into a numbered list whose numbers went on", async () => {
    const list = (steps: readonly string[]): Rows => [["No", "Step"], ...steps.map((s, k) => [k + 1, s])];
    const r = await sheets(list(["Survey", "Dig", "Pour", "Build"]), list(["Survey", "Permit", "Dig", "Pour", "Build"]));
    expect(r.changes.filter((c) => c.kind !== "text").map((c) => [c.kind, c.now])).toEqual([["added", "3 | 2 | Permit"]]);
  });

  it("names a blank row that was put in", async () => {
    const r = await sheets([["Rent", 5], ["Water", 6]], [["Rent", 5], [], ["Water", 6]]);
    expect(said(r.changes)).toEqual([["added", null, "2:2", null, "2 |"]]);
  });

  it("tells a cell in a new row and a new column once, with the row", async () => {
    const r = await sheets([["Name", "Tel"], ["Ann", 11], ["Bo", 12]], [["Name", "Tel"], ["Ann", 11], ["Bo", 12], ["Cy", 13, "new"], ["Di", 14, "new"]]);
    expect(r.changes.map((c) => [c.kind, c.cells])).toEqual([["added", "4:4"], ["added", "5:5"]]);
  });

  it("tells two sheets that changed names as that", async () => {
    const [jan, feb] = [[["Ann", 1], ["Bo", 2], ["Cy", 3]], [["Di", 7], ["Ed", 8], ["Flo", 9]]];
    const r = await compared(book({ Jan: jan, Feb: feb }), book({ Feb: jan, Jan: feb }));
    expect(said(r.changes)).toEqual([["text", null, null, "Jan", "Feb"], ["text", null, null, "Feb", "Jan"]]);
  });

  it("takes a name that leads elsewhere for a reason of a result", async () => {
    const at = (cell: string, v: number): Uint8Array =>
      book({ Rates: [[5], [8], [{ f: "Rate*10", v }]] }, { names: `<definedName name="Rate">Rates!${cell}</definedName>` });
    const r = await compared(at("$A$1", 50), at("$A$2", 80));
    expect([said(r.changes), r.notes]).toEqual([[["text", "A3", "A3", "A3: =Rate*10 → 50", "A3: =Rate*10 → 80", "follows"], ["text", null, null, "Rate: Rates!$A$1 → 5", "Rate: Rates!$A$2 → 8"]], []]);
  });

  it("answers for a file that is no workbook with a refusal", async () => {
    const r = await compare(book({ Hires: [[1]] }), new TextEncoder().encode("a,b\n1,2"));
    expect(r).toMatchObject({ ok: false, refused: [{ code: "file_unreadable" }] });
  });

  it("tells the last row that is gone from one of two lists, while rows of the other went by themselves", async () => {
    const of = (boats: readonly number[], berths: readonly number[]): Uint8Array => book({ Hires: [["Boat", "Fee", null, "Berth", "Rate"], ...boats.map((fee, k) => [`Gig ${fee}`, fee, null, `Pier ${berths[k] ?? 0}`, berths[k] ?? null])] });
    const r = await compare(of([21, 24, 27, 30], [8, 12, 7, 6]), of([21, 24, 27], [8, 7, 6]));
    expect(r.ok && r.changes.flatMap((c) => (c.now === null ? [c.was] : []))).toEqual(expect.arrayContaining([expect.stringContaining("Gig 30"), expect.stringContaining("Pier 12")]));
  });

  it("tells no other formula where a script put a row in and left the text of a sum over a wider range as it was", async () => {
    const of = (fees: readonly number[]): Uint8Array => book({ Hires: [["Boat", "Fee"], ...fees.map((fee) => [`Gig ${fee}`, fee])], Sum: [[{ f: "SUM(Hires!B2:B40)", v: fees.reduce((n, x) => n + x, 0) }]] });
    const r = await compare(of([21, 24, 27]), of([21, 24, 26, 27]));
    expect(r.ok && r.changes).toMatchObject([{ kind: "added", line: "Hires!4:4" }, { line: "Sum!A1", followed: true }]);
  });

  it("tells a column taken out and another put in at the end as these two, and not the one between them", async () => {
    const all: Readonly<Record<string, readonly (string | number)[]>> = { Boat: ["Gig 1", "Gig 2", "Gig 3", "Gig 4"], Fee: [21, 24, 27, 30], Hours: [3, 9, 2, 8], Berth: ["Pier 4", "Pier 2", "Pier 9", "Pier 7"], Wood: ["oak", "tar", "tin", "elm"] };
    const of = (...heads: string[]): Uint8Array => book({ Hires: [heads, ...[0, 1, 2, 3].map((k) => heads.map((h) => all[h]?.[k] ?? null))] });
    const r = await compared(of("Boat", "Fee", "Hours", "Berth"), of("Boat", "Fee", "Berth", "Wood"));
    expect(r.changes.map((c) => [c.kind, c.oldCells, c.cells])).toEqual([["removed", "C:C", "C:C"], ["added", null, "D:D"]]);
    expect(r.moved).toMatchObject([{ axis: "columns", from: 3, count: 1, to: null }, { axis: "columns", from: 4, to: 3 }]);
  });

  it("gives a list that moved up beside a longer one its own rows, the same there and back", async () => {
    const of = (berths: readonly number[]): Uint8Array => book({ Hires: [["Boat", "Fee", null, "Berth", "Rate"], ...[21, 24, 27, 30, 33, 36].map((fee, k) => [`Gig ${fee}`, fee, null, ...(berths[k] === undefined ? [] : [`Pier ${berths[k]}`, berths[k] ?? 0])])] });
    const [long, short] = [of([8, 12, 7, 6]), of([8, 7, 6])];
    const area = async (a: Uint8Array, b: Uint8Array): Promise<unknown[]> => (await compared(a, b)).changes.filter((c) => c.kind === "moved").map((c) => [c.oldCells, c.cells]);
    expect([await area(long, short), await area(short, long)]).toEqual([[["D4:E5", "D3:E4"]], [["D3:E4", "D4:E5"]]]);
  });

  it("tells a heading row that is gone as gone, though the row over it was typed over", async () => {
    const of = (hasHead: boolean, first: string | number): Uint8Array =>
      book({ Tests: [["All tests"], [], [first, { f: hasHead ? "COUNTA(C6:C8)" : "COUNTA(C5:C7)", v: 3 }], [], ...(hasHead ? [["Sheet", "Result", "What it tries"]] : []), [1, { f: "Rates!B1", v: 1 }, "Tries a rate"], [null, { f: "Rates!B2", v: 2 }, "Tries a day"], [null, { f: "Rates!B3", v: 3 }, "Tries a sum"]], Rates: [["a", 1], ["b", 2], ["c", 3]] });
    const r = await compared(of(true, "Result"), of(false, 711));
    expect(r.changes.map((c) => [c.kind, c.oldCells])).toEqual([["text", "A3"], ["removed", "5:5"]]);
  });

  it("tells the last row that is gone and the one put in before it as these two, however wide the list", async () => {
    const wide = (names: readonly string[]): Uint8Array => book({ Hires: [Array.from({ length: 12 }, (_, c) => `Head ${c}`), ...names.map((name) => [name, ...Array.from({ length: 11 }, (_, c) => (name.charCodeAt(0) * (c + 3)) % 97)])] });
    const r = await compared(wide(["Gull", "Heron", "Plover", "Tern"]), wide(["Gull", "Heron", "Smew", "Plover"]));
    expect(r.changes.map((c) => [c.kind, c.oldCells, c.cells])).toEqual([["added", null, "4:4"], ["removed", "5:5", "5:5"]]);
    expect(r.moved).toMatchObject([{ from: 4, count: 1, to: 5 }, { from: 5, count: 1, to: null }, { from: 6 }]);
  });
});

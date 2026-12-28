// Two lists beside each other on the same rows, of which one is sorted or gets a row while the other stands still.
import { expect, test } from "vitest";
import { change, compare, join, read, type BookJoined, type JoinOptions } from "../index.ts";
import { book, type Given } from "../testing/book.ts";

type Row = readonly [name: string, fee: number, hours: number];
const GIGS: readonly Row[] = [["Gig 1", 30, 2], ["Gig 2", 24, 3], ["Gig 3", 27, 1], ["Gig 4", 21, 4], ["Gig 5", 29, 5]];
const PIERS: readonly Row[] = [["Pier 1", 8, 1], ["Pier 2", 9, 2], ["Pier 3", 7, 3], ["Pier 4", 6, 4], ["Pier 5", 11, 5]];
/** Boats in columns A to D and berths in F to I, each row with what it comes to; `word`: one that stands beside both, in K3. */
function harbour(boats: readonly Row[], berths: readonly Row[], word?: string): Uint8Array {
  const side = (r: Row | undefined, row: number, [fee, hours]: readonly [string, string]): Given[] => (r === undefined ? [null, null, null, null] : [...r, { f: `${fee}${row}*${hours}${row}`, v: r[1] * r[2] }]);
  const rows = Array.from({ length: Math.max(boats.length, berths.length) }, (_, k) => [...side(boats[k], k + 2, ["B", "C"]), null, ...side(berths[k], k + 2, ["G", "H"]), ...(word === undefined || k !== 1 ? [] : [null, word])]);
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
  // Gig 1 is the last one now, and no berth went anywhere.
  expect(seen.ok && seen.format === "workbook" && seen.moved).toContainEqual({ sheet: "Harbour", axis: "cells", columns: [1, 4], from: 2, count: 1, to: 6 });
  expect(seen.ok && seen.format === "workbook" && seen.moved.every((m) => m.axis === "cells" && m.columns[1] === 4)).toBe(true);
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

test("a word that one side writes in a blank column does not hide that it sorted one of the lists", async () => {
  const theirs = harbour(byFee, PIERS, "ask Bo");
  for (const [name, fee] of [["Gig 2", 99], ["Pier 3", 50]] as const) {
    const typed = harbour(paid(GIGS, name, fee), paid(PIERS, name, fee));
    for (const r of [await joined(BASE, theirs, typed), await joined(BASE, typed, theirs)]) expect(await compare(harbour(paid(byFee, name, fee), paid(PIERS, name, fee), "ask Bo"), r.file)).toMatchObject({ ok: true, changes: [] });
  }
});

test("a row of the sheet that one side takes out goes from both lists, though the other side sorted one of them", async () => {
  const without = harbour(GIGS.filter((r) => r[0] !== "Gig 3"), PIERS.filter((r) => r[0] !== "Pier 3"));
  const both = harbour(byFee.filter((r) => r[0] !== "Gig 3"), PIERS.filter((r) => r[0] !== "Pier 3"));
  for (const r of [await joined(BASE, without, SORTED), await joined(BASE, SORTED, without)]) {
    expect(await compare(both, r.file)).toMatchObject({ ok: true, changes: [] });
    expect([r.clashes, r.notes]).toEqual([[], []]);
  }
});

test("what one side removes in a list that the other sorted is told by its cells where a figure was typed on it", async () => {
  const without = harbour(GIGS, [...PIERS.slice(0, 2), ...PIERS.slice(3)]);
  const r = await joined(BASE, without, harbour(byFee, paid(PIERS, "Pier 3", 50)));
  expect(r.clashes).toMatchObject([{ cells: "F4:I4", base: expect.stringMatching(/^F4: Pier 3 · G4: 7/u), theirs: null, now: expect.stringMatching(/^F4: Pier 3 · G4: 50/u), stands: "now" }]);
  expect(await inFile(r.file)).toMatchObject({ "Pier 3": [50, 3, 150], "Pier 5": [11, 5, 55], "Gig 4": [21, 4, 84] });
});

test("a comment goes with its row when the other side sorted the list it stands in", async () => {
  const noted = await change(BASE, [{ cell: "Harbour!A2", comment: "Leaks a little" }], { author: "Ann Teal" });
  if (!noted.ok) throw new Error(JSON.stringify(noted));
  // Gig 1 has the highest fee of all.
  for (const r of [await joined(BASE, SORTED, noted.file), await joined(BASE, noted.file, SORTED)])
    expect(await compare(SORTED, r.file)).toMatchObject({ ok: true, changes: [{ line: "note:Harbour!A6", now: "note on A6 by Ann Teal: Leaks a little" }] });
});

test("under the shorter of two lists the rows of both sides stand, and one taken out there stands whole where the other side typed on it", async () => {
  const four = PIERS.slice(0, 4);
  const ferry: Row = ["Ferry", 14, 2];
  const [base, theirs, now] = [four, [...four, ferry], [...four, ["Barge", 9, 3] as Row]].map((berths) => harbour(GIGS, berths)) as [Uint8Array, Uint8Array, Uint8Array];
  const both = await joined(base, theirs, now);
  expect(await inFile(both.file)).toMatchObject({ "Gig 5": [29, 5, 145], Barge: [9, 3, 27], Ferry: [14, 2, 28] });
  expect(both.clashes).toEqual([]);
  const typed = await joined(base, harbour(GIGS, PIERS.slice(0, 3)), harbour(GIGS, paid(four, "Pier 4", 66)));
  expect(await inFile(typed.file)).toMatchObject({ "Pier 4": [66, 4, 264] });
  expect(typed.clashes).toMatchObject([{ cells: "F5:I5", theirs: null, stands: "now" }]);
});

test("a side may take out a row of the sheet and, in one list, another: a berth put under that list still stands over its total", async () => {
  const [gigs, piers] = [GIGS.filter((r) => r[0] !== "Gig 2"), PIERS.filter((r) => r[0] !== "Pier 2")];
  const [theirs, now] = [summed(gigs, piers.filter((r) => r[0] !== "Pier 4"), true), summed(GIGS, [...PIERS, ["Barge", 9, 1]], true)];
  for (const r of [await joined(summed(GIGS, PIERS, true), theirs, now), await joined(summed(GIGS, PIERS, true), now, theirs)])
    expect(await compare(summed(gigs, [...piers.filter((x) => x[0] !== "Pier 4"), ["Barge", 9, 1]], true), r.file)).toMatchObject({ ok: true, changes: [] });
});

test("a boat put in where the other side took one out comes once, however often it is joined", async () => {
  const [theirs, now] = [harbour([...GIGS.slice(0, 3), ["Punt", 5, 6], ...GIGS.slice(3)], PIERS), harbour(GIGS.filter((r) => r[0] !== "Gig 4"), PIERS)];
  const r = await joined(BASE, theirs, now);
  expect(await inFile(r.file)).toMatchObject({ Punt: [5, 6, 30], "Gig 5": [29, 5, 145], "Pier 5": [11, 5, 55] });
  expect((await joined(BASE, theirs, r.file)).changes).toEqual([]);
});

test("a blank column within one list parts no row of it", async () => {
  const list = (rows: readonly (readonly [string, number, string, number])[]): Uint8Array => book([{ name: "Hires", rows: [["Boat", "Fee", null, "Berth", "Paid"], ...rows.map(([a, b, c, d], k) => [a, b, null, c, d, { f: `B${k + 2}-E${k + 2}`, v: b - d }])] }]);
  const rows = GIGS.map(([name, fee], k) => [name, fee, `Pier ${k}`, k] as const);
  const [more, other] = [["Punt", 5, "Pier 8", 1] as const, ["Skiff", 6, "Pier 9", 2] as const];
  const r = await joined(list(rows), list([...rows.toSorted((a, b) => a[1] - b[1]), more]), list([...rows, other]));
  expect(await compare(list([...rows.toSorted((a, b) => a[1] - b[1]), other, more]), r.file)).toMatchObject({ ok: true, changes: [] });
});

/** Two lists, the second with a total under it, and what each comes to on another sheet, as Excel leaves them. */
function summed(boats: readonly Row[], berths: readonly Row[], hasTotal: boolean): Uint8Array {
  const sum = (of: readonly Row[]): number => of.reduce((n, r) => n + r[1], 0);
  const second: Given[][] = [...berths.map((r) => [r[0], r[1]]), ...(hasTotal ? [["Total", { f: `SUM(E2:E${berths.length + 1})`, v: sum(berths) }]] : [])];
  const rows = Array.from({ length: Math.max(boats.length, second.length) }, (_, k): Given[] => [boats[k]?.[0] ?? null, boats[k]?.[1] ?? null, null, ...(second[k] ?? [])]);
  return book([{ name: "Harbour", rows: [["Boat", "Fee", null, "Berth", "Rate"], ...rows] }, { name: "Sums", rows: [[{ f: `SUM(Harbour!B2:B${boats.length + 1})`, v: sum(boats) }], [{ f: `SUM(Harbour!E2:E${berths.length + 1})`, v: sum(berths) }]] }]);
}

test.each([true, false])("sums over two lists count every row, whatever each side did to one of them (a total under it: %s)", async (hasTotal) => {
  const edits: ((rows: readonly Row[], name: string, fee: number) => Row[])[] = [
    (rows) => rows.toSorted((a, b) => a[1] - b[1]),
    (rows) => rows.filter((_, k) => k !== 1),
    (rows) => rows.slice(0, -1),
    (rows, name, fee) => [...rows.slice(0, 2), [name, fee, 1], ...rows.slice(2)],
    (rows, name, fee) => [...rows, [name, fee, 1]],
    (rows) => paid(rows, "Pier 1", 400),
  ];
  const base = summed(GIGS, PIERS, hasTotal);
  for (const its of edits)
    for (const own of edits) {
      const [theirs, now] = [its(PIERS, "Ferry", 1000), own(PIERS, "Barge", 2000)];
      const r = await joined(base, summed(GIGS, theirs, hasTotal), summed(GIGS, now, hasTotal));
      const names = new Set([...PIERS, ...theirs, ...now].map((x) => x[0]));
      const stands = [...names].filter((n) => !PIERS.some((x) => x[0] === n) || [theirs, now].every((of) => of.some((x) => x[0] === n)));
      const fee = (n: string): number => [...theirs, ...now].filter((x) => x[0] === n).reduce((most, x) => Math.max(most, x[1]), 0);
      const all = await read(r.file);
      if (!all.ok || all.format !== "workbook") throw new Error("not read");
      const value = (line: string): unknown => all.cells.find((c) => `${c.sheet}!${c.cell}` === line)?.value;
      const total = stands.reduce((n, x) => n + fee(x), 0);
      expect([value("Sums!A1"), value("Sums!A2")]).toEqual([131, total]);
      if (hasTotal) expect(value(`Harbour!E${stands.length + 2}`)).toBe(total);
    }
});

test("what stands over a list goes with the rows that either side puts into it or takes out of it", async () => {
  const over = (berths: readonly Row[], fee = 30): Uint8Array => {
    const last = berths.length + 1;
    const rows = Array.from({ length: Math.max(5, berths.length) }, (_, k): Given[] => [GIGS[k]?.[0] ?? null, k === 0 ? fee : (GIGS[k]?.[1] ?? null), null, berths[k]?.[0] ?? null, berths[k]?.[1] ?? null]);
    const rules = `<conditionalFormatting sqref="E2:E${last}"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>100</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" sqref="E2:E${last}"><formula1>0</formula1><formula2>99</formula2></dataValidation></dataValidations>`;
    const sum = berths.reduce((n, r) => n + r[1], 0);
    return book([{ name: "Harbour", rows: [["Boat", "Fee", null, "Berth", "Rate"], ...rows], after: rules, table: { name: "Berths", ref: `D1:E${last}`, columns: ["Berth", "Rate"] } }, { name: "Sums", rows: [[{ f: "SUM(Rates)", v: sum }]] }], `<definedName name="Rates">Harbour!$E$2:$E$${last}</definedName>`);
  };
  const [more, fewer] = [[...PIERS.slice(0, 2), ["Barge", 14, 1] as Row, ...PIERS.slice(2)], PIERS.filter((r) => r[0] !== "Pier 2")];
  for (const its of [more, fewer])
    for (const [theirs, now] of [[over(its), over(PIERS, 77)], [over(PIERS, 77), over(its)]] as const)
      expect(await compare(over(its, 77), (await joined(over(PIERS), theirs, now)).file)).toMatchObject({ ok: true, changes: [] });
});

test("a list with a blank column in it stays whole beside another list", async () => {
  const words = ["oak", "tar", "tin", "elm", "ash"];
  const marked = (boats: readonly (readonly [string, number, string])[]): Uint8Array => book([{ name: "Harbour", rows: [["Boat", "Fee", null, "Wood", null, "Berth", "Rate"], ...PIERS.map(([name, rate], k) => [boats[k]?.[0] ?? null, boats[k]?.[1] ?? null, null, boats[k]?.[2] ?? null, null, name, rate])] }]);
  const boats = GIGS.map((r, k) => [r[0], r[1], words[k] ?? ""] as const);
  const typed = boats.map((r) => (r[0] === "Gig 2" ? (["Gig 2", 99, r[2]] as const) : r));
  const fewer = boats.filter((r) => r[0] !== "Gig 2");
  for (const [theirs, now] of [[fewer, typed], [typed, fewer]] as const) {
    const r = await joined(marked(boats), marked(theirs), marked(now));
    // The row that was typed on stands whole.
    expect(await compare(marked(typed), r.file)).toMatchObject({ ok: true, changes: [] });
    expect(r.clashes).toHaveLength(1);
  }
});

test("running sums and balances go on row by row whatever each side did, and a formula nobody touched keeps its text", async () => {
  const running = (rates: readonly number[]): Uint8Array => {
    let sum = 0;
    const rows = rates.map((rate, k): Given[] => { sum += rate; return [`Pier ${rate}`, rate, { f: `SUM(E$2:E${k + 2})`, v: sum }, { f: `N(G${k + 1})+E${k + 2}`, v: sum }]; });
    return book([{ name: "Harbour", rows: [["Boat", "Fee", null, "Berth", "Rate", "So far", "Balance"], ...Array.from({ length: Math.max(5, rates.length) }, (_, k): Given[] => [GIGS[k]?.[0] ?? null, GIGS[k]?.[1] ?? null, null, ...(rows[k] ?? [])])] }, { name: "Sums", rows: [[{ f: "Harbour!E3", v: rates[1] ?? 0 }]] }]);
  };
  const [base, sorted, more] = [[8, 12, 7, 6], [6, 7, 8, 12], [8, 12, 50, 7, 6]];
  // The berth put in stays where it stands while the others are sorted, and goes after the one it stood under where they were.
  for (const [theirs, now, both] of [[sorted, more, [6, 7, 50, 8, 12]], [more, sorted, [6, 7, 8, 12, 50]]] as const)
    expect(await compare(running(both), (await joined(running(base), running(theirs), running(now))).file)).toMatchObject({ ok: true, changes: [] });
});

test("where both sides sorted the list, each its own way, its balance goes on in the order that stands", async () => {
  // The first of a balance reads its own row alone.
  const balance = (berths: readonly Row[]): Uint8Array => {
    let sum = 0;
    return book([{ name: "Harbour", rows: [["Boat", "Fee", null, "Berth", "Rate", "Balance"], ...berths.map(([name, rate], k): Given[] => { sum += rate; return [GIGS[k]?.[0] ?? null, GIGS[k]?.[1] ?? null, null, name, rate, { f: k === 0 ? "E2" : `F${k + 1}+E${k + 2}`, v: sum }]; })] }]);
  };
  const [byRate, byName] = [PIERS.toSorted((a, b) => a[1] - b[1]), PIERS.toReversed()];
  const r = await joined(balance(PIERS), balance(byName), balance(byRate));
  expect(await compare(balance(byRate), r.file)).toMatchObject({ ok: true, changes: [] });
  expect(r.clashes.some((c) => c.stands === "now")).toBe(true);
});

test("a balance beside a row of the sheet that holds nothing for it is worked out again", async () => {
  const sheet = (boats: readonly (string | null)[], berths: readonly (number | null)[]): Uint8Array => {
    let sum = 0;
    return book([{ name: "Harbour", rows: [["Boat", null, "Rate", "Balance"], ...Array.from({ length: Math.max(boats.length, berths.length) }, (_, k): Given[] => {
      const rate = berths[k] ?? null;
      if (rate === null) { sum = 0; return [boats[k] ?? null]; }
      sum += rate;
      return [boats[k] ?? null, null, rate, { f: `N(D${k + 1})+C${k + 2}`, v: sum }];
    })] }]);
  };
  const boats = ["Gig 1", "Gig 2", "Gig 3", "Gig 4", "Gig 5"];
  const r = await joined(sheet(boats, [8, 9, 7, 6, 11]), sheet([...boats.slice(0, 3), "Punt", ...boats.slice(3)], [8, 9, 7, null, 6, 11]), sheet(["Gig 1", ...boats.slice(2)], [8, 9, 7, 6, 11]));
  const all = await read(r.file);
  if (!all.ok || all.format !== "workbook") throw new Error("not read");
  expect(all.cells.filter((c) => /^D[2-9]/u.test(c.cell)).map((c) => c.value)).toEqual([8, 17, 24, 6, 17]);
});

test("a column taken out of one of two lists and a row put into it come together, with every other row whole", async () => {
  type Hire = readonly [boat: string, hours: number, fee: number];
  const HIRES: readonly Hire[] = [["Gull", 3, 27], ["Heron", 5, 19], ["Plover", 2, 33], ["Tern", 8, 21]];
  const sheet = (hires: readonly Hire[], out: number | null, rate = 200): Uint8Array =>
    book([{ name: "Harbour", rows: [["Boat", "Hours", "Fee"], ...hires].map((r, k): Given[] => [...r.filter((_, c) => c !== out), null, ...(k === 0 ? ["Berth", "Rate"] : k < 4 ? [`Pier ${k}`, k === 1 ? rate : k * 10] : [])]) }]);
  const more = [HIRES[0], ["Smew", 6, 44], ...HIRES.slice(1)] as readonly Hire[];
  for (const out of [0, 1, 2])
    for (const rate of [200, 350]) {
      const r = await joined(sheet(HIRES, null), sheet(more, out), sheet(HIRES, null, rate));
      expect(await compare(sheet(more, out, rate), r.file)).toMatchObject({ ok: true, changes: [] });
      expect(r.notes).toEqual([]);
    }
});

test("a row that goes from the end of both lists while one gets another moves the rows of that one, and none comes back", async () => {
  const [base, theirs] = [harbour(GIGS, PIERS), harbour(GIGS.slice(0, 4), [...PIERS.slice(0, 3), ["Barge", 14, 2], PIERS[3] as Row])];
  const seen = await compare(base, theirs);
  expect(seen.ok && seen.changes.flatMap((c) => (c.kind === "moved" ? [c.now] : []))).toEqual(["cells F6:I6"]);
  const r = await joined(base, theirs, harbour([...GIGS.slice(0, 3), GIGS[4] as Row], [...PIERS.slice(0, 3), PIERS[4] as Row]));
  expect(Object.keys(await inFile(r.file)).sort()).toEqual(["Barge", "Gig 1", "Gig 2", "Gig 3", "Pier 1", "Pier 2", "Pier 3"]);
});

test("a row put into one of two lists is one change, and comes as one", async () => {
  const more = harbour([...GIGS.slice(0, 2), ["Punt", 5, 6], ...GIGS.slice(2)], PIERS);
  const seen = await compare(BASE, more);
  if (!seen.ok || seen.format !== "workbook") throw new Error("not compared");
  expect(seen.changes.map((c) => [c.kind, c.cells, c.now])).toEqual([["added", "A4:D4", "A4: Punt · B4: 5 · C4: 6 · D4: =B4*C4 → 30"], ["moved", "A5:D7", "cells A5:D7"]]);
  const r = await joined(BASE, more, BASE, { only: seen.changes.slice(0, 1).map((c) => c.id) });
  expect(await compare(more, r.file)).toMatchObject({ ok: true, changes: [] });
});

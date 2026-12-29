// What a change of a workbook must never do again: each of these gave a person a wrong file, or refused what they may do.
import { expect, test } from "vitest";
import { change, read, type BookChanged, type BookEdit } from "../index.ts";
import { book, type Given, type SheetGiven } from "../testing/book.ts";

async function changed(file: Uint8Array, edits: readonly BookEdit[]): Promise<BookChanged> {
  const r = await change(file, edits, { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
/** Every formula with its value, and every value, by sheet and address. */
async function cellsOf(file: Uint8Array): Promise<Record<string, unknown>> {
  const r = await read(file);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return Object.fromEntries(r.cells.map((c) => [`${c.sheet}!${c.cell}`, c.formula == null ? c.value : [c.formula, c.value]]));
}

test("a row put in leaves every other row the cells it counted, those of another list among them", async () => {
  const both = (k: number, v: number): Given[] => [{ f: `B${k - 5}+B${k}`, v }, { f: `C${k - 5}+C${k}`, v: v * 10 }];
  const rows = [
    ["Owed", "Dues", "Hire"], ["Tern", 100, 1000], ["Heron", 200, 2000], ["Teal", 300, 3000], [],
    ["Since", "Dues", "Hire", "Dues in all", "Hire in all"], ["Tern", 1, 10, ...both(7, 101)], ["Heron", 2, 20, ...both(8, 202)], ["Teal", 3, 30, ...both(9, 303)],
  ];
  const r = await changed(book([{ name: "Berths", rows }]), [{ after: "Berths!7:7", rows: [["Wren", 50, 500]] }]);
  expect(await cellsOf(r.file)).toMatchObject({
    "Berths!D7": ["=B2+B7", 101], "Berths!E7": ["=C2+C7", 1010], "Berths!D8": ["=B2+B8", 150], "Berths!E8": ["=C2+C8", 1500],
    "Berths!D9": ["=B3+B9", 202], "Berths!E9": ["=C3+C9", 2020], "Berths!D10": ["=B4+B10", 303], "Berths!E10": ["=C4+C10", 3030],
  });
  expect([r.notes, r.changes.map((c) => c.cells)]).toEqual([[], ["8:8"]]);
});

test("a running total under a row put in stays as it was, and a note names it with the formula that goes on from there", async () => {
  const rows = [["Load", "Hods", "So far"], ["a", 30, { f: "B2", v: 30 }], ["b", 12, { f: "C2+B3", v: 42 }], ["c", 45, { f: "C3+B4", v: 87 }], ["d", 8, { f: "C4+B5", v: 95 }]];
  const r = await changed(book([{ name: "Osiers", rows }]), [{ after: "Osiers!3:3", rows: [["late", 5]] }]);
  expect(await cellsOf(r.file)).toMatchObject({ "Osiers!C4": ["=C3+B4", 47], "Osiers!C5": ["=C3+B5", 87], "Osiers!C6": ["=C5+B6", 95] });
  expect(r.notes).toMatchObject([{ code: "reads_past", line: "Osiers!5:5", said: expect.stringContaining("=C4+B5") }]);
});

test("a share of a total that moved down is a share of that total in every row, and on another sheet", async () => {
  const shares = (n: number): Given[] => [null, null, { f: `B${n}/$B$5`, v: 0 }];
  const file = book([
    { name: "Fees", rows: [["Client", "Net", "Share"], ["Quay", 10, { f: "B2/$B$5", v: 10 / 60 }], ["Weir", 20, { f: "B3/$B$5", v: 20 / 60 }], ["Lock", 30, { f: "B4/$B$5", v: 0.5 }], ["Total", { f: "SUM(B2:B4)", v: 60 }, { f: "B5/$B$5", v: 1 }], shares(6)] },
    { name: "Sum", rows: [["All", { f: "Fees!$B$5", v: 60 }]] },
  ]);
  for (const before of [3, 4, 5]) {
    const cells = await cellsOf((await changed(file, [{ into: "Fees", text: `insert 1 row before ${before}` }])).file);
    expect([before, [2, 3, 4, 5, 6, 7].map((n) => (cells[`Fees!C${n}`] as unknown[])[0])]).toEqual([before, [2, 3, 4, 5, 6, 7].map((n) => `=B${n}/$B$6`)]);
    expect(cells).toMatchObject({ "Fees!C6": ["=B6/$B$6", 1], "Sum!B1": ["=Fees!$B$6", 60] });
  }
});

test("a row of words written whole takes other words in one cell or in two, below new rows too", async () => {
  const file = book([{ name: "Crew", rows: [["Boat", "Skipper", "Berth"], ["Gig", "Ada", "Quay"], ["Punt", "Bea", "Slip"], ["Yawl", "Cy", "Pier"]] }]);
  const one: BookEdit = { line: "Crew!3:3", text: "3 | Punt | Bea Lowe | Slip" };
  expect(await cellsOf((await changed(file, [one])).file)).toMatchObject({ "Crew!A3": "Punt", "Crew!B3": "Bea Lowe", "Crew!C3": "Slip" });
  expect(await cellsOf((await changed(file, [{ rows: [["Skiff", "Dee", "Quay"]], after: "Crew!2:2" }, one])).file)).toMatchObject({ "Crew!B3": "Dee", "Crew!B4": "Bea Lowe" });
  expect(await cellsOf((await changed(file, [{ line: "Crew!3:3", text: "3 | Punt | Bea Lowe | Pier" }])).file)).toMatchObject({ "Crew!B3": "Bea Lowe", "Crew!C3": "Pier" });
});

test("a list with a figure beside its headings takes a new row", async () => {
  const r = await changed(book([{ name: "Hires", rows: [["Boat", "Fee", null, 5], ["Gig 1", 27], ["Gig 4", 30], ["Punt", 3]] }]), [{ rows: [{ Boat: "Tarn", Fee: 1 }], into: "Hires" }]);
  expect(await cellsOf(r.file)).toMatchObject({ "Hires!D1": 5, "Hires!A5": "Tarn", "Hires!B5": 1 });
});

test("a row put among rows that have no formula has none", async () => {
  const file = book([{ name: "Fees", rows: [["Boat", "Year", "Fee", "More than before"], ["Gig", 2026, 100], ["Punt", 2026, 300], ["Gig", 2027, 130, { f: "C4-C2", v: 30 }], ["Punt", 2027, 370, { f: "C5-C3", v: 70 }]] }]);
  const cells = await cellsOf((await changed(file, [{ after: "Fees!2:2", rows: [["Skiff", 2026, 200]] }])).file);
  expect(cells).toMatchObject({ "Fees!A3": "Skiff", "Fees!D5": ["=C5-C2", 30], "Fees!D6": ["=C6-C4", 70] });
  expect(cells["Fees!D3"]).toBeUndefined();
});

test("a list that a formula makes has all its cells after a change, as many as it needs", async () => {
  const boats: SheetGiven = { name: "Fees", rows: [["Boat", "Fee"], ["Gig", 120], ["Punt", 340], ["Skiff", 215], ["Dory", 95]] };
  const made = await changed(book([boats]), [{ cell: "Fees!F1", formula: '=FILTER(A2:A5,B2:B5>200,"none")' }]);
  const list = async (file: Uint8Array): Promise<unknown[]> => ["F1", "F2", "F3"].map(((cells) => (at: string) => [cells[`Fees!${at}`]].flat().at(-1))(await cellsOf(file)));
  expect(await list(made.file)).toEqual(["Punt", "Skiff", undefined]);
  expect(await list((await changed(made.file, [{ cell: "Fees!B5", value: 400 }])).file)).toEqual(["Punt", "Skiff", "Dory"]);
  expect(await list((await changed(made.file, [{ cells: "Fees!B3:B4", values: [[1], [2]] }])).file)).toEqual(["none", undefined, undefined]);
});

test("a SUMIF that names only the first cell of what it adds follows every cell it adds", async () => {
  const rows = Array.from({ length: 6 }, (_, k): Given[] => [k % 2 === 0 ? "gig" : "punt", k + 1]);
  const file = book([{ name: "Fees", rows: [...rows, ["Gigs", { f: 'SUMIF(A1:A6,"gig",B1)', v: 9 }], ["Punts", { f: 'AVERAGEIF(A:A,"punt",B1:B2)', v: 4 }]] }]);
  const cells = await cellsOf((await changed(file, [{ cell: "Fees!B5", value: 50 }, { cell: "Fees!B6", value: 60 }])).file);
  expect(cells).toMatchObject({ "Fees!B7": ['=SUMIF(A1:A6,"gig",B1)', 54], "Fees!B8": ['=AVERAGEIF(A:A,"punt",B1:B2)', 22] });
});

// A workbook held open: what a call makes of it goes on from what the calls before it made, and is what a call that
// never saw the file before gives, to the byte.
import { expect, test, vi } from "vitest";
import type { BookChanged, BookEdit } from "../index.ts";
import { BOLD, book, DAY, MONEY, type Given } from "../testing/book.ts";

const O = { author: "Ida Moss", now: new Date("2026-12-21T09:00:00Z") };

/** A list of 1,500 berths over several pieces of rows, with a total, and formulas that read it in every kind of way. */
function berths(): Uint8Array {
  const rows: Given[][] = [["Berth", "Let on", "Metres", "Rate", "Due"].map((v) => ({ v, s: BOLD }))];
  for (let k = 2; k <= 1501; k++) rows.push([`Berth ${k % 97}`, { v: 46_000 + (k % 300), s: DAY }, 4 + (k % 9), { v: 12.5, s: MONEY }, { f: `C${k}*D${k}`, v: (4 + (k % 9)) * 12.5, s: MONEY }]);
  const sum = rows.slice(1).reduce((n, r) => n + (r[2] as number) * 12.5, 0);
  rows.push([{ v: "Total", s: BOLD }, null, null, null, { f: "SUBTOTAL(9,E2:E1501)", v: sum }]);
  const reads: Given[][] = [
    ["Of berth 5", { f: 'SUMIF(Berths!A2:A1501,"Berth 5",Berths!E2)', v: 0 }],
    ["Third", { f: 'INDIRECT("Berths!C4")', v: 8 }],
    ["All", { f: "SUBTOTAL(9,Berths!E2:E1502)", v: sum }],
    ["Longest", { f: "MAX(Berths!C:C)", v: 12 }],
    ["Named", { f: "Metres+0", v: 0 }],
  ];
  return book([{ name: "Berths", rows }, { name: "Sums", rows: reads }, { name: "Notes", rows: [] }], "<definedName name=\"Metres\">SUM(Berths!$C$2:$C$1501)</definedName>");
}

type Calls = typeof import("../index.ts");
async function changed(calls: Calls, file: Uint8Array, edits: readonly BookEdit[]): Promise<BookChanged> {
  const r = await calls.change(file, edits, O);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}

const STEPS: readonly (readonly BookEdit[])[] = [
  [{ cell: "Berths!C700", value: 31 }],
  // The same cell, a text over a number in a column of numbers, and a new text.
  [{ cell: "Berths!C700", value: "under repair" }, { cell: "Berths!A3", value: "Berth 5" }],
  [{ cell: "Berths!C700", value: 6 }],
  // A heading that is none any more, and the total's label.
  [{ cell: "Berths!C1", value: 2026 }, { cell: "Berths!A1502", value: "In all" }],
  [{ into: "Berths!A1:E1501", rows: [["Berth 5", 46_100, 7, 20]] }],
  [{ cell: "Berths!E900", formula: "=C900*D900*2" }, { cell: "Notes!B2", value: "Nobody wrote here before." }],
  [{ cell: "Sums!B1", formula: "=SUM(Berths!C2:C700)" }],
];

test("a workbook changed again and again while it is open gives what each change of its bytes gives by itself", async () => {
  const held = await import("../index.ts");
  let file = berths();
  for (const edits of STEPS) {
    const answer = await changed(held, file, edits);
    vi.resetModules();
    const alone = await changed(await import("../index.ts"), file, edits);
    expect([answer.changes, answer.moved, answer.notes]).toEqual([alone.changes, alone.moved, alone.notes]);
    expect(Buffer.compare(answer.file, alone.file)).toBe(0);
    file = answer.file;
  }
  const [a, b] = [await held.read(file), await (await import("../index.ts")).read(file)];
  expect(a).toEqual(b);
});

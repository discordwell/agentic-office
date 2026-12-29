// What `join` brings of a workbook beside its rows, what it takes back, and what it does where both sides touched one thing.
import { expect, test } from "vitest";
import { change, compare, join, type BookEdit, type BookJoined } from "../index.ts";
import { book, partsOf, type SheetGiven } from "../testing/book.ts";

const HIRES: SheetGiven = { name: "Hires", rows: [["Boat", "Hours", "Fee"], ["Gig 1", 3, 24], ["Gig 2", 2, 27], ["Gig 3", 4, 30], ["All", null, { f: "SUM(C2:C4)", v: 81 }]] };
const DUES: SheetGiven = { name: "Dues", rows: [["Rate", 5], ["Due", { f: "Hires!C5*Rate", v: 405 }]] };
const BERTHS: SheetGiven = { name: "Berths", rows: [["Berth", "Metres"], ["B1", 8], ["B2", 9]] };
const NAMES = '<definedName name="Rate">Dues!$B$1</definedName>';
const PLAIN = book([HIRES, DUES, BERTHS], NAMES);
const saved = async (edits: readonly BookEdit[], file = PLAIN): Promise<Uint8Array> => {
  const r = await change(file, edits, { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") });
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r.file;
};
const joined = async (base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more = {}): Promise<BookJoined> => {
  const r = await join({ base, theirs, now }, { author: "Ann Teal", ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
};
const between = async (a: Uint8Array, b: Uint8Array): Promise<string[]> => {
  const r = await compare(a, b);
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r.changes.map((c) => `${c.line}: ${c.was} ⇒ ${c.now}`);
};
const hires = (part: "cells" | "looks" | "rules" | "charts", text: string): BookEdit => ({ into: "Hires", part, text });
const other = (more: Partial<SheetGiven>): Uint8Array => book([{ ...HIRES, ...more }, DUES, BERTHS], NAMES);

test("each kind of thing that one side put on a sheet comes over, and goes again where it is taken back", async () => {
  const kinds: Readonly<Record<string, Promise<Uint8Array> | Uint8Array>> = {
    "a look, widths and heights": saved([hires("looks", "A1:C1: bold · fill FFEE99"), hires("looks", "widths: A 24 · C 6"), hires("looks", "heights: 1 30"), hires("looks", "H:H: italic")]),
    "a hidden column": other({ before: '<cols><col min="2" max="2" width="9" hidden="1" customWidth="1"/></cols>' }),
    "a frozen row": other({ before: '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' }),
    "pages and a print area": saved([{ line: "Hires", text: "1. Hires · opens here · prints row 1 atop each page · A4 · one page wide · prints only A1:C5" }]),
    "merged cells and a filter": saved([hires("looks", "A8:C8: merged"), hires("looks", "A1:C4: filter")]),
    "a colour rule and a list of choices": saved([hires("rules", "conditional C2:C4: red when value > 25"), hires("rules", "validation B2:B4: takes one of: 2, 3, 4")]),
    "a comment and a link": saved([{ cell: "Hires!A3", comment: "Leaks a little" }, hires("cells", "link on A4: https://boats.example/3")]),
    "a chart": saved([hires("charts", 'chart: column "Fees" · at G2:M16 · categories A2:A4 · series C2:C4 named C1')]),
    "a table": book([HIRES, DUES, { ...BERTHS, table: { name: "Quay", ref: "A1:B3", columns: ["Berth", "Metres"] } }], NAMES),
    "a name": book([HIRES, DUES, BERTHS], `${NAMES}<definedName name="Fees">Hires!$C$2:$C$4</definedName>`),
    "a hidden sheet": book([HIRES, DUES, { ...BERTHS, state: "hidden" }], NAMES),
  };
  for (const [kind, made] of Object.entries(kinds)) {
    const theirs = await made;
    const there = await joined(PLAIN, theirs, PLAIN);
    const back = await joined(theirs, PLAIN, theirs);
    expect([kind, (await between(PLAIN, theirs)).length > 0, await between(theirs, there.file), there.clashes, there.notes, await between(PLAIN, back.file)]).toEqual([kind, true, [], [], [], []]);
  }
});

test("both sides' looks of one cell stand together, and the same property of it is a clash that `prefer` settles", async () => {
  const [theirs, now] = [await saved([hires("looks", "A1:B1: italic · fill FFEE99")]), await saved([hires("looks", "A1:B1: bold · fill CCEEFF")])];
  const mine = await joined(PLAIN, theirs, now);
  expect(mine.clashes).toMatchObject([{ part: "looks", cells: "A1:B1", stands: "now" }]);
  expect(await between(now, mine.file)).toEqual([expect.stringMatching(/bold · italic · fill CCEEFF$/u)]);
  expect(await between(now, (await joined(PLAIN, theirs, now, { prefer: "theirs" })).file)).toEqual([expect.stringMatching(/bold · italic · fill FFEE99$/u)]);
});

test("two comments on one cell are a clash with the words of both, and a row somebody wrote one on is not taken out without a word", async () => {
  const [leaks, sold] = [await saved([{ cell: "Hires!A3", comment: "Leaks a little" }]), await saved([{ cell: "Hires!A3", comment: "Sold in May" }])];
  const r = await joined(PLAIN, leaks, sold);
  expect(r.clashes).toMatchObject([{ line: "note:Hires!A3", base: null, theirs: expect.stringContaining("Leaks a little"), now: expect.stringContaining("Sold in May"), stands: "now" }]);
  expect(r.file).toBe(sold);
  const gone = await joined(PLAIN, await saved([{ remove: "Hires!3:3" }]), leaks);
  expect(gone.clashes).toMatchObject([{ sheet: "Hires", cells: "3:3", stands: "now" }]);
  expect(gone.file).toBe(leaks);
});

test("one of several rules is taken back by its id, and the others stand as they stood", async () => {
  const one = await saved([hires("rules", "conditional C2:C4: red when value > 25")]);
  const both = await saved([hires("rules", "conditional A2:A4: bold when duplicate")], one);
  const seen = await compare(both, PLAIN);
  const id = seen.ok ? seen.changes.find((c) => c.line === "rules:Hires!A2:A4")?.id ?? "" : "";
  expect(await between(one, (await joined(both, PLAIN, both, { only: [id] })).file)).toEqual([]);
});

test("a sheet that one side took out and the other changed is a clash, and a formula that reads a sheet taken out says #REF!", async () => {
  const less = book([HIRES, DUES], NAMES);
  const r = await joined(PLAIN, await saved([{ cell: "Berths!B2", value: 7 }]), less);
  expect(r.clashes).toMatchObject([{ sheet: "Berths", now: null, stands: "theirs" }]);
  expect(await between(less, r.file)).toEqual([expect.stringMatching(/^Berths: null ⇒ Berths/u)]);
  const reads = await saved([{ cell: "Dues!B4", formula: "Berths!B2*2" }]);
  expect(await between(reads, (await joined(PLAIN, less, reads)).file)).toEqual([expect.stringMatching(/^Berths: Berths ⇒ null/u), expect.stringMatching(/^Dues!B4: .* → 16 ⇒ .*=#REF!\*2/u)]);
});

test("cells are not merged over what the other side typed there, whichever side did which, and the join says so", async () => {
  const [merged, typed] = [await saved([hires("looks", "A7:C7: merged")]), await saved([{ cell: "Hires!B7", value: 7 }])];
  for (const [theirs, now] of [[merged, typed], [typed, merged]] as const) {
    const r = await joined(PLAIN, theirs, now);
    expect(r.notes).toMatchObject([{ code: "not_brought" }]);
    expect(r.file).toBe(now);
  }
});

test("a table renamed on one side has its new name in every formula, with what the other side typed", async () => {
  const quay = (name: string, metres = 9): Uint8Array =>
    book([{ ...BERTHS, rows: [["Berth", "Metres"], ["B1", 8], ["B2", metres]], table: { name, ref: "A1:B3", columns: ["Berth", "Metres"] } }, { name: "Sum", rows: [["All", { f: `SUM(${name}[Metres])`, v: 8 + metres }]] }]);
  const [base, renamed, typed] = [quay("Quay"), quay("Wharf"), quay("Quay", 11)];
  for (const [theirs, now] of [[renamed, typed], [typed, renamed]] as const) {
    const parts = [...partsOf((await joined(base, theirs, now)).file).values()].join("");
    expect([parts.includes("SUM(Wharf[Metres])"), parts.includes("Quay"), parts.includes("<v>19</v>")]).toEqual([true, false, true]);
  }
});

test("only the parts that a join changes are written, and a join that brings nothing gives the file itself", async () => {
  const base = await saved([hires("charts", 'chart: column "Fees" · at G2:M16 · categories A2:A4 · series C2:C4 named C1'), { cell: "Hires!A3", comment: "Leaks a little" }]);
  const r = await joined(base, await saved([hires("looks", "widths: A 24")], base), base);
  const was = partsOf(base);
  expect([...partsOf(r.file)].filter(([name, bytes]) => was.get(name) !== bytes).map(([name]) => name)).toEqual(["/xl/worksheets/sheet1.xml"]);
  expect((await joined(PLAIN, PLAIN, base)).file).toBe(base);
});

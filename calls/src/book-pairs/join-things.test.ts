// What `join` brings of a sheet beside its cells, what it takes back, and what it does where both sides touched one thing.
import { expect, it, test } from "vitest";
import { change, compare, join, read, type BookEdit, type BookJoined } from "../index.ts";
import { book, BOLD, DAY, partsOf, type SheetGiven } from "../testing/book.ts";

const HIRES: SheetGiven = {
  name: "Hires",
  rows: [
    ["Boat", "Day", "Hours", "Fee", "Total"],
    ["Gig 1", { v: 46_480, s: DAY }, 3, 24, { f: "C2*D2", v: 72 }],
    ["Gig 2", { v: 46_481, s: DAY }, 2, 27, { f: "C3*D3", v: 54 }],
    ["Gig 3", { v: 46_482, s: DAY }, 4, 30, { f: "C4*D4", v: 120 }],
    ["Gig 4", { v: 46_483, s: DAY }, 3, 21, { f: "C5*D5", v: 63 }],
    [{ v: "All", s: BOLD }, null, null, null, { f: "SUM(E2:E5)", v: 309 }],
  ],
};
const DUES: SheetGiven = { name: "Dues", rows: [["Rate", 5], ["Due", { f: "Hires!E6*Rate", v: 1545 }]] };
const BERTHS: SheetGiven = { name: "Berths", rows: [["Berth", "Metres"], ["B1", 8], ["B2", 9]] };
const NAMES = '<definedName name="Rate">Dues!$B$1</definedName>';
const PLAIN = book([HIRES, DUES, BERTHS], NAMES);
const BY = { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") };
const saved = async (edits: readonly BookEdit[], file = PLAIN): Promise<Uint8Array> => {
  const r = await change(file, edits, BY);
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
const hires = (part: "looks" | "rules" | "charts", text: string): BookEdit => ({ into: "Hires", part, text });
const other = (more: Partial<SheetGiven>): Uint8Array => book([{ ...HIRES, ...more }, DUES, BERTHS], NAMES);

const KINDS: Readonly<Record<string, () => Promise<Uint8Array> | Uint8Array>> = {
  "a look": () => saved([hires("looks", "A1:E1: bold · fill FFEE99")]),
  "widths and heights": () => saved([hires("looks", "widths: A 24 · C 6"), hires("looks", "heights: 1 30")]),
  "a hidden column": () => other({ before: '<cols><col min="2" max="2" width="9" hidden="1" customWidth="1"/></cols>' }),
  "a frozen row": () => other({ before: '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' }),
  "a page that lies": () => other({ after: '<pageSetup orientation="landscape"/>' }),
  "the look of whole columns": () => saved([hires("looks", "H:H: italic"), hires("looks", "C:C: fill DDEEFF")]),
  "pages, titles and a print area": () => saved([{ line: "Hires", text: '1. Hires · opens here · prints row 1 atop each page · A4 · one page wide · margins 0.5 in · prints only A1:E6 · footer "&CPage &P"' }]),
  "merged cells": () => saved([hires("looks", "A8:C8: merged")]),
  "a filter": () => saved([hires("looks", "A1:E5: filter")]),
  "a colour rule": () => saved([hires("rules", "conditional D2:D5: red when value > 25")]),
  "a rule that reads another sheet": () => other({ after: '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="1" id="{0A0A0A0A-0000-4000-8000-000000000001}"><xm:f>$D2&gt;Dues!$B$1</xm:f><x14:dxf><font><b/></font></x14:dxf></x14:cfRule><xm:sqref>D2:D5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>' }),
  "a list of choices": () => saved([hires("rules", "validation C2:C5: takes one of: 1, 2, 3")]),
  "a comment": () => saved([{ cell: "Hires!A3", comment: "Leaks a little" }]),
  "a link": () => saved([{ into: "Hires", part: "cells", text: "link on A4: https://example.org/gig3" }]),
  "a chart": () => saved([hires("charts", 'chart: column "Fees" · at G2:M16 · categories A2:A5 · series D2:D5 named D1')]),
  "a table": () => book([HIRES, DUES, { ...BERTHS, table: { name: "Quay", ref: "A1:B3", columns: ["Berth", "Metres"] } }], NAMES),
  "a name": () => book([HIRES, DUES, BERTHS], `${NAMES}<definedName name="Fees">Hires!$D$2:$D$5</definedName>`),
  "a hidden sheet": () => book([HIRES, DUES, { ...BERTHS, state: "hidden" }], NAMES),
  "a sheet with all it has": () => saved([hires("looks", "widths: A 24"), hires("looks", "A8:C8: merged"), hires("rules", "conditional D2:D5: red when value > 25"), { cell: "Hires!A3", comment: "Leaks" }, { addSheet: "May", copyOf: "Hires", after: "Hires" }]),
};

it.each(Object.entries(KINDS))("brings %s, and takes it back", async (_, make) => {
  const theirs = await make();
  expect(await between(PLAIN, theirs)).not.toEqual([]);
  const there = await joined(PLAIN, theirs, PLAIN);
  expect(await between(theirs, there.file)).toEqual([]);
  expect([there.differs, there.clashes, there.notes]).toEqual([[], [], []]);
  const back = await joined(theirs, PLAIN, theirs);
  expect(await between(PLAIN, back.file)).toEqual([]);
});

test("what theirs put on cells goes where those went in now, and reads there", async () => {
  const theirs = await saved([
    hires("rules", "conditional A2:E5: green fill when =$D2>25"),
    hires("charts", 'chart: column "Fees" · at G2:M16 · categories A2:A5 · series D2:D5 named D1'),
    { cell: "Hires!A3", comment: "Leaks a little" },
    hires("looks", "D3: fill FFDDDD"),
  ]);
  const now = await saved([{ remove: "Hires!B:B" }], await saved([{ rows: [["Punt", { date: "2027-04-02" }, 1, 9]], after: "Hires!1:1" }]));
  const r = await joined(PLAIN, theirs, now);
  expect(r.clashes).toEqual([]);
  expect((await between(now, r.file)).toSorted()).toEqual([
    expect.stringMatching(/^charts:Hires!1: null ⇒ .*categories Hires!A3:A6 · series Hires!C3:C6 named Hires!C1$/u),
    expect.stringMatching(/^looks:Hires!C4: .*fill FFDDDD/u),
    "note:Hires!A4: null ⇒ note on A4 by Ann Teal: Leaks a little",
    expect.stringMatching(/^rules:Hires!A3:D6: null ⇒ conditional A3:D6: .*when \$C3>25/u),
  ]);
});

test("both sides' looks of one cell stand together, and the same property of it is a clash", async () => {
  const theirs = await saved([hires("looks", "A1:B1: italic · fill FFEE99")]);
  const now = await saved([hires("looks", "A1:B1: bold · fill CCEEFF")]);
  const mine = await joined(PLAIN, theirs, now);
  expect(mine.clashes).toMatchObject([{ part: "looks", line: "looks:Hires!A1:B1", cells: "A1:B1", base: "A1:B1: plain", stands: "now" }]);
  expect(await between(now, mine.file)).toEqual([expect.stringMatching(/⇒ A1:B1: bold · italic · fill CCEEFF$/u)]);
  const its = await joined(PLAIN, theirs, now, { prefer: "theirs" });
  expect(await between(now, its.file)).toEqual([expect.stringMatching(/⇒ A1:B1: bold · italic · fill FFEE99$/u)]);
});

test("another comment on the same cell is a clash with the words of all three", async () => {
  const theirs = await saved([{ cell: "Hires!A3", comment: "Leaks a little" }]);
  const now = await saved([{ cell: "Hires!A3", comment: "Sold in May" }]);
  const r = await joined(PLAIN, theirs, now);
  expect(r.clashes).toMatchObject([{ line: "note:Hires!A3", base: null, theirs: "note on A3 by Ann Teal: Leaks a little", now: "note on A3 by Ann Teal: Sold in May", stands: "now" }]);
  expect(r.file).toBe(now);
  expect(await between(now, (await joined(PLAIN, theirs, now, { prefer: "theirs" })).file)).toEqual(["note:Hires!A3: note on A3 by Ann Teal: Sold in May ⇒ note on A3 by Ann Teal: Leaks a little"]);
});

test("a row that somebody wrote a comment on is not taken out without a word", async () => {
  const theirs = await saved([{ remove: "Hires!3:3" }]);
  const now = await saved([{ cell: "Hires!A3", comment: "Leaks a little" }]);
  const r = await joined(PLAIN, theirs, now);
  expect(r.clashes).toMatchObject([{ sheet: "Hires", cells: "3:3", stands: "now" }]);
  expect(r.file).toBe(now);
});

test("one of several rules is taken back by its id, and the others stand as they stood", async () => {
  const one = await saved([hires("rules", "conditional D2:D5: red when value > 25")]);
  const both = await saved([hires("rules", "conditional A2:A5: bold when duplicate")], one);
  const seen = await compare(both, PLAIN);
  if (!seen.ok) throw new Error(JSON.stringify(seen));
  const id = seen.changes.find((c) => c.line === "rules:Hires!A2:A5")?.id ?? "";
  const r = await joined(both, PLAIN, both, { only: [id] });
  expect(await between(one, r.file)).toEqual([]);
});

test("a blank column that both sides put in is one", async () => {
  const wider = await saved([{ into: "Hires", text: "insert 1 column after B" }]);
  const r = await joined(PLAIN, wider, wider);
  expect([r.changes, r.clashes]).toEqual([[], []]);
  expect(r.file).toBe(wider);
});

test("a column whose one cell stands in a row of its own comes back with it", async () => {
  const before = book([{ name: "Notes", rows: [["", "Boat", "Fee"], ["Tides"], ["", "Gig 1", 24], ["", "Gig 2", 27]].map((r) => r.map((c) => (c === "" ? null : c))) }]);
  const after = await saved([{ remove: "Notes!A:A" }], before);
  expect(await between(before, (await joined(after, before, after)).file)).toEqual([]);
});

test("a row taken back from the end of a table leaves the table, its rule and its chart as they were", async () => {
  const before = await saved([
    { into: "Berths", part: "rules", text: "conditional B2:B3: red when value > 8" },
    { into: "Berths", part: "charts", text: 'chart: column "Metres" · at E2:K16 · categories A2:A3 · series B2:B3 named B1' },
  ], book([{ ...BERTHS, table: { name: "Quay", ref: "A1:B3", columns: ["Berth", "Metres"] } }]));
  const after = await saved([{ rows: [{ Berth: "B3", Metres: 7 }], into: "Quay" }], before);
  const r = await joined(after, before, after);
  expect(await between(before, r.file)).toEqual([]);
});

test("a table, a rule and a sum get the row that each side wrote under the list", async () => {
  const base = book([{ name: "Berths", rows: [["Berth", "Metres"], ["B1", 8], ["B2", 9]], table: { name: "Quay", ref: "A1:B3", columns: ["Berth", "Metres"] } }]);
  const theirs = await saved([{ rows: [{ Berth: "B3", Metres: 7 }], into: "Quay" }], base);
  const now = await saved([{ rows: [{ Berth: "B9", Metres: 6 }], into: "Quay" }], base);
  const r = await joined(base, theirs, now);
  const lines = await read(r.file);
  if (!lines.ok || lines.format !== "workbook") throw new Error("unread");
  expect(lines.lines.find((l) => l.line === "names:Quay")?.text).toBe("table Quay: Berths!A1:B5");
});

test("what a program that wrote the file anew lost stays, and no part but those changed is written", async () => {
  const base = await saved([hires("charts", 'chart: column "Fees" · at G2:M16 · categories A2:A5 · series D2:D5 named D1'), { cell: "Hires!A3", comment: "Leaks a little" }]);
  const theirs = await saved([hires("looks", "widths: A 24")], base);
  const r = await joined(base, theirs, base);
  const [was, now] = [partsOf(base), partsOf(r.file)];
  expect([...now].filter(([name, bytes]) => was.get(name) !== bytes).map(([name]) => name)).toEqual(["/xl/worksheets/sheet1.xml"]);
});

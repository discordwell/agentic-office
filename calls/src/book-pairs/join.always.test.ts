// What a join of workbooks must never do again: each of these gave a person a file that lacked what one of the two had done.
import { expect, test } from "vitest";
import { change, compare, join, read, type BookEdit, type BookJoined, type BookReading } from "../index.ts";
import { book, BOLD, partsOf, type Given, type SheetGiven } from "../testing/book.ts";

const saved = async (edits: readonly BookEdit[], file: Uint8Array): Promise<Uint8Array> => {
  const r = await change(file, edits, { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") });
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r.file;
};
const joined = async (base: Uint8Array, theirs: Uint8Array, now: Uint8Array): Promise<BookJoined> => {
  const r = await join({ base, theirs, now }, { author: "Ann Teal" });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
};
const reading = async (file: Uint8Array): Promise<BookReading> => {
  const r = await read(file);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
};
const between = async (a: Uint8Array, b: Uint8Array): Promise<string[]> => {
  const r = await compare(a, b);
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r.changes.map((c) => `${c.line}: ${c.was} ⇒ ${c.now}`).toSorted();
};

const FEES: readonly (readonly [string, number])[] = [["Gig 1", 24], ["Gig 2", 27], ["Gig 3", 30], ["Gig 4", 21]];
const list = (rows: readonly (readonly [string, number])[]): SheetGiven => ({
  name: "Hires",
  rows: [["Boat", "Fee"], ...rows.map((r): Given[] => [...r]), [{ v: "All", s: BOLD }, { f: `SUM(B2:B${rows.length + 1})`, v: rows.reduce((n, r) => n + r[1], 0) }]],
});
const PLAIN = book([list(FEES)]);
const CHART: BookEdit = { into: "Hires", part: "charts", text: 'chart: column "Fees" · at D2:J16 · categories A2:A5 · series B2:B5 named B1' };

test("a colour, a comment, a rule and a chart that one side gave a row stand on that row where the other put one in above", async () => {
  const theirs = await saved([{ into: "Hires", part: "rules", text: "conditional A2:B5: green fill when =$B2>25" }, CHART, { cell: "Hires!A3", comment: "Leaks a little" }, { into: "Hires", part: "looks", text: "B3: fill FFDDDD" }], PLAIN);
  const now = await saved([{ rows: [["Punt", 9]], after: "Hires!1:1" }], PLAIN);
  const r = await joined(PLAIN, theirs, now);
  expect(r.clashes).toEqual([]);
  expect(await between(now, r.file)).toEqual([
    expect.stringMatching(/^charts:Hires!1: null ⇒ .*categories Hires!A3:A6 · series Hires!B3:B6 named Hires!B1$/u),
    expect.stringMatching(/^looks:Hires!B4: .*fill FFDDDD/u),
    "note:Hires!A4: null ⇒ note on A4 by Ann Teal: Leaks a little",
    expect.stringMatching(/^rules:Hires!A3:B6: null ⇒ conditional A3:B6: .*when \$B3>25/u),
  ]);
});

test("the words of a sheet that one side took out are in no part of the file, and a word used elsewhere stays", async () => {
  const shared = await saved([{ addSheet: "Old" }, { cells: "Old!A1:B2", values: [["Osprey", "Gig 1"], ["Osprey", 3]] }], PLAIN);
  const r = await joined(shared, await saved([{ remove: "Old" }], shared), await saved([{ cell: "Hires!B3", value: 28 }], shared));
  expect([...partsOf(r.file)].filter(([, xml]) => xml.includes("Osprey")).map(([name]) => name)).toEqual([]);
  expect((await reading(r.file)).lines.map((l) => l.text)).toContain("2 | Gig 1 | 24");
});

test("sheets that one side moved stand in their new order", async () => {
  const [a, b, c] = ["Hires", "Berths", "Crew"].map((name): SheetGiven => ({ name, rows: [[name], [1]] })) as [SheetGiven, SheetGiven, SheetGiven];
  const [base, moved] = [book([a, b, c]), book([c, a, b])];
  const typed = await saved([{ cell: "Berths!A2", value: 5 }], base);
  for (const [theirs, now] of [[moved, typed], [typed, moved]] as const) {
    const r = await reading((await joined(base, theirs, now)).file);
    expect([r.sheets.map((s) => s.name), r.cells.find((x) => x.sheet === "Berths" && x.cell === "A2")?.value]).toEqual([["Crew", "Hires", "Berths"], 5]);
  }
});

test("a chart shows the row that its table got on one side, with what the other side typed", async () => {
  const boats = book([{ name: "Hires", rows: [["Boat", "Fee"], ...FEES.map((r): Given[] => [...r])], table: { name: "Boats", ref: "A1:B5", columns: ["Boat", "Fee"] } }]);
  const base = await saved([CHART], boats);
  const [longer, typed] = [await saved([{ rows: [["Punt", 9]], into: "Boats" }], base), await saved([{ cell: "Hires!B2", value: 99 }], base)];
  for (const [theirs, now] of [[longer, typed], [typed, longer]] as const) {
    const drawn = partsOf((await joined(base, theirs, now)).file).get("/xl/charts/chart1.xml") ?? "";
    expect([...drawn.matchAll(/<c:f>([^<]*)/gu)].map((m) => m[1])).toEqual(["Hires!$B$1", "Hires!$A$2:$A$6", "Hires!$B$2:$B$6"]);
    expect([...drawn.matchAll(/<c:v>([^<]*)/gu)].map((m) => m[1])).toEqual(["Fee", "Gig 1", "Gig 2", "Gig 3", "Gig 4", "Punt", "99", "27", "30", "21", "9"]);
  }
});

test("a sum on another sheet counts a row put in above the last one while the other side takes that one out", async () => {
  const summed = (fees: readonly (readonly [string, number])[]): Uint8Array =>
    book([{ name: "Hires", rows: [["Boat", "Fee"], ...fees.map((r): Given[] => [...r])] }, { name: "Sum", rows: [[{ f: `SUM(Hires!B2:B${fees.length + 1})`, v: fees.reduce((n, r) => n + r[1], 0) }]] }]);
  const [fewer, more] = [summed(FEES.slice(0, 3)), summed([...FEES.slice(0, 3), ["Punt", 100], ...FEES.slice(3)])];
  for (const [theirs, now] of [[fewer, more], [more, fewer]] as const) expect((await reading((await joined(summed(FEES), theirs, now)).file)).cells.find((c) => c.sheet === "Sum")).toMatchObject({ value: 181 });
});

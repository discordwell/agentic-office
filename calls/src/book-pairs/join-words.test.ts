// The words that people typed, in a join: none goes without a word, none is made up of two, and one that somebody took out
// is in no part of the file.
import { expect, test } from "vitest";
import { bookIn } from "../book/open.ts";
import { change, compare, forget, join, read, type BookEdit, type BookJoined, type JoinOptions } from "../index.ts";
import { book, partsOf } from "../testing/book.ts";

const BY = { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") };
const saved = async (edits: readonly BookEdit[], file: Uint8Array): Promise<Uint8Array> => {
  const r = await change(file, edits, BY);
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r.file;
};
const joined = async (base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<BookJoined> => {
  const r = await join({ base, theirs, now }, { author: "Ann Teal", ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
};
const lines = async (file: Uint8Array): Promise<string[]> => {
  const r = await read(file);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r.lines.map((l) => l.text);
};

const BASE = book([
  { name: "Hires", rows: [["Boat", "Fee", "Note"], ["Gig 1", 24, "dry"], ["Gig 2", 27, "leaks"], ["Gig 3", 30, "new"]] },
  { name: "Berths", rows: [["Berth", "Metres"], ["B1", 8]] },
]);
const ROW: BookEdit = { rows: [["Gig 9", 1, "Quill"]], after: "Hires!3:3" };

test.each<[string, BookEdit, BookEdit, string]>([
  ["a row", { remove: "Hires!3:3" }, { cell: "Hires!C3", value: "Quill" }, "3 | Gig 2 | 27 | Quill"],
  ["the last row", { remove: "Hires!4:4" }, { cell: "Hires!C4", value: "Quill" }, "4 | Gig 3 | 30 | Quill"],
  ["a row with a comment", { remove: "Hires!3:3" }, { cell: "Hires!C3", comment: "Quill" }, "  note on C3 by Ann Teal: Quill"],
  ["the last column", { remove: "Hires!C:C" }, { cell: "Hires!C3", value: "Quill" }, "1 | Boat | Fee | Note"],
  ["a column that a new row fills", { remove: "Hires!C:C" }, ROW, "4 | Gig 9 | 1 | Quill"],
  ["a sheet", { remove: "Berths" }, { cell: "Berths!A2", value: "Quill" }, "A2: Quill"],
  ["a sheet with a new row", { remove: "Berths" }, { rows: [["Quill", 4]], into: "Berths" }, "A3: Quill"],
])("words typed into %s that the other side took out stand, whatever is preferred, and are a clash", async (_, out, own, line) => {
  const [gone, typed] = [await saved([out], BASE), await saved([own], BASE)];
  for (const prefer of ["now", "theirs"] as const)
    for (const [theirs, now, stands] of [[gone, typed, "now"], [typed, gone, "theirs"]] as const) {
      const r = await joined(BASE, theirs, now, { prefer });
      expect(await lines(r.file)).toContain(line);
      expect(r.clashes.map((c) => c.stands)).toEqual([stands]);
    }
});

test("a line whose cells the other side only emptied goes with no clash", async () => {
  const r = await joined(BASE, await saved([{ remove: "Hires!3:3" }], BASE), await saved([{ cell: "Hires!C3", value: null }], BASE));
  expect([r.clashes, (await lines(r.file)).some((l) => l.includes("Gig 2"))]).toEqual([[], false]);
});

test("of two values for one thing one stands whole, and all three are told", async () => {
  const all = (n: number): Promise<Uint8Array> =>
    saved([{ cell: "Fees!C2", comment: `Fee of £${n}0` }], book([{ name: "Fees", rows: [["Mooring", "Side", "Fee", "In words"], ["Pier 4", "West", n, `£${n}0 a year`]], after: `<headerFooter><oddFooter>£${n}0 a year</oddFooter></headerFooter>` }], `<definedName name="Rate">${n}</definedName>`));
  const [base, theirs, now] = [await all(600.4), await all(612.9), await all(634.4)];
  for (const prefer of ["now", "theirs"] as const) {
    const r = await joined(base, theirs, now, { prefer });
    expect(r.clashes.map((c) => c.line)).toEqual(["Fees!C2", "Fees!D2", "note:Fees!C2", "names:Rate", "Fees"]);
    const seen = await compare(prefer === "now" ? now : theirs, r.file);
    expect(seen.ok ? seen.changes : seen).toEqual([]);
  }
});

test("the words of what is taken out are in no part of the file, and a word used elsewhere stays", async () => {
  const shared = await saved([{ addSheet: "Old" }, { cells: "Old!A1:B2", values: [["Quillfeather", "Gig 1"], ["Quillfeather", 3]] }], BASE);
  const now = await saved([{ cell: "Hires!B3", value: 28 }], shared);
  const r = await joined(shared, await saved([{ remove: "Old" }], shared), now);
  expect([...partsOf(r.file)].filter(([, xml]) => xml.includes("Quillfeather")).map(([name]) => name)).toEqual([]);
  expect(await lines(r.file)).toContain("2 | Gig 1 | 24 | dry");
});

test("join after join onto the last result answers as each would by itself, and reads only the rows that changed", async () => {
  const rows = Array.from({ length: 300 }, (_, k) => [`Gig ${k}`, k, `Note ${k}`]);
  const base = book([{ name: "Hires", rows: [["Boat", "Fee", "Note"], ...rows] }]);
  let [now, alone] = [base, base];
  for (const row of [40, 120, 200]) {
    const theirs = await saved([{ cell: `Hires!C${row}`, value: "Quill" }], base);
    now = (await joined(base, theirs, now)).file;
    forget();
    alone = (await joined(base, theirs, alone)).file;
    expect(Buffer.compare(now, alone)).toBe(0);
  }
  forget();
  const [first, theirs] = [bookIn(base), await saved([{ cell: "Hires!C9", value: "Reed" }], base)];
  const next = bookIn((await joined(base, theirs, base)).file, first);
  if (!first.ok || !next.ok) throw new Error("no workbook");
  const [a, b] = [first.book, next.book].map((x) => x.model.sheets[0]?.cells);
  expect(a?.rowNumbers().filter((r) => a.same(r) !== b?.same(r))).toEqual([9]);
});

test("cells that one side typed beside a list and a column that the other did there are held cell by cell", async () => {
  const one = await saved([{ cell: "Hires!D3", value: "Quill" }], BASE);
  const column = await saved([{ cell: "Hires!D3", value: "Reed" }, { cell: "Hires!D4", value: "Sedge" }], BASE);
  for (const [theirs, now, stands] of [[one, column, "Reed"], [column, one, "Quill"]] as const) {
    const r = await joined(BASE, theirs, now);
    expect(r.clashes.map((c) => [c.line, c.stands])).toEqual([["Hires!D3", "now"]]);
    expect(await lines(r.file)).toContain(`3 | Gig 2 | 27 | leaks | ${stands}`);
    expect(await lines(r.file)).toContain("4 | Gig 3 | 30 | new | Sedge");
  }
});

test("a sheet that both sides made stands once where it is the same, and twice where one of them wrote more", async () => {
  const may: BookEdit = { addSheet: "May", copyOf: "Berths" };
  const [plain, noted] = [await saved([may], BASE), await saved([may, { cell: "May!A2", comment: "Quill" }], BASE)];
  expect((await joined(BASE, plain, plain)).changes).toEqual([]);
  const r = await joined(BASE, noted, plain);
  expect(r.changes.map((c) => [c.kind, c.sheet])).toEqual([["added", "May (2)"]]);
  expect(await lines(r.file)).toContain("  note on A2 by Ann Teal: Quill");
  expect((await joined(BASE, noted, r.file)).changes).toEqual([]);
});

test("a sheet is not taken out from under a name, a footer or a shape that somebody gave it meanwhile", async () => {
  const gone = await saved([{ remove: "Berths" }], BASE);
  const named = await saved([{ renameSheet: "Berths", to: "Berths 2028" }], BASE);
  for (const [theirs, now, stands] of [[gone, named, "now"], [named, gone, "theirs"]] as const) {
    const r = await joined(BASE, theirs, now, { prefer: stands === "now" ? "theirs" : "now" });
    expect(r.clashes).toMatchObject([{ stands }]);
    expect((await lines(r.file)).some((l) => l.includes("Berths 2028"))).toBe(true);
  }
});

test("a comment on a column that both sides put in comes over, and two of them are a clash", async () => {
  const column: BookEdit = { into: "Hires", text: "insert 1 column before C" };
  const noted = async (words: string): Promise<Uint8Array> => saved([{ cell: "Hires!C4", comment: words }], await saved([column], BASE));
  const r = await joined(BASE, await noted("Quill"), await saved([column], BASE));
  expect(await lines(r.file)).toContain("  note on C4 by Ann Teal: Quill");
  expect((await joined(BASE, await noted("Quill"), r.file)).changes).toEqual([]);
  const both = await joined(BASE, await noted("Quill"), await noted("Reed"));
  expect([both.clashes.length, (await lines(both.file)).filter((l) => l.includes("note"))]).toEqual([1, ["  note on C4 by Ann Teal: Reed"]]);
});

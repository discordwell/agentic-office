import { describe, expect, it } from "vitest";
import { compare, type BookCompared } from "../index.ts";
import { book, type Rows } from "../testing/books.ts";

async function compared(old: Uint8Array, now: Uint8Array): Promise<BookCompared> {
  const r = await compare(old, now);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "workbook") throw new Error(r.format);
  return r;
}
const sheets = (old: Rows, now: Rows): Promise<BookCompared> => compared(book({ Hires: old }), book({ Hires: now }));

describe("compare of two workbooks", () => {
  it("names the column a list was sorted by, and not one that counts its rows or was in order before", async () => {
    const list = (rows: readonly (readonly [string, number])[]): Rows => [["No", "Boat", "Day"], ...rows.map(([boat, day], k) => [k + 1, boat, day])];
    const r = await sheets(list([["Ann", 7], ["Bo", 9], ["Cy", 3], ["Di", 5]]), list([["Bo", 9], ["Ann", 7], ["Di", 5], ["Cy", 3]]));
    expect(r.changes.filter((c) => c.kind === "moved").map((c) => [c.was, c.now])).toEqual([["sort rows 2 to 5 by B", "sort rows 2 to 5 by C descending"]]);
  });

  it("tells the last row that is gone and the one put in before it as these two, however wide the list", async () => {
    const wide = (names: readonly string[]): Uint8Array => book({ Hires: [Array.from({ length: 12 }, (_, c) => `Head ${c}`), ...names.map((name) => [name, ...Array.from({ length: 11 }, (_, c) => (name.charCodeAt(0) * (c + 3)) % 97)])] });
    const r = await compared(wide(["Gull", "Heron", "Plover", "Tern"]), wide(["Gull", "Heron", "Smew", "Plover"]));
    expect(r.changes.map((c) => [c.kind, c.oldCells, c.cells])).toEqual([["added", null, "4:4"], ["removed", "5:5", "5:5"]]);
    expect(r.moved).toMatchObject([{ from: 4, count: 1, to: 5 }, { from: 5, count: 1, to: null }, { from: 6 }]);
  });
});

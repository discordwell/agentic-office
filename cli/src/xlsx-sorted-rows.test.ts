// `sort by Kind` in a sheet's file puts a block's rows in that order: each goes whole, with its looks, note, link and
// height, and its formulas read it still; the heading and the total stay, and a running total is worked out for the new
// order. The receipt names what elsewhere pointed at one of the rows. A list whose rows cannot be told apart is left
// as it is, with the line that would sort it.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { formatA1 } from "@agentic-office/types";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { writeXlsx, XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { storedPoints } from "./testing/chart-xml.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const save = (file: string) => runAo(["save", file], NO_RENDERER);
const pathOf = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path: string): string => readFileSync(pathOf(file, path), "utf8");
const add = (file: string, sheet: string, ...lines: readonly string[]): void =>
  appendFileSync(pathOf(file, `sheets/${sheet}.md`), `${lines.join("\n")}\n`);
/** The lines of a sheet's rows `first` to `last`, and the notes. */
const rowLines = (file: string, sheet: string, first: number, last: number): string[] =>
  read(file, `sheets/${sheet}.md`)
    .split("\n")
    .filter((l) => {
      const n = Number(/^(\d+) \|/u.exec(l)?.[1] ?? 0);
      return (n >= first && n <= last) || l.startsWith("  note");
    });

function sheetOf(file: string, name: string): SheetModel {
  const read = modelOf(new Uint8Array(readFileSync(file)));
  const sheet = typeof read === "string" ? undefined : read.model.sheets.find((s) => s.name === name);
  if (sheet === undefined) throw new Error(`no sheet ${name}`);
  return sheet;
}

const BASKETS = [
  ["Whelk", 46100, 12, 2],
  ["Cockle", 46082, 40, 1.5],
  ["Limpet", 46121, 7, 3],
  ["Cowrie", 46090, 18, 1],
] as const;

/** Baskets of shells with a worth, a running worth and a total; Limpet red with a note, a link and a tall row; and Tally, which reads them. */
async function baskets(): Promise<string> {
  const s = new XSheet("Baskets");
  s.line(1, 1, ["Kind", "Found", "Shells", "Price", "Worth", "So far"].map((v) => ({ v, s: "header" as const })));
  let run = 0;
  for (const [k, [kind, found, shells, price]] of BASKETS.entries()) {
    const r = k + 2;
    run += shells * price;
    s.line(r, 1, [
      { v: kind, ...(kind === "Limpet" ? { s: { font: { bold: true, color: "C00000" } } } : {}) },
      { v: found, s: "date" },
      { v: shells },
      { v: price },
      { f: `C${r}*D${r}`, v: shells * price },
      { f: k === 0 ? "E2" : `F${r - 1}+E${r}`, v: run },
    ]);
  }
  s.line(6, 1, [{ v: "Total" }, null, { f: "SUM(C2:C5)", v: 77 }, null, { f: "SUM(E2:E5)", v: run }]);
  s.notes.push({ ref: "C4", author: "Pier", text: "Low tide only" });
  s.hyperlinks.push({ ref: "A4", display: "Limpet", location: "Tally!A1" });
  s.chart = {
    title: "Shells",
    from: [0, 8],
    to: [5, 20],
    fill: "1F4E79",
    series: [{ name: "Baskets!$C$1", cat: "Baskets!$A$2:$A$5", val: "Baskets!$C$2:$C$5" }],
    cache: [{ cat: BASKETS.map(([kind]) => kind), val: BASKETS.map(([, , shells]) => shells) }],
  };
  const c = new XSheet("Tally");
  c.line(1, 1, [{ v: "Limpets" }, { f: "Baskets!C4", v: 7 }]);
  c.line(2, 1, [{ v: "All shells" }, { f: "SUM(Baskets!C2:C5)", v: 77 }]);
  c.line(3, 1, [{ v: "First two" }, { f: "SUM(Baskets!C2:C3)", v: 52 }]);
  const bytes = writeXlsx({ title: "Baskets", sheets: [s, c], names: [], date1904: false });
  const file = written("baskets.xlsx", withPart(bytes, "xl/worksheets/sheet1.xml", '<row r="4"', '<row r="4" ht="33" customHeight="1"'));
  await runAo(["open", file], NO_RENDERER);
  return file;
}

describe("a list sorted by a line", () => {
  it("moves each row whole and works the running total out for the new order", async () => {
    const file = await baskets();
    add(file, "Baskets", "sort by Kind");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(rowLines(file, "Baskets", 2, 6)).toEqual([
      "2 | Cockle | 2026-03-01 | 40 | 1.5 | → 60 | =E2 → 60",
      "3 | Cowrie | 2026-03-09 | 18 | 1 | → 18 | → 78",
      "4 | Limpet | 2026-04-09 | 7 | 3 | → 21 | → 99",
      "  note on C4 by Pier: Low tide only",
      "5 | Whelk | 2026-03-19 | 12 | 2 | → 24 | → 123",
      "6 | Total |  | =SUM(C2:C5) → 77 |  | =SUM(E2:E5) → 123",
    ]);
    expect(saved.text).toContain('row 2 "Cockle" was 3, row 3 "Cowrie" was 5 and row 5 "Whelk" was 2');
    expect(storedPoints(file, "Baskets")).toEqual([["Cockle", "Cowrie", "Limpet", "Whelk"], ["40", "18", "7", "12"]]);
    expect(saved.text).toContain('row 6 "Total" stays under them');
    expect(saved.text).toContain("F2:F5 (So far) reads the rows above each cell, so its formulas stay in place");
  });

  it("takes a row's look, note, link and height with it, and says how to follow it", async () => {
    const file = await baskets();
    add(file, "Baskets", "sort by Shells, largest first");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(rowLines(file, "Baskets", 5, 5)).toEqual([
      "5 | Limpet | 2026-04-09 | 7 | 3 | → 21 | → 123",
      "  note on C5 by Pier: Low tide only",
    ]);
    expect(read(file, "format.md")).toMatch(/^A5: .*(?:C00000|red)/mu);
    expect(read(file, "format.md")).not.toMatch(/^A4\b.*(?:C00000|red)/mu);
    const sheet = sheetOf(file, "Baskets");
    expect(sheet.hyperlinks.map((h) => formatA1(h.at, null))).toEqual(["A5"]);
    expect([sheet.rows.get(4)?.size ?? null, sheet.rows.get(5)?.size]).toEqual([null, 33]);
    expect(saved.text).toContain('Tally!B1 =Baskets!C4 (7 → 12) read row 4 "Limpet", now row 5: write =Baskets!C5 to follow it');
    expect(saved.text).toContain("Tally!B3 =SUM(Baskets!C2:C3) (52 → 58) reads rows 2 to 3, some of the sorted ones");
    expect(saved.text).not.toContain("Tally!B2 =");
  });

  it("sorts the rows the same save adds with the rest, and one undo takes both back", async () => {
    const file = await baskets();
    const [was, sheet] = [readFileSync(file), pathOf(file, "sheets/Baskets.md")];
    writeFileSync(sheet, readFileSync(sheet, "utf8").replace("6 | Total", "+ | Conch | 2026-03-12 | 9 | 2\n6 | Total"));
    add(file, "Baskets", "sort by Kind");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(rowLines(file, "Baskets", 2, 7).map((l) => l.split(" | ")[1] ?? l)).toEqual([
      "Cockle",
      "Conch",
      "Cowrie",
      "Limpet",
      "  note on C5 by Pier: Low tide only",
      "Whelk",
      "Total",
    ]);
    expect((await runAo(["undo", file], NO_RENDERER)).exit).toBe(0);
    expect(readFileSync(file).equals(was)).toBe(true);
  });

  it("waits while another line of its sheet is not written, and is kept to save again", async () => {
    const file = await baskets();
    const sheet = pathOf(file, "sheets/Baskets.md");
    writeFileSync(sheet, readFileSync(sheet, "utf8").replace("| 7 | 3 |", "| 7 | =SUM( |"));
    add(file, "Baskets", "sort by Kind");
    const saved = await save(file);
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("sort by Kind: it waits until every other line of its sheet is written");
    expect(rowLines(file, "Baskets", 2, 2)[0]).toContain("Whelk");
    expect(read(file, "sheets/Baskets.md").trimEnd().endsWith("\nsort by Kind")).toBe(true);
  });
});

/** Sheet "List" of the rows under Name and Rank, opened. */
async function list(rows: readonly (readonly (XCell | null)[])[], more?: (s: XSheet) => void): Promise<string> {
  const s = new XSheet("List");
  s.line(1, 1, [{ v: "Name", s: "header" }, { v: "Rank", s: "header" }]);
  rows.forEach((cells, k) => s.line(k + 2, 1, cells));
  more?.(s);
  const file = bookFile("list.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  return file;
}
const ranked = (names: readonly (string | number | null)[]): (XCell | null)[][] =>
  names.map((v, k) => [v === null ? null : { v }, { v: (k + 1) * 10 }]);
/** The list's rows with what their first two cells hold; a formula by its text. */
function held(file: string): (string | number | null)[][] {
  const { cells } = sheetOf(file, "List");
  return cells
    .rowNumbers()
    .filter((row) => row > 1)
    .map((row) =>
      [1, 2].map((col) => {
        const c = cells.get(row, col);
        if (c?.formula != null) return `=${c.formula.stored}`;
        return c?.input.kind === "number" ? c.input.n : c?.input.kind === "text" ? c.input.s : null;
      }),
    );
}
/** The ranks down the list, which say which row went where. */
const ranks = (file: string): number[] => held(file).map(([, rank]) => Number(rank) / 10);

describe("the order of a sort", () => {
  it("puts numbers before words and empty cells last, both ways", async () => {
    const names = ["peg", 12, null, "Anvil", 3, "co-op", "Coop"];
    const up = await list(ranked(names));
    add(up, "List", "sort rows 2 to 8 by A");
    const saved = await save(up);
    expect(saved.exit, saved.text).toBe(0);
    expect(ranks(up)).toEqual([5, 2, 4, 7, 6, 1, 3]);
    expect(saved.text).toContain("numbers go before words, as in Excel");
    const down = await list(ranked(names));
    add(down, "List", "sort rows 2 to 8 by A descending");
    expect((await save(down)).exit).toBe(0);
    expect(ranks(down)).toEqual([1, 6, 7, 4, 2, 5, 3]);
  });

  it("goes by a second column where the first is alike, and leaves equal rows in their order", async () => {
    const file = await list([
      [{ v: "Aspen" }, { v: 20 }],
      [{ v: "Birch" }, { v: 10 }],
      [{ v: "aspen" }, { v: 30 }],
      [{ v: "Birch" }, { v: 40 }],
      [{ v: "Aspen" }, { v: 20 }],
    ]);
    add(file, "List", "sort by Name, then Rank descending");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(held(file)).toEqual([["aspen", 30], ["Aspen", 20], ["Aspen", 20], ["Birch", 40], ["Birch", 10]]);
  });

  it("sorts two blocks of a sheet by two lines of one save", async () => {
    const file = await list([[{ v: "Maple" }, { v: 1 }], [{ v: "Beech" }, { v: 2 }]], (s) => {
      s.line(6, 1, [{ v: "Tool", s: "header" }, { v: "Shelf", s: "header" }]);
      s.line(7, 1, [{ v: "Saw" }, { v: 3 }]);
      s.line(8, 1, [{ v: "Plane" }, { v: 1 }]);
    });
    add(file, "List", "sort by Name", "sort by Shelf");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(held(file)).toEqual([["Beech", 2], ["Maple", 1], ["Tool", "Shelf"], ["Plane", 1], ["Saw", 3]]);
  });
});

describe("a list a sort would pull apart", () => {
  const PAIRS = [
    [{ v: "Upper" }, { v: 4 }],
    [null, { v: 1 }],
    [{ v: "Lower" }, { v: 3 }],
    [null, { v: 2 }],
  ];

  it("keeps rows under merged cells, and sorts them once each has its own value", async () => {
    const file = await list(PAIRS, (s) => s.merges.push("A2:A3", "A4:A5"));
    add(file, "List", "sort by Rank");
    const kept = await save(file);
    expect(kept.exit).toBe(1);
    expect(kept.text).toContain("A2:A3, A4:A5 are merged, and a merge cannot go with one row; give every row under them its own value in column A on its row line");
    const sheet = pathOf(file, "sheets/List.md");
    writeFileSync(sheet, readFileSync(sheet, "utf8").replace("3 |  | 1", "3 | Upper | 1").replace("5 |  | 2", "5 | Lower | 2"));
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(held(file)).toEqual([["Upper", 1], ["Lower", 2], ["Lower", 3], ["Upper", 4]]);
  });

  it("leaves hidden rows where they are, and names the rows in view", async () => {
    const file = await list(ranked(["Maple", "Beech", "Spruce", "Aspen"]), (s) => s.hiddenRows.add(4));
    add(file, "List", "sort by Name");
    const kept = await save(file);
    expect(kept.exit).toBe(1);
    expect(kept.text).toContain("row 4 is hidden, and a sort would move rows nobody sees; show them in Excel first, or sort the rows in view by themselves: `sort rows 2 to 3 by A`");
    expect(ranks(file)).toEqual([1, 2, 3, 4]);
  });

  it("sorts each part of a list with subtotals by itself", async () => {
    const parts = [
      [{ v: "Maple" }, { v: 5 }],
      [{ v: "Beech" }, { v: 2 }],
      [{ v: "Subtotal" }, { f: "SUM(B2:B3)", v: 7 }],
      [{ v: "Spruce" }, { v: 4 }],
      [{ v: "Aspen" }, { v: 1 }],
      [{ v: "Subtotal" }, { f: "SUM(B5:B6)", v: 5 }],
    ];
    const file = await list(parts);
    add(file, "List", "sort by Name");
    const kept = await save(file);
    expect(kept.exit).toBe(1);
    expect(kept.text).toContain("write a line for each part, `sort rows 2 to 3 by Name` and `sort rows 5 to 6 by Name`");
    const again = await list(parts);
    add(again, "List", "sort rows 2 to 3 by Name", "sort rows 5 to 6 by Name");
    const saved = await save(again);
    expect(saved.exit, saved.text).toBe(0);
    expect(held(again)).toEqual([
      ["Beech", 2],
      ["Maple", 5],
      ["Subtotal", "=SUM(B2:B3)"],
      ["Aspen", 1],
      ["Spruce", 4],
      ["Subtotal", "=SUM(B5:B6)"],
    ]);
  });

  it("sorts one of two lists side by side alone, where the line names its cells", async () => {
    const two = [
      [{ v: "Maple" }, { v: 1 }, null, { v: "Punt" }, { v: 3 }],
      [{ v: "Beech" }, { v: 2 }, null, { v: "Canoe" }, { v: 1 }],
      [{ v: "Spruce" }, { v: 3 }, null, { v: "Skiff" }, { v: 2 }],
    ];
    const file = await list(two, (s) => s.line(1, 4, [{ v: "Name", s: "header" }, { v: "Fee", s: "header" }]));
    add(file, "List", "sort by Name");
    const kept = await save(file);
    expect(kept.exit).toBe(1);
    expect(kept.text).toContain("two columns are headed Name: write `sort A2:B4 by Name` or `sort D2:E4 by Name`");
    const sheet = pathOf(file, "sheets/List.md");
    writeFileSync(sheet, readFileSync(sheet, "utf8").replace("sort by Name", "sort D2:E4 by Name"));
    expect((await save(file)).exit).toBe(0);
    expect(held(file)).toEqual([["Maple", 1], ["Beech", 2], ["Spruce", 3]]);
    expect(sheetOf(file, "List").cells.get(2, 4)?.input).toEqual({ kind: "text", s: "Canoe" });
  });

  it("asks for a series' values, which would stay while their rows went", async () => {
    const series = [
      [{ v: 46023, s: "date" }, { v: 7 }],
      [{ f: "A2+7", v: 46030, s: "date" }, { v: 9 }],
      [{ f: "A3+7", v: 46037, s: "date" }, { v: 4 }],
    ] as const;
    const file = await list(series);
    add(file, "List", "sort by Rank");
    const kept = await save(file);
    expect(kept.exit).toBe(1);
    expect(kept.text).toContain("A3 =A2+7 goes on from the row above it, so its value would stay in its place while its row went; type the values of A3:A4 in place of their formulas");
    expect(held(file).map(([, rank]) => rank)).toEqual([7, 9, 4]);
  });

  it("names the columns there are where the line names another", async () => {
    const file = await list(ranked(["Maple", "Beech", "Spruce"]));
    add(file, "List", "sort by Height");
    const kept = await save(file);
    expect(kept.exit).toBe(1);
    expect(kept.text).toContain("no column is headed Height: rows 2 to 4 have A Name, B Rank");
  });
});

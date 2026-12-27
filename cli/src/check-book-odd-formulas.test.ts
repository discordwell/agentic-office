// ao check on a cell that does not do as the formulas of its column do.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Trays": from row 2 on, 14 rows of trays, plants a tray and their product, and where one is put another cell. */
function book(put: Readonly<Record<number, XCell>> = {}, more: (s: XSheet) => void = () => undefined): string {
  const s = new XSheet("Trays");
  s.line(1, 1, [{ v: "Trays" }, { v: "Plants a tray" }, { v: "Plants" }]);
  for (let r = 2; r < 16; r++) s.line(r, 1, [{ v: r }, { v: 40 }, put[r] ?? { v: r * 40, f: `A${r}*B${r}` }]);
  more(s);
  return bookFile("Trays.xlsx", [s]);
}
/** What ao check says of column C. */
const said = async (now: string, ...old: string[]): Promise<string[]> =>
  (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => /^- sheet "Trays", C\d/u.test(l));
const reads = (row: number): XCell => ({ v: row * 40, f: `A${row}*B${row}` });

it("names a formula off its row, one that reads other cells and a typed number where the column makes it sure", async () => {
  const lines = await said(book({ 5: reads(4), 8: { v: 350 }, 11: { v: 121, f: "A11*A11" } }));
  expect(lines).toHaveLength(3);
  expect(lines.find((l) => l.includes("C5"))).toContain("reads the row above its own, `=A4*B4`, where the 11 others like it in the column read their own. Make it `=A5*B5`");
  expect(lines.find((l) => l.includes("C8"))).toContain("a typed number stands among 11 formulas like `=A8*B8`");
  expect(lines.find((l) => l.includes("C11"))).toContain("reads other cells, `=A11*A11`, than the 11 others like it in the column. Make it `=A11*B11`");
});

it("names all the formulas that a change left a row off, and none that stood so before", async () => {
  const off = (): string => book(Object.fromEntries([6, 7, 8, 9, 10, 11, 12, 13, 14, 15].map((r) => [r, reads(r - 1)])));
  const lines = await said(off(), book());
  expect(lines).toHaveLength(1);
  expect(lines[0]).toContain("C6 to C15: their formulas read the row above their own, C6 `=A5*B5`, where they read their own before. Make C6 `=A6*B6` and the others likewise");
  expect(await said(off(), off())).toEqual([]);
});

it.each<[string, () => string]>([
  ["a number typed for a row that has no figure to reckon with", () => book({ 8: { v: 350 } }, (s) => s.put(8, 1, { v: "about 9" }))],
  ["a number in a colour of its own", () => book({ 8: { v: 350, s: { font: { color: "0000FF" } } } })],
  ["a formula with another figure typed in it", () => book({ 8: { v: 160, f: "A8*B8/2" } })],
  ["a total that adds up its column as the ones beside it do", () => book({ 8: { v: 9, f: "SUM(C2:C7)" } }, (s) => s.put(8, 2, { v: 9, f: "SUM(B2:B7)" }))],
  ["a list of days in which some start anew", () => book({}, (s) => { for (let r = 2; r < 16; r++) s.put(r, 3, r % 6 === 2 ? { v: r } : { v: 1, f: `C${r - 1}` }); })],
])("says nothing of %s", async (_, made) => {
  expect(await said(made())).toEqual([]);
});

/** The list with rows 8 and 9 put under six, their last cell as given; with `more`, below them. */
const longer = (put: (row: number) => XCell, more: (s: XSheet) => void = () => undefined): string => {
  const s = new XSheet("Trays");
  s.line(1, 1, [{ v: "Trays" }, { v: "Plants a tray" }, { v: "Plants" }]);
  for (let r = 2; r < 10; r++) s.line(r, 1, [{ v: r }, { v: 40 }, r < 8 ? reads(r) : put(r)]);
  more(s);
  return bookFile("Trays.xlsx", [s]);
};
const six = (): string => {
  const s = new XSheet("Trays");
  s.line(1, 1, [{ v: "Trays" }, { v: "Plants a tray" }, { v: "Plants" }]);
  for (let r = 2; r < 8; r++) s.line(r, 1, [{ v: r }, { v: 40 }, reads(r)]);
  return bookFile("Trays.xlsx", [s]);
};

it.each<[string, (row: number) => XCell, string]>([
  ["read the row above", (r) => reads(r - 1), "C8 to C9: their formulas read the row above their own, C8 `=A7*B7`, where the 6 others like them in the column read their own. Make C8 `=A8*B8`"],
  ["read a cell of the row above", (r) => ({ v: 1, f: `A${r}*B${r - 1}` }), "C8 to C9: their formulas read other cells, C8 `=A8*B7`, than the 6 others like them in the column. Make C8 `=A8*B8`"],
  ["hold typed numbers", (r) => ({ v: r * 40 }), "C8 to C9: typed numbers stand among 6 formulas like `=A8*B8`"],
])("names rows put under a short list that %s", async (_, put, words) => {
  const lines = await said(longer(put), six());
  expect(lines).toHaveLength(1);
  expect(lines[0]).toContain(words);
});

it("says nothing of a row for the whole that reads the total of the list its other rows copy, and names one of the list that does", async () => {
  const best = (last?: string): string => {
    const [list, s] = [new XSheet("Yard"), new XSheet("Trays")];
    const boats = ["Tern", "Alder", "Heron", "Kelpie", "Osprey", "Teal", "Wren", "Gannet"];
    list.line(1, 1, [{ v: "Boat" }, { v: "Days" }, { v: "Hire" }]);
    boats.forEach((v, k) => list.line(k + 2, 1, [{ v }, { v: 12 - k }, { v: 480 - 35 * k }]));
    list.line(11, 1, [{ v: "Total" }, { f: "SUM(B2:B9)", v: 68 }, { f: "SUM(C2:C9)", v: 2860 }]);
    s.line(1, 1, [{ v: "Boat" }, { v: "Berth" }, { v: "Hire" }]);
    boats.slice(0, 5).forEach((v, k) => s.line(k + 2, 1, [{ v }, null, { f: `Yard!C${k + 2}`, v: 480 - 35 * k }]));
    if (last !== undefined) s.line(7, 1, [{ v: last }, null, { f: "Yard!C11", v: 2860 }]);
    return bookFile("Yard.xlsx", [list, s]);
  };
  expect(await said(best("All boats"), best())).toEqual([]);
  expect(await said(best("Teal"), best())).toEqual([expect.stringContaining("C7: its formula reads 4 rows under its own, `=Yard!C11`")]);
});

it("says nothing of rows put under a list that do as it does, nor of a line of its own below them", async () => {
  const below = (s: XSheet): void => void s.line(11, 1, [{ v: "Last sown" }, null, { v: 280, f: "A7*B7" }]);
  expect(await said(longer(reads, below), six())).toEqual([]);
});

it("says nothing of numbers typed before that stand further down, as formulas put above them do not reckon them", async () => {
  const typed = (rows: readonly XCell[]): string => {
    const s = new XSheet("Trays");
    s.line(1, 1, [{ v: "Trays" }, { v: "Plants a tray" }, { v: "Plants" }]);
    rows.forEach((c, k) => s.line(k + 2, 1, [{ v: k + 2 }, { v: 40 }, c]));
    return bookFile("Trays.xlsx", [s]);
  };
  const own = [310, 330, 350, 370, 390].map((v): XCell => ({ v }));
  expect(await said(typed([...[2, 3, 4, 5, 6].map(reads), ...own]), typed(own))).toEqual([]);
});

it("says nothing of a number typed in a new row where the list had typed ones among its formulas before", async () => {
  const mixed = (rows: number): string => {
    const s = new XSheet("Trays");
    s.line(1, 1, [{ v: "Trays" }, { v: "Plants a tray" }, { v: "Plants" }]);
    for (let r = 2; r < rows + 2; r++) s.line(r, 1, [{ v: r }, { v: 40 }, r === 4 || r > 9 ? { v: r * 40 + 5 } : reads(r)]);
    return bookFile("Trays.xlsx", [s]);
  };
  expect(await said(mixed(9), mixed(8))).toEqual([]);
});

it("says nothing of a number typed in a row put in between, whose number the row that reckons there had before", async () => {
  const steps = (names: readonly string[]): string => {
    const s = new XSheet("Trays");
    s.line(1, 1, [{ v: "No." }, { v: "Bed" }, { v: "Plants" }, { v: "Trays" }]);
    names.forEach((name, k) => s.line(k + 2, 1, [{ v: `2.${k + 1}` }, { v: name }, name === "Leek" ? { v: 75 } : { v: 80, f: `D${k + 2}*40` }, { v: name === "Leek" ? "as they come" : 2 }]));
    return bookFile("Trays.xlsx", [s]);
  };
  expect(await said(steps(["Kale", "Chard", "Leek", "Endive", "Sorrel"]), steps(["Kale", "Chard", "Endive", "Sorrel"]))).toEqual([]);
});

it("says nothing of a formula that went along with the rows of the sheet it reads, and names one that did not", async () => {
  const twoSheets = (rows: readonly string[], f: string): string => {
    const [sums, card] = [new XSheet("Sums"), new XSheet("Trays")];
    rows.forEach((name, k) => sums.line(k + 1, 1, [{ v: name }, name === "In all" ? { f: `SUM(B1:B${k})`, v: 60 } : { v: 10 * (k + 1) }]));
    card.line(3, 1, [{ v: "In all" }, { v: "" }, { f, v: 60 }]);
    return bookFile("Trays.xlsx", [card, sums]);
  };
  const old = twoSheets(["Beans", "Peas", "In all"], "Sums!B3");
  expect(await said(twoSheets(["Beans", "Kale", "Peas", "In all"], "Sums!B4"), old)).toEqual([]);
  const lines = await said(twoSheets(["Beans", "Peas", "In all", "Leeks"], "Sums!B4"), old);
  expect(lines).toHaveLength(1);
  expect(lines[0]).toContain("reads the row under its own, `=Sums!B4`, where it read its own before. Make it `=Sums!B3`");
});

it("says nothing of a formula in new rows that differs from the one whose row went further down", async () => {
  /** From `top` on, a month's four beds, and beside the first two the trays of the upper and of the lower beds. */
  const month = (s: XSheet, name: string, top: number, first: number): void => {
    s.line(top, 1, [{ v: name }, { v: "Trays" }, { v: "Both" }, { v: "Beds" }]);
    for (let k = 0; k < 4; k++) s.line(top + 1 + k, 1, [{ v: `${name}, bed ${k + 1}` }, { v: first + k }]);
    for (const [k, beds] of ["Upper", "Lower"].entries()) {
      const from = top + 1 + 2 * k;
      s.put(top + 1 + k, 3, { v: 2 * first + 4 * k + 1, f: `SUM(B${from}:B${from + 1})` });
      s.put(top + 1 + k, 4, { v: beds });
    }
  };
  const made = (months: readonly (readonly [string, number, number])[]): string => {
    const s = new XSheet("Trays");
    s.line(1, 1, [{ v: "The trays of each month" }]);
    for (const [name, top, first] of months) month(s, name, top, first);
    return bookFile("Trays.xlsx", [s]);
  };
  expect(await said(made([["April", 4, 31], ["May", 11, 52]]), made([["May", 5, 52]]))).toEqual([]);
});

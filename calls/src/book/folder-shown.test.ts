// What the folder of an opened workbook shows of it: its sheets' cells, looks, rules and charts, a list a row a line.
import { expect, test } from "vitest";
import { folderSaved } from "../testing/folder.ts";
import { BOLD, HEAD, made, rows, type Rows, type Typed } from "../testing/sheets.ts";

const NBSP = "\u00a0";
const linesOf = async (bytes: Uint8Array, sheet: string): Promise<string[]> => (await folderSaved(bytes, {})).text(`sheets/${sheet}.md`).trimEnd().split("\n");
const bold = (v: string): Typed => ({ v, s: HEAD });
/** The blocks a sheet's file is laid out in, each as its range and its header row. */
const blocks = async (given: Rows): Promise<string[]> =>
  (await linesOf(made({ Skeins: given }), "Skeins")).flatMap((l) => {
    const [, range, row] = /^## (\S+): a row a line.* · header row (\d+)$/u.exec(l) ?? [];
    return range === undefined ? [] : [`${range} under row ${row}`];
  });

test("an opened workbook says all its sheets hold, a list a row a line with a formula once for its column", async () => {
  const money = { numFmt: "#,##0.00" };
  const file = made(
    {
      Hires: [["Hires of May"], [], ["Boat", "Day", "Hours", "Fee", "Total"].map(bold), ...rows(4, 9, (r) => [`Gig ${r}`, { v: 46480 + r, s: { numFmt: "yyyy-mm-dd" } }, r, { v: 10.505, s: money }, { f: `C${r}*D${r}`, v: r * 10.505, s: money }]), [{ v: "All", s: BOLD }, null, { f: "SUM(C4:C9)", v: 39 }, null, { f: "SUM(E4:E9)", v: 409.695 }]],
      Rates: [["Kind", "Rate"], ["Gig", 0.125], ["Skiff", 3], ["Punt", 2]],
    },
    (hires, rates) => {
      hires.merges.push("A1:E1");
      hires.freeze = { rows: 3, cols: 1 };
      hires.cols.push({ min: 1, max: 1, width: 24 }, { min: 7, max: 7, width: 10, hidden: true });
      hires.hiddenRows.add(6);
      hires.notes.push({ ref: "A5", author: "Ann Teal", text: "Leaks a little" });
      hires.conditional.push({ sqref: "C4:C9", formula: "C4>5", dxf: "good" });
      hires.validations.push({ sqref: "A4:A9", type: "list", formula1: '"Gig 4,Skiff"' });
      hires.hyperlinks.push({ ref: "A7", display: "Gig 7", target: "https://example.com/gig" });
      hires.autoFilter = "A3:E9";
      hires.chart = { title: "Hours", from: [6, 2], to: [12, 16], series: [{ name: "Hires!$C$3", cat: "Hires!$A$4:$A$9", val: "Hires!$C$4:$C$9" }], cache: [{ cat: ["Gig 4"], val: [4] }] };
      rates.tables.push({ name: "Rates", ref: "A1:B4", totals: false, columns: [{ name: "Kind" }, { name: "Rate" }] });
      rates.state = "hidden";
    },
  );
  const { text } = await folderSaved(file, {});
  expect(text("sheets/Hires.md").trimEnd().split("\n")).toEqual([
    "# Hires: A1:E10, 39 cells with content",
    "# filter buttons on A3:E9",
    "# A4:A9 takes one of: Gig 4, Skiff",
    "# merged: A1:E1",
    "# conditional format on C4:C9: light green fill, dark green font when C4>5",
    "# hidden rows: 6",
    "# hidden columns: G",
    "# charts: 1, in charts.md",
    expect.stringMatching(/^# too narrow in print: B 6 show ###/u),
    expect.stringMatching(/^# kept as it is: drawing on Hires/u),
    "A1: Hires of May",
    "## A3:E10: a row a line, its cells in columns A to E · header row 3",
    "3 | Boat | Day | Hours | Fee | Total",
    "E4:E9: =C4*D4",
    "4 | Gig 4 | 2027-04-07 | 4 | 10.505 | → 42.02",
    "5 | Gig 5 | 2027-04-08 | 5 | 10.505 | → 52.53",
    "  note on A5 by Ann Teal: Leaks a little",
    "6 | Gig 6 | 2027-04-09 | 6 | 10.505 | → 63.03",
    "7 | Gig 7 | 2027-04-10 | 7 | 10.505 | → 73.54",
    "  link on A7: https://example.com/gig",
    "8 | Gig 8 | 2027-04-11 | 8 | 10.505 | → 84.04",
    "9 | Gig 9 | 2027-04-12 | 9 | 10.505 | → 94.55",
    "10 | All |  | =SUM(C4:C9) → 39 |  | =SUM(E4:E9) → 409.695",
  ]);
  expect(text("sheets/Rates.md")).toContain("## A1:B4: a row a line, its cells in columns A to B · table Rates · header row 1\n1 | Kind | Rate\n2 | Gig | 0.125\n");
  expect(text("book.md").trimEnd().split("\n").slice(1)).toEqual(["1. Hires · frozen at B4 · opens here", "2. Rates · hidden"]);
  expect(text("format.md").trimEnd().split("\n").filter((l) => !l.startsWith("# "))).toEqual([
    "## Hires",
    "conditional C4:C9: light green fill, dark green font when C4>5",
    "validation A4:A9: takes one of: Gig 4, Skiff",
    "widths: A 24 · G 10",
    "A3:E3: bold · fill D9E1F2",
    "B4:B9: number yyyy-mm-dd",
    "D4:E9: number #,##0.00",
    "A10: bold",
    "## Rates",
    "A1:B4: table Rates",
  ]);
  expect(text("charts.md")).toContain('\n## Hires\nchart 1: column "Hours" · at G3:L16 · categories Hires!A4:A9 · series Hires!C4:C9 named Hires!C3');
});

test("a list is a block under its own header row, whatever its columns mix and however many empty rows part it", async () => {
  const dyes = ["Tansy", "Madder", "Weld"];
  const pan = (n: number): Typed[][] => [[`Dyepan ${n}`], [null, 1, 2, 3], ...["A", "B", "C", "D"].map((row, k) => [row, ...dyes.map((d) => `${d} ${n + k}`)])];
  const mixed = rows(1, 28, (k) => [`T${200 + k}`, k % 2 === 0 && k < 20 ? "Pond Gate" : 3 * k, `Ring ${k % 9}`, 14 + (k % 5)]);
  const loans = (n: number, from: number): Typed[][] => rows(from, from + n - 1, (k) => [`Drill ${k}`, `M${100 + k}`, k, 7.5 + k]);
  const LOANS = ["Item", "Member", "Days", "Fee"];
  const cases: readonly (readonly [Rows, readonly string[]])[] = [
    [[["Tag", "Perch", "Ring", "Weight"], ...mixed], ["A1:D29 under row 1"]],
    [[...pan(1), [], ...pan(2)], ["A2:D6 under row 2", "A9:D13 under row 9"]],
    [[["Grams by year"], [], [{ v: "Skein", s: BOLD }, { v: 2031, s: BOLD }, { f: "B3+1", v: 2032, s: BOLD }, { f: "C3+1", v: 2033, s: BOLD }], ["Merino", 40, 47, 54], ["Cheviot", 80, 87, 94], ["Gotland", 120, 127, 134], ["Ryeland", 160, 167, 174]], ["A3:D7 under row 3"]],
    [[["Tool loans"], [], LOANS, ["MAY"], ...loans(5, 1), [null, "May total", 25], [], [], ["JUNE"], ...loans(4, 6), [null, "June total", 18]], ["A3:D18 under row 3"]],
    [[["Tool loans"], [], LOANS, ...loans(6, 1), [], [], ["Checked by", "Desk 2"], ["Date", "4 May"], ["Fees are per day."]], ["A3:D9 under row 3"]],
    [[["Tool loans"], [], LOANS, ...loans(6, 1), [], [], ["Tool", "Bay", "Count", "Price"], ...loans(4, 20)], ["A3:D9 under row 3", "A12:D16 under row 12"]],
    [[["To:", "Teasel Apiary"], ["Season", 2031], ["Fee", 40], [], ["Row", "Hives", "Note"].map(bold), ["North", 4, "old"], ["South", 7, "new"], ["West", 3, "new"], [], ["Signed:", null, "Signed:"]], ["A5:C8 under row 5"]],
  ];
  for (const [given, expected] of cases) expect(await blocks(given)).toEqual(expected);
});

test("a column whose formula changes partway down shows each with its rows, and a line on top names them", async () => {
  const capstan = (r: number, raised: boolean): Typed[] => [`Capstan ${r}`, r, 30, { f: raised ? `B${r}*C${r}*(1+$B$1)` : `B${r}*C${r}`, v: raised ? r * 36 : r * 30 }];
  const head: Rows = [["Rise", 0.2], [], ["Capstan", "Hands", "Rate", "Fee"].map(bold)];
  const two = await linesOf(made({ Towpath: [...head, ...rows(4, 7, (r) => capstan(r, false)), ["Subtotal", null, null, { f: "SUM(D4:D7)", v: 660 }], ...rows(9, 12, (r) => capstan(r, true))] }), "Towpath");
  expect(two).toEqual(expect.arrayContaining(["D4:D7: =B4*C4", "D9:D12: =B9*C9*(1+$B$1)", "9 | Capstan 9 | 9 | 30 | → 324"]));
  expect(two.filter((l) => l.includes("formula changes"))).toEqual(["# the formula changes down column D: =B4*C4 in rows 4 to 7, =B9*C9*(1+$B$1) in rows 9 to 12"]);
  const one = await linesOf(made({ Towpath: [...head, ...rows(4, 7, (r) => capstan(r, false)), ["Subtotal", null, null, { f: "SUM(D4:D7)", v: 660 }], ...rows(9, 12, (r) => capstan(r, false))] }), "Towpath");
  expect(one.filter((l) => l.includes("formula changes"))).toEqual([]);
});

test("a rule a cell, forty of one pattern, is one line, which can go or be parted and else stays", async () => {
  const file = made({ Larder: [["Crock", "Held"], ...rows(2, 41, (r) => [`Cruet ${r}`, r])] }, (s) => {
    for (let r = 2; r <= 41; r++) s.conditional.push({ sqref: `B${r}`, formula: `B${r}>${r * 3}`, dxf: "good" });
    s.conditional.push({ sqref: "A2:A41", formula: 'A2="Ladle"', dxf: "good" });
  });
  const isMany = (l: string): boolean => l.startsWith("conditional B2:B41, 40 rules of one pattern: ");
  const by = (to: (l: string) => string[]) => folderSaved(file, { "format.md": (lines) => lines.flatMap((l) => (isMany(l) ? to(l) : [l])) });
  const held = (r: Awaited<ReturnType<typeof by>>): number => r.model.sheets[0]?.conditional.length ?? 0;
  const as = await by((l) => [l]);
  expect([as.text("format.md").split("\n").filter((l) => l.startsWith("conditional ")).length, held(as)]).toEqual([2, 41]);
  expect(held(await by(() => []))).toBe(1);
  expect(held(await by(() => ["conditional B2: light green fill, dark green font when B2>6"]))).toBe(2);
  const changed = await by((l) => [l.replace("B2:B41", "B2:B60")]);
  expect([held(changed), changed.not.length]).toEqual([41, 1]);
});

test("a no-break space shows as ⍽ and is written as the character, and a cell's own sign stands apart from it", async () => {
  const file = made({ Berths: [["Berth", `Depth${NBSP}m`, "Keeper"], [`Pier${NBSP}4 north`, 3, "Quince"], ["Pier 5 north", 4, "Medlar"], ["Pier 6 north", 5, "the sign ⍽"], [], [{ f: `SUBSTITUTE(A2,"${NBSP}"," ")`, v: "Pier 4 north" }]] }, (s) => s.notes.push({ ref: "C2", author: "Quince", text: `Ask at Quay${NBSP}2` }));
  const shown = await linesOf(file, "Berths");
  expect(shown).toEqual(expect.arrayContaining(["1 | Berth | Depth⍽m | Keeper", "2 | Pier⍽4 north | 3 | Quince", "  note on C2 by Quince: Ask at Quay⍽2", "4 | Pier 6 north | 5 | the sign \\⍽", 'A6: =SUBSTITUTE(A2,"⍽"," ") → Pier 4 north']));
  const r = await folderSaved(file, { "sheets/Berths.md": (lines) => lines.map((l) => l.replace("Pier⍽4 north", "Pier⍽4 south").replace("Pier 5", `Pier${NBSP}5`).replace("the sign \\⍽", "a sign \\⍽").replace('"⍽"," ")', '"⍽","-")')) });
  const held = (row: number, col: number): unknown => r.model.sheets[0]?.cells.get(row, col)?.input;
  expect([held(2, 1), held(3, 1), held(4, 3), held(6, 1)]).toMatchObject([{ s: `Pier${NBSP}4 south` }, { s: `Pier${NBSP}5 north` }, { s: "a sign ⍽" }, { text: `=SUBSTITUTE(A2,"${NBSP}","-")` }]);
});

test("a sheet full of no-break spaces shows them plain, says so once, and an edit beside them keeps them", async () => {
  const file = made({ Export: [["Lot", "Goods", "Crates"], ...rows(2, 151, (r) => [`Lot${NBSP}number${NBSP}${r}`, `Dried${NBSP}quince${NBSP}${r}`, r]), ["Lot number 3", `Whole medlar${NBSP}`, 1]] });
  const shown = await linesOf(file, "Export");
  expect(shown.filter((l) => l.startsWith("# 598 no-break spaces between words show here as plain ones"))).toHaveLength(1);
  expect(shown).toEqual(expect.arrayContaining(["9 | Lot number 9 | Dried quince 9 | 9", "3 | Lot⍽number⍽3 | Dried quince 3 | 3", "152 | Lot number 3 | 'Whole medlar⍽ | 1"]));
  const r = await folderSaved(file, { "sheets/Export.md": (lines) => lines.map((l) => l.replace("Dried quince 9 |", "Dried medlar 9 |")) });
  expect([1, 2].map((c) => r.model.sheets[0]?.cells.get(9, c)?.input)).toMatchObject([{ s: `Lot${NBSP}number${NBSP}9` }, { s: "Dried medlar 9" }]);
});

test("a sheet's file shows every digit the file holds, and a leading ' for what would read as something else", async () => {
  const lines = await linesOf(made({ Ledger: [["Account", "Balance", "Rate"], ["Cash", { v: 2566828.29, s: { numFmt: "#,##0" } }, { v: 0.12537, s: { numFmt: "0.0%" } }], ["007", "=sum", " two "], ["a → b", "| bar", "true"]] }), "Ledger");
  expect(lines.slice(-8)).toEqual(["B2: 2,566,828.29", "C2: 12.537%", "A3: 007", "B3: '=sum", "C3: ' two ", "A4: a → b", "B4: \\| bar", "C4: 'true"]);
});

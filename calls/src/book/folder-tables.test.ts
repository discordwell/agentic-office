// Tables and filter buttons made, widened, renamed and refused by the lines of a workbook's folder, and formulas by a table's names.
import { expect, test } from "vitest";
import { book, partsOf } from "../testing/book.ts";
import { folderSaved, type FolderSaved } from "../testing/folder.ts";
import { made, type Rows } from "../testing/sheets.ts";

const HIRES: Rows = [["Boat", "Hours", "Fee", "Total"], ["Gig", 2, 10, { f: "B2*C2", v: 20 }], ["Skiff", 3, 11, { f: "B3*C3", v: 33 }], ["Punt", 4, 12, { f: "B4*C4", v: 48 }]];
const LIST = made({ Hires: HIRES });
const TABLE = (await folderSaved(LIST, { "format.md": (l) => [...l, "A1:D4: table Hires"] })).file;
const typed = (file: Uint8Array, ...lines: string[]): Promise<FolderSaved> => folderSaved(file, { "sheets/Hires.md": (l) => [...l, ...lines] });
const format = (file: Uint8Array, ...lines: string[]): Promise<FolderSaved> => folderSaved(file, { "format.md": (l) => [...l, ...lines] });
/** The tables of a workbook, each with its cells and its columns, and the cells its filter buttons stand over. */
const tables = (r: FolderSaved): unknown[] => r.model.sheets.flatMap((s) => s.tables.map((t) => [t.name, r.lines("format.md").find((l) => l.endsWith(`table ${t.name}`))?.split(":").slice(0, 2).join(":"), t.columns.map((c) => c.name)]));
const buttons = (r: FolderSaved): string | undefined => /^# filter buttons on (\S+)/mu.exec(r.text(`sheets/${r.model.sheets[0]?.name}.md`))?.[1];

test("a table is made of a list, a year or a blank in its headings made text, and formulas read it by its names", async () => {
  const r = await format(made({ Hires: [["Boat", 2026, { f: "B1+1", v: 2027 }, " Fee "], ["Gig", 1, 2, 3], ["Skiff", 3, 4, 5]] }), "A1:D3: table Years");
  expect(tables(r)).toEqual([["Years", "A1:D3", ["Boat", "2026", "2027", "Fee"]]]);
  expect(["B1", "C1", "D1"].map(r.held)).toEqual(["2026", "2027", "Fee"]);
  const both = await folderSaved(LIST, { "format.md": (l) => [...l, "A1:D4: table"], "sheets/Hires.md": (l) => [...l, "F1: =SUM(Table1[Total])", "F2: =SUMPRODUCT(Table1[Hours],Table1[Fee])", 'F3: =SUMIFS(Table1[Total],Table1[Boat],"*i*")', "F4: =ROWS(Table1[#All])"] });
  expect(tables(both)).toEqual([["Table1", "A1:D4", ["Boat", "Hours", "Fee", "Total"]]]);
  expect(["F1", "F2", "F3", "F4"].map(both.result)).toEqual([101, 101, 53, 4]);
});

test("a table is not made with an empty heading, one twice, a name Excel reads as a cell, or over a part of a filter, nor taken off", async () => {
  const twice = made({ Hires: [["Boat", "Fee", "Fee"], ["Gig", 1, 2]] }), empty = made({ Hires: [["Boat", null, "Fee"], ["Gig", 1, 2]] });
  const refused = [await format(twice, "A1:C2: table"), await format(empty, "A1:C2: table"), await format(LIST, "A1:D4: table B2"), await format(TABLE, "C1:F4: table Late"), await format((await format(LIST, "A1:D4: filter")).file, "A1:C4: table Hires")];
  expect(refused.map((r) => [r.not.length, r.edits.length, r.model.sheets[0]?.tables.length])).toEqual([[1, 0, 0], [1, 0, 0], [1, 0, 0], [1, 0, 1], [1, 0, 0]]);
  const off = await folderSaved(TABLE, { "format.md": (l) => l.filter((x) => !x.includes(": table")) });
  expect([off.not.length, tables(off).length]).toEqual([1, 1]);
});

test("a column typed beside a table is named as text by a year over it, and one past a gap or named twice is none of the table", async () => {
  const r = await typed(TABLE, "E1: 2027", "E2: 1", "A7: =SUM(Hires[2027])");
  expect([tables(r), r.result("A7")]).toEqual([[["Hires", "A1:E4", ["Boat", "Hours", "Fee", "Total", "2027"]]], 1]);
  expect(tables(await typed(TABLE, "E1: Fee", "E2: 5", "G1: Note", "G2: x"))).toEqual([["Hires", "A1:D4", ["Boat", "Hours", "Fee", "Total"]]]);
});

test("a table's column renamed is renamed in every formula, and not to the name of another", async () => {
  const more = (await typed(TABLE, "G1: =SUM(Hires[Fee])")).file;
  const heading = (to: string) => folderSaved(more, { "sheets/Hires.md": (l) => l.map((x) => x.replace("| Hours | Fee |", to)) });
  expect((await heading("| Hours | Rate |")).held("G1")).toBe("=SUM(Hires[Rate])");
  const twice = await heading("| Hours | Hours |");
  expect([twice.not.length, tables(twice)]).toEqual([1, [["Hires", "A1:D4", ["Boat", "Hours", "Fee", "Total"]]]]);
});

test("a row of totals under a table is its totals row where the table is made over it, and its rows go in above it", async () => {
  const r = await folderSaved(LIST, { "sheets/Hires.md": (l) => [...l, "A5: Total", "D5: =SUM(D2:D4)"], "format.md": (l) => [...l, "A1:D5: table Hires"] });
  expect(r.text("sheets/Hires.md")).toContain("# table Hires on A1:D5, with a totals row\n");
  const more = await folderSaved(r.file, { "sheets/Hires.md": (l) => l.flatMap((x) => (x.startsWith("4 |") ? [x, "+ | Dory | 5 | 13"] : [x])) });
  expect([more.text("sheets/Hires.md").includes("# table Hires on A1:D6, with a totals row\n"), more.held("D6"), more.result("D6")]).toEqual([true, "=SUM(D2:D5)", 166]);
});

test("a formula by a table, a column or a row the workbook lacks is refused, and the lines beside it are written", async () => {
  const r = await typed(TABLE, "G1: =SUM(Nope[Fee])", "G2: =SUM(Hires[Feee])", "G3: =[@Fee]+1", "G9: =Hires[@Fee]", "G12: 5");
  expect([r.edits.length, r.held("G12")]).toEqual([1, 5]);
  expect(r.sent.refused.map((x) => x.reason.code).toSorted()).toEqual(["column_not_found", "formula_invalid", "formula_invalid", "name_unknown"]);
});

test("filter buttons are put on, grow, move and go by their line, and go over to a table made there with what they hide", async () => {
  const on = await format(LIST, "A1:D4: filter");
  expect([buttons(on), buttons(await typed(LIST, "# filter buttons on A1:B4"))]).toEqual(["A1:D4", "A1:B4"]);
  const to = (range: string, ...more: string[]) => folderSaved(on.file, { "sheets/Hires.md": (l) => [...l.flatMap((x) => (x.startsWith("# filter") ? (range === "" ? [] : [`# filter buttons on ${range}`]) : [x])), ...more] });
  expect([buttons(await to("A1:D6", "A5: Dory", "A6: Raft")), buttons(await to("B1:D4")), buttons(await to(""))]).toEqual(["A1:D6", "B1:D4", undefined]);
  const few = '<autoFilter ref="A1:B4"><filterColumn colId="1"><filters><filter val="4"/></filters></filterColumn></autoFilter>';
  const names = '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Results!$A$1:$B$4</definedName>';
  const hiding = book([{ name: "Results", rows: [["Round", "Points"], ["One", 4], ["Two", 6], ["Three", 4]], after: few }], names);
  const parts = partsOf((await format(hiding, "A1:B4: table Rounds")).file);
  expect(parts.get("/xl/tables/table1.xml")).toContain(few);
  expect(parts.get("/xl/worksheets/sheet1.xml")).not.toContain("<autoFilter");
  const moved = partsOf((await folderSaved(hiding, { "sheets/Results.md": (l) => l.map((x) => x.replace("A1:B4", "B1:B4")) })).file);
  expect(moved.get("/xl/worksheets/sheet1.xml")).toContain('<autoFilter ref="B1:B4"><filterColumn colId="0">');
});

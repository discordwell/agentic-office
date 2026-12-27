// ao check on a workbook whose rows a script moved while a name, a table, a link, a note, a hidden row or a group stayed on its numbers.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet, type XBook } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Line = readonly [net: string, crew: string, fee: number];
const LINES: readonly Line[] = Array.from({ length: 20 }, (_, k) => [`Net ${201 + k * 3}`, `Crew ${(k * 7) % 20}`, 40 + k * 3]);
const PUT_IN: readonly Line[] = [["Net 902", "Crew 31", 12], ["Net 905", "Crew 32", 14]];
/** Two lines put in after the fourth: the fifth, in row 6, goes to row 8. */
const grown: readonly Line[] = [...LINES.slice(0, 4), ...PUT_IN, ...LINES.slice(4)];

type Edit = (xml: string) => string;
const asIs: Edit = (xml) => xml;
/** Sheet "Nets", a line a net from row 2 on, its part's text changed by `edit`. */
function book(lines: readonly Line[], edit: Edit = asIs, names: XBook["names"] = [], table?: { readonly ref: string; readonly totals: boolean }, notes: Readonly<Record<string, string>> = {}): string {
  const s = new XSheet("Nets");
  for (const [ref, text] of Object.entries(notes)) s.notes.push({ ref, author: "Yard", text });
  if (table !== undefined) s.tables.push({ name: "NetList", ...table, columns: ["Net", "Crew", "Fee"].map((name) => ({ name })) });
  s.cols.push({ min: 1, max: 3, width: 14 });
  s.line(1, 1, [{ v: "Net" }, { v: "Crew" }, { v: "Fee" }]);
  for (const [k, l] of lines.entries()) s.line(k + 2, 1, l.map((v) => ({ v })));
  const file = bookFile("Nets.xlsx", [s], names);
  writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/worksheets/sheet1.xml", edit));
  return file;
}

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a name that stands for the rows where its cells stood", async () => {
  const fees = (last: number): XBook["names"] => [{ name: "Fees", formula: `Nets!$C$2:$C$${last}` }];
  expect(await findings(book(grown, asIs, fees(21)), book(LINES, asIs, fees(21)))).toEqual([
    '- sheet "Nets": rows moved, and the name "Fees" still stands for C2:C21, whose cells are C2:C23 now, so that what uses it reads the wrong ones. Have the name "Fees" stand for Nets!$C$2:$C$23.',
  ]);
  expect(await findings(book(grown, asIs, fees(23)), book(LINES, asIs, fees(21)))).toEqual([]);
});

it("leaves a name on the first place of a log whose newest entry came in on top", async () => {
  const log = (...days: readonly number[]): string => {
    const s = new XSheet("Log");
    s.line(1, 1, [{ v: "Day" }, { v: "Meter" }]);
    days.forEach((d, k) => s.line(k + 2, 1, [{ v: d }, { v: 9000 + d }]));
    return bookFile("Log.xlsx", [s], [{ name: "Latest", formula: "Log!$B$2" }]);
  };
  const stands = async (now: string, old: string): Promise<string[]> => (await findings(now, old)).filter((l) => l.includes("still stands for"));
  expect(await stands(log(60, 50, 40, 30, 20), log(50, 40, 30, 20))).toEqual([]);
  expect(await stands(log(15, 50, 40, 30, 20), log(50, 40, 30, 20))).toEqual([expect.stringContaining('Have the name "Latest" stand for Log!$B$3.')]);
});

it("counts the names past three in one line", async () => {
  const each: XBook["names"] = [10, 11, 12, 13, 14].map((r) => ({ name: `Fee_${r}`, formula: `Nets!$C$${r}` }));
  expect(await findings(book(grown, asIs, each), book(LINES, asIs, each))).toEqual([
    '- sheet "Nets": rows moved, and 5 names still stand for the cells they stood for, so that what uses them reads the wrong ones: "Fee_10" for C10, whose cell is C12 now. Have the name "Fee_10" stand for Nets!$C$12, have the name "Fee_11" stand for Nets!$C$13 and have the name "Fee_12" stand for Nets!$C$14, and the other 2 in the same way.',
  ]);
});

it("names a table that ends above its last rows, its totals row left out of its filter", async () => {
  const plain = { ref: "A1:C21", totals: false };
  expect(await findings(book(grown, asIs, [], plain), book(LINES, asIs, [], plain))).toEqual([
    '- sheet "Nets": rows moved, and the table "NetList" still stands for A1:C21, whose cells are A1:C23 now, so that what uses it reads the wrong ones. Make the table "NetList" A1:C23 (openpyxl: sheet.tables["NetList"].ref, and its autoFilter.ref the same).',
  ]);
  expect(await findings(book(grown, asIs, [], { ...plain, ref: "A1:C23" }), book(LINES, asIs, [], plain))).toEqual([]);
  const summed = { ref: "A1:C21", totals: true };
  expect((await findings(book(grown, asIs, [], summed), book(LINES, asIs, [], summed))).join("\n")).toContain('sheet.tables["NetList"].ref, and its autoFilter.ref A1:C22)');
});

const group = (...rows: readonly number[]): Edit => (xml) => rows.reduce((x, r) => x.replace(`<row r="${r}"`, `<row r="${r}" outlineLevel="1"`), xml);
it("names the groups of rows that stayed on their numbers", async () => {
  const old = book(LINES, group(9, 10, 11, 14, 15));
  expect(await findings(book(grown, group(9, 10, 11, 14, 15)), old)).toEqual([
    '- sheet "Nets": rows moved, and their groups went by number: rows 12 to 13 and 16 to 17 are out of their group, and rows 9 to 10 and 14 to 15, which were not, are in one. Group rows 11 to 13 and 16 to 17, with the new ones that belong there, and take rows 9 to 10 and 14 to 15 out (openpyxl: sheet.row_dimensions[...].outlineLevel = 1).',
  ]);
  expect(await findings(book(grown, group(11, 12, 13, 16, 17)), old)).toEqual([]);
  expect(await findings(book(LINES, group(9, 10)), old)).toEqual([]);
});

const hide = (...rows: readonly number[]): Edit => (xml) => rows.reduce((x, r) => x.replace(`<row r="${r}"`, `<row r="${r}" hidden="1"`), xml);

it("names rows that hide other lines than they did, and none where they went with their lines", async () => {
  expect(await findings(book(grown, hide(3, 10, 11)), book(LINES, hide(3, 10, 11)))).toEqual([
    '- sheet "Nets": rows moved, and which are hidden went by number: what was hidden shows now in rows 12 to 13, and rows 10 to 11, which showed, are hidden. Hide rows 12 to 13 and show rows 10 to 11.',
  ]);
  expect(await findings(book(grown, hide(3, 12, 13)), book(LINES, hide(3, 10, 11)))).toEqual([]);
});

const link = (...cells: readonly string[]): Edit => (xml) =>
  xml.replace("</sheetData>", `</sheetData><hyperlinks>${cells.map((c, k) => `<hyperlink ref="${c}" location="Nets!C${k + 5}"/>`).join("")}</hyperlinks>`);

it("names links that hang on other words than theirs", async () => {
  expect(await findings(book(grown, link("A3", "A10")), book(LINES, link("A3", "A10")))).toEqual([
    '- sheet "Nets": rows moved and left a link where it was: the one of "Net 225" is on A10, and these words stand in A12 now. Put the link on the cell of its words (after openpyxl\'s insert_rows or delete_rows: cell.hyperlink.ref = cell.coordinate for each cell with a link).',
  ]);
  expect(await findings(book(grown, link("A3", "A12")), book(LINES, link("A3", "A10")))).toEqual([]);
  const sorted = LINES.toSorted((a, b) => b[2] - a[2]);
  expect(await findings(book(sorted, link("A3", "A10")), book(LINES, link("A3", "A10")))).toEqual([
    expect.stringContaining('rows moved and left 2 links where they were: the one of "Net 204" is on A3, and these words stand in A20 now.'),
  ]);
});

it("names notes that hang on another line than the one they were written of, after a sort too", async () => {
  const noted = (lines: readonly Line[], notes: Readonly<Record<string, string>>): string => book(lines, asIs, [], undefined, notes);
  const old = noted(LINES, { A3: "Dyed in May", C10: "Paid twice" });
  expect(await findings(noted(grown, { A3: "Dyed in May", C10: "Paid twice" }), old)).toEqual([
    '- sheet "Nets": rows moved and left a note where it was: "Paid twice" was written of "Net 225" and is on "Net 219" now, in C10, while its line stands at C12. Put the note on the cell of its own line (openpyxl: set cell.comment on the new cell and None on the old one).',
  ]);
  expect(await findings(noted(grown, { A3: "Dyed in May", C12: "Paid twice" }), old)).toEqual([]);
  const sorted = LINES.toSorted((a, b) => b[2] - a[2]);
  expect(await findings(noted(sorted, { A3: "Dyed in May", C10: "Paid twice" }), old)).toEqual([expect.stringContaining('rows moved and left 2 notes where they were: "Dyed in May" was written of "Net 204" and is on "Net 255" now, in A3, while its line stands at A20.')]);
});

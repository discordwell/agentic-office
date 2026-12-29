// A sheet written as a list in a text file: every value in full and plain, or as its cell shows it, and what the list cannot hold or a program would change is told.
import { expect, test } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core/opc";
import { readWorkbook } from "@agentic-office/service/core/sml";
import { made, type Rows } from "../../../../../calls/src/testing/sheets.ts";
import { gridNotes, gridOf, listBytes, readSheetAsk, unlike } from "./index.ts";

const as = (v: number, numFmt: string): Rows[number][number] => ({ v, s: { numFmt } });
const STOCK = made({ Stock: [
  ["Code", "Item", "Price", "In all", "Share", "Seen", "Open for", "Size"],
  ["0073", 'Shackle, 1/2" bow', as(1234.5678, '"£"#,##0.00'), { f: "C2*2", v: 2469.1356, s: { numFmt: "#,##0" } }, as(0.125, "0%"), as(46146, "d mmm yyyy"), as(1.5625, "[h]:mm"), "1-2"],
  ["0074", "Rope,\n40 m", 0.1 + 0.2, { f: "C3/0", v: { error: "#DIV/0!" } }, null, as(46147.375, "d mmm yyyy h:mm"), null, "=A1"],
] }, (s) => s.hiddenRows.add(3));

/** The list made of the sheet with these settings, its bytes, what does not read back from them as the sheet's, and what is said beside. */
function list(words = ""): { text: string; wrong: string[] | null; notes: string } {
  const [opened, ask] = [openPackage(STOCK, DEFAULT_LIMITS, ["spreadsheet"]), readSheetAsk(words)];
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  const sheet = read?.ok === true ? read.model.sheets[0] : undefined;
  if (read?.ok !== true || sheet === undefined || "why" in ask) throw new Error(words);
  const grid = gridOf(read.model, sheet, ask);
  if (grid === null) return { text: "", wrong: null, notes: "" };
  const separator = ask.separator ?? "comma", bytes = listBytes(grid, separator);
  const notes = gridNotes({ model: read.model, sheet, grid, ask, separator, bytes }, (setting) => `<${setting}>`, "<back>");
  return { text: new TextDecoder("utf-8", { ignoreBOM: true }).decode(bytes), wrong: unlike(bytes, grid, separator, (row, col) => `${row},${col}`), notes: notes.join("\n") };
}
const HEAD = "Code,Item,Price,In all,Share,Seen,Open for,Size";

test("each value is written in full, a day in the one form that reads one way, a code with its zeros, and reads back as the sheet's", () => {
  const r = list();
  expect(r.text.split("\r\n")).toEqual([`\uFEFF${HEAD}`, '0073,"Shackle, 1/2"" bow",1234.5678,2469.1356,0.125,2026-05-04,37:30,1-2', '0074,"Rope,\n40 m",0.3,#DIV/0!,,2026-05-05 09:00,,=A1', ""]);
  expect(r.wrong).toEqual([]);
});

test("the settings after its name write it as the cells show it, without what is hidden, of some cells, and cut otherwise", () => {
  const cases: readonly (readonly [string, string])[] = [
    ["as shown · without hidden", `${HEAD}\r\n0073,"Shackle, 1/2"" bow","£1,234.57","2,469",13%,4 May 2026,37:30,1-2`],
    ["cells A1:A3 · tab", "Code\r\n0073\r\n0074"], ["cells C2:D2 · semicolon · decimal comma", "1234,5678;2469,1356"], ["cells K1:L4", ""],
  ];
  for (const [words, text] of cases) expect(list(words).text.replace("\uFEFF", "").trimEnd()).toBe(text);
  expect(readSheetAsk("as printed")).toHaveProperty("why");
});

test("what the list loses, what of it is hidden in the sheet, an error in it and the words Excel would change are told", () => {
  const { notes } = list();
  for (const said of [/2 formulas/u, /hides row 3/u, /D3 #DIV\/0!/u, /"0073" to 73/u, /"1-2" into a date/u, /H3 "=A1"/u, /<as shown>/u, /<without hidden>/u]) expect(notes).toMatch(said);
  expect(list("as shown · without hidden").notes).toMatch(/Left out.*row 3/u);
});

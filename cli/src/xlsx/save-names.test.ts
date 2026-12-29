// What a save of a workbook names: what its lines took out or left as it was, the dates no source gives, texts cut off, and where a cell reads now.
import { readFileSync } from "node:fs";
import { afterEach, expect, test } from "vitest";
import { made, rows, withPart } from "../../../calls/src/testing/sheets.ts";
import { removeCopies } from "../testing/files.ts";
import { saved, savedAgain, type Edits, type Saved } from "../testing/receipt.ts";

afterEach(removeCopies);
const LOG = made({ Log: [["Boat", "Hours", "Fee", "Sent"], ...rows(2, 9, (r) => [`Boat ${r}`, r * 10, r])], "Old rates": [["Rate for skiffs", 5]] }, (s) => {
  s.notes.push({ ref: "A2", author: "Bea Lin", text: "checked" }, { ref: "A3", author: "Bea Lin", text: "asked" });
  s.hyperlinks.push({ ref: "A4", display: "Boat 4", target: "https://boats.example/4" }, { ref: "A5", display: "Boat 5", target: "https://boats.example/5" });
  s.conditional.push({ sqref: "B2:B9", formula: "B2>40", dxf: "alert" });
});
const typed = (...lines: string[]): Edits => ({ "sheets/Log.md": (l) => [...l, ...lines] });
const missing = (r: Saved, ...words: RegExp[]): string[] => words.filter((w) => !w.test(r.receipt)).map(String);

test("each line taken out is named: a row, a note, a link, a rule and a sheet, and a changed one with what it says now", async () => {
  const r = await saved(LOG, {
    "sheets/Log.md": (l) => l.filter((x) => !/^7 \||note on A2|link on A5/u.test(x)).map((x) => x.replace("boats.example/4", "boats.example/44").replace("asked", "asked again")),
    "format.md": (l) => l.filter((x) => !x.startsWith("conditional")),
    "book.md": (l) => l.filter((x) => !x.includes("Old rates")),
  });
  expect(missing(r, /row 7 deleted/u, /note on A2 deleted/u, /note on A3 changed/u, /link on A4 changed: .*44/u, /link on A5 taken off/u, /conditional B2:B9: .* removed/u, /Old rates removed/u)).toEqual([]);
  const s = r.model.sheets[0];
  expect([r.model.sheets.length, s?.notes.map((n) => n.text), s?.conditional.length]).toEqual([1, ["asked again"], 0]);
});

test("words of a deleted sheet that the file still holds are named with their part, and a sheet that left none is said so", async () => {
  const out: Edits = { "book.md": (l) => l.filter((x) => !x.includes("Old rates")) };
  const left = await saved(withPart(LOG, "/docProps/core.xml", (x) => x.replace("<dc:title>Made", "<dc:title>Rate for skiffs")), out);
  expect(missing(left, /deleted sheet Old rates .*"Rate for skiffs" in \/docProps\/core\.xml/u)).toEqual([]);
  expect(missing(await saved(LOG, out), /deleted sheet Old rates .*none/u)).toEqual([]);
});

test("a line that asks for what is so already is said to change nothing", async () => {
  const r = await saved(LOG, typed("sort by Boat", "D2: x"));
  expect([r.exit, missing(r, /sort by Boat: no change/u)]).toEqual([0, []]);
});

test("the dates a save wrote that the file gives nowhere are a line a date, and a column of them one line from the first to the last", async () => {
  const r = await saved(LOG, typed("D2: 2031-06-09", "D3: 2031-06-11", "D4: 2031-06-10", "F2: due on 4 May 2029", "F3: Boat 3"));
  expect(r.under("Dates this save wrote that the file gives nowhere, each to check against the request:")).toEqual([expect.stringMatching(/Log!D2:D4: 3 .*"2031-06-09" to "2031-06-11"/u), expect.stringMatching(/Log!F2: "4 May 2029"/u)]);
});

test("texts cut off in one column are one line with the width that shows them all, and a merged title one of its own", async () => {
  const r = await saved(LOG, typed("merge F1:G1", "F1: The hours of every boat of the yard that went out in May", ...[2, 3, 4, 5, 6].map((k) => `F${k}: The hours of boat ${k} that went out`), "G2:G6: 1"));
  expect(r.under("Cut off in print now:")).toEqual([expect.stringMatching(/column F: F2, F3, F4 and 2 more.* width 29 /u), expect.stringMatching(/Log F1 .*F:G/u)]);
});

test("a cell typed on a line of its own that a row's line takes in is said to read there now", async () => {
  const r = await saved(LOG, typed("E2: sent", "E3: lost"));
  expect([missing(r, /E2, E3 now read in their rows' lines in the block A1:E9/u), r.lines("sheets/Log.md")[2]]).toEqual([[], "2 | Boat 2 | 20 | 2 |  | sent"]);
});

test("formulas with no value stored are said by reason, a function that is not worked out here with its cells", async () => {
  const r = await saved(LOG, typed('F2:F3: =CUBEVALUE("x","y")', 'G2: =IF(ISNUMBER(SEARCH({"G","u"},A2)),1,0)', "H2: =G2+1"));
  expect(missing(r, /^4 formula cells hold no stored value now: /mu, /Log!F2, Log!F3: [^;]*CUBEVALUE/u, /Log!G2: SEARCH/u, /Log!H2: [^;]*Log!G2/u)).toEqual([]);
});

test("a chart in the place of one the same save takes out lies over nothing, and one over a chart that stands is said by their numbers in the saved file", async () => {
  const chart = (title: string, at: string): string => `chart: column "${title}" · at ${at} · categories A2:A9 · series B2:B9 named B1`;
  const first = await saved(LOG, { "charts.md": (l) => [...l.filter((x) => x !== "(no charts)"), "## Log", chart("Hours", "G2:L15"), chart("By boat", "G20:L34")] });
  const now = (at: string): Edits => ({ "charts.md": (l) => [...l.filter((x) => !x.startsWith("chart 1:")), chart("Anew", at)] });
  const instead = await saved(new Uint8Array(readFileSync(first.path)), now("G2:L15"));
  expect([instead.model.sheets[0]?.charts.map((c) => c.title), instead.receipt.includes("lies over")]).toEqual([["By boat", "Anew"], false]);
  expect((await savedAgain(first.path, now("G22:L36"))).receipt).toMatch(/Log chart 2 "Anew" at G22:L36 lies over chart 1 "By boat"/u);
});

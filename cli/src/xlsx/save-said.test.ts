// What a save of a workbook says beside the lines it wrote: what they came to, what they moved, and what to look at again.
import { afterEach, expect, test } from "vitest";
import { made, rows, type Rows } from "../../../calls/src/testing/sheets.ts";
import { removeCopies } from "../testing/files.ts";
import { saved, type Edits, type Saved } from "../testing/receipt.ts";

afterEach(removeCopies);
const HIRES: Rows = [["Boat", "Hours", "Fee", "Sum"], ...rows(2, 6, (r) => [`Boat ${r}`, r, r * 10, { f: `B${r}*C${r}`, v: r * r * 10 }]), ["Total", { f: "SUM(B2:B6)", v: 20 }, { f: "SUM(C2:C6)", v: 200 }, { f: "SUM(D2:D6)", v: 900 }]];
const LOG = made({ Log: HIRES }, (s) => s.cols.push({ min: 1, max: 4, width: 14 }));
const typed = (...lines: string[]): Edits => ({ "sheets/Log.md": (l) => [...l, ...lines] });
const changed = (from: string, to: string): Edits => ({ "sheets/Log.md": (l) => l.map((x) => x.replace(from, to)) });
/** Whether the receipt has each of these words. */
const has = (r: Saved, ...words: string[]): string[] => words.filter((w) => !r.receipt.includes(w));

test("the figures a changed cell moved are named with what they were and are, totals first", async () => {
  const r = await saved(LOG, changed("| 2 | 20 |", "| 3 | 20 |"));
  expect(r.under("Other formula cells worked out again:")).toEqual([expect.stringMatching(/ 3 .*Log!B7 20 → 21 .*Log!D7 900 → 920 .*Log!D2 40 → 60 /u)]);
});

test("a formula's line says what its cells came to, one like the row above goes on from it, and cells alike are one line", async () => {
  const r = await saved(LOG, typed('F2:F6: =IF(B2>4,"late","")', "G2: =C2/2", "G3: =C3/2", "H2:H6: x"));
  expect(r.receipt.split("\n").filter((l) => /^- sheets\/Log\.md/u.test(l))).toEqual([
    expect.stringMatching(/G2 \(empty\) → =C2\/2/u), expect.stringMatching(/G3 \(empty\) → .*G2/u), expect.stringMatching(/H2:H6 \(empty\) → x/u), expect.stringMatching(/F2:F6 .*"Hours".*3 show "", 2 show "late"/u),
  ]);
});

test("a result other than the line gives after its arrow, and one that comes to 0 for want of a match, is one to check", async () => {
  const r = await saved(LOG, typed("F2: =B2*2 → 5", 'F3: =SUMIF(A2:A6,"none",B2:B6)', "F4: =B4*2 → 8"));
  expect(r.under("Results to check:")).toEqual([expect.stringMatching(/Log!F2 .*4.*5/u), expect.stringMatching(/Log!F3 .*0/u)]);
});

test("an error a line makes is said with each cell that shows it", async () => {
  const r = await saved(LOG, typed("F2: =B2/0", "F3: =F2+1"));
  expect([/show an error: .*Log!F2 #DIV\/0!/u.test(r.receipt), r.result("F3")]).toEqual([true, "#DIV/0!"]);
});

test("a line that is refused stays as it was typed, others like it are counted with it, and what reads its cell is named", async () => {
  const r = await saved(LOG, typed("F2: =NOPE(B2)", "F3: =NOPE(B3)", "F4: =NOPE(B4)", "F5: =NOPE(B5)", "G2: =SUM(", "H2: =F2+1"));
  expect([r.exit, r.held("H2"), r.held("F2")]).toEqual([1, "=F2+1", null]);
  expect(r.under("Not written, to fix:")).toEqual([expect.stringMatching(/F2 .*NOPE/u), expect.stringMatching(/F3:F5, lines \d+ to \d+ \(3\)/u), expect.stringMatching(/G2 .*=SUM\(/u), expect.stringMatching(/H2 =F2\+1 .* reads F2/u)]);
  expect(r.lines("sheets/Log.md").filter((l) => /^[F-G]\d: /u.test(l))).toEqual(["F2: =NOPE(B2)", "G2: =SUM(", "F3: =NOPE(B3)", "F4: =NOPE(B4)", "F5: =NOPE(B5)"]);
});

test("a text cut off and a number shown as ### are said with the width that shows them, and the save widens for a number", async () => {
  const long = await saved(LOG, changed("Boat 3 |", "The very long name of a boat |"));
  expect(long.under("Cut off in print now:")).toEqual([expect.stringMatching(/A3.* width 26 .*A 26/u)]);
  const wide = await saved(LOG, { ...changed("| 2 | 20 |", "| 2 | 123456789012.5 |"), "format.md": (l) => [...l, "C2: number #,##0.00"] });
  expect([wide.lines("format.md").find((l) => l.startsWith("widths")), has(wide, "Log column C widened from 14 to 18")]).toEqual(["widths: A:B 14 · C 18 · D 14", []]);
  const narrow = await saved(made({ Log: [["Boat", "Fee"], ["Gig", 1234567.5]] }), { "format.md": (l) => [...l, "widths: B 4", "B2: number #,##0.00"] });
  expect(narrow.under("Cut off in print now:")).toEqual([expect.stringMatching(/B2.*###.* 1[23]\b/u)]);
});

test("a wrapped text makes its row as tall as it needs, and a height set by hand stays", async () => {
  const text = "the rope was cut and tied again at the second thwart";
  const file = made({ Log: [["Boat", "Note"], ["Gig", text], ["Punt", text]] }, (s) => { s.cols.push({ min: 2, max: 2, width: 60 }); });
  const r = await saved(file, { "format.md": (l) => [...l.map((x) => x.replace("B 60", "B 20")), "heights: 3 18", "B2:B3: wrap"] });
  expect([r.model.sheets[0]?.rows.get(2)?.size, r.model.sheets[0]?.rows.get(3)?.size, has(r, "row 2 made 45 pt tall")]).toEqual([45, 18, []]);
});

test("a row that leaves empty what its table fills, that says again what a row says, and that a total leaves out are each named", async () => {
  const put = await saved(LOG, { "sheets/Log.md": (l) => l.flatMap((x) => (x.startsWith("6 |") ? [x, "+ | Skiff | 9 | "] : [x])) });
  expect(put.under("Left empty in a row this save wrote:")).toEqual([expect.stringMatching(/row 7.* C7 .*"Fee"/u)]);
  const day = (n: number) => ({ v: 46400 + n, s: { numFmt: "yyyy-mm-dd" } });
  const papers = made({ Log: [["Group", "Body", "Paper", "Sent"], ...["Quince Rowers", "Medlar Rowers", "Damson Sails"].flatMap((b, k): Rows => [["Boats", b, "Yearly report", day(k)], ["Boats", b, "Spending plan", day(k)]])] });
  const again = await saved(papers, typed("+ | Boats | Medlar Rowers | Spending plan | 2027-01-29"));
  expect(again.under("Much like what the table holds already, each to check:")).toEqual([expect.stringMatching(/row 8 .*row 5.*"Sent".*2027-01-29/u)]);
  const lookup = made({ Log: [["Boat", "Hours"], ["Gig", 2], ["Punt", 3]], Sums: [[{ f: "SUM(Log!B2:B3)", v: 5 }]] });
  const over = await saved(lookup, { "sheets/Log.md": (l) => [...l, "A4: Raft", "B4: 6"] });
  expect([over.result("Sums!A1"), over.under("New rows a formula leaves out:")]).toEqual([5, [expect.stringMatching(/row 4 .*Sums!A1.*Log!B2:B4/u)]]);
});

test("a date the workbook gives nowhere, a wrong day of the week, and a value its drop-down does not offer are each to check", async () => {
  const r = await saved(LOG, typed("F9: Paid on Monday 4 May 2027", "A10: 2027-06-04", "A11: 2027-06-05", "A12: 2027-06-06"));
  expect(r.under("Dates this save wrote that the file gives nowhere, each to check against the request:")).toEqual([expect.stringMatching(/F9.*4 May 2027/u), expect.stringMatching(/A10:A12.*2027-06-04.*2027-06-06/u)]);
  expect(has(r, "4 May 2027 is a Tuesday")).toEqual([]);
  const list = made({ Log: [["Boat", "State"], ["Gig", "in"], ["Punt", "out"], ["Raft", "in"]] }, (s) => { s.validations.push({ sqref: "B2:B9", type: "list", formula1: '"in,out"' }); });
  expect(has(await saved(list, changed("Gig | in", "Gig | gone")), "Log!B2 took gone", "in, out")).toEqual([]);
});

test("a text too faint on its fill, a filter that stops short of a new row, and a freeze taller than a screen are said with the way out", async () => {
  expect(has(await saved(LOG, { "format.md": (l) => [...l, "A2:B2: fill 1F3864"] }), "Log!A2:B2", "contrast 1.8 to 1")).toEqual([]);
  const filter = made({ Log: [["Boat", "Hours"], ["Gig", 2], ["Punt", 3]] }, (s) => { s.autoFilter = "A1:B3"; });
  expect(has(await saved(filter, typed("A4: Raft", "B4: 5")), "`# filter buttons on A1:B4`")).toEqual([]);
  const tall = made({ Log: [["Boat", "Hours"], ...rows(2, 90, (r) => [`Boat ${r}`, r])] });
  expect(has(await saved(tall, { "book.md": (l) => l.map((x) => x.replace("1. Log", "1. Log · frozen at A60")) }), "` · frozen at A2`")).toEqual([]);
});

test("a new colour rule says which cells it colours, a note whose it is, and a sheet renamed or copied what still names it", async () => {
  expect(has(await saved(LOG, { "format.md": (l) => [...l, "conditional B2:B6: red when B2>4"] }), "2 of its 5 cells", "B5 and B6")).toEqual([]);
  expect(has(await saved(LOG, typed("note on B2: seen twice")), "note on B2 added, by Ann Teal")).toEqual([]);
  const named = made({ Log: [["Gig", { f: 'HYPERLINK("#Rates!A1","Rates")', v: "Rates" }]], Rates: [[2]] });
  expect(has(await saved(named, { "book.md": (l) => l.map((x) => x.replace("2. Rates", "2. Prices")) }), "Log!B1 still names Rates")).toEqual([]);
  const april = made({ April: [["Takings of April"], ["Gig", 2], ["Punt", 3]] });
  const copy = await saved(april, { "book.md": (l) => [...l, "2. May · copy of April"] });
  expect(copy.under("Sheets copied:")).toEqual([expect.stringContaining("May"), expect.stringMatching(/A1.*Takings of April/u)]);
});

test("a save of lines that ask for what the file holds writes nothing, and one that says so of the rest leaves it byte for byte", async () => {
  const none = await saved(LOG, typed("A2: Boat 2"));
  expect([none.exit, /^Nothing written/u.test(none.receipt), none.model.sheets[0]?.cells.get(2, 1)?.input]).toEqual([0, true, { kind: "text", s: "Boat 2" }]);
});

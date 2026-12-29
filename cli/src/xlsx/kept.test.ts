// A line a save does not write stays in the folder as it was typed, for the next save, or the receipt quotes it whole to write again.
import { afterEach, expect, test } from "vitest";
import { made, rows, type Rows } from "../../../calls/src/testing/sheets.ts";
import { removeCopies } from "../testing/files.ts";
import { OUT_OF_TIME, saved, savedAgain, type Edits, type Saved } from "../testing/receipt.ts";

afterEach(removeCopies);
const DABS: Rows = [["Dabs a pail", 12], [], ["Skiff", "Landed", "Heft"], ...rows(4, 8, (r) => [`Skiff ${r}`, { f: "$B$1*4", v: 48 }, { f: `IF(B${r}>47,"full","thin")`, v: "full" }])];
const LOG = made({ Log: DABS, Rates: [["Rate", 5]] }, (s) => {
  s.chart = { title: "Landed", from: [5, 2], to: [9, 14], series: [{ name: "Log!$B$3", cat: "Log!$A$4:$A$8", val: "Log!$B$4:$B$8" }], cache: [], fill: "4472C4" };
});
const typed = (...lines: string[]): Edits => ({ "sheets/Log.md": (l) => [...l, ...lines] });
const changed = (...pairs: (readonly [string, string])[]): Edits => ({ "sheets/Log.md": (l) => l.map((x) => pairs.reduce((t, [a, b]) => t.replace(a, b), x)) });
const TO_FIX = "Not written, to fix:";
const line = (r: Saved, file: string, start: string): string | undefined => r.lines(file).find((l) => l.startsWith(start));

test("a refused line of a row shows what its cells come to now, at the number its row has now, and saves without a word once mended", async () => {
  const r = await saved(LOG, changed(["B1: 12", "B1: 11"], ["4 | Skiff 4 | → 48 | → full", '4 | Skiff 4 | → 48 | ="is "&F(B4>47)\n+ | Skiff new'], ["6 | Skiff 6 | → 48 | → full", "6 | Skiff 6 | → 48 | =F("]));
  expect([r.exit, line(r, "sheets/Log.md", "4 |"), line(r, "sheets/Log.md", "7 |")]).toEqual([1, '4 | Skiff 4 | → 44 | ="is "&F(B4>47)', "7 | Skiff 6 | → 44 | =F("]);
  const again = await savedAgain(r.path, changed(["&F(B4>47)", '&IF(B4>47,"full","thin")'], ["=F(", "x"]));
  expect([again.exit, again.under("Results to check:"), again.result("C4"), again.result("C7")]).toEqual([0, [], "is thin", "x"]);
});

test("a value typed after an arrow in a line that is kept stays, and the next save says the cell shows another", async () => {
  const r = await saved(LOG, changed(["5 | Skiff 5 | → 48 | → full", "5 | Skiff 5 | → 99 | =F("]));
  expect(line(r, "sheets/Log.md", "5 |")).toBe("5 | Skiff 5 | → 99 | =F(");
  expect((await savedAgain(r.path, changed(["=F(", "x"]))).under("Results to check:")).toEqual([expect.stringMatching(/Log!B5 .*48.*99/u)]);
});

test("a second line for a row or a cell is not read, and stays after the first", async () => {
  const r = await saved(LOG, typed("4 | Skiff four | 3 | full", "A1: Dab", "D3: More"));
  expect([r.exit, r.held("A1"), r.held("A4"), r.held("D3"), r.under(TO_FIX).length]).toEqual([1, "Dabs a pail", "Skiff 4", "More", 2]);
  const l = r.lines("sheets/Log.md");
  expect([l.indexOf("A1: Dab") - l.indexOf("A1: Dabs a pail"), l.at(-1)]).toEqual([1, "4 | Skiff four | 3 | full"]);
});

test("a new sheet is made of the lines it takes and keeps the others, and one that is not made keeps its whole file", async () => {
  const r = await saved(LOG, { "book.md": (l) => [...l, "New"], "sheets/New.md": () => ["A1: Winnowed", "A2: =Log!B1*2", "A3: =", "B3: =SUM("] });
  expect([r.exit, r.lines("sheets/New.md")]).toEqual([1, ["A1: Winnowed", "A2: =Log!B1*2 → 24", "A3: =", "B3: =SUM("]]);
  const mended = await savedAgain(r.path, { "sheets/New.md": (l) => l.map((x) => (x === "A3: =" ? "A3: =A2+1" : x === "B3: =SUM(" ? "B3: =SUM(A2,1)" : x)) });
  expect([mended.exit, mended.lines("sheets/New.md").slice(2)]).toEqual([0, ["A3: =A2+1 → 25", "B3: =SUM(A2,1) → 25"]]);
  const not = await saved(LOG, { "book.md": (l) => [...l, "Ne[w"], "sheets/Ne[w.md": () => ["A1: Winnowed"] });
  expect([not.exit, not.lines("sheets/Ne[w.md"), not.lines("book.md").at(-1), not.model.sheets.length]).toEqual([1, ["A1: Winnowed"], "Ne[w", 2]);
});

test("a sheet whose rows go while a line for them cannot be written waits whole, and its lines all stay", async () => {
  const lines = ["delete row 7", "A5: Mop", "B5: =F(", "D3: More"];
  const r = await saved(LOG, typed(...lines));
  expect([r.exit, r.held("A5"), r.held("D3"), r.held("A7"), r.lines("sheets/Log.md").slice(-4)]).toEqual([1, "Skiff 5", null, "Skiff 7", lines]);
});

test("a look, a rule and a chart's line that are refused stay under their sheet beside what the save wrote, till they are mended or taken out", async () => {
  const looks = ["A1:B1: bold · align justify", "A2: like None!B5", "validation B4:B8: takes one of"];
  const r = await saved(LOG, { ...typed("D3: More"), "format.md": (l) => [...l, "## Log", ...looks, "## Rates", "A1: italic"], "charts.md": (l) => l.map((x) => x.replace("series Log!", "series None!")) });
  expect([r.exit, r.lines("format.md").slice(0, 4), r.held("D3")]).toEqual([1, ["## Log", ...looks], "More"]);
  expect(line(r, "charts.md", "chart 1:")).toContain("series None!B4:B8");
  const again = await savedAgain(r.path, { "charts.md": (l) => l.map((x) => x.replace("series None!", "series Log!")) });
  expect([again.exit, again.under(TO_FIX).length, again.lines("format.md").slice(0, 4)]).toEqual([1, 3, ["## Log", ...looks]]);
  const out = await savedAgain(r.path, { "format.md": (l) => l.filter((x) => !looks.slice(1).includes(x)).map((x) => x.replace(" · align justify", "")) });
  expect([out.exit, out.lines("format.md")]).toEqual([0, ["## Log", "A1:B1: bold", "## Rates", "A1: italic"]]);
});

test("a new chart's line that is refused beside one that is written stays as a new chart's, and draws over none once mended", async () => {
  const chart = (n: string, title: string, at: string, sheet: string): string => `chart${n}: line "${title}" · at ${at} · categories A4:A8 · series ${sheet}B4:B8 named B3`;
  const r = await saved(LOG, { "charts.md": (l) => [...l, chart(" 2", "Kept", "F16:J28", "None!"), chart(" 3", "Drawn", "F30:J42", "")] });
  const titles = (x: Saved): (string | undefined)[] => x.lines("charts.md").slice(1).map((l) => /^chart[^"]*"([^"]*)"/u.exec(l)?.[1]);
  expect([r.exit, titles(r).toSorted(), r.lines("charts.md").find((l) => l.includes("Kept"))]).toEqual([1, ["Drawn", "Kept", "Landed"], expect.stringContaining("series None!B4:B8")]);
  const again = await savedAgain(r.path, { "charts.md": (l) => l.map((x) => x.replace("None!", "")) });
  expect([again.exit, titles(again).toSorted()]).toEqual([0, ["Drawn", "Kept", "Landed"]]);
});

test("a refused look of a sheet whose rows the save moved is quoted whole and not kept, as its cells may be others now", async () => {
  const r = await saved(LOG, { ...typed("insert 1 row after 2", "A3: Mop"), "format.md": (l) => [...l, "## Log", "A5: like None!B5"] });
  expect([r.exit, line(r, "format.md", "A5: like"), r.under(TO_FIX)]).toEqual([1, undefined, [expect.stringContaining("under ## Log: A5: like None!B5")]]);
});

test("a save whose time runs out keeps each line that names its own cell and quotes the others, and a save again writes what it kept", async () => {
  const file = made({ Log: [["Boat", "Hours", "Fee"], ...rows(2, 9, (r) => [`Boat ${r}`, r * 10, r])] });
  const r = await saved(file, {
    "book.md": (l) => [...l.map((x) => x.replace("1. Log", "1. Trips")), "Extra"],
    "sheets/Log.md": (l) => [...l.flatMap((x) => (x.startsWith("4 |") ? [x, "+ | New | 7 | 8"] : x.startsWith("7 |") ? [] : [x])), "A11: total", "insert 1 row after 8", "9 | Under | 1 | 2"],
    "format.md": (l) => [...l, "## Log", "A2:C2: italic", "A9:C9: bold"],
  }, OUT_OF_TIME);
  const quoted = r.under(TO_FIX).map((l) => /^- \S+ line \d+(?:, now \d+)?: (?:as you wrote it, under ## Log: )?(.*?): not written.*?(write it again|take it out again|stays in the folder)/u.exec(l)?.slice(1));
  expect([r.exit, quoted]).toEqual([1, [
    ["+ | New | 7 | 8", "write it again"], ["7 | Boat 7 | 70 | 7", "take it out again"], ["A11: total", "stays in the folder"], ["insert 1 row after 8", "write it again"],
    ["9 | Under | 1 | 2", "write it again"], ["A2:C2: italic", "stays in the folder"], ["A9:C9: bold", "write it again"],
  ]]);
  expect([r.lines("sheets/Trips.md").at(-1), r.lines("format.md").slice(0, 2), r.held("A7"), r.held("A9")]).toEqual(["A11: total", ["## Trips", "A2:C2: italic"], "Boat 7", "Boat 9"]);
  const again = await savedAgain(r.path, {});
  expect([again.exit, again.held("A11"), again.model.sheets.map((s) => s.name)]).toEqual([0, "total", ["Trips", "Extra"]]);
});

test("a save whose time runs out writes its formulas with no value stored, and says so", async () => {
  const r = await saved(LOG, typed("B12: =SUM(B4:B8)"), OUT_OF_TIME);
  expect([r.exit, r.held("B12"), r.result("B12"), /1 formula cell holds no stored value now: Log!B12/u.test(r.receipt)]).toEqual([0, "=SUM(B4:B8)", null, true]);
});

// The looks a line of format.md gives its cells: what each word sets, takes off or leaves, and what is no look.
import { expect, test } from "vitest";
import { folderSaved, type FolderSaved } from "../testing/folder.ts";
import { HEAD, made, type Typed } from "../testing/sheets.ts";

const day = (v: number): Typed => ({ v, s: { numFmt: "yyyy-mm-dd" } });
const REEDS = made({
  Reeds: [["Reed", "Bank", "Height", "Cut"].map((v) => ({ v, s: HEAD })), ["Sedge", "East", 1.2, day(48001)], ["Rush", "West", 0.9, day(48008)], ["Cattail", "East", 1.8, day(48015)], [], [{ v: "All", s: { font: { bold: true, size: 16, name: "Georgia", italic: true }, align: "center", border: "top", wrap: true } }]],
});
const TOP = "A1:D1: bold · fill D9E1F2", DAYS = "D2:D4: number yyyy-mm-dd", ALL = "A6: bold · italic · top border · align center · wrap · size 16 · font Georgia";
const looked = (to: (lines: string[]) => string[]): Promise<FolderSaved> => folderSaved(REEDS, { "format.md": to });
/** The looks a save leaves, without the sheet's heading. */
const looks = (r: FolderSaved): string[] => r.lines("format.md").slice(1);
const added = (...lines: string[]) => (l: string[]): string[] => [...l, ...lines];
const instead = (from: string, ...to: string[]) => (l: string[]): string[] => l.flatMap((x) => (x === from ? to : [x]));

test("each word of a look is set on its cells, in what order and between what signs the words are typed", async () => {
  const cases: readonly (readonly [string, string])[] = [
    ["Bold italic fill yellow align center", "bold · italic · fill FFFF00 · align center"], ["size 14 and bold", "bold · size 14"], ["bold, size 14", "bold · size 14"],
    ["font Rockwell Extra Bold", "font Rockwell Extra Bold"], ["fill light green", "fill 92D050"], ["number d mmm yyyy bold", "number d mmm yyyy · bold"], ['number 0.0 "bold size"', 'number 0.0 "bold size"'],
    ["border bold", "bold · border"], ["bold thick bottom border", "bold · bottom border thick"], ["top border double 1F4E79", "top border double 1F4E79"],
    ["indent 1", "align left · indent 1"], ["align right · indent 2", "align right · indent 2"], ["vertical top · rotate 90 · wrap", "vertical top · rotate 90 · wrap"], ["underlined · struck through · color C00000", "underlined · struck through · color C00000"],
    ["like D2", "number yyyy-mm-dd"], ["like A1 · size 14", "bold · fill D9E1F2 · size 14"], ["like A6", ALL.slice(4)],
  ];
  for (const [typed, shown] of cases) {
    const r = await looked(added(`B3: ${typed}`));
    expect(looks(r).filter((l) => ![TOP, DAYS, ALL].includes(l))).toEqual([`B3: ${shown}`]);
    expect(r.not).toEqual([]);
  }
});

test("a line changed, cut short, moved, taken out or followed by another changes only what it says of its cells", async () => {
  const cases: readonly (readonly [(l: string[]) => string[], readonly string[]])[] = [
    [instead(TOP, "A1:D1: bold · fill 1F4E79"), ["A1:D1: bold · fill 1F4E79", DAYS, ALL]],
    [added("A1:D1: fill 1F4E79"), ["A1:D1: bold · fill 1F4E79", DAYS, ALL]],
    [instead(TOP, "A1:D1: fill D9E1F2"), ["A1:D1: fill D9E1F2", DAYS, ALL]],
    [instead(TOP), [DAYS, ALL]],
    [instead(TOP, "A1:B1: bold · fill D9E1F2", "C1: italic"), ["A1:B1: bold · fill D9E1F2", "C1: italic", DAYS, ALL]],
    [instead(TOP, "A1:F1: bold · fill D9E1F2"), ["A1:F1: bold · fill D9E1F2", DAYS, ALL]],
    [instead(ALL, "A6: bold · italic · top border · align center · font Georgia"), [TOP, DAYS, "A6: bold · italic · top border · align center · font Georgia"]],
    [instead(ALL, "A6: size 16"), [TOP, DAYS, "A6: size 16"]],
    [added("A6: no size", "B1: no fill", "C1: plain", "D1: plain · italic"), ["A1: bold · fill D9E1F2", "B1: bold", "D1: italic", DAYS, ALL.replace(" · size 16", "")]],
  ];
  for (const [to, expected] of cases) expect(looks(await looked(to))).toEqual(expected);
});

test("a look of a whole column or row is that of its cells too, plain takes one out of it, and hidden ones show again with their line gone", async () => {
  const r = await looked(added("B:B: italic", "3:3: fill FFF2CC", "B3: plain"));
  expect(looks(r).slice(1)).toEqual(["A1: bold · fill D9E1F2", "B:B: italic", "B1: bold · italic · fill D9E1F2", "C1:D1: bold · fill D9E1F2", "D2: number yyyy-mm-dd", "3:3: fill FFF2CC", "B3: plain", "D3: number yyyy-mm-dd · fill FFF2CC", "D4: number yyyy-mm-dd", ALL]);
  const hidden = (x: FolderSaved): string[] => x.text("sheets/Reeds.md").split("\n").filter((l) => l.startsWith("# hidden"));
  const gone = await looked(added("C:C: hidden", "5:5: hidden"));
  expect(hidden(gone)).toEqual(["# hidden rows: 5", "# hidden columns: C"]);
  expect(hidden(await folderSaved(gone.file, { "sheets/Reeds.md": (l) => l.filter((x) => !x.startsWith("# hidden rows")) }))).toEqual(["# hidden columns: C"]);
});

test("what is no look, or none Excel takes, is refused, and the words beside it are set", async () => {
  const bad = ["A2: sparkly", "A3: bold sparkly", "A4: size 500", "B2: indent 2.5", "B3: number mm:dd [red", "B4: right border dashed", "C2: take bold off size 14", "C3: number 0.0 when B2>1", "C4: like Shore!B2"];
  const r = await looked(added(...bad, "D5: italic"));
  expect(looks(r)).toEqual([TOP, DAYS, "A3: bold", "D5: italic", ALL]);
  expect(r.not).toHaveLength(bad.length);
});

test("widths and heights are set by their lines, go back with them, and a height past Excel's is refused", async () => {
  const r = await looked(added("heights: 1 30 · 2:4 22", "widths: A 24 · B:C 12.5"));
  expect(looks(r).slice(0, 2)).toEqual(["widths: A 24 · B:C 12.5", "heights: 1 30 · 2:4 22"]);
  const again = await folderSaved(r.file, { "format.md": (l) => l.map((x) => x.replace("heights: 1 30 · 2:4 22", "heights: 1 30 · 3 fit · 4 410").replace("A 24 · ", "")) });
  expect(looks(again).slice(0, 2)).toEqual(["widths: B:C 12.5", "heights: 1 30"]);
  expect(again.not).toHaveLength(1);
});

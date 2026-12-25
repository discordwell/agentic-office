// ao check on a workbook whose pictures stayed on their cells while a script moved the lines they belong to.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

const LAMPS = ["Reading lamp", "Desk lamp", "Hall lantern", "Porch lantern", "Oil lamp", "Clip light"];

/** Sheet "Lamps" under its heading, a line a lamp from row 2 on; `photos`: each lamp whose picture hangs in column C, with its row. */
function lamps(lines: readonly string[], photos: readonly (readonly [lamp: string, row: number])[], high = 1): string {
  const s = new XSheet("Lamps");
  s.line(1, 1, [{ v: "Lamp" }, { v: "Price" }, { v: "Photo" }]);
  for (const [k, lamp] of lines.entries()) s.line(k + 2, 1, [{ v: lamp }, { v: 31 + lamp.length * 3 }]);
  for (const [lamp, row] of photos) {
    const at = LAMPS.indexOf(lamp);
    s.pictures.push({ name: `Photo ${at}`, descr: "", png: framedSquarePng(24, at, 20), from: [2, row - 1], to: [3, row - 1 + high] });
  }
  return bookFile("Lamps.xlsx", [s]);
}
const each = (lines: readonly string[]): [string, number][] => lines.flatMap((l, k) => (LAMPS.includes(l) ? [[l, k + 2]] : []));

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const HOW = "(openpyxl: image.anchor._from.row and .col, and image.anchor.to's where it has one, count from 0).";

it("names pictures that hang beside other lines once a line went in, and none that went with theirs", async () => {
  const grown = [...LAMPS.slice(0, 2), "Wall light", ...LAMPS.slice(2)];
  const old = lamps(LAMPS, each(LAMPS));
  expect(await findings(lamps(grown, each(LAMPS)), old)).toEqual([
    `- sheet "Lamps": rows moved and left 4 pictures where they were: the one of the line "Hall lantern" is on C4, and its place is C5 now. Move each picture with its line ${HOW}`,
  ]);
  expect(await findings(lamps(grown, each(grown)), old)).toEqual([]);
});

it("names them after a line went out, with the picture that has no line now, and after a sort", async () => {
  const old = lamps(LAMPS, each(LAMPS));
  const fewer = LAMPS.filter((l) => l !== "Desk lamp");
  expect(await findings(lamps(fewer, each(LAMPS)), old)).toEqual([
    `- sheet "Lamps": rows moved and left 4 pictures where they were: the one of the line "Hall lantern" is on C4, and its place is C3 now. Move each picture with its line, and take out that of a line that went ${HOW}`,
  ]);
  const sorted = LAMPS.toSorted();
  expect((await findings(lamps(sorted, each(LAMPS)), old)).join("\n")).toMatch(/rows moved and left \d pictures where they were/u);
  expect(await findings(lamps(sorted, each(sorted)), old)).toEqual([]);
});

it("says nothing of one picture over several rows, or of a logo in the first row", async () => {
  const grown = ["Wall light", ...LAMPS];
  expect(await findings(lamps(grown, [["Hall lantern", 4]], 6), lamps(LAMPS, [["Hall lantern", 4]], 6))).toEqual([]);
  expect(await findings(lamps(grown, [["Hall lantern", 1]]), lamps(LAMPS, [["Hall lantern", 1]]))).toEqual([]);
  expect((await findings(lamps(grown, [["Hall lantern", 4]]), lamps(LAMPS, [["Hall lantern", 4]]))).join("\n")).toContain('left a picture where it was: the one of the line "Hall lantern" is on C4, and its place is C5 now. Move the picture with its line (');
});

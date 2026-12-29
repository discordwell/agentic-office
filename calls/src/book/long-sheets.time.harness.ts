// A save's work grows as the rows it reads and writes, not as their square. The yardstick is the same save of a quarter of the rows, by the processor's time and the least of three, so a busy
// machine slows both alike: four times the rows are four times the work, their square sixteen.
import { expect, test } from "vitest";
import { folderSaved, type FolderSaved } from "../testing/folder.ts";
import { made, rows } from "../testing/sheets.ts";

async function least(save: () => Promise<FolderSaved>, holds: (r: FolderSaved) => boolean): Promise<number> {
  const times: number[] = [];
  for (let k = 0; k < 3; k++) {
    const before = process.cpuUsage(), r = await save(), used = process.cpuUsage(before);
    expect([r.not, holds(r)]).toEqual([[], true]);
    times.push(used.user + used.system);
  }
  return Math.min(...times);
}

/** How many times longer four times the rows take. */
async function growth(few: number, timeOf: (count: number) => Promise<number>): Promise<number> {
  await timeOf(few / 4);
  const quarter = await timeOf(few);
  return (await timeOf(few * 4)) / quarter;
}

const EMPTY = made({ Fleeces: [] });
test("a new sheet of rows with a date, a formula and three looks each", { timeout: 600_000 }, async () => {
  const written = (count: number): Promise<number> => {
    const cells = ["1 | Fleece | Shorn | Kilos | Price | Value", ...rows(2, count + 1, (r) => `${r} | F-${r} | 2031-05-${String((r % 28) + 1).padStart(2, "0")} | ${(r % 7) + 1} | ${(r % 90) / 10 + 1} | =C${r}*D${r}`)];
    const looks = rows(2, count + 1, (r) => [`A${r}: bold`, `B${r}:D${r}: fill ${r % 2 === 0 ? "F2F2F2" : "FFFFFF"}`, `E${r}: number #,##0.00`]).flat();
    return least(() => folderSaved(EMPTY, { "sheets/Fleeces.md": () => cells, "format.md": (l) => [...l.filter((x) => x !== "## Fleeces"), "## Fleeces", ...looks] }), (r) => typeof r.result(`E${count + 1}`) === "number");
  };
  expect(await growth(400, written)).toBeLessThan(8);
});

test("one cell changed in a long list", { timeout: 600_000 }, async () => {
  const changed = (count: number): Promise<number> => {
    const file = made({ Bales: [["Bale", "Weight"], ...rows(2, count + 1, (r) => [`B${r}`, r % 90])] });
    return least(() => folderSaved(file, { "sheets/Bales.md": (l) => l.map((x) => (x === "9 | B9 | 9" ? "9 | B9 | 8" : x)) }), (r) => r.held("B9") === 8);
  };
  expect(await growth(5_000, changed)).toBeLessThan(8);
});

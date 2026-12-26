// ao check on a table of a PDF that goes on over the page without its heading row, as ReportLab sets a long one that is
// not told to repeat it.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function said(now: Uint8Array, was?: Uint8Array): Promise<string[]> {
  const old = was === undefined ? [] : ["--against", written("Yields, as sent.pdf", was)];
  return (await runAo(["check", written("Yields.pdf", now), ...old], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
}
const COLUMNS = [72, 172, 272, 372];
const HEADS = ["Field", "Crop", "Tonnes"];
/** Rows of 20 points from `top` down the page, with lines between them and round their cells; the first of them filled where `head`. */
function table(top: number, rows: number, head: boolean, from = 0): string[] {
  const foot = top + 20 * rows;
  const cells = Array.from({ length: rows }, (_, r) => (head && r === 0 ? HEADS : [`Field ${from + r}`, "Oats", `${from + 2 * r}.5`]));
  return [
    ...(head ? [`q 0.12 0.22 0.39 rg 72 ${792 - top - 20} 300 20 re f Q`] : []),
    ...cells.flatMap((row, r) => row.map((c, k) => `q ${head && r === 0 ? "1 1 1" : "0 0 0"} rg ${words((COLUMNS[k] ?? 0) + 6, top + 14 + 20 * r, c)} Q`)),
    ...COLUMNS.map((x) => rule(x, top, x, foot)),
    ...Array.from({ length: rows + 1 }, (_, r) => rule(72, top + 20 * r, 372, top + 20 * r)),
  ];
}
const TITLE = words(72, 60, "Yields of the lower farm", "B 16");

it("names a table that goes on over the page without its heading row, and none that repeats it", async () => {
  expect(await said(drawnPdf([[TITLE, ...table(80, 32, true)], table(72, 32, false, 40), table(72, 9, false, 80)]))).toEqual([
    '- pages 2 and 3: the table that begins on page 1 goes on there without its heading row, "Field Crop Tonnes". Repeat that row at the top of each page (ReportLab: `repeatRows=1` in the table).',
  ]);
  expect(await said(drawnPdf([[TITLE, ...table(80, 32, true)], table(72, 32, true, 40)]))).toEqual([]);
});

it("says nothing of another table on the next page, nor of one that went on so before", async () => {
  expect(await said(drawnPdf([[TITLE, ...table(80, 9, true)], table(72, 12, false, 40)]))).toEqual([]);
  const old = [[TITLE, ...table(80, 32, true)], table(72, 12, false, 40)];
  expect(await said(drawnPdf([...old, [words(72, 100, "Weighed by the store.")]]), drawnPdf(old))).toEqual([]);
});

// ao new <file.docx> --from <file.pdf>: a table whose columns are as wide as their widest words, as a browser sets one,
// has room for them in the Word file. Word breaks a word that is a hair wider than its cell, "19,053.8" over "1".
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);
const MS = 120_000;
const SIZE = 10;
/** Helvetica's figures are 0.556 of its size wide, its comma and its point half of that. */
const wide = (figures: string): number => [...figures].reduce((w, c) => w + SIZE * (/\d/u.test(c) ? 0.556 : 0.278), 0);

const ROWS = [
  ["19,053.81", "402", "7,115.60"],
  ["8,240.15", "38", "12,615.27"],
  ["83,909.39", "1,207", "560.00"],
  ["611.70", "95", "98,508.71"],
];
const WIDEST = [0, 1, 2].map((j) => Math.max(...ROWS.map((r) => wide(r[j] ?? ""))));

/** The columns' sides, each its widest figure and `pad` on both sides of it, from 72 pt on. */
const sides = (pad: number): number[] => WIDEST.reduce((at, w) => [...at, (at.at(-1) ?? 0) + w + 2 * pad], [72]);

/** The figures, each set right against its column's side less `pad`. */
const figures = (pad: number): string[] =>
  ROWS.flatMap((r, k) => r.map((t, j) => words((sides(pad)[j + 1] ?? 0) - pad - wide(t), 132 + 18 * k, t, `F ${SIZE}`)));

/** What each column of the Word file's table leaves for its words, in points. */
async function roomOf(ops: readonly string[]): Promise<number[]> {
  const page = [words(72, 80, "What the harbour took in, by the month and by the berth."), ...ops, words(72, 700, "The count is kept by the door.")];
  const pdf = written("taken.pdf", drawnPdf([page]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const xml = mainXml(docx);
  const margins = /<w:tblCellMar>[\s\S]*?<\/w:tblCellMar>/u.exec(xml)?.[0] ?? "";
  // Word's own margins are 108 twentieths of a point a side.
  const side = (names: string): number => Number(new RegExp(`<w:(?:${names}) [^>]*w:w="(\\d+)"`, "u").exec(margins)?.[1] ?? 108);
  return [...xml.matchAll(/<w:gridCol w:w="(\d+)"/gu)].map((m) => (Number(m[1]) - side("left|start") - side("right|end")) / 20);
}

describe("ao new --from: a table as narrow as its figures", () => {
  it.each([4.9, 5.2])("ruled, with %s pt on both sides of the widest: each figure has room on one line", async (pad) => {
    const at = sides(pad);
    const [left = 0, right = 0] = [at[0], at.at(-1)];
    const across = [0, 1, 2, 3, 4].map((k) => rule(left, 120 + 18 * k, right, 120 + 18 * k));
    const room = await roomOf([...across, ...at.map((x) => rule(x, 120, x, 192)), ...figures(pad)]);
    expect(room).toHaveLength(3);
    room.forEach((r, j) => expect(r, `column ${j + 1}`).toBeGreaterThanOrEqual((WIDEST[j] ?? 0) + 0.5));
  }, MS);

  it("without rules, its columns 9 pt apart: each figure has room on one line", async () => {
    const room = await roomOf(figures(4.5));
    expect(room).toHaveLength(3);
    room.forEach((r, j) => expect(r, `column ${j + 1}`).toBeGreaterThanOrEqual((WIDEST[j] ?? 0) + 0.5));
  }, MS);
});

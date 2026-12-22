// A table whose foot runs past its place because its columns do not have the widths their words ask is told those
// widths first, and nothing else where they alone keep it inside; with the text size they still need where they do not.
// What the ⚑ says to write clears it, and no other ⚑ of the table names other widths.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TABLE = /^\{[a-z0-9]+\} content · table \d+ × 2 · /u;
const SEEN = "Two otters at the weir before the rain, one with a fish as long as its arm, and a third asleep on the bank";

/** A new deck whose slide 2 holds a table of `rows` rows under its header, its columns then set to `widths`. */
async function otters(rows: readonly (readonly [string, string])[], widths: string): Promise<{ file: string; flags: string[] }> {
  const file = written("Otters.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = [["At", "What"], ...rows].map(([a, b]) => `  | ${a} | ${b} |`);
  const slide = ['# slide · layout "Title and Content"', "title: Otters", "content:", ...lines, ""];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide.join("\n"));
  expect((await ao("save", file)).exit).toBe(0);
  return { file, flags: await withWidths(file, widths) };
}

/** Sets the table's columns to `widths`, and its text to `size` where one is given, and gives the ⚑ its lines hold then. */
async function withWidths(file: string, widths: string, size: string | null = null): Promise<string[]> {
  edit(file, 2, TABLE, (l) => `${l.replace(/widths [\d., ]+ in/u, widths)}${size === null ? "" : ` · ${size}`}`);
  expect((await ao("save", file)).exit).toBe(0);
  return linesOf(file).filter((l) => l.includes("⚑"));
}
const linesOf = (file: string): string[] => readFileSync(slidePath(file, 2), "utf8").split("\n");

const FOOT =
  /the table's foot runs [\d.]+ in past the foot of its place, at y [\d.]+ in: set its columns to `(widths [\d., ]+ in)` on the `\{[a-z0-9]+\} content · table \d+ × 2 ·` line(?: and add `· (text \d+ pt)` to its end, or move its last \d+ rows to another slide,)? to keep it inside( at the text size it has)?$/u;
/** The widths and the size the ⚑ of the table's foot says to write. */
function told(flags: readonly string[]) {
  const m = flags.map((l) => FOOT.exec(l)).find((x) => x !== null);
  return { widths: m?.[1] ?? "", size: m?.[2] ?? null, alone: m?.[3] !== undefined };
}
const hours = (n: number): (readonly [string, string])[] => Array.from({ length: n }, (_, i) => [`${i + 6}:15`, SEEN]);

it("names the widths alone where they keep the table inside at its text's size", async () => {
  const { file, flags } = await otters(hours(7), "widths 6.00, 5.50 in");
  const { widths, size, alone } = told(flags);
  expect({ size, alone }).toEqual({ size: null, alone: true });
  expect(await withWidths(file, widths)).toEqual([]);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("names the widths with the size they still need where they alone do not", async () => {
  const { file, flags } = await otters(hours(13), "widths 6.00, 5.50 in");
  const { widths, size } = told(flags);
  expect(size).toMatch(/^text 1[2-7] pt$/u);
  expect(await withWidths(file, widths, size)).toEqual([]);
});

it("names one pair of widths for a table too tall as its narrow column breaks its words", async () => {
  const rows = ["Moonrise", "Nightfall", "Teatime", "Lunchtime", "Moonset", "Midwinter"].map((x) => [x, "Two otters"] as const);
  const { file, flags } = await otters(rows, "widths 0.60, 10.90 in");
  const word = flags.filter((l) => l.includes("inside the word"));
  expect(word).toHaveLength(1);
  expect(word[0]).toMatch(/: the widths the ⚑ of its foot names keep every word whole$/u);
  expect(await withWidths(file, told(flags).widths)).toEqual([]);
});

// A look at a sheet that prints too small to read gives the way out a save's receipt gives: what sets its width and the
// lines to write, where it gave the scale alone. A look at a file no save has touched does so too.
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawing } from "./testing/toc.ts";

const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

const DRAWN = drawing([["Loads"]]);
const letter = (k: number): string => (k < 26 ? "" : "A") + String.fromCharCode(65 + (k % 26));

/** A saved workbook, Sheet1 one page wide: loads by pier in `cols` columns over 20 rows; its receipt. */
async function loads(cols: number): Promise<{ file: string; text: string }> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Loads.xlsx");
  await runAo(["new", file], DRAWN);
  const row = (first: string, f: (k: number) => string): string =>
    [first, ...Array.from({ length: cols - 1 }, (_, k) => f(k + 1))].join(" | ");
  const lines = Array.from({ length: 20 }, (_, r) => `${r + 2} | ${row(`Week ${r + 1}`, (c) => String(r * 7 + c))}`);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `1 | ${row("Week", (c) => `Pier ${c}`)}\n${lines.join("\n")}\n`);
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. .*$/mu, "1. Sheet1 · A4 · one page wide"));
  writeFileSync(join(`${file}.ao`, "format.md"), `## Sheet1\nwidths: A:${letter(cols - 1)} 13\n`);
  const r = await runAo(["save", file], DRAWN);
  expect(r.exit, r.text).toBe(0);
  return { file, text: r.text };
}

const flags = (text: string): string[] => text.split("\n").flatMap((l) => /⚑ .* prints too small to read.*$/u.exec(l) ?? []);

it("gives the way out the receipt gave, once, with the cause in it alone", async () => {
  const { file, text } = await loads(24);
  const [told] = flags(text);
  expect(told, text).toMatch(/its 24 columns set its width; with ` · .*` .* on its line in book\.md, it prints .*at about \d+%$/u);
  const look = await runAo(["look", file], DRAWN);
  expect(look.exit, look.text).toBe(0);
  expect(flags(look.text)).toEqual([told]);
  expect(look.text).toMatch(/^sheet "Sheet1" prints about 1 page wide and 1 tall at about \d+% on A4$/mu);
});

it("gives it for a file no save has touched", async () => {
  const made = await loads(24);
  const dir = join(made.file, "..", "sent");
  mkdirSync(dir);
  const file = join(dir, "Loads.xlsx");
  copyFileSync(made.file, file);
  const look = await runAo(["look", file], DRAWN);
  expect(flags(look.text), look.text).toHaveLength(1);
});

it("says nothing of a sheet that prints at a size to read", async () => {
  const { file } = await loads(6);
  const look = await runAo(["look", file], DRAWN);
  expect(look.exit, look.text).toBe(0);
  expect(flags(look.text)).toEqual([]);
});

// A new table's line that gives its cells colours or marks no header row, on a slide that stands and on a new slide:
// written in the save that makes the table, and a fact no new table takes is named before anything is written.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ROWS = "  | Leaf mould | Wood chip |\n  | Turned | Raked |\n  | Damp | Dry |";

/** A new deck whose second slide is added with these lines, what the save said, and that slide as the file holds it. */
async function second(name: string, ...lines: string[]): Promise<{ exit: number; said: string; held: string }> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const path = join(`${file}.ao`, "slides", "02.md");
  writeFileSync(path, [...lines, ""].join("\n"));
  const s = await ao("save", file);
  return { exit: s.exit, said: s.text, held: s.exit === 0 ? await reread(file, 2) : "" };
}

const HEAD = '# slide · layout "Title Only"\ntitle: Comfrey bed';
const TABLE = "table · x 1.00 y 2.50 w 6.00 h 1.80";

/** The table's line and each row's anchors. */
const tableOf = (held: string): string => /^\{[a-z0-9]+\} .*table 3 × 2 .*$/mu.exec(held)?.[0] ?? "";
const cellsOf = (held: string, words: string): string[] =>
  [...(new RegExp(`^ {2}\\| .*${words}.*$`, "mu").exec(held)?.[0] ?? "").matchAll(/\{([a-z0-9]+)\}/gu)].map((m) => m[1] ?? "");

it("gives a new table's cells the fills and words' colours its line names", async () => {
  const { exit, said, held } = await second(
    "Comfrey fills.pptx",
    HEAD,
    `${TABLE} · cell fills row 2 accent2, row 3 FFE0E0 · cell text row 2 FFFFFF`,
    ROWS,
  );
  expect(exit).toBe(0);
  expect(said).toContain("its row 2 filled with accent2");
  expect(said).toContain("its row 2 words set to FFFFFF");
  expect(tableOf(held)).toMatch(/ · cell fills row 2 [0-9A-F]{6} \(accent2\), row 3 FFE0E0$/u);
});

it("gives a new slide's table in its placeholder the fills its line names, and no header where it says so", async () => {
  const { exit, said, held } = await second(
    "Comfrey place.pptx",
    '# slide · layout "Title and Content"\ntitle: Comfrey bed',
    "content: table · no header row marked · cell fills row 3 FFE0E0",
    ROWS,
  );
  expect(exit).toBe(0);
  expect(said).toContain("content row 3 filled with FFE0E0");
  expect(tableOf(held)).toContain(" · no header row marked");
  expect(tableOf(held)).toMatch(/ · cell fills row 3 FFE0E0$/u);
});

it("puts a table's line copied without its own anchor in the colours of the cells it names", async () => {
  const rows = "  | {aaa111} Leaf mould | {aaa222} Wood chip |\n  | {aaa333} Turned | {aaa444} Raked |\n  | {aaa555} Damp | {aaa666} Dry |";
  const { held } = await second("Comfrey named.pptx", HEAD, `${TABLE} · cell fills row 2 E0FFE0, {aaa444} FFE0E0`, rows);
  const [turned, raked] = cellsOf(held, "Turned");
  expect(tableOf(held)).toContain(` · cell fills row 2 E0FFE0, {${raked ?? ""}} FFE0E0`);
  expect(turned).not.toBe(raked);
});

it("names a row, a colour or a fact a new table does not take, and writes no part of the table", async () => {
  const cases = [
    ["cell fills row 7 accent2", "row 7 is no cell of this new table, which has 3 rows"],
    ["cell fills row 2 reddish", '"reddish" is no colour'],
    ["words FFFFFF on 14304A", "\"words FFFFFF on 14304A\" is no fact a new table's line takes"],
  ];
  for (const [fact, why] of cases) {
    const { exit, said } = await second("Comfrey none.pptx", HEAD, `${TABLE} · ${fact ?? ""}`, ROWS);
    expect(exit).toBe(1);
    expect(said).toContain(why);
    expect(said).not.toContain("a table of 3 rows added");
  }
});

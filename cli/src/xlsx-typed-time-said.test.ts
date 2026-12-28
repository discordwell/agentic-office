// A time typed over a formula is said in the receipt as the time typed, 16:00, on every line that names it: it is held
// as a part of a day, and the lines about a value unlike its column's formulas and about two lines for one cell gave
// 0.6667 and 0.6666666666666666.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const ROWS = [2, 3, 4, 5, 6, 7];

/** A new workbook of six shifts, each start typed in A and used in B by a formula, saved. */
async function shifts(look: string): Promise<{ readonly file: string; readonly sheet: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Stints.xlsx");
  await runAo(["new", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  const starts = ROWS.map((r) => `A${r}: 0${r}:00`);
  writeFileSync(sheet, `A1: Clocked\nB1: Used\n${starts.join("\n")}\nB2:B7: =A2\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n## Sheet1\nA2:B7: ${look}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return { file, sheet };
}

/** What B5 holds, and its number format. */
function held(file: string): readonly [number | null, string | undefined] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(5, 2);
  return [
    c?.cached?.kind === "number" ? c.cached.n : null,
    c === undefined ? undefined : m.model.styles.xf(c.xf)?.code,
  ];
}

it("says the time in the line about a value unlike its column's", async () => {
  const { file, sheet } = await shifts("number hh:mm");
  writeFileSync(sheet, readFileSync(sheet, "utf8").replace(/^5 \| 05:00 \|.*$/mu, "5 | 05:00 | 16:00"));
  const { text } = await runAo(["save", file], NO_RENDERER);
  expect(held(file)).toEqual([16 / 24, "hh:mm"]);
  expect(text).toMatch(/B5 holds the typed time 16:00/u);
  expect(text).not.toMatch(/0\.66/u);
});

it("says the time in the line about two lines for one cell", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Stints.xlsx");
  await runAo(["new", file], NO_RENDERER);
  const starts = ROWS.map((r) => `A${r}: 0${r}:00`);
  const lines = `A1: Clocked\nB1: Used\n${starts.join("\n")}\nB2:B7: =A2\nB5: 16:00\n`;
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), lines);
  const { text } = await runAo(["save", file], NO_RENDERER);
  expect(held(file)).toEqual([16 / 24, "h:mm"]);
  expect(text).toMatch(/B5 takes line 10's 16:00, written over line 9's =A5/u);
  expect(text).not.toMatch(/0\.66/u);
});

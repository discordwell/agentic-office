// A fill whose cells show more than three results says the first cells' results in their order, each by its cell, so
// no result reads as the first cell's when it is only the commonest; then the one cell after them, or how many cells
// and other results follow.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A book of weeks 1 to `weeks` in column A under a header, saved; then `fill` saved: the fill's receipt line. */
async function filled(weeks: number, fill: string): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Spillway.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  const rows = Array.from({ length: weeks }, (_, k) => `A${k + 2}: ${k + 1}`);
  writeFileSync(sheet, `A1: week\n${rows.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${fill}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  return saved.text.split("\n").find((l) => l.includes(" filled with ")) ?? "";
}

it("names the first cells' results in order where the commonest result comes later", async () => {
  const line = await filled(8, "B2:B9: =IF(A2>4,0,A2*10)");
  expect(line).toMatch(/, and B2 shows "10", B3 "20", B4 "30" and 5 more cells show 2 other results$/u);
});

it("names the one cell after the first three by itself", async () => {
  const line = await filled(4, "B2:B5: =IF(A2>3,0,A2*10)");
  expect(line).toMatch(/, and B2 shows "10", B3 "20", B4 "30" and B5 "0"$/u);
});

// Widths taken off a sheet's `widths:` line, or the whole line removed: each column no word still names goes back to the
// sheet's default width, the receipt says so, and the line laid out anew no longer names it.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A roost list with widths on A, E and F, saved; its file and its format.md's path. */
async function roosts(): Promise<{ file: string; format: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Roostbook.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const lines = ["A1: Roost", "B1: Birds", "A2: Quabble", "B2: 41", "E1: Keeper", "F1: Rounds"];
  const more = ["E2: Morrock", "F2: 6", "A3: Tallow", "B3: 27"];
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, `# Sheet1\n${[...lines, ...more].join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  const text = readFileSync(format, "utf8").replace(/## Sheet1\n(widths:[^\n]*\n)?/u, "## Sheet1\n");
  writeFileSync(format, text.replace("## Sheet1\n", "## Sheet1\nwidths: A 20 · E 18 · F 14\n"));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect(readFileSync(format, "utf8")).toMatch(/^widths: A 20 · E 18 · F 14$/mu);
  return { file, format };
}

/** Each column's own width in the saved file, A to F; "-" for none. */
function widths(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [1, 2, 3, 4, 5, 6].map((col) => {
    const size = s?.cols.get(col)?.size ?? null;
    return size === null || size === s?.defaultWidth ? "-" : String(size);
  });
}

it("puts the columns taken off the widths line back at the sheet's default width, and says so", async () => {
  const { file, format } = await roosts();
  const text = readFileSync(format, "utf8");
  writeFileSync(format, text.replace("widths: A 20 · E 18 · F 14", "widths: A 20"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).not.toContain("Nothing written");
  expect(saved.text).toContain("E:F back at 9.14, the sheet's default width");
  expect(widths(file)).toEqual(["20", "-", "-", "-", "-", "-"]);
  expect(readFileSync(format, "utf8")).toMatch(/^widths: A 20$/mu);
});

it("puts every column back at the sheet's default width when the widths line is removed", async () => {
  const { file, format } = await roosts();
  writeFileSync(format, readFileSync(format, "utf8").replace("widths: A 20 · E 18 · F 14\n", ""));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).not.toContain("Nothing written");
  expect(widths(file)).toEqual(["-", "-", "-", "-", "-", "-"]);
  expect(readFileSync(format, "utf8")).not.toMatch(/^widths:/mu);
});

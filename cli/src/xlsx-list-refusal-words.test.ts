// A drop-down list's line in format.md that reads cells a list cannot read is refused in the folder's words: a range on
// a sheet the workbook does not have names the sheets it has, a new list's line or an old one's `(from …)` alike, and a
// range of several rows and columns says a list reads one of either; neither names a field of the call a save sends.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const FORMAT = (file: string): string => join(`${file}.ao`, "format.md");
/** A call's field in backquotes, as the typed tools name one. */
const FIELD = /`(?:from|to|list|rules|kind)`/u;

/** A new workbook with choices in E2:E3 and `lines` under its sheet in format.md, saved; with its sheet's name. */
async function savedWith(lines: readonly string[]): Promise<{ file: string; sheet: string; text: string }> {
  const file = written("Thole tally.xlsx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const format = readFileSync(FORMAT(file), "utf8");
  const sheet = /^## (.+)$/mu.exec(format)?.[1] ?? "";
  const cells = join(`${file}.ao`, "sheets", `${sheet}.md`);
  writeFileSync(cells, `${readFileSync(cells, "utf8").trimEnd()}\nA1: Rigged\nE2: Skiff\nE3: Coracle\n`);
  writeFileSync(FORMAT(file), format.replace(`## ${sheet}\n`, `## ${sheet}\n${lines.join("\n")}\n`));
  return { file, sheet, ...(await runAo(["save", file], NO_RENDERER)) };
}

it("refuses a new list reading a sheet the workbook lacks by naming the sheets it has", async () => {
  const saved = await savedWith(["validation B2:B9: takes one of: (from Tallies!D2:D9)"]);
  expect(saved.text).toMatch(/not written/iu);
  expect(saved.text).toContain(`no sheet Tallies; the sheets are ${saved.sheet}`);
  expect(saved.text).not.toMatch(FIELD);
});

it("refuses a new list reading two columns of several rows by saying a list reads one of either", async () => {
  const saved = await savedWith(["validation B2:B9: takes one of: (from E1:F3)"]);
  expect(saved.text).toContain("E1:F3 spans more than one row and more than one column");
  expect(saved.text).not.toMatch(FIELD);
});

it("refuses an old list's (from …) moved to a sheet the workbook lacks by naming the sheets it has", async () => {
  const first = await savedWith(["validation B2:B9: takes one of: (from E2:E3)"]);
  expect(first.text).not.toMatch(/not written/iu);
  const now = readFileSync(FORMAT(first.file), "utf8");
  const line = /^validation B2:B9: takes one of: .*\(from (.+)\)$/mu.exec(now);
  expect(line).not.toBeNull();
  writeFileSync(FORMAT(first.file), now.replace(`(from ${line?.[1] ?? ""})`, "(from Tallies!D2:D9)"));
  const saved = await runAo(["save", first.file], NO_RENDERER);
  expect(saved.text).toMatch(/not written/iu);
  expect(saved.text).toContain(`no sheet Tallies; the sheets are ${first.sheet}`);
});

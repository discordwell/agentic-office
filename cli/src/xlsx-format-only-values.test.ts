// A save that only gives formula cells a number format shows their values another way and changes none: its receipt
// has no "changed value" line. A save that changes an input still lists the formula cells whose value moved.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const CELLS =
  "A1: Shed\nB1: Kegs\nC1: Late\nD1: Late share\nA2: north shed\nB2: 2105\nC2: 98\nA3: quay shed\nB3: 1873\nC3: 141\nA4: both\nB4: =SUM(B2:B3)\nC4: =SUM(C2:C3)\nD2:D4: =C2/B2\n";

/** A saved and closed workbook of two rows of counts, their sums and a share down column D. */
async function kegs(): Promise<string> {
  const file = written("Kegs.xlsx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets", "Sheet1.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${CELLS}`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  // Column A stays too narrow for its words, which a close names once in place of closing.
  expect((await runAo(["close", file, "--discard"], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

function formatted(file: string): void {
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(
    format,
    readFileSync(format, "utf8").replace(
      /^## Sheet1$/mu,
      "## Sheet1\nB2:C4: number #,##0\nD2:D4: number 0.0%",
    ),
  );
}

const changedLines = (text: string): string[] =>
  text.split("\n").filter((l) => l.includes("changed value"));

it("says of a save that only sets number formats that no formula's value changed", async () => {
  const file = await kegs();
  formatted(file);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  expect(saved.text).toMatch(/number #,##0/u);
  expect(changedLines(saved.text)).toEqual([]);
});

it("still lists the formula cells whose value an input changed in a save that also formats them", async () => {
  const file = await kegs();
  formatted(file);
  const sheet = join(`${file}.ao`, "sheets", "Sheet1.md");
  const text = readFileSync(sheet, "utf8");
  expect(text).toMatch(/\b2105\b/u);
  writeFileSync(sheet, text.replace(/\b2105\b/u, "2205"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  const lines = changedLines(saved.text);
  expect(lines).toHaveLength(1);
  expect(lines[0]).toMatch(/Sheet1!B4 3978 → 4,078/u);
  expect(lines[0]).not.toMatch(/Sheet1!C4/u);
});

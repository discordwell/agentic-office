// The value after a formula's → is what the formula gives, so typing another there changes nothing: the save says so,
// with what the cell shows, its formula and what to write instead, alone and beside other edits. A value that agrees
// with what the save works out, as one written with the input it follows from, is not named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ROWERS = ["Quince", "Medlar", "Damson", "Bullace"];

/** Four rowers with 2 to 5 outings at 12 each, and the pay in all two rows under them. */
function outings(): XSheet {
  const s = new XSheet("Outings");
  s.line(1, 1, [{ v: "Rower" }, { v: "Outings" }, { v: "Pay" }]);
  ROWERS.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: k + 2 }, { f: `B${k + 2}*12`, v: 12 * (k + 2) }]));
  s.line(8, 5, [{ v: "Pay in all" }, { f: "SUM(C2:C5)", v: 168 }]);
  return s;
}

/** The save after each `from` in the sheet's file is made its `to`, and what it says of results to check. */
async function saved(...edits: readonly (readonly [string, string])[]): Promise<{ head: string; check: string[]; same: boolean }> {
  const file = bookFile("Outings.xlsx", [outings()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets", "Outings.md");
  let text = readFileSync(path, "utf8");
  for (const [from, to] of edits) {
    expect(text).toContain(from);
    text = text.replace(from, to);
  }
  writeFileSync(path, text);
  const bytes = readFileSync(file);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  const lines = r.text.split("\n");
  const at = lines.indexOf("Results to check:");
  const end = lines.findIndex((l, k) => k > at && !l.startsWith("- "));
  return {
    head: lines[0] ?? "",
    check: at < 0 ? [] : lines.slice(at + 1, end < 0 ? undefined : end),
    same: bytes.equals(readFileSync(file)),
  };
}

const WHY = (formula: string, v: string): string =>
  `typed after its →: a value there is what ${formula} gives, so change the formula or a cell it reads, or type ${v} alone in its place`;

describe("a value typed after a formula's →", () => {
  it("is answered with the formula that gives it where nothing else changed", async () => {
    const r = await saved(["Medlar | 3 | → 36", "Medlar | 3 | → 99"]);
    expect(r).toEqual({
      head: "Nothing written: Outings.xlsx is as it was.",
      check: [`- Outings!C3 shows 36, not the 99 ${WHY("=B3*12", "99")}`],
      same: true,
    });
  });

  it("is named beside an edit that is written, with the others it stands with", async () => {
    const r = await saved(
      ["Medlar | 3 | → 36", "Medlar | 3 | → 99"],
      ["Damson | 4 | → 48", "Damson | 4 | → 50"],
      ["Bullace | 5 |", "Bullace | 6 |"],
    );
    expect(r.head).toMatch(/^Saved Outings\.xlsx: 1 change written\./u);
    expect(r.check).toEqual([`- Outings!C3 shows 36, not the 99 ${WHY("=B3*12", "99")}; C4 48, not 50`]);
  });

  it("is named on a formula's own line", async () => {
    const r = await saved(["=SUM(C2:C5) → 168", "=SUM(C2:C5) → 200"]);
    expect(r.check).toEqual([`- Outings!F8 shows 168, not the 200 ${WHY("=SUM(C2:C5)", "200")}`]);
  });

  it("is not named where the save works it out so, and is where it does not", async () => {
    expect((await saved(["Medlar | 3 | → 36", "Medlar | 4 | → 48"])).check).toEqual([]);
    expect((await saved(["Medlar | 3 | → 36", "Medlar | 4 | → 50"])).check).toEqual([
      `- Outings!C3 shows 48, not the 50 ${WHY("=B3*12", "50")}`,
    ]);
  });
});

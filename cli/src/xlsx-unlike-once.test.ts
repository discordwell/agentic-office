// A cell unlike its column two ways, a text typed in a column of number formulas, is named once on the receipt's line
// of cells unlike their column.
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

/** A weir a row from row 2 to 8: its counts up and down, and the gap, a formula, but row 5's gap the text "no count". */
function weirLines(): string[] {
  const out = ["A1: Weir", "B1: Up", "C1: Down", "D1: Gap"];
  for (let r = 2; r <= 8; r++)
    out.push(
      `A${r}: W${r}`,
      `B${r}: ${r * 11}`,
      `C${r}: ${r * 7}`,
      `D${r}: ${r === 5 ? "no count" : `=B${r}-C${r}`}`,
    );
  return out;
}

describe("a text typed among a column's number formulas", () => {
  it("is named once on the line of cells unlike their column", async () => {
    const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
    dirs.push(dir);
    const file = join(dir, "Weirs.xlsx");
    expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
    writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `${weirLines().join("\n")}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    const line = saved.text.split("\n").find((l) => l.includes("unlike the rest of their column"));
    expect({ exit: saved.exit, named: line?.split("Sheet1!D5 ").length }).toEqual({
      exit: 0,
      named: 2,
    });
  });
});

// A number typed as a percentage into a cell with no format takes the percent format it was typed in, and the receipt
// says so. Where a format.md line of the same save gives the cell a number format, the cell holds that one, so the
// receipt says nothing of a format as typed for it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

describe("percentages typed in a new workbook", () => {
  it("are said to take the format as typed only where no format.md line of the save gives another", async () => {
    const file = written("Brine.xlsx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
    const sheet = join(`${file}.ao`, "sheets", "Sheet1.md");
    const cells = "A1: Wrackline\nB1: Ebb\nC1: Neap\nD1: Gulls\nA2: Laver\nB2: 1%\nC2: 4%\nD2: 3%\nA3: Dulse\nB3: 2%\nC3: 6%\n";
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${cells}`);
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(
      format,
      readFileSync(format, "utf8").replace(/^## Sheet1$/mu, "## Sheet1\nB2:C3: number 0.0%"),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text.split("\n").filter((l) => l.includes("as typed"))).toEqual([
      "- Sheet1!D2 takes the number format 0%, as typed, where it had none",
    ]);
  });
});

// A formula whose last operation adds or subtracts to nothing gives 0, as Excel gives it, where binary fractions leave
// a crumb: a check headed "should be 0" shows 0, the formulas that read it read 0, and a rule on it finds 0. Excel's
// page "Floating-point arithmetic may give inaccurate results in Excel" has 1*(0.5-0.4-0.1), whose last operation is
// another, keep the crumb.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const env = { PATH: "" };

/** A new workbook of these lines, saved, with `looks` under its sheet in format.md; what the receipt said. */
async function saved(cells: string, looks = ""): Promise<{ readonly file: string; readonly said: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Skiffs.xlsx");
  expect((await runAo(["new", file], env)).exit).toBe(0);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), cells);
  const format = join(`${file}.ao`, "format.md");
  if (looks !== "") writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n## Sheet1\n${looks}\n`);
  const r = await runAo(["save", file], env);
  expect(r.exit, r.text).toBe(0);
  return { file, said: r.text };
}

/** The value each cell of column C holds in the saved file, from its first row on. */
function held(file: string): unknown[] {
  const opened = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof opened === "string") throw new Error(opened);
  const { cells } = opened.model.sheets[0] ?? { cells: null };
  return (cells?.rowNumbers() ?? []).flatMap((r) => {
    const v = cells?.get(r, 3)?.cached;
    return v == null ? [] : [v.kind === "number" ? v.n : v.kind === "text" ? v.s : v.kind];
  });
}

const FIGURES = "A1: 0.5\nA2: 0.4\nA3: 0.1\nA4: 1.1\n";

describe("a sum or a difference that comes to nothing", () => {
  it.each([
    ["one written out", "=0.5-0.4-0.1"],
    ["cells taken from one another", "=A1-A2-A3"],
    ["a crumb above 0", "=A3+0.2-0.3"],
    ["a total less its parts", "=SUM(A1,-A2)-A3"],
    ["a figure added to its opposite", "=(A4-1)+-0.1"],
    ["times", "=TIME(17,45,0)-TIME(9,0,0)-TIME(8,45,0)"],
  ])("is 0: %s", async (_, formula) => {
    expect(held((await saved(`${FIGURES}C1: ${formula}\n`)).file)).toEqual([0]);
  });

  it("is 0 to the formulas that read it, one after another", async () => {
    const { file } = await saved(`${FIGURES}C1: =A1-A2-A3\nC2: =IF(C1<0,"short","even")\nC3: =C1*1E+17\nC4: =C1+A4-1-A3\n`);
    expect(held(file)).toEqual([0, "even", 0, 0]);
  });

  it("shows as nothing in the format of the money it checks", async () => {
    const { file } = await saved(`${FIGURES}C1: =A1-A2-A3\n`, "C1: number $#,##0;($#,##0)");
    expect(readFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "utf8")).toMatch(/→ \$0$/mu);
  });

  it("is 0 to a colour rule", async () => {
    const { said } = await saved(
      "A1: 700000.7\nA2: 600000.6\nA3: 100000.1\nC1: =A1-A2-A3\nC2: =A3-A1\n",
      "conditional C1:C2: red when C1<0",
    );
    expect(said).toContain("on Sheet1!C1:C2 colours 1 of its 2 cells now: C2");
  });
});

describe("a file whose stored values hold the crumb, as another program leaves them", () => {
  it("has every formula worked out once a figure it reads changes", async () => {
    const { file } = await saved(
      'A1: 700000.7\nA2: 600000.6\nA3: 100000.1\nC1: =A1-A2-A3\nC2: =IF(C1<0,"short","even")\n',
    );
    const crumb = String(700000.7 - 600000.6 - 100000.1);
    const sheet = "xl/worksheets/sheet1.xml";
    const crumbed = withPart(new Uint8Array(readFileSync(file)), sheet, "<f>A1-A2-A3</f><v>0</v>", `<f>A1-A2-A3</f><v>${crumb}</v>`);
    writeFileSync(file, withPart(crumbed, sheet, "<v>even</v>", "<v>short</v>"));
    rmSync(`${file}.ao`, { recursive: true });
    expect((await runAo(["open", file], env)).exit).toBe(0);
    const at = join(`${file}.ao`, "sheets/Sheet1.md");
    writeFileSync(at, readFileSync(at, "utf8").replace("A3: 100000.1", "A3: 100000"));

    const r = await runAo(["save", file], env);

    expect(r.text).not.toContain("hold no stored value");
    expect(held(file)[1]).toBe("even");
  });
});

describe("what a sum leaves beside that", () => {
  it.each([
    ["inside another operation", "=1*(0.5-0.4-0.1)", -(2 ** -55)],
    ["in brackets", "=(0.5-0.4-0.1)", -(2 ** -55)],
    ["of whole numbers", "=999999999999999-999999999999998", 1],
    ["a small figure", "=A3-0.099999", 0.1 - 0.099999],
    ["a half", "=A1-0", 0.5],
  ])("stays: %s", async (_, formula, value) => {
    expect(held((await saved(`${FIGURES}C1: ${formula}\n`)).file)).toEqual([value]);
  });
});

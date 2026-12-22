// A number format with losses in brackets and nothing after the gains draws the digits of the two out of line. A new
// workbook's format.md shows the form that keeps them in line, `$#,##0_);($#,##0)`, and a save that is given the other
// says once what to write.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { bracketsInLine } from "@agentic-office/service/ao/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("shows the form of losses in brackets, and says once what a line without its space is to be", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Mill.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const format = join(`${file}.ao`, "format.md");
  const head = readFileSync(format, "utf8");
  expect(head).toContain("`number $#,##0_);($#,##0)`");
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "1 | Mill | 2041 | 2042\n2 | Upper | 410 | -35\n3 | Lower | -20 | 77\n");
  writeFileSync(format, `${head.trimEnd()}\nB2:B3: number $#,##0;($#,##0)\nC2:C3: number $#,##0;($#,##0)\n`);
  const first = await runAo(["save", file], NO_RENDERER);
  const said = first.text.split("\n").filter((l) => l.includes("bracket"));
  expect(said).toEqual([
    "- `number $#,##0;($#,##0)` ends a loss with a bracket and a gain with none, so their digits stand out of line: write `number $#,##0_);($#,##0)` in its place in format.md",
  ]);
  writeFileSync(format, readFileSync(format, "utf8").replaceAll(": number $#,##0;(", ": number $#,##0_);("));
  const next = await runAo(["save", file], NO_RENDERER);
  expect(next.text).not.toContain("bracket");
  expect(readFileSync(format, "utf8")).toContain("B2:C3: number $#,##0_);($#,##0)");
});

describe("bracketsInLine", () => {
  it.each([
    ["#,##0.0;(#,##0.0);-", "#,##0.0_);(#,##0.0);-_)"],
    ['0" kg";[Red](0" kg")', '0" kg"_);[Red](0" kg")'],
    ["0%;(0%)", "0%_);(0%)"],
  ])("ends the gains and the zeros of %s with the bracket's room", (code, line) => {
    expect(bracketsInLine(code)).toBe(line);
  });

  it.each(["#,##0", "#,##0;-#,##0", "#,##0_);(#,##0)", "(#,##0);(#,##0)", '0";(a)"', "General"])("leaves %s", (code) => {
    expect(bracketsInLine(code)).toBeNull();
  });
});

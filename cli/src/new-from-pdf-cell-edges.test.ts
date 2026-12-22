// ao new <file.docx> --from <file.pdf>: a ruled table whose rules are drawn piece by piece, a line for each edge of
// each cell, as a browser prints one. The pieces meet end to end, so every row between them is the table's: a last row
// with only its first cell filled, a row whose cells are mostly empty, and columns whose words align with nothing.
import { readFileSync } from "node:fs";
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);
const MS = 120_000;
const TOP = 120;
const HIGH = 18;

/** A table from 120 pt down, its columns' edges at `at`, each cell with its own four edges drawn. */
const pieced = (at: readonly number[], rows: readonly (readonly string[])[]): string[] =>
  rows.flatMap((r, k) =>
    r.flatMap((text, j) => {
      const [x0 = 0, x1 = 0, y0, y1] = [at[j], at[j + 1], TOP + k * HIGH, TOP + (k + 1) * HIGH];
      return [
        rule(x0, y0, x1, y0),
        rule(x0, y1, x1, y1),
        rule(x0, y0, x0, y1),
        rule(x1, y0, x1, y1),
        ...(text === "" ? [] : [words(x0 + 5, y0 + 12, text, k === 0 ? "B 10" : "F 10")]),
      ];
    }),
  );

/** The rows of the Word file's table, each cell its words, and the lines of its text outside the table. */
async function made(ops: readonly string[]): Promise<{ rows: string[][]; text: string[] }> {
  const page = [words(72, 80, "What stands in the shed is counted once a month."), ...ops, words(72, 700, "The count is kept by the door.")];
  const pdf = written("counted.pdf", drawnPdf([page]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const body = readFileSync(`${docx}.ao/body.md`, "utf8").split("\n");
  const plain = (s: string): string => s.replace(/\[[^\]]*\] ?|\*\*|\{\w+\} ?/gu, "").trim();
  return {
    rows: body.filter((l) => l.includes("|")).map((l) => l.replace(/^[^|]*\|/u, "").replace(/\|$/u, "").split("|").map(plain)),
    text: body.filter((l) => !l.includes("|") && !l.includes("⟦")).map(plain).filter((l) => l !== ""),
  };
}

const AROUND = ["What stands in the shed is counted once a month.", "The count is kept by the door."];

describe("ao new --from: a table with a line for each edge of each cell", () => {
  it("keeps a last row with only its first cell filled", async () => {
    const rows = [
      ["Tool", "Kept in", "State"],
      ["Spade", "Left wall", "sound"],
      ["Long rake", "Over the door", "bent"],
      ["Oil can", "Shelf", "empty"],
      ["Ladder", "", ""],
    ];
    const got = await made(pieced([72, 172, 302, 402], rows));
    expect(got.rows).toEqual(rows);
    expect(got.text).toEqual(AROUND);
  }, MS);

  it("keeps rows whose words are long and whose cells are mostly empty", async () => {
    const rows = [
      ["What was asked", "By"],
      ["Who had the ladder last and where it was left", ""],
      ["", "the smith"],
      ["Whether the oil can is to be filled before the frost", ""],
    ];
    const got = await made(pieced([72, 372, 472], rows));
    expect(got.rows).toEqual(rows);
    expect(got.text).toEqual(AROUND);
  }, MS);
});

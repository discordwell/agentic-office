// Text read as a time, a date or a number: after a save, a formula that reads a text through TIMEVALUE, DATEVALUE,
// VALUE, arithmetic or --text holds the value Excel shows. Every expected value is Excel's own, a row of
// engine/contracts/fixtures/sheet/excel-text-readings.tsv: what Excel 16.115 for Mac, set to a US English region,
// showed for 98 texts on 2026-12-15, through formulas written as these, ERR where it showed an error.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { CellValue } from "@agentic-office/contracts";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const TABLE = new URL(
  "../fixtures/sheet/excel-text-readings.tsv",
  import.meta.resolve("@agentic-office/contracts"),
);
const [HEAD = [], ...ROWS] = readFileSync(TABLE, "utf8")
  .split("\n")
  .filter((l) => l !== "")
  .map((l) => l.split("\t"));
/** Each column's formula, as the workbook that asked Excel wrote it, for row 2. */
const FORMULAS = [
  '=IFERROR(TIMEVALUE(A2),"ERR")',
  '=IFERROR(DATEVALUE(A2),"ERR")',
  '=IFERROR(VALUE(A2),"ERR")',
  '=IFERROR(A2*1,"ERR")',
  '=IFERROR(A2+0,"ERR")',
  "=N(A2)",
  '=IFERROR(ISNUMBER(--A2),"ERR")',
];
/** Excel takes the current year for a date written without one; the table was read in 2026. */
const NO_YEAR: ReadonlySet<string> = new Set(["14 December", "1/2", "14 Dec", "Dec-26"]);
const DAY_MS = 86_400_000;
const EPOCH = Date.UTC(1899, 11, 30);

/** A 2026 date's serial, moved to the same day of the year the test runs in. */
function thisYear(serial: number): number {
  const d = new Date(EPOCH + serial * DAY_MS);
  return (Date.UTC(new Date().getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()) - EPOCH) / DAY_MS;
}

/** The stored value as the table writes it: a number to as many places as Excel's shown number has. */
function shown(v: CellValue | null | undefined, like: string): string {
  if (v === null || v === undefined) return "(no value)";
  if (v.kind === "bool") return v.b ? "TRUE" : "FALSE";
  if (v.kind === "number")
    return Number.isNaN(Number(like)) ? String(v.n) : v.n.toFixed(like.split(".")[1]?.length ?? 0);
  return v.kind === "text" ? v.s : v.e;
}

function expected(text: string, excel: string): string {
  const n = Number(excel);
  if (!NO_YEAR.has(text) || Number.isNaN(n) || n === 0) return excel;
  return String(thisYear(n));
}

/** Sheet "Writings": the table's texts in A2 down, as text. */
function writings(): XSheet {
  const s = new XSheet("Writings");
  s.line(
    1,
    1,
    HEAD.map((v) => ({ v })),
  );
  ROWS.forEach(([text = ""], i) => s.put(i + 2, 1, { v: text }));
  return s;
}

describe("a formula that reads a text as a time, a date or a number", () => {
  it("holds the value Excel shows, for every text and form of the table", async () => {
    expect(ROWS).toHaveLength(98);
    const file = bookFile("Writings.xlsx", [writings()]);
    await runAo(["open", file], { PATH: "" });
    const path = join(`${file}.ao`, "sheets/Writings.md");
    const last = ROWS.length + 1;
    const lines = FORMULAS.map((f, j) => {
      const col = String.fromCharCode(66 + j);
      return `${col}2:${col}${last}: ${f}`;
    });
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
    expect((await runAo(["save", file], { PATH: "" })).exit).toBe(0);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    const sheet = m.model.sheets[0];
    const differ = ROWS.flatMap(([text = "", ...excel], i) =>
      FORMULAS.flatMap((_, j) => {
        const want = expected(text, excel[j] ?? "");
        const got = shown(sheet?.cells.get(i + 2, j + 2)?.cached, want);
        return got === want
          ? []
          : [`${HEAD[j + 1] ?? ""} of ${JSON.stringify(text)}: Excel ${want}, ao ${got}`];
      }),
    );
    expect(differ).toEqual([]);
  });
});

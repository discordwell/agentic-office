// Money typed as people write it, its sign or code before or after the number, stores the number and takes a number
// format that shows the sign where it was typed; text that is not plainly an amount stays text, and the receipt says
// how to write the number it may mean. A cell with a number format of its own keeps it, and the receipt says what the
// cell shows then. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { renderNumber } from "@agentic-office/service/core/sml";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const sheetPath = (file: string, sheet = "Sheet1"): string => join(`${file}.ao`, `sheets/${sheet}.md`);

/** A cell of column `col` in the saved first sheet: what it stores, and what its number format shows. */
function cell(file: string, row: number, col: number): readonly [number | string | null, string] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const i = c?.input;
  if (c === undefined || i === undefined) return [null, ""];
  if (i.kind === "text") return [i.s, i.s];
  if (i.kind !== "number") return [null, ""];
  const r = renderNumber(i, m.model.styles.xf(c.xf)?.code ?? "General", false);
  return [i.n, "shown" in r ? r.shown.trim() : "(not drawn)"];
}

/** A new workbook, `typed` written down column B of its one sheet, saved. */
async function saved(typed: readonly string[]): Promise<{ file: string; receipt: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Larder.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheetPath(file), `${typed.map((t, k) => `B${k + 1}: ${t}`).join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, receipt: r.text };
}

/** Typed, the number stored, and what the cell shows in a US English Excel. */
const AMOUNTS: readonly [string, number, string][] = [
  ["£12.50", 12.5, "£12.50"],
  ["-£12.50", -12.5, "-£12.50"],
  ["£-4", -4, "-£4"],
  ["(£12.50)", -12.5, "(£12.50)"],
  ["£1,200", 1200, "£1,200"],
  ["£0.0375", 0.0375, "£0.0375"],
  ["€15.50", 15.5, "€15.50"],
  ["12,50 €", 12.5, "12.50 €"],
  ["1.234,50 €", 1234.5, "1,234.50 €"],
  ["1 234,50 €", 1234.5, "1,234.50 €"],
  ["20€", 20, "20€"],
  ["CHF 40", 40, "CHF 40"],
  ["CHF 1'200.50", 1200.5, "CHF 1,200.50"],
  ["¥500", 500, "¥500"],
  ["₹1,200", 1200, "₹1,200"],
  ["₹1,20,000", 120_000, "₹120,000"],
  ["A$40", 40, "A$40"],
  ["250 kr", 250, "250 kr"],
  ["99,90 zł", 99.9, "99.90 zł"],
  ["GBP 1,250.00", 1250, "GBP 1,250.00"],
];

describe("money typed in a cell with no number format", () => {
  it("stores its number and shows its sign where it was typed", async () => {
    const { file } = await saved(AMOUNTS.map(([t]) => t));
    expect(AMOUNTS.map(([t], k) => [t, ...cell(file, k + 1, 2)])).toEqual(AMOUNTS);
  });

  it("reads back as the folder shows it: the lines typed again write nothing", async () => {
    const { file } = await saved(AMOUNTS.map(([t]) => t));
    const was = AMOUNTS.map((_, k) => cell(file, k + 1, 2));
    const lines = readFileSync(sheetPath(file), "utf8");
    expect(lines).toContain("12.50 €");
    writeFileSync(sheetPath(file), lines.replace("£12.50", "£13.50"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(cell(file, 1, 2)).toEqual([13.5, "£13.50"]);
    expect(AMOUNTS.slice(1).map((_, k) => cell(file, k + 2, 2))).toEqual(was.slice(1));
  });

  it("stays text where it is not plainly one amount, and the receipt gives the line that writes the number", async () => {
    const typed = ["£1.2m", "£12-£15", "€1.200", "£12,50", "£5 each"];
    const { file, receipt } = await saved(typed);
    expect(typed.map((_, k) => cell(file, k + 1, 2)[0])).toEqual(typed);
    expect(receipt).toContain("Sheet1!B3 €1.200 (as a number: €1,200 or €1.20)");
    expect(receipt).toContain("Sheet1!B4 £12,50 (as a number: £12.50)");
    expect(receipt).not.toMatch(/Sheet1!B[125] /u);
  });
});

describe("money typed in a column that has a number format", () => {
  /** Sheet "Larder": a crock and its outlay in dollars and cents a row. */
  function larder(): XSheet {
    const s = new XSheet("Larder");
    s.line(1, 1, [{ v: "Crock" }, { v: "Outlay" }]);
    for (const [k, outlay] of [12.5, 9, 7.25].entries())
      s.line(k + 2, 1, [{ v: `Cruet ${k + 1}` }, { v: outlay, s: { numFmt: '"$"#,##0.00' } }]);
    return s;
  }

  it("keeps the column's format, and the receipt says what the cell shows", async () => {
    const file = bookFile("Larder.xlsx", [larder()]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const lines = readFileSync(sheetPath(file, "Larder"), "utf8").trimEnd().replace("$9.00", "£8");
    writeFileSync(sheetPath(file, "Larder"), `${lines}\n+ | Cruet 4 | $20\n+ | Cruet 5 | £30\n`);
    const r = await runAo(["save", file], NO_RENDERER);
    expect(r.exit).toBe(0);
    expect([3, 5, 6].map((row) => cell(file, row, 2))).toEqual([
      [8, "$8.00"],
      [20, "$20.00"],
      [30, "$30.00"],
    ]);
    expect(r.text).toContain("Larder!B3, Larder!B6: typed £8, shows $8.00");
    expect(r.text).toContain('`B3: number "£"#,##0`');
    expect(r.text).not.toContain("Larder!B5: typed");
  });
});

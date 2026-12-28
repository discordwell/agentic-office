// A word written in a block's column of numbers: a column that holds a word already, or whose header is a date or a
// number, takes it, as Excel does; a column of numbers alone under a word refuses it, and the refusal says how to
// write it as text. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Rigging": a list of a label in B and its value in C from row 2, row 2's value `head`, row 5's `crew`. */
function rigging(head: XCell, crew: XCell): XSheet {
  const s = new XSheet("Rigging");
  const rows: [string, XCell][] = [
    ["first day", head],
    ["rounds", { v: 4 }],
    ["cap", { v: 1800 }],
    ["crew", crew],
    ["purse", { v: 700 }],
    ["toll", { v: 15 }],
    ["slack", { v: 9 }],
  ];
  rows.forEach(([label, value], k) => s.line(2 + k, 2, [{ v: label }, value]));
  return s;
}

/** C7 as the saved file holds it. */
function tollIn(file: string): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const v = m.model.sheets[0]?.cells.get(7, 3)?.cached;
  return v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
}

/** The book opened, the toll's row line given `value`, and saved: the receipt and the file. */
async function tollWritten(sheet: XSheet, value: string): Promise<[string, string]> {
  const file = bookFile("Rigging.xlsx", [sheet]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets", "Rigging.md");
  const laid = readFileSync(path, "utf8");
  expect(laid).toMatch(/^## B2:C8: a row a line.* · header row 2$/mu);
  expect(laid).toMatch(/^7 \| toll \| 15$/mu);
  writeFileSync(path, laid.replace(/^7 \| toll \| 15$/mu, `7 | toll | ${value}`));
  return [(await runAo(["save", file], NO_RENDERER)).text, file];
}

const DATE = { v: 46144, s: { numFmt: "yyyy-mm-dd" } };

describe("a word written in a block's column of numbers", () => {
  it("is written where the column holds a word already", async () => {
    const [receipt, file] = await tollWritten(rigging(DATE, { v: "osprey" }), "remitted");
    expect(tollIn(file)).toBe("remitted");
    expect(receipt).toContain("C7 15 → remitted");
    expect(receipt).not.toContain("holds numbers");
  });

  it("is written where the column's header is a date", async () => {
    const [receipt, file] = await tollWritten(rigging(DATE, { v: 3 }), "remitted");
    expect(tollIn(file)).toBe("remitted");
    expect(receipt).not.toContain("holds numbers");
  });

  it("is refused under a word over numbers alone, with the line that writes it as text", async () => {
    const [receipt, file] = await tollWritten(rigging({ v: "setting" }, { v: 3 }), "remitted");
    expect(tollIn(file)).toBe("15");
    expect(receipt).toContain(
      `column C "setting" holds numbers, and the line gave "remitted": write a number, or the text with a leading ' to keep it as text`,
    );
    const path = join(`${file}.ao`, "sheets", "Rigging.md");
    writeFileSync(path, readFileSync(path, "utf8").replace("7 | toll | remitted", "7 | toll | 'remitted"));
    expect((await runAo(["save", file], NO_RENDERER)).text).toContain("C7 15 → 'remitted");
    expect(tollIn(file)).toBe("remitted");
  });
});

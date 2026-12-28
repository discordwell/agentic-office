// A workbook save's stored values: a range line grown over more rows writes only the rows it adds, so the rows it held
// keep their values and the highlight over them grows; a save that leaves formula cells with no stored value names
// every one and never says the rest of the file is as it was; a typed number shows every digit it holds, and writing
// it back as the cell shows it keeps them.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile, roundedShown, shortColumn } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const items = (file: string): string => join(`${file}.ao`, "sheets/Items.md");

/** The stored value of each cell of column `col` in rows `rows` of the saved file's first sheet. */
function stored(file: string, col: number, rows: readonly number[]): (number | null)[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  return rows.map((row) => {
    const v = sheet?.cells.get(row, col)?.cached;
    return v?.kind === "number" ? v.n : null;
  });
}

describe("a workbook save's stored values", () => {
  it("fills only the rows a grown range line adds: the highlight over the rows it held grows, every row has its value", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(20, 10)]);
    await runAo(["open", file], NO_RENDERER);
    const text = readFileSync(items(file), "utf8");
    expect(text).toMatch(/^C2:C11: =A2\*B2/mu);
    writeFileSync(items(file), text.replace(/^C2:C11: =A2\*B2/mu, "C2:C21: =A2*B2"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    await runAo(["open", file, "--fresh"], NO_RENDERER);
    expect(readFileSync(items(file), "utf8")).toMatch(/^# conditional format on C2:C21: /mu);
    // Units are 3 × the row and price 10 + the row mod 7 (shortColumn).
    expect(stored(file, 3, [2, 11, 12, 21])).toEqual([72, 33 * 14, 36 * 15, 63 * 10]);
  });

  it("empties the cells a range line written over fewer rows no longer covers", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(20, 20)]);
    await runAo(["open", file], NO_RENDERER);
    const text = readFileSync(items(file), "utf8");
    expect(text).toMatch(/^C2:C21: =A2\*B2/mu);
    writeFileSync(items(file), text.replace(/^C2:C21: =A2\*B2/mu, "C2:C11: =A2*B2"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(stored(file, 3, [11, 12, 21])).toEqual([33 * 14, null, null]);
  });

  it("names every formula cell a save leaves with no stored value, and does not call the rest of the file as it was", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(20, 20)]);
    await runAo(["open", file], NO_RENDERER);
    const text = readFileSync(items(file), "utf8");
    // The engine has no BAHTTEXT, so these cells keep no value until Excel opens the file.
    writeFileSync(items(file), `${text.trimEnd()}\nD2:D21: =BAHTTEXT(A2)\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("Items!D2:D21");
    expect(saved.text).not.toContain("as it was");
  });
});

describe("a workbook save with --close", () => {
  it("never removes a folder whose lines the receipt keeps to fix", async () => {
    const file = bookFile("Items.xlsx", [shortColumn(5, 5)]);
    await runAo(["open", file], NO_RENDERER);
    const text = readFileSync(items(file), "utf8");
    // The same number written another way: the save has nothing to write.
    const same = text.replace(/^2 \| 6 \| /mu, "2 | 6.0 | ").replace(/^A2: 6$/mu, "A2: 6.0");
    expect(same).not.toBe(text);
    writeFileSync(items(file), same);
    const saved = await runAo(["save", file, "--close"], NO_RENDERER);
    const kept = saved.text.includes("Kept as you wrote them");
    expect({ kept, folder: existsSync(`${file}.ao`) }).not.toEqual({ kept: true, folder: false });
  });
});

describe("a typed number in a workbook's folder", () => {
  const ledger = (file: string): string => join(`${file}.ao`, "sheets/Ledger.md");

  it("shows every digit the file holds, so a number copied from the folder is the number in the file", async () => {
    const file = bookFile("Ledger.xlsx", [roundedShown()]);
    await runAo(["open", file], NO_RENDERER);
    const text = readFileSync(ledger(file), "utf8");
    const balance = /2,566,828(?:\.\d+)?/u.exec(text)?.[0] ?? "";
    writeFileSync(ledger(file), `${text.trimEnd()}\nD2: ${balance}\n`);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(stored(file, 4, [2])).toEqual([2566828.29]);
  });

  it("keeps the stored digits when a save writes the number back as the cell shows it", async () => {
    const file = bookFile("Ledger.xlsx", [roundedShown()]);
    await runAo(["open", file], NO_RENDERER);
    const text = readFileSync(ledger(file), "utf8");
    writeFileSync(ledger(file), text.replace(/2,566,828(?:\.\d+)?/u, "2566828"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(stored(file, 2, [2])).toEqual([2566828.29]);
    expect(saved.text).toContain("B2 keeps");
  });
});

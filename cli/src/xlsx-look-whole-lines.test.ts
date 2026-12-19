// A look line over whole columns, `B:B: italic`, or whole rows, `3:4: bold`, saves in seconds: the file holds the look
// as Excel writes one, each column's <col> style or each row's style, and the cells the sheet holds in those lines,
// never a cell for each row down to the sheet's last. format.md reads the line back as written, so a second save has
// nothing to save. Each save runs as the command line runs it, in a process of its own under a limit of its own, so a
// save that never ends fails here at the limit; the look is read from the saved file.
import { spawn } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import type { XfIndex } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const MAIN = join(import.meta.dirname, "main.ts");
const ENV = { PATH: "", AO_LIMIT_S: "30" };

/** `ao save` as the command line runs it; a save still going at the limit is stopped, and its answer kept. */
async function savedByCommand(file: string): Promise<{ exit: number | null; text: string }> {
  const child = spawn(process.execPath, [MAIN, "save", file], { env: ENV, stdio: "pipe" });
  let text = "";
  child.stdout.on("data", (d: Buffer) => (text += d.toString()));
  child.stderr.on("data", (d: Buffer) => (text += d.toString()));
  const exit = await new Promise<number | null>((done) => child.on("exit", done));
  const going = /goes on in process (\d+)/u.exec(text)?.[1];
  if (going !== undefined) process.kill(Number(going));
  return { exit, text };
}

/** Sheet "Sherd": a ware a row with its sieve count and a formula of it, rows 2 to 6, then their tally in row 7. */
function sherd(): XSheet {
  const s = new XSheet("Sherd");
  s.line(1, 1, ["Ware", "Sieve", "Bisque"].map((v) => ({ v })));
  const rows: [string, number][] = [
    ["Grog", 3],
    ["Frit", 2],
    ["Pug", 1],
    ["Cone", 4],
    ["Saggar", 2],
  ];
  rows.forEach(([w, n], k) =>
    s.line(k + 2, 1, [{ v: w }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]),
  );
  s.line(7, 1, [{ v: "Tally" }, { f: "SUM(B2:B6)", v: 12 }]);
  return s;
}

/** The workbook opened, each of `under`'s lines put right under its row's line, `looks` added to format.md. */
async function edited(
  looks: readonly string[],
  under: Readonly<Record<number, readonly string[]>> = {},
): Promise<string> {
  const file = bookFile("Sherd.xlsx", [sherd()]);
  await runAo(["open", file], ENV);
  const sheet = join(`${file}.ao`, "sheets/Sherd.md");
  const lines = readFileSync(sheet, "utf8").trimEnd().split("\n");
  const row = (l: string): number => Number(/^(\d+) \| /u.exec(l)?.[1] ?? 0);
  writeFileSync(sheet, `${lines.flatMap((l) => [l, ...(under[row(l)] ?? [])]).join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks.join("\n")}\n`);
  return file;
}

/** The look lines of format.md, its `#` lines left out. */
const lookLines = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "format.md"), "utf8")
    .split("\n")
    .filter((l) => l !== "" && !l.startsWith("#"));

/**
 * The saved sheet's looks: each column and each row with a style of its own, the word it gives, and each row's cells
 * with the word, "B italic", "3 bold", "4: Pug A bold, B bold, C bold"; the number of rows that hold cells.
 */
function saved(file: string, word: "italic" | "bold") {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const { model } = m;
  const s = model.sheets[0];
  if (s === undefined) throw new Error("no sheet");
  const has = (xf: XfIndex | null | undefined): boolean => {
    const font = xf === null || xf === undefined ? undefined : model.styles.classOf(xf)?.font;
    return word === "italic" ? font?.italic === true : font?.bold === true;
  };
  const letter = (col: number): string => String.fromCharCode(64 + col);
  return {
    cols: [...s.cols].filter(([, p]) => has(p.xf)).map(([col]) => `${letter(col)} ${word}`),
    rows: [...s.rows].filter(([, p]) => has(p.xf)).map(([row]) => `${row} ${word}`),
    /** The sheet's default width on each column given a look and no width, as Excel writes one. */
    widths: [...s.cols].map(([, p]) => p.size === s.defaultWidth),
    cells: s.cells.rowNumbers().map((row) => {
      const name = s.cells.get(row, 1)?.cached;
      const looks = s.cells.row(row).map((c) => `${letter(c.at.col)}${has(c.xf) ? ` ${word}` : ""}`);
      return `${row}: ${name?.kind === "text" ? name.s : ""} ${looks.join(", ")}`;
    }),
  };
}

describe("a look line over whole columns", () => {
  it("saves in seconds, as the column's style and its cells' own, and reads back the same", async () => {
    const file = await edited(["B:B: italic"]);
    const first = await savedByCommand(file);
    expect(first.text).toContain("format.md line 7: italic");
    expect(first.exit).toBe(0);
    expect(saved(file, "italic")).toEqual({
      cols: ["B italic"],
      rows: [],
      widths: [true],
      cells: [
        "1: Ware A, B italic, C",
        "2: Grog A, B italic, C",
        "3: Frit A, B italic, C",
        "4: Pug A, B italic, C",
        "5: Cone A, B italic, C",
        "6: Saggar A, B italic, C",
        "7: Tally A, B italic",
      ],
    });
    expect(lookLines(file)).toEqual(["B:B: italic"]);
    expect((await savedByCommand(file)).text).toContain("Nothing to save");
  });

  it("gives the look to a row the same save inserts, whose cells it writes", async () => {
    const file = await edited(["B:B: italic"], {
      3: ["insert 1 row after 3", "A4: Lute", "B4: 5"],
    });
    const first = await savedByCommand(file);
    expect(first.text).toContain("format.md line 7: italic, on B:B as the file now numbers it");
    expect(first.exit).toBe(0);
    const { cols, cells } = saved(file, "italic");
    expect({ cols, cells }).toEqual({
      cols: ["B italic"],
      cells: [
        "1: Ware A, B italic, C",
        "2: Grog A, B italic, C",
        "3: Frit A, B italic, C",
        "4: Lute A, B italic, C",
        "5: Pug A, B italic, C",
        "6: Cone A, B italic, C",
        "7: Saggar A, B italic, C",
        "8: Tally A, B italic",
      ],
    });
    expect((await savedByCommand(file)).text).toContain("Nothing to save");
  });

  it("grows with a column the same save inserts inside it", async () => {
    const file = await edited(["A:B: italic"], { 1: ["insert 1 column after A"] });
    const first = await savedByCommand(file);
    expect(first.text).toContain("format.md line 7: italic, on A:C as the file now numbers it");
    expect(first.exit).toBe(0);
    expect(saved(file, "italic").cols).toEqual(["A italic", "B italic", "C italic"]);
    expect(lookLines(file)).toEqual(["A:C: italic"]);
    expect((await savedByCommand(file)).text).toContain("Nothing to save");
  });
});

describe("a look line over whole rows", () => {
  it("saves as the rows' style and their cells' own, and reads back the same", async () => {
    const file = await edited(["3:4: bold"]);
    const first = await savedByCommand(file);
    expect(first.text).toContain("format.md line 7: bold");
    expect(first.exit).toBe(0);
    const { cols, rows, cells } = saved(file, "bold");
    expect({ cols, rows, cells: cells.slice(1, 5) }).toEqual({
      cols: [],
      rows: ["3 bold", "4 bold"],
      cells: [
        "2: Grog A, B, C",
        "3: Frit A bold, B bold, C bold",
        "4: Pug A bold, B bold, C bold",
        "5: Cone A, B, C",
      ],
    });
    expect(lookLines(file)).toEqual(["3:4: bold"]);
    expect((await savedByCommand(file)).text).toContain("Nothing to save");
  });
});

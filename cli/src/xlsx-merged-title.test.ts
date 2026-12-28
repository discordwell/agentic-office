// A title in cells merged across columns too narrow for it is cut off at their edge, where the same title not merged runs
// on over the empty cells beside it. On a sheet the save makes, the columns no line gives a width are made wide enough.
// Else the receipt, the look and the close name the cell, how wide its text and its columns are, and the ways out, each
// of which clears it. A date there shows ###.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const edit = (file: string, path: string, change: (text: string) => string): void =>
  writeFileSync(at(file, path), change(readFileSync(at(file, path), "utf8")));
const add = (file: string, path: string, line: string): void => edit(file, path, (t) => `${t.trimEnd()}\n${line}\n`);

async function save(file: string): Promise<string> {
  const said = await runAo(["save", file], NO_RENDERER);
  expect({ exit: said.exit, text: said.text }).toMatchObject({ exit: 0 });
  return said.text;
}

const TABLE = ["3 | Month | Barges | Tolls", "4 | March | 14 | 210", "5 | April | 22 | 330"];
const TITLE = "Barges by month at the lower lock";

/** A new workbook of these lines and looks, saved. */
async function made(lines: readonly string[], looks: readonly string[]): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Lock.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(at(file, "sheets/Sheet1.md"), [...lines, ...TABLE].join("\n"));
  add(file, "format.md", looks.join("\n"));
  return { file, text: await save(file) };
}

/** The widths of columns A to C and the height of row 1 in the saved file. */
function sizes(file: string): { readonly widths: number[]; readonly height: number } {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [s] = m.model.sheets;
  if (s === undefined) throw new Error("no sheet");
  return { widths: [1, 2, 3].map((c) => s.cols.get(c)?.size ?? s.defaultWidth), height: s.rows.get(1)?.size ?? 15 };
}

const cut = (text: string): string => /^.*\bA1 shows its text cut off.*$/mu.exec(text)?.[0] ?? "";
const LOOK = "A1: bold · size 12";

describe("a title merged over the columns of a table on a new sheet", () => {
  it("shows whole, as the columns no line gave a width are made wide enough for it", async () => {
    const { file, text } = await made([`A1: ${TITLE}`, "merge A1:C1"], [LOOK]);
    expect(cut(text)).toBe("");
    const wide = sizes(file).widths;
    expect(new Set(wide).size).toBe(1);
    expect(text).toContain(`- Sheet1 columns A:C ${wide[0]} wide, so that A1, merged over them, shows whole`);
    expect(wide.reduce((a, b) => a + b, 0)).toBeGreaterThan(30);
  });

  it("is named where lines gave the columns their widths, and each way out given clears it", async () => {
    const looks = ["widths: A:C 10", LOOK];
    const lines = [`A1: ${TITLE}`, "merge A1:C1"];
    const { file, text } = await made(lines, looks);
    const line = cut(text);
    expect(line).toMatch(
      /^- Sheet1 A1 shows its text cut off: it is about 3\d(?:\.\d)? wide, and A:C, over which it is merged, 30 together: set A:C 1\d on format\.md's widths line, or wrap it, or merge it over D too, `merge A1:D1`$/u,
    );
    expect(sizes(file).widths).toEqual([10, 10, 10]);
    edit(file, "format.md", (t) => t.replace("A:C 10", /set (A:C \d+) on/u.exec(line)?.[1] ?? ""));
    expect(cut(await save(file))).toBe("");

    const wrapped = await made(lines, looks);
    add(wrapped.file, "format.md", "A1: wrap");
    expect(cut(await save(wrapped.file))).toBe("");
    expect(sizes(wrapped.file).height).toBeGreaterThanOrEqual(30);

    const over = await made(lines, looks);
    add(over.file, "sheets/Sheet1.md", "merge A1:D1");
    expect(cut(await save(over.file))).toBe("");
  });

  it("is said by the look and by the close while it stands", async () => {
    const { file } = await made([`A1: ${TITLE}`, "merge A1:C1"], ["widths: A:C 10", LOOK]);
    const look = await runAo(["look", file], drawing([["Barges by month at the lo"]]));
    expect(cut(look.text)).toMatch(/^sheet "Sheet1": A1 shows its text cut off: .* set A:C 1\d on format\.md's widths line/u);
    const close = await runAo(["close", file], NO_RENDERER);
    expect(close.text).toMatch(/^- sheet "Sheet1", A1: shows its text cut off: .*Set A:C 1\d on format\.md's widths line/mu);
  });

  it("is not said of one that is not merged, which runs on over the empty cells", async () => {
    const { file, text } = await made([`A1: ${TITLE}`], ["widths: A:C 10", LOOK]);
    expect(text).not.toMatch(/cut off|so that A1/u);
    expect(sizes(file).widths).toEqual([10, 10, 10]);
  });
});

describe("merged cells of a file the save did not make", () => {
  /** Sheet "Lock" with a title, `date` in A9 merged over A9:B9, and columns 6 wide. */
  function lock(title: string): string {
    const s = new XSheet("Lock");
    s.line(1, 1, [{ v: title }]);
    for (const [k, l] of TABLE.entries()) s.line(3 + k, 1, l.split(" | ").slice(1).map((v) => ({ v: /^\d+$/u.test(v) ? Number(v) : v })));
    s.line(9, 1, [{ v: 51500, s: { numFmt: "d mmm yyyy" } }]);
    s.merges.push("A1:C1", "A9:B9");
    s.cols.push({ min: 1, max: 3, width: 8 });
    return bookFile("Lock.xlsx", [s]);
  }

  it("are not named by a save that leaves them as they were, and are by one that writes a longer title", async () => {
    const file = lock("Barges by month, both of the locks");
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    edit(file, "sheets/Lock.md", (t) => t.replace("| 210", "| 215"));
    expect(cut(await save(file))).toBe("");
    edit(file, "sheets/Lock.md", (t) => t.replace("both of the locks", "both of the locks and the weir"));
    expect(cut(await save(file))).toContain("A:C, over which it is merged, 24 together: wrap it");
  });

  it("show ### for a date they are too narrow for, which is never told to wrap", async () => {
    const file = lock("Barges");
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    add(file, "format.md", "A9: number dddd d mmmm yyyy");
    const line = /^- Lock A9 .*$/mu.exec(await save(file))?.[0] ?? "";
    expect(line).toMatch(/^- Lock A9 shows ###, not its value: it is about 2\d(?:\.\d)? wide, and A:B, over which it is merged, 16 together: set A:B 1\d on format\.md's widths line/u);
    expect(line).not.toContain("wrap");
  });
});

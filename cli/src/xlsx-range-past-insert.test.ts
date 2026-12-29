// A range line written again with its end moved down by exactly the rows the same save inserts among its rows, onto
// rows that hold nothing or a total, names the rows after the insert: its formula, or a look line's look, reaches the
// rows as laid out and the new ones, never the total row or the empty rows below the table, and the receipt says it
// was read so. Onto a row the same save types under the table, in a column its formula reads and leaving its own column
// empty, it is read as the folder numbers it, so that row takes the formula. Each result is read from the saved file.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

const CREW = ["Pike", "Carp", "Perch"];

/** Wages of three crew rows: rate × the quarter's factor in row 3, under a subtotal row 9 and a total row 11. */
const SECTION = [
  "C3: 1",
  "D3: 2",
  "A4: Unit",
  "B4: Rate",
  "C4: Q1",
  "D4: Q2",
  "A5: Wages",
  ...CREW.flatMap((name, k) => [`A${6 + k}: ${name}`, `B${6 + k}: ${10 * (k + 1)}`]),
  "C6:C8: =$B6*C$3",
  "D6:D8: =$B6*D$3",
  "A9: Wages total",
  "C9: =SUM(C6:C8)",
  "D9: =SUM(D6:D8)",
  "A11: All",
  "C11: =C9+D9",
];

/** Four rows of a count and its double, the doubles shown with two places, and a line of words two rows below. */
const TABLE = [
  "A1: Item",
  "B1: Count",
  "C1: Double",
  ...CREW.concat("Ling").flatMap((name, k) => [`A${2 + k}: ${name}`, `B${2 + k}: ${k + 1}`]),
  "C2:C5: =B2*2",
  "A7: Counted at dawn.",
];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** A new workbook of `lines` with format.md's `looks`, saved and opened again: its path. */
async function book(lines: readonly string[], looks: readonly string[] = []): Promise<string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Crew.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8")}${["## Sheet1", ...looks].join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** Each of `cells` of the saved sheet: a formula as stored with its value, else the value, and its number format. */
function saved(file: string, cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((at) => {
    const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
    const c = s?.cells.get(Number(row), col.charCodeAt(0) - 64);
    const v = c?.cached;
    const shown = v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
    const code = c === undefined ? "General" : (m.model.styles.classOf(c.xf)?.numberFormat.code ?? "General");
    return `${c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`} [${code}]`;
  });
}

/** The folder's sheet file, or format.md, with each [from, to] put in place. */
function edited(file: string, name: string, swaps: readonly [string | RegExp, string][]): void {
  const path = name === "format.md" ? join(`${file}.ao`, "format.md") : sheetPath(file);
  let text = readFileSync(path, "utf8");
  for (const [from, to] of swaps) {
    expect(text).toMatch(from);
    text = text.replace(from, to);
  }
  writeFileSync(path, text);
}

const save = async (file: string): Promise<[number, string]> => {
  const said = await runAo(["save", file], NO_RENDERER);
  return [said.exit, said.text];
};

describe("a range line whose end moves down by the rows the same save inserts", () => {
  it("never writes over the subtotal under the new row, and says how it was read", async () => {
    const file = await book(SECTION);
    edited(file, "sheet", [
      [/(\n8 \| Perch[^\n]*\n)/u, "$1+ | Bream | 40\n"],
      ["C6:C8: =$B6*C$3", "C6:C9: =$B6*C$3"],
      ["D6:D8: =$B6*D$3", "D6:D9: =$B6*D$3"],
    ]);
    const [exit, receipt] = await save(file);
    expect(exit).toBe(0);
    expect(saved(file, ["C9", "D9", "C10", "D10", "C12"])).toEqual([
      "=$B9*C$3 → 40 [General]",
      "=$B9*D$3 → 80 [General]",
      "=SUM(C6:C9) → 100 [General]",
      "=SUM(D6:D9) → 200 [General]",
      "=C10+D10 → 300 [General]",
    ]);
    expect(receipt).toContain("C6:C9 is read as the rows after the insert");
  });

  it("gives the new rows its formula and leaves the rows under the table empty", async () => {
    const file = await book(TABLE);
    edited(file, "sheet", [
      [/(\n5 \| Ling[^\n]*\n)/u, "$1+ | Bream | 5\n+ | Ruffe | 6\n"],
      ["C2:C5: =B2*2", "C2:C7: =B2*2"],
    ]);
    const [exit] = await save(file);
    expect(exit).toBe(0);
    expect(saved(file, ["C6", "C7", "C8", "C9", "A9"])).toEqual([
      "=B6*2 → 10 [General]",
      "=B7*2 → 12 [General]",
      " [General]",
      " [General]",
      "Counted at dawn. [General]",
    ]);
  });

  it("reaches a row typed under the table in the folder's numbers, as the guide writes it", async () => {
    const file = await book(TABLE);
    edited(file, "sheet", [
      [/(\n3 \| Carp[^\n]*\n)/u, "$1+ | Bream | 5\n"],
      [/(\n5 \| Ling[^\n]*\n)/u, "$16 | Ruffe | 6\n"],
      ["C2:C5: =B2*2", "C2:C6: =B2*2"],
    ]);
    const [exit, receipt] = await save(file);
    expect(exit).toBe(0);
    expect(saved(file, ["C4", "C6", "C7", "C8", "A8"])).toEqual([
      "=B4*2 → 10 [General]",
      "=B6*2 → 8 [General]",
      "=B7*2 → 12 [General]",
      " [General]",
      "Counted at dawn. [General]",
    ]);
    expect(receipt).not.toContain("read as the rows after the insert");
    expect(receipt).not.toContain("Left empty");
  });

  it("reads the rows after the insert when the row typed under the table holds only words the formula does not read", async () => {
    const file = await book(TABLE);
    edited(file, "sheet", [
      [/(\n3 \| Carp[^\n]*\n)/u, "$1+ | Bream | 5\n"],
      [/(\n5 \| Ling[^\n]*\n)/u, "$16 | Tallied at dusk.\n"],
      ["C2:C5: =B2*2", "C2:C6: =B2*2"],
    ]);
    const [exit, receipt] = await save(file);
    expect(exit).toBe(0);
    expect(saved(file, ["C4", "C6", "A7", "C7"])).toEqual([
      "=B4*2 → 10 [General]",
      "=B6*2 → 8 [General]",
      "Tallied at dusk. [General]",
      " [General]",
    ]);
    expect(receipt).toContain("C2:C6 is read as the rows after the insert");
  });

  it("as a look line gives its look to the new rows and not to the empty rows under the table", async () => {
    const file = await book(TABLE, ["C2:C5: number 0.00"]);
    edited(file, "sheet", [[/(\n5 \| Ling[^\n]*\n)/u, "$1+ | Bream | 5\n+ | Ruffe | 6\n"]]);
    edited(file, "format.md", [["C2:C5: number 0.00", "C2:C7: number 0.0"]]);
    const [exit, receipt] = await save(file);
    expect(exit).toBe(0);
    expect(saved(file, ["C2", "C7", "C8", "C9"])).toEqual([
      "=B2*2 → 2 [0.0]",
      "=B7*2 → 12 [0.0]",
      " [General]",
      " [General]",
    ]);
    expect(receipt).toContain("read as the rows after the insert, on C2:C7");
  });

  it("as a look line on a column yet empty reaches the last row the folder shows", async () => {
    const file = await book(TABLE);
    edited(file, "sheet", [[/(\n3 \| Carp[^\n]*\n)/u, "$1+ | Bream | 5\n"]]);
    edited(file, "format.md", [["## Sheet1\n", "## Sheet1\nD2:D5: number 0.0\n"]]);
    const [exit, receipt] = await save(file);
    expect(exit).toBe(0);
    expect(saved(file, ["D1", "D2", "D4", "D6", "D7"])).toEqual([
      " [General]",
      " [0.0]",
      " [0.0]",
      " [0.0]",
      " [General]",
    ]);
    expect(receipt).toContain("on D2:D6 as the file now numbers it");
  });

  it("is not read into a line that nobody wrote again, whose last row reads nothing", async () => {
    const file = await book(["A1: Client", "B1: Net", "C1: Share", ...CREW.flatMap((name, k) => [`A${2 + k}: ${name}`, `B${2 + k}: ${10 * (k + 1)}`]), "A5: Total", "B5: =SUM(B2:B4)", "C2:C6: =B2/$B$5"]);
    edited(file, "sheet", [[/(\n1 \| Client[^\n]*\n)/u, "$1insert 1 row before 4\n"]]);
    const [exit, receipt] = await save(file);
    expect(exit).toBe(0);
    expect(saved(file, ["C2", "C3", "C4", "C5", "C6", "C7"]).map((c) => c.split(" ")[0])).toEqual([2, 3, 4, 5, 6, 7].map((n) => `=B${n}/$B$6`));
    expect(receipt).not.toContain("is read as the rows after the insert");
  });
  it("gives a row of an insert line the total by its new number, as it gives it the others", async () => {
    const file = await book(["A1: Client", "B1: Net", "C1: Share", ...CREW.flatMap((name, k) => [`A${2 + k}: ${name}`, `B${2 + k}: ${10 * (k + 1)}`]), "A5: Total", "B5: =SUM(B2:B4)", "C2:C4: =B2/$B$5"]);
    edited(file, "sheet", [
      [/(\n1 \| Client[^\n]*\n)/u, "$1insert 1 row before 4\n"],
      ["C2:C4: =B2/$B$5", "C2:C5: =B2/$B$6"],
    ]);
    const [exit] = await save(file);
    expect(exit).toBe(0);
    expect(saved(file, ["C2", "C3", "C4", "C5"]).map((c) => c.split(" ")[0])).toEqual([2, 3, 4, 5].map((n) => `=B${n}/$B$6`));
  });
});

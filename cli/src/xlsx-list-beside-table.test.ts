// A list beside a table, a block of settings past an empty column, shares the table's rows, so each row's line holds
// both. A line under the block's heading says which columns are a list of their own, that whole rows move both, and where the
// table's next row goes when the list is the longer; a `+ |` line under rows that hold the list alone is refused with
// the line to write, where it left a gap in the table; and a row deleted names what went of the list with it.
import { appendFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const sheetOf = (file: string): string => join(`${file}.ao`, "sheets", "Sheet1.md");
const read = (file: string): string => readFileSync(sheetOf(file), "utf8");
const save = async (file: string): Promise<string> => (await runAo(["save", file], NO_RENDERER)).text;

const SETTINGS = [["Rate per week", 4.5], ["Weeks at most", 20], ["Discount past", 10], ["Fund", 400], ["Paid by", "May"], ["Kept by", "Quince"]];

/** A new workbook of four boats' weeks, rate and dues in A1:D5, and `count` settings in F and G from row 2 on. */
async function boats(count: number, more: readonly string[] = []): Promise<string> {
  const file = written("Boats.xlsx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], NO_RENDERER);
  const lines = ["A1: Boat", "B1: Weeks", "C1: Rate", "D1: Owed", "C2:C5: =$G$2", "D2:D5: =B2*C2"];
  for (const [i, boat] of ["Skiff", "Punt", "Canoe", "Dory"].entries()) lines.push(`A${i + 2}: ${boat}`, `B${i + 2}: ${i + 3}`);
  if (count > 0) lines.push("F1: Settings");
  for (const [i, [name, value]] of SETTINGS.slice(0, count).entries()) lines.push(`F${i + 2}: ${name}`, `G${i + 2}: ${value}`);
  appendFileSync(sheetOf(file), `${[...lines, ...more].join("\n")}\n`);
  const saved = await save(file);
  expect(saved).not.toContain("Not written");
  return file;
}
/** The heading line of the sheet's one block, and the line under it. */
const heading = (file: string): string => {
  const lines = read(file).split("\n");
  const at = lines.findIndex((l) => l.startsWith("## "));
  return lines.slice(at, at + 2).join("\n");
};
const OWN = "\n# F to G, past the empty column E, are a list of their own: a row put in or deleted moves its cells too, and a sort is of the list whose column it names";

describe("a list beside a table", () => {
  it("is named under the heading of the rows it shares, with where the shorter table goes on", async () => {
    expect(heading(await boats(4))).toMatch(new RegExp(`header row 1${OWN}$`, "u"));
    expect(heading(await boats(6))).toMatch(
      new RegExp(`header row 1${OWN}; A to D end on row 5, so their next row is written on row 6's line$`, "u"),
    );
  });

  it("is told of figures past an empty column, and not of a table alone or of one laid out with empty columns between its own", async () => {
    expect(heading(await boats(0))).toMatch(/header row 1\n1 \|/u);
    const [paid, left] = ["F", "H"].map((col) => [`${col}1: ${col === "F" ? "Paid" : "Left"}`, ...[2, 3, 4, 5].map((row) => `${col}${row}: ${row - 1}`)]);
    expect(heading(await boats(0, paid ?? []))).toContain("\n# F, past the empty column E, is a list of its own");
    expect(heading(await boats(0, [...(paid ?? []), ...(left ?? [])]))).toMatch(/^## A1:H5: .*header row 1\n1 \|/u);
  });

  it("is no list of its own from the save on that puts a filter over both", async () => {
    const file = await boats(0, ["F1: Paid", ...[2, 3, 4, 5].map((row) => `F${row}: ${row - 1}`)]);
    expect(heading(file)).toContain("is a list of its own");
    appendFileSync(sheetOf(file), "filter A1:F5\n");
    expect(await save(file)).toMatch(/^Saved/u);
    expect(read(file)).toContain("# filter buttons on A1:F5");
    expect(heading(file)).toMatch(/^## A1:F5: .*header row 1\n1 \|/u);
  });

  it("keeps a new row from going under the list's rows, with the line to write", async () => {
    const file = await boats(6);
    appendFileSync(sheetOf(file), "+ | Raft | 4\n");
    expect(await save(file)).toContain(
      "+ | Raft | 4: rows 6 to 7 hold only the list in F to G, and the table in A to D ends on row 5, so the new row would leave a gap in it: write its cells on row 6's line, `6 | Raft | 4 |  |  |  | Paid by | May`",
    );
    const now = read(file).replace(/^\+ \| Raft \| 4\n/mu, "").replace(/^6 \| .*$/mu, "6 | Raft | 4 | =$G$2 | =B6*C6 |  | Paid by | May");
    writeFileSync(sheetOf(file), now);
    expect(await save(file)).toMatch(/^Saved Boats\.xlsx: 4 changes written/u);
    expect(read(file)).toContain("6 | Raft | 4 | → 4.5 | → 18 |  | Paid by | May");
  });

  it("is named with the cells that went with a deleted row", async () => {
    const file = await boats(4);
    writeFileSync(sheetOf(file), read(file).replace(/^3 \| .*\n/mu, ""));
    expect(await save(file)).toContain(
      'Sheet1 row 3 took F3 "Weeks at most" and G3 "20" with it, of the list beside the table: write them again in that list if they are to stay',
    );
  });
});

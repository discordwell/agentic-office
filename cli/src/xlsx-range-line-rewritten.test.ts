// A range line of the folder, `D14:D15: =B14-C14`, taken out while other lines of the file write its cells, each once:
// the save emptied each of its cells too, so a cell had two writes, "line 13 writes D14 too", and was not written though
// it had one line. Each such refusal is a pass over the whole book, so a sheet of 900 rows took minutes. A cell line
// taken out under a new range line was emptied the same way, and the range line was not written.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Twine": a header in row 4, then from row 14 `pairs` of two rows, two empty rows after each; D is paid - due. */
function twine(pairs: number): string {
  const s = new XSheet("Twine");
  s.line(1, 1, [{ v: "Twine to query" }]);
  s.line(4, 1, ["Twine", "Paid", "Due", "Over"].map((v) => ({ v })));
  for (let k = 0; k < pairs; k++)
    for (const r of [14 + k * 4, 15 + k * 4])
      s.line(r, 1, [{ v: `Hemp ${r}` }, { v: 9 }, { v: 7 }, { f: `B${r}-C${r}`, v: 2 }]);
  return bookFile("Twine.xlsx", [s]);
}

/** The workbook opened, its sheet's file through `edit`, and saved. */
async function saved(file: string, edit: (text: string) => string, env = {}): Promise<{ exit: number; text: string }> {
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Twine.md");
  const text = readFileSync(path, "utf8");
  expect(text).toContain("D14:D15: =B14-C14");
  writeFileSync(path, edit(text));
  return runAo(["save", file], { ...NO_RENDERER, ...env });
}

/** The cells of the saved sheet, each its formula or its value. */
function cellsOf(file: string): (at: readonly [number, number]) => string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return ([row, col]) => {
    const c = m.model.sheets[0]?.cells.get(row, col);
    const v = c?.cached;
    return c?.formula != null ? `=${c.formula.stored}` : v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
  };
}

/** The sheet's file written anew, a row a line from row 5 to `last`, each with a number first and its formula last. */
const inRows = (last: number, formula: (r: number) => string): string[] => [
  "A1: Twine to query",
  `## A4:E${last}: a row a line, its cells in columns A to E · header row 4`,
  "4 | No. | Twine | Paid | Due | Over",
  ...Array.from({ length: last - 4 }, (_, k) => `${k + 5} | ${k + 1} | Hemp ${k + 5} | 9 | 7 | ${formula(k + 5)}`),
];

describe("a range line taken out while other lines write its cells", () => {
  it("leaves each cell to its row's line", async () => {
    const file = twine(1);
    const { exit, text } = await saved(file, () => `${inRows(16, (r) => `=C${r}-D${r}`).join("\n")}\n`);
    expect(exit, text).toBe(0);
    expect(text).not.toContain("Not written");
    const at = cellsOf(file);
    expect([at([14, 4]), at([15, 4]), at([14, 5]), at([15, 5])]).toEqual(["7", "7", "=C14-D14", "=C15-D15"]);
  });

  it("leaves a cell to a range line that covers a part of it, and empties the other", async () => {
    const file = twine(1);
    const { exit, text } = await saved(file, (t) => t.replace(/^D14:D15: .*$/mu, "D13:D14: =B13*2"));
    expect(exit, text).toBe(0);
    const at = cellsOf(file);
    expect([at([13, 4]), at([14, 4]), at([15, 4])]).toEqual(["=B13*2", "=B14*2", ""]);
  });

  it("empties the cells no line names", async () => {
    const file = twine(1);
    expect((await saved(file, (t) => t.replace(/^D14:D15: .*\n/mu, ""))).exit).toBe(0);
    const at = cellsOf(file);
    expect([at([14, 3]), at([14, 4]), at([15, 4])]).toEqual(["7", "", ""]);
  });
});

it("a cell line taken out under a new range line takes that line's formula", async () => {
  const file = twine(1);
  const { exit, text } = await saved(file, (t) => t.replace(/^C1[45]: .*\n/gmu, "").replace(/^D14:D15/mu, "C14:C15: =B14/3\nD14:D15"));
  expect(exit, text).toBe(0);
  const at = cellsOf(file);
  expect([at([14, 3]), at([15, 3])]).toEqual(["=B14/3", "=B15/3"]);
});

// One pass over the book takes a few seconds; a pass for each cell refused ran out of any time a save has.
it("a sheet of 1000 rows with 250 such lines is written again within a save's time", async () => {
  const file = twine(250);
  const { exit, text } = await saved(file, () => `${inRows(1013, (r) => `=C${r}-D${r}`).join("\n")}\n`, { AO_LIMIT_S: "40" });
  expect(exit, text.slice(0, 2000)).toBe(0);
  const at = cellsOf(file);
  expect([at([1010, 4]), at([1011, 5])]).toEqual(["7", "=C1011-D1011"]);
});

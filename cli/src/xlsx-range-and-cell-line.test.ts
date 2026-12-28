// A range line's formula changed and a cell line inside its range added in one save: the later line takes its cell,
// as two lines of values do, and the range line fills the rest of its cells; the receipt says which line the cell
// took, and no refusal says the workbook changed under a line. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const TASKS = ["rake", "hoe", "mulch", "prune", "water"];
const HOURS = [3, 2, 1, 4, 2];

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Five tasks, their hours and twice the hours in a range line, under a total; saved and opened anew. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Tasks.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const rows = TASKS.flatMap((t, k) => [`A${k + 2}: ${t}`, `B${k + 2}: ${HOURS[k] ?? 0}`]);
  const lines = ["A1: Task", "B1: Hours", "C1: Twice", ...rows, "C2:C6: =B2*2", "A7: Total", "B7: =SUM(B2:B6)"];
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** Each of `cells` of the saved sheet: its formula as stored, then its value. */
function saved(file: string, cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((at) => {
    const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
    const c = s?.cells.get(Number(row), col.charCodeAt(0) - 64);
    const v = c?.cached;
    return `=${c?.formula?.stored ?? ""} → ${v?.kind === "number" ? String(v.n) : ""}`;
  });
}

describe("a range line changed with a cell line inside its range", () => {
  it("leaves the cell to the later line and fills the others", async () => {
    const file = await book();
    const was = readFileSync(sheetPath(file), "utf8");
    expect(was).toContain("C2:C6: =B2*2\n");
    writeFileSync(sheetPath(file), `${was.replace("C2:C6: =B2*2", "C2:C6: =B2*3")}C4: =B4*5\n`);
    const first = await runAo(["save", file], NO_RENDERER);
    expect(first.text).not.toMatch(/changed under this line|not written/u);
    expect(first.text).toMatch(/C4 takes line \d+'s =B4\*5, written over line \d+'s =B4\*3/u);
    expect(first.exit).toBe(0);
    expect(saved(file, ["C2", "C3", "C4", "C5", "C6"])).toEqual([
      "=B2*3 → 9",
      "=B3*3 → 6",
      "=B4*5 → 5",
      "=B5*3 → 12",
      "=B6*3 → 6",
    ]);
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
  });
});

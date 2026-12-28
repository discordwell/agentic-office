// A range line of one value written over cells the folder shows in their row lines: each cell is written against what
// the folder shows in it, as a cell line of its own is, and the receipt names what it held; a cell that holds the
// value already asks for nothing. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const TASKS = ["rake", "hoe", "mulch", "prune", "water"];
const HOURS = [3, 2, 1, 5, 2];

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

/** Each of `cells` of the saved sheet: its formula as stored, or its value. */
function saved(file: string, cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((at) => {
    const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
    const c = s?.cells.get(Number(row), col.charCodeAt(0) - 64);
    const v = c?.cached;
    return c?.formula != null ? `=${c.formula.stored}` : v?.kind === "number" ? String(v.n) : "";
  });
}

describe("a range line of one value over cells the row lines show", () => {
  it("writes each cell against what the folder shows in it", async () => {
    const file = await book();
    writeFileSync(sheetPath(file), `${readFileSync(sheetPath(file), "utf8")}B2:B5: 5\n`);
    const first = await runAo(["save", file], NO_RENDERER);
    expect(first.text).not.toMatch(/changed under this line|not written/u);
    expect(first.text).toMatch(/line \d+: B2 3 → 5; B3 2 → 5; B4 1 → 5\n/u);
    expect(first.exit).toBe(0);
    expect(saved(file, ["B2", "B3", "B4", "B5", "B6", "B7"])).toEqual(["5", "5", "5", "5", "2", "=SUM(B2:B6)"]);
    expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing to save/u);
  });
});

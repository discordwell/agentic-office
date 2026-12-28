// A note on a cell beside a block of rows, which no cell of the block's columns holds, is a line under its row's like
// any other: it was in the workbook and in no file of the folder, so a note put one cell too far could not be seen,
// changed or taken out.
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

/** A list of four gates in A3:B7 with notes in it, beside it, beside its header and under it; its file's path. */
async function noted(): Promise<{ readonly file: string; readonly path: string }> {
  const s = new XSheet("Gates");
  s.line(1, 1, [{ v: "Gate checks" }]);
  s.line(3, 1, [{ v: "Gate" }, { v: "Turns" }]);
  ["Upper", "Middle", "Lower", "Spill"].forEach((v, k) => s.line(k + 4, 1, [{ v }, { v: 12 - k }]));
  const file = bookFile("Gates.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets", "Gates.md");
  const notes = ["B4: Counted twice.", "D3: Turns are full turns.", "C5: Stiff since May.", "F9: Ask before moving any."];
  const lines = notes.map((n) => `  note on ${n}`);
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return { file, path };
}

/** The saved file's notes, "C5 Stiff since May.". */
function notesOf(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const notes = m.model.sheets[0]?.notes ?? [];
  return notes.map((n) => `${String.fromCharCode(64 + n.at.col)}${n.at.row} ${n.text}`).toSorted();
}

describe("a note on a cell beside a block of rows", () => {
  it("is a line under its row's, as one in the block and one under it are", async () => {
    const { path } = await noted();
    const lines = readFileSync(path, "utf8").split("\n");
    const under = (row: string): string => lines[lines.findIndex((l) => l.startsWith(row)) + 1] ?? "";
    expect(under("3 | Gate")).toMatch(/^ {2}note on D3: Turns are full turns\.$/u);
    expect(under("4 | Upper")).toMatch(/^ {2}note on B4: Counted twice\.$/u);
    expect(under("5 | Middle")).toMatch(/^ {2}note on C5: Stiff since May\.$/u);
    expect(lines.filter((l) => l.includes("note on F9"))).toHaveLength(1);
  });

  it("is changed and taken out by its line, and stays where neither is done", async () => {
    const { file, path } = await noted();
    const text = readFileSync(path, "utf8");
    writeFileSync(path, text.replace("Stiff since May.", "Stiff since June.").replace(/\n {2}note on D3.*/u, ""));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit, saved.text).toBe(0);
    expect(notesOf(file)).toEqual(["B4 Counted twice.", "C5 Stiff since June.", "F9 Ask before moving any."]);
  });
});

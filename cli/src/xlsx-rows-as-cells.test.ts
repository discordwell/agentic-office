// A sheet laid out as row lines and written back as cell lines keeps its rows: the cell lines are the rows' new form,
// so only what they change is written and no row is deleted. A row of such a block that no line names is emptied and
// kept, as the cell lines give each cell the address it ends at, and so is a cell no line names. Each result is read
// from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Larder": jars counted with each one's share of the sum, then bins of tins with each one's share of 8. */
function larder(): XSheet {
  const s = new XSheet("Larder");
  s.put(1, 1, { v: "Larder count" });
  s.line(3, 1, [{ v: "Jar" }, { v: "Count" }, { v: "Share" }]);
  const jars: [string, number][] = [
    ["Damson", 12],
    ["Sloe", 7],
    ["Quince", 11],
  ];
  jars.forEach(([name, n], k) =>
    s.line(4 + k, 1, [{ v: name }, { v: n }, { f: `B${4 + k}/$B$7`, v: n / 30 }]),
  );
  s.line(7, 1, [{ v: "Sum" }, { f: "SUM(B4:B6)", v: 30 }]);
  s.line(9, 1, [{ v: "Bin" }, { v: "Tins" }, { v: "Share" }]);
  const bins: [string, number][] = [
    ["Upper", 3],
    ["Middle", 5],
    ["Lower", 0],
  ];
  bins.forEach(([name, n], k) =>
    s.line(10 + k, 1, [{ v: name }, { v: n }, { f: `B${10 + k}/8`, v: n / 8 }]),
  );
  s.put(14, 1, { v: "Counted at dusk." });
  return s;
}

/** The sheet as cell lines, Sloe's count `sloe` and the middle bin's tins `middle`, the last bin's lines left out when not `lower`. */
function cellLines(sloe: number, middle: number, lower = true): string {
  const rows: [number, string, number | string, string][] = [
    [3, "Jar", "Count", "Share"],
    [4, "Damson", 12, "=B4/$B$7"],
    [5, "Sloe", sloe, "=B5/$B$7"],
    [6, "Quince", 11, "=B6/$B$7"],
    [9, "Bin", "Tins", "Share"],
    [10, "Upper", 3, "=B10/8"],
    [11, "Middle", middle, "=B11/8"],
    ...(lower ? [[12, "Lower", 0, "=B12/8"] as [number, string, number, string]] : []),
  ];
  return [
    "A1: Larder count",
    ...rows.flatMap(([r, a, b, c]) => [`A${r}: ${a}`, `B${r}: ${b}`, `C${r}: ${c}`]),
    "A7: Sum",
    "B7: =SUM(B4:B6)",
    "A14: Counted at dusk.",
    "",
  ].join("\n");
}

/** Each filled cell of the saved sheet, by address: a value, or a formula as stored. */
function saved(file: string): Record<string, string> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const out: Record<string, string> = {};
  for (const row of s?.cells.rowNumbers() ?? [])
    for (const c of s?.cells.row(row) ?? []) {
      const v = c.cached;
      const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
      out[`${"ABC"[c.at.col - 1] ?? "?"}${row}`] = c.formula == null ? shown : `=${c.formula.stored}`;
    }
  return out;
}

/** The book opened, its sheet file replaced by `text`, and saved: the save's exit code, its receipt and the file. */
async function written(text: string): Promise<[number, string, string]> {
  const file = bookFile("Larder.xlsx", [larder()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Larder.md");
  const laid = readFileSync(sheet, "utf8");
  expect(laid).toContain("## A3:C7: a row a line");
  expect(laid).toContain("## A9:C12: a row a line");
  writeFileSync(sheet, text);
  const said = await runAo(["save", file], NO_RENDERER);
  return [said.exit, said.text, file];
}

describe("a sheet of row lines written back as cell lines", () => {
  it("keeps every row and writes only the two counts it changed", async () => {
    const [exit, receipt, file] = await written(cellLines(8, 6));
    expect(receipt).not.toContain("deleted");
    expect(saved(file)).toEqual({
      A1: "Larder count",
      A3: "Jar",
      B3: "Count",
      C3: "Share",
      A4: "Damson",
      B4: "12",
      C4: "=B4/$B$7",
      A5: "Sloe",
      B5: "8",
      C5: "=B5/$B$7",
      A6: "Quince",
      B6: "11",
      C6: "=B6/$B$7",
      A7: "Sum",
      B7: "=SUM(B4:B6)",
      A9: "Bin",
      B9: "Tins",
      C9: "Share",
      A10: "Upper",
      B10: "3",
      C10: "=B10/8",
      A11: "Middle",
      B11: "6",
      C11: "=B11/8",
      A12: "Lower",
      B12: "0",
      C12: "=B12/8",
      A14: "Counted at dusk.",
    });
    expect(receipt).toMatch(/^Saved Larder\.xlsx: 2 changes written\. Its pages are not drawn\.\n.*B5 7 → 8\n.*B11 5 → 6\n/u);
    expect(receipt).not.toContain("Not written");
    expect(exit).toBe(0);
  });

  // Every block written back as cell lines makes the file the sheet, so a cell no line names is emptied: a cell kept
  // there would sit beside lines that no longer give it. A file that keeps a block's heading keeps such a cell.
  it("empties a cell of such a row that no line names, as the sheet is written back whole", async () => {
    const [, receipt, file] = await written(cellLines(7, 5).replace("A5: Sloe\n", ""));
    expect(saved(file).A5 ?? "").toBe("");
    expect(receipt).toContain("A5 Sloe → (empty)");
    expect(receipt).toContain("written back whole as cell lines");
  });

  it("empties and keeps a row of such a block whose line is gone with no line for its cells", async () => {
    const [, receipt, file] = await written(cellLines(7, 5, false));
    expect(receipt).not.toContain("row 12 deleted");
    expect(receipt).toContain("row 12 is emptied, not deleted");
    expect(receipt).toContain("write `delete rows 12`");
    const cells = saved(file);
    expect([cells.A11, cells.A12 ?? "", cells.B12 ?? "", cells.C12 ?? "", cells.A13, cells.A14, cells.A5]).toEqual([
      "Middle",
      "",
      "",
      "",
      undefined,
      "Counted at dusk.",
      "Sloe",
    ]);
  });
});

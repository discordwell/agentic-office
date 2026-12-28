// One formula over a block of cells, as Excel fills one over a selection: each cell takes it with its relative
// references moved by the cell's offset from the block's first cell, and its $-fixed parts kept.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { cellText } from "@agentic-office/service/ao/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Grid": rates 10 and 20 in B1:C1, counts 1, 2 and 3 in A2:A4. */
function grid(): XSheet {
  const s = new XSheet("Grid");
  s.line(1, 1, [{ v: "Count" }, { v: 10 }, { v: 20 }]);
  for (let r = 2; r <= 4; r++) s.line(r, 1, [{ v: r - 1 }]);
  return s;
}

/** The saved file's cell as the folder shows it: its formula, then the value it shows. */
function shows(file: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  return c === undefined ? "" : cellText(c, m.model);
}

describe("a formula over a block", () => {
  it("fills every cell of the block, each reference moved as Excel moves it", async () => {
    const file = bookFile("Grid.xlsx", [grid()]);
    await runAo(["open", file], NO_RENDERER);
    const path = join(`${file}.ao`, "sheets/Grid.md");
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\nB2:C4: =$A2*B$1\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.text).not.toMatch(/runs along one row or one column/u);
    expect(shows(file, 2, 2)).toBe("=$A2*B$1 → 10");
    expect(shows(file, 2, 3)).toBe("=$A2*C$1 → 20");
    expect(shows(file, 3, 3)).toBe("=$A3*C$1 → 40");
    expect(shows(file, 4, 2)).toBe("=$A4*B$1 → 30");
    expect(shows(file, 4, 3)).toBe("=$A4*C$1 → 60");
  });
});

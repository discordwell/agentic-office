// A bare | parts cells wherever a line of a sheet's file holds one: after one cell's address, `A2: Whelk | 10 | 200`,
// after a range's, and on a line with no row. The save writes each part in its own cell, as a row's line does, says it
// once for all such lines, and `\|` is a bar of a cell's own text. Each result is read from the saved file.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const sheetFile = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");
const save = (file: string) => runAo(["save", file], NO_RENDERER);

/** A new workbook with `text` as its sheet's file, saved. */
async function typed(text: string) {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Creels.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(sheetFile(file), text);
  return { file, ...(await save(file)) };
}
/** A sheet of rows under a header the folder shows a row a line, saved, and `lines` typed at the end of the file, saved. */
async function added(lines: string) {
  const { file, exit, text } = await typed("1 | Creel | Whelks | Cost\n2 | North | 4 | 12\n3 | South | 7 | 21\n4 | Middle | 5 | 15\n5 | Outer | 9 | 27\n");
  expect(exit, text).toBe(0);
  expect(readFileSync(sheetFile(file), "utf8")).toContain("\n3 | South | 7 | 21\n");
  appendFileSync(sheetFile(file), lines);
  return { file, ...(await save(file)) };
}

/** The saved sheet's cells, a formula as stored, else its value. */
function cells(file: string): Record<string, string | number> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const out: Record<string, string | number> = {};
  for (const row of s?.cells.rowNumbers() ?? [])
    for (const c of s?.cells.row(row) ?? []) {
      const v = c.cached;
      const shown = v?.kind === "number" ? v.n : v?.kind === "text" ? v.s : null;
      const held = c.formula === null ? shown : `=${c.formula.stored}`;
      if (held !== null) out[`${String.fromCharCode(64 + c.at.col)}${row}`] = held;
    }
  return out;
}

describe("cells between bars", () => {
  it("after a cell's address are cells from that one on, said once for all the lines", async () => {
    const { file, exit, text } = await typed(
      "A1: Creel | Whelks | Cost | Share\nA2: North | 10 | 200 | 50%\nA3: South | 5 | =B3*20 | =C3/C2\n",
    );
    expect(exit, text).toBe(0);
    expect(cells(file)).toEqual({
      A1: "Creel", B1: "Whelks", C1: "Cost", D1: "Share",
      A2: "North", B2: 10, C2: 200, D2: 0.5,
      A3: "South", B3: 5, C3: "=B3*20", D3: "=C3/C2",
    });
    expect(text.match(/side by side/gu)).toHaveLength(1);
    expect(text).toContain("Sheet1: rows 1 to 3 from column A read as cells side by side");
  });

  it("after a range's address fill it along its row or down its column", async () => {
    const { file, exit, text } = await typed("B2:D2: Creel | Whelks | Cost\nB3:B5: North | South | East\nC3:D3: 4 | =C3*3\n");
    expect(exit, text).toBe(0);
    expect(cells(file)).toEqual({ B2: "Creel", C2: "Whelks", D2: "Cost", B3: "North", B4: "South", B5: "East", C3: 4, D3: "=C3*3" });
  });

  it("after an address with no colon, and before a bar at the end, are the same cells", async () => {
    const { file, exit, text } = await typed("A1 | Creel | Whelks |\nA2: | North | 10 |\n");
    expect(exit, text).toBe(0);
    expect(cells(file)).toEqual({ A1: "Creel", B1: "Whelks", A2: "North", B2: 10 });
  });

  it("are parted outside a formula's quoted text alone", async () => {
    const { file, exit, text } = await typed('A1: 5 | =A1&" | "&A1 | =A1*2\n');
    expect(exit, text).toBe(0);
    expect(cells(file)).toEqual({ A1: 5, B1: '=A1&" | "&A1', C1: "=A1*2" });
  });

  it("change those cells of a standing row and keep its others", async () => {
    const { file, exit, text } = await added("A3: South quay | 8\n");
    expect(exit, text).toBe(0);
    expect(cells(file)).toMatchObject({ A3: "South quay", B3: 8, C3: 21, A2: "North", C2: 12 });
  });

  it("change those cells where the folder shows a cell a line, and its other cells stay", async () => {
    const { file } = await typed("A1: Creel\nB1: Whelks\nA3: North\nB3: 4\nC3: 12\n");
    appendFileSync(sheetFile(file), "A3: North quay | 6\n");
    const { exit, text } = await save(file);
    expect(exit, text).toBe(0);
    expect(cells(file)).toEqual({ A1: "Creel", B1: "Whelks", A3: "North quay", B3: 6, C3: 12 });
  });

  it("are written at the address typed, far under a table too, and beside it", async () => {
    const { file, exit, text } = await added("A14: Tally | 9\nF2: seen | 3\n");
    expect(exit, text).toBe(0);
    expect(cells(file)).toMatchObject({ A14: "Tally", B14: 9, F2: "seen", G2: 3, A2: "North", B2: 4, C2: 12 });
  });

  it("fill the row an insert line above them adds", async () => {
    const { file, exit, text } = await added("insert 1 row after 2\nA3: Inner | 6 | 18\n");
    expect(exit, text).toBe(0);
    expect(cells(file)).toMatchObject({ A2: "North", A3: "Inner", B3: 6, C3: 18, A4: "South", B4: 7 });
  });

  it("on a range of another size are not written, with the lines to write", async () => {
    const { file, exit, text } = await typed("A1: Creel\nA2:D2: North | 10\n");
    expect(exit).toBe(1);
    expect(text).toContain("gives 2 for the 4 of A2:D2: `A2: North | 10` gives 2 cells from A2 on, and `A2: North \\| 10` one cell with the bar in its text");
    expect(cells(file)).toEqual({ A1: "Creel" });
  });
});

describe("a line of bars with no row", () => {
  it("is a row from 1 on in a sheet that holds nothing, its line of dashes left out", async () => {
    const { file, exit, text } = await typed("| Creel | Whelks |\n|---|---:|\n| North | 10 |\nSouth | 5\n");
    expect(exit, text).toBe(0);
    expect(cells(file)).toEqual({ A1: "Creel", B1: "Whelks", A2: "North", B2: 10, A3: "South", B3: 5 });
    expect(text).toContain("lines 1 to 4, typed with no row, read as rows");
  });

  it("is refused with its form in a sheet that holds rows, where it may be of any place", async () => {
    const { file, exit, text } = await added("| East | 2 | 6 |\nA9: Checked\n");
    expect(exit).toBe(1);
    expect(text).toContain("a row line starts with its sheet row, as in `12 | …`, and this one has none");
    expect(cells(file)).toMatchObject({ A5: "Outer", A9: "Checked" });
    expect(cells(file)).not.toHaveProperty("A6");
  });
});

describe("a bar of a cell's own text", () => {
  it("is typed and shown \\|, and stands through a later save", async () => {
    const { file, exit, text } = await typed("A1: Creels \\| Whelks\nA3: North\n");
    expect(exit, text).toBe(0);
    expect(cells(file)).toEqual({ A1: "Creels | Whelks", A3: "North" });
    expect(text).not.toContain("side by side");
    expect(readFileSync(sheetFile(file), "utf8")).toContain("\nA1: Creels \\| Whelks\n");
    appendFileSync(sheetFile(file), "A5: South\n");
    expect((await save(file)).exit).toBe(0);
    expect(cells(file)).toEqual({ A1: "Creels | Whelks", A3: "North", A5: "South" });
  });

  it("stands in a line a folder laid out before showed bare", async () => {
    const { file } = await typed("A1: Creels \\| Whelks\nA3: North\n");
    const now = readFileSync(sheetFile(file), "utf8");
    writeFileSync(sheetFile(file), `${now.replace("Creels \\| Whelks", "Creels | Whelks")}A5: South\n`);
    expect((await save(file)).exit).toBe(0);
    expect(cells(file)).toEqual({ A1: "Creels | Whelks", A3: "North", A5: "South" });
  });
});

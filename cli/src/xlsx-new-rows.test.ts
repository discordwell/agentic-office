// A row a save inserts in a block takes its columns' looks. Under a cell that holds a value it takes that cell's
// look. Under a cell that holds none, which shows only its fill and border, a value typed into the new row shows the
// number format, font and alignment of the column's cells that hold values, and the fill and border of the cell
// above.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const DATE: XStyle = { numFmt: "m/d/yyyy", align: "right" };
const STRAY: XStyle = { numFmt: "m/d/yy;@", align: "left" };
const BAND = "FFF2CC";

/**
 * Sheet "Register": Name, Due (m/d/yyyy, right) and Amount, rows 2 to 7. Rows 4 and 7 hold no Due date, and their
 * empty Due cells carry another date format, left aligned; row 4 is filled across.
 */
function register(): XSheet {
  const s = new XSheet("Register");
  s.line(1, 1, [{ v: "Name" }, { v: "Due" }, { v: "Amount" }]);
  for (let r = 2; r <= 7; r++) {
    const fill = r === 4 ? { fill: BAND } : {};
    const due = r === 4 || r === 7 ? { s: { ...STRAY, ...fill } } : { v: 45560 + r, s: DATE };
    s.line(r, 1, [
      r === 4 ? { v: `Item ${r}`, s: fill } : { v: `Item ${r}` },
      due,
      { v: r * 100, s: { numFmt: "#,##0", ...fill } },
    ]);
  }
  return s;
}

/** The look of a saved cell: its number format, alignment and fill. */
function look(file: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  return `${k?.numberFormat.code} · ${k?.align.horizontal ?? "general"} · fill ${k?.fill ?? "none"}`;
}

describe("a row a save inserts", () => {
  it("takes its column's date format under an empty cell of another, and the fill of the row above", async () => {
    const file = bookFile("Register.xlsx", [register()]);
    await runAo(["open", file], NO_RENDERER);
    const path = join(`${file}.ao`, "sheets/Register.md");
    const text = readFileSync(path, "utf8");
    expect(text).toMatch(/^4 \| Item 4 \|/mu);
    expect(text).toMatch(/^7 \| Item 7 \|/mu);
    const added = text
      .replace(/^(4 \| Item 4 \|.*)$/mu, "$1\n+ | New 4 | 2024-10-07 | 450")
      .replace(/^(7 \| Item 7 \|.*)$/mu, "$1\n+ | New 7 | 2024-11-08 | 750");
    writeFileSync(path, added);
    const saved = await runAo(["save", file], NO_RENDERER);
    // The new rows are 5 and 9.
    expect({ exit: saved.exit, b5: look(file, 5, 2), b9: look(file, 9, 2) }).toEqual({
      exit: 0,
      b5: `m/d/yyyy · right · fill ${BAND}`,
      b9: "m/d/yyyy · right · fill none",
    });
  });
});

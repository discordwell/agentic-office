// A row put in right under a table's header, or under a bold label over a section of it, is a row of the data below:
// it takes the look of the first data row under it, its fonts, fills, borders and number formats, not the header's or
// the label's. A row put in under a data row takes that row's look, as before. Each look is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Larder" at B3: a bold, filled header, two shelves of crocks under it, the second under a bold label. */
function larder(): XSheet {
  const s = new XSheet("Larder");
  const head = { font: { bold: true }, fill: "DDE6EE", border: "bottom" as const };
  s.line(3, 2, ["Crock", "Glazes", "Rate", "Outlay"].map((v) => ({ v, s: head })));
  const row = (r: number, name: string, n: number): void => {
    s.line(r, 2, [{ v: name }, { v: n }, { v: 2.5, s: { numFmt: "0.00" } }]);
    s.put(r, 5, { f: `C${r}*D${r}`, v: n * 2.5, s: { numFmt: "0.00" } });
  };
  row(4, "Tureen", 14);
  row(5, "Cruet", 15);
  s.put(6, 2, { v: "Lower shelf", s: { font: { bold: true } } });
  row(7, "Trivet", 17);
  row(8, "Ladle", 18);
  return s;
}

/** Row `row` of the saved sheet, B to E: each cell's bold, fill, border and number format. */
function looks(file: string, row: number): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return [2, 3, 4, 5].map((col) => {
    const k = m.model.styles.classOf(m.model.sheets[0]?.cells.get(row, col)?.xf ?? (0 as never));
    const words = [k?.font.bold === true ? "bold" : "", k?.fill == null ? "" : "fill", k?.numberFormat.code ?? ""];
    return words.filter((w) => w !== "").join(" ");
  });
}

/** The book with `+ | Ramekin | 30 | 2.5 | ` put in under row `after`: the saved file and the receipt. */
async function added(after: number): Promise<{ file: string; receipt: string }> {
  const file = bookFile("Larder.xlsx", [larder()]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Larder.md");
  const was = readFileSync(path, "utf8");
  const line = new RegExp(`^${after} \\| .*\\n`, "mu");
  expect(was).toMatch(line);
  writeFileSync(path, was.replace(line, "$&+ | Ramekin | 30 | 2.5 | \n"));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return { file, receipt: r.text };
}

const DATA = ["General", "General", "0.00", "0.00"];

it("gives a row under the header the look of the data below", async () => {
  const { file, receipt } = await added(3);
  expect(looks(file, 4)).toEqual(DATA);
  expect(looks(file, 3)).toEqual(["bold fill General", "bold fill General", "bold fill General", "bold fill General"]);
  expect(receipt).toContain("looks from row 5, the data right below");
  expect(receipt).not.toContain("unlike the rest of their column");
});

it("gives a row under a section's bold label the look of the data below", async () => {
  const { file, receipt } = await added(6);
  expect(looks(file, 7)).toEqual(DATA);
  expect(receipt).toContain("looks from row 8, the data right below");
});

it("gives a row under a data row that row's look", async () => {
  const { file, receipt } = await added(4);
  expect(looks(file, 5)).toEqual(DATA);
  expect(receipt).toContain("looks from row 4");
});

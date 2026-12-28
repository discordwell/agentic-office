// A format.md line under a sheet that copies the look of a cell on a sheet the workbook lacks is refused alone: the
// other lines under the same sheet are written. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A sheet of two kinds of stone and their counts. */
function stones(name: string, rows: readonly [string, number][]): XSheet {
  const s = new XSheet(name);
  rows.forEach(([what, n], k) => s.line(k + 1, 1, [{ v: what }, { v: n }]));
  return s;
}

it("writes the other looks under the sheet and refuses the one that copies a missing sheet's cell", async () => {
  const file = bookFile("Setts.xlsx", [
    stones("Cobbles", [["gabbro", 5], ["basalt", 6]]),
    stones("Kerbs", [["chert", 7], ["schist", 8]]),
  ]);
  await runAo(["open", file], NO_RENDERER);
  const format = join(`${file}.ao`, "format.md");
  const had = readFileSync(format, "utf8");
  expect(had).toContain("## Kerbs");
  writeFileSync(
    format,
    had.replace(/^## Kerbs$/mu, "## Kerbs\nA1: bold\nB1: like Quarrystore!B5\nB2: number 0.0"),
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toMatch(/^Saved Setts\.xlsx: 2 changes written, 1 not\./u);
  expect(saved.text).toContain("B1: like Quarrystore!B5: not written, since no sheet Quarrystore");
  expect(saved.text).not.toContain("A1: bold: not written");
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const { model } = m;
  const kerbs = model.sheets.find((s) => s.name === "Kerbs");
  const [a1, b2] = [kerbs?.cells.get(1, 1), kerbs?.cells.get(2, 2)];
  const bold = a1 === undefined ? false : model.styles.classOf(a1.xf)?.font.bold === true;
  const code = b2 === undefined ? undefined : model.styles.xf(b2.xf)?.code;
  expect({ bold, code }).toEqual({ bold: true, code: "0.0" });
});

// A save's work grows as the rows it writes, not as their square: a new sheet of four times the rows, each with a date,
// a formula and looks of its own, takes at most four times the processor's time. Each look line read every edit of the
// save for the sheet's reach, each new row walked up all rows above it, and each cell's date searched every dated line,
// so four times the rows took seven times as long, and a sheet of 4,400 rows took minutes and its formulas no values.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A row a line of a fleece list, `rows` of them under its headings, and three look lines a row. */
function sheetOf(rows: number): { readonly cells: string; readonly looks: string } {
  const cells = ["1 | Fleece | Shorn | Kilos | Price | Value"];
  const looks: string[] = [];
  for (let r = 2; r <= rows + 1; r++) {
    const day = String((r % 28) + 1).padStart(2, "0");
    cells.push(`${r} | F-${r} | 2031-05-${day} | ${(r % 7) + 1} | ${(r % 90) / 10 + 1} | =C${r}*D${r}`);
    looks.push(`A${r}: bold`, `B${r}:D${r}: fill ${r % 2 === 0 ? "F2F2F2" : "FFFFFF"}`, `E${r}: number #,##0.00`);
  }
  return { cells: `${cells.join("\n")}\n`, looks: looks.join("\n") };
}

/** The processor time, in ms, of the save that writes a new sheet of `rows` rows. */
async function saveTime(rows: number): Promise<number> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), `Fleeces ${rows}.xlsx`);
  await runAo(["new", file], NO_RENDERER);
  const { cells, looks } = sheetOf(rows);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), cells);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, readFileSync(format, "utf8").replace("## Sheet1", `## Sheet1\n${looks}`));
  const before = process.cpuUsage();
  const saved = await runAo(["save", file], NO_RENDERER);
  const used = process.cpuUsage(before);
  expect(saved.exit, saved.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const last = m.model.sheets[0]?.cells.get(rows + 1, 5);
  expect(last?.cached).toMatchObject({ kind: "number" });
  return (used.user + used.system) / 1000;
}

it("takes at most four times as long for four times the rows", { timeout: 180_000 }, async () => {
  await saveTime(100);
  const few = await saveTime(400);
  const many = await saveTime(1600);
  expect(many / few).toBeLessThan(4);
});

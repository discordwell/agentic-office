// A sheet renamed in book.md is the same sheet under either name: a save that also writes its new name over its
// heading in format.md, as a person who renames a sheet does everywhere, keeps the looks of its cells, where it took
// the old heading's lines as removed and the new heading's as looks the cells already had. Its chart stays too, under
// the new heading of charts.md, where the save deleted it and refused its line as a chart the new name does not have.
import { readFileSync, renameSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("keeps a sheet's looks when one save renames it in book.md, in format.md and by its file", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Mere.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  const format = join(folder, "format.md");
  const rows = ["1 | Shoal | Tally | Ration", "2 | Gudgeon | 12 dry | 30.5 dry", "3 | Tench | 7 dry | 18.25 dry"];
  writeFileSync(join(folder, "sheets/Sheet1.md"), `${rows.join("\n")}\n`);
  const looks = ["A1:C1: bold · fill DDEBF7", "C2:C3: number $#,##0.00"];
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const laid = readFileSync(format, "utf8");
  expect(laid).toContain("## Sheet1\n");
  expect(laid).toMatch(/^A1:C1: .*bold.*fill DDEBF7/mu);

  const book = join(folder, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Sheet1/mu, "1. Tarn"));
  writeFileSync(format, laid.replace("## Sheet1\n", "## Tarn\n"));
  renameSync(join(folder, "sheets/Sheet1.md"), join(folder, "sheets/Tarn.md"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toMatch(/format\.md line \d+: .* removed/u);
  const after = readFileSync(format, "utf8");
  expect(after).toContain("## Tarn\n");
  expect(after).toMatch(/^A1:C1: .*bold.*fill DDEBF7/mu);
  expect(after).toMatch(/^C2:C3: .*number \$#,##0\.00/mu);
});

it("keeps a sheet's chart when one save renames it in book.md, in charts.md and by its file", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Mere.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  const charts = join(folder, "charts.md");
  const rows = ["1 | Shoal | Tally", "2 | Gudgeon | 12", "3 | Tench | 7"];
  writeFileSync(join(folder, "sheets/Sheet1.md"), `${rows.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const line = 'chart: column "Tally by shoal" · at D2:J16 · categories A2:A3 · series B2:B3 named B1';
  writeFileSync(charts, `${readFileSync(charts, "utf8").trimEnd()}\n## Sheet1\n${line}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const laid = readFileSync(charts, "utf8");
  expect(laid).toMatch(/^## Sheet1\nchart 1: column "Tally by shoal"/mu);

  const book = join(folder, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Sheet1/mu, "1. Tarn"));
  writeFileSync(charts, laid.replace("## Sheet1\n", "## Tarn\n"));
  renameSync(join(folder, "sheets/Sheet1.md"), join(folder, "sheets/Tarn.md"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("Not written");
  expect(readFileSync(charts, "utf8")).toMatch(
    /^## Tarn\nchart 1: column "Tally by shoal" · at D2:J16 · categories Tarn!A2:A3 · series Tarn!B2:B3/mu,
  );
});

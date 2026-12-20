// A small list of words and numbers written beside a table, its header on the table's header row: the folder names
// that row the block's header row, so the receipt never calls the list's header text unlike its column.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("names no header text of a block's header row unlike its column", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Garnerbook.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, "# Sheet1\nA1: Bins\nA3: Bin\nB3: Bushels\nC3: Twice\n");
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const bins = Array.from({ length: 22 }, (_, k) => [
    `A${k + 4}: Bin ${k + 1}`,
    `B${k + 4}: ${k * 3 + 9}`,
  ]);
  const side = ["E3: Grain", "F3: Moist %", "E4: Brannel", "F4: 14.5", "E5: Tisket", "F5: 13.0", "E6: Orrel"];
  const more = ["F6: 14.0", "E7: Quillet", "F7: 14.5", "E8: Smeath", "F8: 15.0", "E10: Factor", "F10: 0.4"];
  const lines = [...bins.flat(), "C4:C25: =B4*2", "A26: Total", "B26: =SUM(B4:B25)", ...side, ...more];
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(readFileSync(sheet, "utf8")).toMatch(/^## A3:F26: .* header row 3$/mu);
  expect(saved.text).not.toContain('F3 holds the text "Moist %"');
});

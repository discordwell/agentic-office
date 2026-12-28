// What a save's receipt says of many cells or rows alike it says in one line that counts every one of them: the cells
// a formula left with an error, and the rows that leave the same columns empty. A number the reply gives is then right.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("counts every cell a formula left with an error, past the twentieth", async () => {
  const s = new XSheet("Vats");
  s.line(1, 1, [{ v: "Vat" }, { v: "Gallons" }, { v: "Casks" }, null, { v: "Gallons a cask" }, { v: 40 }]);
  for (let row = 2; row <= 25; row++)
    s.line(row, 1, [{ v: `Vat ${row - 1}` }, { v: row * 80 }, { f: `B${row}/$F$1`, v: row * 2 }]);
  const file = bookFile("Vats.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets", "Vats.md");
  const text = readFileSync(path, "utf8");
  const none = text.replace(/^(1 \| Vat .* \| )40$/mu, "$1no").replace("| no", "| 0");
  expect(none).not.toBe(text);
  writeFileSync(path, none);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text.split("\n").filter((l) => l.includes("#DIV/0! ="))).toEqual([
    "Cells that now show an error: Vats!C2 #DIV/0! =B2/$F$1 (Vats!F1), and 23 more like it: C3:C25.",
  ]);
});

it("says of many rows that leave the same columns empty once which they are", async () => {
  const s = new XSheet("Nets");
  s.line(1, 1, [{ v: "Net" }, { v: "Mesh" }, { v: "Fathoms" }, { v: "Loft" }]);
  ["Herring", "Sprat", "Plaice"].forEach((net, i) => {
    s.line(i + 2, 1, [{ v: net }, { v: 20 + i }, { v: 300 - i }, { v: `L${i}` }]);
  });
  const file = bookFile("Nets.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets", "Nets.md");
  const more = ["+ | Whiting | 31", "+ | Turbot | 36", "+ | Skate | 44 | 120 | L7", "+ | Gurnard | 28"];
  writeFileSync(path, readFileSync(path, "utf8").replace(/^(4 \| Plaice \|.*)$/mu, `$1\n${more.join("\n")}`));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text.split("\n").filter((l) => l.includes("empty, where"))).toEqual([
    '- Nets rows 5 to 6 and 8, which this save wrote, leave C ("Fathoms") and D ("Loft") empty, where every other data row of A1:D8 fills their columns',
  ]);
});

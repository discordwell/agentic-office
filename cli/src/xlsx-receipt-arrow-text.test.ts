// A text cell whose words hold an arrow is named whole in the save's receipt, as the file holds it: only a formula's
// line carries its shown value after an arrow, which the receipt leaves out.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("names a text cell that holds an arrow whole, and a formula without its shown value", async () => {
  const s = new XSheet("Routes");
  s.line(1, 1, [{ v: "Leg" }, { v: "Miles" }]);
  s.line(2, 1, [{ v: "first" }, { v: 14 }]);
  const file = bookFile("Routes.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Routes.md");
  writeFileSync(
    sheet,
    `${readFileSync(sheet, "utf8").trimEnd()}\nC2: quay → mill\nD2: 2*B2 → 28\nE2: =B2*2\n`,
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  const lines = saved.text.split("\n").filter((l) => /line \d+: [CDE]2 /u.test(l));
  expect(lines.map((l) => l.replace(/^.*line \d+: /u, "").replace(/, reading .*$/u, ""))).toEqual([
    "C2 (empty) → quay → mill",
    "D2 (empty) → 2*B2 → 28",
    "E2 (empty) → =B2*2",
  ]);
});

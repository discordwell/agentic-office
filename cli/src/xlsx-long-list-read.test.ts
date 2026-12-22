// The changed file of a long list is read in time that grows as its rows, not as their square: each row line walked up
// all the row lines above it for one the folder showed a cell a line, so a save of any one cell of 30,000 rows spent
// over five seconds there, and one of 100,000 rows more than a minute.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { collectEdits } from "./xlsx/collect.ts";
import { layoutOf, modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

/** The least of three processor times, in ms, of reading the file of a list of `rows` bales with one weight changed. */
function readTime(rows: number): number {
  const s = new XSheet("Bales");
  s.line(1, 1, [{ v: "Bale" }, { v: "Weight" }]);
  for (let r = 2; r <= rows + 1; r++) s.line(r, 1, [{ v: `B${r}` }, { v: r % 90 }]);
  const m = modelOf(new Uint8Array(readFileSync(bookFile("Bales.xlsx", [s]))));
  if (typeof m === "string") throw new Error(m);
  const layout = layoutOf("Bales.xlsx", m);
  const path = "sheets/Bales.md";
  const text = (layout.files.get(path)?.text ?? "").replace("\n9 | B9 | 9\n", "\n9 | B9 | 8\n");
  const times = [1, 2, 3].map(() => {
    const before = process.cpuUsage();
    const { edits, problems } = collectEdits(layout, [path], (p) => (p === path ? text : null));
    const used = process.cpuUsage(before);
    expect({ edits, problems }).toMatchObject({ edits: [{ kind: "set", at: "B9", value: 8 }], problems: [] });
    return (used.user + used.system) / 1000;
  });
  return Math.min(...times);
}

it("takes less than seven times as long for four times the rows", { timeout: 180_000 }, () => {
  readTime(1_000);
  const few = readTime(6_000);
  expect(readTime(24_000) / few).toBeLessThan(7);
});

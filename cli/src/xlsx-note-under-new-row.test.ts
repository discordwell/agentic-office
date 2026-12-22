// A note line at the end of a sheet's file, right under a `+ |` line that ends it: one that names a row the folder
// shows goes on that row's cell, where it went on the new row's; one that names the new row's number, on the new row.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it.each([
  ["a row above the last", "B3", "B3"],
  ["the last row's own number", "B5", "B5"],
  ["the new row's number", "B6", "B6"],
  ["a number past the new row", "B9", "B6"],
])("under a new last row, a note on %s is that cell's", async (_, named, on) => {
  const s = new XSheet("Kiln");
  s.line(1, 1, [{ v: "Batch" }, { v: "Tiles" }]);
  ["north", "south", "west", "east"].forEach((n, k) => s.line(k + 2, 1, [{ v: n }, { v: 10 * (k + 1) }]));
  const file = bookFile("Kiln.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Kiln.md");
  writeFileSync(path, `${readFileSync(path, "utf8")}+ | loft | 50\n  note on ${named}: count again\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  const notes = [...readFileSync(path, "utf8").matchAll(/note on ([A-Z]+\d+)/gu)].map((m) => m[1]);
  expect(notes).toEqual([on]);
});

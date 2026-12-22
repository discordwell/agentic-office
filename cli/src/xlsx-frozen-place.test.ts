// A sheet's line of book.md whose `frozen at` names no cell: it is said and waits, and the sheet stays frozen as it
// was, where it was unfrozen, or the line answered as asking for nothing new.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it.each([["A0"], ["ZZZZ9"], ["row 2"]])("frozen at %s is said to name no cell, and the sheet stays as it was", async (at) => {
  const s = new XSheet("Ferry");
  s.line(1, 1, [{ v: "Pier" }, { v: "Boats" }]);
  s.line(2, 1, [{ v: "north" }, { v: 2 }]);
  const file = bookFile("Ferry.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "book.md");
  const read = (): string => readFileSync(path, "utf8");
  writeFileSync(path, read().replace(/^(1\. Ferry[^\n]*)$/mu, "$1 · frozen at B2"));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(path, read().replace("frozen at B2", `frozen at ${at}`));
  const sheet = join(`${file}.ao`, "sheets/Ferry.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8")}A4: south\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(1);
  expect(r.text).toMatch(new RegExp(`"frozen at ${at}" names no cell of a sheet`, "u"));
  expect(read()).toContain(`frozen at ${at}`);
  writeFileSync(path, read().replace(/ · frozen at [^·\n]*/u, " · frozen at B2"));
  expect((await runAo(["save", file], NO_RENDERER)).text).toMatch(/^Nothing (?:to save|written)/u);
});

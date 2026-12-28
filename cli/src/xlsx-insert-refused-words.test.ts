// What the receipt says of an insert line no save makes: how many rows one takes, and the formula over several sheets
// that it would have read other cells, with what to write in its place.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

async function insertSaid(line: string): Promise<string> {
  const months = ["May", "June", "July"].map((name) => {
    const s = new XSheet(name);
    s.line(1, 1, [{ v: "Hive" }, { v: "Jars" }]);
    s.line(2, 1, [{ v: "north" }, { v: 3 }]);
    return s;
  });
  const sum = new XSheet("Season");
  sum.line(1, 1, [{ v: "All" }, { f: "SUM(May:July!B2:B3)", v: 9 }]);
  const file = bookFile("Hives.xlsx", [...months, sum]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/June.md");
  writeFileSync(path, `${readFileSync(path, "utf8")}${line}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(1);
  return r.text;
}

it("says how many rows one insert takes", async () => {
  expect(await insertSaid("insert 2000000 rows after 2")).toMatch(/2000000 rows in one insert; one takes 1 to 1048576/u);
});

it("names the formula over several sheets that a new row would have read other cells", async () => {
  const said = await insertSaid("insert 1 row after 1");
  expect(said).toMatch(/it would change what Season!B1.* reads, the same cells of several sheets at once: write that/u);
});

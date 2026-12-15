// A receipt says each line a save wrote once: a book.md line that adds a sheet and sets its view is two edits of one
// line, and its words are said once, not twice.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** One sheet, "Hives", of a small table. */
function apiary(): Uint8Array {
  const s = new XSheet("Hives");
  s.line(1, 1, [{ v: "Hive" }, { v: "Frames" }]);
  s.line(2, 1, [{ v: "North" }, { v: 9 }]);
  s.line(3, 1, [{ v: "South" }, { v: 7 }]);
  return writeXlsx({ title: "Apiary", sheets: [s], names: [], date1904: false });
}

it("says a new sheet's book.md line once, though the save made the sheet and set its view", async () => {
  const file = written("Apiary.xlsx", apiary());
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const book = join(`${file}.ao`, "book.md");
  const lines = readFileSync(book, "utf8").trimEnd().split("\n");
  const n = lines.filter((l) => /^\d+\. /u.test(l)).length;
  writeFileSync(book, [...lines, `${n + 1}. Swarms · frozen at A2`].join("\n") + "\n");
  writeFileSync(
    join(`${file}.ao`, "sheets", "Swarms.md"),
    "A1: Month\nB1: Swarms\nA2: May\nB2: 2\n",
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  const said = saved.text.split("\n").filter((l) => l.startsWith("- book.md line"));
  expect({
    exit: saved.exit,
    said: said.map((l) => l.split("Swarms · frozen at A2").length - 1),
  }).toEqual({ exit: 0, said: [1] });
});

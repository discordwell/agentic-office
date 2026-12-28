// A row line is read from the left column its heading names. Where the folder laid out no table at a row, the row's
// line was read from column A whatever the `## B8:D9: a row a line, its cells in columns B to D` heading over it
// said: a row typed further down under a table that starts in column B, a second table typed with a heading of its
// own, and a grid the folder showed a cell a line written back as rows under a heading all landed one column left
// of the columns named. A row line under no heading still starts at column A.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** Sheet "Orlop": a table at B1:D4, its first column text, with a header row. */
function orlop(): XSheet {
  const s = new XSheet("Orlop");
  s.line(1, 2, [{ v: "Spar" }, { v: "Tally" }, { v: "Hance" }]);
  s.line(2, 2, [{ v: "Rove" }, { v: 4 }, { v: 9 }]);
  s.line(3, 2, [{ v: "Tithe" }, { v: 6 }, { v: 2 }]);
  s.line(4, 2, [{ v: "Thole" }, { v: 1 }, { v: 5 }]);
  return s;
}

/** Sheet "Limber": numbers alone at B1:D3, which the folder shows a cell a line. */
function limber(): XSheet {
  const s = new XSheet("Limber");
  for (const row of [1, 2, 3]) s.line(row, 2, [{ v: row * 10 }, { v: row * 10 + 1 }, { v: row * 10 + 2 }]);
  return s;
}

/** What each of `cells` of the saved file's first sheet holds, "" for an empty one. */
function held(file: string, cells: readonly string[]): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return cells.map((at) => {
    const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
    const v = s?.cells.get(Number(row), col.charCodeAt(0) - 64)?.cached;
    return v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind;
  });
}

async function opened(name: string, sheet: XSheet): Promise<{ file: string; path: string }> {
  const file = bookFile(`${name}.xlsx`, [sheet]);
  await runAo(["open", file], COMMAND_ENV);
  return { file, path: join(`${file}.ao`, "sheets", `${name}.md`) };
}

it("writes a row typed further down under a table's heading in the table's columns", async () => {
  const { file, path } = await opened("Orlop", orlop());
  expect(readFileSync(path, "utf8")).toContain("## B1:D4: a row a line, its cells in columns B to D");
  appendFileSync(path, "7 | Scupper | 3 | 7\n");
  const saved = await savedByCommand(file);
  expect(saved.text).toContain("B7 (empty) → Scupper; C7 (empty) → 3; D7 (empty) → 7");
  expect(held(file, ["A7", "B7", "C7", "D7"])).toEqual(["", "Scupper", "3", "7"]);
});

it("writes a second table typed under a heading of its own in the columns the heading names", async () => {
  const { file, path } = await opened("Orlop", orlop());
  appendFileSync(
    path,
    "\n## B7:D8: a row a line, its cells in columns B to D\n7 | Scupper | 3 | 7\n8 | Bilge | 2 | 1\n",
  );
  const saved = await savedByCommand(file);
  expect(saved.exit).toBe(0);
  expect(held(file, ["A7", "B7", "C7", "D7", "A8", "B8", "C8", "D8"])).toEqual([
    "",
    "Scupper",
    "3",
    "7",
    "",
    "Bilge",
    "2",
    "1",
  ]);
});

it("leaves a grid the folder showed a cell a line where it is when rows under a heading write it back", async () => {
  const { file, path } = await opened("Limber", limber());
  const was = readFileSync(path, "utf8");
  expect(was).toContain("\nB1: 10\n");
  const head = was.split("\n")[0] ?? "";
  const rows = [1, 2, 3].map((r) => `${r} | ${r * 10} | ${r * 10 + 1} | ${r * 10 + 2}`);
  writeFileSync(
    path,
    `${[head, "## B1:D3: a row a line, its cells in columns B to D", ...rows].join("\n")}\n`,
  );
  await savedByCommand(file);
  expect(held(file, ["A1", "B1", "C1", "D1", "A3", "D3"])).toEqual(["", "10", "11", "12", "", "32"]);
});

it("still reads a row line under no heading from column A", async () => {
  const { file, path } = await opened("Limber", limber());
  appendFileSync(path, "6 | 7 | 8\n");
  const saved = await savedByCommand(file);
  expect(saved.text).toContain("A6 (empty) → 7; B6 (empty) → 8");
  expect(held(file, ["A6", "B6", "C6"])).toEqual(["7", "8", ""]);
});

// Rows a save inserts right above a block that a look line of the same save names keep the look of the row above
// them, all of them, by `+ |` lines or by an insert line: the look stays on the block's rows, where the receipt says it
// is. Each result is read from the saved file's styles.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { columnLetters } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Setters": a setter a row with its stilts and in C its spurs, =B*2, then a total of the stilts. */
function setters(): XSheet {
  const s = new XSheet("Setters");
  s.line(1, 1, ["Setter", "Stilts", "Spurs"].map((v) => ({ v })));
  const rows: [string, number][] = [
    ["prop", 3],
    ["bat", 2],
    ["cone", 1],
    ["saggar", 4],
    ["stilt", 2],
  ];
  rows.forEach(([name, n], k) =>
    s.line(k + 2, 1, [{ v: name }, { v: n }, { f: `B${k + 2}*2`, v: n * 2 }]),
  );
  s.line(7, 1, [{ v: "Total" }, { f: "SUM(B2:B6)", v: 12 }]);
  return s;
}

/** Each row of the saved sheet with a bold cell: its first cell's text, then those cells' letters. */
function bold(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const [bottom, right] = [s?.used?.bottom ?? 0, s?.used?.right ?? 0];
  const has = (row: number, col: number): boolean => {
    const c = s?.cells.get(row, col);
    return c !== undefined && m.model.styles.classOf(c.xf)?.font.bold === true;
  };
  return Array.from({ length: bottom }, (_, k) => k + 1).flatMap((row) => {
    const cols = Array.from({ length: right }, (_, k) => k + 1).filter((col) => has(row, col));
    const name = s?.cells.get(row, 1)?.cached;
    const letters = cols.map((c) => columnLetters(c)).join(" ");
    return cols.length === 0 ? [] : [`${name?.kind === "text" ? name.s : ""} ${letters}`];
  });
}

it.each([
  ["`+ |` lines", "+ | spur | 1\n+ | thimble | 2\n"],
  ["an insert line", "insert 2 rows after 3\nA4: spur\nB4: 1\nA5: thimble\nB5: 2\n"],
])("keeps two rows inserted above a block plain by %s, beside its look line", async (_, add) => {
  const file = bookFile("Setters.xlsx", [setters()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Setters.md");
  const was = readFileSync(sheet, "utf8");
  expect(was).toMatch(/^3 \| bat .*\n/mu);
  writeFileSync(sheet, was.replace(/^(3 \| bat .*\n)/mu, `$1${add}`));
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\nA4:C6: bold\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect({ exit: r.exit, bold: bold(file) }).toEqual({
    exit: 0,
    bold: ["cone A B C", "saggar A B C", "stilt A B C"],
  });
  expect(r.text).toContain("bold, on A6:C8 as the file now numbers it");
});

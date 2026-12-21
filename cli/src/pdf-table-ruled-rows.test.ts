// A PDF table whose rows are set wide apart, a rule under each row and a filled band behind its head row, with no
// vertical rules: ao open reads it row by row as one table, each figure beside its row's label, never a column at a
// time. Rows as far apart with no rule between them are still not taken for a table.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const COLS = [72, 110, 170, 330, 390];
const HEAD = ["No.", "Day", "Walk", "Start", "Fee"];
const ROWS = [
  ["1", "Sat 3", "Pear Lane", "09:30", "9"],
  ["2", "Sat 3", "Quince Hill", "10:00", "9"],
  ["3", "Sun 4", "Medlar Ridge", "05:30", "12"],
  ["4", "Sun 4", "Damson Dell", "09:00", "9"],
];
const SIZE = 8.5;
const PITCH = 22;
const TOP = 640;

/** A page with a title and the table: rows `PITCH` apart; with `rules`, a band behind the head and a rule under each row. */
function page(rules: boolean): Uint8Array {
  const text = (x: number, y: number, s: string, ink = "0 0 0"): string =>
    `BT ${ink} rg /F1 ${SIZE} Tf ${x} ${y} Td (${s}) Tj ET`;
  const ops = ["BT /F1 16 Tf 72 700 Td (Orchard walks at a glance) Tj ET"];
  if (rules) ops.push(`0.2 0.3 0.4 rg 66 ${TOP - 7} 380 20 re f`);
  HEAD.forEach((h, k) => ops.push(text(COLS[k] ?? 0, TOP, h, rules ? "1 1 1" : "0 0 0")));
  ROWS.forEach((row, i) => {
    const y = TOP - PITCH * (i + 1);
    row.forEach((cell, k) => ops.push(text(COLS[k] ?? 0, y, cell)));
    if (rules) ops.push(`0.5 w 0.6 0.6 0.6 RG 66 ${y - 7} m 446 ${y - 7} l S`);
  });
  return letterPage(ops);
}

/** Page 1 of the PDF as ao open lays it out. */
async function read(name: string, bytes: Uint8Array): Promise<string> {
  const file = written(name, bytes);
  expect((await runAo(["open", file], { PATH: "" })).exit).toBe(0);
  return readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8");
}

it("reads a table of ruled rows set wide apart row by row, its head row first", async () => {
  const text = await read("walks.pdf", page(true));
  expect(text).toContain("No. | Day | Walk | Start | Fee");
  for (const row of ROWS) expect(text).toContain(row.join(" | "));
  expect(text).not.toMatch(/^# (?:No\.|Day|Walk|Start|Fee)$/mu);
});

it("takes rows as far apart with no rule between them for no table, as before", async () => {
  const text = await read("walks plain.pdf", page(false));
  expect(text).not.toContain(ROWS[0]?.join(" | "));
});

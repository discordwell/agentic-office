// A column added to a table, or taken off it, in the save that also moves, deletes or adds its rows: each row has the
// cells its line gives, wherever the row stood before, and a row that goes is gone.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { bodyRows, stateDeck } from "./testing/state-table.ts";

afterEach(removeCopies);

const QUAYS = ["quay | boats", "north | 11", "mill | 12", "lock | 13", "pier | 14"];
const bare = (l: string): string => l.replace(/\{[a-z0-9]+\} /gu, "");

const CASES: readonly (readonly [string, (rows: readonly string[]) => readonly (string | undefined)[], readonly string[]])[] = [
  ["two rows changed places", ([h, n, m, l, p]) => [h, m, n, l, p], ["mill | 12 | m", "north | 11 | n", "lock | 13 | l", "pier | 14 | p"]],
  ["the last row first", ([h, n, m, l, p]) => [h, p, n, m, l], ["pier | 14 | p", "north | 11 | n", "mill | 12 | m", "lock | 13 | l"]],
  ["a row gone", ([h, n, , l, p]) => [h, n, l, p], ["north | 11 | n", "lock | 13 | l", "pier | 14 | p"]],
  ["a row gone and one new", ([h, n, , l, p]) => [h, n, "  | dock | 20 |", l, p], ["north | 11 | n", "dock | 20 | d", "lock | 13 | l", "pier | 14 | p"]],
  ["a row gone, one moved and none with its anchors", ([h, n, , l, p]) => [h, p, n, l].map((r) => bare(r ?? "")), ["pier | 14 | p", "north | 11 | n", "lock | 13 | l"]],
];

it.each(CASES)("puts a new column's cells on their rows, with %s", async (_, to, want) => {
  const file = await stateDeck([QUAYS], { north: "1F5C99", mill: "C55A11" });
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const at = lines.findIndex((l) => /^ {2}\| /u.test(l));
  const wide = to(lines.slice(at, at + 5)).map((r = "") => `${r} ${bare(r).trim().slice(2, 3)} |`);
  writeFileSync(slidePath(file, 2), [...lines.slice(0, at), ...wide, ...lines.slice(at + 5)].join("\n"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(bodyRows(file, 2).map((r) => r.replace(/ [0-9A-F]{6}/gu, ""))).toEqual(want);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("takes the first column off with a row of it, and moves another", async () => {
  const file = await stateDeck([["berth | quay | boats", "1 | north | 11", "2 | mill | 12", "3 | lock | 13"]], {});
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const at = lines.findIndex((l) => /^ {2}\| /u.test(l));
  const [head = "", , mill = "", lock = ""] = lines.slice(at, at + 4).map((l) => l.replace(/^ {2}\| [^|]*\|/u, "  |"));
  writeFileSync(slidePath(file, 2), [...lines.slice(0, at), head, lock, mill, ...lines.slice(at + 4)].join("\n"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(bodyRows(file, 2)).toEqual(["lock | 13", "mill | 12"]);
});

it("adds a column beside a heading whose words change too", async () => {
  const file = await stateDeck([QUAYS], {});
  const text = readFileSync(slidePath(file, 2), "utf8").replace(/\} boats \|/u, "} vessels | berth |");
  writeFileSync(slidePath(file, 2), text.replace(/^( {2}\| .*\} 1(\d) \|)$/gmu, "$1 b$2 |"));
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} vessels \| \{\w+\} berth \|$/mu);
  expect(bodyRows(file, 2)).toEqual(["north | 11 | b1", "mill | 12 | b2", "lock | 13 | b3", "pier | 14 | b4"]);
});

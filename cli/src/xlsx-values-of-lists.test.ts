// Formulas a workbook holds already whose functions take a list the formula works out, or pass over errors in one: a
// save that changes a cell they read stores what Excel shows for them. AGGREGATE by its number and option, PRODUCT of a
// list, the largest few by the numbers of rows a text names, XLOOKUP over two columns joined. The values wanted are
// worked out here from the rows, by Microsoft's pages of those functions.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
/** Dunlins and plovers tallied on six days; the fifth day's figure is an error. */
const KINDS = ["Dunlin", "Plover", "Dunlin", "Plover", "Plover", "Dunlin"];
const JETTIES = ["north", "north", "south", "south", "east", "east"];
const TALLIES = [12, 5, 9, 14, null, 3];
/** What the save makes of the first. */
const FIRST = 20;

const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);
const times = (xs: readonly number[]): number => xs.reduce((a, b) => a * b, 1);
const largest = (xs: readonly number[]): number[] => [...xs].sort((a, b) => b - a);
/** A sample's standard deviation. */
const spread = (xs: readonly number[]): number => Math.sqrt(sum(xs.map((x) => (x - sum(xs) / xs.length) ** 2)) / (xs.length - 1));

/** What Excel shows for a formula, of the tallies in C2, C3, C4, C5 and C7. */
type Shown = (xs: readonly number[]) => number | string;
const FORMULAS: readonly (readonly [string, Shown])[] = [
  ["AGGREGATE(9,6,C2:C7)", sum],
  ["AGGREGATE(1,6,C2:C7)", (xs) => sum(xs) / xs.length],
  ["AGGREGATE(2,6,C2:C7)", (xs) => xs.length],
  ["AGGREGATE(3,6,A2:C2,C6)", () => 3],
  ["AGGREGATE(4,6,C2:C7)", (xs) => Math.max(...xs)],
  ["AGGREGATE(5,6,C2:C7)", (xs) => Math.min(...xs)],
  ["AGGREGATE(6,6,C2:C7)", times],
  ["AGGREGATE(7,6,C2:C7)", spread],
  ["AGGREGATE(12,6,C2:C7)", (xs) => largest(xs)[2] ?? 0],
  ["AGGREGATE(14,6,C2:C7,2)", (xs) => largest(xs)[1] ?? 0],
  ['AGGREGATE(15,6,C2:C7/(A2:A7="Plover"),1)', () => 5],
  ['AGGREGATE(14,6,C2:C7/(A2:A7="Dunlin"),1)', (xs) => Math.max(xs[0] ?? 0, 9)],
  ['SUMPRODUCT(LARGE(C2:C5,ROW(INDIRECT("1:3"))))', (xs) => sum(largest(xs).slice(0, 3))],
];
/** Those entered as array formulas. */
const ARRAYS: readonly (readonly [string, Shown])[] = [
  ['SUM(LARGE(C2:C5,ROW(INDIRECT("1:"&C7))))', (xs) => sum(largest(xs).slice(0, 3))],
  ["PRODUCT(1+C2:C5/100)", (xs) => times(xs.slice(0, 4).map((x) => 1 + x / 100))],
  ['PRODUCT(IF(A2:A5="Knot",C2:C5))', () => 0],
  ['XLOOKUP("Dunlin"&"north",A2:A7&B2:B7,C2:C7)', (xs) => xs[0] ?? 0],
  ['XLOOKUP(1,(A2:A7="Knot")*(C2:C7>1),C2:C7,"none that day")', () => "none that day"],
];
const ALL = [...FORMULAS, ...ARRAYS];
/** A value as the test compares it, to nine places. */
const near = (v: number | string): number | string => (typeof v === "number" ? Number(v.toFixed(9)) : v);

it("take their new value when a cell they read is changed", async () => {
  const s = new XSheet("Waders");
  s.line(1, 1, ["Wader", "Jetty", "Tallied"].map((v) => ({ v, s: "header" })));
  for (const [k, n] of TALLIES.entries())
    s.line(k + 2, 1, [{ v: KINDS[k] ?? "" }, { v: JETTIES[k] ?? "" }, n === null ? { v: { error: "#N/A" } } : { v: n }]);
  for (const [k, [f, shown]] of ALL.entries()) {
    const store = k < FORMULAS.length ? {} : { store: { kind: "array", ref: `F${k + 2}`, dynamic: false } as const };
    s.put(k + 2, 6, { f: f.replace(/^(?:AGGREGATE|XLOOKUP)/u, "_xlfn.$&"), v: shown([12, 5, 9, 14, 3]), ...store });
  }
  const file = bookFile("Waders.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Waders.md");
  const was = readFileSync(path, "utf8");
  const now = was.replace("Dunlin | north | 12", `Dunlin | north | ${FIRST}`);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("no stored value");
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const values = ALL.map(([f], k) => {
    const v = m.model.sheets[0]?.cells.get(k + 2, 6)?.cached ?? null;
    return [f, v?.kind === "number" ? near(v.n) : v?.kind === "text" ? v.s : (v?.kind ?? null)];
  });
  expect(values).toEqual(ALL.map(([f, shown]) => [f, near(shown([FIRST, 5, 9, 14, 3]))]));
});

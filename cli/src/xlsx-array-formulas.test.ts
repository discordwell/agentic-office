// Array formulas a workbook holds already, entered with Ctrl+Shift+Enter or stored as ones whose answer may spill: a
// save that changes a cell they read stores each one's new value, as Excel works it out over every cell of its ranges.
// One ao does not work out holds no value and is named. The values wanted are worked out here from the rows
// themselves, and each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { parseA1 } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

interface Log {
  readonly wood: string;
  readonly state: string;
  readonly weight: number | string | null;
  readonly length: number;
  readonly month: number;
}
const log = (wood: string, state: string, weight: Log["weight"], length: number, month: number): Log => ({
  wood,
  state,
  weight,
  length,
  month,
});
const LOGS: readonly Log[] = [
  log("Maple", "dry", 4, 2.5, 1),
  log("Beech", "wet", 7, 1, 2),
  log("Spruce", "dry", 2, 3, 1),
  log("Maple", "wet", 9, 2, 3),
  log("Birch", "wet", null, 8, 1),
  log("Beech", "dry", 5, 1.5, 2),
  log("Spruce", "wet", 3, 4, 3),
  log("Maple", "dry", "n/a", 2, 1),
];
/** The rows once the save has changed row 4's length and row 7's state. */
const CHANGED = LOGS.map((x, k) => (k === 2 ? { ...x, length: 9.5 } : k === 5 ? { ...x, state: "wet" } : x));

type Value = number | string;
type Worked = (logs: readonly Log[]) => Value;
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);
const lengths = (logs: readonly Log[], of: (x: Log) => boolean): number[] => logs.filter(of).map((x) => x.length);
const middle = (xs: readonly number[]): number => {
  const s = xs.toSorted((a, b) => a - b);
  const half = s.length / 2;
  return s.length % 2 === 1 ? (s[Math.floor(half)] ?? 0) : ((s[half - 1] ?? 0) + (s[half] ?? 0)) / 2;
};
const wet = (x: Log): boolean => x.state === "wet";
const maple = (x: Log): boolean => x.wood === "Maple";

/** Each formula with what Excel gives for it. */
const FORMULAS: readonly (readonly [string, Worked])[] = [
  ['SUM(IF(A2:A9="Maple",IF(B2:B9="dry",D2:D9)))', (l) => sum(lengths(l, (x) => maple(x) && !wet(x)))],
  ['SUM(IF(B2:B9="wet",D2:D9))', (l) => sum(lengths(l, wet))],
  ['AVERAGE(IF(B2:B9="wet",D2:D9))', (l) => sum(lengths(l, wet)) / l.filter(wet).length],
  // An empty cell that IF gives is 0 in its list, and a text is passed over.
  ['MIN(IF(B2:B9="wet",C2:C9))', (l) => Math.min(...l.filter(wet).map((x) => Number(x.weight ?? 0)))],
  ['MAX(IF(LEFT(A2:A9,1)="S",D2:D9))', (l) => Math.max(...lengths(l, (x) => x.wood.startsWith("S")))],
  ['COUNT(IF(RIGHT(B2:B9,1)="t",D2:D9))', (l) => l.filter(wet).length],
  ['MEDIAN(IF(B2:B9="dry",D2:D9))', (l) => middle(lengths(l, (x) => !wet(x)))],
  ["SUM(IF(MONTH(E2:E9)=1,D2:D9))", (l) => sum(lengths(l, (x) => x.month === 1))],
  ["SUM(IFERROR(C2:C9*D2:D9,0))", (l) => sum(l.map((x) => (typeof x.weight === "number" ? x.weight * x.length : 0)))],
  ["MAX(ABS(D2:D9-3))", (l) => Math.max(...l.map((x) => Math.abs(x.length - 3)))],
  ["SUM(LARGE(D2:D9,{1,2,3}))", (l) => sum(lengths(l, () => true).toSorted((a, b) => b - a).slice(0, 3))],
  ['INDEX(D2:D9,MATCH(1,(B2:B9="dry")*(D2:D9>2.5),0))', (l) => l.find((x) => !wet(x) && x.length > 2.5)?.length ?? 0],
  ['IFERROR(INDEX(A2:A9,SMALL(IF(B2:B9="wet",ROW(A2:A9)-ROW(A2)+1),4)),"none")', (l) => l.filter(wet)[3]?.wood ?? "none"],
  ['_xlfn.TEXTJOIN(", ",TRUE,IF(B2:B9="wet",A2:A9,""))', (l) => l.filter(wet).map((x) => x.wood).join(", ")],
];

/** The logs in A1:E9, the formulas in G from G2 down with their values, and `more` put by the caller. */
function book(formulas: readonly (readonly [string, Worked])[], dynamic: boolean, more?: (s: XSheet) => void): string {
  const s = new XSheet("Logs");
  s.line(1, 1, ["Wood", "State", "Weight", "Length", "Felled"].map((v) => ({ v, s: "header" })));
  for (const [k, x] of LOGS.entries()) {
    s.line(k + 2, 1, [
      { v: x.wood },
      { v: x.state },
      ...(x.weight === null ? [null] : [{ v: x.weight }]),
      { v: x.length },
      // 45658 is 1 January 2025.
      { v: 45658 + [0, 31, 59][x.month - 1]! + k, s: { numFmt: "yyyy-mm-dd" } },
    ]);
  }
  for (const [k, [f, worked]] of formulas.entries()) {
    const ref = `G${k + 2}`;
    s.put(k + 2, 7, { f, v: worked(LOGS), store: { kind: "array", ref, dynamic } });
  }
  more?.(s);
  return bookFile("Logs.xlsx", [s]);
}

/** The save's receipt once D4 and B7 are changed in the folder. */
async function changed(file: string): Promise<string> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets/Logs.md");
  const was = readFileSync(path, "utf8");
  const now = was
    .replace(/^(4 \| Spruce \| dry \| 2 \|) 3 /mu, "$1 9.5 ")
    .replace(/^(7 \| Beech \|) dry /mu, "$1 wet ");
  expect(now.split("\n").filter((l, k) => l !== was.split("\n")[k])).toHaveLength(2);
  writeFileSync(path, now);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

/** What the saved file stores in each cell, "none" for no value. */
function stored(file: string, ...cells: readonly string[]): Value[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return cells.map((ref) => {
    const at = parseA1(ref);
    if (!at.ok) throw new Error(ref);
    const v = m.model.sheets[0]?.cells.get(at.range.top, at.range.left)?.cached ?? null;
    if (v === null) return "none";
    return v.kind === "number" ? Math.round(v.n * 1e9) / 1e9 : v.kind === "text" ? v.s : v.kind;
  });
}

describe.each([
  ["entered with Ctrl+Shift+Enter", false],
  ["stored as a dynamic array", true],
])("an array formula %s", (_, dynamic) => {
  it("holds its new value after a save that changes the cells it reads", async () => {
    const file = book(FORMULAS, dynamic);
    const receipt = await changed(file);
    const wanted = FORMULAS.map(([f, worked]): [string, Value] => {
      const v = worked(CHANGED);
      return [f, typeof v === "number" ? Math.round(v * 1e9) / 1e9 : v];
    });
    const cells = stored(file, ...FORMULAS.map((_f, k) => `G${k + 2}`));
    expect(FORMULAS.map(([f], k) => [f, cells[k]])).toEqual(wanted);
    expect(receipt).not.toMatch(/no stored value/u);
  });

  it("holds none and is named where ao does not work it out", async () => {
    const longest: Worked = (l) => Math.max(...lengths(l, wet));
    const last: Worked = (l) => l.findLast(wet)?.length ?? 0;
    const file = book([['MAXA(IF(B2:B9="wet",D2:D9))', longest], ['LOOKUP(2,1/(B2:B9="wet"),D2:D9)', last]], dynamic);
    const receipt = await changed(file);
    expect(stored(file, "G2", "G3")).toEqual(["none", "none"]);
    expect(receipt).toMatch(/2 formula cells hold no stored value now: Logs!G2:G3 \(/u);
  });
});

describe("an array formula entered over several cells", () => {
  const over = (s: XSheet, col: number, ref: string, f: string, values: readonly number[]): void => {
    for (const [k, v] of values.entries())
      s.put(k + 2, col, k === 0 ? { f, v, store: { kind: "array", ref, dynamic: false } } : { v, member: true });
  };

  it("fills each of them anew: a list with its values, one value with that value in each", async () => {
    const file = book([], false, (s) => {
      over(s, 9, "I2:I4", "D2:D4*2", [5, 2, 6]);
      over(s, 10, "J2:J3", 'SUM(IF(B2:B9="dry",D2:D9))', [9, 9]);
    });
    await changed(file);
    expect(stored(file, "I2", "I3", "I4", "J2", "J3")).toEqual([5, 2, 19, 14, 14]);
  });

  it("holds none where its answer has another size than they have", async () => {
    const file = book([], false, (s) => over(s, 9, "I2:I3", "D2:D4*2", [5, 2]));
    const receipt = await changed(file);
    expect(stored(file, "I2", "I3")).toEqual(["none", "none"]);
    expect(receipt).toContain("it is an array formula entered over cells that are 2 rows by 1 columns, its answer 3 by 1");
  });
});

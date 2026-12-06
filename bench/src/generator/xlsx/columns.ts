// A formula column written as Excel writes a filled column: each run of consecutive rows is one shared group, its
// master holding the text and the group's ref, a run of one row a plain formula (ECMA-376 Part 1).
import { cellName } from "./a1.ts";
import type { ErrorValue, Scalar, XSheet } from "./book.ts";
import type { StyleName } from "./styles.ts";

export interface ColumnFormula {
  readonly col: number;
  readonly rows: readonly number[];
  readonly text: (row: number) => string;
  readonly value: (row: number) => Scalar | ErrorValue;
  readonly style: StyleName;
}

/** Writes the column and returns the next free shared index. */
export function sharedColumn(sheet: XSheet, f: ColumnFormula, si: number): number {
  const runs: number[][] = [];
  for (const r of [...f.rows].sort((a, b) => a - b)) {
    const run = runs.at(-1);
    if (run !== undefined && run.at(-1) === r - 1) run.push(r);
    else runs.push([r]);
  }
  let next = si;
  for (const run of runs) {
    const [first] = run;
    const last = run.at(-1);
    if (first === undefined || last === undefined) continue;
    if (run.length === 1) {
      sheet.put(first, f.col, { f: f.text(first), v: f.value(first), s: f.style });
      continue;
    }
    const ref = `${cellName(first, f.col)}:${cellName(last, f.col)}`;
    for (const r of run)
      sheet.put(r, f.col, {
        ...(r === first ? { f: f.text(r) } : {}),
        v: f.value(r),
        s: f.style,
        store: { kind: "shared", si: next, ref: r === first ? ref : null },
      });
    next++;
  }
  return next;
}

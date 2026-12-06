// The shift inverse property: lines inserted and then the same lines deleted give back every reference as it was.
// Formulas are drawn with fast-check: cells, areas written top-left first as Excel writes them, whole rows and
// columns, each part with or without "$", on the formula's own sheet or named, far enough from the sheet's edge that
// an insert pushes nothing off it.
import fc from "fast-check";
import { columnLetters, type SheetKey } from "@agentic-office/types";
import type { LineChange } from "../index.ts";

export interface InverseCase {
  readonly formula: string;
  readonly insert: LineChange;
}

const dollar = fc.boolean().map((b) => (b ? "$" : ""));
const row = fc.integer({ min: 1, max: 5_000 });
const col = fc.integer({ min: 1, max: 600 });
const pair = <T>(
  a: fc.Arbitrary<number>,
  f: (lo: number, hi: number) => fc.Arbitrary<T>,
): fc.Arbitrary<T> => fc.tuple(a, a).chain(([x, y]) => f(Math.min(x, y), Math.max(x, y)));

const cellText = (r: number, c: number): fc.Arbitrary<string> =>
  fc.tuple(dollar, dollar).map(([dc, dr]) => `${dc}${columnLetters(c)}${dr}${r}`);

const reference: fc.Arbitrary<string> = fc.oneof(
  fc.tuple(row, col).chain(([r, c]) => cellText(r, c)),
  fc
    .tuple(
      pair(row, (t, b) => fc.constant([t, b] as const)),
      pair(col, (l, r) => fc.constant([l, r] as const)),
    )
    .chain(([[t, b], [l, r]]) =>
      fc.tuple(cellText(t, l), cellText(b, r)).map(([x, y]) => `${x}:${y}`),
    ),
  pair(row, (t, b) => fc.tuple(dollar, dollar).map(([x, y]) => `${x}${t}:${y}${b}`)),
  pair(col, (l, r) =>
    fc.tuple(dollar, dollar).map(([x, y]) => `${x}${columnLetters(l)}:${y}${columnLetters(r)}`),
  ),
);

const prefix = fc.constantFrom("", "", "Sheet1!", "Data!", "'My Sheet'!");

const formula: fc.Arbitrary<string> = fc
  .array(fc.tuple(prefix, reference), { minLength: 1, maxLength: 6 })
  .map((refs) => `SUM(${refs.map(([p, r]) => `${p}${r}`).join(",")})`);

const insert: fc.Arbitrary<LineChange> = fc
  .constantFrom("row" as const, "col" as const)
  .chain((axis) =>
    fc.record({
      sheet: fc.constantFrom(1 as SheetKey, 2 as SheetKey, 3 as SheetKey),
      axis: fc.constant(axis),
      at: fc.integer({ min: 1, max: axis === "row" ? 5_001 : 601 }),
      delta: fc.integer({ min: 1, max: 400 }),
    }),
  );

/** `n` cases drawn from one seed, so a failing case is found again by its index. */
export function inverseCases(n: number, seed: number): InverseCase[] {
  return fc.sample(fc.record({ formula, insert }), { numRuns: n, seed });
}

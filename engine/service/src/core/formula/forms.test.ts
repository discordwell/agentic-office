import { expect, test } from "vitest";
import { Forms, relativeForm } from "./index.ts";

/** Formulas, each with the cell it stands in, whose forms must be told apart as their relative forms are. */
const GIVEN: readonly (readonly [stored: string, row: number, col: number])[] = [
  ["B2*2", 2, 3],
  ["B3*2", 3, 3],
  ["B2*2", 3, 3],
  ["$B$2*2", 3, 3],
  ["Table25[[#This Row],[Q1]]*B2", 2, 3],
  ["Table25[[#This Row],[Q1]]*B3", 3, 3],
  ["Table25[[#This Row],[Q2]]*B3", 3, 3],
  ["Table25[[B3]:[B4]]", 3, 3],
  ["Table25[[B3]:[B4]]", 4, 3],
  ["Table25['[B3']]+B3", 3, 3],
  ["Table25['[B3']]+B3", 4, 3],
  ["[1]Rates!B2", 2, 3],
  ["[1]Rates!B3", 3, 3],
  ["SUM(2:2)&\"B2\"", 2, 3],
  ["SUM(3:3)&\"B2\"", 3, 3],
  ["SUM(Q1:Q4!B2)", 2, 3],
  ["SUM(Q2:Q4!B3)", 3, 3],
  ["SUM(Q1:Q4!B3)", 3, 3],
  ["B2+)", 2, 3],
  ["B3+)", 3, 3],
];

test("formulas have one form where they read alike from their own cells, whatever stands in brackets and quotes", () => {
  const forms = new Forms({ key: () => null });
  const relative = (stored: string, row: number, col: number): string => relativeForm(stored, { row, col }) ?? `=${stored}`;
  expect(GIVEN.map(([stored, row, col]) => forms.of(stored, { row, col }).relative)).toEqual(GIVEN.map((g) => relative(...g)));
  const [one, two] = [["Table25[[#This Row],[Q1]]*B2", 2], ["Table25[[#This Row],[Q1]]*B3", 3]].map(([s, row]) => forms.of(s as string, { row: row as number, col: 3 }));
  expect(one).toBe(two);
});

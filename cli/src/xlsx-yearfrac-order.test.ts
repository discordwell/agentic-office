// YEARFRAC counts between its two days whichever is written first, as Excel does: the day counts of Excel's own page on
// the function, 1 January and 30 July 2012, and the rules Excel was measured to follow over days further apart. An empty
// cell is still left for Excel, and DAYS360, which has a sign, keeps it.
import { afterEach, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const CELLS = ["A1: 2012-01-01", "A2: 2012-07-30", "A3: 2031-03-31", "A4: 2031-09-15", "A5: 2034-09-15"];
const DAY = 86_400_000;
const days = (from: string, to: string): number => (Date.parse(to) - Date.parse(from)) / DAY;

/** The two days, the basis as written, and the part of a year. */
const CASES: readonly (readonly [string, string, string, number])[] = [
  ["A1", "A2", "", 0.58055556],
  ["A1", "A2", ",1", 0.57650273],
  ["A1", "A2", ",3", 0.57808219],
  // The 31st counts as the 30th: five months and fifteen days of thirty.
  ["A3", "A4", "", 165 / 360],
  ["A3", "A4", ",0", 165 / 360],
  ["A3", "A4", ",4", 165 / 360],
  ["A3", "A4", ",1", days("2031-03-31", "2031-09-15") / 365],
  // Over more than a year, by the mean length of the years it touches, one of these four a leap year.
  ["A3", "A5", ",1", days("2031-03-31", "2034-09-15") / 365.25],
  ["A3", "A5", ",2", days("2031-03-31", "2034-09-15") / 360],
  ["A3", "A3+0.5", ",1", 0],
];

it("counts the same part of a year from the later day to the earlier", async () => {
  const on = CASES.map(([a, b, basis]) => `YEARFRAC(${a},${b}${basis})`);
  const back = CASES.map(([a, b, basis]) => `YEARFRAC(${b},${a}${basis})`);
  const { values } = await typedFormulas(CELLS, [...on, ...back]);
  const shown = (v: unknown): string => (typeof v === "number" ? v.toFixed(8) : String(v));
  const expected = CASES.map(([, , , part]) => part.toFixed(8));
  expect(values.slice(0, on.length).map(shown)).toEqual(expected);
  expect(back.map((f, i) => `${f} ${shown(values[on.length + i])}`)).toEqual(back.map((f, i) => `${f} ${expected[i] ?? ""}`));
});

it("leaves an empty cell for Excel, a basis that is none as #NUM!, and the sign of DAYS360", async () => {
  const formulas = ["YEARFRAC(A2,A9,1)", "YEARFRAC(A2,A1,7)", "DAYS360(A2,A1)", "ROUND(YEARFRAC(DATE(2012,7,30),A1,1)*366,6)"];
  const { values } = await typedFormulas(CELLS, formulas);
  expect(values).toEqual([null, "#NUM!", -209, 211]);
});

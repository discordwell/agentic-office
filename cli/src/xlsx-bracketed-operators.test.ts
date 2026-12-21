// What stands in brackets is worked out first, typed new: two texts joined and then multiplied, a comparison joined to
// a text or compared, and a sum taken as a percentage, which the calculator works out as if no bracket were there.
import { afterEach, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const CELLS = ["A1: 7", "B1: 2", "C1: 3", "A2: 4", "B2: 5", "A3: ab", "B3: 1"];

it.each<readonly [string, readonly (readonly [string, number | string | boolean])[]]>([
  [
    "texts joined, then reckoned with",
    [
      ["(A1&B1)*1", 72],
      ["(A1&B1)-C1", 69],
      ["C1*(A1&B1)", 216],
      ["C1-(B1&B1)", -19],
      ["(B1&B1)^B1", 484],
      ["IF((A1&B1)/2>30,1,0)", 1],
      ['(A1&"0")*(B1&"0")', 1400],
      ["(A3&B3)*1", "#VALUE!"],
      ['SUMPRODUCT((A1:A2&"0")*1)', 110],
      ["(A1&B1)&C1", "723"],
    ],
  ],
  [
    "a comparison joined to a text or compared",
    [
      ["A3&(A1>B1)", "abTRUE"],
      ["(A1<B1)&C1", "FALSE3"],
      ["(A1>B1)=(A2>B2)", false],
      ["(A1>B1)<>(A2>B2)", true],
      ["TRUE=(A1>B1)", true],
      ["(A1=B1)+C1", 3],
    ],
  ],
  [
    "a share of what the brackets hold",
    [
      ["(A1-B1)%", 0.05],
      ["B1*(B1+C1)%", 0.1],
      ["(B1^C1)%", 0.08],
      ["(A1&B1)%", 0.72],
      ["(A1+C1)%%", 0.001],
      ["C1%", 0.03],
    ],
  ],
])("works out %s", async (_, cases) => {
  const { values } = await typedFormulas(CELLS, cases.map(([f]) => f));
  expect(cases.map(([f], i) => [f, values[i]])).toEqual(cases);
});

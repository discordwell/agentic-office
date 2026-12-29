import { expect, test } from "vitest";
import { tokenizeFormula } from "../formula/index.ts";
import { lookupsOf } from "./lookup-shape.ts";
import { at, priced } from "./ops.fixture.ts";

test.for<readonly [string, string | null]>([
  ['XLOOKUP("rope",A2:A6,B2:B6)', null],
  ['XLOOKUP("Qty",A1:D1,A3:D3)&"!"', null],
  ["XLOOKUP(H1,A:A,B:B)", null],
  ['XLOOKUP("rope",A2:A6&"",B2:B6)', null],
  ['XLOOKUP("rope",A2:A6,B2:B5)', "lookup_ranges_differ"],
])("a lookup gives one value where its two ranges are as long and one line each: %s", ([formula, problem]) => {
  const t = tokenizeFormula(formula);
  if (!t.ok) throw new Error(formula);
  expect(lookupsOf(t.tokens, priced().model, at(9, 8)).refused?.problem ?? null).toBe(problem);
});

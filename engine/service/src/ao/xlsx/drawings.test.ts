// What a drawing that ao keeps as it is holds, counted in words: one of a kind by "a", more by their number.
import { expect, test } from "vitest";
import { drawingWords } from "./drawings.ts";

const shape = (words: string): string =>
  `<xdr:sp macro=""><xdr:txBody><a:p><a:r><a:t>${words}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`;
const chart = '<c:chart r:id="rId1"/>';
const picture = "<xdr:pic></xdr:pic>";

const HOLDS = [
  [chart, "a chart, in charts.md"],
  [chart + chart, "2 charts, in charts.md"],
  [shape("") + shape(""), "2 shapes with no words"],
  [picture + picture + shape("Quay") + shape(""), '2 pictures, a shape reading "Quay", a shape with no words'],
] as const;

test("a drawing says how many charts, pictures and shapes it has, and a shape its words", () => {
  for (const [anchors, words] of HOLDS) expect(drawingWords(`<xdr:wsDr>${anchors}</xdr:wsDr>`)).toBe(words);
});

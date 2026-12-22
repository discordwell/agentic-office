// What a drawing that ao keeps as it is holds, counted in words: one of a kind by "a", more by their number.
import { expect, test } from "vitest";
import { drawingWords } from "./drawings.ts";

const shape = (words: string): string =>
  `<xdr:sp macro=""><xdr:txBody><a:p><a:r><a:t>${words}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`;
const chart = '<c:chart r:id="rId1"/>';
const picture = "<xdr:pic></xdr:pic>";

test.each([
  [chart, "a chart, in charts.md"],
  [chart + chart, "2 charts, in charts.md"],
  [shape("") + shape(""), "2 shapes with no words"],
  [picture + picture + shape("Quay") + shape(""), '2 pictures, a shape reading "Quay", a shape with no words'],
])("%s holds %s", (anchors, words) => {
  expect(drawingWords(`<xdr:wsDr>${anchors}</xdr:wsDr>`)).toBe(words);
});

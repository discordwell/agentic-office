// ao check on negative figures that a change shows in two forms in one column, brackets in the rows and a minus in the
// total; and not on percentages under amounts, or where the old file had the two.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function lines(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("negative figure"));
}

const BRACKETS = "$#,##0;($#,##0)";
/** Sheet "Drop": what each jetty took less than before, and `last` under them. */
function book(last: XCell | null, title = "Jetty"): string {
  const s = new XSheet("Drop");
  s.cols.push({ min: 1, max: 2, width: 18 });
  s.line(1, 1, [{ v: title }, { v: "Change" }]);
  [-9640, 1210, -8170, -6530].forEach((v, k) => s.line(k + 2, 1, [{ v: `Jetty ${k + 1}` }, { v, s: { numFmt: BRACKETS } }]));
  if (last !== null) s.line(6, 1, [{ v: "All" }, last]);
  return bookFile("Drop.xlsx", [s]);
}
const total = (numFmt: string, v = -23_130): XCell => ({ v, s: { numFmt } });

it("names the figure with a minus among those in brackets, with the format of the others", async () => {
  expect(await lines(book(total("$#,##0")), book(null))).toEqual([
    '- sheet "Drop", B6: shows a negative figure as "-$23,130", where the others of its column stand as "($9,640)". Give it the number format of the others, `$#,##0;($#,##0)`.',
  ]);
});

it("says nothing of figures in one form, of another unit, or of two forms that stood before", async () => {
  expect(await lines(book(total(BRACKETS)), book(null))).toEqual([]);
  expect(await lines(book(total("0.0%", -0.12)), book(null))).toEqual([]);
  // A change is told by its sign.
  expect(await lines(book(total("+$#,##0;-$#,##0")), book(null))).toEqual([]);
  expect(await lines(book(total("$#,##0"), "Pier"), book(total("$#,##0")))).toEqual([]);
});

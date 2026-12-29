// Addresses as a person writes them and as Excel does.
import { expect, test } from "vitest";
import { columnLetters, formatA1, parseA1 } from "@agentic-office/types";

test("an address is read in every form it takes, and one that is none is refused with why", () => {
  const read = [
    ["D6", null, [6, 4, 6, 4], null], ["Lines!$D$6", "Lines", [6, 4, 6, 4], null], ["'FY 27 Lines'!D6:F9", "FY 27 Lines", [6, 4, 9, 6], null], ["'O''Neil'!a1", "O'Neil", [1, 1, 1, 1], null],
    ["F9:D6", null, [6, 4, 9, 6], null], ["D:D", null, [1, 4, 1_048_576, 4], "cols"], ["5:7", null, [5, 1, 7, 16_384], "rows"], ["XFD1048576", null, [1_048_576, 16_384, 1_048_576, 16_384], null],
  ] as const;
  for (const [text, sheet, [top, left, bottom, right], whole] of read) expect([text, parseA1(text)]).toEqual([text, { ok: true, sheet, range: { top, left, bottom, right }, whole }]);
  const not = [["XFE1", "beyond_sheet", null], ["A1048577", "beyond_sheet", null], ["6D", "syntax", "D6"], ["D", "syntax", null], ["D6:F", "syntax", null], ["Lines!", "syntax", null]] as const;
  for (const [text, why, didYouMean] of not) expect(parseA1(text)).toEqual({ ok: false, given: text, why, didYouMean });
});

test("an address is written as Excel writes it, a sheet's name in quotes where it needs them", () => {
  const at = (top: number, left: number, bottom: number, right: number, sheet: string | null = null): string => formatA1({ top, left, bottom, right }, sheet);
  expect([at(6, 4, 6, 4), at(6, 4, 9, 6, "Lines"), at(1, 4, 1_048_576, 4), at(5, 1, 7, 16_384)]).toEqual(["D6", "Lines!D6:F9", "D:D", "5:7"]);
  expect(["Rates 2027", "O'Neil", "A1"].map((s) => at(1, 1, 1, 1, s))).toEqual(["'Rates 2027'!A1", "'O''Neil'!A1", "'A1'!A1"]);
  expect([4, 26, 27, 702, 703, 16_384].map(columnLetters)).toEqual(["D", "Z", "AA", "ZZ", "AAA", "XFD"]);
});

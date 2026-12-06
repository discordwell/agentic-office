// A1 addresses as a person and the model write them: parseA1 reads every form they take, drops "$", folds
// case and names the reason it refuses one; formatA1 writes them back, quoting a name that needs it. Expected values
// are Excel's own spellings.
import { describe, expect, it } from "vitest";
import { columnLetters, formatA1, parseA1 } from "@agentic-office/types";

describe("parseA1", () => {
  it.each([
    ["D6", null, [6, 4, 6, 4], null],
    ["Lines!D6", "Lines", [6, 4, 6, 4], null],
    ["'FY 27 Lines'!D6:F9", "FY 27 Lines", [6, 4, 9, 6], null],
    ["D:D", null, [1, 4, 1_048_576, 4], "cols"],
    ["5:7", null, [5, 1, 7, 16_384], "rows"],
    ["$D$6", null, [6, 4, 6, 4], null],
    ["d6", null, [6, 4, 6, 4], null],
    ["F9:D6", null, [6, 4, 9, 6], null],
    ["'O''Neil'!A1", "O'Neil", [1, 1, 1, 1], null],
    ["XFD1048576", null, [1_048_576, 16_384, 1_048_576, 16_384], null],
  ] as const)("reads %s", (text, sheet, [top, left, bottom, right], whole) => {
    expect(parseA1(text)).toEqual({ ok: true, sheet, range: { top, left, bottom, right }, whole });
  });

  it.each([
    ["XFE1", "beyond_sheet", null],
    ["A1048577", "beyond_sheet", null],
    ["6D", "syntax", "D6"],
    ["D", "syntax", null],
    ["D6:F", "syntax", null],
    ["Lines!", "syntax", null],
  ] as const)("refuses %s as %s", (text, why, didYouMean) => {
    expect(parseA1(text)).toEqual({ ok: false, given: text, why, didYouMean });
  });
});

describe("formatA1", () => {
  it("writes a cell, a range, whole columns and whole rows as Excel does", () => {
    expect(formatA1({ top: 6, left: 4, bottom: 6, right: 4 }, null)).toBe("D6");
    expect(formatA1({ top: 6, left: 4, bottom: 9, right: 6 }, "Lines")).toBe("Lines!D6:F9");
    expect(formatA1({ top: 1, left: 4, bottom: 1_048_576, right: 4 }, null)).toBe("D:D");
    expect(formatA1({ top: 5, left: 1, bottom: 7, right: 16_384 }, null)).toBe("5:7");
  });

  it("quotes a sheet name with a space, an apostrophe or the shape of a cell", () => {
    expect(formatA1({ top: 4, left: 3, bottom: 4, right: 3 }, "Rates 2027")).toBe(
      "'Rates 2027'!C4",
    );
    expect(formatA1({ top: 1, left: 1, bottom: 1, right: 1 }, "O'Neil")).toBe("'O''Neil'!A1");
    expect(formatA1({ top: 1, left: 1, bottom: 1, right: 1 }, "A1")).toBe("'A1'!A1");
  });

  it("names columns past Z with two and three letters", () => {
    expect([columnLetters(4), columnLetters(26), columnLetters(27), columnLetters(16_384)]).toEqual(
      ["D", "Z", "AA", "XFD"],
    );
  });
});

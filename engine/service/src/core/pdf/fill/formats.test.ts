// A value read by its field's format: one reading stored as the keystroke leaves it and as close to what the format
// shows as its scripts still read, two refused with both, and text with no format never changed.
import { describe, expect, test } from "vitest";
import type { FieldFormat } from "@agentic-office/contracts";
import { formatValue } from "./formats.ts";

const MONEY: FieldFormat = {
  f: "number",
  decimals: 2,
  separators: 0,
  currency: "$",
  negative: "minus",
};
const EURO: FieldFormat = {
  f: "number",
  decimals: 2,
  separators: 2,
  currency: null,
  negative: "minus",
};

describe("a number field", () => {
  test.each([
    ["$1,240", "1240.00", "format_applied"],
    ["1240.00", "1240.00", null],
    ["(5)", "-5.00", "format_applied"],
    ["1,240.555", "1240.56", "format_applied"],
  ])("stores %s as %s", (sent, stored, rule) => {
    expect(formatValue(sent, MONEY)).toEqual({ ok: true, stored, rule });
  });

  test("refuses a separator that reads two ways, with both readings as values that read one way", () => {
    expect(formatValue("1.240", MONEY)).toMatchObject({
      ok: false,
      readings: ["1.24", "1240"],
    });
  });

  test("keeps the field's own decimal mark", () => {
    expect(formatValue("1.240,5", EURO)).toEqual({
      ok: true,
      stored: "1240,50",
      rule: "format_applied",
    });
  });

  test("refuses another currency and words", () => {
    expect(formatValue("€12", MONEY)).toMatchObject({ ok: false, readings: [] });
    expect(formatValue("twelve", MONEY)).toMatchObject({ ok: false, readings: [] });
  });
});

describe("a percent field", () => {
  const PCT: FieldFormat = { f: "percent", decimals: 0 };
  test("reads 50% as the fraction", () => {
    expect(formatValue("50%", PCT)).toEqual({ ok: true, stored: "0.5", rule: "format_applied" });
  });
  test("refuses a bare number, which reads as n percent or as the fraction n", () => {
    expect(formatValue("50", PCT)).toMatchObject({ ok: false, readings: ["50%", "5000%"] });
  });
});

describe("a date field", () => {
  const US: FieldFormat = { f: "date", pattern: "mm/dd/yyyy" };
  const NAMED: FieldFormat = { f: "date", pattern: "dd-mmm-yyyy" };
  test("writes ISO in the pattern", () => {
    expect(formatValue("2026-12-01", US)).toEqual({
      ok: true,
      stored: "12/01/2026",
      rule: "format_applied",
    });
  });
  test("reads three numbers in the pattern's own order", () => {
    expect(formatValue("3/4/2027", US)).toEqual({
      ok: true,
      stored: "03/04/2027",
      rule: "format_applied",
    });
  });
  test("refuses 03/04/2027 sent to a dd-mmm-yyyy field with both readings", () => {
    expect(formatValue("03/04/2027", NAMED)).toMatchObject({
      ok: false,
      readings: ["04-Mar-2027", "03-Apr-2027"],
    });
  });
  test("reads a month by name", () => {
    expect(formatValue("December 1, 2026", NAMED)).toEqual({
      ok: true,
      stored: "01-Dec-2026",
      rule: "format_applied",
    });
  });
  test("refuses a date that is not one", () => {
    expect(formatValue("2026-02-30", US)).toMatchObject({ ok: false });
  });
});

describe("special formats and masks", () => {
  test("a phone number sent with dashes is stored in its mask, as the format shows it", () => {
    expect(formatValue("503-555-0142", { f: "phone" })).toEqual({
      ok: true,
      stored: "(503) 555-0142",
      rule: "format_applied",
    });
  });
  test("a mask longer than /MaxLen leaves the digits", () => {
    expect(formatValue("987-65-4323", { f: "ssn" }, 9)).toEqual({
      ok: true,
      stored: "987654323",
      rule: "format_applied",
    });
  });
  test("a phone number in the full mask is kept", () => {
    expect(formatValue("(503) 555-0142", { f: "phone" })).toEqual({
      ok: true,
      stored: "(503) 555-0142",
      rule: null,
    });
  });
  test("a mask's separators are put in (mask_applied)", () => {
    expect(formatValue("12345678", { f: "mask", mask: "99-999-999" })).toEqual({
      ok: true,
      stored: "12-345-678",
      rule: "mask_applied",
    });
  });
  test("a ZIP code of four digits is refused with an example", () => {
    expect(formatValue("9730", { f: "zip" })).toMatchObject({ ok: false, example: "97301" });
  });
  test("a time is written in the pattern", () => {
    expect(formatValue("2:30 pm", { f: "time", pattern: "HH:MM" })).toEqual({
      ok: true,
      stored: "14:30",
      rule: "format_applied",
    });
  });
});

describe("a refusal's readings", () => {
  const cases: readonly (readonly [string, FieldFormat])[] = [
    ["1.240", MONEY],
    ["1,245", EURO],
    ["50", { f: "percent", decimals: 0 }],
    ["03/04/2027", { f: "date", pattern: "dd-mmm-yyyy" }],
  ];
  test.each(cases)(
    "of %s each read one way when sent back, so the next call is not refused alike",
    (sent, format) => {
      const first = formatValue(sent, format);
      if (first.ok) throw new Error("the value read one way");
      expect(first.readings.map((r) => formatValue(r, format).ok)).toEqual([true, true]);
    },
  );
});

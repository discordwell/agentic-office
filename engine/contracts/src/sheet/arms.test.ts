// An arm file's [domain.sheet] table: each arm sets one key, a missing key takes wb-xa's value, and an unknown key
// or a second differing key is refused.
import { describe, expect, it } from "vitest";
import { z } from "zod";
import { SHEET_ARM_TABLES, SHEET_ARMS } from "../tools/sheet-arms.fixture.ts";
import { CONTROL_SHEET_TABLE, SheetArmTableSchema, sheetSwitchesOf } from "./arms.ts";

const parse = (table: unknown) => z.safeParse(SheetArmTableSchema, table);

describe("SheetArmTableSchema", () => {
  it.each(SHEET_ARMS)(
    "the [domain.sheet] table of %s parses to wb-xa's with its one key",
    (arm) => {
      const table = SHEET_ARM_TABLES[arm] ?? {};
      expect(z.parse(SheetArmTableSchema, table)).toEqual({ ...CONTROL_SHEET_TABLE, ...table });
    },
  );

  it("a [domain.sheet] table with an unknown key is refused", () => {
    expect(parse({ formulaBar: "hidden" }).success).toBe(false);
  });

  it("a [domain.sheet] table that differs from wb-xa in two keys is refused", () => {
    expect(parse({ view: "x_b", classes: "off" }).success).toBe(false);
  });

  it("wb-noclass turns classes off in the view and in the write path together", () => {
    const { view, arm } = sheetSwitchesOf(z.parse(SheetArmTableSchema, { classes: "off" }));
    expect([view.classes, arm.classes]).toEqual([false, false]);
  });
});

// The workbook goldens of fixtures/sheet/: the fixed projection is a SheetProjection, and each text carries the
// facts of the value it renders, so code that reproduces the texts agrees with the value.
import { describe, expect, it } from "vitest";
import { z } from "zod";
import {
  goldenReceipt,
  goldenXA,
  goldenXB,
  GOLDEN_SHEET_PROJECTION,
} from "../../fixtures/sheet/golden-sheet.ts";
import { SheetProjectionSchema } from "./projection.ts";

const P = GOLDEN_SHEET_PROJECTION;

describe("the workbook goldens", () => {
  it("the fixed projection parses as a SheetProjection", () => {
    expect(z.safeParse(SheetProjectionSchema, P).success).toBe(true);
  });

  it("X-A prints every window row's shown values and every class once", () => {
    const xa = goldenXA();
    const shown = P.sheets.flatMap((sheet) =>
      sheet.view === "regions"
        ? (sheet.window?.rows ?? []).flatMap((row) =>
            row.cells.map((c) => [`${sheet.sheet} ${c.col}${row.row}`, c.shown] as const),
          )
        : [],
    );
    expect(shown).toHaveLength(5 * 6 + 4 * 2);
    for (const [at, text] of shown) expect(xa, `X-A cell ${at}`).toContain(text);
    for (const c of P.header.classes) expect(xa.split(`${c.id} ${c.label}`)).toHaveLength(2);
  });

  it("X-B prints every cell of the value as address and value, and no class", () => {
    const xb = goldenXB();
    for (const sheet of P.sheets)
      for (const c of sheet.cells) {
        const value =
          c.formula === null
            ? c.numberFormat === "General"
              ? `"${c.raw}"`
              : c.raw
            : `${c.formula} → ${c.raw}`;
        expect(xb, `X-B cell ${c.at}`).toContain(`${c.at} ${value}`);
      }
    expect(xb).not.toMatch(/\bS\d\b/u);
  });

  it("both texts end with the value's footer", () => {
    for (const text of [goldenXA(), goldenXB()])
      expect(text.split("\n").at(-1)).toBe(
        'END read · Rates complete · Lines rows 5 to 9 of 1 to 212 · next: sheet_read {"sheet":"Lines","rows":"10-69"} · draft 0',
      );
  });

  it.each([1, 2, 6, 7] as const)(
    "the receipt of ask %i starts APPLIED and ends with its draft",
    (ask) => {
      const lines = goldenReceipt(ask).split("\n");
      expect(lines[0]).toMatch(/^APPLIED sheet\.(set|insert|delete) · /u);
      expect(lines.at(-1)).toMatch(/^END applied · draft \d · /u);
    },
  );
});

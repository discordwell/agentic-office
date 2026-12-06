import { parseA1 } from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import { FILL_DOWN } from "./fixtures/translate-a.ts";
import { FILL_ACROSS, FILL_BOTH, FILL_UP_LEFT } from "./fixtures/translate-b.ts";
import { translateFormula, type CellPos } from "./index.ts";

const CASES = [...FILL_DOWN, ...FILL_ACROSS, ...FILL_UP_LEFT, ...FILL_BOTH];

function cell(a1: string): CellPos {
  const p = parseA1(a1);
  if (!p.ok) throw new Error(`not a cell: ${a1}`);
  return { row: p.range.top, col: p.range.left };
}

describe("fill translation moves relative parts and keeps absolute ones", () => {
  it.for(CASES)("%s written for %s, filled to %s, is %s", ([formula, from, to, expected]) => {
    const out = translateFormula(formula, cell(from), cell(to));
    const refErrors = (t: string): number => t.split("#REF!").length - 1;
    expect(out).toEqual({ text: expected, offGrid: refErrors(expected) - refErrors(formula) });
  });
});

// One case of the shift inverse property, as the test checks it.
import type { SheetKey } from "@agentic-office/types";
import { shiftFormula } from "../index.ts";
import type { InverseCase } from "./inverse.ts";
import { ORDER } from "./sheets.ts";

/** How many references the insert broke, and the formula after the insert and the matching delete. */
export function insertThenDelete(c: InverseCase): {
  readonly broken: number | false;
  readonly restored: string;
} {
  const site = { host: 1 as SheetKey, sheets: ORDER };
  const up = shiftFormula(c.formula, site, c.insert);
  const down = up.ok ? shiftFormula(up.text, site, { ...c.insert, delta: -c.insert.delta }) : up;
  return { broken: up.ok && up.broken.length, restored: down.ok ? down.text : down.why };
}

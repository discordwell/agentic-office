// The workbook the hand cases name: its sheets in tab order, keyed 1 up, compared without case as Excel does.
import type { SheetKey } from "@agentic-office/types";
import type { FormulaSite, LineChange, SheetOrder } from "../index.ts";

export const SHEETS: readonly string[] = [
  "Sheet1",
  "Data",
  "My Sheet",
  "Jan",
  "Feb",
  "Mar",
  "Summary",
  "O'Brien",
  "2024",
  "Lines",
  "Rates",
];

export function sheetKey(name: string): SheetKey | null {
  const i = SHEETS.findIndex((s) => s.toLowerCase() === name.toLowerCase());
  return i < 0 ? null : ((i + 1) as SheetKey);
}

export const ORDER: SheetOrder = {
  key: sheetKey,
  position: (key) => (key >= 1 && key <= SHEETS.length ? key - 1 : null),
};

function must(name: string): SheetKey {
  const key = sheetKey(name);
  if (key === null) throw new Error(`no sheet ${name} in the hand cases' workbook`);
  return key;
}

const OP = /^(?:@(\S+) )?(?:(.+):)?([rc])([+-])(\d+)x(\d+)$/u;

/** "r+5x2", "Data:c-3x1", "@Lines Rates:r+1x4": the formula's sheet (Sheet1 unless named) and the change. */
export function parseOp(op: string): { readonly site: FormulaSite; readonly change: LineChange } {
  const m = OP.exec(op);
  if (m === null) throw new Error(`not an op: ${op}`);
  const host = must(m[1] ?? "Sheet1");
  const sheet = m[2] === undefined ? host : must(m[2]);
  const n = Number(m[6]);
  return {
    site: { host, sheets: ORDER },
    change: {
      sheet,
      axis: m[3] === "r" ? "row" : "col",
      at: Number(m[5]),
      delta: m[4] === "+" ? n : -n,
    },
  };
}

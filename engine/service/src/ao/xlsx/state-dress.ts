import { startXf } from "../../core/sheet-ops/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { lookOf } from "./looks.ts";

/** The parts of a cell's look that go with a state, as a format target sets them. */
export interface Dress {
  readonly fill: string | null;
  readonly color: string | null;
  readonly bold: boolean;
  readonly italic: boolean;
}

export const PLAIN: Dress = { fill: null, color: null, bold: false, italic: false };

export function dressOf(model: WorkbookModel, sheet: SheetModel, row: number, col: number): Dress {
  const words = lookOf(model.styles, startXf(sheet, { sheet: sheet.key, row, col }))?.words ?? [];
  const hex = (kind: string): string | null =>
    words.find((w) => w.startsWith(`${kind} `))?.slice(kind.length + 1) ?? null;
  return { fill: hex("fill"), color: hex("color"), bold: words.includes("bold"), italic: words.includes("italic") };
}

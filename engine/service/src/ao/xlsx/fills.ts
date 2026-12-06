// A range line's fill as the tools' fill inputs: the line names its range and its formula, so every cell of the
// range takes it, whatever the cell held (the cells that hold something are listed as overwrites, and the first
// one's content is its expect). A range past 4,000 cells goes in pieces, each with the formula as it reads from the
// piece's first cell, since the core refuses a piece written as `like` an earlier one.
import { translateFormula } from "../../core/formula/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { filled } from "./blocks.ts";
import { expectOf } from "./edits.ts";
import { cellText } from "./text.ts";

export interface FillWire {
  readonly wire: Readonly<Record<string, unknown>>;
  readonly cells: number;
}

/** The formula written for `from`, as it reads from `to`. */
function moved(formula: string, from: Area, to: Area): string {
  if (from.top === to.top && from.left === to.left) return formula;
  const t = translateFormula(
    formula.replace(/^=/u, ""),
    { row: from.top, col: from.left },
    { row: to.top, col: to.left },
  );
  return t === null ? formula : `=${t.text}`;
}

/** The piece's guard: its first cell's content as expect, and every cell that holds something as an overwrite. */
function guardOf(
  model: WorkbookModel,
  sheet: SheetModel | undefined,
  a: Area,
): Record<string, unknown> {
  if (sheet === undefined) return {};
  const first = sheet.cells.get(a.top, a.left);
  const expect = first === undefined || !filled(first) ? null : expectOf(cellText(first, model));
  const overwrites: string[] = [];
  for (let row = a.top; row <= a.bottom; row++)
    for (let col = a.left; col <= a.right; col++) {
      const c = sheet.cells.get(row, col);
      if (c !== undefined && filled(c))
        overwrites.push(formatA1({ top: row, left: col, bottom: row, right: col }, null));
    }
  return {
    ...(expect === null ? {} : { expect }),
    ...(overwrites.length === 0 ? {} : { overwrites }),
  };
}

export function fillWires(
  model: WorkbookModel,
  sheetName: string,
  range: string,
  formula: string,
  most: number,
): FillWire[] {
  const p = parseA1(range);
  const sheet = model.sheets.find((s) => s.name === sheetName);
  if (!p.ok) return [{ wire: { range, formula }, cells: 1 }];
  const r = p.range;
  const down = r.left === r.right;
  const [from, to] = down ? [r.top, r.bottom] : [r.left, r.right];
  const out: FillWire[] = [];
  for (let a = from; a <= to; a += most) {
    const z = Math.min(to, a + most - 1);
    const area = down
      ? { top: a, left: r.left, bottom: z, right: r.left }
      : { top: r.top, left: a, bottom: r.top, right: z };
    const wire = {
      range: formatA1(area, null),
      formula: moved(formula, r, area),
      ...guardOf(model, sheet, area),
    };
    out.push({ wire, cells: z - a + 1 });
  }
  return out;
}

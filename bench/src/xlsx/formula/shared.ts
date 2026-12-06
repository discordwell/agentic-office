// Every formula cell's own formula, as a reader sees it: a shared follower's is its master's translated to it
// (ECMA-376 Part 1), an array range's other cells take the anchor's, and a data table's cells read its input
// cells. And the anchored rule: a conditional format's or validation's formula is written for the top-left cell of
// its first range, and means the same offsets from every cell of it.
import { sqrefAreas } from "../reader/a1.ts";
import type { Area, Cell, CellAddress, FormulaKind, SheetRead } from "../reader/model.ts";
import { translate } from "./translate.ts";

export interface CellFormula {
  readonly kind: FormulaKind;
  /** The formula as it reads from this cell; null when its group's master does not tokenize. */
  readonly text: string | null;
  /** For a cell inside an array or data table range other than its anchor, the anchor. */
  readonly anchor: CellAddress | null;
}

const key = (row: number, col: number): string => `${row},${col}`;

function ownFormula(c: Cell, masters: ReadonlyMap<number, Cell>): CellFormula | null {
  const f = c.formula;
  if (f === null) return null;
  switch (f.kind) {
    case "normal":
    case "array":
      return { kind: f.kind, text: f.text, anchor: null };
    case "dataTable":
      return { kind: f.kind, text: `TABLE(${f.r1 ?? ""},${f.r2 ?? ""})`, anchor: null };
    case "shared": {
      const master = f.si === null ? undefined : masters.get(f.si);
      if (master === undefined || master.formula === null)
        return { kind: "shared", text: null, anchor: null };
      if (master === c) return { kind: "shared", text: f.text, anchor: null };
      return {
        kind: "shared",
        text: translate(master.formula.text, c.row - master.row, c.col - master.col),
        anchor: null,
      };
    }
  }
}

/** Each formula cell's formula by "row,col", and each stored cell an array or data table range covers. Only
 * stored cells: a range may span a whole column. */
export function expandFormulas(sheet: SheetRead): Map<string, CellFormula> {
  const masters = new Map<number, Cell>();
  const ranges: { readonly anchor: Cell; readonly kind: FormulaKind; readonly area: Area }[] = [];
  for (const c of sheet.cells) {
    const f = c.formula;
    if (f?.kind === "shared" && f.si !== null && f.text !== "" && !masters.has(f.si))
      masters.set(f.si, c);
    if ((f?.kind === "array" || f?.kind === "dataTable") && f.ref !== null)
      for (const area of sqrefAreas(f.ref)) ranges.push({ anchor: c, kind: f.kind, area });
  }
  const out = new Map<string, CellFormula>();
  for (const c of sheet.cells) {
    const own = ownFormula(c, masters);
    if (own !== null) {
      out.set(key(c.row, c.col), own);
      continue;
    }
    const r = ranges.find(
      ({ area: a }) => c.row >= a.top && c.row <= a.bottom && c.col >= a.left && c.col <= a.right,
    );
    if (r !== undefined)
      out.set(key(c.row, c.col), {
        kind: r.kind,
        text: null,
        anchor: { row: r.anchor.row, col: r.anchor.col },
      });
  }
  return out;
}

/** The anchor of a rule's sqref: the top-left cell of its first range. */
export function anchorOf(sqref: string): CellAddress | null {
  const first = sqrefAreas(sqref)[0];
  return first === undefined ? null : { row: first.top, col: first.left };
}

/** A rule's formula as it reads from one cell of its range; null when it does not tokenize. */
export function formulaAt(formula: string, anchor: CellAddress, at: CellAddress): string | null {
  return translate(formula, at.row - anchor.row, at.col - anchor.col);
}

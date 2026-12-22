// Which row of a changed workbook's sheet each row of the old one is, by the words and typed values of its cells: a row
// put in above it makes it no other row. Rows with nothing of their own to tell them by go with the row above.
import type { CellModel, SheetModel } from "../../core/sml/index.ts";

/** What a cell holds that a change elsewhere leaves alone: a typed value; a formula only that it is one. */
const signOf = (c: CellModel): string =>
  c.formula !== null || c.input.kind === "formula"
    ? "="
    : c.input.kind === "text"
      ? c.input.s
      : c.input.kind === "number"
        ? String(c.input.n)
        : c.input.kind === "bool"
          ? String(c.input.b)
          : "";

function signs(s: SheetModel): Map<number, string> {
  const out = new Map<number, string>();
  for (const r of s.cells.rowNumbers()) {
    const cells = s.cells.row(r).flatMap((c) => (signOf(c) === "" ? [] : [`${c.at.col}:${signOf(c)}`]));
    if (cells.length > 0) out.set(r, cells.join("|"));
  }
  return out;
}

/** The rows of a sheet whose words no other of its rows has, by them. */
function alone(rows: ReadonlyMap<number, string>): Map<string, number | null> {
  const by = new Map<string, number | null>();
  for (const [r, sign] of rows) by.set(sign, by.has(sign) ? null : r);
  return by;
}

export interface RowMap {
  /** Each old row with the row it is now; one with no like row in the new sheet is left out. */
  readonly now: ReadonlyMap<number, number>;
  /** Whether a row that stayed stands on another number. */
  readonly moved: boolean;
}

export function rowsNow(was: SheetModel, now: SheetModel): RowMap {
  const [old, own] = [signs(was), signs(now)];
  const [oldAlone, ownAlone] = [alone(old), alone(own)];
  const out = new Map<number, number>();
  let last = 0;
  // Pairs that keep their order: a sorted sheet's rows are others, not moved ones.
  for (const [r, sign] of old) {
    const to = oldAlone.get(sign) === r ? ownAlone.get(sign) : undefined;
    if (to !== undefined && to !== null && to > last) {
      out.set(r, to);
      last = to;
    }
  }
  const taken = new Set(out.values());
  let down = 0;
  for (const r of old.keys()) {
    const to = out.get(r);
    if (to !== undefined) down = to - r;
    else if (own.has(r + down) && !taken.has(r + down)) out.set(r, r + down);
  }
  return { now: out, moved: [...out].some(([r, to]) => r !== to) };
}

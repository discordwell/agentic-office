// The cell that brought an error into the formulas that read it: a number stood there before the change, and a text or
// nothing stands there now, while the first of the formulas is as it was.
import { sheetsNow, type BookRead } from "@agentic-office/service/ao/check";
import { graphOf, keyOf } from "@agentic-office/service/core/calc";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, type RangeAt } from "@agentic-office/types";

/** A range of more cells than this is not gone through. */
const FEW = 2000;

/** What `causeOf` gives for a cell: the address of that cell, "Costs!B3"; null where none is known. */
export function errorCauses(was: WorkbookModel | null, now: BookRead["model"], erred: readonly CellModel[]): (c: CellModel) => string | null {
  if (was === null || erred.length === 0) return () => null;
  const from = new Map([...sheetsNow(was, now)].map(([old, s]) => [s.key, old] as const));
  const sheets = new Map(now.sheets.map((s) => [s.key, s] as const));
  const errors = new Map(erred.map((c) => [keyOf(c.at), c] as const));
  const known = new Map<string, string | null>();
  const turnedIn = (r: RangeAt): string | null => {
    const [sheet, old] = [sheets.get(r.sheet), from.get(r.sheet)];
    if (sheet === undefined || old === undefined || (r.bottom - r.top + 1) * (r.right - r.left + 1) > FEW) return null;
    for (let row = r.top; row <= r.bottom; row++)
      for (let col = r.left; col <= r.right; col++)
        if (old.cells.get(row, col)?.input.kind === "number" && isNoNumber(sheet, row, col)) return formatA1({ top: row, bottom: row, left: col, right: col }, sheet.name);
    return null;
  };
  const causeOf = (c: CellModel): string | null => {
    const key = keyOf(c.at);
    const had = known.get(key);
    if (had !== undefined) return had;
    known.set(key, null);
    const reads = graphOf(now).precedents(c.at);
    const isAsBefore = from.get(c.at.sheet)?.cells.get(c.at.row, c.at.col)?.formula?.stored === c.formula?.stored;
    let cause: string | null = null;
    for (const r of isAsBefore ? reads : []) cause ??= turnedIn(r);
    // One that reads another error has it from there.
    for (const r of reads) if (cause === null && r.top === r.bottom && r.left === r.right) cause = through(errors.get(keyOf({ sheet: r.sheet, row: r.top, col: r.left })));
    known.set(key, cause);
    return cause;
  };
  const through = (c: CellModel | undefined): string | null => (c === undefined ? null : causeOf(c));
  return causeOf;
}

const isNoNumber = (s: SheetModel, row: number, col: number): boolean => {
  const c = s.cells.get(row, col);
  return c === undefined || (c.formula === null && (c.input.kind === "text" || c.cached === null));
};

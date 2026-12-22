// The guard's checks of a batch's print set-up and cell notes, beside verify.ts: each as the effect declares it,
// every other sheet's print set-up and notes as before, where no line of the sheet moved.
import type { SheetEffect, SheetEffectDiff } from "@agentic-office/contracts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";

type Print = NonNullable<NonNullable<SheetEffect["layout"]>[number]["print"]>;

/** An effect declared before columns could repeat declares none; a print area moves with its rows and columns. */
const printKey = (p: Print, rows: boolean, cols: boolean): string =>
  JSON.stringify([
    rows ? p.titleRows : null,
    p.fitWidth,
    p.landscape,
    cols ? (p.titleCols ?? null) : null,
    p.page === undefined ? null : { ...p.page, area: rows && cols ? p.page.area : null },
  ]);

/**
 * A sheet's print set-up as declared, else as before; its repeated rows or columns not compared where rows or
 * columns moved undeclared.
 */
export function printDiffs(
  s: SheetModel,
  was: SheetModel | undefined,
  said: NonNullable<SheetEffect["layout"]>[number] | undefined,
  effect: SheetEffect,
): SheetEffectDiff[] {
  const want = said?.print ?? was?.print;
  if (want === undefined) return [];
  const moved = (axis: "row" | "col"): boolean =>
    effect.coordinates.shifts.some((x) => x.sheet === s.key && x.axis === axis);
  const rows = said?.print !== undefined || !moved("row");
  const cols = said?.print !== undefined || !moved("col");
  const { page: _, ...before } = s.print;
  const now: Print = want.page === undefined ? before : s.print;
  return printKey(now, rows, cols) === printKey(want, rows, cols)
    ? []
    : [
        {
          at: s.name,
          what: "layout_differs",
          detail: `prints ${printKey(now, true, true)}, not ${printKey(want, true, true)}`,
        },
      ];
}

/** Each declared note as declared; on a sheet whose rows and columns did not move, every other note as before. */
export function noteDiffs(
  before: WorkbookModel,
  after: WorkbookModel,
  effect: SheetEffect,
): SheetEffectDiff[] {
  const out: SheetEffectDiff[] = [];
  const key = (row: number, col: number): string => `${row},${col}`;
  for (const s of after.sheets) {
    const said = new Map(
      (effect.notes ?? []).filter((n) => n.sheet === s.key).map((n) => [key(n.row, n.col), n.text]),
    );
    const moved = effect.coordinates.shifts.some((x) => x.sheet === s.key);
    const was = new Map(
      (before.sheets.find((b) => b.key === s.key)?.notes ?? []).map((n) => [
        key(n.at.row, n.at.col),
        n.text,
      ]),
    );
    const now = new Map(s.notes.map((n) => [key(n.at.row, n.at.col), n.text]));
    const cells = new Set([...said.keys(), ...(moved ? [] : [...was.keys(), ...now.keys()])]);
    for (const k of cells) {
      const want = said.has(k) ? (said.get(k) ?? null) : (was.get(k) ?? null);
      const got = now.get(k) ?? null;
      if (want !== got)
        out.push({
          at: s.name,
          what: "note_differs",
          detail: `note at ${k}: ${JSON.stringify(got)}, not ${JSON.stringify(want)}`,
        });
    }
  }
  return out;
}

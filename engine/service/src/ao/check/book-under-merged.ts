// Cells with words or figures that stand under merged cells since a change: Excel shows the first cell of a merged range
// and none of the others. A script that puts rows in or takes some out leaves the merged ranges on their numbers, where
// a range that held "Winter" and an empty cell now hides the "Summer" that came under it.
import { formatA1, type Area } from "@agentic-office/types";
import { isFilled, shownText } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { Sheets } from "./book-shifted.ts";
import { cut, some, type Finding } from "./things.ts";

export interface Under {
  readonly cell: CellModel;
  readonly by: Area;
}

const a1 = (r: Area): string => formatA1(r, null);
const nameOf = ({ at }: CellModel): string => a1({ top: at.row, bottom: at.row, left: at.col, right: at.col });

const holds = ({ formula, input }: CellModel): string => (formula !== null ? `=${formula.stored}` : JSON.stringify(input));

/** The filled cells of a sheet that its merged ranges hide. */
const hiddenIn = (s: SheetModel): Under[] =>
  s.merges.flatMap((by) =>
    s.cells
      .rowNumbers()
      .filter((r) => r >= by.top && r <= by.bottom)
      .flatMap((r) => s.cells.row(r).filter((c) => c.at.col >= by.left && c.at.col <= by.right && !(r === by.top && c.at.col === by.left) && isFilled(c)))
      .map((cell) => ({ cell, by })),
  );

/** Those that no range hid before: a value hidden so in the old sheet is its owner's. */
export function newlyHidden(was: SheetModel, now: SheetModel): Under[] {
  const all = now.merges.length === 0 ? [] : hiddenIn(now);
  if (all.length === 0) return [];
  const had = new Set(hiddenIn(was).map(({ cell }) => holds(cell)));
  return all.filter(({ cell }) => !had.has(holds(cell)));
}

export const underMerged = (x: Sheets, model: WorkbookModel): Finding[] =>
  [...x.now].flatMap(([was, now]): Finding[] => {
    const all = newlyHidden(was, now);
    if (all.length === 0) return [];
    const one = all.length === 1;
    const moved = x.rows(was).moved ? "rows" : x.cols(was).moved ? "columns" : null;
    const ranges = [...new Set(all.map((u) => a1(u.by)))];
    return [
      {
        key: `under merged ${now.name}`,
        at: `sheet "${now.name}"`,
        seen: `${some(all.map(({ cell }) => `${nameOf(cell)} "${cut(shownText(cell, model).shown, 32)}"`))} ${one ? "does" : "do"} not show, as ${one ? "it stands" : "they stand"} under merged cells, ${some(ranges)}, of which Excel shows the first cell alone${moved === null ? "" : `: ${moved} moved, and the merged cells stayed on their numbers`}`,
        fix: moved !== null ? `Give each merged range the ${moved} it had before they moved (openpyxl's insert_${moved === "rows" ? "rows and delete_rows" : "cols and delete_cols"} leave them: unmerge first, merge again after)` : `Unmerge ${ranges.length === 1 ? "it" : "them"}, or put what stands there elsewhere`,
        rank: 1 as const,
      },
    ];
  });

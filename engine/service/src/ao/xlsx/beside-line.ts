// The receipt's line of the cells of a column a save added to a table, whose look is that of the cells beside them.
import type { SheetApplied } from "@agentic-office/contracts";
import { parseA1, type XfIndex } from "@agentic-office/types";
import { lookToTake } from "../../core/sheet-ops/added-looks.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";

const PLAIN = 0 as XfIndex;

type Beside = Extract<SheetApplied["notes"][number], { note: "look_beside" }>;

/**
 * Of the cells that took the look of those beside them, whether each has that of a cell of its row still, or some do:
 * a cell between them had a look of its own, or a format line of the save stands over it. Colour does not count: a
 * formula has its row's.
 */
function stillBeside(n: Beside, after: WorkbookModel): { readonly all: boolean; readonly some: boolean } {
  const [at, like] = [parseA1(n.at), parseA1(n.like)];
  const sheet = at.ok ? after.sheets.find((s) => s.name === at.sheet) : undefined;
  if (!at.ok || !like.ok || sheet === undefined) return { all: false, some: false };
  const look = (xf: XfIndex): string => lookToTake(after.styles, xf, false);
  const plain = look(PLAIN);
  const looks = (row: number, r: typeof at.range): string[] =>
    Array.from({ length: r.right - r.left + 1 }, (_, k) => look(sheet.cells.get(row, r.left + k)?.xf ?? PLAIN));
  let [all, some] = [true, false];
  for (let row = at.range.top; row <= at.range.bottom; row++) {
    const beside = looks(row, like.range);
    const taken = looks(row, at.range);
    const same = taken.every((x) => beside.includes(x));
    all &&= same;
    some ||= same && taken.some((x) => x !== plain);
  }
  return { all, some };
}

/** "Prices!F1:I6 took the look of E1:E6 beside them", or null once format lines of the save gave them all another. */
export function besideLine(n: Beside, after: WorkbookModel): string | null {
  const { all, some } = stillBeside(n, after);
  if (!some) return null;
  const like = parseA1(n.like);
  const row = like.ok && like.range.right > like.range.left ? ", each of a cell in its row" : "";
  if (!all) return `the cells written in ${n.at} with no look of their own took that of ${n.like} beside them${row}`;
  return `${n.at} took the look of ${n.like} beside ${n.at.includes(":") ? "them" : "it"}${row}`;
}

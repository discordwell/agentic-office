// The receipt's line of the cells of a column a save added to a table, whose look is that of the cells beside them.
import type { SheetApplied } from "@agentic-office/contracts";
import { parseA1, type XfIndex } from "@agentic-office/types";
import type { WorkbookModel } from "../../core/sml/index.ts";

type Beside = Extract<SheetApplied["notes"][number], { note: "look_beside" }>;

/** Whether cells that took the look of those beside them still have it: a format line of the save stands over it. */
function stillBeside(n: Beside, after: WorkbookModel): boolean {
  const [at, like] = [parseA1(n.at), parseA1(n.like)];
  const sheet = at.ok ? after.sheets.find((s) => s.name === at.sheet) : undefined;
  if (!at.ok || !like.ok || sheet === undefined) return false;
  const look = (r: typeof at.range): string => {
    const style = after.styles.classOf(sheet.cells.get(r.top, r.left)?.xf ?? (0 as XfIndex));
    return JSON.stringify([style?.font, style?.fill, style?.border]);
  };
  return look(at.range) === look(like.range);
}

/** "Prices!F1:I6 took the look of E1:E6 beside them", or null once a format line of the save gave them another. */
export function besideLine(n: Beside, after: WorkbookModel): string | null {
  if (!stillBeside(n, after)) return null;
  return `${n.at} took the look of ${n.like} beside ${n.at.includes(":") ? "them" : "it"}`;
}

// Words of a workbook in the colour of the ground they stand on, as headings in white whose dark fill was lost on the
// way: nobody sees that they are there. A colour the sheet wrote on that ground before is its author's own.
import { formatA1 } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { areasOf } from "../xlsx/areas.ts";
import { faintAmong, type Faint } from "../xlsx/contrast.ts";
import { shownText } from "../xlsx/text.ts";
import { cut, some, type Finding } from "./things.ts";

/** A contrast to 1 under which words are taken for blank. */
const UNSEEN = 1.5;

/** The words of a sheet that nobody sees, but where a rule of the sheet may give them another colour. */
function unseen(m: WorkbookModel, s: SheetModel): Faint[] {
  const ruled = s.conditional.flatMap((c) => c.at);
  const filled = s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => c.input.kind !== "empty" || c.cached !== null));
  return faintAmong(m, s, filled, UNSEEN).flatMap((f) => {
    const cells = f.cells.filter(
      (c) => !ruled.some((a) => c.at.row >= a.top && c.at.row <= a.bottom && c.at.col >= a.left && c.at.col <= a.right) && shownText(c, m).trim() !== "",
    );
    return cells.length === 0 ? [] : [{ ...f, cells }];
  });
}

/** `was`: the sheet as it was, null for a new one or none known. */
export function faintFindings(was: { readonly model: WorkbookModel; readonly sheet: SheetModel } | null, now: WorkbookModel, s: SheetModel): Finding[] {
  const found = unseen(now, s);
  if (found.length === 0) return [];
  const had = new Set((was === null ? [] : unseen(was.model, was.sheet)).map((f) => `${f.font} ${f.fill}`));
  return found.filter((f) => !had.has(`${f.font} ${f.fill}`)).map((f) => {
    const one = f.cells.length === 1;
    const words = some(f.cells.map((c) => `"${cut(shownText(c, now), 32)}"`));
    const at = some(areasOf(f.cells.map((c) => c.at)).map((a) => formatA1(a, null)));
    return {
      key: `faint ${s.name} ${at}`,
      at: `sheet "${s.name}", ${at}`,
      seen: `${words} ${one ? "is" : "are"} there and nobody sees ${one ? "it" : "them"}: ${f.font} on ${f.fill}`,
      fix: `Give ${one ? "it" : "them"} a fill that shows ${one ? "it" : "them"}, or a font colour that reads`,
      rank: 1 as const,
    };
  });
}

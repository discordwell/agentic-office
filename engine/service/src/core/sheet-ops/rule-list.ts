// A drop-down list's choices changed by a format op: its new formula1 as Excel writes it, a list typed into the rule
// between quotes, or one row or one column of cells, or a defined name, that it reads.
import type { RefusalReason } from "@agentic-office/contracts";
import { formatA1, parseA1 } from "@agentic-office/types";
import { byNearness } from "../constructs/bookmarks.ts";
import type { WorkbookModel } from "../sml/index.ts";

/** Excel's limit on a list typed into its rule: past it, Excel repairs the file when it opens it. */
export const TYPED_MOST = 255;

/** The sheet a list's range names that the workbook lacks, refused naming its worksheets nearest first; else null. */
export function listSheetGone(model: WorkbookModel, list: string): RefusalReason | null {
  const p = parseA1(list);
  const sheet = p.ok ? p.sheet : null;
  if (sheet === null || model.sheets.some((s) => s.name.toLowerCase() === sheet.toLowerCase())) return null;
  const names = model.sheets.filter((s) => s.kind === "worksheet").map((s) => s.name);
  return { code: "sheet_not_found", sheet, candidates: byNearness(sheet, names) };
}

/** Why `list` cannot be a list's formula1 in this workbook, its sheet there (listSheetGone), or null when it can. */
export function listProblem(model: WorkbookModel, list: string): string | null {
  if (/^".*"$/su.test(list))
    return list.length - 2 > TYPED_MOST
      ? `a list typed into its rule holds at most ${TYPED_MOST} characters`
      : null;
  if (model.names.some((n) => n.name.toLowerCase() === list.toLowerCase())) return null;
  const p = parseA1(list);
  if (!p.ok) return `${list} is no range, no name of the workbook and no list in quotes`;
  const a = p.range;
  return a.top !== a.bottom && a.left !== a.right
    ? `${formatA1(a, null)} spans more than one row and more than one column, and a list reads one of either`
    : null;
}

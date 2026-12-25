// Rows frozen at the head of a sheet that stand as high as a laptop's screen: they never scroll, so that nobody there
// gets to see a row under them. A script freezes the heading of a list that stands far down the sheet, under a summary.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import type { SheetModel } from "@agentic-office/service/core/sml";
import type { BookLook } from "./parts.ts";

/** What a laptop shows of a sheet at its usual scale, in points. */
const SCREEN = 400;
/** A row with no height of its own. */
const USUAL = 15;

const frozenHeight = (sheet: SheetModel): number =>
  Array.from({ length: sheet.frozen?.rows ?? 0 }, (_, k) => sheet.rows.get(k + 1)).reduce((h, row) => h + (row?.hidden === true ? 0 : (row?.size ?? sheet.defaultHeight ?? USUAL)), 0);

export function frozenHigh({ was, now }: BookLook): Finding[] {
  const old = was === null ? new Map<SheetModel, SheetModel>() : new Map([...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  return now.model.sheets.flatMap((sheet): Finding[] => {
    const [high, before] = [frozenHeight(sheet), old.get(sheet)];
    if (sheet.state !== "visible" || high < SCREEN || (before !== undefined && frozenHeight(before) >= SCREEN)) return [];
    const rows = sheet.frozen?.rows ?? 0;
    return [
      {
        key: `frozen high ${sheet.name}`,
        at: `sheet "${sheet.name}"`,
        seen: `its first ${rows} rows are frozen and stand ${Math.round(high)} points high together, as much as a laptop shows of a sheet: the rows under them cannot be scrolled into sight there`,
        fix: "Take the freeze off (openpyxl: sheet.freeze_panes = None), or freeze fewer rows",
        rank: 1,
      },
    ];
  });
}

// A freeze the save set that keeps more rows on screen than a laptop's Excel window shows: the rows under it scarcely
// scroll into view, so the receipt says how tall it is and the freeze that keeps the sheet's header row alone.
import { columnLetters } from "@agentic-office/types";
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import { regionsOf } from "@agentic-office/service/core/regions";
import type { WorkbookModel } from "@agentic-office/service/core/sml";

/** A row with no height of its own, in points: Calibri 11's. */
const ROW_PT = 15;
/** The grid a laptop's Excel window shows at 100%, 768 pixels high less the ribbon and bars: about 20 rows. */
const SHOWN_PT = 300;

export function frozenTall(written: readonly SheetEdit[], after: WorkbookModel): string[] {
  const out: string[] = [];
  for (const e of written) {
    if (e.kind !== "view" || e.freeze === null) continue;
    const s = after.sheets.find((x) => x.name === e.sheet);
    const rows = s?.frozen?.rows ?? 0;
    if (s === undefined || rows === 0) continue;
    let pt = 0;
    for (let r = 1; r <= rows; r++) {
      const line = s.rows.get(r);
      pt += line?.hidden === true ? 0 : (line?.size ?? ROW_PT);
    }
    if (pt <= SHOWN_PT) continue;
    const at = `${columnLetters((s.frozen?.cols ?? 0) + 1)}${rows + 1}`;
    const regions = regionsOf(s, after);
    const head = regions.find((r) => r.headerRow !== null && r.headerRow < rows)?.headerRow ?? null;
    const alone =
      head === null ? "" : `; \` · frozen at A${head + 1}\` keeps header row ${head} alone`;
    const shown = `a laptop's Excel window shows about ${SHOWN_PT / ROW_PT} rows`;
    const kept = `${s.name} frozen at ${at} keeps rows 1 to ${rows} on screen`;
    const tall = `${kept}, ${Math.round(pt)} pt: ${shown}`;
    out.push(`${tall}, so the rows under them scarcely scroll into view${alone}`);
  }
  return out;
}

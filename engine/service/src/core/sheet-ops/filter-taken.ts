// A sheet's filter buttons taken over by a table made over their whole range, as Excel's Format as Table does: the table
// has the buttons, with the criteria and the sort they held, and the sheet's own autoFilter and its _FilterDatabase name
// go, as Excel refuses a file whose sheet filter and table share cells.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Area, RangeAt } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { attrAt, attrSplice, childNamed, childrenNamed, removal, tokensOf } from "../refs/sheet-xml.ts";
import { cellPrefix } from "../sheet-write/rows.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { elementRange, spliceXml } from "../xml/index.ts";
import { filterNames } from "./filter-move.ts";

/** Whether a table over `r` takes the sheet's filter over: the filter's header row is the table's, and `r` holds it whole. */
export const takesFilter = (f: Area, r: Area): boolean =>
  f.top === r.top && f.bottom <= r.bottom && f.left >= r.left && f.right <= r.right;

/** The criteria and the sort of a sheet's filter, as a table over `r` holds them. */
export interface TakenFilter {
  /** The `<filterColumn>` elements, for the table's `<autoFilter>`. */
  readonly columns: string;
  /** The `<sortState>`, which stands beside it in a table. */
  readonly sort: string;
}

/** What the filter of `sheet` holds for a table over `r`; null where its markup is not a table's as it stands. */
export function takenFilter(doc: OpenDocument, sheet: SheetModel, r: RangeAt): TakenFilter | null {
  const f = sheet.autoFilter;
  if (sheet.part === null || f === null) return null;
  const t = tokensOf(doc, sheet.part);
  const filter = childNamed(t, t.root, "autoFilter");
  if (filter === undefined) return null;
  const own = cellPrefix(t);
  const texts = (local: string): string => {
    const els = childrenNamed(t, filter, local);
    return els
      .map((el) => {
        const { from, to } = elementRange(t, el);
        const id = Number(attrAt(t, el, "colId")?.value ?? Number.NaN);
        const at = attrSplice(t, el, "colId", String(id + f.left - r.left));
        const text = Number.isInteger(id)
          ? spliceXml(t.source.slice(from, to), [{ ...at, from: at.from - from, to: at.to - from }])
          : t.source.slice(from, to);
        return own === "" ? text : text.replaceAll(`<${own}`, "<").replaceAll(`</${own}`, "</");
      })
      .join("");
  };
  const out = { columns: texts("filterColumn"), sort: texts("sortState") };
  // A name of another namespace is declared on the sheet's root, which the table's part has not.
  return /<\/?[A-Za-z0-9]+:|\s(?!xmlns)[A-Za-z0-9]+:[A-Za-z]+=/u.test(out.columns + out.sort) ? null : out;
}

/** The sheet's own filter and its name taken out of the package. */
export function dropFilter(plan: PartPlan, model: WorkbookModel, sheets: readonly SheetModel[]): void {
  const moves = new Map(
    sheets.flatMap((s) => (s.autoFilter === null ? [] : [[s, { from: { ...s.autoFilter, sheet: s.key }, to: null }] as const])),
  );
  for (const s of moves.keys()) {
    if (s.part === null) continue;
    const t = plan.tokens(s.part);
    const filter = childNamed(t, t.root, "autoFilter");
    if (filter !== undefined) plan.splice(s.part, removal(t, filter));
  }
  for (const x of filterNames(plan.doc, model, moves)) plan.splice(model.part, x);
}

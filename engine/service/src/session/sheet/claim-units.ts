// The units of a workbook claim that are not cells or lines (claims.ts): frozen panes and chart ops, each named as a
// sheet op is, by the sheet's name or any cell of it; and how a claim's anchor names a sheet.
import { foldLookalikes } from "@agentic-office/contracts/fold";
import { quoteSheet, type RangeAt, type SheetOp } from "@agentic-office/types";
import type { SheetDiff } from "./diff.ts";
import type { SheetView } from "./types.ts";

export const folded = (s: string): string => foldLookalikes(s.trim()).folded.toLowerCase();
/** A sheet as a claim names it, "Rates", "'Rate table'", "{Rate table}" or "'Rate table'!A1", as its bare name. */
export const sheetNamed = (n: string): string =>
  n
    .trim()
    .replace(/^\{(.*)\}$/u, "$1")
    .replace(/!.*$/u, "")
    .replace(/^'(.*)'$/u, "$1")
    .replaceAll("''", "'");

export interface Unit {
  readonly anchor: string;
  readonly covers: (a: RangeAt | null, name: string) => boolean;
  readonly deleted: boolean;
  /** The cells a `now` is read in; null for a sheet op, which is named by the sheet's name, and for a delete. */
  readonly area: RangeAt | null;
  readonly now?: string;
  /** An inserted line, whose `now` is its label. */
  readonly line?: true;
  /** A cell whose look changed and whose value did not: no text of it is new, so any `now` names it. */
  readonly look?: true;
}

/** Panes frozen or unfrozen, or a print set-up changed: claimed, as a sheet op is, by the sheet's name or any cell of it. */
export function panesUnits(d: SheetDiff): Unit[] {
  return d.layout.flatMap((l): Unit[] =>
    l.frozen === null && l.print === null
      ? []
      : [
          {
            anchor: quoteSheet(l.name),
            covers: (a, n) =>
              folded(sheetNamed(n)) === folded(l.name) || (a !== null && a.sheet === l.sheet),
            deleted: false,
            area: null,
          },
        ],
  );
}

/** A chart op, claimed as a sheet op is: by its sheet's name, any cell of the sheet, or "chart N". */
export function chartUnit(
  view: SheetView,
  op: Extract<SheetOp, { op: "add_chart" | "edit_chart" | "delete_chart" }>,
): Unit {
  const name =
    [...view.state.model.sheets, ...view.base.model.sheets].find((x) => x.key === op.sheet)?.name ??
    "";
  return {
    anchor: `${quoteSheet(name)} chart`,
    covers: (a, n) =>
      folded(sheetNamed(n)) === folded(name) ||
      /\bchart\b/iu.test(n) ||
      (a !== null && a.sheet === op.sheet),
    deleted: op.op === "delete_chart",
    area: null,
  };
}

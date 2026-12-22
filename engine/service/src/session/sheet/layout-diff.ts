// The turn's net change to widths, panes and print set-up: each sheet of the base whose frozen panes, column widths or
// print set-up differ in the draft, its columns read through the coordinate history. The card lists them; a claim
// names a frozen pane or a print set-up by its sheet, and a width is a consequence it may name and need not.
import { columnLetters, type RangeAt, type SheetKey } from "@agentic-office/types";
import { pageSaid } from "../../core/printing/index.ts";
import { panesText } from "../../core/regions/views.ts";
import { columnWidth } from "../../core/regions/widths.ts";
import type { PrintFacts } from "../../core/sml/index.ts";
import { inBase } from "./turn.ts";
import type { SheetView } from "./types.ts";

export interface LayoutChange {
  readonly sheet: SheetKey;
  readonly name: string;
  /** The panes in the base and now, when they differ; null when they do not. */
  readonly frozen: { readonly from: string | null; readonly to: string | null } | null;
  /** Each column whose width differs from its base column's, at its number now. */
  readonly widths: readonly { readonly col: number; readonly from: number; readonly to: number }[];
  /** Each table the base did not have, by name, over its range now. */
  readonly tables: readonly { readonly name: string; readonly range: RangeAt }[];
  /** How it prints now, when the turn changed it; null when it did not. */
  readonly print: string | null;
}

/** "rows 1:3 atop each page · one page wide · landscape", the sheet's print set-up in a card's words. */
function printWords(p: PrintFacts): string {
  const r = p.titleRows;
  const rows = r === null ? "no rows atop each page" : `rows ${r.first}:${r.last} atop each page`;
  const c = p.titleCols;
  return [
    rows,
    ...(c === null
      ? []
      : [`columns ${columnLetters(c.first)}:${columnLetters(c.last)} at the left of each page`]),
    p.fitWidth ? "one page wide" : "as wide as it is",
    p.landscape ? "landscape" : "portrait",
    ...pageSaid(p.page).values(),
  ].join(" · ");
}

export function layoutChanges(view: SheetView): LayoutChange[] {
  return view.state.model.sheets.flatMap((s): LayoutChange[] => {
    const base = view.base.model.sheets.find((b) => b.key === s.key);
    if (base === undefined) return [];
    const [was, now] = [panesText(base.frozen), panesText(s.frozen)];
    const widths = [...s.cols.keys()]
      .sort((a, b) => a - b)
      .flatMap((col) => {
        const at = inBase(view, { sheet: s.key, row: 1, col });
        if (at === null) return [];
        const [from, to] = [columnWidth(base, at.col), columnWidth(s, col)];
        return from === to ? [] : [{ col, from, to }];
      });
    const frozen = was === now ? null : { from: was, to: now };
    const old = new Set(base.tables.map((t) => t.name.toLowerCase()));
    const tables = s.tables
      .filter((t) => !old.has(t.name.toLowerCase()))
      .map((t) => ({ name: t.name, range: t.range }));
    const [pWas, pNow] = [printWords(base.print), printWords(s.print)];
    const print = pWas === pNow ? null : pNow;
    return frozen === null && widths.length === 0 && tables.length === 0 && print === null
      ? []
      : [{ sheet: s.key, name: s.name, frozen, widths, tables, print }];
  });
}

/** A claimed area that names a width or a pane the turn changed: on a changed column, or any cell of a frozen sheet. */
export function namesLayout(changes: readonly LayoutChange[], a: RangeAt): boolean {
  return changes.some(
    (c) =>
      c.sheet === a.sheet &&
      (c.frozen !== null ||
        c.print !== null ||
        c.widths.some((w) => w.col >= a.left && w.col <= a.right) ||
        c.tables.some(
          (t) =>
            t.range.top <= a.bottom &&
            a.top <= t.range.bottom &&
            t.range.left <= a.right &&
            a.left <= t.range.right,
        )),
  );
}

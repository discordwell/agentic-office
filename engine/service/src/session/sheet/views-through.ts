// A batch's panes and print set-up through its own line changes: like its widths and looks they name lines as the draft
// stood before them, so the rows frozen over a list, the header repeated in print and the cells that print are those,
// wherever the batch's inserts and deletes leave them.
import { formatA1, parseA1, type Area, type FreezePanes, type PrintSetup, type SheetKey } from "@agentic-office/types";
import { frozenAfter } from "../../core/refs/panes.ts";
import { shiftArea, shiftSpan } from "../../core/refs/span.ts";
import type { HolderChange } from "../../core/refs/types.ts";

type Lines = { readonly first: number; readonly last: number };

const ofSheet = (changes: readonly HolderChange[], sheet: SheetKey): readonly HolderChange[] => changes.filter((c) => c.sheet === sheet);

export function freezeThrough(f: FreezePanes, all: readonly HolderChange[]): FreezePanes {
  const along = (axis: "row" | "col", n: number): number =>
    ofSheet(all, f.sheet).reduce((lines, c) => (c.axis === axis ? frozenAfter({ lines, next: lines + 1 }, c, Infinity).lines : lines), n);
  return { ...f, rows: along("row", f.rows), cols: along("col", f.cols) };
}

/** Lines repeated in print where the changes leave them; as asked where a delete takes them all. */
function linesThrough(l: Lines | null, axis: "row" | "col", changes: readonly HolderChange[]): Lines | null {
  if (l === null) return null;
  let at: readonly [number, number] | null = [l.first, l.last];
  for (const c of changes) if (at !== null && c.axis === axis) at = shiftSpan(at[0], at[1], { ...c, grow: null });
  return at === null ? l : { first: at[0], last: at[1] };
}

/** An area that prints, with what is put in over its first row or left of its first column where that is the sheet's. */
function printed(a: Area, changes: readonly HolderChange[]): Area | null {
  const now = changes.reduce<Area | null>((at, c) => (at === null ? null : shiftArea(at, c)), a);
  return now === null ? null : { ...now, top: a.top === 1 ? 1 : now.top, left: a.left === 1 ? 1 : now.left };
}

/** "A1:F40, H1:K9" where the changes leave it; a name's formula, and an area a delete takes whole, as asked. */
function areaThrough(text: string | null, changes: readonly HolderChange[]): string | null {
  const parts = text === null || text.startsWith("=") ? [] : text.split(", ").map((p) => parseA1(p));
  const now = parts.flatMap((p) => (p.ok ? (printed(p.range, changes) ?? []) : []));
  return now.length === 0 ? text : now.map((a) => formatA1(a, null)).join(", ");
}

export function printThrough(p: PrintSetup, all: readonly HolderChange[]): PrintSetup {
  const changes = ofSheet(all, p.sheet);
  if (changes.length === 0) return p;
  return {
    ...p,
    ...(p.titleRows === undefined ? {} : { titleRows: linesThrough(p.titleRows, "row", changes) }),
    ...(p.titleCols === undefined ? {} : { titleCols: linesThrough(p.titleCols, "col", changes) }),
    ...(p.page?.area === undefined ? {} : { page: { ...p.page, area: areaThrough(p.page.area, changes) } }),
  };
}

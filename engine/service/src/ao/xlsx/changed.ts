// The formula cells a save did not write whose value it changed, each once, from its value before the save to its
// value after it. Each call of a save works its formulas out again, so a cell a later call changes again would read
// as two steps, "41,250 → 0" and then "0 → 2,556,172".
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1 } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";
import { ARROW, cellText } from "./text.ts";

/** Cells named with their values; past this many the rest are counted. */
const TOP = 4;

/**
 * Where a row or column of the save's base is after its inserts and deletes, all planned at that base; null: gone.
 * `edits` are one sheet's.
 */
export function mapped(
  n: number,
  axis: "rows" | "cols",
  edits: readonly SheetEdit[],
): number | null {
  let to = n;
  for (const e of edits) {
    if ((e.kind !== "insert" && e.kind !== "delete") || e.axis !== axis) continue;
    if (e.kind === "insert" && e.after < n) to += e.count;
    if (e.kind === "delete" && n >= e.first && n <= e.last) return null;
    if (e.kind === "delete" && e.last < n) to -= e.last - e.first + 1;
  }
  return to;
}

/** The cells of one sheet the save wrote, as base addresses "row:col". */
function written(edits: readonly SheetEdit[]): Set<string> {
  const out = new Set<string>();
  for (const e of edits) {
    const at = e.kind === "set" ? e.at : e.kind === "fill" ? e.range : null;
    const p = at === null ? null : parseA1(at);
    if (p?.ok !== true) continue;
    for (let row = p.range.top; row <= p.range.bottom; row++)
      for (let col = p.range.left; col <= p.range.right; col++) out.add(`${row}:${col}`);
  }
  return out;
}

const shown = (c: CellModel, model: WorkbookModel): string =>
  cellText(c, model).split(ARROW).slice(1).join(ARROW);

/** How far a value moved, for naming the largest changes first. */
function rank(a: CellModel, b: CellModel): number {
  const [x, y] = [a.cached, b.cached];
  if (x?.kind !== "number" || y?.kind !== "number") return 1;
  return Math.abs(y.n - x.n) / Math.max(Math.abs(x.n), 1e-9);
}

interface Change {
  readonly text: string;
  readonly rank: number;
  readonly own: boolean;
}

function sheetChanges(
  before: WorkbookModel,
  after: WorkbookModel,
  s: SheetModel,
  edits: readonly SheetEdit[],
): Change[] {
  const now = after.sheets.find((x) => x.name === s.name);
  if (now === undefined || s.kind !== "worksheet") return [];
  const mine = edits.filter((e) => "sheet" in e && e.sheet === s.name);
  const own = written(mine);
  const out: Change[] = [];
  for (const row of s.cells.rowNumbers())
    for (const c of s.cells.row(row)) {
      if (c.formula === null || own.has(`${row}:${c.at.col}`)) continue;
      const [r, k] = [mapped(row, "rows", mine), mapped(c.at.col, "cols", mine)];
      const d = r === null || k === null ? undefined : now.cells.get(r, k);
      if (d === undefined || d.formula === null || d.cached === null) continue;
      const [was, is] = [shown(c, before), shown(d, after)];
      if (was === is) continue;
      const at = formatA1(
        { top: d.at.row, left: d.at.col, bottom: d.at.row, right: d.at.col },
        s.name,
      );
      out.push({
        text: `${at} ${was || '""'} → ${is || '""'}`,
        rank: rank(c, d),
        own: own.size > 0,
      });
    }
  return out;
}

/** "754 changed value, among them …": the save's changes to formula values, each before and after; null for none. */
export function valuesChanged(
  before: WorkbookModel,
  after: WorkbookModel,
  edits: readonly SheetEdit[],
): string | null {
  const all = before.sheets.flatMap((s) => sheetChanges(before, after, s, edits));
  if (all.length === 0) return null;
  const top = all
    .toSorted((a, b) => Number(a.own) - Number(b.own) || b.rank - a.rank)
    .slice(0, TOP)
    .map((x) => x.text);
  return `${all.length} changed value${all.length > TOP ? ", among them" : ":"} ${top.join(", ")}`;
}

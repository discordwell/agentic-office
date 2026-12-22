// A sheet's format calls: its looks counted by the cells they cover, the way a call's limit counts them, and a look
// over more cells than a call takes split in bands of rows; its notes, panes and printing, which hold no cells, in
// calls of their own.
import { wholeAxis } from "../../core/sheet-ops/format-lines.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1 } from "@agentic-office/types";
import { CELLS, chunks, item, type Call, type Item } from "./calls.ts";
import type { SheetEdit } from "./edits.ts";
import { linkLook } from "./links.ts";

export interface Reach {
  readonly bottom: number;
  readonly right: number;
}

/**
 * A sheet's used rows and columns once the save's own cells and fills are in, which its looks follow; with the lines
 * its inserts add, for looks that go after them.
 */
export function reachOf(
  model: WorkbookModel,
  sheet: string,
  edits: readonly SheetEdit[],
  late: boolean,
): Reach {
  const used = model.sheets.find((s) => s.name === sheet)?.used;
  let [bottom, right] = [used?.bottom ?? 0, used?.right ?? 0];
  for (const e of edits) {
    if (late && e.kind === "insert" && e.axis === "rows") bottom += e.count;
    if (late && e.kind === "insert" && e.axis === "cols") right += e.count;
    const p = e.kind === "set" ? parseA1(e.at) : e.kind === "fill" ? parseA1(e.range) : null;
    if (p?.ok !== true) continue;
    [bottom, right] = [Math.max(bottom, p.range.bottom), Math.max(right, p.range.right)];
  }
  return { bottom, right };
}

/** The cells a look's range covers within the sheet's used rows and columns, as a call's limit counts them. */
function lookCells(reach: Reach, range: string): number {
  const p = parseA1(range);
  if (!p.ok) return 1;
  const bottom = Math.min(p.range.bottom, Math.max(p.range.top, reach.bottom));
  const right = Math.min(p.range.right, Math.max(p.range.left, reach.right));
  return (bottom - p.range.top + 1) * (right - p.range.left + 1);
}

/**
 * A look over more cells than a call takes, in bands of rows: a look sets each cell alone, so bands give the same. A
 * look over whole columns or rows goes whole, as it sets the lines themselves.
 */
function lookItems(reach: Reach, e: Extract<SheetEdit, { kind: "look" }>): Item[] {
  const t = e.target;
  const cells = lookCells(reach, t.range);
  const p = parseA1(t.range);
  const whole = p.ok && wholeAxis(p.range) !== null;
  if (cells <= CELLS || !p.ok || whole || t.width !== undefined || t.table !== undefined)
    return [item(e, "targets", { ...t }, cells)];
  const r = { ...p.range, bottom: Math.min(p.range.bottom, reach.bottom) };
  const step = Math.max(1, Math.floor(CELLS / (r.right - r.left + 1)));
  const out: Item[] = [];
  for (let top = r.top; top <= r.bottom; top += step) {
    const band = formatA1({ ...r, top, bottom: Math.min(r.bottom, top + step - 1) }, null);
    out.push(item(e, "targets", { ...t, range: band }, lookCells(reach, band)));
  }
  return out;
}

/** A sheet's format calls: its looks by their cells; its notes, panes and printing apart. */
export function formatCalls(
  model: WorkbookModel,
  sheet: string,
  edits: readonly SheetEdit[],
  late = false,
): Call[] {
  const reach = reachOf(model, sheet, edits, late);
  // A look line removed clears its range in calls of their own first: a call writes each cell once, and a narrower
  // line on part of that range sets it again.
  const looksOf = (clear: boolean): Item[] =>
    edits
      .filter((e) => e.kind === "look" && (e.from.after === "") === clear)
      // A look a new row takes from the row above it goes before format.md's own, which build on it.
      .toSorted((x, y) => Number(x.from.file === "format.md") - Number(y.from.file === "format.md"))
      .flatMap((e) => (e.kind === "look" ? lookItems(reach, e) : []));
  const rest = edits.flatMap((e): Item[] => {
    if (e.kind === "note")
      return [
        item(e, "notes", {
          at: e.at,
          text: e.text,
          ...(e.expect === null ? {} : { expect: e.expect }),
        }),
        ...linkLook(model, edits, e, e.at),
      ];
    if (e.kind !== "view") return [];
    const wire = {
      ...(e.freeze === null ? {} : { freeze: e.freeze }),
      ...(e.print === null ? {} : { print: e.print }),
    };
    return [item(e, "view", wire)];
  });
  return [
    ...chunks("sheet.format", sheet, looksOf(true), CELLS, 100),
    ...chunks("sheet.format", sheet, looksOf(false), CELLS, 100),
    ...chunks("sheet.format", sheet, rest, CELLS, 100),
  ];
}

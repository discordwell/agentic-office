// Rows a save filled just below the range a sheet's filter buttons had, and columns it filled just right of it, which
// their range now leaves out: a filter sorts and hides only the rows of its range and puts buttons only on its columns,
// so the receipt names them and the line that takes them in, the one `#` line of a sheet's file a save writes. Rows
// and columns a changed range leaves out are the line's own choice and get no note.
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type Area } from "@agentic-office/types";
import type { WorkbookLayout } from "./layout.ts";

/** How many lines past `area`, rows below it or columns right of it, hold something along it, with no empty between. */
function linesPast(sheet: SheetModel, area: Area, axis: "rows" | "cols"): number {
  const filled = (k: number): boolean => {
    const [from, to] = axis === "rows" ? [area.left, area.right] : [area.top, area.bottom];
    for (let j = from; j <= to; j++) {
      const c = axis === "rows" ? sheet.cells.get(k, j) : sheet.cells.get(j, k);
      if ((c?.input.kind ?? "empty") !== "empty") return true;
    }
    return false;
  };
  const edge = axis === "rows" ? area.bottom : area.right;
  let n = 0;
  while (filled(edge + n + 1)) n++;
  return n;
}

const ONLY = "of the `#` lines, a save writes this one alone";

/**
 * The line for the rows or columns a save filled past `had` that the filter's range `f` leaves out, with the sheet's
 * file at `path`; null for none.
 */
function shortLine(
  path: string,
  sheets: { readonly was: SheetModel; readonly now: SheetModel },
  { had, f }: { readonly had: Area; readonly f: Area },
  axis: "rows" | "cols",
): string | null {
  const [old, added] = [linesPast(sheets.was, had, axis), linesPast(sheets.now, had, axis)];
  const [edge, reach] = axis === "rows" ? [had.bottom, f.bottom] : [had.right, f.right];
  const last = edge + added;
  if (added <= old || last <= reach) return null;
  const first = Math.max(edge + old + 1, reach + 1);
  const one = first === last;
  const [kind, name, where] =
    axis === "rows"
      ? ["row", String, "below"]
      : ["column", (k: number) => columnLetters(k), "beside"];
  const lines = one ? `${kind} ${name(last)}` : `${kind}s ${name(first)} to ${name(last)}`;
  const grown = formatA1(axis === "rows" ? { ...f, bottom: last } : { ...f, right: last }, null);
  return `${lines}, filled, right ${where} ${formatA1(had, null)}, ${one ? "is" : "are"} not in the filter buttons' range ${formatA1(f, null)}: write \`# filter buttons on ${grown}\` in ${path} to take ${one ? "it" : "them"} in: ${ONLY}`;
}

/**
 * One line for each sheet whose save filled rows right below or columns right beside its filter's old range that its
 * range leaves out. A sheet is found in `before` by its key, so one the save renamed is still the sheet it was.
 */
export function filterShort(before: WorkbookModel, after: WorkbookLayout): string[] {
  const out: string[] = [];
  for (const [path, layout] of after.sheets) {
    const now = after.model.sheets.find((s) => s.name === layout.name);
    const was = before.sheets.find((s) => s.key === now?.key);
    const [had, f] = [was?.autoFilter ?? null, now?.autoFilter ?? null];
    if (now === undefined || was === undefined || had === null || f === null) continue;
    for (const axis of ["rows", "cols"] as const) {
      const line = shortLine(path, { was, now }, { had, f }, axis);
      if (line !== null) out.push(line);
    }
  }
  return out;
}

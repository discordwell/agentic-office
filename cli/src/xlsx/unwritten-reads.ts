// The formulas a save wrote that read a cell a line of the same save was to write and did not: each reads the cell as
// the save left it, so it shows a value from before the line, or an error, until the line is written. The receipt names
// them under the line, as the error they show alone would not say which line to fix.
import { graphOf } from "@agentic-office/service/core/calc";
import { shownText } from "@agentic-office/service/core/regions";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { mapped, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import type { Sent } from "./send.ts";

/** Readers named one by one; past this many the rest are counted. */
const NAMED = 3;

/** An edit's cells as the saved file numbers them, the sheet's inserts and deletes applied; null where one deleted them. */
function placed(range: string, sheet: string, written: readonly SheetEdit[]): Area | null {
  const p = parseA1(range);
  if (!p.ok) return null;
  const moves = written.filter(
    (x) => (x.kind === "insert" || x.kind === "delete") && x.sheet === sheet,
  );
  const r = p.range;
  const [top, bottom] = [mapped(r.top, "rows", moves), mapped(r.bottom, "rows", moves)];
  const [left, right] = [mapped(r.left, "cols", moves), mapped(r.right, "cols", moves)];
  return top === null || bottom === null || left === null || right === null
    ? null
    : { top, bottom, left, right };
}

/** The cells a written edit put a formula in, by sheet, as the saved file numbers them. */
function formulasWritten(written: readonly SheetEdit[]): Map<string, Area[]> {
  const out = new Map<string, Area[]>();
  for (const e of written) {
    const range =
      e.kind === "fill"
        ? e.range
        : e.kind === "set" && e.under === undefined && typeof e.value === "string" && e.value.startsWith("=")
          ? e.at
          : null;
    if (range === null || !("sheet" in e)) continue;
    const area = placed(range, e.sheet, written);
    if (area !== null) out.set(e.sheet, [...(out.get(e.sheet) ?? []), area]);
  }
  return out;
}

const inside = (row: number, col: number, a: Area): boolean =>
  row >= a.top && row <= a.bottom && col >= a.left && col <= a.right;

/** One line for each refused line whose cell a formula the save wrote reads. */
export function unwrittenReads(sent: Sent, after: WorkbookModel): string[] {
  const refused = sent.refused.flatMap((r) => (r.edit.kind === "set" && r.edit.under === undefined ? [r.edit] : []));
  if (refused.length === 0) return [];
  const written = [...new Set(sent.applied.flatMap((a) => a.edits))];
  const formulas = formulasWritten(written);
  if (formulas.size === 0) return [];
  const graph = graphOf(after);
  return refused.flatMap((e) => {
    const sheet = after.sheets.find((s) => s.name === e.sheet);
    const area = placed(e.at, e.sheet, written);
    const mine = formulas.get(e.sheet) ?? [];
    if (sheet === undefined || area === null) return [];
    const readers = graph
      .dependents({ sheet: sheet.key, ...area })
      .filter((at) => at.sheet === sheet.key && mine.some((a) => inside(at.row, at.col, a)));
    const first = readers[0];
    if (first === undefined) return [];
    const named = readers.slice(0, NAMED).map((at) => {
      const c = sheet.cells.get(at.row, at.col);
      const shown = c === undefined ? "" : shownText(c, after).shown;
      const at1 = formatA1({ top: at.row, left: at.col, bottom: at.row, right: at.col }, null);
      return `${at1} =${c?.formula?.stored ?? ""}${shown === "" ? "" : ` (${shown} now)`}`;
    });
    const more = readers.length > NAMED ? ` and ${readers.length - NAMED} more` : "";
    const cell = formatA1(area, null);
    const lines = e.from.lines.length === 1 ? `line ${e.from.lines[0]}` : "its line";
    return [
      `${named.join(", ")}${more}, written by this save, ${readers.length === 1 ? "reads" : "read"} ${cell} as it was before the save, since ${e.from.file} ${lines} was not written`,
    ];
  });
}

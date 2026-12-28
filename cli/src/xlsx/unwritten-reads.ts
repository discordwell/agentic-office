// The formulas a save wrote that read a cell a line of the same save was to write and did not: each reads the cell as
// the save left it, so it shows a value from before the line, or an error, until the line is written. The receipt names
// them under the line, as the error they show alone would not say which line to fix; where formulas alike read many such
// cells, a total beside each row, they and the cells are named once, by their ranges.
import { graphOf } from "@agentic-office/service/core/calc";
import { shownText } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { mapped, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { formatA1, parseA1, type Area, type CellAt } from "@agentic-office/types";
import { rangesSaid, spans } from "./refused-once.ts";
import type { Sent } from "@agentic-office/service/folder/xlsx";

/** Readers named one by one, or formulas alike; past this many the rest are counted. */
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

/** A cell whose line was not written, and the formulas of this save that read it. */
interface Unwritten {
  readonly from: SheetEdit["from"];
  readonly sheet: SheetModel;
  readonly area: Area;
  readonly readers: readonly CellAt[];
}

/** "=SUM(B2:G2) (0 now)": the formula of the cells, all alike, as the first has it, with the value they show alike. */
function formulaOf(cells: readonly CellAt[], sheet: SheetModel, after: WorkbookModel): string {
  const shows = cells.map((at) => {
    const c = sheet.cells.get(at.row, at.col);
    return c === undefined ? "" : shownText(c, after).shown;
  });
  const [first] = cells;
  const stored = first === undefined ? undefined : sheet.cells.get(first.row, first.col)?.formula?.stored;
  const [shown = ""] = shows;
  return `=${stored ?? ""}${cells.length > 1 ? " and so on" : ""}${shown === "" || new Set(shows).size > 1 ? "" : ` (${shown} now)`}`;
}

const formAt = (at: CellAt, sheet: SheetModel): string =>
  sheet.cells.get(at.row, at.col)?.formula?.relative ?? "";

/** The line on cells the same formulas read. */
function readsLine(alike: readonly Unwritten[], after: WorkbookModel): string {
  const [first] = alike;
  if (first === undefined) return "";
  const { sheet, from } = first;
  const readers = [...new Map(alike.flatMap((u) => u.readers).map((at) => [`${at.row}:${at.col}`, at])).values()];
  // One cell not written: its readers by their own values. More of them: the formulas alike together.
  const groups =
    alike.length === 1
      ? readers.map((at) => [at])
      : [...Map.groupBy(readers, (at) => formAt(at, sheet)).values()];
  const named = groups.slice(0, NAMED).map((g) => `${rangesSaid(g)} ${formulaOf(g, sheet, after)}`);
  const more = groups.length > NAMED ? ` and ${groups.length - NAMED} more` : "";
  const cells = alike.map((u) => ({ sheet: sheet.key, row: u.area.top, col: u.area.left }));
  const lines = alike.flatMap((u) => u.from.lines);
  const was = `${rangesSaid(cells)} as ${cells.length === 1 ? "it was" : "they were"} before the save`;
  const since =
    alike.length === 1 && lines.length > 1
      ? "its line was"
      : `${lines.length === 1 ? "line" : "lines"} ${spans(lines)} ${lines.length === 1 ? "was" : "were"}`;
  return `${named.join(", ")}${more}, written by this save, ${readers.length === 1 ? "reads" : "read"} ${was}, since ${from.file} ${since} not written`;
}

/** One line for the refused cells the same formulas of this save read, or formulas alike. */
export function unwrittenReads(sent: Sent, after: WorkbookModel): string[] {
  const refused = sent.refused.flatMap((r) => (r.edit.kind === "set" && r.edit.under === undefined ? [r.edit] : []));
  if (refused.length === 0) return [];
  const written = [...new Set(sent.applied.flatMap((a) => a.edits))];
  const formulas = formulasWritten(written);
  if (formulas.size === 0) return [];
  const graph = graphOf(after);
  const read = refused.flatMap((e): Unwritten[] => {
    const sheet = after.sheets.find((s) => s.name === e.sheet);
    const area = placed(e.at, e.sheet, written);
    const mine = formulas.get(e.sheet) ?? [];
    if (sheet === undefined || area === null) return [];
    const readers = graph
      .dependents({ sheet: sheet.key, ...area })
      .filter((at) => at.sheet === sheet.key && mine.some((a) => inside(at.row, at.col, a)));
    return readers.length === 0 ? [] : [{ from: e.from, sheet, area, readers }];
  });
  const alike = Map.groupBy(read, (u) =>
    [u.from.file, ...new Set(u.readers.map((at) => formAt(at, u.sheet)).toSorted())].join("\n"),
  );
  return [...alike.values()].map((g) => readsLine(g, after));
}

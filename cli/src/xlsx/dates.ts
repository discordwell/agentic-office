// The words a workbook save wrote, by place, and the texts the workbook held before it, for the receipt's line of
// dates no source gives (dates-said.ts): a typed cell's text or date and a note's text; a formula's value is the
// workbook's own working, not words the save gave.
import { shownText } from "@agentic-office/service/core/regions";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { cellText, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { ValueInput } from "@agentic-office/types";
import { unsourcedDates } from "../dates-said.ts";

const wordsOf = (v: ValueInput): string =>
  typeof v === "string"
    ? v
    : v !== null && typeof v === "object"
      ? "text" in v
        ? v.text
        : "date" in v
          ? v.date
          : ""
      : "";

/** Each place's words the save wrote: a cell it set, a row it inserted, a note it added or changed. */
export function writtenWords(edits: readonly SheetEdit[]): { at: string; text: string }[] {
  return edits.flatMap((e) => {
    if (e.kind === "set") return [{ at: `${e.sheet}!${e.at}`, text: wordsOf(e.value) }];
    if (e.kind === "note" && e.text !== null)
      return [{ at: `the note on ${e.sheet}!${e.at}`, text: e.text }];
    if (e.kind === "insert" && e.values !== null)
      return e.values.map((row) => ({
        at: `${e.sheet}, a row inserted after row ${e.after}`,
        text: Object.values(row).map(wordsOf).join(" "),
      }));
    return [];
  });
}

/** Every text the workbook holds: its sheets' names, each cell as the folder and as Excel show it, and its notes. */
export function bookTexts(model: WorkbookModel): string[] {
  return model.sheets.flatMap((s) => [
    s.name,
    ...s.cells
      .rowNumbers()
      .flatMap((r) => s.cells.row(r))
      .flatMap((c) => [cellText(c, model), shownText(c, model).shown]),
    ...s.notes.map((n) => n.text),
  ]);
}

/** Cells down one column of one sheet that a run of dates takes before it is said on one line. */
const RUN = 3;

/** A cell's place as the receipt names it, `Sheet!A5`: its sheet, column and row. */
const PLACE = /^(.+)!([A-Z]{1,3})(\d+)$/u;

/**
 * The receipt's lines for the dates a save wrote that the workbook gave nowhere (dates-said.ts), a cell a line: a run
 * of cells one under another, each giving one such date, is one line with its count and its first and last date, as a
 * column of new rows' dates comes from one request.
 */
export function unsourcedLines(edits: readonly SheetEdit[], before: WorkbookModel): string[] {
  const words = writtenWords(edits);
  const lines = unsourcedDates(words, bookTexts(before));
  const own = (at: string): string[] => lines.filter((l) => l.startsWith(`${at}: "`));
  const cells = words.flatMap((w) => {
    const p = PLACE.exec(w.at);
    const mine = own(w.at);
    return p === null || mine.length !== 1
      ? []
      : [{ at: w.at, sheet: p[1] ?? "", col: p[2] ?? "", row: Number(p[3]), line: mine[0] ?? "" }];
  });
  const runs: (typeof cells)[] = [];
  for (const c of cells.toSorted(
    (a, b) => a.sheet.localeCompare(b.sheet) || a.col.localeCompare(b.col) || a.row - b.row,
  )) {
    const last = runs.at(-1)?.at(-1);
    if (last?.sheet === c.sheet && last.col === c.col && last.row + 1 === c.row) runs.at(-1)?.push(c);
    else runs.push([c]);
  }
  const said = new Map<string, string>();
  for (const run of runs.filter((r) => r.length >= RUN)) {
    const [first, last] = [run[0], run.at(-1)];
    if (first === undefined || last === undefined) continue;
    const date = (c: typeof first): string => c.line.slice(c.at.length + 2);
    const text = `${first.at}:${last.col}${last.row}: ${run.length} dates, ${date(first)} to ${date(last)}`;
    run.forEach((c, k) => said.set(c.line, k === 0 ? text : ""));
  }
  return lines.flatMap((l) => {
    const s = said.get(l);
    return s === undefined ? [l] : s === "" ? [] : [s];
  });
}

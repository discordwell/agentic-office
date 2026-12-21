// The words a workbook save wrote, by place, and the texts the workbook held before it, for the receipt's line of
// dates no source gives (dates-said.ts): a typed cell's text or date and a note's text; a formula's value is the
// workbook's own working, not words the save gave. A place is named as the saved file names its sheet, and a run of
// cells is called dates only where the file stores them as dates.
import { shownText, valueOf } from "@agentic-office/service/core/regions";
import { formatKind, type WorkbookModel } from "@agentic-office/service/core/sml";
import { cellText, nowNamed, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { parseA1, type ValueInput } from "@agentic-office/types";
import { dateLines, unsourcedDates, type Placed } from "../dates-said.ts";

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

/**
 * Each place's words the save wrote: a cell it set, a row it inserted, a note it added or changed; its sheet by the
 * name `named` gives it.
 */
export function writtenWords(
  edits: readonly SheetEdit[],
  named: (sheet: string) => string = (s) => s,
): { at: string; text: string }[] {
  return edits.flatMap((e) => {
    if (e.kind === "set") return [{ at: `${named(e.sheet)}!${e.at}`, text: wordsOf(e.value) }];
    if (e.kind === "note" && e.text !== null)
      return [{ at: `the note on ${named(e.sheet)}!${e.at}`, text: e.text }];
    if (e.kind === "insert" && e.values !== null)
      return e.values.map((row) => ({
        at: `${named(e.sheet)}, a row inserted after row ${e.after}`,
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

/** Whether the saved book stores the cell as a date: a number under a date or time format. */
function storedDate(after: WorkbookModel, sheet: string, at: string): boolean {
  const p = parseA1(at);
  const s = after.sheets.find((x) => x.name === sheet);
  const c = p.ok ? s?.cells.get(p.range.top, p.range.left) : undefined;
  const kind = c === undefined ? null : formatKind(after.styles.xf(c.xf)?.code ?? "General");
  return c !== undefined && valueOf(c)?.kind === "number" && (kind === "date" || kind === "time");
}

/** "3 dates", or how many of the run's cells the file stores as text, which read as dates but are none. */
function runKind(n: number, texts: number): string {
  if (texts === 0) return `${n} dates`;
  return texts === n
    ? `${n} cells of text, not dates`
    : `${n} cells, ${texts} of them text, not dates`;
}

/**
 * The receipt's lines for the dates a save wrote that the workbook gave nowhere (dates-said.ts), a date a line: a run
 * of cells one under another, each giving one such date, is one line with its count and its first and last date, as a
 * column of new rows' dates comes from one request.
 */
export function unsourcedLines(
  edits: readonly SheetEdit[],
  before: WorkbookModel,
  after: WorkbookModel,
): string[] {
  const words = writtenWords(edits, nowNamed(before, after));
  const found = unsourcedDates(words, bookTexts(before));
  const byPlace = Map.groupBy(found, (f) => f.at);
  const cells = words.flatMap((w) => {
    const p = PLACE.exec(w.at);
    const [date, ...others] = byPlace.get(w.at) ?? [];
    return p === null || date === undefined || others.length > 0
      ? []
      : [{ date, sheet: p[1] ?? "", col: p[2] ?? "", row: Number(p[3]) }];
  });
  const runs: (typeof cells)[] = [];
  for (const c of cells.toSorted(
    (a, b) => a.sheet.localeCompare(b.sheet) || a.col.localeCompare(b.col) || a.row - b.row,
  )) {
    const last = runs.at(-1)?.at(-1);
    if (last?.sheet === c.sheet && last.col === c.col && last.row + 1 === c.row) runs.at(-1)?.push(c);
    else runs.push([c]);
  }
  const said = new Map<Placed, string>();
  for (const run of runs.filter((r) => r.length >= RUN)) {
    const [first, last] = [run[0], run.at(-1)];
    if (first === undefined || last === undefined) continue;
    const texts = run.filter((c) => !storedDate(after, c.sheet, `${c.col}${c.row}`)).length;
    const dates = run.every((c) => c.date.text === first.date.text)
      ? `each "${first.date.text}"`
      : `"${first.date.text}" to "${last.date.text}"`;
    const text = `${first.date.at}:${last.col}${last.row}: ${runKind(run.length, texts)}, ${dates}`;
    run.forEach((c, k) => said.set(c.date, k === 0 ? text : ""));
  }
  return dateLines(found.map((f) => said.get(f) ?? f).filter((f) => f !== ""));
}

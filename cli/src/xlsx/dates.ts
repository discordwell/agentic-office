// The words a workbook save wrote, by place, and the texts the workbook held before it, for the receipt's line of
// dates no source gives (dates-said.ts): a typed cell's text or date and a note's text; a formula's value is the
// workbook's own working, not words the save gave. A place is named as the saved file names its sheet, and a run of
// cells is called dates only where the file stores them as dates.
import { shownText, valueOf } from "@agentic-office/service/core/regions";
import { formatKind, type WorkbookModel } from "@agentic-office/service/core/sml";
import { blockOf, blocksOf, cellText, nowNamed, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { parseA1, type ValueInput } from "@agentic-office/types";
import { dateLines, dateTexts, timeOf, unsourcedDates, type Placed } from "../dates-said.ts";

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
    if (e.kind === "note" && e.link !== true && e.text !== null)
      return [{ at: `the note on ${named(e.sheet)}!${e.at}`, text: e.text }];
    if (e.kind === "insert" && e.values !== null)
      return e.values.map((row) => ({
        at: `${named(e.sheet)}, a row inserted after row ${e.after}`,
        text: Object.values(row).map(wordsOf).join(" "),
      }));
    return [];
  });
}

/**
 * Every text the workbook holds: its sheets' names, each cell as the folder and as Excel show it, and its notes; read
 * as they are asked for, since a save that writes no date asks for none.
 */
export function* bookTexts(model: WorkbookModel): Generator<string> {
  for (const s of model.sheets) {
    yield s.name;
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) {
        yield cellText(c, model);
        yield shownText(c, model).shown;
      }
    for (const n of s.notes) yield n.text;
  }
}

/** What the saved workbook's formulas work out, as it shows them. */
function* workedOut(model: WorkbookModel): Generator<string> {
  for (const s of model.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) if (c.formula !== null) yield shownText(c, model).shown;
}

/** Whether words are a date and nothing else: typed as one, a cell gives it to the formulas that read it. */
const isDate = (text: string): boolean => dateTexts([text])[0] === text.trim();

/** Dates down one column, or of rows put in together, that take one line. */
const RUN = 3;

/** A cell's place as the receipt names it, `Sheet!A5`: its sheet, column and row. */
const PLACE = /^(.+)!([A-Z]{1,3})(\d+)$/u;

/** The place writtenWords gives a row put in. */
const ROW_IN = /, a row inserted after row (\d+)$/u;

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
 * "each "9 June 2031"", or how many of them differ where some are the same, and the earliest and the latest; the first
 * and the last as written where one has no year or reads two ways.
 */
function spanText(dates: readonly string[]): string {
  const [first, ...more] = dates;
  if (more.every((d) => d === first)) return `each "${first ?? ""}"`;
  const by = dates.map((d) => ({ d, time: timeOf(d) }));
  const sorted = by.every((x) => x.time !== null) ? by.toSorted((a, b) => (a.time ?? 0) - (b.time ?? 0)) : by;
  const different = new Set(dates).size;
  const some = different === dates.length ? "" : `${different} different, `;
  return `${some}"${sorted[0]?.d ?? ""}" to "${sorted.at(-1)?.d ?? ""}"`;
}

/** Whether two rows of a sheet of the saved book are of one block, whatever is between them. */
function oneBlock(after: WorkbookModel): (sheet: string, a: number, b: number) => boolean {
  const known = new Map<string, ReturnType<typeof blocksOf>>();
  return (sheet, a, b) => {
    const s = after.sheets.find((x) => x.name === sheet);
    if (s === undefined) return false;
    const blocks = known.get(sheet) ?? blocksOf(s, after);
    known.set(sheet, blocks);
    const block = blockOf(blocks, a);
    return block !== undefined && block === blockOf(blocks, b);
  };
}

/** The dates of rows put in together, three or more: "Visits, rows inserted after row 3: 3 dates, …". */
function insertedRuns(found: readonly Placed[]): { readonly of: readonly Placed[]; readonly text: string }[] {
  const rows = found.filter((f) => ROW_IN.test(f.at));
  return [...Map.groupBy(rows, (f) => f.at)].flatMap(([at, of]) =>
    of.length < RUN
      ? []
      : [{ of, text: `${at.replace(ROW_IN, ", rows inserted after row $1")}: ${of.length} dates, ${spanText(of.map((f) => f.text))}` }],
  );
}

/**
 * The receipt's lines for the dates a save wrote that the workbook gave nowhere (dates-said.ts), a date a line: three
 * cells or more down one column, one under another or, stored as dates, in one block, each giving one such date, are
 * one line with their count and the earliest and latest date, as a column of new rows' dates comes from one request; so
 * are those of rows put in together. A date in a sentence that a formula of the saved workbook works out is given
 * there. `beside`: those of them no other file at hand gives.
 */
export function unsourcedLines(
  edits: readonly SheetEdit[],
  before: WorkbookModel,
  after: WorkbookModel,
  beside: (found: readonly Placed[]) => readonly Placed[] = (found) => found,
): string[] {
  const words = writtenWords(edits, nowNamed(before, after));
  const nowhere = unsourcedDates(words, bookTexts(before));
  const sentences = new Set(words.filter((w) => !isDate(w.text) && !ROW_IN.test(w.at)).map((w) => w.at));
  const inThem = unsourcedDates(nowhere.filter((f) => sentences.has(f.at)), workedOut(after));
  const left = new Set(inThem.map((f) => `${f.at}: ${f.text}`));
  const found = beside(nowhere.filter((f) => !sentences.has(f.at) || left.has(`${f.at}: ${f.text}`)));
  const byPlace = Map.groupBy(found, (f) => f.at);
  const cells = words.flatMap((w) => {
    const p = PLACE.exec(w.at);
    const [date, ...others] = byPlace.get(w.at) ?? [];
    return p === null || date === undefined || others.length > 0
      ? []
      : [{ date, sheet: p[1] ?? "", col: p[2] ?? "", row: Number(p[3]) }];
  });
  const runs: (typeof cells)[] = [];
  const together = oneBlock(after);
  const stored = (c: (typeof cells)[number]): boolean => storedDate(after, c.sheet, `${c.col}${c.row}`);
  for (const c of cells.toSorted(
    (a, b) => a.sheet.localeCompare(b.sheet) || a.col.localeCompare(b.col) || a.row - b.row,
  )) {
    const last = runs.at(-1)?.at(-1);
    const under = last?.sheet === c.sheet && last.col === c.col;
    const near = under && (last.row + 1 === c.row || (stored(last) && stored(c) && together(c.sheet, last.row, c.row)));
    if (near) runs.at(-1)?.push(c);
    else runs.push([c]);
  }
  const said = new Map<Placed, string>();
  for (const run of runs.filter((r) => r.length >= RUN)) {
    const [first, last] = [run[0], run.at(-1)];
    if (first === undefined || last === undefined) continue;
    const texts = run.filter((c) => !stored(c)).length;
    const dates = spanText(run.map((c) => c.date.text));
    const text = `${first.date.at}:${last.col}${last.row}: ${runKind(run.length, texts)}, ${dates}`;
    run.forEach((c, k) => said.set(c.date, k === 0 ? text : ""));
  }
  for (const { of, text } of insertedRuns(found)) of.forEach((f, k) => said.set(f, k === 0 ? text : ""));
  return dateLines(found.map((f) => said.get(f) ?? f).filter((f) => f !== ""));
}

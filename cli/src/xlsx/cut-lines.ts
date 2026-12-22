// The lines of a workbook's folder a save's time ran out before (within.ts), and what becomes of each. The folder is
// laid out anew from the file the save wrote in part: a line that names its own cell, range, row, note, look or chart
// goes back in it as written (kept.ts), and a save again writes it. Any other line, as an insert, a line that counts on
// one or a `+ |` row, has no place in the new folder, so the receipt quotes it whole and says to write it again; a line
// the agent took out shows again there, and the receipt says to take it out again: no line is left out without a word.
import {
  goesLate,
  newLine,
  parseSheet,
  type Problem,
  type SheetEdit,
} from "@agentic-office/service/ao/xlsx";
import { parseA1 } from "@agentic-office/types";
import { sheetPath } from "./layout.ts";
import { placeNow, type Folders } from "./lines-now.ts";

/** The edits a save's time ran out before, and the seconds it had. */
export interface Cut {
  readonly edits: readonly SheetEdit[];
  readonly seconds: number;
}
export const NONE_CUT: Cut = { edits: [], seconds: 0 };

/**
 * The edits no call sent in time: `late`, those of the calls the limit cut, and of all the save's `edits` those that
 * wait for an insert among them, the cells and notes of its new lines and the formulas, looks and rules of its sheet
 * that name lines as the insert leaves them.
 */
export function cutEdits(late: readonly SheetEdit[], edits: readonly SheetEdit[]): SheetEdit[] {
  const inserts = late.filter((e) => e.kind === "insert");
  const waits = (e: SheetEdit): boolean =>
    goesLate(e) &&
    inserts.some(
      (i) =>
        "sheet" in e &&
        i.sheet === e.sheet &&
        (!newLine(e) ||
          e.under === undefined ||
          (i.axis === e.under.axis && i.after === e.under.after) ||
          (i.axis === "rows" && i.after === e.under.row)),
    );
  return [...late, ...edits.filter(waits)];
}

/** Whether a sheet's file laid out anew takes the edit's line back in the place of its cell, range or note. */
const addressed = (e: SheetEdit): boolean =>
  (e.kind === "set" || e.kind === "fill" || e.kind === "note") && !newLine(e);

/** Whether the agent took the line out of its file, where the folder laid out anew shows it again. */
const takenOut = (e: SheetEdit): boolean =>
  e.from.gone === true || (!addressed(e) && e.from.after === "");

/** A line of a file whose edit was cut. */
interface CutLine {
  readonly edit: SheetEdit;
  readonly file: string;
  /** Its number in the file, or in the layout where the agent took it out; null for a sheet moved, which no line says. */
  readonly line: number | null;
}

/** Each line of `cut` once, file by file in the order of its lines. */
function byLine(cut: readonly SheetEdit[]): CutLine[] {
  const files = new Map<string, Map<string, CutLine>>();
  for (const edit of cut) {
    const { file, lines, gone } = edit.from;
    const of = files.get(file) ?? new Map<string, CutLine>();
    files.set(file, of);
    for (const line of lines.length === 0 ? [null] : lines)
      of.set(`${line} ${gone}`, { edit, file, line });
  }
  return [...files.values()].flatMap((of) =>
    [...of.values()].toSorted((a, b) => (a.line ?? 0) - (b.line ?? 0)),
  );
}

/** Whether the line's own numbers name the edit's cell: not where the file counts the rows an insert of it adds. */
function namesCell(e: SheetEdit, text: string): boolean {
  const at = parseA1(e.kind === "set" || e.kind === "note" ? e.at : e.kind === "fill" ? e.range : "");
  const line = parseSheet(text)[0];
  if (!at.ok || line === undefined) return false;
  const { top, left } = at.range;
  if (line.kind === "row") return line.row === top;
  if (line.kind === "cell" || line.kind === "note") return line.row === top && line.col === left;
  return line.kind === "range" && line.area.top <= top && line.area.left <= left;
}

/**
 * The lines a new layout is to take back as written, as keptLines reads them. A line it cannot take back in its place,
 * or that means another there without the insert it counts on, goes with no number: it says that its file was not
 * written whole.
 */
export const cutKept = (cut: readonly SheetEdit[], folders: Pick<Folders, "wrote">): Problem[] =>
  byLine(cut).map(({ edit, file, line }) => ({
    file,
    line:
      edit.kind === "insert" ||
      goesLate(edit) ||
      edit.from.gone === true ||
      (addressed(edit) && !namesCell(edit, lineOf(folders, file, line)))
        ? null
        : line,
    text: "",
    why: "",
  }));

/** The text of a line of a file as the agent wrote it. */
const lineOf = (f: Pick<Folders, "wrote">, file: string, line: number | null): string =>
  (line === null ? undefined : f.wrote.get(file)?.split("\n")[line - 1]) ?? "";

/** Where a line that is to be written again goes, for one whose place or whose insert says what it does. */
function placeOf({ edit, file, line }: CutLine, folders: Folders): string {
  if (folders.now(file) === undefined) return " in its sheet's new file";
  if (newLine(edit) && edit.under !== undefined) return ", right under its insert line";
  if (goesLate(edit)) return ", with the insert line";
  const text = lineOf(folders, file, line);
  if (addressed(edit) && !namesCell(edit, text)) return " in the numbers the folder shows";
  if (!text.startsWith("+") || line === null) return "";
  const lines = folders.wrote.get(file)?.split("\n").slice(0, line - 1) ?? [];
  const above = lines.findLast((l) => /^\d+ ?\|/u.test(l));
  return above === undefined ? "" : `, below the line of row ${Number.parseInt(above, 10)}`;
}

/**
 * What became of a cut line in the folder as the save leaves it: how the receipt quotes it, and what to do; `named`: a
 * sheet's name as the save left it.
 */
function become(
  l: CutLine,
  folders: Folders,
  named: (sheet: string) => string,
): Omit<Problem, "file" | "line"> {
  const { edit, file, line } = l;
  const untouched = folders.now(file) === (folders.wrote.get(file) ?? "");
  // Sheets move in a save's first call: where that was cut, the save wrote nothing and book.md stays.
  if (line === null || takenOut(edit)) {
    const why =
      line === null || untouched
        ? "the file stays as you wrote it, and a save again writes it"
        : "the folder shows it again, so take it out again, and save";
    return { text: line === null ? edit.from.after : edit.from.before, why };
  }
  const text = lineOf(folders, file, line);
  // The file of a sheet the save renamed holds the sheet's lines under its new name.
  const at = "sheet" in edit && folders.now(file) === undefined ? sheetPath(named(edit.sheet)) : file;
  const place = file.startsWith("sheets/")
    ? { said: text.trimEnd(), held: addressed(edit) && namesCell(edit, text) && folders.kept.has(at) }
    : placeNow(folders, file, line, "sheet" in edit ? named(edit.sheet) : null);
  if (untouched || (place.held && !goesLate(edit)))
    return {
      text: text.trim(),
      why: `the line stays in the folder${at === file ? "" : `, in ${at}`}, and a save again writes it`,
    };
  const why = `the folder laid out anew does not hold it, so write it again${placeOf(l, folders)}, and save`;
  return { text: place.said, why, whole: true };
}

/** The lines the save's time ran out before, for its receipt; `folders`: the folder as the save leaves it. */
export function cutLines(
  cut: Cut,
  folders: Folders,
  named: (sheet: string) => string,
): Problem[] {
  const ran = `not written, since ao answers within ${cut.seconds} s and its time ran out first`;
  return byLine(cut.edits).map((l) => {
    const { why, ...quoted } = become(l, folders, named);
    return { file: l.file, line: l.line, ...quoted, why: `${ran}: ${why}` };
  });
}

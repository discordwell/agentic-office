// Columns with two entries in a sheet's list of widths. Excel stores neighbours of one width as a run, B to D in one entry;
// openpyxl keeps a run under its first column alone, and a script that names another column of it, be it to read its
// width, writes that one a second time. Excel repairs such a sheet as it opens the file, or opens nothing of it. Of some
// 9,000 workbooks only such scripts' had it, and none that Excel or LibreOffice had saved.
import type { OpenDocument } from "@agentic-office/contracts";
import { columnLetters } from "@agentic-office/types";
import { attribute, partXml } from "../../core/index.ts";
import type { SheetModel } from "../../core/sml/index.ts";
import { kids, refused } from "./book-refused.ts";
import type { BookRead } from "./book-things.ts";
import { listed, some, type Finding } from "./things.ts";

export interface ColumnRun {
  readonly first: number;
  readonly last: number;
  /** As the file writes it; null for none. */
  readonly width: string | null;
}

/** A run in letters, "B:D". */
export const runName = (r: ColumnRun): string => (r.first === r.last ? columnLetters(r.first) : `${columnLetters(r.first)}:${columnLetters(r.last)}`);
/** How openpyxl ends a run before the column `next`. */
export const runEnded = (r: ColumnRun, next: number): string => `ws.column_dimensions["${columnLetters(r.first)}"].max = ${next - 1}`;

/** The entries of a sheet's list of columns, by their first column, the longer first. */
export function columnRuns(doc: OpenDocument, s: SheetModel): ColumnRun[] {
  const read = s.part === null || s.kind !== "worksheet" ? undefined : partXml(doc, s.part);
  if (read?.ok !== true) return [];
  const t = read.xml.tokens;
  return kids(t, t.root, "cols")
    .flatMap((c) => kids(t, c, "col"))
    .map((c) => ({ first: Number(attribute(t, c, "min")), last: Number(attribute(t, c, "max")), width: attribute(t, c, "width") ?? null }))
    .filter((r) => r.first >= 1 && r.last >= r.first)
    .toSorted((a, b) => a.first - b.first || b.last - a.last);
}

const between = (from: number, to: number): number[] => Array.from({ length: Math.max(0, to - from + 1) }, (_, i) => from + i);

/** The width of these columns of a run, neighbours together: "D:F 14". */
export function widthsAgain(run: ColumnRun, cols: readonly number[]): string[] {
  const parts: { first: number; last: number }[] = [];
  for (const c of cols) {
    const last = parts.at(-1);
    if (last !== undefined && last.last === c - 1) last.last = c;
    else parts.push({ first: c, last: c });
  }
  return run.width === null ? [] : parts.map((p) => `${runName({ ...p, width: null })} ${run.width ?? ""}`);
}

function twiceIn(doc: OpenDocument, s: SheetModel): Finding[] {
  const runs = columnRuns(doc, s);
  const met = runs.flatMap((run, k) => {
    const over = runs.slice(k + 1).filter((r) => r.first <= run.last);
    const [next] = over;
    return next === undefined ? [] : [{ run, over, next: next.first }];
  });
  if (met.length === 0) return [];
  const twice = [...new Set(met.flatMap(({ run, over }) => over.flatMap((r) => between(r.first, Math.min(r.last, run.last)))))].toSorted((a, b) => a - b).map((c) => columnLetters(c));
  const alone = met.flatMap(({ run, next }) => widthsAgain(run, between(next, run.last).filter((c) => !runs.some((r) => r !== run && r.first <= c && c <= r.last))));
  const one = twice.length === 1;
  const ends = met.filter(({ run, next }) => next > run.first).map(({ run, next }) => `\`${runEnded(run, next)}\``);
  return [
    refused(
      `columns twice ${s.name}`,
      `sheet "${s.name}"`,
      `its column${one ? " " : "s "}${some(twice)} ${one ? "stands" : "stand"} twice in the list of its widths, in the run${met.length === 1 ? "" : "s"} ${some(met.map(({ run }) => runName(run)))} and once more, as openpyxl writes a column that a script names inside a run`,
      `${ends.length === 0 ? "Take one entry of each out" : `End the run${met.length === 1 ? "" : "s"} before ${one ? "it" : "them"} (openpyxl: ${ends.join(", ")})`}${alone.length === 0 ? "" : `, and set the width of the others in the run again: ${listed(alone)}`}`,
    ),
  ];
}

export const columnsTwice = ({ doc, model }: BookRead): Finding[] => model.sheets.flatMap((s) => twiceIn(doc, s));

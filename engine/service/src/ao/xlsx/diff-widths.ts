// A sheet's `widths:` line read against the layout's: a width added or changed sets its columns, and a width taken
// off, or the whole line removed, puts each column no word of the line still names back at the sheet's default width,
// so the column has no width of its own again and the line, laid out anew, no longer names it.
import type { FormatTargetInput } from "@agentic-office/contracts";
import { columnLetters, columnNumber } from "@agentic-office/types";
import type { WorkbookModel } from "../../core/sml/index.ts";
import type { Problem, SheetEdit } from "./edits.ts";

const PATH = "format.md";

/** A widths line as read: its sheet, its line numbers and its words. */
export interface WidthsLine {
  readonly sheet: string;
  readonly line: number;
  readonly lines: readonly number[];
  readonly words: readonly string[];
}

const WORD = /^([A-Z]{1,3}(?::[A-Z]{1,3})?) (fit|\d+(?:\.\d+)?)$/iu;

function widthOf(word: string): { cols: string; width: number | "fit" } | null {
  const m = WORD.exec(word);
  if (m === null) return null;
  // A width target sets its range's columns. A number needs row 1 alone to name them, as a whole column counts every
  // row's cell against a call's limit; fit measures the cells, so it takes the whole columns.
  const [a = "A", z = a] = (m[1] ?? "").toUpperCase().split(":");
  const fit = m[2] === "fit";
  return { cols: fit ? `${a}:${z}` : `${a}1:${z}1`, width: fit ? "fit" : Number(m[2]) };
}

/** The columns a width word names, first to last; none for a word that is no width. */
function columnsOf(word: string): number[] {
  const m = WORD.exec(word);
  if (m === null) return [];
  const [a = "A", z = a] = (m[1] ?? "").toUpperCase().split(":");
  const [from, to] = [columnNumber(a), columnNumber(z)];
  return Array.from({ length: Math.max(0, to - from + 1) }, (_, k) => from + k);
}

/** Runs of consecutive columns, as "E" or "E:F". */
function runsOf(cols: readonly number[]): string[] {
  const runs: [number, number][] = [];
  for (const c of [...cols].sort((a, b) => a - b)) {
    const last = runs.at(-1);
    if (last !== undefined && last[1] + 1 === c) last[1] = c;
    else if (last?.[1] !== c) runs.push([c, c]);
  }
  return runs.map(([a, z]) =>
    a === z ? columnLetters(a) : `${columnLetters(a)}:${columnLetters(z)}`,
  );
}

export function widthEdits(
  r: WidthsLine,
  before: readonly string[],
  model: WorkbookModel,
  edits: SheetEdit[],
  problems: Problem[],
  gone = false,
): void {
  const was = new Set(before);
  const from = { file: PATH, lines: r.lines, before: before.join(" · ") };
  for (const w of r.words) {
    if (was.has(w)) continue;
    const width = widthOf(w);
    if (width === null) {
      problems.push({
        file: PATH,
        line: r.line,
        text: w,
        why: "a width is a column and a number of characters, `C 14`, `C:E 12` or `C fit`",
      });
      continue;
    }
    const target: FormatTargetInput = { range: width.cols, width: width.width };
    edits.push({ kind: "look", sheet: r.sheet, target, from: { ...from, after: w } });
  }
  const named = new Set(r.words.flatMap(columnsOf));
  const off = before.filter((w) => !r.words.includes(w)).flatMap(columnsOf);
  const plain = model.sheets.find((s) => s.name === r.sheet)?.defaultWidth;
  if (plain === undefined) return;
  const shown = Math.round(plain * 100) / 100;
  for (const run of runsOf(off.filter((c) => !named.has(c)))) {
    const [a = run, z = a] = run.split(":");
    edits.push({
      kind: "look",
      sheet: r.sheet,
      target: { range: `${a}1:${z}1`, width: plain },
      from: {
        ...from,
        after: `${run} back at ${shown}, the sheet's default width`,
        ...(gone ? { gone: true as const } : {}),
      },
    });
  }
}

// The heights of a sheet's rows in format.md: `heights: 1 30 · 5:8 22`, those someone set by hand, in points. A height
// added or changed sets its rows; one taken off, or `4 fit`, leaves the row as tall as its text, for Excel to fit.
import type { SheetModel } from "../../core/sml/index.ts";
import type { From, Problem, SheetEdit } from "./edits.ts";
import { linesIn, runsOf, spanName, spanOf, type Span } from "./line-spans.ts";

const PATH = "format.md";
/** Runs of rows whose heights a sheet's line names; past this many the rest are counted. */
const MOST = 12;
const WORD = /^(?:rows? )?(\d+(?:\s*(?:to|:|-|–)\s*\d+)?)(?: height)?:? (fit|\d+(?:\.\d+)?)(?: ?pt)?$/iu;
const FORM = "a height is a row and its points, from 1 to 409, `1 30` or `5:8 22`, or `4 fit`";

/** "1 30" and "5:8 22": the heights set by hand on a sheet, equal neighbours joined; `more`: the rows past those named. */
export function heightsOf(sheet: SheetModel): { readonly words: string[]; readonly more: number } {
  const runs: { first: number; last: number; size: number }[] = [];
  for (const row of [...sheet.heightsByHand].toSorted((a, b) => a - b)) {
    const size = Math.round((sheet.rows.get(row)?.size ?? 0) * 100) / 100;
    const last = runs.at(-1);
    if (size === 0) continue;
    if (last?.size === size && last.last === row - 1) last.last = row;
    else runs.push({ first: row, last: row, size });
  }
  const more = runs.slice(MOST).reduce((n, r) => n + r.last - r.first + 1, 0);
  return { words: runs.slice(0, MOST).map((r) => `${spanName("rows", r, ":")} ${r.size}`), more };
}

/** The edit that gives rows a height. */
export const heightEdit = (sheet: string, span: Span, height: number | "fit", from: Omit<From, "after">): SheetEdit => {
  const rows = `${span.first === span.last ? "row" : "rows"} ${spanName("rows", span)}`;
  const after = height === "fit" ? `${rows} as tall as ${span.first === span.last ? "its" : "their"} text` : `${rows} ${height} pt high`;
  return { kind: "lines", sheet, axis: "rows", spans: [span], set: { height }, from: { ...from, after } };
};

/** A height's word read; null where it is none. */
export function heightTyped(word: string): { readonly span: Span; readonly height: number | "fit" } | null {
  const m = WORD.exec(word);
  const span = m === null ? null : spanOf("rows", m[1] ?? "");
  const n = Number(m?.[2]);
  if (span === null) return null;
  if (/^fit$/iu.test(m?.[2] ?? "")) return { span, height: "fit" };
  return n >= 1 && n <= 409 ? { span, height: n } : null;
}

interface HeightsLine {
  readonly sheet: string;
  readonly line: number;
  readonly lines: readonly number[];
  readonly words: readonly string[];
}

/** A `heights:` line against the layout's words, `before`; `gone`: the line was taken out. */
export function heightEdits(r: HeightsLine, before: readonly string[], edits: SheetEdit[], problems: Problem[], gone = false): void {
  const from = { file: PATH, lines: r.lines, before: before.join(" · "), ...(gone ? { gone: true as const } : {}) };
  const read = r.words.map((w) => ({ w, typed: heightTyped(w) }));
  for (const { w, typed } of read) {
    if (before.includes(w)) continue;
    if (typed === null) problems.push({ file: PATH, line: r.line, text: w, why: FORM });
    else edits.push(heightEdit(r.sheet, typed.span, typed.height, from));
  }
  const spans = (words: readonly string[]): Span[] => words.flatMap((w) => heightTyped(w)?.span ?? []);
  const named = new Set(linesIn(spans(r.words)));
  const off = linesIn(spans(before.filter((w) => !r.words.includes(w)))).filter((n) => !named.has(n));
  for (const s of runsOf(off)) edits.push(heightEdit(r.sheet, s, "fit", from));
}

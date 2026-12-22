// Whole rows and columns by their numbers and letters, as a line of the folder names them: `5, 7 to 9`, `C, F:G`.
import { columnLetters, columnNumber, MAX_COLS, MAX_ROWS } from "@agentic-office/types";

export type Axis = "rows" | "cols";
export interface Span {
  readonly first: number;
  readonly last: number;
}

export const lineName = (axis: Axis, n: number): string => (axis === "rows" ? String(n) : columnLetters(n));
export const spanName = (axis: Axis, s: Span, to = " to "): string =>
  s.first === s.last ? lineName(axis, s.first) : `${lineName(axis, s.first)}${to}${lineName(axis, s.last)}`;

const SPAN: Readonly<Record<Axis, RegExp>> = {
  rows: /^(\d{1,7})(?:\s*(?:to|:|-|–)\s*(\d{1,7}))?$/iu,
  cols: /^([A-Z]{1,3})(?:\s*(?:to|:|-|–)\s*([A-Z]{1,3}))?$/iu,
};

/** One span's words read, the lower line first; null for words that are none of the axis. */
export function spanOf(axis: Axis, words: string): Span | null {
  const m = SPAN[axis].exec(words.trim());
  if (m === null) return null;
  const n = (s: string): number => (axis === "rows" ? Number(s) : columnNumber(s.toUpperCase()));
  const [a, z] = [n(m[1] ?? ""), n(m[2] ?? m[1] ?? "")].toSorted((x, y) => x - y);
  const most = axis === "rows" ? MAX_ROWS : MAX_COLS;
  return a === undefined || z === undefined || a < 1 || z > most ? null : { first: a, last: z };
}

/** The spans a list names, `5, 7 to 9 and 12`; null where a word of it is none, no span where the list is empty. */
export function spansOf(axis: Axis, words: string): Span[] | null {
  if (words.trim() === "") return [];
  const all = words.split(/\s*,\s*(?:and\s+)?|\s+and\s+/iu).map((w) => spanOf(axis, w.replace(/^(?:rows?|col(?:umn)?s?) /iu, "")));
  return all.every((s) => s !== null) ? all : null;
}

/** The lines of `spans`, each once, in order. */
export const linesIn = (spans: readonly Span[]): number[] =>
  [...new Set(spans.flatMap((s) => Array.from({ length: s.last - s.first + 1 }, (_, k) => s.first + k)))].toSorted((a, b) => a - b);

/** Lines in order as runs of neighbours. */
export function runsOf(lines: readonly number[]): Span[] {
  const out: { first: number; last: number }[] = [];
  for (const n of lines) {
    const run = out.at(-1);
    if (run?.last === n - 1) run.last = n;
    else out.push({ first: n, last: n });
  }
  return out;
}

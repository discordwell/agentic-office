// The line of column letters a grid is typed under, `  | A | B`, `| | A | B |` or `| # | A | B |`, with or without a
// Markdown rule below: it names the columns and holds no cells. It is one where its cells are column letters in order
// and the rows under it start with their sheet rows; over rows without a number, in a sheet that holds nothing, where
// the first of them is words, as a list's own heading is. Rows typed between bars, `| 2 | Oak | 40 |`, are put as the
// folder has them. Every other line keeps its number. A fence of Markdown's holds no cells either.
import { columnLetters, columnNumber } from "@agentic-office/types";
import { barParts, barsKept } from "./bars.ts";
import { blockOf } from "./blocks.ts";
import { headingArea, parseSheet } from "./parse.ts";
import type { SheetLayout } from "./sheet.ts";

export const RULE: RegExp = /^\s*\|?(?:\s*:?-{2,}:?\s*\|?)+\s*$/u;
const FENCE = /^\s*```[\w-]*\s*$/u;
/** What stands over the rows' own numbers. */
const CORNER = /^(?:#|rows?|no\.?)?$/iu;
const NUMBER = /^\d{1,7}$/u;

interface Letters {
  readonly first: number;
  readonly count: number;
  /** Whether a cell of its own stands over the rows' numbers. */
  readonly corner: boolean;
}

function lettersOf(line: string): Letters | null {
  const parts = barParts(line);
  if (parts === null || parts.length === 0) return null;
  const corner = CORNER.test(parts[0] ?? "") || /^\s+\|/u.test(line);
  const letters = CORNER.test(parts[0] ?? "") ? parts.slice(1) : parts;
  const first = /^[A-Z]{1,3}$/u.test(letters[0] ?? "") ? columnNumber(letters[0] ?? "") : 0;
  if (first === 0 || letters.some((l, k) => l !== columnLetters(first + k)) || (letters.length < 2 && !corner)) return null;
  return { first, count: letters.length, corner };
}

interface Row {
  readonly k: number;
  readonly parts: readonly string[];
  /** The folder's own form, `2 | Oak`, whose number is the sheet row. */
  readonly own: boolean;
}

/** The rows of bars from line `k` on, past a rule under the letters, to the first line that is none. */
function rowsFrom(lines: readonly string[], k: number): Row[] {
  const out: Row[] = [];
  for (; k < lines.length; k++) {
    const line = lines[k] ?? "";
    if (out.length === 0 && (line.trim() === "" || RULE.test(line))) continue;
    const parts = barParts(line);
    if (parts === null || RULE.test(line)) break;
    out.push({ k, parts, own: /^\d{1,7} ?\|/u.test(line) });
  }
  return out;
}

/** Whether the rows start with their sheet rows, which the letters stand beside. */
function numbered(rows: readonly Row[], { count, corner }: Letters): boolean {
  const n = rows.map(({ parts }) => (NUMBER.test(parts[0] ?? "") ? Number(parts[0]) : 0));
  if (rows.length === 0 || n.some((x, k) => x <= (n[k - 1] ?? 0)) || rows.some(({ parts }) => parts.length > count + 1)) return false;
  return corner || rows.every((r) => r.own) || rows.some(({ parts }) => parts.length === count + 1);
}

const words = (rows: readonly Row[], count: number): boolean => {
  const [head] = rows;
  return rows.length > 1 && head?.parts.length === count && head.parts.every((p) => /^\p{L}/u.test(p));
};

export interface Lettered {
  readonly lines: readonly string[];
  /** The lines of letters, from 1. */
  readonly read: readonly number[];
}

/** A sheet's file with such lines empty; `laid`: the lines of the folder's own, none of which is one. */
export function withoutLetters(typed: readonly string[], base: SheetLayout | undefined): Lettered {
  const laid = new Set((base?.text ?? "").split("\n"));
  const lines = typed.map((l) => (FENCE.test(l) && !laid.has(l) ? "" : l));
  const parsed = parseSheet(lines.join("\n"));
  const read: number[] = [];
  for (const [k, line] of lines.entries()) {
    const letters = laid.has(line) ? null : lettersOf(line);
    if (letters === null) continue;
    const rows = rowsFrom(lines, k + 1);
    const sheetRows = numbered(rows, letters);
    if (!sheetRows && (letters.corner || letters.first > 1 || (base?.entries.size ?? 0) > 0 || !words(rows, letters.count))) continue;
    for (let i = k; i < (rows[0]?.k ?? k); i++) lines[i] = "";
    read.push(k + 1);
    const heading = parsed.slice(0, k).flatMap((p) => headingArea(p) ?? []).at(-1);
    for (const { k: at, parts, own } of sheetRows ? rows : []) {
      const [n = "", ...cells] = parts;
      const left = blockOf(base?.blocks ?? [], Number(n))?.left ?? heading?.left ?? 1;
      if ((own && left === letters.first) || laid.has(lines[at] ?? "")) continue;
      const text = cells.map(barsKept).join(" | ");
      lines[at] = (left === letters.first ? `${n} | ${text}` : `${columnLetters(letters.first)}${n}: ${text}`).trimEnd();
    }
  }
  return { lines, read };
}

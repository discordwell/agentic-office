// A batch's line items as changes, in the order phase 4 applies them: each delete span and each insert, checked for
// overlap first, then on each sheet in descending order of base position, a delete before an insert at one position,
// so each one's base position is still exact when it runs. Rows and columns do not move each other's lines, so the
// two axes keep this order together.
import type { RefusalReason } from "@agentic-office/contracts";
import {
  columnLetters,
  type CellAt,
  type DeleteLines,
  type InsertLines,
  type OpId,
  type SheetKey,
} from "@agentic-office/types";
import { invalid } from "./guards.ts";
import { shiftCell, shiftLine, type Change } from "./span.ts";
import type { HolderChange } from "./types.ts";

export type LineOp = InsertLines | DeleteLines;

export interface Planned {
  readonly change: HolderChange;
  readonly insert: InsertLines | null;
  /** A delete span's labels. */
  readonly expect: readonly string[] | null;
}

const axisOf = (op: LineOp): "row" | "col" => (op.axis === "rows" ? "row" : "col");

function changesOf(ops: readonly LineOp[], firstOp: OpId): Planned[] {
  const out: Planned[] = [];
  for (const [index, op] of ops.entries()) {
    const id = (firstOp + index) as OpId;
    const base = { sheet: op.sheet, axis: axisOf(op), op: id, index, grow: null };
    if (op.op === "insert") {
      const header = op.header === undefined ? {} : { header: op.header };
      out.push({
        change: { ...base, at: op.before, delta: op.count, ...header },
        insert: op,
        expect: null,
      });
    } else
      for (const s of op.spans)
        out.push({
          change: { ...base, at: s.first, delta: -(s.last - s.first + 1), ...(op.breaks === undefined ? {} : { breaks: op.breaks, keepsSpans: true as const }) },
          insert: null,
          expect: s.expect,
        });
  }
  return out;
}

const key = (sheet: SheetKey, axis: string): string => `${String(sheet)}:${axis}`;

/** Two deletes that overlap, two inserts at one line, or an insert inside a deleted span. */
function overlap(planned: readonly Planned[]): RefusalReason | null {
  const by = new Map<string, Planned[]>();
  for (const p of planned) {
    const k = key(p.change.sheet, p.change.axis);
    by.set(k, [...(by.get(k) ?? []), p]);
  }
  for (const list of by.values())
    for (const [i, a] of list.entries())
      for (const b of list.slice(i + 1)) {
        const c = clash(a.change, b.change);
        if (c !== null) return invalid(`ops[${b.change.index}]`, c.problem, c.expected);
      }
  return null;
}

/** A row or column by its number, "row 4", "column D", or a span of them, "rows 3 to 4", "columns C to D". */
const named = (c: HolderChange, n: number, m: number | null = null): string => {
  const at = (k: number): string => (c.axis === "row" ? String(k) : columnLetters(k));
  const word = c.axis === "row" ? "row" : "column";
  return m === null || m === n ? `${word} ${at(n)}` : `${word}s ${at(n)} to ${at(m)}`;
};

const lines = (c: HolderChange): string => (c.axis === "row" ? "rows" : "columns");

function clash(
  a: HolderChange,
  b: HolderChange,
): { readonly problem: string; readonly expected: string } | null {
  const span = (c: HolderChange): readonly [number, number] => [c.at, c.at - c.delta - 1];
  if (a.delta > 0 && b.delta > 0)
    return a.at === b.at
      ? {
          problem: `two inserts go before ${named(a, a.at)}`,
          expected: `write them as one insert of all their ${lines(a)}`,
        }
      : null;
  if (a.delta < 0 && b.delta < 0) {
    const [p, q] = span(a);
    const [r, s] = span(b);
    return q >= r && s >= p
      ? {
          problem: `the deletes of ${named(a, p, q)} and ${named(b, r, s)} overlap`,
          expected: `delete each of those ${lines(a)} once`,
        }
      : null;
  }
  const [ins, del] = a.delta > 0 ? [a, b] : [b, a];
  const [p, q] = span(del);
  return ins.at > p && ins.at <= q
    ? {
        problem: `an insert goes before ${named(ins, ins.at)}, among the deleted ${named(del, p, q)}`,
        expected: `put the insert before ${named(ins, q + 1)}, past them, where its ${lines(ins)} take their place`,
      }
    : null;
}

export function planLines(ops: readonly LineOp[], firstOp: OpId): Planned[] | RefusalReason {
  for (const [i, op] of ops.entries())
    if (
      op.op === "delete" &&
      (op.spans.length === 0 || op.spans.some((s) => !(s.first >= 1 && s.last >= s.first)))
    )
      return invalid(
        `ops[${i}].spans`,
        "a span with last before first, or none",
        "first ≤ last, from line 1",
      );
  const planned = changesOf(ops, firstOp);
  const problem = overlap(planned);
  if (problem !== null) return problem;
  return [...planned].sort(
    (a, b) =>
      b.change.at - a.change.at ||
      Number(a.change.delta > 0) - Number(b.change.delta > 0) ||
      a.change.index - b.change.index,
  );
}

/** A line of one sheet and axis through the changes. */
export function lineThrough(
  n: number,
  sheet: SheetKey,
  axis: "row" | "col",
  changes: readonly Change[],
): number | null {
  let line: number | null = n;
  for (const c of changes) {
    if (line === null) return null;
    if (c.sheet === sheet && c.axis === axis) line = shiftLine(line, c);
  }
  return line;
}

export function cellThrough(at: CellAt, changes: readonly Change[]): CellAt | null {
  let p: { row: number; col: number } | null = at;
  for (const c of changes) {
    if (p === null) return null;
    if (c.sheet === at.sheet) p = shiftCell(p, c);
  }
  return p === null ? null : { sheet: at.sheet, row: p.row, col: p.col };
}

/** A cell after the changes, back where it was before them; null for a cell on a line they inserted. */
export function cellBefore(at: CellAt, changes: readonly Change[]): CellAt | null {
  let { row, col } = at;
  for (const c of [...changes].reverse()) {
    if (c.sheet !== at.sheet) continue;
    const line = c.axis === "row" ? row : col;
    let was = line;
    if (c.delta > 0) {
      if (line >= c.at + c.delta) was = line - c.delta;
      else if (line >= c.at) return null;
    } else if (line >= c.at) was = line - c.delta;
    if (c.axis === "row") row = was;
    else col = was;
  }
  return { sheet: at.sheet, row, col };
}

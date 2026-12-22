// The cells of one sheet a save wrote, where the save leaves them, each with the value its line typed.
import { columnNumber, parseA1, type ValueInput } from "@agentic-office/types";
import { anchored, mapped, placed } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";

export interface WrittenCell {
  readonly row: number;
  readonly col: number;
  /** What the line typed; undefined for a cell a range line filled with its formula. */
  readonly value: ValueInput | undefined;
}

/** What a set's line typed: a word written as text whatever its column holds (whole.ts) is still that word. */
function typedBy(e: Extract<SheetEdit, { kind: "set" }>): ValueInput {
  const v = e.value;
  const word = typeof v === "object" && v !== null && "text" in v && !e.from.after.trimStart().startsWith("'");
  return word ? v.text : v;
}

/** The cells the save set, filled or inserted with values, each once; `edits` are one sheet's. */
export function writtenCells(edits: readonly SheetEdit[]): WrittenCell[] {
  const lines = edits.filter((e) => e.kind === "insert" || e.kind === "delete");
  const out = new Map<string, WrittenCell>();
  const put = (row: number | null, col: number | null, value: ValueInput | undefined): void => {
    if (row !== null && col !== null) out.set(`${row}:${col}`, { row, col, value });
  };
  for (const e of edits) {
    if (e.kind === "insert" && e.axis === "rows")
      e.values?.forEach((v, k) => {
        const top = anchored(e.after, "rows", lines);
        for (const [letters, value] of Object.entries(v))
          put(top + k + 1, mapped(columnNumber(letters), "cols", lines), value);
      });
    const at = e.kind === "set" ? e.at : e.kind === "fill" ? e.range : null;
    const p = at === null ? null : parseA1(at);
    if (p?.ok !== true) continue;
    for (let row = p.range.top; row <= p.range.bottom; row++)
      for (let col = p.range.left; col <= p.range.right; col++)
        put(
          placed(row, "rows", e, lines),
          placed(col, "cols", e, lines),
          e.kind === "set" ? typedBy(e) : undefined,
        );
  }
  return [...out.values()];
}

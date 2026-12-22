// The cells of a Word table's rows as a reading of its states takes them (state-rows.ts): their words, their fills and
// the looks of their texts; and the rows under its header.
import type { InlineToken } from "@agentic-office/contracts";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { wordOf, type StateCell } from "@agentic-office/contracts/states";
import type { BaseEntry, BaseView } from "./base.ts";
import type { RowLine } from "./line.ts";
import { headRows } from "./row-model.ts";

export const lineOf = (b: BaseEntry): RowLine => b.line as RowLine;
export const textAt = (r: RowLine | null, k: number): string =>
  (r?.cells[k] ?? []).map(tokensMatchText).join(" ¶ ");
export const fillAt = (r: RowLine | null, k: number): string | null => {
  const fill = r?.fills?.[k] ?? null;
  return fill === "none" ? null : fill;
};

/** A text's own look, its words left out; "" for a plain one. */
export function lookKey(t: InlineToken): string {
  if (t.t !== "text" || t.text.trim() === "") return "";
  const look = Object.entries(t.look ?? {}).sort(([a], [b]) => a.localeCompare(b));
  return look.length + t.marks.length === 0 ? "" : JSON.stringify([look, [...t.marks].sort()]);
}

export function cellAt(r: RowLine, k: number): StateCell | null {
  const paras = r.cells[k] ?? [];
  if (paras.length === 0 || r.above?.[k] === true) return null;
  const inks = paras.flat().flatMap((t) => (t.t === "text" ? [t.look?.color ?? ""] : []));
  return {
    word: wordOf(textAt(r, k)),
    fill: fillAt(r, k) ?? "",
    ink: [...new Set(inks.filter((c) => c !== ""))].join(" "),
    words: paras.flat().map(lookKey).join(" "),
  };
}

/** 1 where the first row is a header by its fill alone: one fill on all its cells that no row below has, else 0. */
function shadedHead(base: readonly BaseEntry[]): number {
  const [first, ...body] = base.map((b) => lineOf(b).cells.map((_, k) => fillAt(lineOf(b), k)));
  const fill = first?.[0] ?? null;
  const one = (row: readonly (string | null)[]): boolean => row.every((f) => f !== null && f === row[0]);
  const alone = fill !== null && first !== undefined && one(first) && !body.some((r) => r.includes(fill));
  return alone && !body.every(one) ? 1 : 0;
}

/** A table's rows under its header. */
export function bodyOf(view: BaseView, base: readonly BaseEntry[]): readonly BaseEntry[] {
  const blocks = base.flatMap((b) => (b.block.kind === "row" ? [b.block] : []));
  return base.slice(headRows(view, blocks) || shadedHead(base));
}

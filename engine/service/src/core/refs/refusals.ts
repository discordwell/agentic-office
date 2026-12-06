// The structural refusals, each naming the op of the batch by its place in it.
import type { KeptKind, RefusalReason } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import type { BrokenRef } from "./types.ts";

/** The op a refusal names: its place in the batch. */
interface Named {
  readonly index: number;
}

const READERS = 20;

export const threeD = (c: Named, formulas: readonly string[]): RefusalReason => ({
  code: "three_d_reference",
  op: c.index,
  formulas,
});

export const formulaUnparsed = (c: Named, cells: readonly string[]): RefusalReason => ({
  code: "formula_unparsed",
  op: c.index,
  cells,
});

export const splitArray = (c: Named, array: string): RefusalReason => ({
  code: "would_split_array",
  op: c.index,
  array,
});

/** A formula's pattern: its references' letters and digits blanked, so a filled column reads as one. */
const pattern = (r: BrokenRef): string =>
  `${r.at.replace(/\d+/gu, "#")}|${r.formula.replace(/[A-Z]{1,3}\d+/gu, "#")}`;

/** Each reader, grouped by pattern, then by address within a group; at most 20, with the count of the rest. */
export function wouldBreak(c: Named, broken: readonly BrokenRef[]): RefusalReason {
  const groups = new Map<string, BrokenRef[]>();
  for (const r of broken) groups.set(pattern(r), [...(groups.get(pattern(r)) ?? []), r]);
  const readers = [...groups.values()].flat();
  return {
    code: "would_break_references",
    op: c.index,
    readers: readers.slice(0, READERS),
    more: Math.max(0, readers.length - READERS),
  };
}

export interface KeptBlock {
  readonly part: PartName;
  readonly kind: KeptKind;
  readonly description: string;
  readonly reads: readonly string[];
  readonly occupies: readonly string[];
  /** The first line where an insert moves none of it, or null. */
  readonly free: string | null;
}

export const keptRefers = (c: Named, b: KeptBlock): RefusalReason => ({
  code: "kept_part_refers",
  op: c.index,
  ...b,
});

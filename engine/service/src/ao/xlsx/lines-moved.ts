// The inserts and deletes of a save on each sheet. Each look, formula and range line of a save asks where they leave
// its cells, so a save of thousands of lines reads its edits for them once.
import type { SheetEdit } from "./edits.ts";

type Move = Extract<SheetEdit, { kind: "insert" | "delete" }>;
interface Read {
  /** How many edits the list held when read: a list that has grown is read again. */
  readonly of: number;
  readonly bySheet: ReadonlyMap<string, readonly Move[]>;
}

const READ = new WeakMap<readonly SheetEdit[], Read>();

/** The edits of `sheet` that insert or delete rows or columns, in order. */
export function linesMoved(edits: readonly SheetEdit[], sheet: string): readonly Move[] {
  const known = READ.get(edits);
  if (known?.of === edits.length) return known.bySheet.get(sheet) ?? [];
  const moves = edits.filter((e): e is Move => e.kind === "insert" || e.kind === "delete");
  const bySheet = Map.groupBy(moves, (e) => e.sheet);
  READ.set(edits, { of: edits.length, bySheet });
  return bySheet.get(sheet) ?? [];
}

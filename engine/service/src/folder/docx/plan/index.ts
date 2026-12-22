// planFolder: the diff's changes as the core's operations in batches cut by the rules of cut.ts, batch k on the
// folder's draft plus k, and for each change the operations it became, as their indexes in the batches flattened.
// Only operations in FolderSwitches.expressible reach it: the diff refused the rest. `done`: the operations the
// trial found already in effect (trial.ts), left out. `keeps`: the engine's keeps (diff/table-keep.ts), which a save
// writes with the first change it writes to each table, so a change held back holds its keep and a revert of that
// change takes it; a plan of the changes alone has none.
import type { OpBatch } from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderChange,
  FolderSwitches,
  KeptRows,
} from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp } from "@agentic-office/types";
import type { TableKeep } from "../diff/table-keep.ts";
import { cutBatches, cutOf, type Cut } from "./cut.ts";
import { decidedFirst } from "./decided.ts";
import { opsOf, widthsKept, type Gone, type Saved } from "./ops.ts";
import { restoredComments } from "./restored.ts";

export { CUTS, cutOf, type Cut } from "./cut.ts";
export { lineOf, opLines } from "./lines.ts";
export { expectOf, firstWords, type Saved } from "./ops.ts";
export { hasPending, mintedOf, resolved, withoutHeld } from "./pending.ts";

export interface FolderPlan {
  readonly batches: readonly OpBatch[];
  readonly byChange: readonly (readonly number[])[];
  /** The tables whose rows' keeps the plan sets by the engine's rule. */
  readonly kept: readonly KeptRows[];
}

/** Whether a change writes to a keep's table: its row, a cell's paragraph, the table's look, or its rows. */
function writesTo(c: FolderChange, keep: TableKeep): boolean {
  if ("table" in c) return c.table === keep.table;
  if (c.c === "deleted") return c.anchors.some((a) => keep.blocks.has(a));
  return c.c !== "inserted" && c.c !== "moved" && keep.blocks.has(c.anchor);
}

/** Each keep by the change it goes with: its first new row's, else the first that writes to its table. */
function keptBy(
  changes: readonly FolderChange[],
  keeps: readonly TableKeep[],
): Map<number, TableKeep> {
  const out = new Map<number, TableKeep>();
  for (const keep of keeps) {
    const k = changes.findIndex((c) => (keep.rows.size === 0 ? writesTo(c, keep) : keep.rows.has(c)));
    if (k >= 0) out.set(k, keep);
  }
  return out;
}

/** The tables a change adds rows to or deletes rows from. */
function rowTables(c: FolderChange, base: FolderBase): AnchorId[] {
  if (c.c === "rows") return [c.table];
  if (c.c !== "deleted") return [];
  return c.anchors.flatMap((a) => {
    const b = base.blocks.get(a)?.block;
    return b?.kind === "row" ? [b.table] : [];
  });
}

/** A table moved beside a line this save writes, with the pending anchor of that line's block for its place. */
function placedBeside(c: FolderChange, changes: readonly FolderChange[]): FolderChange {
  if (c.c !== "moved" || c.beside === undefined) return c;
  const { at: { file, line }, where } = c.beside;
  for (const [k, x] of changes.entries()) {
    const at = x.c === "inserted" ? x.at.findIndex((l) => l.file === file && l.line === line) : -1;
    if (x.c !== "inserted" || at < 0) continue;
    // A new table's lines are its rows', one block.
    const j = x.blocks.length === 1 ? 0 : at;
    const anchor = `@${k}.${j}` as AnchorId;
    return where === "after" ? { ...c, after: anchor, before: null } : { ...c, before: anchor };
  }
  return c;
}

/** Each table's column edits: how many, and the places of the columns deleted. */
function columnEdits(changes: readonly FolderChange[]): {
  readonly count: ReadonlyMap<AnchorId, number>;
  readonly gone: Gone;
} {
  const count = new Map<AnchorId, number>();
  const gone = new Map<AnchorId, Set<number>>();
  for (const c of changes) {
    if (c.c !== "column") continue;
    count.set(c.table, (count.get(c.table) ?? 0) + 1);
    if (c.change === "deleted") gone.set(c.table, (gone.get(c.table) ?? new Set()).add(c.index));
  }
  return { count, gone };
}

export function planFolder(
  changes: readonly FolderChange[],
  base: FolderBase,
  sw: FolderSwitches,
  saved: Saved | null = null,
  done: (change: number, op: DocOp) => boolean = () => false,
  keeps: readonly TableKeep[] = [],
): FolderPlan {
  const revertable = sw.expressible.has("revert_ops");
  const keptAt = keptBy(changes, keeps);
  const keptNew = new Set(keeps.flatMap((keep) => [...keep.rows]));
  const decided = decidedFirst(changes, base);
  const early = new Set<number>();
  const kept: KeptRows[] = [];
  const ops: DocOp[] = [];
  const from: number[] = [];
  const late = new Set<number>();
  // A table with several column edits, or with rows edited too, takes each in a batch of its own (cut.ts "columns").
  const columns = columnEdits(changes);
  const both = new Set(changes.flatMap((c) => rowTables(c, base)));
  const alone = new Set<number>();
  // What is said to a comment on a paragraph the save moves is written before the move takes it to its new place.
  const moved = new Set(
    changes.flatMap((c) =>
      c.c === "inserted" ? c.blocks.flatMap((b) => (b.moved === true ? [b.like] : [])) : [],
    ),
  );
  const answers = (op: DocOp): boolean =>
    (op.op === "reply_comment" || op.op === "resolve_comment") && moved.has(op.anchor);
  const spaced = new Map<number, Cut>();
  changes.forEach((c, k) => {
    const keep = keptAt.get(k);
    const one = placedBeside(decided.changes[k] ?? c, changes);
    const own = opsOf(decided.base, one, saved, revertable, k, keptNew.has(c), columns.gone);
    const rows = rowTables(c, base).some((t) => columns.count.has(t));
    // A line put back reverts what the turn wrote to it: no keep goes with that.
    const back = own.some((op) => op.op === "revert_ops");
    const rule = back ? [] : (keep?.ops ?? []);
    if (keep !== undefined && keep.how !== "whole" && (keptNew.has(c) || rule.length > 0 || (keep.how === "freed" && !back)))
      kept.push({ table: keep.table, how: keep.how });
    for (const op of [...own, ...rule]) {
      if (done(k, op)) continue;
      if (c.c === "deleted" && c.copied === true) late.add(ops.length);
      if (c.c === "column" && ((columns.count.get(c.table) ?? 0) > 1 || both.has(c.table)))
        alone.add(ops.length);
      if (rows && cutOf(op) === "text") spaced.set(ops.length, "rows");
      if (c.c === "moved") spaced.set(ops.length, "moves");
      const cells = c.c === "format" && op.op === "set_paragraph" && op.rule !== true && c.cells;
      if (cells) spaced.set(ops.length, cells === "first" ? "spaced" : "spacedLast");
      if (c.c === "format" && c.first === true) spaced.set(ops.length, "make");
      if (answers(op)) spaced.set(ops.length, "uncomment");
      if (decided.first.has(k) || (c.c === "deleted" && op.op === "review_revisions")) early.add(ops.length);
      ops.push(op);
      from.push(k);
    }
  });
  const restored = restoredComments(ops, decided.base);
  const sent = widthsKept(ops, changes);
  const { batches, placed } = cutBatches(sent, base.draft, late, alone, spaced, early, restored);
  const byChange = changes.map((_, k) =>
    from.flatMap((c, i) => (c === k ? [placed[i] ?? -1] : [])),
  );
  return { batches, byChange, kept };
}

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
import { cutBatches, type Cut } from "./cut.ts";
import { decidedFirst } from "./decided.ts";
import { opsOf, widthsKept, type Saved } from "./ops.ts";
import { restoredComments } from "./restored.ts";

export { CUTS, cutOf, type Cut } from "./cut.ts";
export { lineOf, opLines } from "./lines.ts";
export { expectOf, firstWords, type Saved } from "./ops.ts";
export { hasPending, mintedOf, resolved } from "./pending.ts";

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
  return c.c !== "inserted" && keep.blocks.has(c.anchor);
}

/** Each keep by the change it goes with: its new row's, else the first that writes to its table. */
function keptBy(
  changes: readonly FolderChange[],
  keeps: readonly TableKeep[],
): Map<number, TableKeep> {
  const out = new Map<number, TableKeep>();
  for (const keep of keeps) {
    const k =
      keep.row === null ? changes.findIndex((c) => writesTo(c, keep)) : changes.indexOf(keep.row);
    if (k >= 0) out.set(k, keep);
  }
  return out;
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
  const decided = decidedFirst(changes, base);
  const early = new Set<number>();
  const kept: KeptRows[] = [];
  const ops: DocOp[] = [];
  const from: number[] = [];
  const late = new Set<number>();
  // A table with several column edits takes each in a batch of its own (cut.ts "columns").
  const columns = new Map<AnchorId, number>();
  for (const c of changes)
    if (c.c === "column") columns.set(c.table, (columns.get(c.table) ?? 0) + 1);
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
    const own = opsOf(decided.base, decided.changes[k] ?? c, saved, revertable, k, keep?.row === c);
    // A line put back reverts what the turn wrote to it: no keep goes with that.
    const back = own.some((op) => op.op === "revert_ops");
    const rule = back ? [] : (keep?.ops ?? []);
    if (keep !== undefined && (keep.row === c || rule.length > 0 || (keep.how === "freed" && !back)))
      kept.push({ table: keep.table, how: keep.how });
    for (const op of [...own, ...rule]) {
      if (done(k, op)) continue;
      if (c.c === "deleted" && c.copied === true) late.add(ops.length);
      if (c.c === "column" && (columns.get(c.table) ?? 0) > 1) alone.add(ops.length);
      const cells = c.c === "format" && op.op === "set_paragraph" && op.rule !== true && c.cells;
      if (cells) spaced.set(ops.length, cells === "first" ? "spaced" : "spacedLast");
      if (c.c === "format" && c.first === true) spaced.set(ops.length, "make");
      if (answers(op)) spaced.set(ops.length, "uncomment");
      if (decided.first.has(k)) early.add(ops.length);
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

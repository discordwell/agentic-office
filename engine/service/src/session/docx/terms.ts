// A core refusal or note in the terms of the call the caller sent. The core numbers operations and names
// fields "ops[i].field"; the caller sent edits, comments and formats one op each, and an insert's blocks or a
// delete's targets as the items of one op, so neither the path nor the item number may be the core's.
import type {
  ApplyContext,
  DocState,
  OpBatch,
  ReceiptNote,
  RefusalReason,
  WriteTool,
} from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";
import { applyNumbered } from "../../core/ops/index.ts";
import type { CallerPath } from "./types.ts";

const perItem =
  (list: string): CallerPath =>
  (core) =>
    core.replace(/^ops\[(\d+)\]/u, `${list}[$1]`);
const oneOp: CallerPath = (core) => core.replace(/^ops\[0\]\.?/u, "");

/** The caller's path of each write tool whose input is not the core's ops; doc.fill makes its own (fill-input.ts). */
export const CALLER_PATHS: Partial<Readonly<Record<WriteTool, CallerPath>>> = {
  "doc.edit": perItem("edits"),
  "doc.comment": perItem("comments"),
  "doc.format": perItem("formats"),
  "doc.insert": oneOp,
  "doc.delete": oneOp,
};

/** The item of an insert's blocks or a delete's targets that gets this refusal when sent alone. */
function itemOf(
  state: DocState,
  ctx: ApplyContext,
  op: DocOp,
  code: RefusalReason["code"],
): number | null {
  if (op.op !== "insert_blocks" && op.op !== "delete_blocks") return null;
  const count = op.op === "insert_blocks" ? op.blocks.length : op.targets.length;
  if (count < 2) return null;
  for (let k = 0; k < count; k++) {
    const alone: DocOp =
      op.op === "insert_blocks"
        ? { ...op, blocks: op.blocks.slice(k, k + 1) }
        : { ...op, targets: op.targets.slice(k, k + 1) };
    const r = applyNumbered(state, [{ op: alone, id: ctx.firstOp }], ctx);
    if (!r.outcome.ok && r.outcome.reason.code === code) return k;
  }
  return null;
}

/**
 * invalid_input's paths, and the item a markup_in_text or no_change names, as the caller sent them. A batch with no
 * caller's path is the folder's, which maps a refusal to its line by the operation's own index (folder/session/trial.ts).
 */
export function refusalInCallerTerms(
  state: DocState,
  ctx: ApplyContext,
  batch: OpBatch,
  path: CallerPath | undefined,
  reason: RefusalReason,
): RefusalReason {
  if (reason.code === "invalid_input")
    return path === undefined
      ? reason
      : { ...reason, issues: reason.issues.map((i) => ({ ...i, path: path(i.path) })) };
  if (path === undefined || (reason.code !== "markup_in_text" && reason.code !== "no_change"))
    return reason;
  const op = batch.ops[reason.index];
  const k = op === undefined ? null : itemOf(state, ctx, op, reason.code);
  return k === null ? reason : { ...reason, index: k };
}

/** A repair note's field as the caller sent it. */
export function notesInCallerTerms(
  notes: readonly ReceiptNote[],
  path: CallerPath | undefined,
): readonly ReceiptNote[] {
  if (path === undefined) return notes;
  return notes.map((n) => (n.note === "input_repaired" ? { ...n, field: path(n.field) } : n));
}

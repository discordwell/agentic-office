// A decision of another author's pending insertion that goes before the save's text (cut.ts "decide"): the same
// save's change of its block takes their words out, or, beside an accept, touches them. Written first, the text's
// change would delete their words inside their insertion, which a direct save then accepts, taking them before the
// decision (core/ops/foreign-kept.ts refuses that), and a tracked one leaves for the decision to settle. Accepted,
// their words are the save's to delete or edit; rejected, they are gone, and the block's change is written on the text
// the reject leaves, so the line reads as the agent wrote it. Every other decision goes after the text, which leaves
// the words it decides as the line showed them (diff/reject-edit.ts).
import type { PendingChange } from "@agentic-office/contracts";
import type { FolderBase, FolderChange } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { insertionFate, placeOf } from "../diff/reject-edit.ts";

export interface Decided {
  /** The changes, by index, whose decision goes before the text. */
  readonly first: ReadonlySet<number>;
  /** The changes, a block's text change on the text its rejected insertions leave. */
  readonly changes: readonly FolderChange[];
  /** The base with those blocks' texts so, which a deletion's expected words come from (ops.ts expectOf). */
  readonly base: FolderBase;
}

interface Decision {
  readonly anchor: AnchorId;
  readonly pending: PendingChange;
  readonly choice: "accept" | "reject";
}

/** Another author's pending insertion a change's one review decides, with its block. */
function decisionOf(base: FolderBase, c: FolderChange): Decision | null {
  const op: DocOp | undefined = c.c === "format" && c.ops.length === 1 ? c.ops[0] : undefined;
  if (op?.op !== "review_revisions" || op.select.by !== "keys") return null;
  const key = op.select.keys[0];
  for (const [anchor, { block }] of base.blocks) {
    const pending = "text" in block ? block.pending.find((p) => p.key === key) : undefined;
    if (pending !== undefined)
      return pending.kind === "insertion" && !pending.yours
        ? { anchor, pending, choice: op.choice }
        : null;
  }
  return null;
}

/**
 * Whether deleting block `gone` takes block `anchor` with it: it is that block, or a row or table that holds it, in a
 * table in one of its cells too.
 */
function takes(base: FolderBase, gone: AnchorId, anchor: AnchorId): boolean {
  if (gone === anchor) return true;
  const inTable = (x: AnchorId): boolean =>
    base.blocks.get(x)?.block.kind === "table" && takes(base, x, anchor);
  for (const [a, { block, cells }] of base.blocks) {
    const holder = a === gone || (block.kind === "row" && block.table === gone);
    if (holder && (cells ?? []).some((c) => c.includes(anchor) || c.some(inTable))) return true;
  }
  return false;
}

/** Whether the save's change of the decision's block, if any, takes the insertion's words out or touches them. */
function goesFirst(base: FolderBase, changes: readonly FolderChange[], d: Decision): boolean {
  const edit = changes.find(
    (x) =>
      (x.c === "text" && x.anchor === d.anchor) ||
      (x.c === "deleted" && x.anchors.some((a) => takes(base, a, d.anchor))),
  );
  if (edit?.c === "deleted") return true;
  if (edit?.c !== "text") return false;
  const fate = insertionFate(edit.before, edit.after, d.pending, edit.exact);
  return fate === "taken" || (fate === "touched" && d.choice === "accept");
}

/** A text without the words of each rejected insertion, each at its place: the last first, so the others' hold. */
function without(text: string, rejected: readonly PendingChange[]): string {
  const places = rejected.flatMap((p) => {
    const at = placeOf(text, p) ?? text.indexOf(p.text);
    return at < 0 ? [] : [{ at, to: at + p.text.length }];
  });
  return places
    .sort((x, y) => y.at - x.at)
    .reduce((t, { at, to }) => `${t.slice(0, at)}${t.slice(to)}`, text);
}

export function decidedFirst(changes: readonly FolderChange[], base: FolderBase): Decided {
  const first = new Set<number>();
  const gone = new Map<AnchorId, PendingChange[]>();
  changes.forEach((c, k) => {
    const d = decisionOf(base, c);
    if (d === null || !goesFirst(base, changes, d)) return;
    first.add(k);
    if (d.choice === "reject") gone.set(d.anchor, [...(gone.get(d.anchor) ?? []), d.pending]);
  });
  if (gone.size === 0) return { first, changes, base };
  const left = (anchor: AnchorId, text: string): string => without(text, gone.get(anchor) ?? []);
  const blocks = new Map(
    [...base.blocks].map(([a, b]) =>
      gone.has(a) && "text" in b.block
        ? [a, { ...b, block: { ...b.block, text: left(a, b.block.text) } }]
        : [a, b],
    ),
  );
  return {
    first,
    changes: changes.map((c) =>
      c.c === "text" && gone.has(c.anchor) ? { ...c, before: left(c.anchor, c.before) } : c,
    ),
    base: { ...base, blocks },
  };
}

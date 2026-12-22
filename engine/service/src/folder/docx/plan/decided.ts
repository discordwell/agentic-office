// A decision of a pending insertion, mostly another author's, that goes before the save's text (cut.ts "decide"): the same
// save's change of its block takes their words out, or, beside an accept, touches them. Written first, the text's
// change would delete their words inside their insertion, which a direct save then accepts, taking them before the
// decision (core/ops/foreign-kept.ts refuses that), and a tracked one leaves for the decision to settle. Accepted,
// their words are the save's to delete or edit; rejected, they are gone, and the block's change is written on the text
// the reject leaves, so the line reads as the agent wrote it, one that moves too. So does the reject of a deletion whose
// words the line has back at their place (diff/reject-reading.ts). Every other decision goes after the text, which
// leaves the words it decides as the line showed them (diff/reject-edit.ts).
import type { PendingChange } from "@agentic-office/contracts";
import type { FolderBase, FolderChange } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { insertionFate, leftBy, readRejects } from "../diff/reject-reading.ts";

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

/** The changes of a look, which leave the text as it is. */
const LOOKS: ReadonlySet<PendingChange["kind"]> = new Set(["format", "paragraph_format", "numbering"]);

/**
 * The pending insertion, deletion, change of a look, or accepted move that a change's one review decides, with its
 * block. A rejected move puts words back that the save's text does not know, so it follows the text.
 */
function decisionOf(base: FolderBase, c: FolderChange): Decision | null {
  const op: DocOp | undefined = c.c === "format" && c.ops.length === 1 ? c.ops[0] : undefined;
  if (op?.op !== "review_revisions" || op.select.by !== "keys") return null;
  const key = op.select.keys[0];
  for (const [anchor, { block }] of base.blocks) {
    const pending = "text" in block ? block.pending.find((p) => p.key === key) : undefined;
    if (pending !== undefined)
      return pending.kind === "insertion" ||
        pending.kind === "deletion" ||
        LOOKS.has(pending.kind) ||
        (op.choice === "accept" && pending.kind === "move")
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

/** Whether the save moves block `anchor`: an insert puts its paragraph in elsewhere, and its old place goes. */
const moves = (changes: readonly FolderChange[], anchor: AnchorId): boolean =>
  changes.some((c) => c.c === "inserted" && c.blocks.some((b) => b.moved === true && b.like === anchor));

/** Whether the save moves the row that holds block `anchor`: a new row like it goes in, and its own row goes. */
const rowMoves = (base: FolderBase, changes: readonly FolderChange[], anchor: AnchorId): boolean =>
  changes.some((c) => c.c === "rows" && c.like !== undefined && takes(base, c.like, anchor));

/** Whether the save also changes block `anchor` itself, its words or its look, or moves or deletes it. */
const edits = (base: FolderBase, changes: readonly FolderChange[], anchor: AnchorId): boolean =>
  moves(changes, anchor) ||
  changes.some(
    (c) =>
      (c.c === "text" && c.anchor === anchor) ||
      (c.c === "deleted" && c.anchors.some((a) => takes(base, a, anchor))) ||
      (c.c === "format" && c.anchor === anchor && c.ops.some((op) => "anchor" in op && !COMMENTS.has(op.op))),
  );
const COMMENTS: ReadonlySet<DocOp["op"]> = new Set(["add_comment", "reply_comment", "resolve_comment"]);

/**
 * Whether the save's change of the decision's block, if any, takes the insertion's words out or touches them, types a
 * rejected deletion's back, or, of one of the save's own, moves its line. A decision of a look goes before any change of
 * its block, whose new words would split it into changes of their own, and an accepted deletion only before its row
 * moves. `rejected`: the changes of the block the save rejects.
 */
function goesFirst(
  base: FolderBase,
  changes: readonly FolderChange[],
  d: Decision,
  rejected: readonly PendingChange[],
): boolean {
  if (LOOKS.has(d.pending.kind)) return edits(base, changes, d.anchor);
  const text = changes.find((x) => x.c === "text" && x.anchor === d.anchor);
  const typedSo = (): boolean =>
    text?.c === "text" && readRejects(text.before, text.after, rejected, text.exact).first.has(d.pending.key);
  if (d.pending.kind === "deletion" && d.choice === "reject") return typedSo();
  if (d.pending.yours && moves(changes, d.anchor)) return true;
  const edit = changes.find(
    (x) =>
      (x.c === "text" && x.anchor === d.anchor) ||
      (x.c === "deleted" && x.anchors.some((a) => takes(base, a, d.anchor))),
  );
  if (d.pending.kind === "deletion") return rowMoves(base, changes, d.anchor);
  if (edit?.c === "deleted") return true;
  if (edit?.c !== "text") return false;
  if (d.choice === "reject") return typedSo();
  const fate = insertionFate(edit.before, edit.after, d.pending, edit.exact);
  return fate === "taken" || fate === "touched";
}

/**
 * An insert with the words of each rejected insertion out of the paragraphs it moves (NewBlock.moved), which `left`
 * takes by the anchor of the paragraph's old place, and of what an edit of one there expects. One that leaves the
 * line's words as the reject does edits nothing.
 */
function movedWithout(
  c: Extract<FolderChange, { c: "inserted" }>,
  left: (anchor: AnchorId, text: string) => string,
): FolderChange {
  const from = (at: string): AnchorId | null => {
    const b = c.blocks[Number(at.slice(1))];
    return b?.moved === true && b.like !== undefined ? b.like : null;
  };
  const formats = c.formats?.flatMap((op): DocOp[] => {
    const like = op.op === "replace_text" ? from(op.anchor) : null;
    if (op.op !== "replace_text" || like === null) return [op];
    const expect = left(like, op.expect);
    return expect === op.replace && op.marks === undefined ? [] : [{ ...op, expect }];
  });
  const edited = new Set(
    c.formats?.flatMap((op) => (op.op === "replace_text" ? [op.anchor as string] : [])) ?? [],
  );
  const blocks = c.blocks.map((b, j) => {
    const like = edited.has(`@${j}`) ? null : from(`@${j}`);
    return like === null || b.text === undefined ? b : { ...b, text: left(like, b.text) };
  });
  return { ...c, blocks, ...(formats === undefined ? {} : { formats }) };
}

export function decidedFirst(changes: readonly FolderChange[], base: FolderBase): Decided {
  const first = new Set<number>();
  const rejected = new Map<AnchorId, PendingChange[]>();
  const gone = new Map<AnchorId, PendingChange[]>();
  const add = (to: Map<AnchorId, PendingChange[]>, d: Decision): unknown =>
    to.set(d.anchor, [...(to.get(d.anchor) ?? []), d.pending]);
  const decisions = changes.map((c) => decisionOf(base, c));
  for (const d of decisions) if (d?.choice === "reject") add(rejected, d);
  decisions.forEach((d, k) => {
    if (d === null || !goesFirst(base, changes, d, rejected.get(d.anchor) ?? [])) return;
    first.add(k);
    if (d.choice === "reject" && !LOOKS.has(d.pending.kind)) add(gone, d);
  });
  if (gone.size === 0) return { first, changes, base };
  const left = (anchor: AnchorId, text: string): string => leftBy(text, gone.get(anchor) ?? []).text;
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
      c.c === "text" && gone.has(c.anchor)
        ? { ...c, before: left(c.anchor, c.before) }
        : c.c === "inserted"
          ? movedWithout(c, left)
          : c,
    ),
    base: { ...base, blocks },
  };
}

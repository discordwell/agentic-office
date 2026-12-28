// rebase: a person wrote a newer version under a proposal. Each live operation whose target blocks the person did
// not change is replayed on the person's version; each whose target the person changed, or that no longer applies
// there, becomes displaced, and the person's version wins.
import { slotsOf } from "../constructs/slots.ts";
import { customXmlPartIn } from "../wml/index.ts";
import type {
  ApplyContext,
  DisplacedOp,
  DocState,
  ProposalEntry,
  RebaseOutcome,
  ReviewDecision,
} from "@agentic-office/contracts";
import type {
  AnchorId,
  DocOp,
  FillSlot,
  NewBlock,
  OpId,
  RevisionKey,
  ToolActor,
} from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, type BoundDoc } from "../anchors/bind.ts";
import { viewOf } from "../projection/view.ts";
import { applyGroups, liveGroups } from "../replay/replay.ts";
import { registryOf } from "../revisions/registry/index.ts";

function bound(state: DocState): BoundDoc | null {
  try {
    return bindAnchors(viewOf(state.doc), state.anchors);
  } catch (error) {
    if (error instanceof AnchorMapMismatch) return null;
    throw error;
  }
}

/** A block's match text, "" for a block with none, or null when the draft does not show it. */
function textAt(b: BoundDoc | null, anchor: AnchorId): string | null {
  const at = b?.at.get(anchor);
  const block = at === undefined ? undefined : b?.stories[at.story]?.story.blocks[at.block];
  if (block === undefined) return null;
  return block.body.k === "text" ? block.body.text : "";
}

type Targets = { readonly [K in DocOp["op"]]: (op: Extract<DocOp, { op: K }>) => AnchorId[] };
const one = (op: { readonly anchor: AnchorId }): AnchorId[] => [op.anchor];
const none = (): AnchorId[] => [];
const withLikes = (op: Extract<DocOp, { op: "insert_blocks" | "insert_note" }>): AnchorId[] => [
  op.anchor,
  ...op.blocks.flatMap((b) => (b.like === undefined ? [] : [b.like])),
];
/** The blocks each operation names, by kind: the table holds every kind, so a new one must say its blocks. */
const TARGETS: Targets = {
  replace_text: one,
  insert_blocks: withLikes,
  delete_blocks: (op) => op.targets.map((t) => t.anchor),
  revert_ops: none,
  review_revisions: none,
  add_comment: one,
  reply_comment: one,
  resolve_comment: one,
  delete_comment: one,
  reword_comment: one,
  set_style: one,
  set_list: (op) => (op.like === undefined ? [op.anchor] : [op.anchor, op.like]),
  format_runs: one,
  set_paragraph: one,
  set_table: one,
  fill_slot: none,
  fill_place: one,
  set_field: one,
  repeat_item: one,
  insert_note: withLikes,
  set_link: one,
  set_control: one,
  add_bookmark: one,
  set_custom_xml: none,
  set_check: one,
  set_alt: one,
  set_picture: one,
  make_style: none,
  set_chart: one,
  set_equation: one,
  set_ref: one,
  set_box: one,
  set_properties: none,
  set_section: one,
  update_toc: none,
};

/** The blocks an operation names. */
export function targetsOf(op: DocOp): AnchorId[] {
  // Keyed by kind, each entry takes its own operation; TypeScript cannot follow the key to the entry.
  return (TARGETS[op.op] as (op: DocOp) => AnchorId[])(op);
}

const STRUCTURE = new Set(["table", "row", "cell"]);

/**
 * Every block of each table a row, column or table op names: a rebase displaces such an op when the person changed
 * any block of its table, stricter than the rule for other ops, which looks only at the blocks they target.
 */
function wholeTables(state: DocState, anchors: readonly AnchorId[]): AnchorId[] {
  const b = bound(state);
  if (b === null) return [...anchors];
  const out = new Set(anchors);
  for (const anchor of anchors) {
    const at = b.at.get(anchor);
    const story = at === undefined ? undefined : b.stories[at.story];
    const block = at === undefined ? undefined : story?.story.blocks[at.block];
    if (story === undefined || block === undefined || !STRUCTURE.has(block.kind)) continue;
    const body = block.body;
    const table = body.k === "row" || body.k === "cell" ? body.table : (at?.block ?? -1);
    const path = story.story.blocks[table]?.path ?? [];
    story.story.blocks.forEach((x, i) => {
      const a = story.anchors[i];
      if (a !== undefined && x.path.length >= path.length && path.every((v, k) => x.path[k] === v))
        out.add(a);
    });
  }
  return [...out];
}

/** The blocks a fill names: those of the slots its name and occurrence pick in the draft. */
function slotTargets(state: DocState, op: FillSlot): AnchorId[] {
  const b = bound(state);
  if (b === null) return [];
  const named = slotsOf(b).filter((x) => x.by === op.by && x.name === op.name);
  const picked =
    op.occurrence === undefined ? named : named.slice(op.occurrence - 1, op.occurrence);
  return [...new Set(picked.map((x) => x.anchor))];
}

/** A custom XML part the person changed: the text of the part in the op's namespace differs. */
function entryPartChanged(oldBase: DocState, newBase: DocState, op: DocOp): boolean {
  if (op.op !== "set_custom_xml") return false;
  const text = (s: DocState): string | null =>
    customXmlPartIn(s.doc, op.namespace)?.tokens.source ?? null;
  return text(oldBase) !== text(newBase);
}

/** The blocks an operation names in a draft: a review's are the blocks that show the revisions it selects. */
function targetsIn(state: DocState, op: DocOp): AnchorId[] {
  if (op.op === "insert_blocks" || op.op === "delete_blocks")
    return wholeTables(state, targetsOf(op));
  if (op.op === "fill_slot") return slotTargets(state, op);
  if (op.op !== "review_revisions") return targetsOf(op);
  const s = op.select;
  const picked = registryOf(state).entries.filter((e) =>
    s.by === "keys"
      ? s.keys.some((k) => k === e.key || e.also.includes(k))
      : s.by === "all" || (e.author === s.author && (s.by === "author" || e.date === s.date)),
  );
  return [...new Set(picked.flatMap((e) => (e.anchor === null ? [] : [e.anchor])))];
}

/** A new block's text; a row's, column's or table's cells joined. */
const newText = (b: NewBlock): string =>
  b.text ?? (b.cells ?? (b.rows ?? []).map((r) => r.join(" | "))).join(" | ");

const LOOKS: ReadonlySet<DocOp["op"]> = new Set(["set_paragraph", "set_table", "set_section"]);

/** What the operation would have written, for the displaced record. */
function yoursOf(op: DocOp): string {
  if (op.op === "replace_text") return op.replace;
  if (op.op === "insert_blocks" || op.op === "insert_note")
    return op.blocks.map(newText).join("\n");
  if (op.op === "fill_slot") return op.text ?? (op.blocks ?? []).map(newText).join("\n");
  if (op.op === "set_custom_xml") return op.value ?? "";
  if (op.op === "add_comment" || op.op === "reply_comment" || op.op === "fill_place") return op.text;
  if (op.op === "set_style") return `style "${op.style}"`;
  if (op.op === "set_list")
    return op.remove === true ? "out of its list" : `in a list at level ${op.level ?? "of like"}`;
  if (op.op === "format_runs") return `formatted "${op.expect ?? "the whole block"}"`;
  if (LOOKS.has(op.op)) return "its spacing or its table's look";
  return "";
}

export function rebase(
  newBase: DocState,
  oldBase: DocState,
  entries: readonly ProposalEntry[],
  by: ToolActor,
  ctx: ApplyContext,
): RebaseOutcome {
  const before = bound(oldBase);
  const theirs = bound(newBase);
  let draft = newBase;
  const displaced: DisplacedOp[] = [];
  const outcome = new Map<
    OpId,
    {
      state: ProposalEntry["state"];
      revisions: readonly RevisionKey[];
      decisions?: readonly ReviewDecision[];
    }
  >();
  const displace = (e: ProposalEntry, anchor: AnchorId): void => {
    displaced.push({
      op: e.op,
      anchor,
      yours: yoursOf(e.source),
      theirs: textAt(bound(draft), anchor) ?? "",
      actor: by,
    });
    outcome.set(e.op, { state: "displaced", revisions: [] });
  };
  /** The person changed a block the proposal started from, or the operation that made it was displaced. */
  const changed = (anchor: AnchorId): boolean => {
    const was = textAt(before, anchor);
    if (was !== null) return textAt(theirs, anchor) !== was;
    return textAt(bound(draft), anchor) === null;
  };
  for (const group of liveGroups(entries)) {
    const kept = group.filter((e) => {
      const hit = targetsIn(oldBase, e.source).find(changed);
      if (hit !== undefined) displace(e, hit);
      else if (entryPartChanged(oldBase, newBase, e.source)) displace(e, "" as AnchorId);
      return hit === undefined && !outcome.has(e.op);
    });
    if (kept.length === 0) continue;
    const r = applyGroups(draft, [kept], ctx);
    draft = r.state;
    for (const e of kept) {
      if (r.failed.includes(e.op)) displace(e, targetsIn(oldBase, e.source)[0] ?? ("" as AnchorId));
      else
        outcome.set(e.op, {
          state: "live",
          revisions: r.revisions.get(e.op) ?? [],
          ...(r.decisions.has(e.op) ? { decisions: r.decisions.get(e.op) ?? [] } : {}),
        });
    }
  }
  const out = entries.map((e): ProposalEntry => {
    const o = outcome.get(e.op);
    return o === undefined ? e : { ...e, ...o };
  });
  return { draft, entries: out, displaced };
}

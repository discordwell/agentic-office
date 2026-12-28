// review_revisions: other authors' pending changes accepted or rejected through the one write path, all
// or none. The selection resolves against the registry; a revision this turn wrote, an unknown key, a protected part,
// a read-only scope and an unsafe shape are refused, typed, and nothing is written.
import type {
  ApplyContext,
  DocState,
  OpEffect,
  ProtectedPart,
  RefusalReason,
  RevisionCandidate,
  RevisionEntry,
  ReviewDecision,
} from "@agentic-office/contracts";
import type { AnchorId, OpId, ReviewRevisions, RevisionKey } from "@agentic-office/types";
import type { BoundDoc } from "../anchors/bind.ts";
import { bindAnchors } from "../anchors/bind.ts";
import { keyedNotes } from "../anchors/note-names.ts";
import { signature } from "../guard/verify.ts";
import { packageParts } from "../opc/index.ts";
import { isTextBox, shownText } from "../projection/box-words.ts";
import type { StoryView, ViewBlock } from "../projection/model.ts";
import { applyParts, editabilityOf, shutBox, storyPart } from "../projection/policy.ts";
import { viewOf } from "../projection/view.ts";
import { registryOf, type Registry } from "../revisions/registry/index.ts";
import { decideAll } from "../revisions/write/review.ts";

function candidates(
  reg: Registry,
  key: string,
  own: (e: RevisionEntry) => boolean,
): RevisionCandidate[] {
  const n = Number(key.replace(/^\D*/u, ""));
  const num = (e: RevisionEntry): number => Number(e.key.slice(4));
  return reg.entries
    .filter((e) => !own(e))
    .sort((a, b) => Math.abs(num(a) - n) - Math.abs(num(b) - n) || num(a) - num(b))
    .slice(0, 5)
    .map((e) => ({ key: e.key, kind: e.kind, author: e.author, text: e.text.slice(0, 120) }));
}

/** The entries a selection names, or the refusal for a key the draft does not hold. */
function selected(
  reg: Registry,
  op: ReviewRevisions,
  own: (e: RevisionEntry) => boolean,
): RevisionEntry[] | RefusalReason {
  const s = op.select;
  if (s.by === "keys") {
    const out: RevisionEntry[] = [];
    for (const key of s.keys) {
      const e = reg.byKey.get(key);
      if (e === undefined)
        return { code: "revision_not_found", key, candidates: candidates(reg, key, own) };
      if (!out.includes(e)) out.push(e);
    }
    return out;
  }
  // "all" and an author mean other turns' changes; keys and a turn that name this turn's own are refused.
  if (s.by === "all") return reg.entries.filter((e) => !own(e));
  if (s.by === "author") return reg.entries.filter((e) => e.author === s.author && !own(e));
  return reg.entries.filter((e) => e.author === s.author && e.date === s.date);
}

/** The block an entry sits in, for its editability; a revision no block shows sits in the body's last block. */
function blockOf(
  bound: BoundDoc,
  anchor: AnchorId | null,
): { anchor: AnchorId; block: ViewBlock; story: StoryView } | null {
  const at = anchor === null ? undefined : bound.at.get(anchor);
  if (at !== undefined && anchor !== null) {
    const story = bound.stories[at.story]?.story;
    const block = story?.blocks[at.block];
    return block === undefined || story === undefined ? null : { anchor, block, story };
  }
  const body = bound.stories.find((s) => s.story.scope === "body");
  const last = body?.story.blocks.at(-1);
  const a = body?.anchors.at(-1);
  return last === undefined || a === undefined || body === undefined
    ? null
    : { anchor: a, block: last, story: body.story };
}

/**
 * A section property change is decided like any property change: Accept drops it, Reject restores
 * the w:sectPr it recorded. Only a policy that protects section properties keeps it, as it keeps a header.
 */
function protectedSection(e: RevisionEntry, parts: readonly ProtectedPart[]): boolean {
  return e.kind === "section_format" && parts.includes("section_properties");
}

/** A change of a section's page, or of the break itself, put in or taken out, which its own line alone shows. */
const ofBreak = (e: RevisionEntry, b: ViewBlock): boolean =>
  e.kind === "section_format" ||
  (b.kind === "section_mark" && (e.kind === "para_mark_insertion" || e.kind === "para_mark_deletion"));

function refusalFor(
  bound: BoundDoc,
  reg: Registry,
  entries: readonly RevisionEntry[],
  all: boolean,
  parts: readonly ProtectedPart[],
): RefusalReason | null {
  for (const e of entries) {
    const b = blockOf(bound, e.anchor);
    if (e.shape !== null)
      return { code: "unsafe_revision_shape", anchor: e.anchor, shape: e.shape, rev: e.key };
    // A section break's own line is structural, which is no reason to keep it or its page setup from a decision; and a
    // letterhead's lock leaves the words of its text boxes open, as to an edit (constructs/box.ts), and what is pending
    // in it, as a column taken out beside its picture, to be decided.
    if (b === null || (ofBreak(e, b.block) && !parts.includes("section_properties"))) continue;
    if ((isTextBox(b.block.body) || b.story.lock === "letterhead") && !shutBox(b.story, parts)) continue;
    // A paragraph struck whole after a section break is told of on the break's line, which it does not change.
    if (b.block.kind === "section_mark" && !parts.includes("section_properties")) continue;
    const editable = editabilityOf(b.block.editable, b.block.scope, parts);
    const why = editable.edit ? null : editable.why;
    if (why === "read_only_scope")
      return { code: "read_only_scope", anchor: b.anchor, scope: b.block.scope };
    const part = protectedSection(e, parts)
      ? "section_properties"
      : why === "protected_part"
        ? storyPart(b.story)
        : null;
    if (part !== null) return { code: "protected_part", anchor: b.anchor, part };
  }
  const broken = all ? reg.problems[0] : undefined;
  return broken === undefined
    ? null
    : { code: "unsafe_revision_shape", anchor: broken.anchor, shape: broken.shape };
}

function blocks(bound: BoundDoc): Map<AnchorId, { block: ViewBlock; prev: AnchorId | null }> {
  const out = new Map<AnchorId, { block: ViewBlock; prev: AnchorId | null }>();
  for (const s of bound.stories)
    s.story.blocks.forEach((block, i) => {
      const a = s.anchors[i];
      if (a !== undefined) out.set(a, { block, prev: i === 0 ? null : (s.anchors[i - 1] ?? null) });
    });
  return out;
}

const textOf = (b: ViewBlock): string => shownText(b.body);

/**
 * What a review did to the blocks a reader sees, as the effect the guard checks. A note it takes out or brings back
 * numbers the notes after it anew, so the texts name their notes as the guard does, not by number (anchors/note-names.ts).
 */
function effectOf(id: OpId, before: DocState, after: DocState): OpEffect {
  const from = bindAnchors(viewOf(before.doc), before.anchors);
  const to = bindAnchors(viewOf(after.doc), after.anchors);
  const [wasKey, nowKey] = keyedNotes(from, to);
  const [was, now] = [blocks(from), blocks(to)];
  const effect: {
    -readonly [K in keyof OpEffect]: OpEffect[K] extends readonly (infer E)[] ? E[] : OpEffect[K];
  } = {
    changed: [],
    inserted: [],
    deleted: [],
    revisions: [],
    comments: [],
    formatted: [],
    constructs: [],
    parts: [],
  };
  for (const [anchor, b] of was) {
    const a = now.get(anchor);
    if (a === undefined) {
      effect.deleted.push({ op: id, anchor, text: textOf(b.block) });
      continue;
    }
    const [had, has] = [wasKey(textOf(b.block)), nowKey(textOf(a.block))];
    if (had !== has || signature(a.block) !== signature(b.block))
      effect.changed.push({ op: id, anchor, before: had, after: has });
  }
  for (const [anchor, a] of now)
    if (!was.has(anchor))
      effect.inserted.push({ op: id, anchor, afterAnchor: a.prev, text: nowKey(textOf(a.block)) });
  const old = new Map(packageParts(before.doc).map((p) => [p.name, p.xml?.text]));
  for (const p of packageParts(after.doc))
    if (old.get(p.name) !== p.xml?.text) effect.parts.push(p.name);
  return effect;
}

/** The entries one review decides, or why it is refused; `index`, its place in its batch. */
function pickedFor(
  bound: BoundDoc,
  reg: Registry,
  op: ReviewRevisions,
  ctx: ApplyContext,
  index: number,
): RevisionEntry[] | RefusalReason {
  const own = (e: RevisionEntry): boolean =>
    e.author === ctx.stamp.author && e.date === ctx.stamp.date;
  const chosen = selected(reg, op, own);
  if (!Array.isArray(chosen)) return chosen;
  // "All" decides the rest and leaves a section change the policy protects, which the registry still lists.
  const picked =
    op.select.by === "all" ? chosen.filter((e) => !protectedSection(e, applyParts(ctx))) : chosen;
  const mine = picked.filter(own);
  if (mine.length > 0) return { code: "own_revision", revisions: mine.map((e) => e.key), ops: [] };
  if (picked.length === 0) return { code: "no_change", index, why: "nothing_to_review" };
  return refusalFor(bound, reg, picked, op.select.by === "all", applyParts(ctx)) ?? picked;
}

/** Each effect entry under the review whose revisions its block shows; the batch's first otherwise. */
function attributed(effect: OpEffect, byBlock: ReadonlyMap<AnchorId, OpId>, first: OpId): OpEffect {
  const of = (a: AnchorId | null): OpId => (a === null ? first : (byBlock.get(a) ?? first));
  return {
    ...effect,
    changed: effect.changed.map((c) => ({ ...c, op: of(c.anchor) })),
    deleted: effect.deleted.map((c) => ({ ...c, op: of(c.anchor) })),
    inserted: effect.inserted.map((c) => ({ ...c, op: of(c.afterAnchor) })),
  };
}

export type ReviewsDone =
  | {
      readonly ok: true;
      readonly next: DocState;
      readonly effect: OpEffect;
      readonly decisions: ReadonlyMap<OpId, readonly ReviewDecision[]>;
    }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number };

/**
 * A batch of reviews: each selection checked on its own, so a refusal names its review, then every acceptance in one
 * decision and every rejection in another. A save that accepts 211 changes decides once, not 211 times over the whole
 * document. A revision accepted and rejected in one batch is refused.
 */
export function applyReviews(
  state: DocState,
  ops: readonly { readonly op: ReviewRevisions; readonly id: OpId }[],
  ctx: ApplyContext,
): ReviewsDone {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const reg = registryOf(state);
  const picks: RevisionEntry[][] = [];
  for (const [k, n] of ops.entries()) {
    const p = pickedFor(bound, reg, n.op, ctx, k);
    if (!Array.isArray(p)) return { ok: false, reason: p, index: k };
    picks.push(p);
  }
  const owner = new Map<RevisionKey, number>();
  picks.forEach((p, k) => p.forEach((e) => owner.set(e.key, owner.get(e.key) ?? k)));
  const keysOf = (choice: "accept" | "reject"): RevisionKey[] => [
    ...new Set(picks.flatMap((p, k) => (ops[k]?.op.choice === choice ? p.map((e) => e.key) : []))),
  ];
  const accepted = new Set(keysOf("accept"));
  const both = picks.findIndex(
    (p, k) => ops[k]?.op.choice === "reject" && p.some((e) => accepted.has(e.key)),
  );
  if (both >= 0) {
    const issue = {
      path: `ops[${both}].select`,
      problem: "a change accepted and rejected in one call",
      expected: "one decision per change",
      didYouMean: null,
    };
    return { ok: false, reason: { code: "invalid_input", issues: [issue] }, index: both };
  }
  return decided(state, reg, ops, owner, [
    ["accept", [...accepted]],
    ["reject", keysOf("reject")],
  ]);
}

function decided(
  state: DocState,
  reg: Registry,
  ops: readonly { readonly op: ReviewRevisions; readonly id: OpId }[],
  owner: ReadonlyMap<RevisionKey, number>,
  passes: readonly (readonly ["accept" | "reject", readonly RevisionKey[]])[],
): ReviewsDone {
  const first = ops[0]?.id ?? (0 as OpId);
  const idOf = (key: RevisionKey): OpId => ops[owner.get(key) ?? 0]?.id ?? first;
  const decisions = new Map<OpId, ReviewDecision[]>(ops.map((o) => [o.id, []]));
  const d = decideAll(state, passes);
  if (!d.ok) {
    const reason: RefusalReason = {
      code: "unsafe_revision_shape",
      anchor: reg.byKey.get(d.key)?.anchor ?? null,
      shape: d.shape,
      rev: d.key,
    };
    return { ok: false, reason, index: owner.get(d.key) ?? 0 };
  }
  for (const e of d.decided)
    decisions.get(idOf(e.key))?.push({
      op: idOf(e.key),
      key: e.key,
      kind: e.kind,
      author: e.author,
      choice: ops[owner.get(e.key) ?? 0]?.op.choice ?? "accept",
      with: d.taken.get(e.key) ?? [],
      ...(d.raised.has(e.key) ? { raised: d.raised.get(e.key) ?? "" } : {}),
    });
  const byBlock = new Map<AnchorId, OpId>();
  for (const e of reg.entries)
    if (e.anchor !== null && owner.has(e.key) && !byBlock.has(e.anchor))
      byBlock.set(e.anchor, idOf(e.key));
  return {
    ok: true,
    next: d.state,
    effect: attributed(effectOf(first, state, d.state), byBlock, first),
    decisions,
  };
}

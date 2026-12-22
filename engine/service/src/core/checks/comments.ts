// The honesty check's comment half: comments are not revisions, so rejecting the turn's changes does not undo them.
// Instead every comment the base held is unchanged, except a thread this turn's own resolve marked done or its own
// delete took, and every new comment is one the turn's live operations declared, on the block they named.
import type { CheckContext, CheckStatement, DocState } from "@agentic-office/contracts";
import type { AnchorId, CommentKey } from "@agentic-office/types";
import { commentFacts, type CommentFact } from "../comments/threads.ts";
import { referredComments } from "../revisions/write/notes.ts";

const key = (id: string): CommentKey => `cmt:${id}` as CommentKey;

export function rootIn(facts: ReadonlyMap<string, CommentFact>, id: string): string {
  let at = id;
  const seen = new Set([at]);
  for (;;) {
    const up = facts.get(at)?.replyTo ?? null;
    if (up === null || seen.has(up)) return at;
    seen.add(up);
    at = up;
  }
}

function changedField(
  was: CommentFact,
  now: CommentFact,
): "text" | "author" | "date" | "thread" | null {
  if (was.text !== now.text) return "text";
  if (was.author !== now.author) return "author";
  if (was.date !== now.date) return "date";
  return was.replyTo === now.replyTo ? null : "thread";
}

/**
 * The base comments a write may take: each the draft names nowhere, which went with the block the
 * receipts declare deleted or with a deletion the turn's review accepted (revisions/write/notes.ts, commentPass).
 */
function taken(
  b: ReadonlyMap<string, CommentFact>,
  draft: DocState,
  decided: DocState,
  deleted: ReadonlySet<AnchorId>,
): Set<string> {
  const named = referredComments(draft.doc);
  const kept = commentFacts(decided);
  return new Set(
    [...b.values()]
      .filter((c) => !named.has(c.id))
      .filter((c) => kept?.has(c.id) === false || (c.on !== null && deleted.has(c.on)))
      .map((c) => c.id),
  );
}

/** Base comments: changed fields, and threads marked done, by block. */
function baseChanges(
  b: ReadonlyMap<string, CommentFact>,
  d: ReadonlyMap<string, CommentFact>,
  gone: ReadonlySet<string>,
  out: CheckStatement[],
): Map<AnchorId, Map<string, string[]>> {
  const flipped = new Map<AnchorId, Map<string, string[]>>();
  for (const [id, was] of b) {
    const now = d.get(id);
    if (now === undefined) {
      if (!gone.has(id))
        out.push({ kind: "honesty.comment_changed", comment: key(id), what: "removed" });
      continue;
    }
    const what = changedField(was, now);
    if (what !== null) out.push({ kind: "honesty.comment_changed", comment: key(id), what });
    else if (was.resolved !== now.resolved) {
      if (was.resolved || now.on === null)
        out.push({ kind: "honesty.comment_changed", comment: key(id), what: "resolved" });
      else {
        const roots = flipped.get(now.on) ?? new Map<string, string[]>();
        const root = rootIn(d, id);
        roots.set(root, [...(roots.get(root) ?? []), id]);
        flipped.set(now.on, roots);
      }
    }
  }
  return flipped;
}

/**
 * The turn's new comments, each one its live operations declared on its block. A block the turn deleted took its
 * comments: one declared there and found on another block went with its paragraph when it moved, and one found
 * nowhere is not missing.
 */
function newComments(
  b: ReadonlyMap<string, CommentFact>,
  d: ReadonlyMap<string, CommentFact>,
  ctx: CheckContext,
  deleted: ReadonlySet<AnchorId>,
  out: CheckStatement[],
): void {
  const pool = ctx.comments.filter((c) => c.action !== "resolve" && c.action !== "delete");
  for (const [id, now] of d) {
    if (b.has(id)) continue;
    const action = now.replyTo === null ? "add" : "reply";
    const is = (c: (typeof pool)[number]): boolean =>
      c.action === action && c.text === now.text && now.author === (ctx.commentsBy ?? ctx.stamp.author);
    const here = pool.findIndex((c) => is(c) && c.on === now.on);
    const at = here >= 0 ? here : pool.findIndex((c) => is(c) && deleted.has(c.on));
    if (at < 0) out.push({ kind: "honesty.comment_undeclared", comment: key(id) });
    else pool.splice(at, 1);
  }
  for (const c of pool)
    if (!deleted.has(c.on))
      out.push({ kind: "honesty.comment_missing", anchor: c.on, text: c.text });
}

/** The base threads gone from the draft that the turn's deletes declared, as many on each block as it declared there. */
function unthreaded(
  b: ReadonlyMap<string, CommentFact>,
  d: ReadonlyMap<string, CommentFact>,
  ctx: CheckContext,
): Set<string> {
  const allowed = new Map<AnchorId, number>();
  for (const c of ctx.comments)
    if (c.action === "delete") allowed.set(c.on, (allowed.get(c.on) ?? 0) + 1);
  const roots = new Set<string>();
  for (const [id, was] of b) {
    if (was.replyTo !== null || d.has(id) || was.on === null) continue;
    const left = allowed.get(was.on) ?? 0;
    if (left === 0) continue;
    allowed.set(was.on, left - 1);
    roots.add(id);
  }
  return new Set([...b.keys()].filter((id) => roots.has(rootIn(b, id)) && !d.has(id)));
}

/** `decided`: the base with the turn's review decisions applied (honesty.ts withDecisions). */
export function commentStatements(
  base: DocState,
  draft: DocState,
  ctx: CheckContext,
  decided: DocState,
): CheckStatement[] | null {
  const b = commentFacts(base);
  const d = commentFacts(draft);
  if (b === null || d === null) return null;
  const out: CheckStatement[] = [];
  const deleted = new Set(ctx.declared.filter((x) => x.text === null).map((x) => x.anchor));
  const gone = new Set([...taken(b, draft, decided, deleted), ...unthreaded(b, d, ctx)]);
  const flipped = baseChanges(b, d, gone, out);
  const resolves = new Map<AnchorId, number>();
  // A thread resolved on a block the turn took away went with its paragraph when it moved.
  let moved = 0;
  for (const c of ctx.comments)
    if (c.action === "resolve" && deleted.has(c.on)) moved += 1;
    else if (c.action === "resolve") resolves.set(c.on, (resolves.get(c.on) ?? 0) + 1);
  for (const [on, roots] of flipped) {
    const here = resolves.get(on) ?? 0;
    const allowed = here + Math.min(moved, Math.max(0, roots.size - here));
    moved -= allowed - here;
    if (roots.size > allowed)
      for (const ids of [...roots.values()].slice(allowed))
        for (const id of ids)
          out.push({ kind: "honesty.comment_changed", comment: key(id), what: "resolved" });
  }
  // A thread resolved on a block the turn deleted went with the block.
  for (const [on, n] of resolves)
    for (let k = flipped.get(on)?.size ?? 0; k < n && !deleted.has(on); k++)
      out.push({ kind: "honesty.comment_missing", anchor: on, text: "" });
  newComments(b, d, ctx, deleted, out);
  return out;
}

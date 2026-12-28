// Comment writes as the receipt and the turn statement name them: a unit on the block the thread is listed under,
// with the span the thread is on. Comments are not tracked changes and not block text changes.
import type { ChangedUnit, CommentEffect, DocState } from "@agentic-office/contracts";
import type { AnchorId, CommentKey, StoryScope, ToolActor } from "@agentic-office/types";
import { byAnchor, shownStories } from "../../core/checks/index.ts";
import { boundOf, commentFacts } from "../../core/comments/index.ts";
import { commentsListed } from "../../core/projection/index.ts";

type Written = Pick<CommentEffect, "action" | "on" | "id" | "text">;

/**
 * Each comment write as a unit on the block its thread is listed under, with the span the thread is on. A thread
 * deleted with its block is placed where `before` shows that block, since as nth 0 the turn's record would fail its
 * own schema.
 */
export function commentUnits(
  comments: readonly Written[],
  after: DocState,
  actor: ToolActor,
  before?: DocState,
): ChangedUnit[] {
  const shown = byAnchor(shownStories(after) ?? []);
  const was = byAnchor(before === undefined ? [] : (shownStories(before) ?? []));
  const bound = boundOf(after);
  const quoteOf = (on: AnchorId, id: string): string => {
    const at = bound?.at.get(on);
    const b = at === undefined ? undefined : bound?.stories[at.story]?.story.blocks[at.block];
    return b === undefined ? "" : (commentsListed(b.body).find((c) => c.id === id)?.quote ?? "");
  };
  return comments.map((c) => ({
    change: "comment",
    action: c.action,
    anchor: c.on,
    place: shown.get(c.on)?.place ?? was.get(c.on)?.place ?? { under: null, nth: 0 },
    comment: `cmt:${c.id}` as CommentKey,
    quote: quoteOf(c.on, c.id),
    text: c.text,
    actor,
  }));
}

/** The stories a batch's comment writes change: each commented block's, and the comments story. */
export function commentScopes(comments: readonly Written[], after: DocState): StoryScope[] {
  if (comments.length === 0) return [];
  const shown = byAnchor(shownStories(after) ?? []);
  return [
    "cmt",
    ...comments.flatMap((c) => {
      const scope = shown.get(c.on)?.scope;
      return scope === undefined ? [] : [scope];
    }),
  ];
}

/** The turn's net comment writes against its base: each new comment, and each one resolved, opened, reworded or deleted. */
export function netCommentUnits(base: DocState, draft: DocState, actor: ToolActor): ChangedUnit[] {
  const b = commentFacts(base) ?? new Map();
  const d = commentFacts(draft) ?? new Map();
  const written: Written[] = [];
  for (const [id, now] of d) {
    if (now.on === null) continue;
    const was = b.get(id);
    if (was === undefined)
      written.push({
        action: now.replyTo === null ? "add" : "reply",
        on: now.on,
        id,
        text: now.text,
      });
    else {
      if (now.replyTo === null && now.resolved !== was.resolved)
        written.push({ action: now.resolved ? "resolve" : "reopen", on: now.on, id, text: now.text });
      if (now.text !== was.text) written.push({ action: "reword", on: now.on, id, text: now.text });
    }
  }
  for (const [id, was] of b)
    if (was.on !== null && !d.has(id) && (was.replyTo === null || d.has(was.replyTo)))
      written.push({ action: "delete", on: was.on, id, text: was.text });
  return commentUnits(written, draft, actor, base);
}

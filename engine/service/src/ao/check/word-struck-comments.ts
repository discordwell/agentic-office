// Comments and replies whose range holds struck-out words alone: Word's usual view does not show them
// (core/comments/visible.ts). Those the change left so: a new one, and one whose thread got a new reply. One that stood
// before on words the change strikes stays on them, as Word leaves it: its marks are its author's.
import type { OpenDocument } from "@agentic-office/contracts";
import { rootOf } from "../../core/comments/threads.ts";
import { struckRanges } from "../../core/comments/visible.ts";
import { commentText } from "../../core/projection/blocks.ts";
import { readDocument, type CommentInfo, type WDoc } from "../../core/wml/index.ts";

export interface HiddenComment {
  /** The w:ids of the comment and of its replies. */
  readonly ids: readonly string[];
  /** The words of the one that is new. */
  readonly words: string;
  readonly reply: boolean;
}

/** A comment as another program keeps it that numbers them anew. */
const same = (doc: WDoc, c: CommentInfo): string => [c.author, c.date, commentText(doc, c.id)].join("|");

export function hiddenComments(was: OpenDocument, now: OpenDocument): HiddenComment[] {
  const doc = readDocument(now);
  const struck = struckRanges(doc);
  // One on words a pending move took goes with them when the move is accepted.
  const unseen = (id: string): boolean => struck.get(id)?.kept === null && struck.get(id)?.moved === false;
  if (![...doc.comments.keys()].some(unseen)) return [];
  const old = readDocument(was);
  const had = new Set([...old.comments.values()].map((c) => same(old, c)));
  return [...Map.groupBy(doc.comments.values(), (c) => rootOf(doc, c.id)).values()].flatMap((thread) => {
    // Word shows a thread where any one of its ranges has a living word.
    const hidden = thread.filter((c) => unseen(c.id));
    if (hidden.length < thread.length) return [];
    const fresh = thread.findLast((c) => !had.has(same(doc, c)));
    return fresh === undefined ? [] : [{ ids: thread.map((c) => c.id), words: commentText(doc, fresh.id), reply: fresh.replyTo !== null }];
  });
}

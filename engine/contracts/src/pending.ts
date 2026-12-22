// What a block carries beside its text: its pending changes and the comments on it.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { CommentKey, RevisionKey } from "@agentic-office/types";
import { RevisionKindSchema, type RevisionKind } from "./revisions.ts";
import { CommentKeySchema, opt, RevisionKeySchema } from "./schemas.ts";

export interface PendingChange {
  readonly key: RevisionKey;
  readonly kind: RevisionKind;
  readonly author: string;
  /** w:date as stored. */
  readonly date: string;
  readonly yours: boolean;
  readonly text: string;
  /** The first revision of the tracked change this one is part of, when that is another. */
  readonly change?: RevisionKey;
  /** The revisions no line lists that this change holds, so a decision of it decides them too. */
  readonly parts?: readonly RevisionKey[];
  /** Listed with this block for a paragraph deleted whole, or a table every row of which is deleted, before it. */
  readonly carried?: true;
  /**
   * A text block's own insertion: the offset in the block's text its words start at, so that words it shares with the
   * rest of the paragraph are known apart. Unset where they are not shown there as they stand. A deletion: the offset
   * its words stood at, which the text goes on from without them.
   */
  readonly at?: number;
  /** What a format change changes, as "left → centered · 11 pt → 14 pt". */
  readonly what?: string;
}
export interface ProjectedComment {
  readonly key: CommentKey;
  readonly author: string;
  readonly quote: string;
  readonly text: string;
  readonly replyTo: CommentKey | null;
  readonly resolved: boolean;
  /**
   * A thread on deleted words, its quote those words: `kept` is the one kept word beside them its range also takes in,
   * so that Word shows it; null when its range holds deleted words only, which Word does not show. `stays`: its
   * reference is in no deletion, so Accept of the deletion leaves it on `kept`.
   */
  readonly struck?: { readonly kept: string | null; readonly stays?: true };
  /** A comment ao set aside a change in: the file keeps the reviewer's date for it by its key, whatever its words. */
  readonly aside?: true;
  /** The document's own key, where `key` is the number ao's lines print. */
  readonly own?: CommentKey;
}
export const PendingChangeSchema: Schema<PendingChange> = z.strictObject({
  key: RevisionKeySchema,
  kind: RevisionKindSchema,
  author: z.string(),
  date: z.string(),
  yours: z.boolean(),
  text: z.string(),
  change: opt(RevisionKeySchema),
  parts: opt(z.array(RevisionKeySchema)),
  carried: opt(z.literal(true)),
  at: opt(z.number().int().min(0)),
  what: opt(z.string()),
});
export const ProjectedCommentSchema: Schema<ProjectedComment> = z.strictObject({
  key: CommentKeySchema,
  author: z.string(),
  quote: z.string(),
  text: z.string(),
  replyTo: z.nullable(CommentKeySchema),
  resolved: z.boolean(),
  struck: opt(z.strictObject({ kept: z.nullable(z.string()), stays: opt(z.literal(true)) })),
  aside: opt(z.literal(true)),
  own: opt(CommentKeySchema),
});

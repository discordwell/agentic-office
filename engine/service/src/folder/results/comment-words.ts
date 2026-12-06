// A comment write as its receipt line says it (results/lines.ts).
import type { CommentOp, DocOp } from "@agentic-office/types";

export const isCommentOp = (op: DocOp): op is CommentOp => op.op.endsWith("_comment");

export function commentWords(op: CommentOp): string {
  switch (op.op) {
    case "add_comment":
      return `comment on "${op.expect}": ${op.text}`;
    case "reply_comment":
      return `reply to "${op.comment}": ${op.text}`;
    case "resolve_comment":
      return `thread "${op.comment}" resolved`;
    case "delete_comment":
      return `thread "${op.comment}" deleted, with its replies`;
  }
}

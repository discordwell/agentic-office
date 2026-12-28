// A comment write as its receipt line says it (results/lines.ts).
import type { FolderBase } from "@agentic-office/contracts/folder";
import type { AddComment, CommentOp, DocOp } from "@agentic-office/types";

export const isCommentOp = (op: DocOp): op is CommentOp => op.op.endsWith("_comment");

/** The place of a new comment's words among those its line holds them at; a row's line counts along all its cells. */
function placeOf(base: FolderBase, op: AddComment): string {
  if (op.occurrence === undefined) return "";
  const block = base.blocks.get(op.anchor)?.block;
  const cell = block !== undefined && "text" in block && block.inCell !== null;
  return ` #${op.occurrence}${cell ? " of its cell's paragraph" : ""}`;
}

export function commentWords(base: FolderBase, op: CommentOp): string {
  switch (op.op) {
    case "add_comment":
      return `comment on "${op.expect}"${placeOf(base, op)}: ${op.text}`;
    case "reply_comment":
      return `reply to "${op.comment}": ${op.text}`;
    case "resolve_comment":
      return `thread "${op.comment}" ${op.reopen === true ? "open again" : "resolved"}`;
    case "delete_comment":
      return `thread "${op.comment}" deleted, with its replies`;
    case "reword_comment":
      return `comment reworded: ${op.text}`;
  }
}

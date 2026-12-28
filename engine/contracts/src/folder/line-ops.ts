// The operations that edits of the folder's lines make in every session: words, blocks, looks, comments and decisions on
// tracked changes. ao's own session says more (host/session.ts).
import type { DocOp } from "@agentic-office/types";

export const LINE_OPS: ReadonlySet<DocOp["op"]> = new Set([
  "replace_text",
  "insert_blocks",
  "delete_blocks",
  "revert_ops",
  "review_revisions",
  "add_comment",
  "reply_comment",
  "resolve_comment",
  "set_style",
  "set_list",
  "format_runs",
  "set_paragraph",
  "set_table",
]);

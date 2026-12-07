// The operations each write tool's parser builds. A save writes only what the paired arm's tools can send.
import type { DocOp } from "@agentic-office/types";
import type { WriteTool } from "../core.ts";

export const OPS_BY_TOOL: { readonly [T in WriteTool]?: readonly DocOp["op"][] } = {
  "doc.edit": ["replace_text"],
  "doc.insert": ["insert_blocks"],
  "doc.delete": ["delete_blocks"],
  "doc.revert": ["revert_ops"],
  "doc.format": ["set_style", "set_list", "format_runs", "set_paragraph", "set_table"],
  "doc.comment": ["add_comment", "reply_comment", "resolve_comment"],
  "doc.review": ["review_revisions"],
  "doc.fill": ["fill_slot", "replace_text"],
};

/**
 * Operations a tool sends that no line of the folder can say yet. fill_slot names a control by its tag, and the folder
 * prints a control as ⟦control "words"⟧ with no tag, so a changed control stays read_only_changed unless
 * the base carries each control's tag (FolderBase.slots, which a switch adding fill_slot asks for: ao does). set_table
 * is a table style named in the [ ] before a table's ⟦table⟧ line, and a cell's fill and merge in its row line.
 */
export const NO_LINE_FORM: ReadonlySet<DocOp["op"]> = new Set(["fill_slot"]);

/** FolderSwitches.expressible for an arm that serves these tools, read tools included. */
export function expressibleOver(tools: readonly string[]): ReadonlySet<DocOp["op"]> {
  return new Set(
    tools
      .flatMap((tool) =>
        Object.hasOwn(OPS_BY_TOOL, tool) ? (OPS_BY_TOOL[tool as WriteTool] ?? []) : [],
      )
      .filter((op) => !NO_LINE_FORM.has(op)),
  );
}

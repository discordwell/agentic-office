// The words a new line's block takes, and what the save says of a number typed with them.
import type { AnchorId } from "@agentic-office/types";
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderNote } from "@agentic-office/contracts/folder";
import type { BaseView } from "./base.ts";
import type { BlockLine } from "./line.ts";
import { kindOfLabel, withoutTypedLabel } from "./lists.ts";
import type { Entry } from "./seq.ts";

/** Whether the document computes a number or bullet for the block a new line copies. */
export function computes(view: BaseView, like: AnchorId | null): boolean {
  const model = like === null ? undefined : view.entries.get(like)?.block;
  return model !== undefined && "list" in model && (model.list?.label ?? "") !== "";
}

/** Whether a line's ⟨label⟩ is the one it had where it came from, which nobody typed. */
const ownLabel = (line: BlockLine, e: Entry | undefined): boolean => {
  const was = e?.from?.line;
  return was?.kind === "block" && was.label === line.label;
};

/**
 * A new line's text; a typed label is dropped, and noted, where the block it copies has a `computed` one. An item
 * line's typed label was read already (lists.ts readLists): what is left of it, "J. Patel", is words. The ⟨label⟩ of a
 * heading or an item is no word of it.
 */
export function newTokens(
  line: BlockLine,
  e: Entry | undefined,
  computed: boolean,
): { readonly tokens: InlineToken[]; readonly notes: readonly FolderNote[] } {
  const { at, marker } = line;
  const label = ownLabel(line, e) ? null : line.label;
  const inList = marker?.m === "heading" || marker?.m === "item";
  const shown = marker?.m === "heading" || kindOfLabel(label) === "number" ? label : null;
  const notes: FolderNote[] =
    inList && shown !== null ? [{ note: "label_computed", at, typed: shown, now: null }] : [];
  const typed = marker === null || marker.m === "item" ? null : withoutTypedLabel(line.text);
  if (computed && (line.label !== null || typed !== null)) {
    if (notes.length === 0 && (label !== null || typed !== null))
      notes.push({ note: "label_dropped", at });
    return { tokens: typed?.text ?? [...line.text], notes };
  }
  const words: InlineToken[] =
    line.label === null || inList
      ? []
      : [{ t: "text", text: `⟨${line.label}⟩ `, marks: [] }];
  return { tokens: [...words, ...line.text], notes };
}

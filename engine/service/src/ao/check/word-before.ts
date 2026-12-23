// A Word file as it was before the changes it records: the text that whoever made them started from.
import type { OpenDocument } from "@agentic-office/contracts";
import { counter } from "../../core/anchors/counter.ts";
import { mintInitialAnchors } from "../../core/anchors/index.ts";
import { revisionsOf } from "../../core/index.ts";
import { decideRevisions } from "../../core/revisions/write/index.ts";

/** Null where it records none, or one that nothing can take back. */
export function beforeChanges(doc: OpenDocument): OpenDocument | null {
  const keys = [...new Set(revisionsOf(doc).entries.map((e) => e.key))];
  if (keys.length === 0) return null;
  const back = decideRevisions({ doc, anchors: mintInitialAnchors(doc, counter()) }, keys, "reject");
  return back.ok ? back.state.doc : null;
}

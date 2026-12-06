// What a save's decisions did, for the read-back: the reviews' batch receipt names each block their decisions changed.
// A reject changes its line, which the agent left as it was, so such a line reads back as the decision's text; a row
// whose cell it changed, and a block it added or took out, are left out.
import type { Applied } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";

/** A decided block's match text before its decisions and after them. */
export interface DecidedText {
  readonly before: string;
  readonly after: string;
}

export interface Decided {
  /** Each block on a line of its own that a decision changed, by its anchor. */
  readonly texts: ReadonlyMap<string, DecidedText>;
  /** The lines left out of the compare on both sides. */
  readonly lines: ReadonlySet<string>;
}

/** `lineOf`: the anchor of the line a block shows on, a cell's paragraph by its row's. */
export function decidedOf(
  receipts: readonly Applied[],
  lineOf: (anchor: AnchorId) => AnchorId,
): Decided {
  const texts = new Map<string, DecidedText>();
  const lines = new Set<string>();
  for (const r of receipts) {
    if (!r.asked.some((a) => a.kind === "review_revisions")) continue;
    for (const u of r.changed) {
      if (u.change !== "text" && u.change !== "inserted" && u.change !== "deleted") continue;
      const line = lineOf(u.anchor);
      if (u.change !== "text" || line !== u.anchor) lines.add(line);
      else texts.set(line, { before: texts.get(line)?.before ?? u.before, after: u.after });
    }
  }
  for (const l of lines) texts.delete(l);
  return { texts, lines };
}

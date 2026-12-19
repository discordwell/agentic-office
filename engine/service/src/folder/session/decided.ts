// What a save's decisions did, for the read-back: the reviews' batch receipt names each block their decisions changed.
// A reject changes its line, which the agent left as it was, so such a line reads back as the decision's text; a row
// whose cell it changed, and a block it added or took out, are left out. A decision the save's text follows on its
// line (plan/decided.ts) leaves the line as the agent wrote it, which reads back so; a comment written after the
// decisions (plan/restored.ts) leaves the line's text as they left it.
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
  const edited = new Set<string>();
  for (const r of receipts) {
    const review = r.asked.some((a) => a.kind === "review_revisions");
    for (const u of r.changed) {
      const line = lineOf(u.anchor);
      if (!review) {
        if (u.change !== "comment" && (texts.has(line) || lines.has(line))) edited.add(line);
      } else if (u.change === "text" && line === u.anchor)
        texts.set(line, { before: texts.get(line)?.before ?? u.before, after: u.after });
      else if (u.change === "text" || u.change === "inserted" || u.change === "deleted")
        lines.add(line);
    }
  }
  for (const l of lines) texts.delete(l);
  for (const l of edited) {
    texts.delete(l);
    lines.delete(l);
  }
  return { texts, lines };
}

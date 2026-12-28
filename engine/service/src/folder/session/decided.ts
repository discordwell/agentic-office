// What a save's decisions did, for the read-back: the reviews' batch receipt names each block their decisions changed.
// A reject changes its line, which the agent left as it was, so such a line reads back as the decision's text; a row
// whose cell it changed, and a block it added or took out, are left out. A decision the save's text follows on its
// line (plan/decided.ts) leaves the line as the agent wrote it, which reads back so; a comment written after the
// decisions (plan/restored.ts) leaves the line's text as they left it. A line the save moves after its decision reads at
// its new place as the decision's text too, where the agent left its words as they were (textOf). The reject of a format change leaves the text and
// takes the look back, which the receipt's changed blocks do not name: its line is the one the base lists it under.
import type { Applied, ProjectedBlock } from "@agentic-office/contracts";
import type { FolderBase } from "@agentic-office/contracts/folder";
import type { AnchorId, RevisionKey } from "@agentic-office/types";
import { ownChanges } from "../docx/render/changes.ts";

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

/** Each change the folder lists, with the block of the base it stands under, by the change's key. */
function listing(base: FolderBase): Map<RevisionKey, { block: ProjectedBlock; look: boolean }> {
  const out = new Map<RevisionKey, { block: ProjectedBlock; look: boolean }>();
  for (const { block } of base.blocks.values())
    for (const p of ownChanges(block))
      out.set(p.key, { block, look: p.kind !== "insertion" && p.kind !== "deletion" });
  return out;
}

const shownIn = (block: ProjectedBlock | undefined): readonly AnchorId[] =>
  block?.kind === "row" ? block.cells.flat() : [];

/** `lineOf`: the anchor of the line a block shows on, a cell's paragraph by its row's. */
export function decidedOf(
  receipts: readonly Applied[],
  lineOf: (anchor: AnchorId) => AnchorId,
  base: FolderBase,
): Decided {
  const texts = new Map<string, DecidedText>();
  const lines = new Set<string>();
  // The text the batches so far leave on a line, and the lines whose look alone a decision so far takes back.
  const now = new Map<string, string>();
  const looks = new Set<string>();
  const under = receipts.some((r) => r.decisions.length > 0) ? listing(base) : new Map<never, never>();
  for (const r of receipts) {
    const review = r.asked.some((a) => a.kind === "review_revisions");
    for (const d of r.decisions) {
      // The words an accepted merge took into the cell above now show on that cell's row, which it changed too.
      if (d.raised !== undefined) for (const a of shownIn(under.get(d.key)?.block)) lines.add(lineOf(a));
      const change = d.choice === "reject" ? under.get(d.key) : undefined;
      if (change === undefined) continue;
      const { block, look } = change;
      const line = lineOf(block.anchor);
      if (look) looks.add(line);
      // A change of a table's columns stands in its rows, whose lines are as wide as those leave them.
      if (block.kind === "table") for (const { block: b } of base.blocks.values()) if (b.kind === "row" && b.table === block.anchor) lines.add(b.anchor);
      if (line !== block.anchor || !("text" in block)) lines.add(line);
      else if (!texts.has(line)) {
        const text = now.get(line) ?? block.text;
        texts.set(line, { before: text, after: text });
      }
    }
    for (const u of r.changed) {
      const line = lineOf(u.anchor);
      const own = u.change === "text" && line === u.anchor ? u : null;
      if (own !== null) now.set(line, own.after);
      if (review && own !== null)
        texts.set(line, { before: texts.get(line)?.before ?? own.before, after: own.after });
      else if (review && (u.change === "text" || u.change === "inserted" || u.change === "deleted"))
        lines.add(line);
      else if (!review && u.change !== "comment" && !(u.change === "deleted" && line === u.anchor)) {
        // Written after the decision, the line reads as the agent wrote it, but for the look a decision takes back.
        const text = now.get(line);
        if (!looks.has(line)) {
          texts.delete(line);
          lines.delete(line);
        } else if (text !== undefined) texts.set(line, { before: text, after: text });
      }
    }
  }
  for (const l of lines) texts.delete(l);
  return { texts, lines };
}

/**
 * The decision's text of the line that shows block `now`, which the agent wrote under `wrote`: the block's own, or, of
 * a line that moved, its old block's where the line still has the words it had (`held`).
 */
export function textOf(
  texts: ReadonlyMap<string, DecidedText> | undefined,
  wrote: string,
  now: string,
  held: (before: string) => boolean,
): DecidedText | undefined {
  const own = texts?.get(now);
  const old = wrote === now ? undefined : texts?.get(wrote);
  return own ?? (old !== undefined && held(old.before) ? old : undefined);
}

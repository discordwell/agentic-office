// A hit the own write made elsewhere, such as "Seniors on a" in "Seniors on also", is not where the model read it.
import type { AnchorId, DocOp, DraftRev } from "@agentic-office/types";
import { byAnchor, shownStories } from "../../core/checks/index.ts";
import { expectSpans, wordRegions, type Region } from "../../core/ops/index.ts";
import type { WordView } from "./types.ts";

interface Span {
  readonly from: number;
  readonly to: number;
}

/** The quotes an op sends of a block's text. */
const quotesOf = (op: DocOp, anchor: AnchorId): string[] =>
  op.op === "replace_text" || (op.op === "format_runs" && op.expect !== undefined)
    ? op.anchor === anchor
      ? [op.expect ?? ""]
      : []
    : op.op === "delete_blocks"
      ? op.targets.flatMap((t) => (t.anchor === anchor ? [t.expect] : []))
      : [];

/** The block's text at draft `base`: its text before the first later draft that changed it, else its text now. */
function textAt(view: WordView, base: DraftRev, anchor: AnchorId, now: string): string {
  for (const h of view.history) {
    if (h.draft <= base) continue;
    const before = h.changed.find((c) => c.target === anchor)?.before;
    if (before !== undefined) return before;
  }
  return now;
}

/** Where a span of the older text lies in the newer one, or null when a region touches its inside. */
function moved(regions: readonly Region[], span: Span): Span | null {
  let shift = 0;
  for (const r of regions) {
    const inside =
      r.from === r.to
        ? r.from > span.from && r.from < span.to
        : r.from < span.to && r.to > span.from;
    if (inside) return null;
    if (r.to <= span.from) shift += r.text.length - (r.to - r.from);
  }
  return { from: span.from + shift, to: span.to + shift };
}

/** The base held the quote, and the text now holds it at exactly those places, none of them changed since. */
function holds(was: string, now: string, quote: string): boolean {
  // An empty expect names an empty block (replace.ts pickSpan).
  if (quote === "") return was === "" && now === "";
  const regions = wordRegions(was, 0, now, true);
  const then = expectSpans(was, quote, false).map((s) => moved(regions, s));
  const spans = expectSpans(now, quote, false);
  return (
    then.length > 0 &&
    then.length === spans.length &&
    then.every((s, k) => s !== null && s.from === spans[k]?.from && s.to === spans[k]?.to)
  );
}

/** Only this turn's own ops changed `anchor` since `base`, and every quote of it holds where the base held it. */
export function ownSince(
  view: WordView,
  base: DraftRev,
  anchor: AnchorId,
  ops: readonly DocOp[],
): boolean {
  const own = view.history.every(
    (h) =>
      h.draft <= base || h.changed.every((c) => c.target !== anchor || c.by.kind === "your_op"),
  );
  const quotes = ops.flatMap((op) => quotesOf(op, anchor));
  const now = byAnchor(shownStories(view.state.doc) ?? []).get(anchor)?.text ?? "";
  const was = textAt(view, base, anchor, now);
  return own && quotes.length > 0 && quotes.every((q) => holds(was, now, q));
}

// Two construct writes in one block of one batch that cannot be written together. New wrappers' tags must nest, and a
// link holds no link, as wrap.ts refuses one around a link already there. A new or unwrapped control's token is
// declared from its words as the batch found them, so no note, fill or other such control may change those words.
import type { RefusalReason } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { filledAt } from "./fill.ts";
import type { ConstructPlan } from "./resolve.ts";
import type { WrapPlan } from "./wrap.ts";

interface Span {
  readonly from: number;
  readonly to: number;
}
const meets = (x: Span, y: Span): boolean => x.from < y.to && y.from < x.to;
const holds = (x: Span, y: Span): boolean => x.from <= y.from && y.to <= x.to;
/** A new control, or one unwrapped: its words become one ⟦control⟧ token, or stop being one. */
const rewraps = (p: WrapPlan): boolean =>
  p.action.do === "wrap_control" || p.action.do === "unwrap_control";

function clashes(a: WrapPlan, b: ConstructPlan): boolean {
  const anchor = a.words.target.anchor;
  const span = a.words.span;
  if (b.k === "wrap") {
    if (b.words.target.anchor !== anchor || !meets(span, b.words.span)) return false;
    const nested = holds(span, b.words.span) || holds(b.words.span, span);
    const links = [a, b].every((p) => ["wrap_link", "link_words"].includes(p.action.do));
    return !nested || links || (rewraps(a) && rewraps(b));
  }
  if (!rewraps(a)) return false;
  if (b.k === "note") {
    const at = b.words.span.to;
    return b.words.target.anchor === anchor && span.from < at && at < span.to;
  }
  if (b.k !== "fill") return false;
  const atoms = a.words.layout.segments.filter((s) => s.k === "atom" && holds(span, s));
  return b.items.some((i) => {
    const at = filledAt(i);
    return (
      i.target.anchor === anchor &&
      atoms.some((s) => s.k === "atom" && s.first <= at && at <= s.last)
    );
  });
}

/** Two writes of one chart, or of two that read one workbook: each is made whole from what the file has. */
function sameChart(plans: readonly ConstructPlan[]): RefusalReason | null {
  const parts = new Map<PartName, number>();
  for (const p of plans) {
    if (p.k !== "chart") continue;
    for (const part of [p.part, ...(p.book === null ? [] : [p.book])]) {
      const first = parts.get(part);
      if (first !== undefined) return { code: "batch_overlap", first, second: p.index, anchor: p.target.anchor };
      parts.set(part, p.index);
    }
  }
  return null;
}

/** The first two construct writes that clash in one block, as batch_overlap: each goes in its own call. */
export function constructClash(plans: readonly ConstructPlan[]): RefusalReason | null {
  const charts = sameChart(plans);
  if (charts !== null) return charts;
  for (const a of plans) {
    if (a.k !== "wrap") continue;
    const b = plans.find((x) => x !== a && clashes(a, x));
    if (b !== undefined)
      return {
        code: "batch_overlap",
        first: Math.min(a.index, b.index),
        second: Math.max(a.index, b.index),
        anchor: a.words.target.anchor,
      };
  }
  return null;
}

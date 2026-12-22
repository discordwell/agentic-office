// The words a construct op names, found as replace_text finds them (ops/replace.ts pickSpan): the block, its layout,
// and the span of `expect` in its match text. A span that cuts a ⟦…⟧ token is refused, typed.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { SpanRef } from "@agentic-office/types";
import { layoutOf, type Layout } from "../ops/layout.ts";
import { pickSpan } from "../ops/replace.ts";
import {
  found,
  locateTarget,
  refuse,
  textParagraph,
  type Context,
  type Found,
  type Target,
} from "../ops/targets.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import type { Named, Piece, WPara } from "../wml/index.ts";

export interface Words {
  readonly target: Target;
  readonly para: WPara;
  readonly n: Named;
  readonly layout: Layout;
  readonly span: { readonly from: number; readonly to: number };
  readonly notes: readonly ReceiptNote[];
}

export function issue(
  path: string,
  problem: string,
  expected: string,
  didYouMean: string | null = null,
): RefusalReason {
  return { code: "invalid_input", issues: [{ path, problem, expected, didYouMean }] };
}

/** The story's named part a block's paragraph is in. */
export function namedOf(c: Context, t: Target): Named | undefined {
  return c.wdoc.stories.find((x) => x.scope === t.block.scope)?.named;
}

/** The layout of a target's paragraph, or a core fault when its text is not the projection's. */
export function layoutAt(c: Context, t: Target, para: WPara): Found<{ n: Named; layout: Layout }> {
  const n = namedOf(c, t);
  const layout = n === undefined ? null : layoutOf(para, c.wdoc, (el) => n.name[el] === "w:t");
  if (n === undefined || layout === null)
    return refuse({ code: "core_fault", guard: "post_write_check", id: `layout ${t.anchor}` });
  return found({ n, layout });
}

/** The words of a span op, in a text block the op may write, or the refusal. `path`: "ops[i]". */
export function resolveWords(c: Context, op: SpanRef, index: number, path: string): Found<Words> {
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const t = located.value;
  const para = textParagraph(c, t);
  if (!para.ok) return para;
  const shape = unsafeShape(c.state, t.anchor);
  if (shape !== null) return refuse(shape);
  const laid = layoutAt(c, t, para.value);
  if (!laid.ok) return laid;
  const { n, layout } = laid.value;
  if (op.exact === true ? op.expect === "" : op.expect.trim() === "")
    return refuse(issue(`${path}.expect`, "empty", "the words in that block, copied from a read"));
  const picked = pickSpan(op, index, t, layout.text);
  if (!picked.ok) return picked;
  const { span, notes } = picked.value;
  const cut = layout.segments.find(
    (s) => s.k === "atom" && [span.from, span.to].some((x) => x > s.from && x < s.to),
  );
  if (cut?.k === "atom")
    return refuse(
      issue(`${path}.expect`, `it cuts ${cut.token}`, "words that hold whole ⟦…⟧ tokens or none"),
    );
  return found({ target: t, para: para.value, n, layout, span, notes });
}

/** The words pieces hold as plain text, those of links and controls in them left out. */
export const wordsOf = (pieces: readonly Piece[]): string =>
  pieces.map((p) => (p.k === "text" ? p.text : "")).join("");

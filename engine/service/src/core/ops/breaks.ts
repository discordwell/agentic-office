// The paragraph break in doc.edit, a bare ¶ in the line's notation. In expect it names the end of
// the block and the start of the next paragraph of its container, so a replacement that drops it joins the two, as
// Word joins them on Delete: the first paragraph's mark goes, and the second keeps its properties (merges.ts). In
// new text it splits the block there, each new mark marked inserted (revisions/write/breaks.ts). Under tracking the
// line shows a pending join as its two blocks, the first listing the paragraph break deletion, as Word's markup shows
// them until Accept.
import type { RefusalReason } from "@agentic-office/contracts";
import type { OpId } from "@agentic-office/types";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { paragraphSplices } from "../revisions/write/paragraph.ts";
import type { WDoc, WPara } from "../wml/index.ts";
import { TOKEN } from "../xml/index.ts";
import { applyRegions, PARAGRAPH_BREAK, type Region } from "./diff.ts";
import type { FieldCopy } from "./field-copy.ts";
import { layoutOf, type CharSeg, type Layout, type Segment, type TextSeg } from "./layout.ts";
import { notEditable, ownBy, pendingChange, type Context, type Target } from "./targets.ts";
import { markFor, partOf, type Writer } from "./writer.ts";

/** The paragraph a break in expect reaches into, and both paragraphs' own layouts. */
export interface Joined {
  readonly target: Target;
  readonly para: WPara;
  readonly layout: Layout;
  readonly first: Layout;
}

const shifted = (s: Segment, by: number): Segment => ({ ...s, from: s.from + by, to: s.to + by });

/** The block's text with the next paragraph's after a break, when the next block is a paragraph of its container. */
export function across(
  c: Context,
  t: Target,
  para: WPara,
  layout: Layout,
): { readonly layout: Layout; readonly joined: Joined } | null {
  const block = t.story.story.blocks[t.index + 1];
  const anchor = t.story.anchors[t.index + 1];
  const n = c.wdoc.stories.find((s) => s.scope === t.block.scope)?.named;
  if (block?.source.k !== "p" || block.body.k !== "text" || anchor === undefined || n === undefined)
    return null;
  const next = block.source.para;
  if (n.t.parent[next.at] !== n.t.parent[para.at]) return null;
  const target: Target = { anchor, story: t.story, index: t.index + 1, block };
  if (notEditable(c, target) !== null || unsafeShape(c.state, anchor) !== null) return null;
  const own = layoutOf(next, c.wdoc, (el) => n.name[el] === "w:t");
  if (own === null) return null;
  const at = layout.text.length + PARAGRAPH_BREAK.length;
  return {
    layout: {
      text: `${layout.text}${PARAGRAPH_BREAK}${own.text}`,
      segments: [...layout.segments, ...own.segments.map((s) => shifted(s, at))],
    },
    joined: { target, para: next, layout: own, first: layout },
  };
}

const issue = (index: number, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].replace`, problem, expected, didYouMean: null }],
});

/** Another author's insertion with text on both sides of offset p: a break there would part it across paragraphs. */
function theirsAround(c: Context, t: Target, layout: Layout, p: number): RefusalReason | null {
  const own = ownBy(c.stamp);
  const shown = layout.segments.filter(
    (s): s is TextSeg | CharSeg => s.k === "text" || s.k === "char",
  );
  for (const s of shown) {
    const theirs = s.leaf.revs.find((r) => !own(r));
    if (theirs === undefined || s.from >= p) continue;
    if (shown.some((x) => x.to > p && x.leaf.revs.some((r) => r.at === theirs.at)))
      return {
        code: "overlaps_foreign_revision",
        anchor: t.anchor,
        revision: pendingChange(theirs, layout.text.slice(s.from, s.to)),
      };
  }
  return null;
}

/**
 * What a replacement with paragraph breaks may not do: join and split in one edit, split a paragraph written as
 * `<w:p/>`, or split another author's insertion across two paragraphs (their change would have to change).
 */
export function breakProblem(
  c: Context,
  t: Target,
  para: WPara,
  layout: Layout,
  regions: readonly Region[],
  joined: Joined | null,
  index: number,
): RefusalReason | null {
  const splits = regions.filter((r) => r.text.includes(PARAGRAPH_BREAK));
  if (joined !== null && splits.length > 0)
    return issue(
      index,
      "it both joins this block to the next and splits it",
      "one join or one split in a call",
    );
  if (joined !== null || splits.length === 0) return null;
  const n = c.wdoc.stories.find((s) => s.scope === t.block.scope)?.named;
  if (n?.t.kind[para.at] === TOKEN.empty)
    return issue(
      index,
      "a break in a paragraph that holds nothing",
      "doc.insert, which adds paragraphs",
    );
  for (const r of splits) {
    const problem = theirsAround(c, t, layout, r.to);
    if (problem !== null) return problem;
  }
  return null;
}

/** True when a region removes the break between the two paragraphs. */
function joinsBreak(regions: readonly Region[], j: Joined): boolean {
  const at = j.first.text.length;
  return regions.some((r) => r.from <= at && r.to >= at + PARAGRAPH_BREAK.length);
}

/** The texts of the paragraphs a replacement leaves where its new text has breaks: the block's, then each new one's. */
export function paragraphsAfter(text: string, regions: readonly Region[]): string[] {
  const out = [""];
  let at = 0;
  const add = (s: string): void => {
    out[out.length - 1] = `${out.at(-1) ?? ""}${s}`;
  };
  for (const r of regions) {
    add(text.slice(at, r.from));
    r.text.split(PARAGRAPH_BREAK).forEach((part, k) => {
      if (k > 0) out.push("");
      add(part);
    });
    at = r.to;
  }
  add(text.slice(at));
  return out;
}

/** The regions of a joined edit, each in the paragraph it falls in; a region over the break leaves its text in the first. */
function regionsOf(regions: readonly Region[], j: Joined): { first: Region[]; next: Region[] } {
  const at = j.first.text.length;
  const skip = at + PARAGRAPH_BREAK.length;
  const first: Region[] = [];
  const next: Region[] = [];
  for (const r of regions) {
    if (r.to <= at) first.push(r);
    else if (r.from >= skip) next.push({ ...r, from: r.from - skip, to: r.to - skip });
    else {
      first.push({ ...r, to: at });
      if (r.to > skip) next.push({ from: 0, to: r.to - skip, text: "" });
    }
  }
  return { first, next };
}

/**
 * A replacement across the break written into both paragraphs, the first's mark deleted when the break goes. In
 * direct mode the two are one block once the mark's deletion is accepted: the first's anchor names it, with both
 * texts, and the second's retires (apply.ts, directDeleted).
 */
export function writeJoined(
  w: Writer,
  wdoc: WDoc,
  plan: {
    readonly op: OpId;
    readonly target: Target;
    readonly para: WPara;
    readonly regions: readonly Region[];
    readonly copies?: ReadonlyMap<string, FieldCopy>;
  },
  j: Joined,
): void {
  const part = partOf(w, wdoc, plan.target.story.story.part);
  const own = ownBy(w.ctx.stamp);
  const direct = w.ctx.mode === "direct";
  const copies = plan.copies ?? new Map<string, string>();
  const { first, next } = regionsOf(plan.regions, j);
  const a = applyRegions(j.first.text, first);
  const b = applyRegions(j.layout.text, next);
  const join = joinsBreak(plan.regions, j);
  part.splices.push(
    ...paragraphSplices(
      { n: part.n, para: plan.para, layout: j.first, regions: first, own, copies, direct },
      w.ids,
      w.ctx.stamp,
    ),
    ...paragraphSplices(
      { n: part.n, para: j.para, layout: j.layout, regions: next, own, copies, direct },
      w.ids,
      w.ctx.stamp,
    ),
  );
  w.written.add(plan.target.anchor);
  w.written.add(j.target.anchor);
  if (join) markFor(w, plan.target.story.story.part, plan.para.at, "del", plan.op);
  const op = plan.op;
  if (join && w.ctx.mode === "direct") {
    w.effect.changed.push({
      op,
      anchor: plan.target.anchor,
      before: j.first.text,
      after: `${a}${b}`,
    });
    w.directDeleted.push({ op, anchor: j.target.anchor, text: j.layout.text });
    return;
  }
  w.effect.changed.push({ op, anchor: plan.target.anchor, before: j.first.text, after: a });
  w.effect.changed.push({ op, anchor: j.target.anchor, before: j.layout.text, after: b });
}

// The pictures' half of the construct check: Word keeps no revision of an alt text, a size, another picture in the same
// frame or a chart's figures, so each block's are compared between base and draft, where it shows the same pictures in both, and every
// difference must be one a live op declared.
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId, PartName } from "@agentic-office/types";
import { AnchorMapMismatch, bindAnchors, type BoundStory } from "../anchors/bind.ts";
import { drawsAny, picturesOf } from "../constructs/alt.ts";
import { chartPartOf } from "../constructs/chart.ts";
import { keptByRun } from "../kept.ts";
import { relationshipsOf, samePart } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { frameOf, imageIdOf } from "../wml/frames.ts";
import type { Named } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";

interface Shown {
  readonly label: string;
  /** Its alt text, its size, its file by its part, and the markup that draws it in its frame. */
  readonly rest: string;
  /** The part of the chart it is; null for any other. */
  readonly chart: PartName | null;
}

function lookOf(state: DocState, part: PartName, n: Named, el: number, alt: string): Omit<Shown, "label"> {
  const f = frameOf(n, el);
  if (f === null) return { rest: alt, chart: null };
  const id = imageIdOf(n, f);
  const file = id === null ? "" : (relationshipsOf(state.doc, part).find((r) => r.id === id)?.part ?? "");
  const cuts = (f.k === "vml" ? [f.image] : [f.crop, ...f.effects]).flatMap((x) => {
    const r = x < 0 ? null : elementRange(n.t, x);
    return r === null ? [] : [n.t.source.slice(r.from, r.to)];
  });
  return { rest: JSON.stringify([alt, f.width, f.height, file, cuts]), chart: chartPartOf(state.doc, part, n, f) };
}

type Pictured = readonly [AnchorId, ReturnType<typeof picturesOf>];
const picturedBy = keptByRun<readonly Pictured[]>();

const picturedFrom = (s: BoundStory, from: number, to: number): Pictured[] =>
  s.story.blocks.slice(from, to).flatMap((b, i): Pictured[] => {
    const [anchor, pictures] = [s.anchors[from + i], picturesOf(b.source)];
    return anchor === undefined || pictures.length === 0 ? [] : [[anchor, pictures]];
  });

function picturesShown(state: DocState): Map<AnchorId, readonly Shown[]> {
  const out = new Map<AnchorId, readonly Shown[]>();
  try {
    const bound = bindAnchors(viewOf(state.doc), state.anchors);
    for (const s of bound.stories) {
      const n = bound.view.wdoc.stories.find((x) => x.scope === s.story.scope)?.named;
      if (n === undefined || !drawsAny(n)) continue;
      for (const [anchor, pictures] of [...picturedBy(s.story.blocks, [s.anchors], [], (from, to) => picturedFrom(s, from, to))].flat())
        out.set(anchor, pictures.map((p) => ({ label: p.label, ...lookOf(state, s.story.part, n, p.el, p.alt) })));
    }
  } catch (error) {
    if (!(error instanceof AnchorMapMismatch)) throw error;
  }
  return out;
}

/** The blocks that show the same pictures in both drafts, one of them otherwise. */
export function picturesChanged(base: DocState, draft: DocState): Set<AnchorId> {
  const now = picturesShown(draft);
  const labels = (of: readonly Shown[]): string => JSON.stringify(of.map((p) => p.label));
  const drawn = (a: Shown, b: Shown | undefined): boolean =>
    a.rest === b?.rest && a.chart === b.chart && (a.chart === null || samePart(base.doc, draft.doc, a.chart));
  const out = new Set<AnchorId>();
  for (const [anchor, had] of picturesShown(base)) {
    const has = now.get(anchor) ?? [];
    if (labels(had) === labels(has) && had.some((p, k) => !drawn(p, has[k]))) out.add(anchor);
  }
  return out;
}

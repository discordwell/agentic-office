// The autofit settings. noAutofit lays the text out at full size. normAutofit lays it out at the scale PowerPoint
// stored and keeps it, never writing a new one; when the text needs more shrink, the result names the scale it
// needs. spAutoFit with measured metrics gives the box the text's height, keeping the edge the text is anchored to
// (top for t, just and dist, bottom for b, the centre for ctr), and with wrap="none" its width too, by the first
// paragraph's alignment; with approximate metrics the box is left as it is.
import type { FitFact, FontMetricsSource } from "@agentic-office/contracts";
import type { Box, Emu } from "@agentic-office/types";
import { effectivePara, type TextAt } from "../pml/index.ts";
import type { DeckModel, SlideModel, TextBody } from "../pml/index.ts";
import { layoutBody, type BodyLayout } from "./layout.ts";

export type AutofitOutcome = FitFact["autofit"];

export interface Fitted {
  readonly layout: BodyLayout;
  readonly autofit: AutofitOutcome;
  /** The box the text is laid out in: the given one, or the one a box set to follow its text takes. */
  readonly box: Box;
}

/** The largest whole scale in percent, up to the stored one, at which the text needs no more than the box. */
function scaleNeeded(fit: (scale: number) => BodyLayout, stored: number, has: number): number {
  let [lo, hi] = [0, Math.floor(stored)];
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    if (fit(mid).needs <= has) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

function grown(box: Box, l: BodyLayout, anchor: string, align: string, unwrapped: boolean): Box {
  const s = l.settings;
  if (s === null) return box;
  const h = l.needs;
  const y = anchor === "b" ? box.y + box.h - h : anchor === "ctr" ? box.y + (box.h - h) / 2 : box.y;
  if (!unwrapped) return { ...box, y: Math.round(y) as Emu, h };
  const w = l.widest + s.insets.l + s.insets.r;
  const x = align === "r" ? box.x + box.w - w : align === "ctr" ? box.x + (box.w - w) / 2 : box.x;
  return { x: Math.round(x) as Emu, y: Math.round(y) as Emu, w: Math.round(w) as Emu, h };
}

/** The body laid out in its box with its autofit setting applied. */
export function fitBody(
  body: TextBody,
  box: Box,
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  fonts: FontMetricsSource,
): Fitted {
  const first = layoutBody(body, box, deck, slide, at, fonts);
  const s = first.settings;
  if (s === null || first.status === "not_computed") return { layout: first, autofit: "none", box };
  const a = s.autofit;
  if (a.kind === "none") return { layout: first, autofit: "none", box };
  if (a.kind === "shrink") {
    if (first.status === "fits") return { layout: first, autofit: "shrink_kept", box };
    const needs = scaleNeeded(
      (scale) => layoutBody(body, box, deck, slide, at, fonts, { scale }),
      a.fontScale ?? 100,
      box.h,
    );
    return { layout: first, autofit: { shrinkNeeds: needs }, box };
  }
  if (first.metrics === "approximate") return { layout: first, autofit: "approximate_left", box };
  const align = body.paragraphs.length === 0 ? "l" : effectivePara(deck, slide, at, 0).align;
  const next = grown(box, first, s.anchor, align, s.wrap === "none");
  // The box was given the text's own height, so the 2% band of a measured fit does not apply to it.
  const layout: BodyLayout = { ...layoutBody(body, next, deck, slide, at, fonts), status: "fits" };
  return { layout, autofit: { grew: (next.h - box.h) as Emu }, box: next };
}

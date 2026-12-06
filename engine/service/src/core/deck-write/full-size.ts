// A text write that leaves a shrink-fit box's words fitting at full size draws them at full size again, as PowerPoint
// works a box's shrink out again when its text is edited, so text split off a dense slide does not stay small on a
// half-empty one. A shrink the words still need is left.
import type { FontMetricsSource } from "@agentic-office/contracts";
import type { PartName, SlideKey } from "@agentic-office/types";
import { layoutBody } from "../fit/index.ts";
import { partXml, replaceParts } from "../opc/index.ts";
import { pieceAt, readDeck } from "../pml/index.ts";
import type { DeckState } from "../pieces/state.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import { autofitSplice } from "./autofit.ts";

/** A changed body of the write: a top-level piece's own text. */
export interface ChangedBody {
  readonly slide: SlideKey;
  readonly path: readonly number[];
}

/** The draft with each changed shrunk box that fits at full size drawn so, and how many; a string is a fault. */
export function atFullSize(
  next: DeckState,
  bodies: readonly ChangedBody[],
  fonts: FontMetricsSource,
): { readonly state: DeckState; readonly drawn: number } | string {
  const splices = new Map<PartName, XmlSplice[]>();
  for (const b of bodies) {
    const slide = next.deck.slides.find((s) => s.key === b.slide);
    const p = slide === undefined ? null : pieceAt(slide.pieces, b.path);
    const a = p?.text?.bodyPr.autofit;
    if (slide === undefined || p == null || p.text === null || a?.kind !== "shrink") continue;
    if (a.fontScale === null || a.fontScale >= 100) continue;
    const full = layoutBody(p.text, p.box, next.deck, slide, { piece: b.path }, fonts, {
      scale: 100,
    });
    const x = partXml(next.doc, slide.part);
    if (full.status !== "fits" || x === undefined || !x.ok) continue;
    const s = autofitSplice(x.xml.tokens, p.src.token, 100);
    if (s !== null) splices.set(slide.part, [...(splices.get(slide.part) ?? []), s]);
  }
  if (splices.size === 0) return { state: next, drawn: 0 };
  const edits = [...splices].map(([part, list]) => {
    const x = partXml(next.doc, part);
    return { part, text: spliceXml(x?.ok === true ? x.xml.text : "", list) };
  });
  const written = replaceParts(next.doc, edits);
  if (!written.ok) return `full size: ${written.refusal.reason} ${written.refusal.detail}`;
  const read = readDeck(written.doc);
  if (!read.ok) return `full size: ${read.refusal.reason} ${read.refusal.detail}`;
  const drawn = [...splices.values()].reduce((n, l) => n + l.length, 0);
  return { state: { ...next, doc: written.doc, deck: read.model }, drawn };
}

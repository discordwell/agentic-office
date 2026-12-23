// The seeded deck generator. Its own PresentationML writer: the writing path never imports the core or the bench's
// reader, so neither is tested on its own output; readFeatures and plantedProblems read a written deck back with the
// bench's reader, resolver and geometry. The same spec always gives the same bytes.
import { countFeatures } from "./counts.ts";
import { briefing } from "./families/briefing.ts";
import { defects } from "./families/defects.ts";
import { drift } from "./families/drift.ts";
import { groups } from "./families/groups.ts";
import { motion } from "./families/motion.ts";
import { structure } from "./families/structure.ts";
import type { DeckFixture, DeckSpec, Planted } from "./fixture.ts";
import type { GDeck } from "./model.ts";
import { writePptx } from "./write.ts";

export {
  DECK_FAMILIES,
  DECK_FEATURES,
  type DeckFamily,
  type DeckFeature,
  type DeckFixture,
  type DeckSpec,
  type DepartureKind,
  type Diff,
  type Planted,
} from "./fixture.ts";
export { findDeck, PPTX_MATRIX, PPTX_SAMPLES, type MatrixDeck } from "./matrix.ts";
export { briefing, type BriefingOptions } from "./families/briefing.ts";
export { LAYOUTS } from "./masters.ts";
export { writePptx } from "./write.ts";
export { pngOf } from "./media.ts";
export { readFeatures } from "./read-features.ts";
export { plantedProblems } from "./planted.ts";
export type * from "./model.ts";
export { box, inch, SLIDE } from "./model.ts";

function build(spec: DeckSpec): { readonly deck: GDeck; readonly planted: readonly Planted[] } {
  switch (spec.family) {
    case "briefing":
      return { deck: briefing({ seed: spec.seed, slides: spec.slides ?? 6 }), planted: [] };
    case "drift":
      return drift({
        seed: spec.seed,
        ...(spec.slides === undefined ? {} : { slides: spec.slides }),
        ...(spec.variant === undefined ? {} : { variant: spec.variant }),
      });
    case "defects":
      return defects({ seed: spec.seed });
    case "motion":
      return { ...motion({ seed: spec.seed }), planted: [] };
    case "groups":
      return { ...groups({ seed: spec.seed }), planted: [] };
    case "structure":
      return { ...structure({ seed: spec.seed }), planted: [] };
  }
}

export function generateDeck(spec: DeckSpec): {
  readonly pptx: Uint8Array;
  readonly fixture: DeckFixture;
} {
  const { deck, planted } = build(spec);
  return { pptx: writePptx(deck), fixture: { spec, counts: countFeatures(deck), planted } };
}

/** A deck's fixture as fixture.json text. */
export const deckFixtureJson = (fixture: DeckFixture): string =>
  `${JSON.stringify(fixture, null, 2)}\n`;

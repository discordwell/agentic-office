// The generated decks: each family at two seeds, the briefing at four sizes, and drift in each variant. A deck's seed
// comes from its id (xlsx/random.ts seedOf), so adding a deck never moves another's bytes. PPTX_SAMPLES picks one deck
// per family.
import { seedOf } from "../xlsx/random.ts";
import type { DeckFamily, DeckSpec } from "./fixture.ts";

export interface MatrixDeck {
  readonly id: string;
  readonly spec: DeckSpec;
}

const deck = (id: string, family: DeckFamily, extra: Partial<DeckSpec> = {}): MatrixDeck => ({
  id,
  spec: { family, seed: seedOf(`pptx:${id}`), ...extra },
});

export const PPTX_MATRIX: readonly MatrixDeck[] = [
  deck("briefing.3", "briefing", { slides: 3 }),
  deck("briefing.6", "briefing", { slides: 6 }),
  deck("briefing.12", "briefing", { slides: 12 }),
  deck("briefing.24", "briefing", { slides: 24 }),
  deck("drift.plain.1", "drift", { variant: "plain" }),
  deck("drift.plain.2", "drift", { variant: "plain", slides: 15 }),
  deck("drift.sections.1", "drift", { variant: "sections" }),
  deck("drift.sections.2", "drift", { variant: "sections", slides: 16 }),
  deck("drift.habit.1", "drift", { variant: "habit" }),
  deck("defects.1", "defects"),
  deck("defects.2", "defects"),
  deck("motion.1", "motion"),
  deck("motion.2", "motion"),
  deck("groups.1", "groups"),
  deck("groups.2", "groups"),
  deck("structure.1", "structure"),
  deck("structure.2", "structure"),
];

const SAMPLE_IDS = new Set([
  "briefing.6",
  "drift.sections.1",
  "defects.1",
  "motion.1",
  "groups.1",
  "structure.1",
]);
export const PPTX_SAMPLES: readonly MatrixDeck[] = PPTX_MATRIX.filter((d) => SAMPLE_IDS.has(d.id));

export const findDeck = (id: string): MatrixDeck | undefined =>
  PPTX_MATRIX.find((d) => d.id === id);

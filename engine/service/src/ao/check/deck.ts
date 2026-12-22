// A deck as it is now against the deck as it was: what is gone from the slides that stand. A slide taken out whole is
// what people ask for and see.
import { deckStatementText } from "@agentic-office/contracts";
import { openFindings, packageFaults } from "./opens.ts";
import { deckPackageStatements } from "../../core/checks/deck-package.ts";
import type { SlideModel } from "../../core/pml/index.ts";
import { deckFonts } from "./deck-fonts.ts";
import { deckHolding, every, slideName, slidesNow, type DeckRead } from "./deck-things.ts";
import { goneFrom, goneSaid, type Finding, type Thing } from "./things.ts";

/** PowerPoint opens a slide whose shapes share an id, and many a deck comes with some. */
const faults = (base: DeckRead, r: DeckRead): string[] => [
  ...packageFaults(r.doc),
  ...deckPackageStatements(base, r).filter((x) => x.kind !== "deck.shape_id_duplicate").map(deckStatementText),
];

/** The arrows of a slide that end at a piece it has not. */
function looseOn(s: SlideModel): number {
  const pieces = every(s.pieces);
  const ids = new Set(pieces.map((p) => p.fileId));
  return pieces.filter(({ connector: c }) => c !== null && [c.start, c.end].some((id) => id !== null && !ids.has(id))).length;
}

/** The slides on which more arrows end in nothing than did. */
const looseEnds = (now: DeckRead, was: (s: SlideModel) => SlideModel | undefined): Finding[] =>
  now.deck.slides.flatMap((s) => {
    const before = was(s);
    const n = looseOn(s) - (before === undefined ? 0 : looseOn(before));
    if (n <= 0) return [];
    const at = slideName(now.deck, s);
    const seen = n === 1 ? "an arrow ends in nothing, as the piece it joined is gone" : `${n} arrows end in nothing, as the pieces they joined are gone`;
    return [{ key: `loose ${at}`, at, seen, fix: n === 1 ? "Lead it to another piece, or delete it" : "Lead each to another piece, or delete it", rank: 1 }];
  });

export function deckChange(was: DeckRead, now: DeckRead): Finding[] {
  const pairs = slidesNow(was.deck, now.deck);
  const before = new Map([...pairs.to].map(([a, b]) => [b, a] as const));
  const names = new Map([...pairs.to].map(([a, b]) => [b, slideName(was.deck, a)] as const));
  const here = deckHolding(was, (s) => slideName(was.deck, s));
  const cutHomes = new Set([...pairs.cut].map((s) => slideName(was.deck, s)));
  // One section fewer is a deck cut or put in another order; none left is a program that keeps none.
  const kept = (t: Thing): boolean => (t.kind === "section" ? now.deck.sections.length === 0 : !cutHomes.has(t.home));
  const gone = goneFrom({ things: here.things.filter(kept), stands: here.stands }, deckHolding(now, (s) => names.get(s) ?? ""));
  return [...openFindings("PowerPoint", faults(was, was), faults(was, now)), ...goneSaid(gone), ...looseEnds(now, (s) => before.get(s)), ...deckFonts(was, now)];
}

export const deckAlone = (now: DeckRead): Finding[] => [...openFindings("PowerPoint", null, faults(now, now)), ...looseEnds(now, () => undefined), ...deckFonts(null, now)];

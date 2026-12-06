// The deck card's layout flags: each overflow, overlap, piece off the slide and empty placeholder the turn
// added or fixed, where a person finds it and in their words; and what a change took from the file, named as a
// person would.
import type { DeckCard, DeckFlag, FontMetricsSource } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { geometryByAnchor } from "../deck-write/fit.ts";
import { pieceWhereOf, type DeckState } from "./deck-units.ts";

/** The two drafts a flag is read between. */
interface Sides {
  readonly base: DeckState;
  readonly draft: DeckState;
}

const IN = 914_400;
const inches = (e: number): string => (e / IN).toFixed(2);

/** The layout flags a viewer sees, by piece: an overflow, an overlap, a piece off the slide, an empty placeholder. */
const SEEN: ReadonlySet<DeckFlag["flag"]> = new Set([
  "overflows",
  "overlaps",
  "off_slide",
  "empty_placeholder",
]);
type Flagged = { readonly anchor: AnchorId; readonly flag: DeckFlag };

/** One key a flag keeps between drafts: an overlap by its two pieces, whichever is in front (a restack swaps them). */
function flagKey(anchor: AnchorId, f: DeckFlag): string {
  if (f.flag !== "overlaps") return `${anchor}|${f.flag}|`;
  return `overlaps|${[anchor, f.other].sort().join("|")}|${f.covers}`;
}

export function layoutFlags(s: DeckState, fonts: FontMetricsSource): Map<string, Flagged> {
  const out = new Map<string, Flagged>();
  for (const slide of s.deck.slides)
    for (const [anchor, g] of geometryByAnchor(s.deck, s.anchors, slide.key, fonts))
      for (const f of g.flags)
        if (SEEN.has(f.flag)) out.set(flagKey(anchor, f), { anchor, flag: f });
  return out;
}

export const live = (input: Sides, a: AnchorId): boolean => pieceWhereOf(input.draft, a) !== null;

/** What a flag of layoutFlags's four kinds says, as added or as fixed; the last is an empty placeholder. */
function flagWords(f: DeckFlag, fixed: boolean, other: (a: AnchorId) => string): string {
  if (f.flag === "overflows")
    return fixed ? `it ran ${inches(f.by)} in over` : `overflows by ${inches(f.by)} in`;
  if (f.flag === "overlaps")
    return `${fixed ? "it overlapped" : "overlaps"} ${other(f.other)}${f.covers ? ", covering its text" : ""}`;
  if (f.flag === "off_slide")
    return f.wholly
      ? `${fixed ? "it was" : "is"} wholly off the slide; a viewer never ${fixed ? "saw" : "sees"} it`
      : `${fixed ? "it was" : "is"} ${inches(f.by)} in past the slide's ${f.side} edge`;
  return fixed ? "it was empty" : "is empty: a viewer sees nothing there";
}

/** A flag the turn added or fixed, where a person finds it and in their words. */
export function flagCard(
  input: Sides,
  x: Flagged,
  fixed: boolean,
): DeckCard["layoutAdded"][number] {
  const gone = pieceWhereOf(input.draft, x.anchor) === null;
  const other = (a: AnchorId): string =>
    pieceWhereOf(input.draft, a) ?? pieceWhereOf(input.base, a) ?? "another piece";
  const where = other(x.anchor);
  const was = flagWords(x.flag, fixed, other);
  const said = !fixed ? was : gone ? `deleted (${was})` : `fixed (${was})`;
  return { where, flag: x.flag, said };
}

/** What a change took from the file, named as a person would: the receipt's part path becomes "the old image". */
export function partWords(t: string): string {
  const m = /^(\/ppt\/(media|charts|embeddings)\/\S+?)(?:, which nothing else used)?$/u.exec(t);
  if (m === null) return t;
  const what =
    m[2] === "media" ? "the old image" : m[2] === "charts" ? "a chart's data" : "an embedded file";
  return `${what} left the file: nothing else used it`;
}

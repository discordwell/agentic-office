// What the deck's card reads of a draft beside its units: every departure by the anchor it is on, as a read flags it,
// what of a departure the turn changed, and the placeholder name a person calls a box by ("left", "content").
import type { CardDeparture, DeckDeparture } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { DeckNode } from "../pieces/index.ts";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { nameOf } from "../deck-write/units.ts";
import { shownValue } from "../pieces/departures.ts";
import { LOOK_PROPS } from "../pieces/looks.ts";
import {
  deckDepartures,
  textClasses,
  unitOf,
  withAnchors,
  type DeckState,
  type DepartureAt,
  type Look,
} from "../pieces/index.ts";
import { pieceAt } from "../pml/index.ts";
import { plainText } from "../pieces/text.ts";
import { pieceLabel } from "../pieces/views.ts";

export { deckDepartures, type DeckState };

export function withAnchorsOf(s: DeckState, list: readonly DepartureAt[]): DeckDeparture[] {
  const bound = bindDeckAnchors(s.deck, s.anchors);
  return list.flatMap((d) => {
    const at = unitOf(bound, d);
    if (at === null) return [];
    const empty = d.emptyTitle === null ? null : bound.anchorOf(d.slide, "piece", d.emptyTitle);
    return [withAnchors(d, at, empty)];
  });
}

/** Each class member's look in a state, by the anchor its departures carry. */
export function looksAt(s: DeckState): ReadonlyMap<AnchorId, Look> {
  const set = textClasses(s.deck);
  const bound = bindDeckAnchors(s.deck, s.anchors);
  const out = new Map<AnchorId, Look>();
  for (const m of set.members) {
    const look = set.looks.get(m);
    const at = unitOf(bound, {
      slide: m.slide.key,
      path: m.path,
      cell: m.cell,
      paragraph: m.paragraph,
    });
    if (look !== undefined && at !== null) out.set(at, look);
  }
  return out;
}

/**
 * A departure of the base that the draft no longer shows, as far as the turn changed its unit: a look_differs keeps
 * the properties whose value changed, and is no fix at all when none did and the class came to the unit's look
 * instead (else a source line the file still sets in italic would read "italic → not italic"). A unit the draft
 * no longer holds keeps the departure whole.
 */
export function fixedOf(d: CardDeparture, now: ReadonlyMap<AnchorId, Look>): CardDeparture | null {
  const x = d.departure;
  if (x.kind !== "look_differs") return d;
  const look = now.get(x.at);
  if (look === undefined) return d;
  const diffs = x.diffs.filter((f) => {
    const prop = LOOK_PROPS.find((p) => p === f.prop);
    return prop === undefined || shownValue(prop, look, null) !== f.value;
  });
  return diffs.length === 0 ? null : { ...d, departure: { ...x, diffs } };
}

/** The placeholder name of the piece a node is or is in, or null for a piece that is no placeholder. */
export function placeholderNameOf(s: DeckState, node: DeckNode): string | null {
  const slide = s.deck.slides.find((x) => x.key === node.slide);
  if (slide === undefined || node.path[0] === -1) return null;
  const top = pieceAt(slide.pieces, node.path.slice(0, 1));
  return top === null || top === undefined
    ? null
    : nameOf(bindDeckAnchors(s.deck, s.anchors), slide, top);
}

/** Where a person finds an anchor's unit in a draft: "slide 3 title", "slide 5 left, bullet 2", "slide 4 notes". */
export function whereOf(s: DeckState, anchor: AnchorId): string {
  const node = bindDeckAnchors(s.deck, s.anchors).nodeOf(anchor);
  const index = node === null ? -1 : s.deck.slides.findIndex((x) => x.key === node.slide);
  const slide = s.deck.slides[index];
  if (node === null || slide === undefined) return "a piece no longer in the deck";
  if (node.path[0] === -1) return `slide ${index + 1} notes`;
  const top = pieceAt(slide.pieces, node.path.slice(0, 1));
  const name =
    placeholderNameOf(s, node) ?? (top === null || top === undefined ? "piece" : `"${top.name}"`);
  const bullet = node.kind === "paragraph" ? `, bullet ${(node.path.at(-1) ?? 0) + 1}` : "";
  return `slide ${index + 1} ${name}${bullet}`;
}

/**
 * Where a person finds a piece, by its role and slide as the views name it: "slide 3 right box", "slide 3 text box
 * "See appendix"", "slide 7 rounded rectangle "Up 12% since 2022"". Null: not in this draft.
 */
export function pieceWhereOf(s: DeckState, anchor: AnchorId): string | null {
  const node = bindDeckAnchors(s.deck, s.anchors).nodeOf(anchor);
  const index = node === null ? -1 : s.deck.slides.findIndex((x) => x.key === node.slide);
  const slide = s.deck.slides[index];
  if (node === null || slide === undefined || node.path[0] === -1) return null;
  const top = pieceAt(slide.pieces, node.path.slice(0, 1));
  if (top === null || top === undefined) return null;
  const role = placeholderNameOf(s, node);
  if (role !== null) return `slide ${index + 1} ${role} box`;
  const label = pieceLabel(top, null);
  const text = (top.text?.paragraphs ?? []).map(plainText).join(" ").trim();
  const words =
    label.includes('"') || text === ""
      ? ""
      : ` "${text.length > 40 ? `${text.slice(0, 39)}…` : text}"`;
  return `slide ${index + 1} ${label}${words}`;
}

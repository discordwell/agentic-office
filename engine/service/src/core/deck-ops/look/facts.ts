// What a look batch's receipt says, read off the written draft against the draft before: the departures it added and
// fixed and, in a match's scope, those left; how far a class or theme write reached, by slides whose look changed;
// the members of a written class that keep a departure; and each overflow or off-slide piece a match left, with the
// calls that would fix it. It also checks the draft holds every look the batch meant to write, which the effect guard
// then holds the saved bytes to.
import type { ClassLook, DeckDeparture, FontMetricsSource } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { bindDeckAnchors, type BoundDeck } from "../../anchors/deck-bind.ts";
import { deckDepartures, withAnchors, type DepartureAt } from "../../pieces/departures.ts";
import { textClasses } from "../../pieces/classes.ts";
import { valueKey, LOOK_PROPS, type Look } from "../../pieces/looks.ts";
import type { Member } from "../../pieces/members.ts";
import type { DeckState } from "../../pieces/state.ts";
import { geometryByAnchor } from "../../deck-write/fit.ts";
import { unitLook } from "../../deck-write/unit-look.ts";
import { unitAt } from "../../deck-write/units.ts";
import { classValues, LOOK_WORD, setValues, shows } from "./look-props.ts";
import { inScope } from "./match.ts";
import type { LookWork } from "./work.ts";

function memberAnchor(b: BoundDeck, m: Member): AnchorId | null {
  const s = m.slide.key;
  if ("notes" in m.at)
    return b.anchorOf(s, "paragraph", [-1, m.paragraph]) ?? b.anchorOf(s, "notes", [-1]);
  if (m.cell !== null)
    return (
      b.anchorOf(s, "paragraph", [...m.path, ...m.cell, m.paragraph]) ??
      b.anchorOf(s, "cell", [...m.path, ...m.cell])
    );
  return (
    b.anchorOf(s, "paragraph", [...m.path, m.paragraph]) ??
    b.anchorOf(s, m.path.length > 1 ? "member" : "piece", m.path)
  );
}

function departureAnchor(b: BoundDeck, d: DepartureAt): AnchorId | null {
  const s = d.slide;
  if (d.paragraph !== null) {
    const own = d.cell === null ? [...d.path, d.paragraph] : [...d.path, ...d.cell, d.paragraph];
    const hit = b.anchorOf(s, "paragraph", own);
    if (hit !== null) return hit;
  }
  if (d.cell !== null) return b.anchorOf(s, "cell", [...d.path, ...d.cell]);
  return b.anchorOf(s, d.path.length > 1 ? "member" : "piece", d.path);
}

function anchored(state: DeckState): Map<string, { d: DeckDeparture; at: DepartureAt }> {
  const b = bindDeckAnchors(state.deck, state.anchors);
  const out = new Map<string, { d: DeckDeparture; at: DepartureAt }>();
  for (const at of deckDepartures(state.deck)) {
    const a = departureAnchor(b, at);
    if (a === null) continue;
    const empty = at.emptyTitle === null ? null : b.anchorOf(at.slide, "piece", at.emptyTitle);
    out.set(`${a}|${at.departure.kind}`, { d: withAnchors(at, a, empty), at });
  }
  return out;
}

export function departures(w: LookWork, next: DeckState): void {
  const before = anchored(w.state);
  const after = anchored(next);
  for (const [k, v] of after) if (!before.has(k)) w.facts.departures.added.push(v.d);
  for (const [k, v] of before) if (!after.has(k)) w.facts.departures.fixed.push(v.d);
  if (w.matches.length === 0) return;
  for (const v of after.values())
    if (w.matches.some((m) => inScope(m.scope, v.at.slide, v.at.path, v.at.paragraph)))
      w.facts.departures.left.push(v.d);
}

const lookKey = (l: Look | undefined): string =>
  l === undefined ? "-" : LOOK_PROPS.map((p) => valueKey(p, l) ?? "").join("|");

/** Slides and pieces whose members' looks changed, by anchor so a restack does not count. */
export function reach(w: LookWork, next: DeckState): { slides: number; pieces: number } | null {
  if (w.classWrites.length === 0 && w.themeReach.size === 0) return null;
  const was = w.d.classes;
  const now = textClasses(next.deck);
  const nb = bindDeckAnchors(next.deck, next.anchors);
  const old = new Map<string, string>();
  for (const m of was.members) {
    const a = memberAnchor(w.d.bound, m);
    if (a !== null) old.set(`${a}|${m.paragraph}`, lookKey(was.looks.get(m)));
  }
  const slides = new Set<number>(w.themeReach);
  const pieces = new Set<string>();
  for (const m of now.members) {
    const a = memberAnchor(nb, m);
    if (a === null || old.get(`${a}|${m.paragraph}`) === lookKey(now.looks.get(m))) continue;
    slides.add(m.slideIndex);
    pieces.add(`${m.slideIndex}|${m.path.join(".")}`);
  }
  return { slides: slides.size, pieces: pieces.size };
}

/**
 * The card's deck-wide lines for class writes, a line for the members that keep a departure, and each member that
 * took the class's new look, with that look.
 */
export function classLines(w: LookWork, next: DeckState): void {
  const now = textClasses(next.deck);
  const nb = bindDeckAnchors(next.deck, next.anchors);
  for (const c of w.classWrites) {
    const want = setValues(c.set);
    const words = Object.entries(want).map(([p, v]) => `${LOOK_WORD[p] ?? p} ${v}`);
    const anchors = new Set(c.members.map((m) => memberAnchor(w.d.bound, m)));
    const kept: AnchorId[] = [];
    const took: AnchorId[] = [];
    const slides = new Set<number>();
    for (const m of now.members) {
      const a = memberAnchor(nb, m);
      if (a === null || !anchors.has(a)) continue;
      const look = now.looks.get(m);
      if (look !== undefined && !shows(c.set, look, null)) kept.push(a);
      else {
        slides.add(m.slideIndex);
        took.push(a);
        if (!w.facts.members.some((x) => x.anchor === a))
          w.facts.members.push({ anchor: a, look: words.join(", ") });
      }
    }
    w.facts.deckWide.push(`${c.id}: ${words.join(", ")}, on ${slides.size} slides`);
    w.facts.classes.push({ id: c.id, members: took });
    if (kept.length > 0)
      w.facts.said.push(
        `${kept.length} members of ${c.id} keep their own look: ${kept.map((a) => `{${a}}`).join(", ")}`,
      );
  }
}

/** Each overflow and off-slide piece in a match's scope, which match leaves, with the calls that would fix it. */
export function matchLeftovers(w: LookWork, fonts: FontMetricsSource): void {
  for (const m of w.matches)
    for (const s of w.state.deck.slides) {
      const g = geometryByAnchor(w.state.deck, w.state.anchors, s.key, fonts);
      for (const [anchor, x] of g) {
        const n = w.d.bound.nodeOf(anchor);
        if (n === null || !inScope(m.scope, s.key, n.path)) continue;
        if (x.fit?.status === "overflows")
          w.facts.said.push(
            `{${anchor}} overflows, which match leaves; shorten it with doc.edit or give it room with deck.place`,
          );
        if (x.fit?.offSlide != null)
          w.facts.said.push(
            `{${anchor}} is off the slide, which match leaves; move it with deck.place`,
          );
      }
    }
}

/** The first written unit that does not show a look its op wrote, or null. */
export function missedLook(w: LookWork, next: DeckState): string | null {
  const b = bindDeckAnchors(next.deck, next.anchors);
  for (const want of w.wants) {
    const r = unitAt(b, want.anchor);
    const look: ClassLook | null = r.ok ? unitLook(next, r.value) : null;
    if (look === null) continue;
    const have = classValues(look);
    for (const [prop, v] of Object.entries(want.look)) {
      const h = have[prop as keyof ClassLook];
      if (h === v || (prop === "face" && look.face?.name.toLowerCase() === v)) continue;
      return `{${want.anchor}} shows ${prop} ${h ?? "none"}, the op wrote ${v}`;
    }
  }
  return null;
}

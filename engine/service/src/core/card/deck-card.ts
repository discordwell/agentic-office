// The deck's change card and turn-statement changes: computed from the base and the draft, slides first, never from
// the claim. A slide's line says what a person would count (deck-lines.ts), then a box that now fits. Departures and
// layout defects are counted against the base; "not checked" lists only a check that ran short, a fit measured with a
// face drawn by a substitute.
import type {
  CardDeparture,
  DeckCard,
  DeckChangedUnit,
  DeckDeparture,
  FontMetricsSource,
  NotDone,
  TurnLedger,
} from "@agentic-office/contracts";
import type { AnchorId, SlideKey, ToolActor } from "@agentic-office/types";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { geometryByAnchor } from "../deck-write/fit.ts";
import { unitText, unitsOf } from "../deck-write/lines.ts";
import type { Unit } from "../deck-write/units.ts";
import { plainText } from "../pieces/text.ts";
import { chartChange } from "./deck-chart.ts";
import { flagCard, layoutFlags, live, partWords } from "./deck-flags.ts";
import { leftToFix } from "./deck-left.ts";
import { changeLines, type Pair } from "./deck-lines.ts";
import { lookChanged } from "./deck-look.ts";
import { movedParagraphs, outOfOrder } from "./deck-order.ts";
import {
  deckDepartures,
  fixedOf,
  looksAt,
  placeholderNameOf,
  whereOf,
  withAnchorsOf,
  type DeckState,
} from "./deck-units.ts";

export interface DeckTurn {
  /** Each slide row of the turn's receipts, by slide anchor: the change a person names. */
  readonly rows: ReadonlyMap<AnchorId, DeckCard["slides"][number]["change"]>;
  readonly deckWide: readonly string[];
  readonly removedWith: readonly string[];
  /** Each class write of the turn with the members that took its look: one claim covers them all. */
  readonly classes: readonly { readonly id: string; readonly members: readonly AnchorId[] }[];
}

const IN = 914_400;
const inches = (e: number): string => (e / IN).toFixed(2);

interface Side {
  readonly state: DeckState;
  readonly units: ReadonlyMap<AnchorId, Unit | null>;
  readonly order: readonly AnchorId[];
}

function sideOf(state: DeckState, anchors: readonly AnchorId[]): Side {
  const b = bindDeckAnchors(state.deck, state.anchors);
  return {
    state,
    units: unitsOf(b, anchors),
    order: state.deck.slides.flatMap((s) => {
      const a = b.anchorOf(s.key, "slide", []);
      return a === null ? [] : [a];
    }),
  };
}

const isTitle = (u: Unit): boolean =>
  (u.kind === "piece" || u.kind === "member") &&
  (u.piece.placeholder?.type === "title" || u.piece.placeholder?.type === "ctrTitle");
const textOf = (u: Unit | null): string | null => (u === null ? null : unitText(u));

function titleText(s: Side, key: SlideKey): string | null {
  for (const u of s.units.values())
    if (u !== null && u.slide.key === key && isTitle(u)) return textOf(u);
  return null;
}

function fitLines(
  base: DeckState,
  draft: DeckState,
  key: SlideKey,
  fonts: FontMetricsSource,
): string[] {
  const now = geometryByAnchor(draft.deck, draft.anchors, key, fonts);
  const was = base.deck.slides.some((s) => s.key === key)
    ? geometryByAnchor(base.deck, base.anchors, key, fonts)
    : new Map();
  const out: string[] = [];
  const b = bindDeckAnchors(draft.deck, draft.anchors);
  for (const [anchor, g] of now) {
    const old = was.get(anchor)?.fit;
    if (old?.status !== "overflows" || g.fit?.status !== "fits") continue;
    const node = b.nodeOf(anchor);
    const name = node === null ? "the" : `the ${placeholderNameOf(draft, node) ?? "text"}`;
    out.push(`${name} box now fits (it ran ${inches((old.needs ?? 0) - old.has)} in over)`);
  }
  return out;
}

/** 'layout "Title and Content" → "Two Content"': a slide given another layout, by the names PowerPoint shows. */
function layoutLine(input: DeckCardInput, was: Unit, now: Unit): string[] {
  if (was.slide.layout === now.slide.layout) return [];
  const name = (s: DeckState, part: string): string =>
    s.deck.masters.flatMap((m) => m.layouts).find((l) => l.part === part)?.name ?? "another";
  return [
    `layout "${name(input.base, was.slide.layout)}" → "${name(input.draft, now.slide.layout)}"`,
  ];
}

export interface DeckCardInput {
  readonly doc: string;
  readonly base: DeckState;
  readonly draft: DeckState;
  readonly ledger: TurnLedger;
  readonly turn: DeckTurn;
  readonly fonts: FontMetricsSource;
}

function notDone(ledger: TurnLedger): NotDone[] {
  return [
    ...ledger.openRefusals.map((refusal): NotDone => ({ kind: "refused", refusal })),
    ...ledger.displaced.map((op): NotDone => ({ kind: "displaced", op })),
    ...ledger.unknownCalls.map((call): NotDone => ({ kind: "unknown", call })),
  ];
}

const departureKey = (d: DeckDeparture): string => JSON.stringify(d);

function departures(s: DeckState): Map<string, CardDeparture> {
  return new Map(
    withAnchorsOf(s, deckDepartures(s.deck)).map((d) => [
      departureKey(d),
      { where: whereOf(s, d.at), departure: d },
    ]),
  );
}

/** The faces drawn here with a substitute in the draft's changed pieces, with the roles whose fits they make approximate. */
function substituted(input: DeckCardInput, keys: readonly SlideKey[]): string[] {
  const roles = new Map<string, Set<string>>();
  for (const key of keys)
    for (const [anchor, g] of geometryByAnchor(
      input.draft.deck,
      input.draft.anchors,
      key,
      input.fonts,
    )) {
      const node = bindDeckAnchors(input.draft.deck, input.draft.anchors).nodeOf(anchor);
      for (const f of g.fit?.faces ?? [])
        if (f.status === "substitute")
          roles.set(
            f.name,
            (roles.get(f.name) ?? new Set()).add(
              node === null ? "text" : (placeholderNameOf(input.draft, node) ?? "text"),
            ),
          );
    }
  return [...roles].map(
    ([face, r]) =>
      `${face} is drawn here with a substitute, so ${[...r].join(" and ")} fits are approximate`,
  );
}

/** What every slide's row reads of the turn: each slide's units beside what they were, and the paragraphs that moved. */
interface Turned {
  readonly near: ReadonlyMap<SlideKey, readonly Pair[]>;
  readonly shifted: ReadonlySet<AnchorId>;
}

function turnedOf(anchors: readonly AnchorId[], was: Side, now: Side): Turned {
  const near = new Map<SlideKey, Pair[]>();
  for (const anchor of anchors) {
    const p = { anchor, was: was.units.get(anchor) ?? null, now: now.units.get(anchor) ?? null };
    if ((p.now ?? p.was)?.kind === "slide") continue;
    for (const key of new Set([p.was?.slide.key, p.now?.slide.key])) {
      if (key === undefined) continue;
      const on = near.get(key) ?? [];
      on.push(p);
      near.set(key, on);
    }
  }
  return { near, shifted: movedParagraphs(was.units, now.units) };
}

/** One slide's row of the card, with what changed on it; none for a slide the turn left as it was. */
function slideRow(
  input: DeckCardInput,
  slideAnchor: AnchorId,
  turned: Turned,
  was: Side,
  now: Side,
): { readonly row: DeckCard["slides"][number]; readonly key: SlideKey }[] {
  const sNow = now.units.get(slideAnchor) ?? null;
  const sWas = was.units.get(slideAnchor) ?? null;
  const at = sNow ?? sWas;
  if (at === null) return [];
  const key = at.slide.key;
  // A slide added or deleted is said once, whatever it holds.
  const lines =
    sNow === null || sWas === null
      ? []
      : [
          ...layoutLine(input, sWas, sNow),
          ...changeLines(input.base, input.draft, key, turned.near.get(key) ?? [], turned.shifted),
          ...fitLines(input.base, input.draft, key, input.fonts),
        ];
  const row = input.turn.rows.get(slideAnchor);
  const change =
    sNow === null
      ? "deleted"
      : sWas === null
        ? (row ?? "added")
        : (row ?? (lines.length > 0 ? "edited" : null));
  if (change === null) return [];
  const title2 = {
    before: sWas === null ? null : titleText(was, key),
    after: sNow === null ? null : titleText(now, key),
  };
  return [{ row: { slide: at.index + 1, anchor: slideAnchor, title: title2, change, lines }, key }];
}

/** What the turn changed, as the card lists it. */
type Changed = Pick<DeckCard, "slides" | "order" | "departuresAdded" | "departuresFixed" | "layoutAdded" | "layoutRemoved" | "notChecked">;
const NOTHING: Changed = { slides: [], order: [], departuresAdded: [], departuresFixed: [], layoutAdded: [], layoutRemoved: [], notChecked: [] };

/** Whether both are the deck as it was read: a turn that only reads it leaves it so. */
const isUntouched = (base: DeckState, draft: DeckState): boolean =>
  base.doc === draft.doc && base.deck === draft.deck && base.anchors === draft.anchors;

function changedIn(input: DeckCardInput): Changed {
  const { base, draft } = input;
  if (isUntouched(base, draft) && input.turn.rows.size === 0) return NOTHING;
  const anchors = [
    ...new Set([...base.anchors.entries, ...draft.anchors.entries].map((e) => e.anchor)),
  ];
  const was = sideOf(base, anchors);
  const now = sideOf(draft, anchors);
  // The draft's slides in its order, then the slides the turn deleted.
  const turned = turnedOf(anchors, was, now);
  const rows = [...new Set([...now.order, ...was.order])].flatMap((a) =>
    slideRow(input, a, turned, was, now),
  );
  const slides = rows.map((r) => r.row);
  const touched = rows.map((r) => r.key);
  const order = now.order.flatMap((a, i) => {
    const b = was.order.indexOf(a);
    return b === i ? [] : [{ anchor: a, before: b < 0 ? null : b + 1, after: i + 1 }];
  });
  const dWas = departures(base);
  const dNow = departures(draft);
  const looksNow = looksAt(draft);
  const lWas = layoutFlags(base, input.fonts);
  const lNow = layoutFlags(draft, input.fonts);
  return {
    slides,
    order,
    departuresAdded: [...dNow].filter(([k]) => !dWas.has(k)).map(([, d]) => d),
    departuresFixed: [...dWas].flatMap(([k, d]) => {
      const fixed = dNow.has(k) ? null : fixedOf(d, looksNow);
      return fixed === null ? [] : [fixed];
    }),
    layoutAdded: [...lNow].filter(([k]) => !lWas.has(k)).map(([, x]) => flagCard(input, x, false)),
    // A box that now fits is said on its slide's line (fitLines); a fixed flag of any other kind is said here, once.
    layoutRemoved: [...lWas]
      .filter(([k, x]) => !lNow.has(k) && !(x.flag.flag === "overflows" && live(input, x.anchor)))
      .map(([, x]) => flagCard(input, x, true)),
    // Only a check that should have run and did not: a fit measured with a face drawn by a substitute.
    notChecked: substituted(input, touched),
  };
}

export function deckCard(input: DeckCardInput): DeckCard {
  return {
    format: "pptx",
    doc: input.doc,
    ...changedIn(input),
    notComputed: [],
    deckWide: input.turn.deckWide,
    removedWith: input.turn.removedWith.map(partWords),
    leftToFix: leftToFix(input.draft, input.fonts),
    notDone: notDone(input.ledger),
  };
}

/**
 * The turn statement's changed units, each with its slide number in the draft. A slide added or deleted is one change,
 * and what it holds goes with it; a slide is moved only when it is outside the longest run of the slides of both
 * drafts that kept its order, so a slide renumbered by another's add or move is no change. A paragraph is moved the
 * same way among its box's, or when it is in another box.
 */
export function deckChanges(
  base: DeckState,
  draft: DeckState,
  actor: ToolActor,
): DeckChangedUnit[] {
  if (isUntouched(base, draft)) return [];
  const anchors = [
    ...new Set([...base.anchors.entries, ...draft.anchors.entries].map((e) => e.anchor)),
  ];
  const was = sideOf(base, anchors);
  const now = sideOf(draft, anchors);
  const slidesMoved = outOfOrder(was.order, now.order);
  const moved = movedParagraphs(was.units, now.units);
  const whole = new Set<SlideKey>();
  for (const a of [...was.order, ...now.order])
    if (!was.order.includes(a) || !now.order.includes(a)) {
      const u = now.units.get(a) ?? was.units.get(a) ?? null;
      if (u !== null) whole.add(u.slide.key);
    }
  return anchors.flatMap((anchor): DeckChangedUnit[] => {
    const u = was.units.get(anchor) ?? null;
    const v = now.units.get(anchor) ?? null;
    const at = v ?? u;
    if (at === null) return [];
    if (at.kind === "slide") return slideChange(anchor, u, v, slidesMoved, actor);
    if (whole.has(at.slide.key)) return [];
    return (
      unitChange(anchor, u, v, at.index + 1, actor) ??
      (u !== null && v !== null && moved.has(anchor)
        ? [
            {
              change: "moved",
              anchor,
              slide: v.index + 1,
              from: u.index + 1,
              text: textOf(v) ?? "",
              actor,
            },
          ]
        : (chartChange(base, draft, u, v, actor) ?? lookChange(base, draft, u, v, actor)))
    );
  });
}

/** A slide added, deleted, moved among the slides of both drafts, hidden or shown, or given another layout. */
function slideChange(
  anchor: AnchorId,
  u: Unit | null,
  v: Unit | null,
  moved: ReadonlySet<AnchorId>,
  actor: ToolActor,
): DeckChangedUnit[] {
  if (u === null) return [{ change: "slide", anchor, what: "added", actor }];
  if (v === null) return [{ change: "slide", anchor, what: "deleted", actor }];
  if (moved.has(anchor))
    return [
      { change: "slide", anchor, what: `moved from ${u.index + 1} to ${v.index + 1}`, actor },
    ];
  if (u.slide.hidden !== v.slide.hidden)
    return [{ change: "slide", anchor, what: v.slide.hidden ? "hidden" : "shown", actor }];
  if (u.slide.layout !== v.slide.layout)
    return [{ change: "slide", anchor, what: "given another layout", actor }];
  return [];
}

/** A unit's words changed, inserted or deleted, or a piece's box changed; null when none of these. */
function unitChange(
  anchor: AnchorId,
  u: Unit | null,
  v: Unit | null,
  slide: number,
  actor: ToolActor,
): DeckChangedUnit[] | null {
  const a = textOf(u);
  const b = textOf(v);
  if (u !== null && v !== null && a !== null && b !== null && a !== b)
    return [{ change: "text", anchor, slide, before: a, after: b, actor }];
  if (u === null && v !== null && b !== null)
    return [{ change: "inserted", anchor, slide, after: b, actor }];
  if (u !== null && v === null && a !== null)
    return [{ change: "deleted", anchor, slide, before: a, actor }];
  const pa = boxOf(u);
  const pb = boxOf(v);
  const moved = JSON.stringify(pa) !== JSON.stringify(pb) || colsOf(u) !== colsOf(v);
  if (moved && (pa !== null || pb !== null))
    return [{ change: "piece", anchor, slide, before: pa, after: pb, actor }];
  return null;
}

/** A table's column widths, which change its look though its box stays; "" for any other unit. */
const colsOf = (u: Unit | null): string =>
  u !== null && (u.kind === "piece" || u.kind === "member") && u.piece.table !== null
    ? u.piece.table.cols.join(",")
    : "";

/** A unit whose look alone changed, with its words now, a line per paragraph. */
function lookChange(
  base: DeckState,
  draft: DeckState,
  u: Unit | null,
  v: Unit | null,
  actor: ToolActor,
): DeckChangedUnit[] {
  if (u === null || v === null || lookChanged(base, u, draft, v).length === 0) return [];
  const body = v.kind === "paragraph" || v.kind === "notes" || v.kind === "slide" ? null : v.body;
  const text = textOf(v) ?? body?.body.paragraphs.map((p) => plainText(p)).join("\n") ?? "";
  return [{ change: "look", anchor: v.anchor, slide: v.index + 1, text, actor }];
}

const boxOf = (u: Unit | null) =>
  u !== null && (u.kind === "piece" || u.kind === "member") ? u.piece.box : null;

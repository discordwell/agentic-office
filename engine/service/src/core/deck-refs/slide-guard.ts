// What the effect guard holds at the deck's level, beside verifyDeckEffect's units and slide parts: the slides read
// back in the order the effect declares; slide ids and creation ids unique where they were; every slide in exactly one
// section while a section list exists, and every slide the batch did not name in the section it had; every custom show
// listing the slides it listed, less the ones the batch deleted; every relationship presentation.xml names resolving;
// and docProps/app.xml's counts true of the deck where they were true before.
import type { DeckEffect, DeckEffectDiff } from "@agentic-office/contracts";
import type { AnchorId, SlideKey } from "@agentic-office/types";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { partKey, relationshipsOf } from "../opc/index.ts";
import type { DeckState } from "../pieces/state.ts";
import type { DeckModel } from "../pml/index.ts";
import { statedSlideIds } from "../pml/presentation.ts";
import { EXT_PROPS, kid, R } from "../pml/xml.ts";
import { attributesOf, isElement, prefixOf, resolvePrefix, textContent } from "../xml/access.ts";
import { decodeAttribute } from "../xml/escape.ts";
import { appPropsPart } from "./app-props.ts";
import { partTokens } from "./slide-holders.ts";

type Diff = DeckEffectDiff;
const diff = (anchor: AnchorId | null, what: Diff["what"], detail: string): Diff => ({
  anchor,
  what,
  detail,
});

const repeats = (xs: readonly number[]): Set<number> =>
  new Set(xs.filter((x, k) => xs.indexOf(x) !== k));

function orderDiffs(after: DeckState, effect: DeckEffect): Diff[] {
  const bound = bindDeckAnchors(after.deck, after.anchors);
  const order = after.deck.slides.map((s) => bound.anchorOf(s.key, "slide", []) ?? "?");
  const same =
    order.length === effect.slideOrder.length && order.every((a, i) => a === effect.slideOrder[i]);
  return same
    ? []
    : [
        diff(
          null,
          "declared_unit_differs",
          `the slides read back as ${order.join(", ")}, declared ${effect.slideOrder.join(", ")}`,
        ),
      ];
}

function idDiffs(was: DeckState, now: DeckState): Diff[] {
  const out: Diff[] = [];
  const [before, after] = [was.deck, now.deck];
  const had = repeats(statedSlideIds(was.doc, before.part));
  for (const id of repeats(statedSlideIds(now.doc, after.part)))
    if (!had.has(id)) out.push(diff(null, "id_not_unique", `slide id ${id} repeats`));
  const old = new Set(before.slides.map((s) => s.key));
  for (const s of after.slides)
    if (!old.has(s.key) && (s.key < 256 || s.key >= 2 ** 31))
      out.push(diff(null, "id_not_unique", `slide id ${s.key} is outside 256 to 2^31 - 1`));
  const created = (d: DeckModel): number[] => d.slides.flatMap((s) => s.creationId ?? []);
  const hadCreated = repeats(created(before));
  for (const id of repeats(created(after)))
    if (!hadCreated.has(id)) out.push(diff(null, "id_not_unique", `creation id ${id} repeats`));
  return out;
}

const sectionOf = (d: DeckModel, key: SlideKey): string | null =>
  d.sections.find((s) => s.slides.includes(key))?.name ?? null;
const sectionsHolding = (d: DeckModel, key: SlideKey): number =>
  d.sections.reduce((n, s) => n + s.slides.filter((k) => k === key).length, 0);

/** The slide ids the deck's sections list that no slide of it has, as a slide deleted by a script leaves its own there. */
const strangers = (d: DeckModel): Set<SlideKey> =>
  new Set(d.sections.flatMap((s) => s.slides).filter((k) => !d.slides.some((s) => s.key === k)));

function sectionDiffs(before: DeckState, after: DeckState, named: ReadonlySet<AnchorId>): Diff[] {
  const out: Diff[] = [];
  const a = after.deck;
  if (a.sections.length === 0) return out;
  const had = strangers(before.deck);
  const lost = strangers(a);
  for (const s of a.sections)
    for (const k of s.slides)
      if (lost.has(k) && !had.has(k))
        out.push(
          diff(
            null,
            "reference_unresolved",
            `section "${s.name}" lists slide id ${k}, not in the deck`,
          ),
        );
  const was = bindDeckAnchors(before.deck, before.anchors);
  const now = bindDeckAnchors(a, after.anchors);
  for (const s of a.slides) {
    const anchor = now.anchorOf(s.key, "slide", []);
    const old = before.deck.slides.find((x) => x.key === s.key);
    const kept = old !== undefined && was.anchorOf(old.key, "slide", []) === anchor;
    const n = sectionsHolding(a, s.key);
    if (n !== 1 && (!kept || sectionsHolding(before.deck, s.key) === 1))
      out.push(
        diff(
          anchor,
          kept && anchor !== null && !named.has(anchor)
            ? "untouched_unit_differs"
            : "declared_unit_differs",
          `slide ${s.key} is in ${n} sections`,
        ),
      );
    else if (
      kept &&
      anchor !== null &&
      !named.has(anchor) &&
      sectionOf(before.deck, s.key) !== sectionOf(a, s.key)
    )
      out.push(
        diff(
          anchor,
          "untouched_unit_differs",
          `{${anchor}} left section "${sectionOf(before.deck, s.key) ?? ""}" for "${sectionOf(a, s.key) ?? ""}"`,
        ),
      );
  }
  return out;
}

function showDiffs(before: DeckState, after: DeckState, gone: ReadonlySet<SlideKey>): Diff[] {
  const out: Diff[] = [];
  for (const show of before.deck.customShows) {
    const want = show.entries.map((e) => e.slide).filter((k) => k === null || !gone.has(k));
    const now = after.deck.customShows.find((s) => s.id === show.id && s.name === show.name);
    const got = now?.entries.map((e) => e.slide) ?? [];
    if (want.length !== got.length || want.some((k, i) => k !== got[i]))
      out.push(
        diff(
          null,
          "reference_unresolved",
          `custom show "${show.name}" lists ${got.join(", ")}, not ${want.join(", ")}`,
        ),
      );
  }
  return out;
}

/** The relationship ids presentation.xml's markup names that its relationships lack. */
function unresolved(s: DeckState): Set<string> {
  const main = s.deck.part;
  const t = partTokens(s.doc, main);
  const ids = new Set(relationshipsOf(s.doc, main).map((r) => r.id));
  const out = new Set<string>();
  for (let i = 0; t !== null && i < t.count; i++) {
    if (!isElement(t, i)) continue;
    for (const a of attributesOf(t, i)) {
      const pfx = prefixOf(a.name);
      if (pfx === "" || pfx === "xmlns" || resolvePrefix(t, i, pfx) !== R) continue;
      const id = decodeAttribute(a.raw);
      if (id !== "" && !ids.has(id)) out.add(id);
    }
  }
  return out;
}

/** Every relationship id presentation.xml names resolves, unless the draft before already left it dangling. */
function presentationDiffs(before: DeckState, after: DeckState): Diff[] {
  const had = unresolved(before);
  return [...unresolved(after)]
    .filter((id) => !had.has(id))
    .map((id) =>
      diff(
        null,
        "reference_unresolved",
        `${after.deck.part} names relationship ${id}, which it lacks`,
      ),
    );
}

/** app.xml's Slides, Notes and HiddenSlides as written, each null where the part does not state it. */
function counts(s: DeckState): (number | null)[] | null {
  const part = appPropsPart(s.doc);
  const t = part === null ? null : partTokens(s.doc, part);
  if (t === null) return null;
  return ["Slides", "Notes", "HiddenSlides"].map((name) => {
    const el = kid(t, t.root, name, EXT_PROPS);
    return el === undefined ? null : Number(textContent(t, el));
  });
}

const appWritten = (before: DeckState, effect: DeckEffect): boolean => {
  const part = appPropsPart(before.doc);
  return part !== null && effect.parts.some((p) => partKey(p) === partKey(part));
};

const deckCounts = (d: DeckModel): number[] => [
  d.slides.length,
  d.slides.filter((s) => s.notes !== null).length,
  d.slides.filter((s) => s.hidden).length,
];

/**
 * A count true before must be true after. Notes counts only where the batch wrote app.xml: a new notes slide that a
 * text op makes for a slide with none writes no app.xml, and PowerPoint counts again on its next save.
 */
function appDiffs(before: DeckState, after: DeckState, written: boolean): Diff[] {
  const was = counts(before);
  const now = counts(after);
  if (was === null || now === null) return [];
  const b = deckCounts(before.deck);
  const a = deckCounts(after.deck);
  const names = ["Slides", "Notes", "HiddenSlides"];
  return names.flatMap((name, i) =>
    was[i] === b[i] && now[i] !== null && now[i] !== a[i] && (name !== "Notes" || written)
      ? [
          diff(
            null,
            "declared_unit_differs",
            `docProps/app.xml says ${now[i]} ${name}, the deck has ${a[i]}`,
          ),
        ]
      : [],
  );
}

export function slideDeckDiffs(before: DeckState, after: DeckState, effect: DeckEffect): Diff[] {
  const named = new Set<AnchorId>([
    ...effect.declared.map((d) => d.anchor),
    ...effect.made.map((m) => m.anchor),
  ]);
  const removed = new Set(effect.removed.map((r) => r.anchor));
  const was = bindDeckAnchors(before.deck, before.anchors);
  const gone = new Set(
    before.deck.slides
      .filter((s) => removed.has(was.anchorOf(s.key, "slide", []) ?? ("" as AnchorId)))
      .map((s) => s.key),
  );
  return [
    ...orderDiffs(after, effect),
    ...idDiffs(before, after),
    ...sectionDiffs(before, after, named),
    ...showDiffs(before, after, gone),
    ...presentationDiffs(before, after),
    ...appDiffs(before, after, appWritten(before, effect)),
  ];
}

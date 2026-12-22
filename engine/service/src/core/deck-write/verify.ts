// The deck's effect guard: the draft saved and read back again must hold exactly what the batch declared. Every
// declared unit prints its declared line, level, bullet, marks and coloured spans included, and holds its box and its
// look; every other unit of the draft before prints the same line under the same anchor; the fit recomputed equals the
// receipt's; every part outside the effect's list is byte-identical; no shape id repeats that did not repeat before;
// every timing target and range, and every relationship id a slide names, still resolves, and no paragraph's links or
// picture bullet reach a target they did not; and every graphic frame still has its p:xfrm. Any difference refuses the
// batch with core_fault, and the draft does not move.
import type { DeckEffect, DeckEffectDiff, FontMetricsSource } from "@agentic-office/contracts";
import type { AnchorId, SlideKey } from "@agentic-office/types";
import { AnchorMapMismatch } from "../anchors/bind.ts";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { slideDeckDiffs } from "../deck-refs/slide-guard.ts";
import { namedSpids } from "../deck-refs/timing.ts";
import { packageParts, partKey, partXml, relationshipsOf, samePart } from "../opc/index.ts";
import type { DeckState } from "../pieces/state.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import { descendants, kid, P, R } from "../pml/xml.ts";
import { decodeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { fitFacts } from "./fit.ts";
import { paragraphCount, unitLine, unitsOf } from "./lines.ts";
import { declaredLine, lookKey, unitLook } from "./unit-look.ts";
import type { Unit } from "./units.ts";

type Diff = DeckEffectDiff;
const diff = (anchor: AnchorId | null, what: Diff["what"], detail: string): Diff => ({
  anchor,
  what,
  detail,
});

function declaredDiffs(after: DeckState, effect: DeckEffect): Diff[] {
  const units = unitsOf(
    bindDeckAnchors(after.deck, after.anchors),
    effect.declared.map((d) => d.anchor),
  );
  return effect.declared.flatMap((d) => {
    const u = units.get(d.anchor) ?? null;
    if (u === null)
      return [
        diff(
          d.anchor,
          "declared_unit_differs",
          `{${d.anchor}} names nothing in the draft read back`,
        ),
      ];
    const line = declaredLine(after, u);
    if (d.text !== null && line !== d.text)
      return [
        diff(
          d.anchor,
          "declared_unit_differs",
          `{${d.anchor}} shows "${line ?? ""}", declared "${d.text}"`,
        ),
      ];
    const box = u.kind === "piece" || u.kind === "member" ? u.piece.box : null;
    if (
      d.box !== null &&
      box !== null &&
      (box.x !== d.box.x || box.y !== d.box.y || box.w !== d.box.w || box.h !== d.box.h)
    )
      return [
        diff(
          d.anchor,
          "declared_unit_differs",
          `{${d.anchor}} sits at ${JSON.stringify(box)}, declared ${JSON.stringify(d.box)}`,
        ),
      ];
    const look = lookKey(unitLook(after, u));
    if (d.look !== null && look !== lookKey(d.look))
      return [
        diff(
          d.anchor,
          "declared_unit_differs",
          `{${d.anchor}} looks ${look}, declared ${lookKey(d.look)}`,
        ),
      ];
    return [];
  });
}

function untouchedDiffs(before: DeckState, after: DeckState, effect: DeckEffect): Diff[] {
  const skip = new Set<AnchorId>([
    ...effect.declared.map((d) => d.anchor),
    ...effect.removed.map((r) => r.anchor),
    ...effect.made.map((m) => m.anchor),
  ]);
  const b = bindDeckAnchors(before.deck, before.anchors);
  const a = bindDeckAnchors(after.deck, after.anchors);
  const anchors = before.anchors.entries.map((e) => e.anchor).filter((x) => !skip.has(x));
  const was = unitsOf(b, anchors);
  const now = unitsOf(a, anchors);
  const out: Diff[] = [];
  for (const anchor of anchors) {
    const u = was.get(anchor) ?? null;
    const v = now.get(anchor) ?? null;
    if (u === null) continue;
    if (v === null) {
      out.push(diff(anchor, "untouched_unit_differs", `{${anchor}} is gone and no op removed it`));
      continue;
    }
    const withText = paragraphCount(u) === 1 && paragraphCount(v) === 1;
    const l1 = unitLine(before, u, withText);
    const l2 = unitLine(after, v, withText);
    if (l1 !== l2)
      out.push(diff(anchor, "untouched_unit_differs", `{${anchor}}: ${l1 ?? ""} → ${l2 ?? ""}`));
  }
  return out;
}

function fitDiffs(
  before: DeckState,
  after: DeckState,
  effect: DeckEffect,
  fonts: FontMetricsSource,
): Diff[] {
  const bySlide = new Map<SlideKey, Set<AnchorId>>();
  const bound = bindDeckAnchors(after.deck, after.anchors);
  for (const f of effect.fit) {
    const n = bound.nodeOf(f.anchor);
    if (n !== null) bySlide.set(n.slide, (bySlide.get(n.slide) ?? new Set()).add(f.anchor));
  }
  const again = fitFacts(before, after, bySlide, fonts);
  return effect.fit.flatMap((f) => {
    const g = again.find((x) => x.anchor === f.anchor);
    const same =
      g !== undefined &&
      g.status === f.status &&
      g.needs === f.needs &&
      g.has === f.has &&
      g.lines === f.lines;
    return same
      ? []
      : [
          diff(
            f.anchor,
            "fit_differs",
            `{${f.anchor}}: ${f.status} declared, ${g?.status ?? "none"} recomputed`,
          ),
        ];
  });
}

function partDiffs(before: DeckState, after: DeckState, effect: DeckEffect): Diff[] {
  const allowed = new Set(effect.parts.map(partKey));
  const out: Diff[] = [];
  const names = new Set(
    [...packageParts(before.doc), ...packageParts(after.doc)].map((p) => p.name),
  );
  for (const name of names) {
    if (allowed.has(partKey(name))) continue;
    if (!samePart(before.doc, after.doc, name))
      out.push(diff(null, "part_outside_effect", `${name} changed outside the effect's parts`));
  }
  return out;
}

function ids(pieces: readonly PieceModel[]): number[] {
  return pieces.flatMap((p) => [p.fileId, ...ids(p.children)]);
}
const repeats = (xs: readonly number[]): Set<number> =>
  new Set(xs.filter((x, k) => xs.indexOf(x) !== k));

const idFaults = (slide: SlideModel): Diff[] =>
  [...repeats(ids(slide.pieces))].map((id) => diff(null, "id_not_unique", `shape id ${id} repeats on ${slide.part}`));

function timingFaults(t: XmlTokens, slide: SlideModel): Diff[] {
  const live = new Set(ids(slide.pieces));
  const named = slide.timing === null ? [] : namedSpids(t, slide.timing.src.token);
  const past = (slide.timing?.effects ?? []).flatMap((e) =>
    e.targets.flatMap(({ spid, paragraphs }) => {
      const n = findById(slide.pieces, spid)?.text?.paragraphs.length ?? 0;
      return paragraphs !== null && paragraphs[1] >= n && n > 0
        ? [`a range of ${slide.part} reaches paragraph ${paragraphs[1]} of shape ${spid}, past its last`]
        : [];
    }),
  );
  return [
    ...named.filter((spid) => !live.has(spid)).map((spid) => `the timing of ${slide.part} names shape ${spid}, which is not on it`),
    ...past,
  ].map((detail) => diff(null, "reference_unresolved", detail));
}

/** An r:id="" names no relationship: PowerPoint writes it on a next-slide or end-show action link. */
function relationshipFaults(state: DeckState, t: XmlTokens, slide: SlideModel): Diff[] {
  const rPfx = prefixFor(t, R);
  if (rPfx === null) return [];
  const rels = new Set(relationshipsOf(state.doc, slide.part).map((r) => r.id));
  return [...t.source.matchAll(new RegExp(`\\s${rPfx}:[A-Za-z]+="([^"]*)"`, "gu"))]
    .filter((m) => m[1] !== "" && !rels.has(m[1] ?? ""))
    .map((m) =>
      diff(
        null,
        "reference_unresolved",
        `${slide.part} names relationship ${m[1] ?? ""}, which it lacks`,
      ),
    );
}

function frameFaults(t: XmlTokens, slide: SlideModel): Diff[] {
  const cSld = kid(t, t.root, "cSld", P);
  return (cSld === undefined ? [] : descendants(t, cSld, "graphicFrame", P))
    .filter((f) => kid(t, f, "xfrm", P) === undefined)
    .map(() =>
      diff(null, "graphic_frame_unplaced", `a graphic frame of ${slide.part} has no p:xfrm`),
    );
}

/** What a slide's part names that is not there, or has twice or nowhere. */
function slideFaults(state: DeckState, slide: SlideModel): Diff[] {
  const read = partXml(state.doc, slide.part);
  if (read === undefined || !read.ok)
    return [...idFaults(slide), diff(null, "reference_unresolved", `${slide.part} does not read back`)];
  const t = read.xml.tokens;
  return [...idFaults(slide), ...timingFaults(t, slide), ...relationshipFaults(state, t, slide), ...frameFaults(t, slide)];
}

/** The slide's faults less those it had before the batch, an input's own, which stop no write. */
function slideDiffs(before: DeckState, after: DeckState, slide: SlideModel): Diff[] {
  const old = before.deck.slides.find((s) => s.key === slide.key);
  const had = new Set(old === undefined ? [] : slideFaults(before, old).map((d) => d.detail));
  return slideFaults(after, slide).filter((d) => !had.has(d.detail));
}

function findById(pieces: readonly PieceModel[], id: number): PieceModel | null {
  for (const p of pieces) {
    if (p.fileId === id) return p;
    const hit = findById(p.children, id);
    if (hit !== null) return hit;
  }
  return null;
}

/**
 * Each paragraph in both drafts names no relationship target it did not name before, but for a link its op wrote: a
 * moved paragraph's carried links, hover links and picture bullets reach what they reached. A write may drop one.
 */
function linkDiffs(before: DeckState, after: DeckState, effect: DeckEffect): Diff[] {
  const b = bindDeckAnchors(before.deck, before.anchors);
  const a = bindDeckAnchors(after.deck, after.anchors);
  const out: Diff[] = [];
  for (const e of after.anchors.entries) {
    if (e.kind !== "paragraph") continue;
    const u = unitsOf(b, [e.anchor]).get(e.anchor) ?? null;
    const v = unitsOf(a, [e.anchor]).get(e.anchor) ?? null;
    if (u?.kind !== "paragraph" || v?.kind !== "paragraph") continue;
    const given = effect.declared.find((d) => d.anchor === e.anchor)?.links ?? [];
    const had = new Set([...targets(before, u), ...given.map((to) => `hlinkClick@id→${to}`)]);
    const strange = [...new Set(targets(after, v))].filter((x) => !had.has(x));
    if (strange.length > 0)
      out.push(
        diff(
          e.anchor,
          "reference_unresolved",
          `{${e.anchor}} names ${strange.join(", ")}, not among ${[...had].join(", ") || "nothing"}`,
        ),
      );
  }
  return out;
}

/** Every r:* the paragraph's own XML holds, as `element@attribute→target`: a:hlinkClick, a:hlinkMouseOver, a:blip. */
function targets(state: DeckState, u: Extract<Unit, { kind: "paragraph" }>): string[] {
  const para = u.body.body.paragraphs[u.paragraph];
  const read = partXml(state.doc, u.body.part);
  if (para === undefined || read === undefined || !read.ok) return [];
  const t = read.xml.tokens;
  // A paragraph carried into a part that binds no r: prefix declares r itself (run-rels.ts).
  const rPfx = prefixFor(t, R) ?? "r";
  const rels = relationshipsOf(state.doc, u.body.part);
  const xml = t.source.slice(para.src.from, para.src.to);
  return [...xml.matchAll(new RegExp(`\\s${rPfx}:([A-Za-z]+)="([^"]*)"`, "gu"))].flatMap((m) => {
    const id = decodeAttribute(m[2] ?? "");
    if (id === "") return [];
    const el = /^<([^\s/>]+)/u.exec(xml.slice(xml.lastIndexOf("<", m.index)))?.[1] ?? "";
    const hit = rels.find((x) => x.id === id);
    const to = hit === undefined ? `missing ${id}` : (hit.part ?? hit.target);
    return [`${el.slice(el.indexOf(":") + 1)}@${m[1] ?? ""}→${to}`];
  });
}

export function verifyDeckEffect(
  before: DeckState,
  after: DeckState,
  effect: DeckEffect,
  fonts: FontMetricsSource,
): DeckEffectDiff[] {
  const touched = new Set(effect.parts.map(partKey));
  const slides = after.deck.slides.filter((s) => touched.has(partKey(s.part)));
  try {
    bindDeckAnchors(after.deck, after.anchors);
  } catch (e) {
    if (e instanceof AnchorMapMismatch)
      return [
        diff(
          null,
          "untouched_unit_differs",
          `the anchors do not fit the draft read back: ${e.message}`,
        ),
      ];
    throw e;
  }
  return [
    ...declaredDiffs(after, effect),
    ...untouchedDiffs(before, after, effect),
    ...fitDiffs(before, after, effect, fonts),
    ...partDiffs(before, after, effect),
    ...slides.flatMap((s) => slideDiffs(before, after, s)),
    ...linkDiffs(before, after, effect),
    ...slideDeckDiffs(before, after, effect),
  ];
}

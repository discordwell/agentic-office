// The look and place phases of a deck batch: pictures, then style ops in the batch's order, then match, then place,
// each planned against the draft the batch names. Every guard runs before anything is written, so a refusal writes
// nothing. The plan is written into the package, the model read back, the anchors carried through any restack, the
// written draft checked against what each op meant, and the effect declared for verifyDeckEffect. FormatCore runs
// these after the text phases and owns the save and the receipt text.
import type {
  DeckDeparture,
  DeckEffect,
  DeckNote,
  FitFact,
  RefusalReason,
} from "@agentic-office/contracts";
import { digest } from "@agentic-office/crypto/keyless";
import type {
  AnchorId,
  Box,
  ConnectOp,
  OpId,
  PartName,
  PictureOp,
  PlaceOp,
  StyleOp,
} from "@agentic-office/types";
import { AnchorMapMismatch } from "../../anchors/bind.ts";
import { bindDeckAnchors } from "../../anchors/deck-bind.ts";
import { inheritDeckAnchors } from "../../anchors/deck-inherit.ts";
import { packagePart, partBytes, samePart } from "../../opc/index.ts";
import type { DeckState } from "../../pieces/state.ts";
import { pieceLink } from "../../pieces/text.ts";
import { readDeck } from "../../pml/index.ts";
import { settleGroups } from "../../deck-write/anchors.ts";
import { declareUnits } from "../../deck-write/declared.ts";
import { fitFacts } from "../../deck-write/fit.ts";
import { joined, stops } from "../../deck-write/expect.ts";
import { unitAt } from "../../deck-write/units.ts";
import type { Facts } from "../../deck-write/work.ts";
import { classLook } from "./class-write.ts";
import { compileLook } from "./compile.ts";
import { planConnect } from "./connect.ts";
import { growGroups } from "./grow.ts";
import { leadConnectors } from "./lead.ts";
import { classLines, departures, matchLeftovers, missedLook, reach } from "./facts.ts";
import { planMatch } from "./match.ts";
import { restackEdits } from "./order.ts";
import { planPicture } from "./picture.ts";
import { planPlace } from "./place.ts";
import { withInner } from "./place-onto.ts";
import { fitted } from "./row-fit.ts";
import { anchorLook } from "./set-look.ts";
import { planTheme } from "./theme.ts";
import { LookWork, type LookContext } from "./work.ts";
import { planFile } from "./file.ts";

export type DeckLookOp = PlaceOp | PictureOp | StyleOp | ConnectOp;

export type DeckLookOutcome =
  | {
      readonly ok: true;
      readonly next: DeckState;
      readonly effect: DeckEffect;
      /** The receipt's pieces: each placed, re-imaged or re-texted piece's box before and after. */
      readonly pieces: readonly {
        readonly op: OpId;
        readonly anchor: AnchorId;
        readonly before: Box | null;
        readonly after: Box | null;
        readonly what: string;
      }[];
      readonly departures: {
        readonly added: readonly DeckDeparture[];
        readonly fixed: readonly DeckDeparture[];
        readonly left: readonly DeckDeparture[];
      };
      /** A class or theme write: the slides whose look changed and their pieces. */
      readonly reach: { readonly slides: number; readonly pieces: number } | null;
      /** The card's deck-wide lines: class and theme writes with their reach. */
      readonly deckWide: readonly string[];
      /** Each member a class write moved, with the look it took. */
      readonly members: readonly { readonly anchor: AnchorId; readonly look: string }[];
      /** Each class write with the members that took its look. */
      readonly classes: readonly { readonly id: string; readonly members: readonly AnchorId[] }[];
      /** "the old image, which nothing else used". */
      readonly removedWith: readonly string[];
      /** The receipt's new units: the copies a row op added. */
      readonly made: Facts["made"];
      /** What the receipt says beside them: a layout kept as it was, a face drawn by another, a departure left. */
      readonly said: readonly string[];
      readonly notes: readonly DeckNote[];
      readonly fit: readonly FitFact[];
      /** Parts the batch added, for the names a replay must take again. */
      readonly newParts: readonly PartName[];
    }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };

/** A deck call holds up to 400 ops: a deck-wide rename is often more than 100 edits. */
const MAX_OPS = 400;
const PHASE: Readonly<Record<DeckLookOp["op"], number>> = {
  replace_picture: 0,
  set_look: 1,
  set_theme: 1,
  match: 2,
  place: 3,
  set_file: 4,
  connect: 5,
};

/** Each distinct target of a set_look, every expect mismatch among them in one refusal. */
function planSetLook(
  w: LookWork,
  op: Extract<DeckLookOp, { op: "set_look" }>,
  index: number,
  id: OpId,
): RefusalReason | null {
  let r: RefusalReason | null = null;
  for (const t of op.targets.filter(
    (x, k) => op.targets.findIndex((y) => JSON.stringify(y) === JSON.stringify(x)) === k,
  )) {
    r = joined(
      r,
      "class" in t ? classLook(w, op, t.class, index, id) : anchorLook(w, op, t, index, id),
    );
    if (stops(r)) return r;
  }
  return r;
}

function plan(w: LookWork, op: DeckLookOp, index: number, id: OpId): RefusalReason | null {
  switch (op.op) {
    case "replace_picture":
      return planPicture(w, op, index, id);
    case "set_look":
      return planSetLook(w, op, index, id);
    case "set_theme":
      return planTheme(w, op, index);
    case "match":
      return planMatch(w, op, index, id);
    case "place":
      return planPlace(w, op, index, id);
    case "set_file":
      return planFile(w, op, index);
    case "connect":
      return planConnect(w, op, index, id);
  }
}

function sameBytes(draft: DeckState, doc: DeckState["doc"], part: PartName): boolean {
  const a = packagePart(draft.doc, part);
  const b = packagePart(doc, part);
  return a === undefined || b === undefined ? a === b : samePart(draft.doc, doc, part);
}

const refused = (reason: RefusalReason, index: number | null): DeckLookOutcome => ({
  ok: false,
  reason,
  index,
});
const fault = (id: string): DeckLookOutcome =>
  refused({ code: "core_fault", guard: "post_write_check", id }, null);

/** The first written picture that does not hold its image or its alt text, or null. */
function missedPicture(w: LookWork, next: DeckState): string | null {
  const b = bindDeckAnchors(next.deck, next.anchors);
  for (const p of w.pictures) {
    const r = unitAt(b, p.anchor);
    const piece =
      r.ok && (r.value.kind === "piece" || r.value.kind === "member") ? r.value.piece : null;
    if (piece === null) return `{${p.anchor}} names nothing in the written draft`;
    if ((piece.alt ?? "") !== p.alt)
      return `{${p.anchor}} has alt text "${piece.alt ?? ""}", the op wrote "${p.alt}"`;
    if (p.altTitle !== undefined && (piece.altTitle ?? "") !== p.altTitle)
      return `{${p.anchor}} has the alt title "${piece.altTitle ?? ""}", the op wrote "${p.altTitle}"`;
    const link = r.ok ? pieceLink(next.doc, r.value.slide.part, piece) : null;
    if (p.link !== undefined && (link ?? "") !== p.link)
      return `{${p.anchor}} leads to "${link ?? ""}", the op wrote "${p.link}"`;
    const media = piece.picture?.media ?? null;
    const bytes = media === null ? undefined : partBytes(next.doc, media);
    if (
      p.digest !== null &&
      (bytes === undefined || !bytes.ok || digest("sha256", bytes.bytes) !== `sha256:${p.digest}`)
    )
      return `{${p.anchor}} does not show the image the op wrote`;
  }
  return null;
}

function anchorsAfter(
  w: LookWork,
  draft: DeckState,
  ctx: LookContext,
  deck: DeckState["deck"],
): DeckState["anchors"] | string {
  const moved = restackEdits(w);
  const made = w.added.map((a) => ({
    op: a.op,
    anchor: a.anchor,
    kind: a.kind,
    to: a.to,
  }));
  // A bullet set or taken away changes which paragraphs form a bullet group, and a copy brings its piece's
  // paragraphs: deck-write/anchors.ts settles their anchors.
  const touched = new Set([
    ...[...w.d.bodies.values()].map((b) => b.loc.slide.key),
    ...w.added.map((a) => a.slide.key),
  ]);
  try {
    const restacked =
      moved.length === 0 && made.length === 0
        ? draft.anchors
        : inheritDeckAnchors(draft.anchors, { moved, made, slides: [], removed: [] }, ctx.draft);
    const map = settleGroups(w.d, deck, withInner(w, deck, restacked), touched);
    bindDeckAnchors(deck, map);
    return map;
  } catch (e) {
    if (e instanceof AnchorMapMismatch) return `anchors: ${e.message}`;
    throw e;
  }
}

type Indexed = { readonly op: DeckLookOp; readonly index: number };

/** Each op planned in its turn; the refusal of the first that has a problem, with what else is wrong like it. */
function planned(w: LookWork, ops: readonly Indexed[]): DeckLookOutcome | null {
  let refusal: RefusalReason | null = null;
  let at = 0;
  for (const { op, index } of ops) {
    const r = joined(refusal, plan(w, op, index, w.opId(index)));
    if (r !== null && refusal === null) at = index;
    refusal = r;
    if (stops(r)) break;
  }
  return refusal === null ? null : refused(refusal, at);
}

const ledOr = (why: RefusalReason | null): DeckLookOutcome | null => (why === null ? null : refused(why, null));

/** The batch applied; a row whose words are to fit it (`fit`) at the largest size at which they do (row-fit.ts). */
export function applyDeckLook(
  draft: DeckState,
  ops: readonly DeckLookOp[],
  ctx: LookContext,
): DeckLookOutcome {
  const at = (share: number): DeckLookOutcome => applyAt(draft, ops, ctx, share);
  const index = ops.findIndex((op) => op.op === "place" && op.row?.fit === true);
  const op = ops[index];
  if (op?.op !== "place") return at(1);
  const r = fitted(draft, { op, index }, ctx.fonts, at);
  return "ok" in r ? r : refused(r, index);
}

/** The batch with a row's words at `share` of their size. */
function applyAt(
  draft: DeckState,
  ops: readonly DeckLookOp[],
  ctx: LookContext,
  share: number,
): DeckLookOutcome {
  if (ops.length === 0) return refused({ code: "no_change", index: 0, why: "empty_batch" }, null);
  if (ops.length > MAX_OPS)
    return refused(
      { code: "limit_exceeded", limit: "ops_per_call", max: MAX_OPS, got: ops.length },
      null,
    );
  const w = new LookWork(draft, ctx);
  w.share = share;
  for (const op of ops) if (op.op === "place") for (const t of op.targets) w.placed.add(t.anchor);
  const order: Indexed[] = ops
    .map((op, index) => ({ op, index }))
    .sort((a, b) => PHASE[a.op.op] - PHASE[b.op.op] || a.index - b.index);
  const connects = order.filter((x) => x.op.op === "connect");
  const no =
    planned(w, order.filter((x) => x.op.op !== "connect")) ??
    ledOr(leadConnectors(w)) ??
    planned(w, connects);
  if (no !== null) return no;
  growGroups(w);
  const c = compileLook(w);
  if (!c.ok) return refused(c.reason, null);
  // Every value the batch sets is already the file's: the ops wrote the bytes that were there.
  if (c.built.parts.every((p) => sameBytes(draft, c.built.doc, p)))
    return refused(
      { code: "no_change", index: order[0]?.index ?? 0, why: "already_formatted" },
      order[0]?.index ?? 0,
    );
  const read = readDeck(c.built.doc);
  if (!read.ok)
    return fault(`the model of the written deck: ${read.refusal.reason} ${read.refusal.detail}`);
  const anchors = anchorsAfter(w, draft, ctx, read.model);
  if (typeof anchors === "string") return fault(anchors);
  const next: DeckState = { doc: c.built.doc, deck: read.model, anchors };
  const missed = missedLook(w, next) ?? missedPicture(w, next);
  if (missed !== null) return fault(missed);
  const live = new Set(anchors.entries.map((e) => e.anchor));
  const had = new Set(draft.anchors.entries.map((e) => e.anchor));
  const declared = declareUnits(next, w.d.facts.declared, live);
  if (!declared.ok) return fault(declared.why);
  const fit = fitFacts(draft, next, w.fit, ctx.fonts);
  departures(w, next);
  classLines(w, next);
  matchLeftovers(w, ctx.fonts);
  const copyOp = new Map(w.added.map((a) => [a.anchor, a.op]));
  const effect: DeckEffect = {
    format: "pptx",
    declared: declared.units,
    made: anchors.entries.flatMap((e) =>
      had.has(e.anchor)
        ? []
        : [{ op: copyOp.get(e.anchor) ?? w.opId(0), anchor: e.anchor, kind: e.kind, from: null }],
    ),
    removed: anchors.retired
      .slice(draft.anchors.retired.length)
      .map((r) => ({ op: r.byOp ?? w.opId(0), anchor: r.anchor })),
    slideOrder: read.model.slides.flatMap((s) =>
      anchors.entries.filter((e) => e.slide === s.key && e.kind === "slide").map((e) => e.anchor),
    ),
    fit,
    parts: c.built.parts,
  };
  return {
    ok: true,
    next,
    effect,
    pieces: w.facts.pieces,
    departures: w.facts.departures,
    reach: reach(w, next),
    deckWide: w.facts.deckWide,
    members: w.facts.members,
    classes: w.facts.classes,
    removedWith: c.built.unreached.map((p) => `${p}, which nothing else used`),
    made: w.d.facts.made,
    said: w.facts.said,
    notes: [...w.d.facts.notes, ...w.facts.notes],
    fit,
    newParts: c.built.parts.filter(
      (p) => packagePart(draft.doc, p) === undefined && packagePart(next.doc, p) !== undefined,
    ),
  };
}

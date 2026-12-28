// Every place in a deck that names a shape or a slide is one DeckReferenceHolder, so an op asks one registry and a
// missing holder fails closed. A holder reads one slide's change, every piece the batch deletes and every body whose
// paragraphs it inserts, deletes or moves, and answers with token edits on the slide part, the lines the receipt
// lists, or the refusal. One combiner turns every holder's edits into splices, so a time node one holder removes and
// a range another renumbers never collide. holders-list.ts registers the holders. run_rels is the one answered
// outside the registry, for the reason its entry in run-rels.ts gives.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName } from "@agentic-office/types";
import type { BoundDeck } from "../anchors/deck-bind.ts";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import { attributesOf, elementRange } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

export type DeckHolderKind =
  | "timing_targets"
  | "timing_ranges"
  | "builds"
  | "slide_links"
  | "connectors"
  | "comments"
  | "sections"
  | "custom_shows"
  | "unknown_ext"
  | "run_rels";
export type DeckChangeKind = "piece_deleted" | "paragraphs" | "slide_deleted";

/** Which holders must answer each kind of change. */
export const NEEDS: Readonly<Record<DeckChangeKind, readonly DeckHolderKind[]>> = {
  piece_deleted: ["timing_targets", "builds", "connectors", "comments", "unknown_ext", "run_rels"],
  paragraphs: ["timing_ranges", "builds", "unknown_ext", "run_rels"],
  slide_deleted: [
    "timing_targets",
    "timing_ranges",
    "builds",
    "slide_links",
    "connectors",
    "comments",
    "sections",
    "custom_shows",
    "unknown_ext",
    "run_rels",
  ],
};

/** Where each paragraph of one body went: its new index, or deleted, or moved to another body. */
export type ParaFate = number | "deleted" | "moved";
export interface BodyChange {
  /** The piece's p:cNvPr id, which p:spTgt names. */
  readonly spid: number;
  readonly anchor: AnchorId;
  readonly fates: readonly ParaFate[];
  /** New indexes of paragraphs the batch added to the body, moved-in ones among them. */
  readonly added: readonly number[];
}
export interface DeletedPiece {
  readonly anchor: AnchorId;
  readonly piece: PieceModel;
  /** Its id and every member's: what timing, builds, connectors and comments may name. */
  readonly ids: readonly number[];
}
/** One slide's change, as every holder reads it. */
export interface SlideChange {
  readonly op: OpId;
  readonly slide: SlideModel;
  /** The slide part's tokens in the draft before the batch. */
  readonly t: XmlTokens;
  readonly deleted: readonly DeletedPiece[];
  readonly bodies: readonly BodyChange[];
  /** The slide itself is deleted: what its own part and the parts only it reaches hold goes with it. */
  readonly slideDeleted?: boolean;
}
export interface HolderContext {
  readonly doc: OpenDocument;
  readonly bound: BoundDeck;
  /** Elements an earlier holder of this change removes, so a later one sees what is left. */
  readonly removed: Set<number>;
  /** The anchor of a piece on the slide by its id, for refusals that list pieces. */
  anchorOfId(id: number): AnchorId | null;
}

/** A holder's answer: elements to remove and attributes to set, by token of the slide part. */
export type TokenEdit =
  | { readonly remove: number }
  | { readonly token: number; readonly attr: string; readonly value: string };
/** A splice on a part only the slide reaches, such as its comments. */
export interface PartSplice {
  readonly part: PartName;
  readonly splice: XmlSplice;
}
export type HolderResult =
  | {
      readonly ok: true;
      readonly edits: readonly TokenEdit[];
      readonly beside?: readonly PartSplice[];
      /** The receipt's removedWith lines. */
      readonly removed: readonly string[];
      /** What the receipt says beside them: a new bullet that shows from the start while the others build. */
      readonly said: readonly string[];
    }
  | { readonly ok: false; readonly reason: RefusalReason };

export interface DeckReferenceHolder {
  readonly kind: DeckHolderKind;
  readonly answers: readonly DeckChangeKind[];
  rewrite(ctx: HolderContext, change: SlideChange): HolderResult;
}

export const NOTHING: Extract<HolderResult, { ok: true }> = { ok: true, edits: [], removed: [], said: [] };

/**
 * A holder whose names all live in the slide's own part or in parts only the slide reaches: on a slide deleted they go
 * with it, and on any other change `rewrite` answers.
 */
export function inSlide(
  kind: DeckHolderKind,
  answers: readonly Exclude<DeckChangeKind, "slide_deleted">[],
  rewrite: DeckReferenceHolder["rewrite"],
): DeckReferenceHolder {
  return {
    kind,
    answers: [...answers, "slide_deleted"],
    rewrite: (ctx, change) => (change.slideDeleted === true ? NOTHING : rewrite(ctx, change)),
  };
}

/** The holders a change needs from this registry, or the kinds it lacks: an op then refuses, never half-applies. */
export function holdersFor(
  kinds: readonly DeckChangeKind[],
  registry: readonly DeckReferenceHolder[],
):
  | { readonly ok: true; readonly holders: readonly DeckReferenceHolder[] }
  | { readonly ok: false; readonly missing: readonly DeckHolderKind[] } {
  const wanted = new Set(kinds.flatMap((k) => NEEDS[k]));
  const missing = [...wanted].filter(
    (k) => !registry.some((h) => h.kind === k && kinds.some((c) => h.answers.includes(c))),
  );
  if (missing.length > 0) return { ok: false, missing };
  return { ok: true, holders: registry.filter((h) => wanted.has(h.kind)) };
}

/**
 * The splices of every holder's edits on one part: an element removed with everything inside it, an attribute set in
 * place where it is written, or added at the end of its start tag. An edit inside a removed element is dropped.
 */
export function combineEdits(t: XmlTokens, edits: readonly TokenEdit[]): XmlSplice[] {
  const cuts = edits
    .flatMap((e) => ("remove" in e ? [elementRange(t, e.remove)] : []))
    .sort((a, b) => a.from - b.from || b.to - a.to);
  const outer: { from: number; to: number }[] = [];
  for (const c of cuts) {
    const last = outer.at(-1);
    if (last !== undefined && c.from < last.to) continue;
    outer.push(c);
  }
  const inside = (at: number): boolean => outer.some((c) => c.from <= at && at < c.to);
  const out: XmlSplice[] = outer.map((c) => ({ from: c.from, to: c.to, text: "" }));
  const done = new Set<string>();
  for (const e of edits) {
    if ("remove" in e || inside(t.start[e.token] ?? 0)) continue;
    const key = `${e.token}|${e.attr}`;
    if (done.has(key)) continue;
    done.add(key);
    const a = attributesOf(t, e.token).find((x) => x.name === e.attr);
    const value = escapeAttribute(e.value, '"');
    if (a !== undefined) out.push({ from: a.valueStart, to: a.valueEnd, text: value });
    else {
      const end = t.nameEnd[e.token] ?? 0;
      out.push({ from: end, to: end, text: ` ${e.attr}="${value}"` });
    }
  }
  return out;
}

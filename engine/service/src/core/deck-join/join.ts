// Two versions of a deck made into one: what `theirs` did to the base goes onto `now`, piece by piece, and all that
// theirs did not touch stays in now as it is, to the byte.
import type { DraftRev, OpId, PartName, ProposalId, SlideKey } from "@agentic-office/types";
import { deckAnchors } from "../anchors/deck-names.ts";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import type { Act, Acts } from "../deck-compare/acts.ts";
import { actsOf } from "../deck-compare/acts.ts";
import { piecesIn } from "../deck-compare/pair-pieces.ts";
import { compareDecks, type DeckDiff } from "../deck-compare/deck.ts";
import { newsOf } from "../deck-compare/news.ts";
import type { DeckSide } from "../deck-compare/side.ts";
import type { BodyDiff } from "../deck-compare/text.ts";
import { applyDeckWrites } from "../deck-write/apply.ts";
import { PartPlan } from "../deck-write/parts.ts";
import { packMetrics } from "../fit/index.ts";
import { savePackage } from "../opc/index.ts";
import { deckRecorded } from "../own-record.ts";
import { readDeck } from "../pml/index.ts";
import { plainText } from "../pieces/text.ts";
import { pieceLabel } from "../pieces/views.ts";
import type { ChartAsk } from "./chart.ts";
import { withDiagrams } from "./diagrams.ts";
import { bringFonts, withoutSpareFonts } from "./fonts.ts";
import { listGrounds, mergeDeck, mergeGround } from "./ground.ts";
import { Merge, type Clashed, type JoinNote } from "./merge.ts";
import { Slides } from "./slides.ts";
import { withoutSpares } from "./spare.ts";
import { withWholeSpans } from "./spans.ts";
import { walked, type Walked } from "./turn.ts";

export interface JoinAsk {
  readonly prefer: "now" | "theirs";
  /** Which acts of theirs are wanted. */
  readonly wanted: (act: Act) => boolean;
}
export type DeckJoinOutcome =
  /** `own`: what now did to the base. `went`: by theirs' slides that now has not, by their ids, what each is called in the file. */
  | { readonly ok: true; readonly bytes: Uint8Array | null; readonly clashes: readonly Clashed[]; readonly notes: readonly JoinNote[]; readonly own: readonly Act[]; readonly went: ReadonlyMap<SlideKey, SlideKey> }
  | { readonly ok: false; readonly why: string };

/** A paragraph's words in the comparison's first deck, by the difference of the body it is in. */
function wordsIn(d: DeckDiff): (body: BodyDiff, a: number) => string {
  const by = new Map<BodyDiff, readonly string[]>();
  for (const s of d.slides) {
    const slide = d.ctx.a.s.deck.slides[s.a];
    if (s.notes !== null && typeof s.notes !== "string") by.set(s.notes, (slide?.notes?.body?.paragraphs ?? []).map(plainText));
    for (const p of s.sheet.pieces) {
      if (p.body !== null) by.set(p.body, (p.a.piece.text?.paragraphs ?? []).map(plainText));
      for (const c of p.table?.cells ?? []) by.set(c.body, (p.a.piece.table?.rows[c.row]?.cells[c.col]?.text.paragraphs ?? []).map(plainText));
    }
  }
  for (const g of d.standing) for (const p of g.sheet?.pieces ?? []) if (p.body !== null) by.set(p.body, (p.a.piece.text?.paragraphs ?? []).map(plainText));
  return (body, a) => by.get(body)?.[a] ?? "";
}

export const walkedFrom = (d: DeckDiff, acts: Acts, turned: boolean): Walked => walked(d, acts, turned, wordsIn(d));

/** Theirs' slides, layouts and masters by the parts of now they are. */
function knownParts(t: DeckDiff, n: DeckDiff): Map<PartName, PartName> {
  const [theirs, now] = [t.ctx.b.s.deck, n.ctx.b.s.deck];
  const out = new Map<PartName, PartName>([[theirs.part, now.part]]);
  for (const [a, b] of t.slidePairs) {
    const [x, y] = [theirs.slides[b]?.part, now.slides[n.slidePairs.get(a) ?? -1]?.part];
    if (x !== undefined && y !== undefined) out.set(x, y);
  }
  for (const kind of ["masters", "layouts"] as const)
    for (const [a, b] of t.grounds[kind]) {
      const to = n.grounds[kind].get(a);
      if (to !== undefined) out.set(b, to);
    }
  if (theirs.notesMaster !== null && now.notesMaster !== null) out.set(theirs.notesMaster.part, now.notesMaster.part);
  return out;
}

/** Writes the figures of charts that both changed, or that another program wrote, by the engine's own chart writer. */
function withFigures(m: Merge, doc: DeckSide["doc"], asks: readonly ChartAsk[]): { readonly doc: DeckSide["doc"] } | { readonly why: string } {
  let at = doc;
  for (const ask of asks) {
    const read = readDeck(at);
    if (!read.ok) return { why: read.refusal.detail };
    const deck = read.model;
    const anchors = deckAnchors(deck);
    const slide = deck.slides.find((s) => s.key === ask.slide);
    const piece = piecesIn(slide?.pieces ?? []).find((p) => p.piece.fileId === ask.shape);
    const anchor = piece === undefined ? null : bindDeckAnchors(deck, anchors).anchorOf(ask.slide as SlideKey, piece.path.length > 1 ? "member" : "piece", piece.path);
    if (piece === undefined || anchor === null) return { why: "the chart is not where it was" };
    const r = applyDeckWrites(
      { doc: at, deck, anchors },
      [
        {
          op: "chart_data",
          anchor,
          expect: pieceLabel(piece.piece, null),
          ...(ask.categories === null ? {} : { categories: ask.categories }),
          series: ask.series.map(({ from, name, values }) => ({ name, values, ...(from === null ? {} : { keptOf: from }) })),
          after: ask.series.map((s) => s.from ?? s.name),
          remove: [],
          colours: "series",
        },
      ],
      { base: 0 as DraftRev, draft: 1 as DraftRev, proposal: "join" as ProposalId, firstOp: 1 as OpId, classes: false, usedParts: new Set(), fonts: packMetrics() },
    );
    if (r.ok) at = r.next.doc;
    else {
      const why = "detail" in r.reason ? String(r.reason.detail) : r.reason.code;
      m.notes.push({ code: "not_brought", said: `The figures that \`theirs\` changed in this chart did not come over: ${why}. \`differs\` has them.`, at: ask.at });
    }
  }
  return { doc: at };
}

/** `t`: base against theirs, as `walkedFrom` gives it; `now`: the file it goes onto. */
export function joinDecks(t: Walked, base: DeckSide, now: DeckSide, ask: JoinAsk): DeckJoinOutcome {
  const own = compareDecks(base, now, newsOf(t.diff));
  const n = walkedFrom(own, actsOf(own), false);
  const m = new Merge(t, n, new PartPlan(now.doc), knownParts(t.diff, own), ask.prefer, ask.wanted);
  const slides = new Slides(m);
  for (const g of t.diff.standing) mergeGround(m, g);
  for (const s of t.diff.slides) slides.merge(s);
  slides.list();
  slides.sections(mergeDeck(m, t.diff.props));
  slides.comments.finish();
  listGrounds(m);
  bringFonts(m);
  m.finish();
  const built = m.plan.build();
  if (!built.ok) return { ok: false, why: built.refusal.detail };
  const apart = new Set<PartName>();
  const fonts = withoutSpareFonts(m, built.doc);
  if ("why" in fonts) return { ok: false, why: fonts.why };
  const spans = withWholeSpans(fonts.doc, m.tables, (part) => void apart.add(part));
  for (const part of apart) m.notes.push({ code: "cells_parted", said: `Cells that one of the two joined stand apart on slide ${now.deck.slides.findIndex((s) => s.part === part) + 1}: what the other did there came between them.`, at: null });
  if (!spans.ok) return { ok: false, why: spans.refusal.detail };
  const done = withFigures(m, spans.doc, slides.charts);
  if ("why" in done) return { ok: false, why: done.why };
  const drawn = withDiagrams(done.doc, slides.diagrams);
  if ("why" in drawn) return { ok: false, why: drawn.why };
  const last = withoutSpares(now.doc, drawn.doc);
  if ("why" in last) return { ok: false, why: last.why };
  const read = readDeck(last.doc);
  if (!read.ok) return { ok: false, why: read.refusal.detail };
  return { ok: true, bytes: last.doc === now.doc ? null : savePackage(deckRecorded(last.doc, read.model)), clashes: m.clashes, notes: m.notes, own: n.acts.all, went: slides.went };
}

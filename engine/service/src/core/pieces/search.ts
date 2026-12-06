// doc.search over a deck: every slide's text, hidden slides, group members, table cells and notes, or one slide's with
// `within`. The total is exact even when hits are cut; each hit gives its slide, its piece and its role, and every
// matched piece comes whole, so a write needs no read. Text folds look-alikes as doc.edit's expect does, and case
// matters unless ignoreCase; a match never cuts a field. A chart's words are searched by place (its title, axis
// titles, series names, categories, labels and alt text); SmartArt, embedded objects and a chart this version does not
// read hold text this cannot search, and the result counts them.
import type {
  DeckSearchOutput,
  InputIssue,
  PieceView,
  SearchQuery,
  SlideView,
} from "@agentic-office/contracts";
import { dropOf, markedText, sliceTokens } from "@agentic-office/contracts/marks";
import { checkAnchor, type AnchorId, type DeckNodeKind } from "@agentic-office/types";
import {
  placeholderName,
  type PieceModel,
  type SlideModel,
  type TextAt,
  type TextBody,
} from "../pml/index.ts";
import { foldText, sourceSpan } from "../projection/search.ts";
import { occurrences } from "../projection/span.ts";
import { chartsOfSlide, chartTexts, type ChartAt } from "./chart.ts";
import { deckFrame, type Frame } from "./frame.ts";
import type { DeckState, DeckViewContext } from "./state.ts";
import { paragraphTokens, plainText } from "./text.ts";
import { givenMarks, pieceLabel, slideView } from "./views.ts";

const CONTEXT = 20;
const UNSEARCHED = ["chart", "smartart", "ole"] as const;

interface Body {
  readonly at: TextAt;
  /** The path a paragraph's anchor extends. */
  readonly base: readonly number[];
  /** The unit that stands for a body of one paragraph. */
  readonly holder: { readonly kind: DeckNodeKind; readonly path: readonly number[] };
  /** The piece a hit names: the piece, the cell's table, or the notes. */
  readonly piece: { readonly kind: DeckNodeKind; readonly path: readonly number[] };
  readonly body: TextBody;
  readonly role: string;
}

function bodiesOf(state: DeckState, slide: SlideModel): Body[] {
  const out: Body[] = [];
  const walk = (ps: readonly PieceModel[], base: readonly number[], group: string | null): void =>
    ps.forEach((p, i) => {
      const path = [...base, i];
      const kind: DeckNodeKind = base.length > 0 ? "member" : "piece";
      const label = pieceLabel(p, placeholderName(state.deck, slide, p));
      const piece = { kind, path };
      if (p.text !== null)
        out.push({
          at: { piece: path },
          base: path,
          holder: piece,
          piece,
          body: p.text,
          role: group === null ? label : `${label} in ${group}`,
        });
      p.table?.rows.forEach((row, r) =>
        row.cells.forEach((cell, c) =>
          out.push({
            at: { piece: path, cell: [r, c] },
            base: [...path, r, c],
            holder: { kind: "cell", path: [...path, r, c] },
            piece,
            body: cell.text,
            role: `table cell, row ${r + 1}, column ${c + 1}`,
          }),
        ),
      );
      walk(p.children, path, p.kind === "group" ? `group "${p.name}"` : group);
    });
  walk(slide.pieces, [], null);
  const notes = slide.notes?.body ?? null;
  const unit = { kind: "notes" as const, path: [-1] };
  if (notes !== null)
    out.push({
      at: { notes: true },
      base: [-1],
      holder: unit,
      piece: unit,
      body: notes,
      role: "notes",
    });
  return out;
}

/** Lower case that keeps every UTF-16 offset where it was. */
function lowerKeep(text: string): string {
  let out = "";
  for (const c of text) {
    const l = c.toLowerCase();
    out += l.length === c.length ? l : c;
  }
  return out;
}

interface Span {
  readonly from: number;
  readonly to: number;
}

function matcher(q: SearchQuery): (text: string) => Span[] {
  if (q.regex !== undefined) {
    // An invalid pattern throws SyntaxError, which the handler refuses as invalid_input.
    const pattern = new RegExp(q.regex, `gu${q.ignoreCase === true ? "i" : ""}`);
    return (text) => {
      const out: Span[] = [];
      pattern.lastIndex = 0;
      for (let m = pattern.exec(text); m !== null; m = pattern.exec(text)) {
        if (m[0] === "") pattern.lastIndex += 1;
        else out.push({ from: m.index, to: m.index + m[0].length });
      }
      return out;
    };
  }
  if (q.text === undefined) return () => [];
  const exact = q.exact === true;
  const ci = q.ignoreCase === true;
  const folded = exact ? q.text : foldText(q.text).text;
  const needle = ci ? lowerKeep(folded) : folded;
  return (text) => {
    const f = exact
      ? { text, original: text, source: Array.from({ length: text.length }, (_, i) => i) }
      : foldText(text);
    const hay = ci ? lowerKeep(f.text) : f.text;
    return occurrences(hay, needle).map((at) => sourceSpan(f, at, at + needle.length));
  };
}

const atomSpans = (text: string): Span[] =>
  [...text.matchAll(/⟦[^⟧]*⟧/gu)].map((m) => ({ from: m.index, to: m.index + m[0].length }));

const cuts = (atoms: readonly Span[], s: Span): boolean =>
  atoms.some((a) => (s.from > a.from && s.from < a.to) || (s.to > a.from && s.to < a.to));

/** The context beside a match: up to 20 characters a side, cut at a word, never inside an atom. */
function contextOf(text: string, atoms: readonly Span[], s: Span): Span {
  let from = Math.max(0, s.from - CONTEXT);
  let to = Math.min(text.length, s.to + CONTEXT);
  for (const a of atoms) {
    if (from > a.from && from < a.to) from = a.from;
    if (to > a.from && to < a.to) to = a.to;
  }
  if (from > 0 && text.charAt(from - 1) !== " ") {
    const space = text.indexOf(" ", from);
    if (space !== -1 && space < s.from) from = space + 1;
  }
  if (to < text.length && text.charAt(to) !== " ") {
    const space = text.lastIndexOf(" ", to);
    if (space > s.to) to = space;
  }
  return { from, to };
}

function findPiece(pieces: readonly PieceView[], anchor: AnchorId): PieceView | null {
  for (const p of pieces) {
    if (p.anchor === anchor) return p;
    const inner = findPiece(p.children, anchor);
    if (inner !== null) return inner;
  }
  return null;
}

/** The anchors the overlap flags of a piece and its members name. */
function partners(p: PieceView): AnchorId[] {
  return [
    ...p.flags.flatMap((f) => (f.flag === "overlaps" ? [f.other] : [])),
    ...p.children.flatMap(partners),
  ];
}

/** The notes as a piece of the result, so a hit there comes with every notes paragraph. */
function notesPiece(v: SlideView): PieceView {
  return {
    anchor: v.notes.anchor,
    label: "notes",
    placeholder: null,
    klass: null,
    box: null,
    coarse: "",
    fit: null,
    flags: [],
    units: [{ anchor: null, bullets: null, paragraphs: v.notes.paragraphs }],
    children: [],
    table: null,
    kept: null,
    alt: null,
    facts: [],
    file: { element: "notes", id: 0, name: "", placeholder: null },
    chart: null,
  };
}

/**
 * Each matched piece in the top-level piece that holds it, with each top-level piece its overlaps name, so an
 * overlap names its partner as a read does; and the notes, when they matched.
 */
function shownPieces(
  frame: Frame,
  slides: readonly SlideModel[],
  shown: readonly { readonly slide: number; readonly anchor: AnchorId }[],
): PieceView[] {
  const views = new Map<number, SlideView>();
  const pieces = new Map<AnchorId, PieceView>();
  for (const { slide, anchor } of shown) {
    const model = slides[slide];
    if (model === undefined) continue;
    const v = views.get(slide) ?? slideView(frame.env, model, slide + 1, frame.geometry(slide));
    views.set(slide, v);
    if (anchor === v.notes.anchor) pieces.set(anchor, notesPiece(v));
    const found = findPiece(v.pieces, anchor);
    for (const a of found === null ? [] : [anchor, ...partners(found)]) {
      const top = v.pieces.find((p) => findPiece([p], a) !== null);
      if (top !== undefined) pieces.set(top.anchor, top);
    }
  }
  return [...pieces.values()];
}

type Hit = DeckSearchOutput["hits"][number];
interface Collect {
  readonly state: DeckState;
  readonly frame: Frame;
  readonly match: (text: string) => Span[];
  readonly limit: number;
  readonly hits: Hit[];
  readonly shown: { readonly slide: number; readonly anchor: AnchorId }[];
}

function pushHit(c: Collect, slide: number, hit: Hit): void {
  if (c.hits.length < c.limit && !c.shown.some((x) => x.anchor === hit.piece))
    c.shown.push({ slide, anchor: hit.piece });
  c.hits.push(hit);
}

function bodyHits(c: Collect, slide: SlideModel, i: number, b: Body): void {
  const { state, frame } = c;
  const bound = frame.env.bound;
  const line = frame.lines[i];
  if (line === undefined) return;
  b.body.paragraphs.forEach((para, p) => {
    const text = plainText(para);
    const atoms = atomSpans(text);
    const spans = c.match(text).filter((s) => !cuts(atoms, s));
    if (spans.length === 0) return;
    const tokens = paragraphTokens(state.doc, state.deck, slide, b.at, p, para);
    const drop = dropOf(tokens, givenMarks(frame.env, i, b.at, p));
    const cut = (from: number, to: number): string =>
      markedText(sliceTokens(tokens, from, to), drop);
    const anchor =
      bound.anchorOf(slide.key, "paragraph", [...b.base, p]) ??
      bound.anchorOf(slide.key, b.holder.kind, b.holder.path);
    const piece = bound.anchorOf(slide.key, b.piece.kind, b.piece.path);
    if (anchor === null || piece === null) return;
    for (const s of spans) {
      const x = contextOf(text, atoms, s);
      pushHit(c, i, {
        anchor,
        slide: line,
        piece,
        role: b.role,
        before: `${x.from > 0 ? "…" : ""}${cut(x.from, s.from)}`,
        match: cut(s.from, s.to),
        after: `${cut(s.to, x.to)}${x.to < text.length ? "…" : ""}`,
      });
    }
  });
}

/** A chart's hits: each of its words by place, the chart's anchor standing for each, as doc.edit names them. */
function chartHits(c: Collect, slide: SlideModel, i: number, ch: ChartAt): void {
  const anchor = c.frame.env.bound.anchorOf(slide.key, ch.kind, ch.path);
  const line = c.frame.lines[i];
  if (anchor === null || line === undefined) return;
  for (const x of ch.texts)
    for (const s of c.match(x.text)) {
      const at = contextOf(x.text, [], s);
      pushHit(c, i, {
        anchor,
        slide: line,
        piece: anchor,
        role: `chart, ${x.place}`,
        before: `${at.from > 0 ? "…" : ""}${x.text.slice(at.from, s.from)}`,
        match: x.text.slice(s.from, s.to),
        after: `${x.text.slice(s.to, at.to)}${at.to < x.text.length ? "…" : ""}`,
      });
    }
}

export type DeckSearchResult =
  | { readonly ok: true; readonly output: DeckSearchOutput }
  | {
      readonly ok: false;
      readonly reason: { readonly code: "invalid_input"; readonly issues: readonly InputIssue[] };
    };

function withinOf(
  frame: Frame,
  state: DeckState,
  within: string | undefined,
): number | null | InputIssue {
  if (within === undefined) return null;
  const parsed = checkAnchor(within);
  const node = parsed.ok ? frame.env.bound.nodeOf(parsed.anchor) : null;
  if (node?.kind !== "slide")
    return {
      path: "within",
      problem: `"${within}" is not a slide's anchor`,
      expected: "a slide anchor",
      didYouMean: null,
    };
  return state.deck.slides.findIndex((s) => s.key === node.slide);
}

export function searchDeck(
  state: DeckState,
  query: SearchQuery,
  opts: { readonly within?: string; readonly limit: number },
  ctx: DeckViewContext,
): DeckSearchResult {
  const deck = state.deck;
  const frame = deckFrame(state, ctx, { allLayouts: false });
  const only = withinOf(frame, state, opts.within);
  if (only !== null && typeof only === "object")
    return { ok: false, reason: { code: "invalid_input", issues: [only] } };
  const c: Collect = {
    state,
    frame,
    match: matcher(query),
    limit: opts.limit,
    hits: [],
    shown: [],
  };
  deck.slides.forEach((slide, i) => {
    if ((only !== null && i !== only) || frame.lines[i] === undefined) return;
    const bodies = bodiesOf(state, slide);
    for (const b of bodies) if (b.piece.kind !== "notes") bodyHits(c, slide, i, b);
    for (const ch of chartsOfSlide(state, slide)) chartHits(c, slide, i, ch);
    for (const b of bodies) if (b.piece.kind === "notes") bodyHits(c, slide, i, b);
  });
  const { hits, shown } = c;
  const scope = deck.slides.flatMap((s, i) =>
    only === null || i === only ? [{ s, n: i + 1 }] : [],
  );
  const notSearched = UNSEARCHED.flatMap((construct) => {
    const per = scope.map(({ s, n }) => ({ n, count: countKind(state, s.pieces, construct) }));
    const count = per.reduce((t, x) => t + x.count, 0);
    return count === 0
      ? []
      : [{ construct, count, slides: per.filter((x) => x.count > 0).map((x) => x.n) }];
  });
  const within = only === null ? null : (frame.lines[only]?.anchor ?? null);
  return {
    ok: true,
    output: {
      header: frame.header,
      query,
      within,
      searched: "whole_deck",
      notSearched,
      total: hits.length,
      hits: hits.slice(0, Math.max(0, opts.limit)),
      pieces: shownPieces(frame, deck.slides, shown),
      complete: hits.length <= opts.limit,
      // The session fills these, one per shown piece: a SourceAnchor names the file version, which the core lacks.
      sources: [],
    },
  };
}

/** The pieces of a kind whose text this cannot search: every SmartArt and OLE object, and each unread chart. */
function countKind(state: DeckState, ps: readonly PieceModel[], kind: string): number {
  return ps.reduce(
    (n, p) =>
      n +
      (p.kind === kind && (kind !== "chart" || chartTexts(state.doc, p) === null) ? 1 : 0) +
      countKind(state, p.children, kind),
    0,
  );
}

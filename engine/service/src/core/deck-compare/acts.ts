// The differences of two decks as single acts, each what one hand could have done and could take back alone: other
// words in a line, its look, a box's place, a row put in, a slide moved. Everything that differs is in one of them.
import type { Box } from "@agentic-office/types";
import type { ChartFigures } from "./chart.ts";
import type { CommentAt } from "./comments.ts";
import type { Ctx, PropDiff } from "./ctx.ts";
import type { DeckDiff } from "./deck.ts";
import { deckSaid, type GroundDiff } from "./ground.ts";
import type { SlideModel, TextBody } from "../pml/index.ts";
import { plainText } from "../pieces/text.ts";
import { piecesIn, wordsIn, type PieceAt } from "./pair-pieces.ts";
import type { PieceDiff, SheetDiff } from "./pieces.ts";
import { saidOf } from "./said.ts";
import type { SlideDiff } from "./slides.ts";
import type { CellDiff, TableDiff } from "./table.ts";
import type { BodyDiff, ParaPair } from "./text.ts";

export type ActKind = "text" | "added" | "removed" | "moved" | "place" | "format" | "comment";
export type Unit = "slide" | "box" | "alt" | "paragraph" | "row" | "column" | "cell" | "chart title" | "chart axis" | "chart series" | "chart data" | "notes" | "ground" | "deck";

/** Where something stands in one deck. */
export interface Place {
  /** From 0; null for what stands on no slide. */
  readonly slide: number | null;
  readonly unit: Unit;
  /** The piece, from the top of its slide; [-1] for the notes. */
  readonly path: readonly number[];
  readonly cell?: readonly [row: number, col: number];
  /** A paragraph's, row's, column's or chart series' number, from 0. */
  readonly at?: number;
}

export interface Act {
  readonly kind: ActKind;
  readonly a: Place | null;
  readonly b: Place | null;
  /** What differs, from `a` to `b` and back, where the two lines' texts may not show it. */
  readonly what: readonly [there: string, back: string] | null;
  /** The words of what no line holds, as a comment's. */
  readonly words?: readonly [a: string | null, b: string | null];
  /** The property of the deck that it is of. */
  readonly key?: string;
}

export class Acts {
  readonly all: Act[] = [];
  readonly #of = new Map<object, Map<string, Act>>();

  /** `part` of `node`, a difference as the comparison found it, is this act. */
  add(node: object, part: string, act: Act): void {
    if (!this.all.includes(act)) this.all.push(act);
    const at = this.#of.get(node) ?? new Map<string, Act>();
    at.set(part, act);
    this.#of.set(node, at);
  }

  /** Every part of a difference with its act. */
  each(of: (node: object, part: string, act: Act) => void): void {
    for (const [node, parts] of this.#of) for (const [part, act] of parts) of(node, part, act);
  }

  of(node: object, part: string): Act | undefined {
    return this.#of.get(node)?.get(part);
  }
}

/** The properties' differences that a person made, in words both ways. */
function whatOf(ctx: Ctx, props: readonly PropDiff[]): Act["what"] {
  const own = props.filter((d) => ctx.isChange(d));
  if (own.length === 0) return null;
  const said = (back: boolean): string => [...new Set(own.map((d) => saidOf(d, back)))].join(", ");
  return [said(false), said(true)];
}

const inches = (e: number): string => (e / 914_400).toFixed(2);
/** What of a place differs: "x 0.50 y 2.00 → x 1.50 y 2.00", "w 3.00 → w 4.00", "turned 0° → 15°". */
function placeSaid(p: PieceAt["piece"], q: PieceAt["piece"]): string {
  const pair = (keys: readonly (keyof Box)[]): string | null => {
    const other = keys.filter((k) => inches(p.box[k]) !== inches(q.box[k]));
    if (other.length === 0) return null;
    const say = (b: Box): string => other.map((k) => `${k} ${inches(b[k])}`).join(" ");
    return `${say(p.box)} → ${say(q.box)}`;
  };
  const flips = (x: typeof p): string => (x.flipH && x.flipV ? "both ways" : x.flipH ? "left to right" : x.flipV ? "upside down" : "not");
  const said = [
    pair(["x", "y"]),
    pair(["w", "h"]),
    Math.abs(p.rotation - q.rotation) < 0.05 ? null : `turned ${Math.round(p.rotation * 10) / 10}° → ${Math.round(q.rotation * 10) / 10}°`,
    flips(p) === flips(q) ? null : `mirrored ${flips(p)} → ${flips(q)}`,
  ].filter((s) => s !== null);
  return said.length === 0 ? "a nudge" : said.join(", ");
}

/** The two places of a pair, and how to name a place beside them. */
interface At {
  readonly acts: Acts;
  readonly ctx: Ctx;
  readonly a: number | null;
  readonly b: number | null;
  /** The pieces that went to another slide, or came from one, with the one act this is. */
  readonly across: ReadonlyMap<PieceAt, Act>;
}

/** `texts`: the paragraphs' words in each, of a body that no line of the deck holds. */
function bodyActs(w: At, d: BodyDiff, p: Pick<Place, "path" | "cell">, q: Pick<Place, "path" | "cell">, texts?: readonly [readonly string[], readonly string[]]): void {
  const words = (a: number | null, b: number | null): Pick<Act, "words"> => (texts === undefined ? {} : { words: [a === null ? null : (texts[0][a] ?? ""), b === null ? null : (texts[1][b] ?? "")] });
  const at = (slide: number | null, on: typeof p, n: number): Place => ({ slide, unit: "paragraph", ...on, at: n });
  for (const k of d.pairs) {
    const [a, b] = [at(w.a, p, k.a), at(w.b, q, k.b)];
    if (k.moved) w.acts.add(k, "moved", { kind: "moved", a, b, what: null, ...words(k.a, k.b) });
    if (k.regions.length > 0) w.acts.add(k, "text", { kind: "text", a, b, what: null, ...words(k.a, k.b) });
    const what = whatOf(w.ctx, [...k.props, ...k.looks]);
    if (what !== null) w.acts.add(k, "format", { kind: "format", a, b, what });
  }
  for (const n of d.gone) w.acts.add(d, `gone ${n}`, { kind: "removed", a: at(w.a, p, n), b: null, what: null, ...words(n, null) });
  for (const n of d.added) w.acts.add(d, `added ${n}`, { kind: "added", a: null, b: at(w.b, q, n), what: null, ...words(null, n) });
}

/** A cell's words and looks, all of one kind one act: a cell is as large a thing as a hand changes there at once. */
function cellActs(w: At, d: CellDiff, p: readonly number[], q: readonly number[]): void {
  const a: Place = { slide: w.a, unit: "cell", path: p, cell: [d.row, d.col] };
  const b: Place = { slide: w.b, unit: "cell", path: q, cell: [d.rowB, d.colB] };
  const { body } = d;
  const says = body.gone.length + body.added.length > 0 || body.pairs.some((k: ParaPair) => k.moved || k.regions.length > 0);
  if (says) w.acts.add(d, "text", { kind: "text", a, b, what: null });
  const what = whatOf(w.ctx, [...d.props.filter((k) => k.key !== "cell joined"), ...body.pairs.flatMap((k) => [...k.props, ...k.looks])]);
  if (what !== null) w.acts.add(d, "format", { kind: "format", a, b, what });
}

/** Cells joined or taken apart are one act on their table, however many they are. */
function joinedActs(w: At, d: TableDiff, p: PieceAt, q: PieceAt): void {
  const cells = d.cells.filter((c) => c.props.some((k) => k.key === "cell joined" && w.ctx.isChange(k)));
  const [first] = cells;
  if (first === undefined) return;
  const said = (to: PieceAt, x: "rowB" | "row", y: "colB" | "col"): string => {
    const cell = to.piece.table?.rows[first[x]]?.cells[first[y]];
    return cell !== undefined && cell.gridSpan * cell.rowSpan > 1 ? "cells joined" : "cells taken apart";
  };
  const act: Act = { kind: "format", a: { slide: w.a, unit: "cell", path: p.path, cell: [first.row, first.col] }, b: { slide: w.b, unit: "cell", path: q.path, cell: [first.rowB, first.colB] }, what: [said(q, "rowB", "colB"), said(p, "row", "col")] };
  for (const c of cells) w.acts.add(c, "joined", act);
}

function tableActs(w: At, d: TableDiff, p: PieceAt, q: PieceAt): PropDiff[] {
  for (const axis of ["row", "column"] as const) {
    const lines = axis === "row" ? d.rows : d.cols;
    const at = (slide: number | null, path: readonly number[], n: number): Place => ({ slide, unit: axis, path, at: n });
    for (const n of lines.gone) w.acts.add(lines, `gone ${n}`, { kind: "removed", a: at(w.a, p.path, n), b: null, what: null });
    for (const n of lines.added) w.acts.add(lines, `added ${n}`, { kind: "added", a: null, b: at(w.b, q.path, n), what: null });
    for (const n of lines.moved) w.acts.add(lines, `moved ${n}`, { kind: "moved", a: at(w.a, p.path, n), b: at(w.b, q.path, lines.pairs.get(n) ?? 0), what: null });
  }
  for (const c of d.cells) cellActs(w, c, p.path, q.path);
  joinedActs(w, d, p, q);
  const sized = (key: string, of: readonly number[]): PropDiff[] => (of.length === 0 || w.ctx.rewritten ? [] : [{ key, a: null, b: null, seenA: null, seenB: null }]);
  return [...d.props, ...sized("table columnWidths", d.widths), ...sized("table rowHeights", d.heights)];
}

/** `grouped`: the act that put it in a new group, or left it when its group was dissolved. */
function pieceActs(w: At, d: PieceDiff, grouped: Act | null): void {
  const place = (unit: Unit): readonly [Place, Place] => [
    { slide: w.a, unit, path: d.a.path },
    { slide: w.b, unit, path: d.b.path },
  ];
  const [a, b] = place("box");
  if (grouped !== null) w.acts.add(d, "moved", grouped);
  else if (d.moved !== null) {
    const what = d.moved === "group" ? "in another group" : "before or behind others";
    w.acts.add(d, "moved", { kind: "moved", a, b, what: [what, what] });
  }
  if (d.place) w.acts.add(d, "place", { kind: "place", a, b, what: [placeSaid(d.a.piece, d.b.piece), placeSaid(d.b.piece, d.a.piece)] });
  if (d.alt) {
    const [p, q] = place("alt");
    w.acts.add(d, "alt", { kind: "text", a: p, b: q, what: null });
  }
  const props = d.table === null ? d.props : [...d.props, ...tableActs(w, d.table, d.a, d.b)];
  const looks = [...props, ...(d.chart?.looks ?? [])].filter((p) => !(p.key === "box diagram" && d.diagram !== null));
  const what = whatOf(w.ctx, looks);
  if (what !== null) w.acts.add(d, "format", { kind: "format", a, b, what });
  if (d.diagram !== null) w.acts.add(d, "diagram", { kind: "text", a, b, what: null, words: d.diagram });
  const own = [d.a, d.b].map((p) => (p.piece.text?.paragraphs ?? []).map(plainText));
  if (d.body !== null) bodyActs(w, d.body, d.a, d.b, w.a === null ? [own[0] ?? [], own[1] ?? []] : undefined);
  for (const f of d.chart?.figures ?? []) {
    const [p, q] = place(`chart ${f.of}`);
    // The lines of a chart name the axes that have a title.
    const nth = (chart: ChartFigures | undefined, n: number): number => (chart?.axes[n] == null ? -1 : chart.axes.slice(0, n).filter((t) => t !== null).length);
    const at = (x: Place, n: number | null, chart: ChartFigures | undefined): Place | null => (f.of === "title" || f.of === "data" ? x : n === null ? null : { ...x, at: f.of === "axis" ? nth(chart, n) : n });
    w.acts.add(f, "figures", { kind: f.of !== "series" ? "text" : f.a === null ? "added" : f.b === null ? "removed" : "text", a: at(p, f.a, d.chart?.a), b: at(q, f.b, d.chart?.b), what: null });
  }
}

/** A piece put in or taken out, with all in it: a member of a group that came with it is no act of its own. */
function sheetActs(w: At, d: SheetDiff): void {
  const own = (ps: readonly PieceAt[]): PieceAt[] => ps.filter((p) => p.parent === null || !ps.includes(p.parent));
  for (const p of own(d.gone)) w.acts.add(p, "gone", w.across.get(p) ?? { kind: "removed", a: { slide: w.a, unit: "box", path: p.path }, b: null, what: null });
  for (const q of own(d.added)) w.acts.add(q, "added", w.across.get(q) ?? { kind: "added", a: null, b: { slide: w.b, unit: "box", path: q.path }, what: null });
  // Boxes put in a group with it, or left by one that is dissolved, went there by the one act that made or took it.
  const inside = (p: PieceAt, groups: readonly PieceAt[]): PieceAt | undefined => groups.find((g) => g.piece.kind === "group" && p.path.length > g.path.length && g.path.every((n, k) => p.path[k] === n));
  for (const p of d.pieces) {
    const group = p.moved !== "group" ? undefined : (inside(p.b, own(d.added)) ?? inside(p.a, own(d.gone)));
    pieceActs(w, p, group === undefined ? null : (w.acts.of(group, own(d.added).includes(group) ? "added" : "gone") ?? null));
  }
}

const commentWords = (c: CommentAt | null): string | null => (c === null ? null : `${c.author}: ${c.text}${c.settled ? " (settled)" : ""}`);

/** The piece of a slide with this id. */
const pieceWith = (slide: SlideModel | undefined, id: number | undefined): PieceAt | undefined => (id === undefined ? undefined : piecesIn(slide?.pieces ?? []).find((p) => p.piece.fileId === id));

function slideActs(acts: Acts, ctx: Ctx, d: SlideDiff, across: At["across"]): void {
  const w: At = { acts, ctx, a: d.a, b: d.b, across };
  const [a, b]: [Place, Place] = [
    { slide: d.a, unit: "slide", path: [] },
    { slide: d.b, unit: "slide", path: [] },
  ];
  if (d.moved) acts.add(d, "moved", { kind: "moved", a, b, what: [`slide ${d.a + 1} → slide ${d.b + 1}`, `slide ${d.b + 1} → slide ${d.a + 1}`] });
  const what = whatOf(ctx, d.props);
  if (what !== null) acts.add(d, "format", { kind: "format", a, b, what });
  sheetActs(w, d.sheet);
  const notes = (slide: number): Place => ({ slide, unit: "notes", path: [-1] });
  if (d.notes === "added") acts.add(d, "notes", { kind: "added", a: null, b: notes(d.b), what: null });
  else if (d.notes === "gone") acts.add(d, "notes", { kind: "removed", a: notes(d.a), b: null, what: null });
  else if (d.notes !== null) bodyActs(w, d.notes, { path: [-1] }, { path: [-1] });
  for (const c of d.comments) {
    const [p, q] = [pieceWith(ctx.a.s.deck.slides[d.a], (c.a ?? c.b)?.on[0]), pieceWith(ctx.b.s.deck.slides[d.b], (c.b ?? c.a)?.on[0])];
    const on = (slide: Place, at: PieceAt | undefined): Place => (at === undefined ? slide : { slide: slide.slide, unit: "box", path: at.path });
    acts.add(c, "comment", { kind: "comment", a: on(a, p), b: on(b, q), what: null, words: [commentWords(c.a), commentWords(c.b)] });
  }
}

const onGround = (g: GroundDiff): string => (g.kind === "layout" ? `on the layout "${g.name}"` : g.kind === "master" ? "on the slide master" : "in the theme");

/** What differs on a master or a layout is told as on a slide, and says where it is in `what`: no line holds it. */
function groundActs(acts: Acts, ctx: Ctx, g: GroundDiff): void {
  const at: Place = { slide: null, unit: "ground", path: [] };
  const props = whatOf(ctx, g.props);
  if (props !== null) acts.add(g, "ground", { kind: "format", a: at, b: at, what: [`${onGround(g)}: ${props[0]}`, `${onGround(g)}: ${props[1]}`] });
  if (g.sheet === null) return;
  const inner = new Acts();
  sheetActs({ acts: inner, ctx, a: null, b: null, across: new Map() }, g.sheet);
  const pieces = new Map<Act, string>();
  for (const [ps, part] of [[g.sheet.gone, "gone"], [g.sheet.added, "added"]] as const)
    for (const p of ps) {
      const act = inner.of(p, part);
      if (act !== undefined) pieces.set(act, [p.piece.name, wordsIn(p.piece)].filter((w) => w.trim() !== "").join(": "));
    }
  const made = new Map<Act, Act>();
  inner.each((node, part, act) => {
    const piece = pieces.get(act) ?? null;
    const said = (k: 0 | 1): string => `${onGround(g)}${act.what === null ? "" : `: ${act.what[k]}`}`;
    const own = made.get(act) ?? {
      kind: act.kind,
      a: act.a === null ? null : { ...at, path: act.a.path },
      b: act.b === null ? null : { ...at, path: act.b.path },
      what: [said(0), said(1)] as const,
      ...(piece !== null ? { words: [act.a === null ? null : piece, act.b === null ? null : piece] as const } : act.words === undefined ? {} : { words: act.words }),
    };
    made.set(act, own);
    acts.add(node, part, own);
  });
}

/** A box taken from one slide and put on another, the only one alike there, is one act. */
function acrossSlides(slides: readonly SlideDiff[], ctx: Ctx): Map<PieceAt, Act> {
  type On = { readonly slide: number; readonly at: PieceAt };
  const top = (ps: readonly PieceAt[], slide: number): On[] => ps.filter((p) => p.parent === null).map((at) => ({ slide, at }));
  const [gone, added] = [slides.flatMap((s) => top(s.sheet.gone, s.a)), slides.flatMap((s) => top(s.sheet.added, s.b))];
  const bare = (side: Ctx["a"], { at }: On): string => side.tokens(at.piece.src.part).source.slice(at.piece.src.from, at.piece.src.to).replace(/<p:cNvPr id="\d+"|\br:embed="[^"]*"|<a:off [^>]*>/gu, "");
  const isOne = (x: On, y: On): boolean => {
    const [p, q] = [x.at.piece, y.at.piece];
    if (p.kind !== q.kind) return false;
    if (bare(ctx.a, x) === bare(ctx.b, y)) return true;
    const words = wordsIn(p).trim();
    return words !== "" && words === wordsIn(q).trim() && Math.abs(p.box.w - q.box.w) + Math.abs(p.box.h - q.box.h) < 40_000;
  };
  const out = new Map<PieceAt, Act>();
  for (const x of gone) {
    const to = added.filter((y) => isOne(x, y));
    const [y] = to;
    if (y === undefined || to.length > 1 || out.has(y.at) || gone.some((o) => o !== x && isOne(o, y))) continue;
    const act: Act = {
      kind: "moved",
      a: { slide: x.slide, unit: "box", path: x.at.path },
      b: { slide: y.slide, unit: "box", path: y.at.path },
      what: [`slide ${x.slide + 1} → slide ${y.slide + 1}`, `slide ${y.slide + 1} → slide ${x.slide + 1}`],
    };
    out.set(x.at, act);
    out.set(y.at, act);
  }
  return out;
}

export function actsOf(d: DeckDiff): Acts {
  const acts = new Acts();
  const slide = (n: number): Place => ({ slide: n, unit: "slide", path: [] });
  const across = acrossSlides(d.slides, d.ctx);
  for (const s of d.slides) slideActs(acts, d.ctx, s, across);
  for (const n of d.gone) acts.add(d, `gone ${n}`, { kind: "removed", a: slide(n), b: null, what: null });
  for (const n of d.added) acts.add(d, `added ${n}`, { kind: "added", a: null, b: slide(n), what: null });
  for (const g of d.standing) groundActs(acts, d.ctx, g);
  const deck: Place = { slide: null, unit: "deck", path: [] };
  for (const p of d.props) {
    const what = whatOf(d.ctx, [p]);
    if (what !== null) acts.add(p, "deck", { kind: "format", a: deck, b: deck, what, words: [deckSaid(d.ctx.a.s, p.key), deckSaid(d.ctx.b.s, p.key)], key: p.key });
  }
  return acts;
}

/** So many letters tell a line that was carried to another box from one that reads like it. */
const TELLS = 12;
/**
 * The acts that are one edit, whose words would stand twice or nowhere with one of them alone: a line cut in two, or made
 * of two, and one carried from a box to another.
 */
export function actsTogether(d: DeckDiff, acts: Acts): (readonly Act[])[] {
  const pieces = [...d.slides.flatMap((s) => s.sheet.pieces), ...d.standing.flatMap((g) => g.sheet?.pieces ?? [])];
  const bodies = [...pieces.flatMap((p) => p.body ?? []), ...d.slides.flatMap((s) => (s.notes === null || typeof s.notes === "string" ? [] : [s.notes]))];
  const [gone, came] = [new Map<string, (readonly [BodyDiff, Act])[]>(), new Map<string, (readonly [BodyDiff, Act])[]>()];
  const put = (to: typeof gone, text: TextBody | null, n: number, body: BodyDiff, act: Act | undefined): void => {
    const words = text?.paragraphs[n] === undefined ? "" : plainText(text.paragraphs[n]);
    if (act !== undefined && words.replace(/[^\p{L}\p{N}]+/gu, "").length >= TELLS) to.set(words, [...(to.get(words) ?? []), [body, act]]);
  };
  for (const { body, a, b } of pieces) {
    if (body === null) continue;
    for (const n of body.gone) put(gone, a.piece.text, n, body, acts.of(body, `gone ${n}`));
    for (const n of body.added) put(came, b.piece.text, n, body, acts.of(body, `added ${n}`));
  }
  const carried = [...gone].flatMap(([words, [from, ...others]]): Act[][] => {
    const [to, ...more] = came.get(words) ?? [];
    return from === undefined || to === undefined || others.length + more.length > 0 || from[0] === to[0] ? [] : [[from[1], to[1]]];
  });
  const cut = bodies.flatMap((body) =>
    body.cuts.flatMap((c) => {
      const pair = body.pairs.find((k) => k.a === c.a[0] && k.b === c.b[0]);
      const some = [pair === undefined ? undefined : acts.of(pair, "text"), ...c.a.slice(1).map((n) => acts.of(body, `gone ${n}`)), ...c.b.slice(1).map((n) => acts.of(body, `added ${n}`))].filter((x) => x !== undefined);
      return some.length > 1 ? [some] : [];
    }),
  );
  return [...cut, ...carried];
}

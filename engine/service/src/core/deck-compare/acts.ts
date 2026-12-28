// The differences of two decks as single acts, each what one hand could have done and could take back alone: other
// words in a line, its look, a box's place, a row put in, a slide moved. Everything that differs is in one of them.
import type { Box } from "@agentic-office/types";
import type { CommentAt } from "./comments.ts";
import type { Ctx, PropDiff } from "./ctx.ts";
import type { DeckDiff } from "./deck.ts";
import type { GroundDiff } from "./ground.ts";
import type { PieceAt } from "./pair-pieces.ts";
import type { PieceDiff, SheetDiff } from "./pieces.ts";
import { saidOf } from "./said.ts";
import type { SlideDiff } from "./slides.ts";
import type { CellDiff, TableDiff } from "./table.ts";
import type { BodyDiff, ParaPair } from "./text.ts";

export type ActKind = "text" | "added" | "removed" | "moved" | "place" | "format" | "comment";
export type Unit = "slide" | "box" | "alt" | "paragraph" | "row" | "column" | "cell" | "chart" | "notes" | "ground" | "deck";

/** Where something stands in one deck. */
export interface Place {
  /** From 0; null for what stands on no slide. */
  readonly slide: number | null;
  readonly unit: Unit;
  /** The piece, from the top of its slide; [-1] for the notes. */
  readonly path: readonly number[];
  readonly cell?: readonly [row: number, col: number];
  /** A paragraph's, row's or column's number, from 0. */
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
}

function bodyActs(w: At, d: BodyDiff, p: Pick<Place, "path" | "cell">, q: Pick<Place, "path" | "cell">): void {
  const at = (slide: number | null, on: typeof p, n: number): Place => ({ slide, unit: "paragraph", ...on, at: n });
  for (const k of d.pairs) {
    const [a, b] = [at(w.a, p, k.a), at(w.b, q, k.b)];
    if (k.moved) w.acts.add(k, "moved", { kind: "moved", a, b, what: null });
    if (k.regions.length > 0) w.acts.add(k, "text", { kind: "text", a, b, what: null });
    const what = whatOf(w.ctx, [...k.props, ...k.looks]);
    if (what !== null) w.acts.add(k, "format", { kind: "format", a, b, what });
  }
  for (const n of d.gone) w.acts.add(d, `gone ${n}`, { kind: "removed", a: at(w.a, p, n), b: null, what: null });
  for (const n of d.added) w.acts.add(d, `added ${n}`, { kind: "added", a: null, b: at(w.b, q, n), what: null });
}

/** A cell's words and looks, all of one kind one act: a cell is as large a thing as a hand changes there at once. */
function cellActs(w: At, d: CellDiff, p: readonly number[], q: readonly number[]): void {
  const a: Place = { slide: w.a, unit: "cell", path: p, cell: [d.row, d.col] };
  const b: Place = { slide: w.b, unit: "cell", path: q, cell: [d.rowB, d.colB] };
  const { body } = d;
  const says = body.gone.length + body.added.length > 0 || body.pairs.some((k: ParaPair) => k.moved || k.regions.length > 0);
  if (says) w.acts.add(d, "text", { kind: "text", a, b, what: null });
  const what = whatOf(w.ctx, [...d.props, ...body.pairs.flatMap((k) => [...k.props, ...k.looks])]);
  if (what !== null) w.acts.add(d, "format", { kind: "format", a, b, what });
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
  const sized = (key: string, of: readonly number[]): PropDiff[] => (of.length === 0 || w.ctx.rewritten ? [] : [{ key, a: null, b: null, seenA: null, seenB: null }]);
  return [...d.props, ...sized("table columnWidths", d.widths), ...sized("table rowHeights", d.heights)];
}

function pieceActs(w: At, d: PieceDiff): void {
  const place = (unit: Unit): readonly [Place, Place] => [
    { slide: w.a, unit, path: d.a.path },
    { slide: w.b, unit, path: d.b.path },
  ];
  const [a, b] = place("box");
  if (d.moved !== null) {
    const what = d.moved === "group" ? "in another group" : "before or behind others";
    w.acts.add(d, "moved", { kind: "moved", a, b, what: [what, what] });
  }
  if (d.place) w.acts.add(d, "place", { kind: "place", a, b, what: [placeSaid(d.a.piece, d.b.piece), placeSaid(d.b.piece, d.a.piece)] });
  if (d.alt) {
    const [p, q] = place("alt");
    w.acts.add(d, "alt", { kind: "text", a: p, b: q, what: null });
  }
  const props = d.table === null ? d.props : [...d.props, ...tableActs(w, d.table, d.a, d.b)];
  const looks = d.chart?.look === true ? [...props, { key: "chart look", a: null, b: "1", seenA: "", seenB: "1" }] : props;
  const what = whatOf(w.ctx, looks);
  if (what !== null) w.acts.add(d, "format", { kind: "format", a, b, what });
  if (d.body !== null) bodyActs(w, d.body, d.a, d.b);
  if (d.chart?.figures === true) {
    const [p, q] = place("chart");
    w.acts.add(d, "chart", { kind: "text", a: p, b: q, what: null });
  }
}

/** A piece put in or taken out, with all in it: a member of a group that came with it is no act of its own. */
function sheetActs(w: At, d: SheetDiff): void {
  for (const p of d.pieces) pieceActs(w, p);
  const own = (ps: readonly PieceAt[]): PieceAt[] => ps.filter((p) => p.parent === null || !ps.includes(p.parent));
  for (const p of own(d.gone)) w.acts.add(p, "gone", { kind: "removed", a: { slide: w.a, unit: "box", path: p.path }, b: null, what: null });
  for (const q of own(d.added)) w.acts.add(q, "added", { kind: "added", a: null, b: { slide: w.b, unit: "box", path: q.path }, what: null });
}

const commentWords = (c: CommentAt | null): string | null => (c === null ? null : `${c.author}: ${c.text}${c.settled ? " (settled)" : ""}`);

function slideActs(acts: Acts, ctx: Ctx, d: SlideDiff): void {
  const w: At = { acts, ctx, a: d.a, b: d.b };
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
  for (const c of d.comments) acts.add(c, "comment", { kind: "comment", a, b, what: null, words: [commentWords(c.a), commentWords(c.b)] });
}

const onGround = (g: GroundDiff): string => (g.kind === "layout" ? `on the layout "${g.name}"` : g.kind === "master" ? "on the slide master" : "in the theme");

/** A master, a layout or a theme is one act: what a hand changes there, every slide on it shows. */
function groundActs(acts: Acts, ctx: Ctx, g: GroundDiff): void {
  const inner = new Acts();
  if (g.sheet !== null) sheetActs({ acts: inner, ctx, a: null, b: null }, g.sheet);
  const props = whatOf(ctx, g.props);
  const said = (k: 0 | 1): string => {
    const parts = [...(props === null ? [] : [props[k]]), ...new Set(inner.all.map((x) => x.what?.[k] ?? { text: "words", added: k === 0 ? "a new piece" : "a piece taken out", removed: k === 0 ? "a piece taken out" : "a new piece", moved: "the order", place: "a place", format: "a look", comment: "a comment" }[x.kind]))];
    return `${onGround(g)}: ${parts.join(", ")}`;
  };
  const at: Place = { slide: null, unit: "ground", path: [] };
  if (props !== null || inner.all.length > 0) acts.add(g, "ground", { kind: "format", a: at, b: at, what: [said(0), said(1)] });
}

export function actsOf(d: DeckDiff): Acts {
  const acts = new Acts();
  const slide = (n: number): Place => ({ slide: n, unit: "slide", path: [] });
  for (const s of d.slides) slideActs(acts, d.ctx, s);
  for (const n of d.gone) acts.add(d, `gone ${n}`, { kind: "removed", a: slide(n), b: null, what: null });
  for (const n of d.added) acts.add(d, `added ${n}`, { kind: "added", a: null, b: slide(n), what: null });
  for (const g of d.standing) groundActs(acts, d.ctx, g);
  const deck: Place = { slide: null, unit: "deck", path: [] };
  for (const p of d.props) {
    const what = whatOf(d.ctx, [p]);
    if (what !== null) acts.add(p, "deck", { kind: "format", a: deck, b: deck, what });
  }
  return acts;
}

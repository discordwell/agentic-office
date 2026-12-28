// A slide as the projection holds it: each piece with its anchor, its placeholder name, its label, its class where it
// is not the obvious one, its box and its one of nine places, its fit and flags, its bullet groups and paragraphs,
// its cells, its members, and the facts a person would see; then the notes. Departures print only with classes on;
// fit, overlap and off-slide flags only with geometry "flags".
import type {
  DeckFlag,
  Mark,
  ParagraphView,
  PieceFile,
  PieceView,
  SlideView,
  UnitView,
} from "@agentic-office/contracts";
import type { AnchorId, Box, ClassId, DeckNodeKind } from "@agentic-office/types";
import type { BoundDeck } from "../anchors/deck-bind.ts";
import {
  declaredRun,
  effectiveBody,
  placeholderName,
  type ParagraphModel,
  type PieceModel,
  type SlideModel,
  type TextAt,
  type TextBody,
} from "../pml/index.ts";
import { onceForSlide } from "../pml/by-slide.ts";
import { chartView } from "./chart.ts";
import type { ClassSet } from "./classes.ts";
import { withAnchors, type DepartureAt } from "./departures.ts";
import { pieceFacts } from "./facts.ts";
import { geometryKey, type PieceGeometry } from "./geometry.ts";
import { bodyUnits } from "./groups.ts";
import { geometryWord } from "./labels.ts";
import { hasText, type Member } from "./members.ts";
import { shownBullets } from "./numbering.ts";
import type { ShapeClass } from "./shapes.ts";
import type { DeckState } from "./state.ts";
import { markedLine, paragraphTokens } from "./text.ts";

export interface ViewEnv {
  readonly state: DeckState;
  readonly bound: BoundDeck;
  readonly classesOn: boolean;
  readonly geometry: "flags" | "boxes" | "coarse";
  readonly classes: ClassSet;
  readonly shapes: readonly ShapeClass[];
  /** Empty with classes off. */
  readonly departures: readonly DepartureAt[];
  /** Each member by unitKey. */
  readonly members: ReadonlyMap<string, Member>;
  /** Each slide index whose notes repeat an earlier slide's word for word, with that slide's number (twins.ts). */
  readonly twins: ReadonlyMap<number, number>;
}

/** A member's key: its slide, its body and its paragraph. */
export const unitKey = (slide: number, at: TextAt, p: number): string =>
  `${slide}|${JSON.stringify(at)}|${p}`;

const ELEMENT: Readonly<Record<PieceModel["kind"], string>> = {
  text: "sp",
  shape: "sp",
  picture: "pic",
  media: "pic",
  table: "graphicFrame",
  chart: "graphicFrame",
  smartart: "graphicFrame",
  ole: "graphicFrame",
  group: "grpSp",
  connector: "cxnSp",
  ink: "contentPart",
  other: "sp",
};

/** One of nine places by thirds of the slide, by the box's centre. */
export function coarseOf(b: Box, size: { readonly cx: number; readonly cy: number }): string {
  const cx = b.x + b.w / 2;
  const cy = b.y + b.h / 2;
  const col = cx < size.cx / 3 ? "left" : cx < (2 * size.cx) / 3 ? "center" : "right";
  const row = cy < size.cy / 3 ? "upper" : cy < (2 * size.cy) / 3 ? "middle" : "lower";
  return row === "middle" && col === "center" ? "middle" : `${row} ${col}`;
}

interface Named {
  readonly p: PieceModel;
  readonly placeholder: string | null;
}
/** A kept unit by its summary, its title in double quotes as the view quotes names. */
const kept = ({ p }: Named): string =>
  (p.kept?.summary ?? p.kind).replace(/, '(.*)', /u, ', "$1", ');

const LABELS: Readonly<Record<PieceModel["kind"], (x: Named) => string>> = {
  text: ({ placeholder }) => placeholder ?? "text box",
  shape: ({ p }) => geometryWord(p.geometry ?? "custom"),
  picture: ({ p }) => `picture "${p.name}"`,
  group: ({ p }) => `group "${p.name}"`,
  table: ({ p }) => `table ${p.table?.rows.length ?? 0} × ${p.table?.cols.length ?? 0}`,
  connector: () => "connector",
  other: () => "object of an unknown kind",
  chart: kept,
  smartart: kept,
  media: kept,
  ole: kept,
  ink: kept,
};

/** The piece as a person names it: "text box", "picture \"Culvert photo\"", "table 4 × 4". */
export function pieceLabel(p: PieceModel, placeholder: string | null): string {
  return LABELS[p.kind]({ p, placeholder });
}

export const bodyHasText = (b: TextBody | null): boolean => b?.paragraphs.some(hasText) ?? false;

const OBVIOUS: Readonly<Record<string, string>> = {
  title: "title",
  subtitle: "subtitle",
  "text box": "text",
};

interface At {
  readonly slide: SlideModel;
  readonly index: number;
  readonly geometry: ReadonlyMap<string, PieceGeometry>;
  /** The shape class of the top-level piece the unit is in. */
  readonly shape: ShapeClass | null;
}

function anchorAt(env: ViewEnv, w: At, kind: DeckNodeKind, path: readonly number[]): AnchorId {
  const a = env.bound.anchorOf(w.slide.key, kind, path);
  if (a === null)
    throw new Error(`the bound map has no anchor for the ${kind} at [${path.join(", ")}]`);
  return a;
}

/** The class a piece's line names, where it is not the obvious one for its placeholder or label. */
function klassOf(env: ViewEnv, w: At, path: readonly number[], label: string): ClassId | null {
  if (!env.classesOn) return null;
  if (path.length === 1 && w.shape !== null) return w.shape.id;
  const p = pieceAt(w.slide, path)?.text?.paragraphs.findIndex(hasText) ?? -1;
  const m = env.members.get(unitKey(w.index, { piece: path }, p));
  const c = m === undefined ? undefined : env.classes.of.get(m);
  if (c === undefined) return null;
  const obvious = c.role === "body" ? `body.${c.level}` : (OBVIOUS[label] ?? c.id);
  return c.id === obvious ? null : c.id;
}

function pieceAt(slide: SlideModel, path: readonly number[]): PieceModel | undefined {
  let list = slide.pieces;
  let p: PieceModel | undefined;
  for (const i of path) {
    p = list[i];
    list = p?.children ?? [];
  }
  return p;
}

/** The shape class of the top-level piece at `index`, on slide `slideIndex`. */
function shapeOf(env: ViewEnv, slideIndex: number, index: number | undefined): ShapeClass | null {
  return (
    env.shapes.find((c) =>
      c.pieces.some((x) => x.slideIndex === slideIndex && x.path[0] === index),
    ) ?? null
  );
}

/** The marks a paragraph's words already have: its shape class's, its class's, or its chain's. */
export function givenMarks(env: ViewEnv, slideIndex: number, at: TextAt, p: number): Mark[] {
  const slide = env.state.deck.slides[slideIndex];
  if (slide === undefined) return [];
  const shape = "notes" in at ? null : shapeOf(env, slideIndex, at.piece[0]);
  const m = env.classesOn ? env.members.get(unitKey(slideIndex, at, p)) : undefined;
  const look = shape?.look ?? (m === undefined ? undefined : env.classes.of.get(m)?.value);
  const declared = declaredRun(env.state.deck, slide, at, p);
  const out: Mark[] = [];
  if (look?.bold ?? declared.bold) out.push("b");
  if (look?.italic ?? declared.italic) out.push("i");
  return out;
}

/** The anchor a departure prints on: its paragraph's, else the piece or cell that stands for it. */
export function unitOf(
  bound: BoundDeck,
  d: Pick<DepartureAt, "slide" | "path" | "cell" | "paragraph">,
): AnchorId | null {
  const piece: DeckNodeKind = d.path.length > 1 ? "member" : "piece";
  const holder =
    d.path[0] === -1
      ? bound.anchorOf(d.slide, "notes", [-1])
      : d.cell !== null
        ? bound.anchorOf(d.slide, "cell", [...d.path, ...d.cell])
        : bound.anchorOf(d.slide, piece, d.path);
  if (d.paragraph === null) return holder;
  const own = d.cell === null ? [...d.path, d.paragraph] : [...d.path, ...d.cell, d.paragraph];
  return bound.anchorOf(d.slide, "paragraph", own) ?? holder;
}

function departsAt(env: ViewEnv, anchor: AnchorId): DeckFlag[] {
  return env.departures.flatMap((d) => {
    if (unitOf(env.bound, d) !== anchor) return [];
    const empty = d.emptyTitle === null ? null : env.bound.anchorOf(d.slide, "piece", d.emptyTitle);
    return [{ flag: "departs" as const, departure: withAnchors(d, anchor, empty) }];
  });
}

/** A table's cells print no flags of their own: their departures go on the table's line. */
function cellDeparts(env: ViewEnv, w: At, path: readonly number[]): DeckFlag[] {
  return env.departures.flatMap((d) => {
    if (d.cell === null || d.slideIndex !== w.index || d.path.join() !== path.join()) return [];
    const at = unitOf(env.bound, d);
    return at === null ? [] : [{ flag: "departs" as const, departure: withAnchors(d, at, null) }];
  });
}

function paragraphView(
  env: ViewEnv,
  w: At,
  at: TextAt,
  path: readonly number[],
  p: number,
  para: ParagraphModel,
  bullet: string | null,
): ParagraphView {
  const anchor = env.bound.anchorOf(w.slide.key, "paragraph", [...path, p]);
  const tokens = paragraphTokens(env.state.doc, env.state.deck, w.slide, at, p, para);
  return {
    anchor,
    level: para.level,
    bullet,
    text: markedLine(tokens, givenMarks(env, w.index, at, p)),
    flags: anchor === null ? [] : departsAt(env, anchor),
  };
}

function unitsOf(env: ViewEnv, w: At, p: PieceModel, path: readonly number[]): UnitView[] {
  if (p.text === null || !bodyHasText(p.text)) return [];
  const paragraphs = p.text.paragraphs;
  const at: TextAt = { piece: path };
  const bullets = shownBullets(env.state.deck, w.slide, at, paragraphs);
  return bodyUnits(env.state.deck, w.slide, path).map((u) => ({
    anchor:
      u.group === null
        ? null
        : env.bound.anchorOf(w.slide.key, "bullet_group", [...path, u.group.first]),
    bullets: u.group === null ? null : u.group.items.length,
    paragraphs: paragraphs.slice(u.first, u.last + 1).map((para, k) => {
      const i = u.first + k;
      const inGroup = u.group !== null && i >= u.group.first && i <= u.group.last;
      return paragraphView(env, w, at, path, i, para, inGroup ? (bullets[i] ?? null) : null);
    }),
  }));
}

function tableOf(env: ViewEnv, w: At, p: PieceModel, path: readonly number[]): PieceView["table"] {
  if (p.table === null) return null;
  return p.table.rows.map((row, r) =>
    row.cells.map((cell, c) => {
      const at: TextAt = { piece: path, cell: [r, c] };
      const cellPath = [...path, r, c];
      const words = cell.text.paragraphs.map(
        (para, i) => paragraphView(env, w, at, cellPath, i, para, null).text,
      );
      return { anchor: anchorAt(env, w, "cell", cellPath), text: words.join(" ¶ ") };
    }),
  );
}

function keptWords(p: PieceModel): string | null {
  if (p.kind === "chart") return "data not editable here";
  if (p.kind === "smartart") return "text not editable here";
  if (p.kind === "media" || p.kind === "ole" || p.kind === "ink" || p.kind === "other")
    return "bytes kept";
  return null;
}

function pieceView(env: ViewEnv, w: At, p: PieceModel, path: readonly number[]): PieceView {
  const deck = env.state.deck;
  const anchor = anchorAt(env, w, path.length > 1 ? "member" : "piece", path);
  const placeholder = placeholderName(deck, w.slide, p);
  const label = pieceLabel(p, placeholder);
  const g = w.geometry.get(geometryKey(path));
  const known = p.boxFrom !== "none";
  const shape = path.length > 1 ? w.shape : shapeOf(env, w.index, path[0]);
  const inner: At = { ...w, shape };
  const chart = p.kind === "chart" ? chartView(env.state.doc, p) : null;
  const file: PieceFile = {
    element: ELEMENT[p.kind],
    id: p.fileId,
    name: p.name,
    placeholder: p.placeholder,
  };
  return {
    anchor,
    label,
    placeholder,
    klass: klassOf(env, inner, path, label),
    box: env.geometry === "coarse" || !known ? null : p.box,
    coarse: known ? coarseOf(p.box, deck.size) : "unknown",
    fit: env.geometry === "flags" ? (g?.fit ?? null) : null,
    flags: [
      ...departsAt(env, anchor),
      ...cellDeparts(env, w, path),
      ...(env.geometry === "flags" ? (g?.flags ?? []) : []),
    ],
    units: unitsOf(env, inner, p, path),
    children: p.children.map((c, j) => pieceView(env, inner, c, [...path, j])),
    table: tableOf(env, inner, p, path),
    kept: p.kind === "chart" && chart !== null && chart.readOnly === null ? null : keptWords(p),
    alt: p.alt,
    facts: pieceFacts(
      env.state.doc,
      deck,
      w.slide,
      p,
      path,
      env.geometry === "flags",
      effectiveBody(deck, w.slide, p),
    ),
    file,
    chart,
  };
}

/** A slide's first notes paragraph with the flag of notes that repeat another slide's. */
function twinned(env: ViewEnv, index: number, i: number, p: ParagraphView): ParagraphView {
  const slide = i === 0 ? env.twins.get(index) : undefined;
  return slide === undefined ? p : { ...p, flags: [...p.flags, { flag: "same_notes", slide }] };
}

/** Each slide's anchors, with the unit each names. */
const NAMES = new WeakMap<BoundDeck, ReadonlyMap<number, string>>();
function namesOn(bound: BoundDeck, slide: SlideModel): string {
  let all = NAMES.get(bound);
  if (all === undefined) {
    const by = Map.groupBy(bound.map.entries, (e) => e.slide as number);
    NAMES.set(bound, (all = new Map([...by].map(([k, es]) => [k, es.map((e) => `${e.kind} ${e.path.join(".")} ${e.anchor}`).sort().join("\n")] as const))));
  }
  return all.get(slide.key) ?? "";
}

/** A slide as a deck's results show it. In a plain view it is worked out once for as long as it and its names stay. */
export function slideView(
  env: ViewEnv,
  slide: SlideModel,
  number: number,
  geometry: ReadonlyMap<string, PieceGeometry>,
): SlideView {
  if (env.classesOn || env.geometry === "flags") return viewAnew(env, slide, number, geometry);
  const { deck } = env.state;
  const section = deck.sections.find((s) => s.slides.includes(slide.key))?.name ?? "";
  const key = JSON.stringify(["view", env.geometry, number, section, env.twins.get(number - 1) ?? 0, namesOn(env.bound, slide)]);
  return onceForSlide(deck, slide, key, () => viewAnew(env, slide, number, geometry));
}

function viewAnew(env: ViewEnv, slide: SlideModel, number: number, geometry: ReadonlyMap<string, PieceGeometry>): SlideView {
  const deck = env.state.deck;
  const w: At = { slide, index: number - 1, geometry, shape: null };
  const notes = slide.notes?.body ?? null;
  const layout = deck.masters.flatMap((m) => m.layouts).find((l) => l.part === slide.layout);
  return {
    anchor: anchorAt(env, w, "slide", []),
    number,
    layout: layout?.name ?? "",
    section: deck.sections.find((s) => s.slides.includes(slide.key))?.name ?? null,
    hidden: slide.hidden,
    transition: slide.transition?.kind ?? null,
    pieces: slide.pieces.map((p, i) => pieceView(env, w, p, [i])),
    notes: {
      anchor: anchorAt(env, w, "notes", [-1]),
      paragraphs:
        notes === null || !bodyHasText(notes)
          ? []
          : notes.paragraphs.map((para, i) =>
              twinned(env, w.index, i, paragraphView(env, w, { notes: true }, [-1], i, para, null)),
            ),
    },
  };
}

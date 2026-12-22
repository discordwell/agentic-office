// What an anchor names in the draft: a slide, a piece or group member, a bullet group, a paragraph, a table cell or a
// slide's notes, with the text body it sits in. A paragraph's path walks the piece tree: a group's next index is a
// member, a table's next two a row and a column, a text piece's next one a paragraph.
import type { PlaceholderName, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DeckNodeKind, PartName } from "@agentic-office/types";
import type { BoundDeck } from "../anchors/deck-bind.ts";
import { anchorFate } from "../anchors/fate.ts";
import {
  pieceAt,
  placeholderName,
  type PieceModel,
  type SlideModel,
  type TextAt,
  type TextBody,
} from "../pml/index.ts";
import type { DeckNode } from "../pieces/nodes.ts";
import { plainText } from "../pieces/text.ts";

/** A text body the writer edits: a piece's, a table cell's, or a slide's notes. */
export interface BodyLoc {
  readonly key: string;
  readonly slide: SlideModel;
  /** Its slide's index in presentation order, from 0. */
  readonly index: number;
  readonly at: TextAt;
  readonly part: PartName;
  readonly body: TextBody;
  /** The top piece or member that holds it, null for notes. */
  readonly piece: PieceModel | null;
  /** The piece's spTree path, [-1] for notes. */
  readonly path: readonly number[];
  readonly cell: readonly [number, number] | null;
  /** The anchor of the unit that holds its paragraphs: the piece, member, cell or notes. */
  readonly holder: AnchorId;
}

export type Unit =
  | {
      readonly kind: "slide";
      readonly anchor: AnchorId;
      readonly slide: SlideModel;
      readonly index: number;
    }
  | {
      readonly kind: "piece" | "member";
      readonly anchor: AnchorId;
      readonly slide: SlideModel;
      readonly index: number;
      readonly path: readonly number[];
      readonly piece: PieceModel;
      readonly body: BodyLoc | null;
    }
  | {
      readonly kind: "cell";
      readonly anchor: AnchorId;
      readonly slide: SlideModel;
      readonly index: number;
      readonly path: readonly number[];
      readonly piece: PieceModel;
      readonly body: BodyLoc;
    }
  | {
      readonly kind: "bullet_group";
      readonly anchor: AnchorId;
      readonly slide: SlideModel;
      readonly index: number;
      readonly body: BodyLoc;
      readonly first: number;
      readonly last: number;
    }
  | {
      readonly kind: "paragraph";
      readonly anchor: AnchorId;
      readonly slide: SlideModel;
      readonly index: number;
      readonly body: BodyLoc;
      readonly paragraph: number;
    }
  | {
      readonly kind: "notes";
      readonly anchor: AnchorId;
      readonly slide: SlideModel;
      readonly index: number;
      readonly body: BodyLoc | null;
    };

export type Resolved<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly reason: RefusalReason };
export const ok = <T>(value: T): Resolved<T> => ({ ok: true, value });
export const no = <T = never>(reason: RefusalReason): Resolved<T> => ({ ok: false, reason });

const bodyKey = (part: PartName, b: TextBody): string => `${part}|${b.src.from}`;

/** The text body of a piece or member, or null when it holds none. */
export function pieceBody(
  bound: BoundDeck,
  slide: SlideModel,
  index: number,
  path: readonly number[],
  piece: PieceModel,
): BodyLoc | null {
  if (piece.text === null) return null;
  const holder = bound.anchorOf(slide.key, path.length > 1 ? "member" : "piece", path);
  if (holder === null) return null;
  return {
    key: bodyKey(slide.part, piece.text),
    slide,
    index,
    at: { piece: path },
    part: slide.part,
    body: piece.text,
    piece,
    path,
    cell: null,
    holder,
  };
}

export function cellBody(
  bound: BoundDeck,
  slide: SlideModel,
  index: number,
  path: readonly number[],
  piece: PieceModel,
  cell: readonly [number, number],
): BodyLoc | null {
  const body = piece.table?.rows[cell[0]]?.cells[cell[1]]?.text;
  const holder = bound.anchorOf(slide.key, "cell", [...path, ...cell]);
  if (body === undefined || holder === null) return null;
  return {
    key: bodyKey(slide.part, body),
    slide,
    index,
    at: { piece: path, cell },
    part: slide.part,
    body,
    piece,
    path,
    cell,
    holder,
  };
}

export function notesBody(bound: BoundDeck, slide: SlideModel, index: number): BodyLoc | null {
  const body = slide.notes?.body ?? null;
  const holder = bound.anchorOf(slide.key, "notes", [-1]);
  if (body === null || slide.notes === null || holder === null) return null;
  return {
    key: bodyKey(slide.notes.part, body),
    slide,
    index,
    at: { notes: true },
    part: slide.notes.part,
    body,
    piece: null,
    path: [-1],
    cell: null,
    holder,
  };
}

/** The piece path, cell and paragraph a paragraph node's path names. */
function splitParagraph(
  slide: SlideModel,
  path: readonly number[],
): { path: number[]; cell: [number, number] | null; p: number } | null {
  const out: number[] = [];
  let list = slide.pieces;
  for (let k = 0; k < path.length; k++) {
    const piece = list[path[k] ?? -1];
    if (piece === undefined) return null;
    out.push(path[k] ?? 0);
    const rest = path.length - k - 1;
    if (piece.kind === "group" && rest > 1) {
      list = piece.children;
      continue;
    }
    if (piece.table !== null && rest === 3)
      return { path: out, cell: [path[k + 1] ?? 0, path[k + 2] ?? 0], p: path[k + 3] ?? 0 };
    if (rest === 1) return { path: out, cell: null, p: path[k + 1] ?? 0 };
    if (piece.kind !== "group") return null;
    list = piece.children;
  }
  return null;
}

interface At {
  readonly bound: BoundDeck;
  readonly anchor: AnchorId;
  readonly slide: SlideModel;
  readonly index: number;
}

function cellUnit(c: At, n: DeckNode): Unit | null {
  const path = n.path.slice(0, -2);
  const piece = pieceAt(c.slide.pieces, path);
  const cell: [number, number] = [n.path.at(-2) ?? 0, n.path.at(-1) ?? 0];
  const body = piece === null ? null : cellBody(c.bound, c.slide, c.index, path, piece, cell);
  return piece === null || body === null
    ? null
    : { kind: "cell", anchor: c.anchor, slide: c.slide, index: c.index, path, piece, body };
}

/** A paragraph or a bullet group: of the notes, of a table cell, or of a piece. */
function textUnit(c: At, n: DeckNode): Unit | null {
  const { bound, anchor, slide, index } = c;
  if (n.path[0] === -1) {
    const body = notesBody(bound, slide, index);
    return body === null
      ? null
      : { kind: "paragraph", anchor, slide, index, body, paragraph: n.path[1] ?? 0 };
  }
  const split = splitParagraph(slide, n.path);
  const piece = split === null ? null : pieceAt(slide.pieces, split.path);
  if (split === null || piece === null) return null;
  const body =
    split.cell === null
      ? pieceBody(bound, slide, index, split.path, piece)
      : cellBody(bound, slide, index, split.path, piece, split.cell);
  if (body === null) return null;
  if (n.kind !== "bullet_group")
    return { kind: "paragraph", anchor, slide, index, body, paragraph: split.p };
  const [first, last] = n.span ?? [split.p, split.p];
  return { kind: "bullet_group", anchor, slide, index, body, first, last };
}

function unitOfNode(bound: BoundDeck, anchor: AnchorId, n: DeckNode): Unit | null {
  const index = bound.deck.slides.findIndex((s) => s.key === n.slide);
  const slide = bound.deck.slides[index];
  if (slide === undefined) return null;
  const c: At = { bound, anchor, slide, index };
  switch (n.kind) {
    case "slide":
      return { kind: "slide", anchor, slide, index };
    case "notes":
      return { kind: "notes", anchor, slide, index, body: notesBody(bound, slide, index) };
    case "piece":
    case "member": {
      const piece = pieceAt(slide.pieces, n.path);
      if (piece === null) return null;
      return {
        kind: n.kind,
        anchor,
        slide,
        index,
        path: n.path,
        piece,
        body: pieceBody(bound, slide, index, n.path, piece),
      };
    }
    case "cell":
      return cellUnit(c, n);
    case "paragraph":
    case "bullet_group":
      return textUnit(c, n);
  }
}

/** The unit an anchor names, or null. */
export function unitIn(bound: BoundDeck, anchor: AnchorId): Unit | null {
  const n = bound.nodeOf(anchor);
  return n === null ? null : unitOfNode(bound, anchor, n);
}

/** The unit an anchor names, or anchor_not_found with its fate, which a search of every anchor finds. */
export function unitAt(bound: BoundDeck, anchor: AnchorId): Resolved<Unit> {
  const u = unitIn(bound, anchor);
  if (u !== null) return ok(u);
  return no({
    code: "anchor_not_found",
    anchor,
    fate: anchorFate(anchor, bound.map, new Map()),
    candidates: [],
  });
}

/** What a refusal says the anchor is. */
export function kindOf(u: Unit): DeckNodeKind | PieceModel["kind"] {
  return u.kind === "piece" || u.kind === "member" ? u.piece.kind : u.kind;
}

/** The anchor of a body's paragraph, or of the unit that stands for it. */
export function paragraphAnchor(bound: BoundDeck, b: BodyLoc, p: number): AnchorId {
  const own = b.cell === null ? [...b.path, p] : [...b.path, ...b.cell, p];
  return bound.anchorOf(b.slide.key, "paragraph", own) ?? b.holder;
}

/** The placeholder name a piece prints, or null. */
export function nameOf(
  bound: BoundDeck,
  slide: SlideModel,
  piece: PieceModel,
): PlaceholderName | null {
  return placeholderName(bound.deck, slide, piece);
}

/** The text a reader sees in paragraph p of a body, or "" past its last. */
export function textAt(loc: BodyLoc, p: number): string {
  const para = loc.body.paragraphs[p];
  return para === undefined ? "" : plainText(para);
}

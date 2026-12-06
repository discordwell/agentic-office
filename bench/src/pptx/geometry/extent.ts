// Each piece's place and extents on a slide: its box from the place chain with every group transform; a text piece's
// text extent, the area its laid-out lines cover inside the box by its vertical anchor and its first paragraph's
// alignment; and its extent, which is its whole box for a picture, chart, table or kept unit and for a shape with a
// fill or a line, and its text extent otherwise. A group's extents are the unions of its members'.
import type { DeckRead, PieceRead, SlideRead } from "../reader/index.ts";
import { effectiveBox, effectivePara, type GBox } from "../inherit/index.ts";
import { layoutBody, type BodyLayout } from "./layout.ts";

export interface PieceGeometry {
  readonly path: readonly number[];
  readonly piece: PieceRead;
  readonly box: GBox | null;
  /** Turned by other than a multiple of 90 degrees: its box is a bounding box, approximate for overlap. */
  readonly turned: boolean;
  readonly extent: GBox | null;
  readonly textExtent: GBox | null;
  /** A fill, a picture, a table or a kept unit: it hides what is behind it. */
  readonly opaque: boolean;
  readonly content: boolean;
  /** A placeholder that holds no text. */
  readonly emptyPlaceholder: boolean;
  readonly layout: BodyLayout | null;
  readonly members: readonly PieceGeometry[];
}

const CONTENT = new Set(["picture", "chart", "table", "smartart", "media", "ole", "ink", "other"]);

export function union(boxes: readonly (GBox | null)[]): GBox | null {
  const list = boxes.filter((b): b is GBox => b !== null);
  if (list.length === 0) return null;
  const x = Math.min(...list.map((b) => b.x));
  const y = Math.min(...list.map((b) => b.y));
  return {
    x,
    y,
    w: Math.max(...list.map((b) => b.x + b.w)) - x,
    h: Math.max(...list.map((b) => b.y + b.h)) - y,
  };
}

function hasFill(p: PieceRead): boolean {
  if (p.fill !== undefined) return p.fill.kind !== "none";
  return (p.style?.fillIdx ?? 0) > 0;
}
function hasLine(p: PieceRead): boolean {
  if (p.line !== undefined) return p.line;
  return (p.style?.lineIdx ?? 0) > 0;
}

const textOf = (p: PieceRead): string =>
  (p.text?.paragraphs ?? [])
    .map((q) => q.runs.map((r) => ("text" in r ? r.text : "")).join(""))
    .join("");

function textExtent(
  deck: DeckRead,
  slide: SlideRead,
  path: readonly number[],
  box: GBox,
  layout: BodyLayout,
): GBox | null {
  const body = layout.body;
  if (body === null || layout.status === "not_computed") return box;
  const innerTop = box.y + body.tIns;
  const innerH = box.h - body.tIns - body.bIns;
  const h = layout.textHeight;
  const top =
    body.anchor === "ctr"
      ? innerTop + (innerH - h) / 2
      : body.anchor === "b"
        ? innerTop + innerH - h
        : innerTop;
  const innerW = box.w - body.lIns - body.rIns;
  const w = body.wrap === "none" ? layout.widest : Math.min(innerW, layout.widest);
  const align = effectivePara(deck, slide, { piece: path }, 0)?.align ?? "l";
  const left =
    box.x + body.lIns + (align === "ctr" ? (innerW - w) / 2 : align === "r" ? innerW - w : 0);
  return { x: left, y: top, w, h };
}

export function geometryOf(
  deck: DeckRead,
  slide: SlideRead,
  path: readonly number[],
  piece: PieceRead,
): PieceGeometry {
  const placed = effectiveBox(deck, slide, path);
  const members = piece.children.map((c, i) => geometryOf(deck, slide, [...path, i], c));
  const content = CONTENT.has(piece.kind);
  const base = {
    path,
    piece,
    box: placed.box,
    turned: placed.turned || members.some((m) => m.turned),
    content,
    members,
  };
  if (piece.kind === "group") {
    const extent = union(members.map((m) => m.extent));
    return {
      ...base,
      extent,
      textExtent: union(members.map((m) => m.textExtent)),
      opaque: members.some((m) => m.opaque),
      emptyPlaceholder: false,
      layout: null,
    };
  }
  const box = placed.box;
  const text = piece.text !== null && textOf(piece).trim() !== "";
  const layout =
    text && box !== null
      ? layoutBody(deck, slide, { piece: path }, box, piece.text?.paragraphs ?? [])
      : null;
  const tExt = layout === null || box === null ? null : textExtent(deck, slide, path, box, layout);
  const filled = hasFill(piece) || piece.kind === "picture";
  const whole = content || filled || hasLine(piece);
  return {
    ...base,
    extent: whole ? box : tExt,
    textExtent: tExt,
    opaque: content || filled,
    emptyPlaceholder: piece.placeholder !== null && !text,
    layout,
  };
}

/** Every top-level piece of the slide with its members, back to front. */
export function slideGeometry(deck: DeckRead, slide: SlideRead): PieceGeometry[] {
  return slide.pieces.map((p, i) => geometryOf(deck, slide, [i], p));
}

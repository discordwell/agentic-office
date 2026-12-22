// A composed op drawn at its chosen scale: each row at its height, the block where rows.ts starts it. A card part fills
// its row's height, its words on the shared lines and centred down its cards, so the row has one height; a timeline
// stays at its row's top. Cards and lines go behind, everything with words or an icon in front of them. Titles and signs are
// light on a dark slide.
import type { Box, Emu, PieceSlots } from "@agentic-office/types";
import type { Item } from "../told.ts";
import { cxnXml, spXml, type SpSpec } from "../xml.ts";
import { inkOn, onDark, textOn, type Paint } from "../paint.ts";
import { asideOf, cardSpec, chipOnly, openingOf, SIDE_GAP, sideSpec, type Frame, type Look } from "./card.ts";
import { chip, decorOf, markerTop, type DecorKit } from "./decor.ts";
import { box, cellsOf, gapOf, shapeOf } from "./grid.ts";
import { BASE, GAP, IN, labelPt, pt } from "./looks.ts";
import type { Sized } from "./needs.ts";
import type { Piece } from "./pieces.ts";
import type { FrameAt, FrameSized } from "./frames.ts";
import { isFrame, isSteps, type ComposeCtx, type RowSized, type Trial } from "./model.ts";
import { inArea, rowHeights } from "./rows.ts";
import { stepsItems, type StepsSized } from "./steps.ts";
import { titleSpec } from "./titles.ts";
import { bodyFace, lineWidth } from "./widths.ts";

export interface Drawn {
  readonly items: readonly Item[];
  readonly said: string;
  /** The tables and charts to write once the items are told (frames.ts). */
  readonly frames: readonly FrameAt[];
  /** Where the block ends down the slide, where it has the slide's content area to itself; null for elsewhere. */
  readonly foot: number | null;
}

/** An area wider than this share of the slide holds its whole content; a narrower one stands beside another. */
const WHOLE_WIDTH = 0.5;

interface Pen {
  readonly c: ComposeCtx;
  readonly k: number;
  readonly id: () => number;
  readonly back: Item[];
  readonly front: Item[];
  readonly face: string;
  readonly said: string[];
  /** Titles' colour, and the signs' between cards: dark on a light slide, light on a dark one. */
  readonly strong: Paint;
  readonly quiet: Paint;
  readonly frames: FrameAt[];
}

const inches = (e: number): string => (e / 914_400).toFixed(2);

const itemOf = (pen: Pen, sp: SpSpec, label: string, texts: readonly string[]): Item => ({
  xml: spXml(pen.c.x, sp),
  box: sp.box,
  label,
  texts,
  id: sp.id,
  sp,
});

function kitOf(pen: Pen, icon: string | null, slots: PieceSlots | null): DecorKit {
  const w = pen.c.w;
  const slide = pen.c.at.slide.slide;
  const badge = slots?.badge ?? null;
  const chipped = slots?.chip ?? null;
  return {
    x: pen.c.x,
    id: pen.id,
    icon,
    badgeFill: { ref: "accent2" },
    badgeInk: textOn(w, slide, { ref: "accent2" }),
    badgeWidth:
      badge === null ? 0 : lineWidth(pen.face, badge.text, { bold: true, pt: 100, caps: true }),
    chipWidth: chipped === null ? 0 : lineWidth(pen.face, chipped.text, { bold: true, pt: 100 }),
  };
}

/** Operators or arrows in the joins' slots between a row's cards, an arrow at the middle of the marker it leaves. */
function joins(
  pen: Pen,
  s: Sized,
  pieces: readonly Piece[],
  slots: readonly ReturnType<typeof box>[],
  cells: readonly ReturnType<typeof box>[],
): void {
  const j = s.part.join;
  if (j === null) return;
  for (const [i, b] of slots.entries()) {
    const id = pen.id();
    if (j === "arrow") {
      const f = s.frames[i] as Frame;
      const cell = cells[i] ?? b;
      const look = s.looks[i] as Look;
      const q = pieces[s.part.pieces[i] ?? -1];
      const inner = lowered(f, cell, spareOf(s, i, cell)).inner;
      const opening = (q === undefined ? null : openingOf(q.s, q.slots)) ?? "heading";
      const y =
        f.marker > 0 && !look.markerLeft
          ? markerTop(inner, f, look, opening) + f.marker / 2
          : cell.y + cell.h / 2;
      const at = box(b.x + 0.08 * IN, y, b.w - 0.16 * IN, 0);
      const line = { ...at, h: 0 as Emu };
      pen.front.push({
        xml: cxnXml(pen.c.x, {
          id,
          name: `Straight Arrow Connector ${id - 1}`,
          box: line,
          line: { ref: "accent1" },
          arrow: true,
          w: 19_050,
        }),
        box: line,
        label: "arrow",
        texts: [],
        id,
      });
      continue;
    }
    const text = j[i] ?? "";
    const sp: SpSpec = {
      ...titleSpec({ text }, b.w, pen.k, b, id),
      paras: [
        {
          text,
          sizePt: pt(BASE.join, Math.min(pen.k, 1.2)),
          bold: true,
          color: pen.quiet,
          align: "ctr",
        },
      ],
      anchor: "ctr",
    };
    pen.front.push(itemOf(pen, sp, "text box", [text]));
  }
}

/**
 * How far down its cell card i's words start: the share squared of half the room, so the words, sized to clear the fit's
 * band, still clear it.
 */
const spareOf = (s: Sized, i: number, cell: Box): number =>
  (s.share * s.share * (cell.h - (s.beside[i] ?? s.card))) / 2;

/** A card's words and decor centred down it, `d` from its top and bottom: its frame and the box they sit in. */
function lowered(
  frame: Frame,
  cell: Box,
  half: number,
): { readonly frame: Frame; readonly inner: Box } {
  // Insets are whole EMU: a fraction is no ST_Coordinate32, and LibreOffice drew such a panel's words at its top.
  const d = Math.floor(half);
  if (d <= 0) return { frame, inner: cell };
  return {
    frame: { ...frame, top: frame.top + d, bottom: frame.bottom + d },
    inner: box(cell.x, cell.y + d, cell.w, cell.h - 2 * d),
  };
}

/** A card part in a row at `y`, `h` tall: its title, then its cards filling the row, their words centred down them. */
function cards(pen: Pen, s: Sized, pieces: readonly Piece[], y: number, h: number): void {
  const gap = pen.c.op.gap ?? GAP;
  if (s.part.title !== null) {
    const at = box(s.x, y, s.w, s.title - gap / 2);
    const sp = titleSpec(s.part.title, s.w, pen.k, at, pen.id(), pen.strong);
    pen.front.push(itemOf(pen, sp, "text box", [s.part.title.text]));
  }
  const top = y + s.title + s.overhang;
  const room = h - s.title - s.overhang;
  const { rows } = shapeOf(s.part);
  const between = gapOf(s.part, pen.c.op.gap, GAP, s.overhang);
  const cellH = s.part.arrange === "row" ? room : (room - between * (rows - 1)) / rows;
  const laid = cellsOf(s.part, box(s.x, top, s.w, room), cellH, between, pen.k);
  for (const [i, j] of s.part.pieces.entries()) {
    const cell = laid.cells[i];
    if (cell !== undefined) card(pen, s, i, pieces[j] as Piece, cell);
  }
  joins(pen, s, pieces, laid.joins, laid.cells);
  const scale = s.looks[0]?.k ?? pen.k;
  const size = scale === pen.k ? "" : ` at ${pt(BASE.text, scale)} pt`;
  const how = cellH > s.card ? `, its words${size} centred down it` : size;
  pen.said.push(
    `${s.part.pieces.length} in a ${s.part.arrange}, each ${inches(cellH)} in tall${how}`,
  );
}

/** The look with its figure, heading and labels in the tone's inks only where they read on the card at their sizes (inkOn). */
function readable(pen: Pen, look: Look): Look {
  const [w, slide] = [pen.c.w, pen.c.at.slide.slide];
  const heading = pt(BASE.heading, look.k);
  const tone = {
    ...look.tone,
    strong: inkOn(w, slide, look.tone.strong, look.fill, heading, true),
    stat: inkOn(w, slide, look.tone.stat, look.fill, look.statPt, true),
    muted: inkOn(w, slide, look.tone.muted, look.fill, labelPt(look.k), false),
  };
  return { ...look, tone };
}

/** Card i of a part in its cell, with its side heading and decor, its words centred down it. */
function card(pen: Pen, s: Sized, i: number, q: Piece, cell: Box): void {
  const look = readable(pen, s.looks[i] as Look);
  if (chipOnly(q.s, q.slots)) {
    const at = { x: cell.x, y: cell.y, most: cell.w };
    pen.front.push(...chip(kitOf(pen, null, q.slots), q.slots, look, at));
    return;
  }
  const after = s.after[i] ?? [];
  const { frame, inner } = lowered(s.frames[i] as Frame, cell, spareOf(s, i, cell));
  const sp0 = cardSpec(q.s, q.slots, look, { id: pen.id(), box: cell, frame });
  const sp = {
    ...sp0,
    paras: sp0.paras.map((p, n) => (after[n] == null ? p : { ...p, after: after[n] ?? 0 })),
  };
  pen.back.push(
    itemOf(
      pen,
      sp,
      "card",
      sp.paras.map((p) => p.text),
    ),
  );
  if (look.side > 0) {
    const part = asideOf(q.slots);
    const [top, foot] = part === "stat" ? [frame.vpad, frame.vpad] : [frame.top, frame.bottom];
    const at = box(cell.x + frame.left - look.side, cell.y + top, look.side - SIDE_GAP, cell.h - top - foot);
    const head = sideSpec(q.slots, look, { id: pen.id(), box: at });
    pen.front.push(itemOf(pen, head, "text box", [q.slots[part]?.text ?? ""]));
  }
  const kit = kitOf(pen, q.icon?.name ?? null, q.slots);
  pen.front.push(...decorOf(kit, q.slots, look, cell, s.frames[i] as Frame, inner, openingOf(q.s, q.slots) ?? "heading"));
  if (q.icon?.sent != null) pen.said.push(`icon "${q.icon.sent}" drawn as ${q.icon.name}`);
}

export function drawn(c: ComposeCtx, t: Trial, pieces: readonly Piece[]): Drawn {
  const part = c.at.slide.slide.part;
  const night = onDark(c.w, c.at.slide.slide);
  const pen: Pen = {
    c,
    k: t.k,
    id: () => c.w.shapeIds.next(part, c.w.plan.tokens(part)),
    back: [],
    front: [],
    face: bodyFace(c.w, c.at.slide.slide),
    said: [],
    strong: night ? { ref: "bg1" } : { ref: "tx2" },
    quiet: night ? { ref: "bg2" } : { ref: "tx2", mod: "muted" },
    frames: [],
  };
  const gap = c.op.gap ?? GAP;
  const area = c.at.box;
  const left = Math.max(0, area.h - t.total);
  const alone =
    c.op.area === null && !c.at.narrowed && area.w > c.w.state.deck.size.cx * WHOLE_WIDTH;
  const { heights: hs, over } = alone
    ? inArea(t.rows, left)
    : { heights: rowHeights(t.rows, left), over: 0 };
  let y: number = area.y + over;
  for (const [r, row] of t.rows.entries()) {
    const h = hs[r] ?? row.natural;
    if (row.title !== null) {
      const sp = titleSpec(
        row.title,
        area.w,
        t.k,
        box(area.x, y, area.w, row.titleH - gap / 2),
        pen.id(),
        pen.strong,
      );
      pen.front.push(itemOf(pen, sp, "text box", [row.title.text]));
    }
    for (const s of row.parts) drawPart(pen, s, row, pieces, y, h);
    y += h + gap;
  }
  const bottom = Math.min(area.y + area.h, y - gap);
  pen.said.unshift(`the pieces fill ${inches(area.y + over)} to ${inches(bottom)} in`);
  return { items: [...pen.back, ...pen.front], said: pen.said.join("; "), frames: pen.frames, foot: alone ? bottom : null };
}

/** One part of a row at `y`, the row `h` tall: a table or chart in its place, a timeline at the top, or cards. */
function drawPart(
  pen: Pen,
  s: Sized | StepsSized | FrameSized,
  row: RowSized,
  pieces: readonly Piece[],
  y: number,
  h: number,
): void {
  if (isFrame(s)) {
    const at = box(s.x, y + row.titleH, s.w, h - row.titleH);
    pen.frames.push({ sized: s, box: at });
    const what = s.table === null ? "a chart" : `a table, its text ${s.sizePt} pt,`;
    pen.said.push(`${what} ${inches(at.w)} by ${inches(at.h)} in`);
  } else if (isSteps(s)) {
    const kits = s.pieces.map((q) => kitOf(pen, q.icon?.name ?? null, q.slots));
    const all = stepsItems(s, y + row.titleH, kits);
    pen.back.push(...all.filter((i) => i.label === "line"));
    pen.front.push(...all.filter((i) => i.label !== "line"));
    const lines =
      s.dateLines === 1
        ? "on one line each"
        : `on up to ${s.dateLines} lines, the words under them level`;
    pen.said.push(`a timeline of ${s.pieces.length} steps, dates at ${s.type.datePt} pt ${lines}`);
  } else cards(pen, s, pieces, y + row.titleH, h - row.titleH);
}

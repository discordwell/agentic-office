// A composed op drawn at its chosen scale: each row as tall as its fullest part needs, a row with a table or a chart
// taking the area's height left (rows.ts), and what no row takes left under the block. A row of one card part has its
// cards as tall as its fullest card needs, their text from the top on the shared lines; in a row of several parts each
// card part fills the row's height, its words centred down its cards, so the row has one height; a timeline stays at
// its row's top. Cards and lines go behind, everything with words or an icon in front of them. Titles and signs are
// light on a dark slide.
import type { Box, Emu, PieceSlots } from "@agentic-office/types";
import type { Item } from "../told.ts";
import { cxnXml, spXml, type SpSpec } from "../xml.ts";
import { inkOn, onDark, textOn, type Paint } from "../paint.ts";
import { cardSpec, chipOnly, SIDE_GAP, sideSpec, type Frame, type Look } from "./card.ts";
import { chip, decorOf, type DecorKit } from "./decor.ts";
import { box, cellsOf, gapOf, shapeOf } from "./grid.ts";
import { BASE, GAP, IN, pt } from "./looks.ts";
import type { Sized } from "./needs.ts";
import type { Piece } from "./pieces.ts";
import type { FrameAt, FrameSized } from "./frames.ts";
import { isFrame, isSteps, type ComposeCtx, type RowSized, type Trial } from "./model.ts";
import { rowHeights } from "./rows.ts";
import { stepsItems, type StepsSized } from "./steps.ts";
import { titleSpec } from "./titles.ts";
import { bodyFace, lineWidth } from "./widths.ts";

export interface Drawn {
  readonly items: readonly Item[];
  readonly said: string;
  /** The tables and charts to write once the items are told (frames.ts). */
  readonly frames: readonly FrameAt[];
}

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
    badgeInk: textOn(w, slide, { ref: "accent2" }),
    badgeWidth:
      badge === null ? 0 : lineWidth(pen.face, badge, { bold: true, pt: 100, caps: true }),
    chipWidth: chipped === null ? 0 : lineWidth(pen.face, chipped, { bold: true, pt: 100 }),
  };
}

/** Operators or arrows in the joins' slots between a row's cards. */
function joins(
  pen: Pen,
  s: Sized,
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
      const y =
        f.marker > 0 && !(s.looks[i] as Look).markerLeft
          ? cell.y + f.vpad + f.marker / 2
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
      ...titleSpec(text, b.w, pen.k, b, id),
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

/**
 * A card part in a row at `y`, `h` tall: its title, then its cards, as tall as they need, the part centred down the
 * row; or, with `fill` (a row of several parts), its cards filling the row, their words centred down them.
 */
function cards(
  pen: Pen,
  s: Sized,
  pieces: readonly Piece[],
  y: number,
  h: number,
  fill: boolean,
): void {
  const gap = pen.c.op.gap ?? GAP;
  const own = fill ? h : Math.min(h, s.natural);
  const y0 = y + (h - own) / 2;
  if (s.part.title !== null) {
    const at = box(s.x, y0, s.w, s.title - gap / 2);
    const sp = titleSpec(s.part.title, s.w, pen.k, at, pen.id(), pen.strong);
    pen.front.push(itemOf(pen, sp, "text box", [s.part.title]));
  }
  const top = y0 + s.title + s.overhang;
  const room = own - s.title - s.overhang;
  const { rows } = shapeOf(s.part);
  const between = gapOf(s.part, pen.c.op.gap, GAP);
  const cellH = s.part.arrange === "row" ? room : (room - between * (rows - 1)) / rows;
  const laid = cellsOf(s.part, box(s.x, top, s.w, room), cellH, between, pen.k);
  for (const [i, j] of s.part.pieces.entries()) {
    const cell = laid.cells[i];
    if (cell !== undefined) card(pen, s, i, pieces[j] as Piece, cell, fill);
  }
  joins(pen, s, laid.joins, laid.cells);
  const scale = s.looks[0]?.k ?? pen.k;
  const size = scale === pen.k ? "" : ` at ${pt(BASE.text, scale)} pt`;
  const how = fill && cellH > s.card ? `, its words${size} centred down it` : size;
  pen.said.push(
    `${s.part.pieces.length} in a ${s.part.arrange}, each ${inches(cellH)} in tall${how}`,
  );
}

/** The look with its figure and heading in the tone's inks only where they read on the card at their sizes (inkOn). */
function readable(pen: Pen, look: Look): Look {
  const [w, slide] = [pen.c.w, pen.c.at.slide.slide];
  const heading = pt(BASE.heading, look.k);
  const tone = {
    ...look.tone,
    strong: inkOn(w, slide, look.tone.strong, look.fill, heading, true),
    stat: inkOn(w, slide, look.tone.stat, look.fill, look.statPt, true),
  };
  return { ...look, tone };
}

/** Card i of a part in its cell, with its side heading and decor; with `fill`, its words centred down it. */
function card(pen: Pen, s: Sized, i: number, q: Piece, cell: Box, fill: boolean): void {
  const look = readable(pen, s.looks[i] as Look);
  if (chipOnly(q.s, q.slots)) {
    const at = { x: cell.x, y: cell.y, most: cell.w };
    pen.front.push(...chip(kitOf(pen, null, q.slots), q.slots, look, at));
    return;
  }
  const after = s.after[i] ?? [];
  // Lowered by the share squared of half the room, so the words, sized to clear the fit's band, still clear it.
  const d = fill ? (s.share * s.share * (cell.h - s.card)) / 2 : 0;
  const { frame, inner } = lowered(s.frames[i] as Frame, cell, d);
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
    const at = box(
      cell.x + frame.left - look.side,
      cell.y + frame.top,
      look.side - SIDE_GAP,
      cell.h - frame.top - frame.bottom,
    );
    const head = sideSpec(q.slots, look, { id: pen.id(), box: at });
    pen.front.push(itemOf(pen, head, "text box", [q.slots.heading ?? ""]));
  }
  const kit = kitOf(pen, q.icon?.name ?? null, q.slots);
  pen.front.push(...decorOf(kit, q.slots, look, cell, s.frames[i] as Frame, inner));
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
  const hs = rowHeights(t.rows, Math.max(0, area.h - t.total));
  let y: number = area.y;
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
      pen.front.push(itemOf(pen, sp, "text box", [row.title]));
    }
    for (const s of row.parts) drawPart(pen, s, row, pieces, y, h);
    y += h + gap;
  }
  const bottom = Math.min(area.y + area.h, y - gap);
  pen.said.unshift(`the pieces fill ${inches(area.y)} to ${inches(bottom)} in`);
  return { items: [...pen.back, ...pen.front], said: pen.said.join("; "), frames: pen.frames };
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
  } else cards(pen, s, pieces, y + row.titleH, h - row.titleH, row.parts.length > 1);
}

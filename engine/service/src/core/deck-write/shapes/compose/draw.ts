// A composed op drawn at its chosen scale: the area's height left once every row has what it needs goes to the rows,
// by their shares when any row sends one, else in proportion to their needs, each row only as far as one of its parts
// can use it (rows.ts); what no row can use sits above and below, so the block is centred in the area. Each card
// part's cards fill their row up to GROW times what their text needs, centred in it, their text from the top on the
// shared lines; a panel fills its row and centres its words down it; a timeline stays at its row's top. Cards and
// lines go behind, everything with words or an icon in front of them. Titles and signs are light on a dark slide.
import type { Box, Emu } from "@agentic-office/types";
import type { Item } from "../told.ts";
import { cxnXml, spXml, type SpSpec } from "../xml.ts";
import { onDark, textOn, type Paint } from "../paint.ts";
import { cardSpec, chipSpec, SIDE_GAP, sideSpec, type Frame, type Look } from "./card.ts";
import { decorOf, type DecorKit } from "./decor.ts";
import { box, cellsOf, gapOf, shapeOf } from "./grid.ts";
import { BASE, GAP, IN, pt } from "./looks.ts";
import type { Sized } from "./needs.ts";
import type { Piece } from "./pieces.ts";
import type { FrameAt, FrameSized } from "./frames.ts";
import { isFrame, isSteps, type ComposeCtx, type RowSized, type Trial } from "./model.ts";
import { isPanel, rowHeights, usable } from "./rows.ts";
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

function kitOf(pen: Pen, icon: string | null, badge: string | null): DecorKit {
  const w = pen.c.w;
  const slide = pen.c.at.slide.slide;
  return {
    x: pen.c.x,
    id: pen.id,
    icon,
    badgeInk: textOn(w, slide, { ref: "accent2" }),
    badgeWidth:
      badge === null ? 0 : lineWidth(pen.face, badge, { bold: true, pt: 100, caps: true }),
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
 * A card part in a row at `y`, `h` tall: its title, then its cards, as tall as the row up to what they can use
 * (rows.ts), the part centred down the row. A panel fills the row and centres its words down its card; so does a
 * lone card in its own row, within the height it can use.
 */
function cards(
  pen: Pen,
  s: Sized,
  pieces: readonly Piece[],
  y: number,
  h: number,
  panel: boolean,
): void {
  const gap = pen.c.op.gap ?? GAP;
  const own = panel ? h : Math.min(h, usable(s, pen.c.op.gap));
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
  const centred = panel || s.part.pieces.length === 1;
  for (const [i, j] of s.part.pieces.entries()) {
    const cell = laid.cells[i];
    if (cell !== undefined) card(pen, s, i, pieces[j] as Piece, cell, centred);
  }
  joins(pen, s, laid.joins, laid.cells);
  const scale = s.looks[0]?.k ?? pen.k;
  const size = scale === pen.k ? "" : ` at ${pt(BASE.text, scale)} pt`;
  const how = centred && cellH > s.card ? `, its words${size} centred down it` : size;
  pen.said.push(
    `${s.part.pieces.length} in a ${s.part.arrange}, each ${inches(cellH)} in tall${how}`,
  );
}

/** Card i of a part in its cell, with its side heading and decor; a panel's words centred down it. */
function card(pen: Pen, s: Sized, i: number, q: Piece, cell: Box, panel: boolean): void {
  const look = s.looks[i] as Look;
  if (q.slots.chip !== null) {
    chip(pen, q, look, cell);
    return;
  }
  const after = s.after[i] ?? [];
  const { frame, inner } = lowered(s.frames[i] as Frame, cell, panel ? (cell.h - s.card) / 2 : 0);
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
  const kit = kitOf(pen, q.icon?.name ?? null, q.slots.badge);
  pen.front.push(...decorOf(kit, q.slots, look, cell, s.frames[i] as Frame, inner));
  if (q.icon?.sent != null) pen.said.push(`icon "${q.icon.sent}" drawn as ${q.icon.name}`);
}

/** A chip: a pill sized to its words at the cell's top left. */
function chip(pen: Pen, q: Piece, look: Look, cell: Box): void {
  const size = pt(BASE.chip, pen.k);
  const wide =
    lineWidth(pen.face, q.slots.chip ?? "", { bold: true, pt: size }) * 1.04 +
    0.5 * IN * Math.min(pen.k, 1.2);
  const tall = size * 12_700 * 1.25 + 0.12 * IN * Math.min(pen.k, 1.2);
  const sp = chipSpec(q.slots, look, {
    id: pen.id(),
    box: box(cell.x, cell.y, Math.min(cell.w, wide), tall),
  });
  pen.back.push(itemOf(pen, sp, "chip", [q.slots.chip ?? ""]));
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
  const { hs, spare } = rowHeights(t.rows, Math.max(0, area.h - t.total), c.op.gap);
  const top = area.y + Math.floor(spare / 2);
  let y = top;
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
  pen.said.unshift(`the pieces fill ${inches(top)} to ${inches(bottom)} in`);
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
    const icons = s.pieces.map((q) => q.icon?.name ?? null);
    const all = stepsItems(s, y + row.titleH, kitOf(pen, null, null), icons);
    pen.back.push(...all.filter((i) => i.label === "line"));
    pen.front.push(...all.filter((i) => i.label !== "line"));
    pen.said.push(
      `a timeline of ${s.pieces.length} steps, dates at ${s.datePt} pt on one line each`,
    );
  } else cards(pen, s, pieces, y + row.titleH, h - row.titleH, isPanel(s, row));
}

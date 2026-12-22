// A table written once into a copy of the draft and read back, so every cell's face, size and bold come from the chain
// a read draws it with, the table style's bands included; and its rows' heights for the widths its columns take
// (core/pieces/fit-widths.ts), with core/fit's own measurement.
import type { FontMetricsSource } from "@agentic-office/contracts";
import type { Emu } from "@agentic-office/types";
import { layoutBody } from "../../fit/index.ts";
import type { Drawn } from "../../pieces/columns.ts";
import { pieceAt, readDeck, type PieceModel, type SlideModel } from "../../pml/index.ts";
import { frontOf } from "../compile.ts";
import { PartPlan } from "../parts.ts";
import type { DeckWork } from "../work.ts";

/** The path of the table piece whose element starts at `from`, at any depth. */
function pathAt(
  pieces: readonly PieceModel[],
  from: number,
  up: readonly number[] = [],
): number[] | null {
  for (const [i, p] of pieces.entries()) {
    if (p.table !== null && p.src.from === from) return [...up, i];
    const hit = pathAt(p.children, from, [...up, i]);
    if (hit !== null) return hit;
  }
  return null;
}

/** The draft with the frame in front of the slide's pieces and `extra` applied to the same plan, read back. */
export function drawnWith(
  w: DeckWork,
  slide: SlideModel,
  frame: string,
  extra: (plan: PartPlan) => void,
  replace: { readonly from: number; readonly to: number } | null = null,
): Drawn | string {
  const plan = new PartPlan(w.state.doc);
  extra(plan);
  const t = plan.tokens(slide.part);
  const at = replace ?? { from: frontOf(t), to: frontOf(t) };
  plan.splice(slide.part, { ...at, text: frame });
  const built = plan.build();
  if (!built.ok) return `package: ${built.refusal.reason} ${built.refusal.detail}`;
  const read = readDeck(built.doc);
  if (!read.ok) return `the table read back: ${read.refusal.reason} ${read.refusal.detail}`;
  const s = read.model.slides.find((x) => x.key === slide.key);
  if (s === undefined) return `slide ${slide.key} is gone from the copy`;
  const path = replace === null ? [s.pieces.length - 1] : pathAt(s.pieces, replace.from);
  return path === null ? "the table is not in the copy" : { deck: read.model, slide: s, path };
}

const sum = (xs: readonly number[]): number => xs.reduce((s, x) => s + x, 0);

/** Each row's height for these widths: its tallest cell's lines and insets, never below `floor`. */
export function rowHeights(
  d: Drawn,
  widths: readonly Emu[],
  floor: number,
  fonts: FontMetricsSource,
): Emu[] {
  const table = pieceAt(d.slide.pieces, d.path)?.table;
  return (table?.rows ?? []).map((row, r) => {
    let tallest = floor;
    for (const [c, cell] of row.cells.entries()) {
      if (cell.hMerge || cell.vMerge || cell.rowSpan > 1) continue;
      const w = sum(widths.slice(c, c + cell.gridSpan));
      const box = { x: 0 as Emu, y: 0 as Emu, w: w as Emu, h: floor as Emu };
      const l = layoutBody(cell.text, box, d.deck, d.slide, { piece: d.path, cell: [r, c] }, fonts);
      if (l.status !== "not_computed") tallest = Math.max(tallest, l.needs);
    }
    return Math.ceil(tallest) as Emu;
  });
}

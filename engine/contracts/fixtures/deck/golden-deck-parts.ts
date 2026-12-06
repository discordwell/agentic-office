// The builders golden-deck.ts writes the FY27 briefing's DeckProjection with: anchors, boxes in inches, fits, flags and
// the piece, unit and paragraph views. README.md beside this file gives the rules the texts follow.
import { emu, type AnchorId, type Box, type ClassId } from "@agentic-office/types";
import type { FitFact, FontShown } from "../../src/deck/fit.ts";
import type { PhType, PlaceholderName } from "../../src/deck/model-values.ts";
import type { ChartView } from "../../src/deck/chart-view.ts";
import type {
  DeckFlag,
  ParagraphView,
  PieceFile,
  PieceView,
  UnitView,
} from "../../src/deck/projection.ts";

export const a = (s: string): AnchorId => s as AnchorId;
export const box = (x: number, y: number, w: number, h: number): Box => ({
  x: emu(x),
  y: emu(y),
  w: emu(w),
  h: emu(h),
});
export const GEORGIA: FontShown = {
  name: "Georgia",
  drawnWith: "Liberation Serif",
  status: "substitute",
};
export const CALIBRI: FontShown = { name: "Calibri", drawnWith: "Carlito", status: "same_widths" };
export const ARIAL: FontShown = {
  name: "Arial",
  drawnWith: "Liberation Sans",
  status: "same_widths",
};

/** One of nine places by thirds of the 13.33 × 7.50 in slide, by the box's centre. */
function coarseOf(b: Box): string {
  const cx = (b.x + b.w / 2) / 914_400;
  const cy = (b.y + b.h / 2) / 914_400;
  const col = cx < 13.333 / 3 ? "left" : cx < (2 * 13.333) / 3 ? "center" : "right";
  const row = cy < 2.5 ? "upper" : cy < 5 ? "middle" : "lower";
  return row === "middle" && col === "center" ? "middle" : `${row} ${col}`;
}

export function fit(
  anchor: string,
  slide: number,
  status: FitFact["status"],
  needs: number,
  has: number,
  faces: readonly FontShown[],
  lines: number,
): FitFact {
  return {
    anchor: a(anchor),
    slide,
    status,
    needs: emu(needs),
    has: emu(has),
    lines,
    before: null,
    metrics: faces.some((f) => f.status === "substitute") ? "approximate" : "measured",
    faces,
    autofit: "none",
    overlaps: [],
    offSlide: null,
    why: null,
  };
}
export const para = (
  anchor: string | null,
  text: string,
  level = 1,
  bullet: string | null = null,
): ParagraphView => ({
  anchor: anchor === null ? null : a(anchor),
  level,
  bullet,
  text,
  flags: [],
});
/** A body of bullets the box stands for: `bullets` counts the level-1 ones. */
export const bulletUnit = (paragraphs: readonly ParagraphView[]): UnitView => ({
  anchor: null,
  bullets: paragraphs.filter((p) => p.level === 1).length,
  paragraphs,
});
/** A piece of one paragraph, which stands for it. */
export const textUnit = (text: string): UnitView => ({
  anchor: null,
  bullets: null,
  paragraphs: [para(null, text)],
});
export const file = (
  element: string,
  id: number,
  name: string,
  placeholder: { readonly type: PhType; readonly idx: number } | null = null,
): PieceFile => ({ element, id, name, placeholder });

export interface PieceSpec {
  readonly anchor: string;
  readonly label: string;
  readonly placeholder?: string;
  readonly klass?: string;
  readonly box: Box;
  readonly fit?: FitFact;
  readonly flags?: readonly DeckFlag[];
  readonly units?: readonly UnitView[];
  readonly children?: readonly PieceView[];
  readonly table?: readonly (readonly string[])[];
  readonly tableAnchors?: readonly (readonly string[])[];
  readonly kept?: string;
  readonly alt?: string;
  readonly facts?: readonly string[];
  readonly file: PieceFile;
  readonly chart?: ChartView;
}
export function piece(s: PieceSpec): PieceView {
  const table =
    s.table === undefined
      ? null
      : s.table.map((row, r) =>
          row.map((text, c) => ({ anchor: a(s.tableAnchors?.[r]?.[c] ?? ""), text })),
        );
  return {
    anchor: a(s.anchor),
    label: s.label,
    placeholder: s.placeholder === undefined ? null : (s.placeholder as PlaceholderName),
    klass: s.klass === undefined ? null : (s.klass as ClassId),
    box: s.box,
    coarse: coarseOf(s.box),
    fit: s.fit ?? null,
    flags: s.flags ?? [],
    units: s.units ?? [],
    children: s.children ?? [],
    table,
    kept: s.kept ?? null,
    alt: s.alt ?? null,
    facts: s.facts ?? [],
    file: s.file,
    chart: s.chart ?? null,
  };
}

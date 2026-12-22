// The area a shape gives its text, inside which PowerPoint lays the body's insets: a preset's by its definition's a:rect
// (ECMA-376 Part 1, presetShapeDefinitions.xml, in text-areas.generated.json, written by scripts/connection-sites.ts),
// a diamond's middle half and a rounded rectangle's sides past its corners; a freeform's by its own a:rect
// (20.1.9.22), its whole box where it has none.
import type { Box } from "@agentic-office/types";
import { guidesIn, type GuideForm } from "../connect/guides.ts";
import { pieceAt, type PieceModel, type SlideModel, type TextAt } from "../pml/index.ts";
import { IDENTITY } from "./geometry.ts";
import { filledOf, holdsLine } from "./outline.ts";
import type { BodySettings } from "./settings.ts";
import presets from "./text-areas.generated.json" with { type: "json" };

type Sides = BodySettings["insets"];

/** The left, top, right and bottom of a shape's text area as its definition writes them, by guide or as a number. */
export interface AreaForm extends GuideForm {
  readonly rect: readonly [l: string, t: string, r: string, b: string];
}

const PRESETS = presets as unknown as Readonly<Record<string, AreaForm | undefined>>;
const WHOLE: Sides = { l: 0, t: 0, r: 0, b: 0 };

/** How far the shape's text area lies inside its w × h box. */
export function textAreaInset(p: Partial<Pick<PieceModel, "geometry" | "adjusts" | "ownArea">>, w: number, h: number): Sides {
  const form = p.geometry === "custom" ? p.ownArea : PRESETS[p.geometry ?? "rect"];
  if (form === undefined) return WHOLE;
  const at = guidesIn(form, p.adjusts ?? {}, w, h);
  const [l, t, r, b] = form.rect.map(at) as [number, number, number, number];
  return { l, t, r: w - r, b: h - b };
}

/** The shape a text at `at` is in; null for a cell or the notes, whose area is their whole box. */
const shapeOf = (slide: SlideModel, at: TextAt): PieceModel | null =>
  "notes" in at || at.cell !== undefined ? null : pieceAt(slide.pieces, at.piece);

/** Whether words laid out in a box, a line each, stand inside their shape, though past the area it gives them. */
export function inShape(slide: SlideModel, at: TextAt, box: Box, words: readonly Box[]): boolean {
  const p = shapeOf(slide, at);
  const drawn = p === null || words.length === 0 ? null : filledOf(p, { x: 0, y: 0, w: box.w, h: box.h }, IDENTITY);
  return drawn !== null && words.every((l) => holdsLine(drawn, l));
}

/** The body's insets inside its shape's text area: a cell's and the notes' area is their whole box. */
export function inTextArea(s: BodySettings, slide: SlideModel, at: TextAt, box: Box): BodySettings {
  const p = shapeOf(slide, at);
  if (p === null) return s;
  const a = textAreaInset(p, box.w, box.h);
  const i = s.insets;
  return { ...s, insets: { l: i.l + a.l, t: i.t + a.t, r: i.r + a.r, b: i.b + a.b } };
}

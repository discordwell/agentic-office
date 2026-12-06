// The area a preset shape gives its text (ECMA-376 Part 1, presetShapeDefinitions.xml, each shape's a:rect): a rounded
// rectangle's sides come in by (1 - cos 45°) of its corner's radius, an ellipse's by (1 - cos 45°) of its half width
// and half height. PowerPoint lays the body's insets inside that area, not inside the whole box.
import type { Box } from "@agentic-office/types";
import { pieceAt, type PieceModel, type SlideModel, type TextAt } from "../pml/index.ts";
import type { BodySettings } from "./settings.ts";

type Sides = BodySettings["insets"];

const IN = 1 - Math.SQRT1_2;
const WHOLE: Sides = { l: 0, t: 0, r: 0, b: 0 };

/** How far the shape's text area lies inside its w × h box; null for a shape whose area is not known here. */
export function textAreaInset(p: PieceModel, w: number, h: number): Sides | null {
  if (p.geometry === null || p.geometry === "rect") return WHOLE;
  if (p.geometry === "roundRect") {
    const adj = Math.min(Math.max(p.adjusts?.["adj"] ?? 16_667, 0), 50_000);
    const i = ((Math.min(w, h) * adj) / 100_000) * IN;
    return { l: i, t: i, r: i, b: i };
  }
  if (p.geometry === "ellipse") {
    const [x, y] = [(w / 2) * IN, (h / 2) * IN];
    return { l: x, t: y, r: x, b: y };
  }
  return null;
}

/** The body's insets inside its shape's text area: a cell's and the notes' area is their whole box. */
export function inTextArea(s: BodySettings, slide: SlideModel, at: TextAt, box: Box): BodySettings {
  if ("notes" in at || at.cell !== undefined) return s;
  const p = pieceAt(slide.pieces, at.piece);
  const a = p === null ? null : textAreaInset(p, box.w, box.h);
  if (a === null) return s;
  const i = s.insets;
  return { ...s, insets: { l: i.l + a.l, t: i.t + a.t, r: i.r + a.r, b: i.b + a.b } };
}

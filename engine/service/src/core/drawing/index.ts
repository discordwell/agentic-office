// core/drawing: a drawing typed as text read into native shapes, for whatever file they go in.
export { readSvg, type Page, type SvgDrawing } from "./svg.ts";
export { partsBounds, upright } from "./model.ts";
export type {
  Drawing,
  DrawnGroup,
  DrawnPart,
  DrawnShape,
  DrawnText,
  Geometry,
  Ink,
  Measure,
  Place,
  Preset,
  Area,
  Run,
  Stroke,
  WordLine,
} from "./model.ts";

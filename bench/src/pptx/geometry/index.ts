// The bench's deck geometry: boxes through every group transform, text extents laid out by its own line breaker over
// its own metric table, overlap and off-slide (flags.ts), and a rendered PDF's words paired with pieces. Written from
// the definitions, not from core/fit.
export { geometryOf, slideGeometry, union, type PieceGeometry } from "./extent.ts";
export {
  intersect,
  OFF_SLIDE_MIN,
  offSlide,
  OVERLAP_MIN,
  overlaps,
  type OffSlideFlag,
  type OverlapFlag,
} from "./flags.ts";
export { layoutBody, type BodyLayout, type FitStatus } from "./layout.ts";
export { classOf, faceFor, type Face, type FaceAnswer } from "./metrics.ts";
export { renderFit, type RenderFit, type RenderedWords } from "./render-fit.ts";

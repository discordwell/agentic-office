// core/fit: the metrics source over the fonts' generated table, text layout, autofit, geometry with group
// transforms, overlap and off-slide, computed in process with no render. Pack 1 is the common Microsoft faces with
// the open clones that share their widths; pack 2 is more faces, measured through their clones.
export { fitBody, type AutofitOutcome, type Fitted } from "./autofit.ts";
export { brokenWord } from "./broken.ts";
export { laidLines, shortEnd } from "./short-end.ts";
export { SINGLE_LINE_EM } from "./calibration.ts";
export { classOf, type FaceClass } from "./classes.ts";
export { letterEm, parted, UNSPACED, widestWord } from "./east-asian.ts";
export { fallbackMetrics, packFace, packMetrics, type PackFace } from "./fonts.ts";
export {
  apply,
  boundsOf,
  compose,
  frameOf,
  groupAffine,
  groupsAffine,
  groupsOf,
  invert,
  mapBox,
  memberBox,
  memberMove,
  memberPlace,
  ownAffine,
  type Affine,
  type Frame,
  type Point,
} from "./geometry.ts";
export { fitShare, layoutBody, roomShare, type BodyLayout, type LayoutOptions } from "./layout.ts";
export { boundsIn, drawsAt, filledOf, holdsLine, type Drawn } from "./outline.ts";
export { ENDLESS_PT, leastLength } from "./least.ts";
export { hasWidthsOf } from "./pdf-widths.ts";
export {
  intersect,
  isBackground,
  offSlide,
  overlaps,
  union,
  type OffSlide,
  type OverlapFlag,
  type PieceExtent,
  type Side,
} from "./overlap.ts";
export type { BodySettings } from "./settings.ts";
export { fitSlide, hasText, type BodyFit, type SlideFit } from "./slide.ts";
export { textAreaInset } from "./text-area.ts";
export { uprightRoom, type UprightRoom } from "./upright.ts";

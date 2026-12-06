// The bench's own resolver of the deck's chains for look, colour and place. It never imports core/pml, so a fault in
// the core's resolver is not repeated here.
export { effectiveBody, type EffectiveBody } from "./body.ts";
export {
  chainOf,
  groupsAt,
  layoutOf,
  masterOf,
  pieceAt,
  type LookSource,
  type TextAt,
} from "./chain.ts";
export { colorMap, resolveColor, type EffectiveColor } from "./color.ts";
export { effectivePara, type EffectivePara } from "./para.ts";
export { effectiveBox, toSlide, type EffectiveBox, type GBox } from "./place.ts";
export { declaredRun, effectiveRun, fontRefOf, type EffectiveRun } from "./run.ts";

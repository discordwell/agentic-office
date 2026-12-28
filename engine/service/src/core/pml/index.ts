// core/pml: the PresentationML reader and the deck model, placeholder matching and names, the inheritance
// resolver, the kept-unit scanner and hidden facts.
export type * from "./model.ts";
export { cropRead, cropWords, fillCrop, shownOf } from "./crop.ts";
export { onceForSlide } from "./by-slide.ts";
export { blended, coverOf, drawColor, type ColorContext } from "./color.ts";
export { coreProps, type CoreProps } from "./core-props.ts";
export {
  bodyRun,
  declaredPara,
  declaredRun,
  drawnRun,
  effectiveBody,
  effectiveBox,
  effectivePara,
  effectiveRun,
  faceOf,
  givenRun,
  levelPara,
  levelSize,
  pieceAt,
  writtenColor,
  type DeclaredFrom,
  type EffectivePara,
  type EffectiveRun,
  type LookSource,
  type TextAt,
} from "./inherit.ts";
export { bandsOf, drawnFill, styleRun } from "./inherit-chain.ts";
export { readColorMap } from "./masters.ts";
export { languageOf, mainLanguage, markedRuns, slideParts, wordsByLanguage } from "./marked-words.ts";
export {
  layoutMatch,
  layoutOf,
  masterMatch,
  masterOf,
  masterType,
  matchPlaceholder,
  placeholderName,
  unmatchedPlaceholders,
  type Matched,
  type PhRef,
} from "./match.ts";
export { oncePerPicture } from "./image-once.ts";
export { pixelSize } from "./image-size.ts";
export { placeholderNames, type Placed } from "./names.ts";
export { PRESET_COLORS } from "./preset-colors.ts";
export { piecesOfSheet, readDeck, type DeckRead } from "./read.ts";
export { withBuiltInStyles } from "./table-style-built-in.ts";
export { comeByClicks } from "./timing.ts";

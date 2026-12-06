// The deck census and its comparison, with the census's own classes.
export { census, CENSUS_AREAS, type Census, type CensusArea, type CensusLine } from "./census.ts";
export { deckClasses, masterLabel, type CensusClass } from "./classes.ts";
export { compareCensus, type Finding } from "./compare.ts";
export { pieceKey, slideKey, walkPieces } from "./keys.ts";
export { membersOf, type Member, type Prop, type Value } from "./members.ts";
export {
  hasPlace,
  placeClasses,
  shapeClasses,
  type CensusPlace,
  type CensusShapeClass,
} from "./places.ts";
export { K1, K2, K3, K4, K5, K6 } from "./thresholds.ts";
export { notesText, paragraphText, titleOf } from "./units.ts";

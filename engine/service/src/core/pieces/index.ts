// core/pieces: bullet groups, classes with the layout rule, place and shape classes, departures, the units an
// anchor names, the projection with its three switches, deck.read's filters, and doc.search over decks.
export { habitOfLot, textClasses, type ClassInfo, type ClassSet, type Lot } from "./classes.ts";
export { deckDepartures, withAnchors, type DepartureAt } from "./departures.ts";
export { houseFaces, themeFaces, type FaceKind, type HouseFace } from "./house-faces.ts";
export { deckFrame, viewEnv, type Frame } from "./frame.ts";
export { geometryKey, slideGeometry, stretched, type PieceGeometry } from "./geometry.ts";
export {
  bodyUnits,
  bulletGroups,
  isEmptyParagraph,
  type BodyUnit,
  type BulletGroup,
} from "./groups.ts";
export { classLabel, geometryWord, presetNamed } from "./labels.ts";
export { memberLook, type Look, type LookProp } from "./looks.ts";
export { hasText, membersOf, paragraphText, roleOf, type Member } from "./members.ts";
export { deckNodes, nodeKey, slideNodes, type DeckNode } from "./nodes.ts";
export { placeClasses, placeOfLot, type PlaceInfo, type PlaceSet } from "./places.ts";
export { readDeckView, type DeckReadResult } from "./project.ts";
export { searchDeck, type DeckSearchResult } from "./search.ts";
export { pickSlides, slidesText, type DeckReadRefusal } from "./select.ts";
export { shapeClasses, type ShapeClass } from "./shapes.ts";
export type { DeckState, DeckViewContext } from "./state.ts";
export { fieldAtom, plainText } from "./text.ts";
export { bodyWays } from "./body-ways.ts";
export { cellSize, smallerInTable, sizedRuns } from "./text-sizes.ts";
export { columnWidths, type Measured } from "./columns.ts";
export * from "./thresholds.ts";
export { footersOn, isTitleLayout, showsPlace } from "./footers-on.ts";
export { loneColours, type LoneColour } from "./lone-colours.ts";
export { masterPieces, type MasterPiece } from "./master-pieces.ts";
export { drawnPictures, type DrawnPicture, type PicturePlace } from "./drawn-pictures.ts";
export { drawnWords, type DrawnWords } from "./drawn-words.ts";
export { pieceLabel, slideView, unitOf, type ViewEnv } from "./views.ts";
export { isLook, LOOK_CAP } from "./look.ts";
export { evenedAt } from "./title-lines.ts";
export { COMPOSED } from "./dense.ts";

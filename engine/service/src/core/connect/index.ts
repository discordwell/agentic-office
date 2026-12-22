// core/connect: a deck's connectors: where they are glued to pieces, the way they take between them, and where each
// run of one is drawn.
export { besideAt, wordsBeside, type Ground, type Spot } from "./beside.ts";
export { chosen, pathOf, type Around, type Chosen, type Wish } from "./choose.ts";
export { crossings, type Crossing } from "./crossings.ts";
export { coverOf, glueOf, siteOf, type Glue } from "./glue.ts";
export type { SiteForm } from "./guides.ts";
export { keptAdjusts } from "./kept.ts";
export { isBeside, labels, labelStep, offPath } from "./label.ts";
export { drawnPath, kindOf } from "./path.ts";
export { routed, type End, type Kind, type Route } from "./route.ts";
export { sideOf, SIDES, siteAtSide, type Side } from "./sides.ts";
export { sitesOf, wayOf, type Site, type Stood, type Way } from "./sites.ts";
export { back, groupSpace, pieceSpace, put, seenBox, type Affine, type Point, type Rect } from "./space.ts";
export { crosses, inTheWay, shownOn, type Shown } from "./through.ts";
export { joinedOn, ownXfrm, stoodOf, tieOf, type Joined, type Tie } from "./ties.ts";

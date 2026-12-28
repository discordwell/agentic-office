// The document model (OpenDocument's reading): every story's blocks and pieces, read once per document.
import type { OpenDocument } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import { keptSteps } from "../kept.ts";
import { CONTENT_TYPES_PART, mainDocumentPart, packagePart, packageParts, relationshipsOf } from "../opc/index.ts";
import type { WDoc } from "./model.ts";
import { storiesSteps } from "./stories.ts";

export type {
  AsideEntry,
  CommentInfo,
  Counted,
  LinkField,
  ObjectPiece,
  Piece,
  Revision,
  ShapeProblem,
  Story,
  WBlock,
  WCell,
  WDoc,
  WPara,
  WRow,
  WSdtBlock,
  WTable,
} from "./model.ts";
export { allPieces, noteKeyed } from "./notes.ts";
export { ASIDE_NS, asidesWithout, wordsDigest } from "./comments.ts";
export { blockReader, collect, readBlocks } from "./blocks.ts";
export { fieldName, FieldReader, unendedFields } from "./fields.ts";
export type { FormField } from "./form-field.ts";
export { holderOf } from "./held.ts";
export { firstRead, isCopy, isMoved } from "./known.ts";
export { outermost } from "./objects.ts";
export { linkCodes, linkCodeTarget, retargetedCode } from "./link-field.ts";
export { attr, child, children, countBelow, namedSteps, nameElements, otherForm, partsOf, placesAmong, placesOf, placesWithin, relTypeIs, toggleOn, wVal, type Named } from "./names.ts";
export { factsBetween, tally, type Facts } from "./tally.ts";
export { namedPart, related } from "./stories.ts";
export { hasFormFields, protectionOf, withProtection, type Protection } from "./protection.ts";
export {
  evenAndOddPages,
  firstPageSections,
  followingReferences,
  partsAt,
  tracksRevisions,
} from "./sections.ts";
export {
  referencesOf,
  isPaper,
  ISO_PAPERS,
  metricPage,
  sectionProps,
  setupOf,
  type Margins,
  type SectionSetup,
} from "./page-setup.ts";
export { chartIdOf, frameOf, imageIdOf, type Frame } from "./frames.ts";
export { cellWidth, gridWidths, rowWidth, sideMargin, widthsAsked, type FixedWidth, type WidthUnit } from "./widths.ts";

const read = new WeakMap<OpenDocument, WDoc>();
const readBy = keptSteps<WDoc>();

/**
 * The document model of an open package. A document is a value, so its model is read once and kept, and a package written
 * and opened again, each part of it the same, has the same.
 */
export const readDocument = (doc: OpenDocument): WDoc => read.get(doc) ?? atOnce(documentSteps(doc));

/** `doc` once more, with a model that is its own: what is worked out of that is worked out for this one alone. */
export function readApart(doc: OpenDocument): OpenDocument {
  const own = { ...doc };
  read.set(own, { ...readDocument(doc) });
  return own;
}

/** As readDocument, in steps. */
export function* documentSteps(doc: OpenDocument): Steps<WDoc> {
  const hit = read.get(doc);
  if (hit !== undefined) return hit;
  // The list of types, which no story is read from, is read anew at every opening.
  const parts = packageParts(doc).filter((p) => p.name !== CONTENT_TYPES_PART);
  const main = packagePart(doc, mainDocumentPart(doc));
  const model = main === undefined ? yield* storiesSteps(doc) : yield* readBy(main, [parts.length, ...parts, ...parts.map((p) => relationshipsOf(doc, p.name))], () => storiesSteps(doc));
  const made = read.get(doc);
  if (made !== undefined) return made;
  read.set(doc, model);
  return model;
}
export { controlProps, type ControlKind, type ControlProps, type DateControl } from "./controls.ts";
export {
  CUSTOM_XML_PROPS_REL,
  CUSTOM_XML_PROPS_TYPE,
  CUSTOM_XML_REL,
  customXmlPartIn,
  customXmlParts,
  DATASTORE_NS,
  entriesOf,
  itemIdOf,
  type CustomXmlPart,
  type Entry,
} from "./custom-xml.ts";
export {
  idsInOrder,
  NOTE_PARTS,
  noteIdsIn,
  noteStyles,
  settingsWithNotes,
  styleNamed,
  type NotePartKind,
} from "./note-parts.ts";

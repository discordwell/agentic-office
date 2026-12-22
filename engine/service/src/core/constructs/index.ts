// Fields, content controls, custom XML, links and notes as edit targets.
export { resolveConstruct, type ConstructOp, type ConstructPlan } from "./resolve.ts";
export { bookmarkNames } from "./bookmarks.ts";
export { constructClash } from "./clash.ts";
export { targetOf } from "./link-tags.ts";
export { ConstructState, linkedParagraphs, writeConstructs, type Host } from "./write.ts";
export { resolveNewLinks, type LinkSpan } from "./new-links.ts";
export { dateForms, fillable, slotsOf, TAG, type DateForm, type Slot } from "./slots.ts";
export {
  languageUse,
  markedLanguages,
  shownOf,
  slotsInUse,
  type MarkedLanguage,
  type MarkPlace,
} from "./marked.ts";

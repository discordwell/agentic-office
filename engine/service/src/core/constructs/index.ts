// Fields, content controls, custom XML, links and notes as edit targets.
export { resolveConstruct, type ConstructOp, type ConstructPlan } from "./resolve.ts";
export { bookmarkNames } from "./bookmarks.ts";
export { constructClash } from "./clash.ts";
export { filledAt } from "./fill.ts";
export { targetOf } from "./link-tags.ts";
export { ConstructState, linkedParagraphs, withPictures, writeConstructs, type Host } from "./write.ts";
export { resolveNewLinks, type LinkSpan } from "./new-links.ts";
export { formFacts, type DateForm, type FormFacts, type ListForm } from "./form-facts.ts";
export { fillable, slotsOf, TAG, type Slot } from "./slots.ts";
export {
  languageUse,
  markedLanguages,
  shownOf,
  slotsInUse,
  type MarkedLanguage,
  type MarkPlace,
} from "./marked.ts";

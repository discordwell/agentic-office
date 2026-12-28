// The inline notation, one home for the line view and the folder: its reader, its renderer and its escapes, the
// line's text with its marks, and the agent's quotes and new text read back.
export { isAddress } from "./address.ts";
export { altAsked, altLabel, altOf, altWhole, askedAlt, readsAs, withoutAlt } from "./alt.ts";
export { BOX_OFF, BOX_ON, boxLabel, boxState } from "./box.ts";
export {
  formKind,
  formPlaces,
  formText,
  isForm,
  pageShown,
  refShown,
  CAPTION_NUMBERS,
  CHAPTER_NUMBERS,
  captionLead,
  captionNumber,
  shownForm,
  withFormText,
  wordPlaces,
} from "./form.ts";
export {
  misreadField,
  NEW_FIELDS,
  newField,
  shownField,
  shownFields,
  type NewField,
} from "./form-new.ts";
export {
  equationEdit,
  equationForm,
  equationLabel,
  isEquation,
  type EquationEdit,
  type EquationPart,
  type EquationWhy,
} from "./equation.ts";
export {
  EQUATION_FORMS,
  isOperand,
  parseEquation,
  type EquationParse,
  type MathNode,
  type MathSeq,
} from "./equation-form.ts";
export { asShown, leastEscaped, minimalEscapes } from "./escape.ts";
export { headRule, type RuleAlign } from "./head-rule.ts";
export { unmarked } from "./page-end.ts";
export { apart, emptiedToo, emptyMemories, remembering } from "./remember.ts";
export {
  escapedForm,
  quoteOf,
  writtenOf,
  type Given,
  type LinkSpan,
  type Written,
} from "./given.ts";
export {
  ledElsewhere,
  linkedForm,
  linkedWords,
  targetsIn,
  wordsAlone,
  type LinkedWords,
} from "./linked-words.ts";
export { dropOf, lineSlice, lineText, markedText, sliceTokens } from "./line.ts";
export {
  faceKey,
  faceWord,
  faceWords,
  holdsRuleWidth,
  saysLook,
  isFaceWord,
  isLangWord,
  countried,
  langForm,
  languageName,
  LANGUAGE_TAG,
  readFace,
  scriptFont,
  typedLook,
  unreadLangWord,
} from "./look.ts";
export {
  gutterOf,
  gutterWord,
  heightForm,
  isParaLookWord,
  PARA_LOOK_FORMS,
  paraLookWord,
  paraLookWords,
  shownWord,
  unreadHeightWord,
  unreadParaWord,
  tableWidthOf,
  tableWidthWord,
  widthsOf,
  widthsWord,
  type ParaLook,
} from "./para-look.ts";
export { POINTS_IN } from "./length.ts";
export { numberSize, numberWord } from "./number-look.ts";
export { HEIGHT_FORMS, heightOf, heightWord } from "./row-height.ts";
export { runTogether } from "./runs.ts";
export { COLOUR_NAMES, colourNamed } from "./colour-names.ts";
export { OFFICE_FACES } from "./office-faces.ts";
export {
  faceIn,
  facesNamed,
  fontsAsked,
  lettersIn,
  overLook,
  sameFace,
  SCRIPTS,
  scriptsIn,
  scriptsShown,
  scriptsTold,
  type Drawn,
  type Script,
  type ScriptFonts,
} from "./scripts.ts";
export {
  FACED,
  MARK_ORDER,
  matchText,
  paragraphsOf,
  parseInline,
  readInline,
  tokensMatchText,
  type InlineParse,
  type InlineRead,
  type Unclosed,
} from "./parse.ts";
export { atomText, escapeAll, plain, renderMarked, type FaceOf } from "./render.ts";
export {
  atomEnd,
  atomKindOfToken,
  bracketEnd,
  breaksOf,
  ESCAPABLE,
  LABEL_HEAD,
  linksIn,
  NBSP,
  PARAGRAPH_BREAK,
  scanInline,
  TAGS,
  type LinkAt,
  type Scanned,
  type Tag,
} from "./scan.ts";
export { TOKEN_SOURCE, TOKENS, tokensIn } from "./tokens.ts";

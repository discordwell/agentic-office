export { COMPUTED_FORMATS, formatNumber, isEnglish, WORD_FORMATS } from "./formats.ts";
export { documentLanguages, LANGUAGE_SLOTS, languageSlot, SLOT_TEXT, slotsOf } from "./language.ts";
export { latinCopies, textSlot, type LanguageSlot } from "./slots.ts";
export {
  NO_LATENT,
  readLatentStyles,
  type LatentBehavior,
  type LatentException,
  type LatentStyles,
} from "./latent.ts";
export { hexOf } from "./hex.ts";
export { isLinkStyle, linkStyle } from "./link-style.ts";
export { findStyle, type StyleLookup } from "./lookup.ts";
export {
  hasLevel,
  levelsOf,
  listLevel,
  ListCounter,
  type CounterState,
  NO_NUMBERING,
  readNumbering,
  styleLevel,
  type LevelDef,
  type Numbering,
} from "./numbering.ts";
export {
  drawnIn,
  facesDrawn,
  facesSaid,
  fontsSaid,
  holdsFonts,
  SLOT_SCRIPT,
  statesFont,
  withFaces,
  type Faces,
  type FontsAsked,
  type RunWords,
} from "./run-fonts.ts";
export {
  FONT_SLOTS,
  hasDirectMark,
  langOf,
  marksOf,
  mergeProps,
  NO_PROPS,
  otherLanguages,
  otherSignature,
  readRunProps,
  statesLook,
  TOGGLE_KEYS,
  type FontRef,
  type FontSlot,
  type RunProps,
  type RunPropsRead,
  type ThemeLink,
  type Toggle,
} from "./props.ts";
export {
  CONDITIONS,
  effectiveProps,
  facesStated,
  slotFaces,
  styledProps,
  type CellStyle,
  type Condition,
} from "./resolve.ts";
export { bordersText, readBorders, SIDES, type Borders, type Edge, type Side } from "./borders.ts";
export {
  borderOf,
  edgeOf,
  cellFill,
  holds,
  ownLeft,
  indented,
  mergePara,
  readParaProps,
  type LineRule,
  type ParaProps,
} from "./para.ts";
export { readStops, stopsOver, type Stop } from "./stops.ts";
export { englishCardinal, englishOrdinal, ordinalSuffix, SPELLOUT_MAX } from "./spellout.ts";
export {
  cellParaProps,
  displayName,
  EMPTY_SHEET,
  headingLevel,
  nextStyle,
  normalLeftOut,
  paragraphStyleId,
  paragraphStyleName,
  readNumPr,
  readStyles,
  shownName,
  styleChain,
  styleHeadingLevel,
  styleNumbering,
  styleBorders,
  styleSides,
  styleParaProps,
  styleStops,
  tableStyleName,
  type NumRef,
  type CellSides,
  type StyleDef,
  type StyleSheet,
} from "./styles.ts";
export {
  NO_FONT_LANG,
  readDeckTheme,
  readTheme,
  readThemeFontLang,
  resolveThemeFont,
  type ThemeFontLang,
  type ThemeFontScheme,
  type ThemeFonts,
} from "./theme.ts";

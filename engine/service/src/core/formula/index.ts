// core/formula: the tokenizer, what a formula reads, its relative form, fill translation, the shifter and the
// anchored rule, sheet rename, prefixes, and the dependency graph. Every function takes a formula as the file holds
// it, with no leading "=".
export { anchorAfter, shiftAnchored } from "./anchored.ts";
export { callsOf, type Call } from "./calls.ts";
export { Carried, type RowChange } from "./carried.ts";
export {
  dependencyGraph,
  filedReaders,
  refsResolver,
  WIDE,
  type DependencyGraph,
  type GraphFormula,
  type GraphInput,
  type GraphName,
  type StructuredRef,
} from "./graph.ts";
export { FormAbove, Forms, formKey, movesTo, type FormulaForm } from "./forms.ts";
export { givesCount } from "./counting.ts";
export { misplaced } from "./grammar.ts";
export { functionName, shownFormula, storedFormula, unprefixedIn } from "./prefixes.ts";
export { printTokens, printWith, refText, targetText, type RefToken } from "./print.ts";
export { readFormula, readTokens, UNPARSED, refOf } from "./read.ts";
export { relativeForm, relativeTokens } from "./relative.ts";
export { renameSheet, renameTokens } from "./rename.ts";
export {
  shiftFormula,
  shiftTokens,
  type BrokenRef,
  type FormulaSite,
  type LineChange,
  type SheetOrder,
  type Shifted,
} from "./shift.ts";
export type {
  CellText,
  Corner,
  Prefix,
  Target,
  Token,
  TokenKind,
  Tokenized,
  Tokens,
} from "./syntax.ts";
export { escapedName } from "./structured.ts";
export { tokenizeFormula } from "./tokens.ts";
export { translateFormula, translateTokens, type CellPos, type Translated } from "./translate.ts";
export { expressionOf, tooDeep, type FormulaNode } from "./tree.ts";
export type {
  Beyond,
  FormulaReading,
  FormulaRef,
  SheetNames,
  Span,
  StructuredItem,
  Volatility,
} from "./types.ts";

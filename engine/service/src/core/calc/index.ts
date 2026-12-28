// core/calc: the calculation package, the trust map, the affected set, value write-back and the receipt's
// recalculation facts. It calls the Calculator seam and never loads an engine.
export { affectedSet, graphOf } from "./affected.ts";
export { tableCells } from "./ref-cells.ts";
export { allCells, cellOfKey, keyOf, sameValue } from "./cells.ts";
export { addressOf, shownValue, type Decided, type ValueDecision } from "./facts.ts";
export { bookFacts, formulaFacts, type BookFacts, type FormulaFacts } from "./features.ts";
export { engineFormula, writeCalcPackage } from "./package.ts";
export { takeKnown, TrustAsAsked, workedOut } from "./known.ts";
export { evaluateBook, type BookEvaluation } from "./readings.ts";
export { recalculate, type BatchInput, type BatchRecalc } from "./recalc.ts";
export { calcFlagEdit, rewriteCell, valueEdits, type ValueWrite } from "./splice.ts";
export { childrenOf, inner, literalValue, Places, type CallNode } from "./sources.ts";
export { staleWorkedOut, type Book, type StaleWorked } from "./stale.ts";
export { knownForm, unknownIn } from "./unworked.ts";
export { checkAtOpen, membersOf, trustCounts, trustMap, type TrustCheck } from "./trust.ts";

// @agentic-office/contracts/results: the refusal, check, card, finish and statement renderers, and retryFor. Each renders one structure, so every surface reads the same facts.
export {
  checkNames,
  mismatchText,
  notCheckedText,
  renderCard,
  statementText,
} from "./check.ts";
export { assertionText, builtBody, differLine, openText, recordedAs, replyText } from "./built.ts";
export { renderDeckCard } from "./deck-card.ts";
export { departureText } from "./deck-departure.ts";
export { deckRetry, type LabelOf } from "./deck-retry.ts";
export {
  CLOSED_WITH_MISMATCH,
  finishFix,
  invalidClaimText,
  reopenedText,
  renderStatement,
} from "./finish.ts";
export { renderSheetCard } from "./sheet-card.ts";
export { commentTakenText, pagesUncheckedText, refitText, threadMovedText } from "./notes.ts";
export { reasonLines } from "./reason.ts";
export { noteLines, pageLines } from "./render.ts";
export { retryFor } from "./retry.ts";
export { placeText, type Line } from "./text.ts";
export { decisionLine, renderRefusal, writtenAs } from "./write.ts";

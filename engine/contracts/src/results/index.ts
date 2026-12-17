// @agentic-office/contracts/results: the write-result, refusal, check, card, finish and statement renderers, and
// retryFor. Each renders one structure, so every surface reads the same facts.
export {
  checkNames,
  mismatchText,
  notCheckedText,
  renderCard,
  renderCheckReport,
  statementText,
} from "./check.ts";
export {
  assertionText,
  builtBody,
  differLine,
  openText,
  recordedAs,
  renderBuiltResult,
  replyText,
} from "./built.ts";
export { changeLine, renderCompare, unwritableLine } from "./compare.ts";
export { renderDeckCard, renderDeckCheckReport } from "./deck-card.ts";
export { renderDeckCreated } from "./deck-create.ts";
export { departureText } from "./deck-departure.ts";
export { deckRetry, type LabelOf } from "./deck-retry.ts";
export { fitWords, renderDeckWriteResult } from "./deck-write.ts";
export { renderDocuments } from "./documents.ts";
export {
  CLOSED_WITH_MISMATCH,
  finishFix,
  invalidClaimText,
  reopenedText,
  renderFinishResult,
  renderStatement,
  type FinishOptions,
} from "./finish.ts";
export { renderSheetCard, renderSheetCheckReport, sheetMismatchText } from "./sheet-card.ts";
export { renderSheetCreated } from "./sheet-create.ts";
export { renderSheetRefusal, sheetTurnLine } from "./sheet-refusal.ts";
export { contentText, renderSheetWriteResult } from "./sheet-write.ts";
export { sheetNoteText } from "../sheet/receipt-notes.ts";
export { commentTakenText, pagesUncheckedText, refitText, threadMovedText } from "./notes.ts";
export { reasonLines } from "./reason.ts";
export { noteLines, pageLines, renderDocRender } from "./render.ts";
export { retryFor } from "./retry.ts";
export { placeText, type Line } from "./text.ts";
export { renderRevisionList } from "./review.ts";
export {
  decisionLine,
  renderBareRefusal,
  renderRefusal,
  renderWriteResult,
  writtenAs,
} from "./write.ts";

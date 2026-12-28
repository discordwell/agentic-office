// The folder method: @agentic-office/service/folder. A folder session over a DocSession's public doors, for Word
// files. The Word folder's pure steps are folder/docx/*, the results folder/results.
export {
  folderFile,
  folderNames,
  openFolderSession,
  readsAsFolder,
  renderAmong,
  renderDraft,
  type OpenedFolderSession,
  type Rendered,
} from "./session/index.ts";
export type { Layout } from "./docx/render/index.ts";
export { inFolderOrder } from "./docx/render/split.ts";
export { readProperties } from "./docx/render/properties.ts";
export { listedUnder, readCommentLine, readCommentWords } from "./docx/render/attach.ts";
export { formedLine } from "./docx/parse/attach.ts";
export { stretchesOf, type Stretch } from "./docx/parse/stretches.ts";
export { NOTE_WORDS } from "./docx/diff/table-keep.ts";
export { onlyOwnLines } from "./docx/diff/own-lines.ts";
export { STYLES_FILE } from "./docx/diff/styles.ts";
export { placesOf } from "./docx/diff/rejected-words.ts";
export { saidNow } from "./results/line-said.ts";
export { untrackedIn } from "./results/form-words.ts";
export { PAPERS } from "./docx/render/sections.ts";
export { lookOf as styleLookOf, type StyleLook } from "./docx/render/style-look.ts";
export { lookSaid } from "./docx/parse/lead.ts";
export { typedLines, type TypedLines } from "./docx/new-lines.ts";
export { quotesOf } from "./docx/diff/quotes.ts";

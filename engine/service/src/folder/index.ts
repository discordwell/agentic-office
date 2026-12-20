// The folder method: @agentic-office/service/folder. A folder session over a DocSession's public doors, for Word
// files. The Word folder's pure steps are folder/docx/*, the results folder/results.
export {
  folderFile,
  folderNames,
  openFolderSession,
  readsAsFolder,
  type OpenedFolderSession,
} from "./session/index.ts";
export type { Layout } from "./docx/render/index.ts";
export { readCommentLine, readCommentWords, type CommentRead } from "./docx/render/attach.ts";
export { NOTE_WORDS } from "./docx/diff/table-keep.ts";
export { placesOf } from "./docx/diff/rejected-words.ts";
export { PAPERS } from "./docx/render/sections.ts";

// The Word folder's parser: @agentic-office/service/folder/docx/parse.
export { readAttach, type AttachFact } from "./attach.ts";
export { allLooks, lookTyped } from "./typed-look.ts";
export { anchorsIn, parseFolderFile, readNote, type FolderParse } from "./file.ts";
export { readContent, type Content } from "./line.ts";
export {
  atomKindOfToken,
  matchText,
  parseInline,
  tokensMatchText,
  type InlineParse,
} from "@agentic-office/contracts/marks";

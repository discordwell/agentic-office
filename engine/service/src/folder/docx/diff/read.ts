// Before the parser reads a file: CRLF line ends and trailing spaces are no change, so a whole-file
// Write that adds them reads as the file it retyped. The base is read the same way, so a block whose text ends in a
// space reads as unchanged; an edit of such a block keeps the space (text.ts, withTrail).
import type { FolderFile } from "@agentic-office/contracts/folder";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import { parseSteps, type FolderParse } from "../parse/file.ts";

export const normalizedText = (text: string): string =>
  text.replace(/\r\n?/gu, "\n").replace(/ +$/gmu, "");

/** A folder file as the diff reads it: the parser over the text with its line-end noise taken off. */
export const readFolderFile = (file: FolderFile, text: string): FolderParse => atOnce(readSteps(file, text));

/** As readFolderFile, in steps. */
export function* readSteps(file: FolderFile, text: string): Steps<FolderParse> {
  if (text !== file.text) return yield* parseSteps(file, normalizedText(text));
  const had = asWritten.get(file);
  if (had !== undefined) return had;
  const read = yield* parseSteps(file, normalizedText(text));
  asWritten.set(file, read);
  return read;
}

/** What each file reads as with the text ao wrote in it, which a save asks for several times over. */
const asWritten = new WeakMap<FolderFile, FolderParse>();

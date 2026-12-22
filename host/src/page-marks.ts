// The folder's files with the marks of where a Word file's pages end (contracts/marks/page-end.ts): read without them,
// so one that is taken away, moved or copied along with a line changes nothing, and written with them at the ends of
// lines, so lines keep their numbers.
import { readFileSync } from "node:fs";
import { unmarked } from "@agentic-office/contracts/marks";

/** A folder's file as the document's text. */
export const folderText = (path: string): string => unmarked(readFileSync(path, "utf8"));

/** A page's end: the anchor of the line it is shown on, and the words between the brackets. */
export interface PageMark {
  readonly anchor: string;
  readonly words: string;
}

/** The text with the marks of its lines, each at the end of the last line its anchor starts, and none but those. */
export function marked(text: string, marks: readonly PageMark[]): string {
  const lines = unmarked(text).split("\n");
  for (const { anchor, words } of marks) {
    const at = lines.findLastIndex((l) => l.startsWith(`{${anchor}}`));
    if (at >= 0) lines[at] = `${lines[at] ?? ""} ⟨${words}⟩`;
  }
  return lines.join("\n");
}

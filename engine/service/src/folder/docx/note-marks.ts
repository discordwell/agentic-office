// A note's mark as the folder writes it, "[^3]" for a footnote and "[^e3]" for an endnote, in the text of its lines: the
// marks a rendering's notes.md gives its notes, and a text with its marks renumbered.
import type { FolderBase } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { NOTES_FILE } from "./parse/file.ts";

/** A mark, its "e" and its number; one with \ before it is words. */
export const MARK: RegExp = /(?<!\\)\[\^(e?)([0-9]+)\]/gu;
const NOTE_LINE = /^\{([0-9a-z]{6})\} (?:\[[^\]^][^\]]*\] )?(\[\^e?[0-9]+\]):/gmu;

/** A text with each mark that `marks` names as it gives it. */
export const remarked = (text: string, marks: ReadonlyMap<string, string>): string =>
  marks.size === 0 ? text : text.replace(MARK, (m) => marks.get(m) ?? m);

/** Each note's mark in a rendering's notes.md, by the anchor of its first paragraph. */
export function marksOf(base: FolderBase): Map<AnchorId, string> {
  const text = base.files.find((f) => f.path === NOTES_FILE)?.text ?? "";
  return new Map(
    [...text.matchAll(NOTE_LINE)].map((m) => [(m[1] ?? "") as AnchorId, m[2] ?? ""] as const),
  );
}

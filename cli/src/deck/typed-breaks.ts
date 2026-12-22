// The spaces an agent types to set a new ↵ apart, "Low tide ↵ at nine", taken off before the lines are compared: no
// words of the line, they would start its next line one space in on the slide. A break the folder's files showed with
// its spaces between the same words stays as it reads, and so do several spaces after a new one, which set its next line
// in by hand.
import type { DeckBase } from "./folder.ts";

/** A ↵ that is no \↵, with the word before it and the word after it, each up to a cell's or a paragraph's end. */
const SET_APART = /([^\s|¶]*[^\s|¶\\])( *)↵ ?(?=([^\s|¶]+))/gu;

/** The agent's files with no spaces beside the ↵ it typed. */
export function closedBreaks(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
): Map<string, string> {
  const held = Object.values(base.files).filter((t) => t.includes("↵"));
  return new Map(
    [...files].map(([file, text]) => [
      file,
      text === base.files[file] || !text.includes("↵")
        ? text
        : text.replace(SET_APART, (all, before: string, left: string, after: string) =>
            // The space after a colon may be the one between a line's facts and its words.
            held.some((t) => t.includes(`${all}${after}`)) ? all : `${before}${before.endsWith(":") ? left : ""}↵`,
          ),
    ]),
  );
}

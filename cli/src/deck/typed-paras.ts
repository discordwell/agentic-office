// A ¶ typed on a line of words, `First ¶ second`: in a table's cell it parts two paragraphs, and here too it is where
// the next one starts, so each goes on a line of its own under the piece, with the bullet of the line it was typed on.
// The folder shows the sign itself as `\¶`, which stays a sign of the slide's words.
import type { DeckBase } from "./folder.ts";

const PARTS = /(?<!\\) *¶ */u;
/** A paragraph's line under a piece's, up to its words: one with an anchor or a bullet. */
const PARA = /^(\s+)(?:\{[a-z0-9]+\} ?)?((?:[•–—◦▪▫‣○●■□»›*-]|\d+[.)]) )?/u;
/** An item of a pieces block, whose lines name what they hold. */
const ITEM = /^\s+- (?:heading|text|label|stat|icon): /u;
const NOTES = /^notes(?: \{[a-z0-9]+\})?:/u;
/** A piece's line whose words stand after its `: `. */
const HEAD = /^(?!\s|#|\||(?:alt|link)\b)[^¶]*: ?[^¶]*[^¶\s:]/u;

/** One line as the lines its paragraphs take. */
function parted(l: string, notes: boolean): readonly string[] {
  const [first = "", ...rest] = l.split(PARTS);
  if (rest.length === 0 || ITEM.test(l) || l.trimStart().startsWith("|") || rest.some((x) => x === "")) return [l];
  if (HEAD.test(l)) return [first, ...rest.map((x) => `  ${x}`)];
  const [own = "", gap = "", bullet = ""] = PARA.exec(l) ?? [];
  if (gap === "" || (own === gap && !notes) || first.length <= own.length) return [l];
  return [first, ...rest.map((x) => `${gap}${bullet}${x}`)];
}

/** The agent's files with each paragraph it typed after a ¶ on its own line. */
export function parasTyped(base: DeckBase, files: ReadonlyMap<string, string>): ReadonlyMap<string, string> {
  const read = [...files].map(([file, text]) => {
    if (!file.startsWith("slides/") || !text.includes("¶") || text === base.files[file]) return [file, text] as const;
    const shown = new Set((base.files[file] ?? "").split("\n"));
    let notes = false;
    const lines = text.split("\n").flatMap((l) => {
      if (/^\S/u.test(l)) notes = NOTES.test(l);
      return shown.has(l) ? [l] : parted(l, notes);
    });
    return [file, lines.join("\n")] as const;
  });
  return new Map(read);
}

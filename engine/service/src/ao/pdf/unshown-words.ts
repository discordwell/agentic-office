// Words of a page that not every reader draws (core/pdf/words/unshown.ts), as what a person who opens the file sees
// and the way that puts them right.
import type { Missed } from "../../core/pdf/words/missed.ts";
import type { Unshown } from "../../core/pdf/words/unshown.ts";

const NAMED = 3;
const short = (s: string): string => (s.length <= 40 ? s : `${s.slice(0, 39).trimEnd()}…`);

/** The first of the words, quoted: `"目录", "第一章" and 2 more`. */
function some(words: readonly string[]): string {
  const said = words.slice(0, words.length <= NAMED ? NAMED : NAMED - 1).map((w) => `"${short(w)}"`);
  const more = words.length - said.length;
  const last = more > 0 ? `${more} more` : said.pop();
  return said.length === 0 ? `${last}` : `${said.join(", ")} and ${last}`;
}

/** What a reader sees of them, as a sentence that follows their page's name. */
export function unshownSeen({ words, fault, font }: Unshown): string {
  const are = words.length === 1 ? "is" : "are";
  const why = `the font ${words.length === 1 ? "it is" : "they are"} set in, ${font},`;
  if (fault === "empty") return `${some(words)} ${are} blank in every reader: ${why} holds no shape for ${words.length === 1 ? "it" : "them"}`;
  if (fault === "boxed") return `${some(words)} ${words.length === 1 ? "shows" : "show"} empty boxes for letters: ${why} does not hold those letters`;
  const where =
    fault === "unlisted"
      ? `${are} drawn here, but ${are} blank or other letters in some readers, Firefox and a Mac's Preview among them`
      : `${are} blank or other letters in some readers`;
  return `${some(words)} ${where}: ${why} was cut down and numbers its letters otherwise than the page does`;
}

/** What another reader makes of a page's words, a sentence that follows the page's name; `fresh`: words a save wrote. */
export function missedSeen({ blank, other }: Missed, fresh: boolean): string {
  const whose = fresh ? " of the new words" : "";
  const of = (letters: string): string =>
    [...letters].length === 1 ? `the letter "${letters}"${whose} is` : `the letters "${short(letters)}"${whose} are`;
  const parts = [
    ...(blank === "" ? [] : [`${of(blank)} drawn here, but blank in PDF.js, the reader in Firefox`]),
    ...(other === "" ? [] : [`${of(other)} read as others by PDF.js, the reader in Firefox, so a search there does not find the words`]),
  ];
  return parts.join("; and ");
}

/** What to do about them; `path`: their page's file in the folder, null where the file has none. */
export const unshownFix = (path: string | null): string =>
  path === null
    ? "Write these words there in a font that the file holds whole, or in one every reader has, as Helvetica"
    : `Take these words out of ${path} and save, then write them there again as new lines: ao sets them in a font every reader draws`;
